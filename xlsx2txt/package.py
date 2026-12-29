"""Direct work with the xlsx package (zip) for parts openpyxl does not keep.

- Printer settings (``xl/printerSettings/*.bin``) are read from the source
  archive and written back into the saved file.
- Shapes are read from the drawings and written back into them
  (see :mod:`xlsx2txt.shapes`).
- A worksheet's background picture and the VML drawing with the pictures of
  its header/footer are read and written back.
- Worksheet extensions (sparklines, extended conditional formatting and data
  validation, see :mod:`xlsx2txt.extensions`) and threaded comments (see
  :mod:`xlsx2txt.threads`) are read from the parts and written back.
- Parts and sheet features that openpyxl drops are detected so that export
  can warn about them instead of losing them silently.
"""

import hashlib
import html
import posixpath
import re
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any
from xml.etree import ElementTree

import openpyxl
from openpyxl.packaging.relationship import get_dependents, get_rels_path

from xlsx2txt import comments, controls, elements, extensions, phonetic, threads
from xlsx2txt.drawings import CHART_RELS, chart_source, drawing_readable, media_name, write_frame
from xlsx2txt.openpyxl_fixes import PLACEHOLDER_URI, restore_extensions
from xlsx2txt.names import workbook_sheets
from xlsx2txt.xmlfrag import escape_attribute, escape_text, insert_child, local_name, self_contained, split_children
from xlsx2txt.shapes import (
    DIAGRAM_KINDS,
    WEBEXTENSION_URI,
    EMPTY_DRAWING,
    add_to_drawing,
    drawing_children,
    full_type,
    rewrite_rel_ids,
    shapes_from_drawing,
)

REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PRINTER_SETTINGS_REL = f"{REL_NS}/printerSettings"
PRINTER_SETTINGS_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"
DRAWING_REL = f"{REL_NS}/drawing"
DRAWING_TYPE = "application/vnd.openxmlformats-officedocument.drawing+xml"
IMAGE_REL = f"{REL_NS}/image"
VML_REL = f"{REL_NS}/vmlDrawing"
VML_TYPE = "application/vnd.openxmlformats-officedocument.vmlDrawing"
_LEGACY_HF = re.compile(r"<(?:\w+:)?legacyDrawingHF\b[^>]*?\br:id=\"([^\"]+)\"")
# Pictures in VML: <v:imagedata o:relid="rId1"/> (or r:id).
_VML_REL = re.compile(r"\b(o:relid|r:id)=\"([^\"]*)\"")
_PICTURE = re.compile(r"<(?:\w+:)?picture\b[^>]*?\br:id=\"([^\"]+)\"")

# Folders of the sheets with cells.
CELL_SHEETS = ("xl/worksheets/", "xl/macrosheets/")


def _sheet_paths(archive: zipfile.ZipFile) -> dict[str, str]:
    """Map sheet (and chart sheet) names to their part names."""
    return {name: part for name, part, _ in workbook_sheets(archive)}


def _sheet_drawings(archive: zipfile.ZipFile, names: set[str]) -> dict[str, list[str]]:
    """Map sheet (and chart sheet) names to the drawing parts they use."""
    result: dict[str, list[str]] = {}
    for sheet_name, sheet_path in _sheet_paths(archive).items():
        rels_path = get_rels_path(sheet_path)
        if sheet_path not in names or rels_path not in names:
            continue
        drawings = list(dict.fromkeys(rel.target for rel in get_dependents(archive, rels_path).find(DRAWING_REL)
                                      if rel.target in names))
        if drawings:
            result[sheet_name] = drawings
    return result


def _background(archive: zipfile.ZipFile, names: set[str], sheet_path: str,
                sheet_xml: str) -> tuple[bytes, str] | None:
    """The background picture of a worksheet: ``(content, extension)``."""
    match = _PICTURE.search(sheet_xml)
    rels_path = get_rels_path(sheet_path)
    if not match or rels_path not in names:
        return None
    for rel in get_dependents(archive, rels_path).find(IMAGE_REL):
        if rel.Id == match.group(1) and rel.target in names and rel.TargetMode != "External":
            return archive.read(rel.target), posixpath.splitext(rel.target)[1].lstrip(".") or "png"
    return None


def _header_footer_pictures(archive: zipfile.ZipFile, names: set[str], sheet_path: str,
                            sheet_xml: str) -> tuple[dict, dict[str, bytes]] | None:
    """Pictures in the header/footer of a worksheet: ``({"xml": VML, "rels":
    {id: {"type": "image", "file": name}}}, media)``, or None if they cannot
    be kept."""
    match = _LEGACY_HF.search(sheet_xml)
    rels_path = get_rels_path(sheet_path)
    if not match or rels_path not in names:
        return None
    part = next((rel.target for rel in get_dependents(archive, rels_path).find(VML_REL)
                 if rel.Id == match.group(1)), None)
    if part not in names:
        return None
    try:
        xml = archive.read(part).decode("utf-8")
    except UnicodeDecodeError:  # kept as text; other encodings are reported instead
        return None
    part_rels_path = get_rels_path(part)
    part_rels = ({rel.Id: rel for rel in get_dependents(archive, part_rels_path)}
                 if part_rels_path in names else {})
    rels: dict[str, dict] = {}
    media: dict[str, bytes] = {}
    for _, rel_id in _VML_REL.findall(xml):
        rel = part_rels.get(rel_id)
        if rel is None or rel.Type != IMAGE_REL or rel.TargetMode == "External" or rel.target not in names:
            return None
        content = archive.read(rel.target)
        name = media_name(content, posixpath.splitext(rel.target)[1].lstrip(".") or "png")
        media[name] = content
        rels[rel_id] = {"type": "image", "file": name}
    return {"xml": xml, "rels": rels}, media


_LEGACY = re.compile(r"<(?:\w+:)?legacyDrawing\b[^>]*?\br:id=\"([^\"]+)\"")


def _form_controls(archive: zipfile.ZipFile, names: set[str], sheet_path: str,
                   sheet_xml: str) -> tuple[dict | None, set[str]]:
    """The form controls of a worksheet (see :mod:`xlsx2txt.controls`) and the
    parts they keep, or ``(None, set())``."""
    rels_path = get_rels_path(sheet_path)
    if not sheet_path.startswith(CELL_SHEETS) or rels_path not in names or not controls.find(sheet_xml):
        return None, set()
    rels = {rel.Id: rel for rel in get_dependents(archive, rels_path)}
    vml, vml_rels = _legacy_vml(archive, names, sheet_xml, rels)
    kept: set[str] = set()

    def linked(rel) -> dict | None:
        """An ActiveX control (its part and binary data) or a picture."""
        if rel.TargetMode == "External" or rel.target not in names:
            return None
        content = archive.read(rel.target)
        extension = posixpath.splitext(rel.target)[1].lstrip(".") or "bin"
        if rel.Type == IMAGE_REL:
            name = media_name(content, extension)
            files[name] = content
            kept.add(rel.target)
            return {"type": "image", "file": name}
        if rel.Type != controls.ACTIVEX_REL:
            return None
        sub = {}
        part_rels = get_rels_path(rel.target)
        for dep in get_dependents(archive, part_rels) if part_rels in names else []:
            if dep.Id is None or dep.Type != controls.ACTIVEX_BINARY_REL or dep.TargetMode == "External" \
                    or dep.target not in names:
                return None
            binary = archive.read(dep.target)
            binary_name = f"activeX_{hashlib.sha256(binary).hexdigest()[:16]}.bin"
            files[binary_name] = binary
            sub[dep.Id] = binary_name
            kept.add(dep.target)
        name = f"activeX_{hashlib.sha256(content).hexdigest()[:16]}.{extension}"
        files[name] = content
        kept.add(rel.target)
        entry = {"type": "activeX", "file": name}
        if sub:
            entry["rels"] = sub
        return entry

    files: dict[str, bytes] = {}
    data = controls.read(sheet_xml, rels, archive.read, vml, vml_rels, linked)
    if data is None:
        return None, set()
    data["files"] = files
    return data, {rels[rel_id].target for rel_id in data.pop("sourceIds")} | kept


def _legacy_vml(archive: zipfile.ZipFile, names: set[str], sheet_xml: str,
                rels: dict) -> tuple[str | None, dict]:
    """The sheet's legacy drawing (VML) and its relationships."""
    legacy = _LEGACY.search(sheet_xml)
    if not legacy or legacy.group(1) not in rels or rels[legacy.group(1)].target not in names:
        return None, {}
    part = rels[legacy.group(1)].target
    try:
        vml = archive.read(part).decode("utf-8")
    except UnicodeDecodeError:
        return None, {}
    vml_rels_path = get_rels_path(part)
    vml_rels = ({rel.Id: rel for rel in get_dependents(archive, vml_rels_path)}
                if vml_rels_path in names else {})
    return vml, vml_rels


def _comment_shapes(archive: zipfile.ZipFile, names: set[str], sheet_path: str, sheet_xml: str) -> dict[str, str]:
    """The boxes of the sheet's comments (see :mod:`xlsx2txt.comments`)."""
    rels_path = get_rels_path(sheet_path)
    if rels_path not in names:
        return {}
    vml, _ = _legacy_vml(archive, names, sheet_xml, {rel.Id: rel for rel in get_dependents(archive, rels_path)})
    return comments.read_shapes(vml) if vml else {}


def _loose_vml(archive: zipfile.ZipFile, names: set[str], sheet_path: str,
               sheet_xml: str) -> tuple[dict | None, dict[str, bytes], set[str]]:
    """Shapes of the sheet's legacy drawing that are neither comments nor
    used by its controls or embedded objects: buttons of files without
    ``<controls>`` (XlsxWriter, older Excel), camera pictures...
    ``({"vml": [shape types and shapes], "vmlRels": {id: picture}}, media,
    parts)``, or ``(None, {}, set())``."""
    rels_path = get_rels_path(sheet_path)
    if not sheet_path.startswith(CELL_SHEETS) or rels_path not in names:
        return None, {}, set()
    rels = {rel.Id: rel for rel in get_dependents(archive, rels_path)}
    vml, vml_rels = _legacy_vml(archive, names, sheet_xml, rels)
    ids = controls.loose_shape_ids(vml) - controls.shape_ids(sheet_xml) if vml else set()
    if not ids:
        return None, {}, set()
    pictures = {rel_id for rel_id, rel in vml_rels.items()
                if rel.Type == IMAGE_REL and rel.TargetMode != "External" and rel.target in names}
    found = controls.vml_shapes(vml, ids, pictures)
    if found is None:
        return None, {}, set()
    shapes, links = found
    mapping = {rel_id: f"rId{number}" for number, rel_id in enumerate(links, start=1)}
    media: dict[str, bytes] = {}
    files = {}
    for rel_id, new_id in mapping.items():
        target = vml_rels[rel_id].target
        content = archive.read(target)
        name = media_name(content, posixpath.splitext(target)[1].lstrip(".") or "png")
        media[name] = content
        files[new_id] = name
    data = {"vml": [controls.rewrite_vml_rel_ids(shape, mapping) for shape in shapes]}
    if files:
        data["vmlRels"] = files
    return data, media, {vml_rels[rel_id].target for rel_id in mapping}


def embedding_name(content: bytes, extension: str) -> str:
    """Content-addressed file name of an embedded object."""
    return f"object_{hashlib.sha256(content).hexdigest()[:16]}.{extension.lower()}"


def _ole_objects(archive: zipfile.ZipFile, names: set[str], sheet_path: str,
                 sheet_xml: str) -> tuple[dict | None, dict[str, bytes], dict[str, bytes], set[str]]:
    """The embedded objects of a worksheet (see :mod:`xlsx2txt.controls`):
    ``(oleObjects, embeddings, media, parts kept)``, or ``(None, {}, {},
    set())``."""
    rels_path = get_rels_path(sheet_path)
    if not sheet_path.startswith(CELL_SHEETS) or rels_path not in names \
            or not controls.find(sheet_xml, "oleObjects"):
        return None, {}, {}, set()
    rels = {rel.Id: rel for rel in get_dependents(archive, rels_path)}
    vml, vml_rels = _legacy_vml(archive, names, sheet_xml, rels)
    found = controls.read_ole(sheet_xml, rels, archive.read, vml, vml_rels)
    if found is None:
        return None, {}, {}, set()
    data, files = found
    embeddings: dict[str, bytes] = {}
    media: dict[str, bytes] = {}
    for rel_id, (content, extension) in files["sheet"].items():
        if data["rels"][rel_id]["type"] == "image":
            name = media_name(content, extension)
            media[name] = content
        else:
            name = embedding_name(content, extension)
            embeddings[name] = content
        data["rels"][rel_id]["file"] = name
    data["vmlRels"] = {}
    for rel_id, (content, extension) in files["vml"].items():
        name = media_name(content, extension)
        media[name] = content
        data["vmlRels"][rel_id] = name
    return data, embeddings, media, set(data.pop("sourceIds").values())


def _extension_keeper(archive: zipfile.ZipFile, names: set[str], owner: str, store: dict[str, bytes],
                      kept: set[str]):
    """For extensions.read_sheet(): keep the parts an extension refers to
    (slicers, slicer caches, timelines...) when they link nothing further."""
    rels_path = get_rels_path(owner)
    rels = {rel.Id: rel for rel in get_dependents(archive, rels_path)} if rels_path in names else {}
    types = _content_types(archive)

    def keep(ext: str) -> dict | None:
        if re.search(r"\sr:(?!id=)\w+=", ext):
            return None
        result = {}
        for rel_id in extensions.rel_ids(ext):
            rel = rels.get(rel_id)
            if rel is not None and rel.TargetMode == "External":  # e.g. a workbook consolidated from
                result[rel_id] = {"type": rel.Type, "target": rel.Target}
                continue
            if rel is None or rel.target not in names:
                return None
            part_rels = get_rels_path(rel.target)
            if part_rels in names and len(get_dependents(archive, part_rels)):
                return None
            content = archive.read(rel.target)
            stem = re.sub(r"\d*$", "", posixpath.splitext(posixpath.basename(rel.target))[0]) or "part"
            name = f"{stem}_{hashlib.sha256(content).hexdigest()[:16]}{posixpath.splitext(rel.target)[1]}"
            store[name] = content
            extension = posixpath.splitext(rel.target)[1].lower()
            content_type = types.get(rel.target) or types.get(f"*{extension}") or "application/xml"
            result[rel_id] = {"type": rel.Type, "file": name, "part": rel.target, "contentType": content_type}
        kept.update(entry["part"] for entry in result.values() if "part" in entry)
        return result
    return keep


_HEADER_FOOTER_FLAGS = ("differentOddEven", "differentFirst", "scaleWithDoc", "alignWithMargins")


def read_header_footer(sheet_xml: str) -> dict | None:
    """The page headers and footers as written (openpyxl drops the ones its
    parser does not understand, such as text before "&L", and rewrites the
    others): flags and the text of each part; None without <headerFooter>."""
    root, children = split_children(sheet_xml)
    fragment = next((child for child in children if local_name(child) == "headerFooter"), None)
    if fragment is None:
        return None
    try:
        element = ElementTree.fromstring(self_contained(fragment, root))
    except ElementTree.ParseError:
        return None
    result: dict = {}
    for name in _HEADER_FOOTER_FLAGS:
        if element.get(name) is not None:
            result[name] = element.get(name) in ("1", "true")
    for child in element:  # empty parts too: they are written back
        result[child.tag.rsplit("}", 1)[-1]] = child.text or ""
    return result


# Worksheet elements that refer to parts and are kept with them: custom
# properties, custom views with their own printer settings, and data
# consolidated from other workbooks.
LINKED_ELEMENTS = {"customProperties", "customSheetViews", "dataConsolidate"}


# A dialog sheet's dialog is its legacy drawing (VML shapes: the frame and
# its controls).
DIALOG_LINKED_ELEMENTS = LINKED_ELEMENTS | {"legacyDrawing"}


def _linked_elements(sheet_xml: str, keep, names: set[str] = LINKED_ELEMENTS) -> list[dict]:
    """``[{"xml", "parts"}]`` of the worksheet elements in ``names``
    whose parts can be kept (see _extension_keeper)."""
    root, children = split_children(sheet_xml)
    result = []
    for child in children:
        # The others are kept with the sheet's xmlElements (elements.read).
        if local_name(child) in names and re.search(r"\sr:\w+=", child):
            linked = keep(child)
            if linked is not None:
                result.append({"xml": self_contained(child, root), "parts": linked})
    return result


def _add_linked_parts(parts, owner: str, entries: list[dict], store: dict[str, bytes]) -> list[dict]:
    """Write the parts extensions refer to; return the extensions with their
    relationship ids rewritten."""
    result = []
    for entry in entries:
        linked = entry.get("parts") or {}
        if not linked:
            result.append(entry)
            continue
        mapping = {}
        for rel_id, rel in sorted(linked.items()):
            if "target" in rel:
                mapping[rel_id] = _add_sheet_relationship(parts, owner, rel["type"], rel["target"], external=True)
                continue
            if rel["file"] not in store:
                raise ValueError(f"missing file extensions/{rel['file']} of an extension")
            pattern = re.sub(r"\d*(\.\w+)$", r"{}\1", rel.get("part") or f"xl/{rel['file']}")
            part = _free_part(parts, pattern)
            parts[part] = store[rel["file"]]
            _add_override(parts, part, rel.get("contentType") or "application/xml")
            mapping[rel_id] = _add_sheet_relationship(parts, owner, rel["type"], part)
        result.append(dict(entry, xml=extensions.rewrite_rel_ids(entry["xml"], mapping)))
    return result


def _control_ids(*found: dict | None) -> set[str]:
    """Shape ids of the form controls and embedded objects that are kept."""
    return set().union(*(controls.shape_ids(data["xml"]) for data in found if data))


# ---------------------------------------------------------------------------
# Printer settings
# ---------------------------------------------------------------------------

def printer_settings_name(content: bytes) -> str:
    """Content-addressed file name; sheets often share identical settings."""
    return f"printer_{hashlib.sha256(content).hexdigest()[:16]}.bin"


def extract_printer_settings(path) -> dict[str, bytes]:
    """Return ``{sheet name: printer settings bytes}`` for the sheets that have
    them."""
    result: dict[str, bytes] = {}
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        for sheet_name, sheet_path in _sheet_paths(archive).items():
            rels_path = get_rels_path(sheet_path)
            if rels_path not in names:
                continue
            sheet_xml = archive.read(sheet_path).decode("utf-8", errors="replace") if sheet_path in names else ""
            setup = next((c for c in split_children(sheet_xml)[1] if local_name(c) == "pageSetup"), "")
            wanted = re.search(r'\sr:id="([^"]*)"', setup)
            for rel in get_dependents(archive, rels_path).find(PRINTER_SETTINGS_REL):
                # The sheet's own settings; a custom view's are kept with the view.
                if (rel.Id != wanted.group(1)) if wanted else f'"{rel.Id}"' in sheet_xml:
                    continue
                if rel.target in names:
                    result[sheet_name] = archive.read(rel.target)
                    break
    return result


_RELATIONSHIPS_EMPTY = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
)


def _add_relationship(rels_xml: str, rel_type: str, target: str, external: bool = False,
                      rel_id: str | None = None) -> tuple[str, str]:
    """Add a relationship; ``rel_id``: the id wanted (when it is free)."""
    used = set(re.findall(r'\bId="([^"]+)"', rels_xml))
    if rel_id is None or rel_id in used:
        number = 1
        while f"rId{number}" in used:
            number += 1
        rel_id = f"rId{number}"
    mode = ' TargetMode="External"' if external else ""
    element = f'<Relationship Id="{rel_id}" Type="{rel_type}" Target="{escape_attribute(target)}"{mode}/>'
    return rels_xml.replace("</Relationships>", element + "</Relationships>", 1), rel_id


def _declare_r(sheet_xml: str) -> str:
    root = re.search(r"<(?:worksheet|chartsheet)\b[^>]*>", sheet_xml)
    if root and "xmlns:r=" not in root.group(0):
        new_root = root.group(0)[:-1] + f' xmlns:r="{REL_NS}">'
        sheet_xml = sheet_xml.replace(root.group(0), new_root, 1)
    return sheet_xml


def _link_page_setup(sheet_xml: str, rel_id: str) -> str:
    """Point <pageSetup r:id=...> at the printer settings relationship."""
    sheet_xml = _declare_r(sheet_xml)
    setup = re.search(r"<pageSetup\b[^>]*?(/?)>", sheet_xml)
    if setup:
        tag = setup.group(0)
        tag = re.sub(r'\s+r:id="[^"]*"', "", tag)
        tag = re.sub(r"\s*(/?)>$", rf' r:id="{rel_id}"\1>', tag)
        return sheet_xml[:setup.start()] + tag + sheet_xml[setup.end():]
    margins = re.search(r"<pageMargins\b[^>]*/>", sheet_xml)
    if not margins:
        raise ValueError("worksheet without <pageMargins>: cannot attach printer settings")
    element = f'<pageSetup r:id="{rel_id}"/>'
    return sheet_xml[:margins.end()] + element + sheet_xml[margins.end():]


# Elements that follow <drawing> in a worksheet (ECMA-376, CT_Worksheet).
def _after(name: str) -> set[str]:
    """Worksheet elements that follow ``name`` (ECMA-376, CT_Worksheet).
    ``mc:AlternateContent`` wraps oleObjects and controls in files written by
    Excel 2010+."""
    order = elements.SHEET_ORDER
    result = set(order[order.index(name) + 1:])
    if order.index(name) < order.index("oleObjects"):
        result.add("AlternateContent")
    return result


_AFTER_DRAWING = _after("drawing")


def _link_drawing(sheet_xml: str, rel_id: str) -> str:
    return insert_child(_declare_r(sheet_xml), f'<drawing r:id="{rel_id}"/>', _AFTER_DRAWING)


def _free_part(parts: dict[str, bytes], pattern: str) -> str:
    number = 1
    while pattern.format(number) in parts:
        number += 1
    return pattern.format(number)


def _add_override(parts: dict[str, bytes], part: str, content_type: str) -> None:
    types = parts["[Content_Types].xml"].decode("utf-8")
    override = f'<Override PartName="/{part}" ContentType="{content_type}"/>'
    parts["[Content_Types].xml"] = types.replace("</Types>", override + "</Types>", 1).encode("utf-8")


def _add_sheet_relationship(parts: dict[str, bytes], sheet_path: str, rel_type: str, part: str,
                            external: bool = False) -> str:
    """``part``: the part linked, or the target itself when ``external``."""
    rels_path = get_rels_path(sheet_path)
    rels_xml = parts[rels_path].decode("utf-8") if rels_path in parts else _RELATIONSHIPS_EMPTY
    target = part if external else posixpath.relpath(part, posixpath.dirname(sheet_path))
    rels_xml, rel_id = _add_relationship(rels_xml, rel_type, target, external)
    parts[rels_path] = rels_xml.encode("utf-8")
    return rel_id


def _add_printer_settings(parts, sheet_paths, settings: dict[str, bytes]) -> None:
    for sheet_name, content in sorted(settings.items()):
        sheet_path = sheet_paths.get(sheet_name)
        if sheet_path is None:
            raise ValueError(f"no sheet named {sheet_name!r} for printer settings")
        part = _free_part(parts, "xl/printerSettings/printerSettings{}.bin")
        parts[part] = content
        rel_id = _add_sheet_relationship(parts, sheet_path, PRINTER_SETTINGS_REL, part)
        parts[sheet_path] = _link_page_setup(parts[sheet_path].decode("utf-8"), rel_id).encode("utf-8")
        _add_override(parts, part, PRINTER_SETTINGS_TYPE)


_IMAGE_TYPES = {
    "png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg", "gif": "image/gif", "bmp": "image/bmp",
    "tif": "image/tiff", "tiff": "image/tiff", "emf": "image/x-emf", "wmf": "image/x-wmf",
    "svg": "image/svg+xml", "wdp": "image/vnd.ms-photo", "vml": VML_TYPE,
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "xlsm": "application/vnd.ms-excel.sheet.macroEnabled.12",
    "xlsb": "application/vnd.ms-excel.sheet.binary.macroEnabled.12",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
}


def _ensure_default(parts: dict[str, bytes], extension: str) -> None:
    types = parts["[Content_Types].xml"].decode("utf-8")
    if re.search(rf'<Default\b[^>]*Extension="{re.escape(extension)}"', types, re.I):
        return
    content_type = _IMAGE_TYPES.get(extension.lower(), "application/octet-stream")
    default = f'<Default Extension="{extension}" ContentType="{content_type}"/>'
    types = re.sub(r"(<Types\b[^>]*>)", lambda m: m.group(1) + default, types, count=1)
    parts["[Content_Types].xml"] = types.encode("utf-8")


def _add_diagram_part(parts, rel: dict, diagrams: dict[str, bytes], media: dict[str, bytes], sheet_name: str) -> str:
    """Write a SmartArt part with the pictures it uses; return its name."""
    _, stem, content_type = DIAGRAM_KINDS[rel["type"]]
    if rel["file"] not in diagrams:
        raise ValueError(f"Sheet '{sheet_name}': missing file diagrams/{rel['file']} of a SmartArt diagram")
    folder = "webextensions" if rel["type"] == "webextension" else "diagrams"
    part = _free_part(parts, f"xl/{folder}/{stem}{{}}.xml")
    parts[part] = diagrams[rel["file"]]
    _add_override(parts, part, content_type)
    pictures = rel.get("rels") or {}
    if pictures:
        lines = []
        for rel_id, picture in sorted(pictures.items()):
            if picture not in media:
                raise ValueError(f"Sheet '{sheet_name}': missing picture media/{picture} of a SmartArt diagram")
            target = posixpath.relpath(_add_media_part(parts, media[picture], picture), posixpath.dirname(part))
            lines.append(f'<Relationship Id="{escape_attribute(rel_id)}" Type="{IMAGE_REL}" Target="{escape_attribute(target)}"/>')
        parts[get_rels_path(part)] = _RELATIONSHIPS_EMPTY.replace(
            "</Relationships>", "".join(lines) + "</Relationships>").encode("utf-8")
    return part


CHART_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"


def _add_shapes(parts, sheet_paths, drawings, shapes: dict[str, list[dict]],
                media: dict[str, bytes], diagrams: dict[str, bytes] | None = None,
                chart_parts: dict[str, bytes] | None = None) -> None:
    media_parts: dict[str, str] = {}
    for sheet_name, sheet_shapes in sorted(shapes.items()):
        if not sheet_shapes:
            continue
        sheet_path = sheet_paths.get(sheet_name)
        if sheet_path is None:
            raise ValueError(f"no sheet named {sheet_name!r} for shapes")
        if sheet_name in drawings:
            part = drawings[sheet_name][0]
        else:
            part = _free_part(parts, "xl/drawings/drawing{}.xml")
            parts[part] = EMPTY_DRAWING.encode("utf-8")
            rel_id = _add_sheet_relationship(parts, sheet_path, DRAWING_REL, part)
            parts[sheet_path] = _link_drawing(parts[sheet_path].decode("utf-8"), rel_id).encode("utf-8")
            _add_override(parts, part, DRAWING_TYPE)

        rels_path = get_rels_path(part)
        rels_xml = parts[rels_path].decode("utf-8") if rels_path in parts else _RELATIONSHIPS_EMPTY
        placed = []
        for shape in sheet_shapes:
            mapping = {}
            data_parts = []
            for old_id, rel in (shape.get("rels") or {}).items():
                if rel.get("external"):
                    target, external = rel["target"], True
                elif "target" in rel:  # a link to a place in the workbook
                    target, external = rel["target"], False
                elif rel.get("type") == "chart":  # a chart openpyxl cannot read, as it was
                    if rel["file"] not in (chart_parts or {}):
                        raise ValueError(f"Sheet '{sheet_name}': missing file charts/{rel['file']} of a chart")
                    chart_part = _free_part(parts, "xl/charts/chart{}.xml")
                    parts[chart_part] = chart_parts[rel["file"]]
                    _add_override(parts, chart_part, CHART_TYPE)
                    _write_chart_rels(parts, chart_part, rel.get("rels") or {}, chart_parts, media, sheet_name)
                    target, external = posixpath.relpath(chart_part, posixpath.dirname(part)), False
                elif rel.get("type") in DIAGRAM_KINDS:
                    diagram_part = _add_diagram_part(parts, rel, diagrams, media, sheet_name)
                    if rel["type"] == "diagramData":
                        data_parts.append(diagram_part)
                    target, external = posixpath.relpath(diagram_part, posixpath.dirname(part)), False
                else:
                    name = rel["file"]
                    if name not in media:
                        raise ValueError(f"Sheet '{sheet_name}': missing image file media/{name} of a shape")
                    if name not in media_parts:
                        extension = posixpath.splitext(name)[1].lstrip(".") or "png"
                        media_part = _free_part(parts, "xl/media/image{}." + extension)
                        parts[media_part] = media[name]
                        _ensure_default(parts, extension)
                        media_parts[name] = media_part
                    target = posixpath.relpath(media_parts[name], posixpath.dirname(part))
                    external = False
                rel_type = DIAGRAM_KINDS[rel["type"]][0] if rel.get("type") in DIAGRAM_KINDS else full_type(rel["type"])
                rels_xml, mapping[old_id] = _add_relationship(rels_xml, rel_type, target, external)
            for data_part in data_parts:  # it names the cached drawing by a relationship of this drawing
                data = parts[data_part].decode("utf-8")
                data = re.sub(r'(<(?:\w+:)?dataModelExt\b[^>]*\brelId=")([^"]*)"',
                              lambda m: f'{m.group(1)}{mapping.get(m.group(2), m.group(2))}"', data)
                parts[data_part] = data.encode("utf-8")
            placed.append((rewrite_rel_ids(shape["xml"], mapping), shape.get("layer")))
        if rels_xml != _RELATIONSHIPS_EMPTY:
            parts[rels_path] = rels_xml.encode("utf-8")
        parts[part] = add_to_drawing(parts[part].decode("utf-8"), placed).encode("utf-8")


_CHART_PART_TYPES = {
    "chartStyle": "application/vnd.ms-office.chartstyle+xml",
    "chartColorStyle": "application/vnd.ms-office.chartcolorstyle+xml",
    "chartUserShapes": "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml",
    "themeOverride": "application/vnd.openxmlformats-officedocument.themeOverride+xml",
}
_CHART_PART_NAMES = {
    "chartStyle": "xl/charts/style{}.xml",
    "chartColorStyle": "xl/charts/colors{}.xml",
    "chartUserShapes": "xl/drawings/drawing{}.xml",
    "themeOverride": "xl/theme/themeOverride{}.xml",
}
_CHART_REF = re.compile(r"<(?:\w+:)?chart\b[^>]*?\br:id=\"([^\"]+)\"")


def _resolve(source: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(source), target))


def _add_chart_sources(parts, sheet_paths, drawings, charts: dict[str, list[dict]],
                       chart_parts: dict[str, bytes], media: dict[str, bytes]) -> None:
    """Replace the charts openpyxl wrote by the chart XML as exported, with the
    parts it uses (style, colors, shapes, embedded data, pictures)."""
    for sheet_name, sheet_charts in sorted(charts.items()):
        if not sheet_charts or sheet_name not in drawings:
            continue
        drawing = drawings[sheet_name][0]
        drawing_rels = get_rels_path(drawing)
        if drawing_rels not in parts:
            continue
        targets = {rel.get("Id"): rel.get("Target") for rel in ElementTree.fromstring(parts[drawing_rels])}
        # openpyxl numbers the charts as they are listed, and writes them by the kind of their anchor.
        rel_ids = sorted(_CHART_REF.findall(parts[drawing].decode("utf-8")), key=lambda rel_id: int(rel_id[3:]))
        for chart, rel_id in zip(sheet_charts, [rel_id for rel_id in rel_ids if rel_id in targets]):
            if chart.get("frame"):
                _write_chart_frame(parts, drawing, chart, rel_id, media, sheet_name)
            part = _resolve(drawing, targets[rel_id])
            if part not in parts or not chart.get("xml"):
                continue
            parts[part] = chart["xml"].encode("utf-8")
            _write_chart_rels(parts, part, chart.get("rels") or {}, chart_parts, media, sheet_name)


_GRAPHIC_REF = re.compile(r"<(?:\w+:)?(?:chart|blip)\b[^>]*?\br:(?:id|embed)=\"rId(\d+)\"")


def _order_graphics(parts, drawings, layers: dict[str, list[int | None]]) -> None:
    """Put the pictures and charts openpyxl wrote in the order of their
    layers (``{sheet name: [layer, ...]}``, charts before pictures, as
    openpyxl numbers them); those without a layer go on top."""
    for sheet_name, sheet_layers in sorted(layers.items()):
        if all(layer is None for layer in sheet_layers) or sheet_name not in drawings:
            continue
        part = drawings[sheet_name][0]
        xml = parts[part].decode("utf-8")
        _, anchors = drawing_children(xml)

        def key(anchor: str) -> tuple[bool, int]:
            number = int(_GRAPHIC_REF.search(anchor).group(1))
            layer = sheet_layers[number - 1]
            return layer is None, layer or 0

        start, end = xml.index(anchors[0]), xml.rindex("</")
        parts[part] = (xml[:start] + "".join(sorted(anchors, key=key)) + xml[end:]).encode("utf-8")


def _write_chart_frame(parts, drawing: str, chart: dict, rel_id: str, media: dict[str, bytes],
                       sheet_name: str) -> None:
    """Put the frame of a chart as exported (its name, alternative text,
    hyperlink...) in place of the one openpyxl wrote."""
    rels_path = get_rels_path(drawing)
    rels_xml = parts[rels_path].decode("utf-8")
    mapping = {}
    for old_id, rel in (chart.get("frameRels") or {}).items():
        if "file" in rel:
            if rel["file"] not in media:
                raise ValueError(f"Sheet '{sheet_name}': missing image file media/{rel['file']} of a chart")
            extension = posixpath.splitext(rel["file"])[1].lstrip(".") or "png"
            part = _free_part(parts, "xl/media/image{}." + extension)
            parts[part] = media[rel["file"]]
            _ensure_default(parts, extension)
            target = posixpath.relpath(part, posixpath.dirname(drawing))
        else:
            target = rel["target"]
        rels_xml, mapping[old_id] = _add_relationship(rels_xml, full_type(rel["type"]), target,
                                                      bool(rel.get("external")))
    parts[rels_path] = rels_xml.encode("utf-8")
    xml = parts[drawing].decode("utf-8")
    anchor = next(a for a in drawing_children(xml)[1] if rel_id in _CHART_REF.findall(a))
    written = next(c for c in drawing_children(anchor)[1] if local_name(c) == "graphicFrame")
    frame = write_frame(chart["frame"], int(rel_id[3:]), rel_id, mapping)
    parts[drawing] = xml.replace(anchor, anchor.replace(written, frame, 1), 1).encode("utf-8")


def _write_chart_rels(parts, part: str, rels: dict[str, dict], chart_parts: dict[str, bytes],
                      media: dict[str, bytes], sheet_name: str) -> None:
    """Write the parts a chart uses (style, colors, shapes, embedded data,
    pictures...), those that they use, and its relationships."""
    if not rels:
        return
    entries = []
    for rel_id, rel in sorted(rels.items()):
        kind = rel["type"]
        rel_type = CHART_RELS.get(kind) or full_type(kind)
        if rel.get("external"):
            entries.append(f'<Relationship Id="{escape_attribute(rel_id)}" Type="{escape_attribute(rel_type)}" '
                           f'Target="{escape_attribute(rel["target"])}" TargetMode="External"/>')
            continue
        name = rel["file"]
        store = media if kind == "image" else chart_parts
        if name not in store:
            folder = "media" if kind == "image" else "charts"
            raise ValueError(f"Sheet '{sheet_name}': missing file {folder}/{name} of a chart")
        extension = posixpath.splitext(name)[1].lstrip(".") or "xml"
        if kind == "image":
            target_part = _free_part(parts, "xl/media/image{}." + extension)
        elif kind == "package":
            target_part = _free_part(parts, "xl/embeddings/Microsoft_Excel_Worksheet{}." + extension)
        elif kind in _CHART_PART_NAMES:
            target_part = _free_part(parts, _CHART_PART_NAMES[kind])
        else:
            wanted = rel.get("part") or f"xl/charts/part1.{extension}"
            target_part = wanted if wanted not in parts else _free_part(parts, _PART_STEM.sub(r"{}\1", wanted))
        parts[target_part] = store[name]
        content_type = _CHART_PART_TYPES.get(kind) or rel.get("contentType")
        if content_type:
            _add_override(parts, target_part, content_type)
        else:
            _ensure_default(parts, extension)
        _write_chart_rels(parts, target_part, rel.get("rels") or {}, chart_parts, media, sheet_name)
        target = posixpath.relpath(target_part, posixpath.dirname(part))
        entries.append(f'<Relationship Id="{escape_attribute(rel_id)}" Type="{escape_attribute(rel_type)}" '
                       f'Target="{escape_attribute(target)}"/>')
    parts[get_rels_path(part)] = _RELATIONSHIPS_EMPTY.replace(
        "</Relationships>", "".join(entries) + "</Relationships>").encode("utf-8")


def _add_extensions(parts, sheet_paths, sheet_extensions: dict[str, list[dict]],
                    cf_ids: dict[str, dict[str, str]], extension_parts: dict[str, bytes]) -> None:
    for sheet_name in sorted(set(sheet_extensions) | set(cf_ids)):
        exts = sheet_extensions.get(sheet_name) or []
        ids = cf_ids.get(sheet_name) or {}
        if not exts and not ids:
            continue
        sheet_path = sheet_paths.get(sheet_name)
        if sheet_path is None:
            raise ValueError(f"no sheet named {sheet_name!r} for extensions")
        exts = _add_linked_parts(parts, sheet_path, exts, extension_parts)
        xml = parts[sheet_path].decode("utf-8")
        parts[sheet_path] = extensions.write_sheet(xml, exts, ids).encode("utf-8")


def _add_linked_elements(parts, sheet_paths, linked: dict[str, list[dict]], store: dict[str, bytes]) -> None:
    for sheet_name, entries in sorted(linked.items()):
        sheet_path = sheet_paths.get(sheet_name)
        if not entries or sheet_path is None:
            continue
        entries = _add_linked_parts(parts, sheet_path, entries, store)
        xml = _declare_r(parts[sheet_path].decode("utf-8"))
        parts[sheet_path] = elements.write(xml, [e["xml"] for e in entries], elements.SHEET_ORDER).encode("utf-8")


def _add_sheet_xml(parts, sheet_paths, sheet_elements: dict[str, list[str]],
                   cell_metadata: dict[str, dict[str, dict[str, int]]], metadata: str | None) -> None:
    for sheet_name in sorted(set(sheet_elements) | set(cell_metadata)):
        if not sheet_elements.get(sheet_name) and not cell_metadata.get(sheet_name):
            continue
        sheet_path = sheet_paths.get(sheet_name)
        if sheet_path is None:
            raise ValueError(f"no sheet named {sheet_name!r} for sheet elements or cell metadata")
        xml = parts[sheet_path].decode("utf-8")
        if cell_metadata.get(sheet_name):
            xml = extensions.write_cell_metadata(xml, cell_metadata[sheet_name])
        if sheet_elements.get(sheet_name):
            xml = elements.write(xml, sheet_elements[sheet_name], elements.SHEET_ORDER)
        parts[sheet_path] = xml.encode("utf-8")
    if metadata:
        part = "xl/metadata.xml"
        parts[part] = metadata.encode("utf-8")
        _add_sheet_relationship(parts, "xl/workbook.xml", extensions.METADATA_REL, part)
        _add_override(parts, part, extensions.METADATA_TYPE)


def _add_backgrounds(parts, sheet_paths, backgrounds: dict[str, str], media: dict[str, bytes]) -> None:
    for sheet_name, name in sorted(backgrounds.items()):
        if not name:
            continue
        sheet_path = sheet_paths.get(sheet_name)
        if sheet_path is None:
            raise ValueError(f"no sheet named {sheet_name!r} for a background picture")
        if name not in media:
            raise ValueError(f"Sheet '{sheet_name}': missing background picture media/{name}")
        extension = posixpath.splitext(name)[1].lstrip(".") or "png"
        part = _free_part(parts, "xl/media/image{}." + extension)
        parts[part] = media[name]
        _ensure_default(parts, extension)
        rel_id = _add_sheet_relationship(parts, sheet_path, IMAGE_REL, part)
        after = _after("picture")
        xml = insert_child(_declare_r(parts[sheet_path].decode("utf-8")), f'<picture r:id="{rel_id}"/>', after)
        parts[sheet_path] = xml.encode("utf-8")


def _add_header_footer_pictures(parts, sheet_paths, pictures: dict[str, dict], media: dict[str, bytes]) -> None:
    for sheet_name, data in sorted(pictures.items()):
        if not data:
            continue
        sheet_path = sheet_paths.get(sheet_name)
        if sheet_path is None:
            raise ValueError(f"no sheet named {sheet_name!r} for header/footer pictures")
        part = _free_part(parts, "xl/drawings/vmlDrawingHF{}.vml")
        rels_xml = _RELATIONSHIPS_EMPTY
        mapping = {}
        for old_id, rel in sorted((data.get("rels") or {}).items()):
            name = rel["file"]
            if name not in media:
                raise ValueError(f"Sheet '{sheet_name}': missing header/footer picture media/{name}")
            extension = posixpath.splitext(name)[1].lstrip(".") or "png"
            media_part = _free_part(parts, "xl/media/image{}." + extension)
            parts[media_part] = media[name]
            _ensure_default(parts, extension)
            target = posixpath.relpath(media_part, posixpath.dirname(part))
            rels_xml, mapping[old_id] = _add_relationship(rels_xml, full_type(rel["type"]), target)
        xml = _VML_REL.sub(lambda m: f'{m.group(1)}="{mapping.get(m.group(2), m.group(2))}"', data["xml"])
        parts[part] = xml.encode("utf-8")
        if mapping:
            parts[get_rels_path(part)] = rels_xml.encode("utf-8")
        _ensure_default(parts, "vml")
        rel_id = _add_sheet_relationship(parts, sheet_path, VML_REL, part)
        after = _after("legacyDrawingHF")
        xml = insert_child(_declare_r(parts[sheet_path].decode("utf-8")), f'<legacyDrawingHF r:id="{rel_id}"/>',
                           after)
        parts[sheet_path] = xml.encode("utf-8")


VML_DEFAULT_PART = "xl/drawings/vmlDrawing{}.vml"


def _add_activex(parts, sheet_path: str, rel: dict, files: dict[str, bytes]) -> str:
    """Write an ActiveX control's part and its binary data; return the part."""
    if rel["file"] not in files:
        raise ValueError(f"missing file embeddings/{rel['file']} of an ActiveX control")
    extension = posixpath.splitext(rel["file"])[1].lstrip(".") or "xml"
    part = _free_part(parts, "xl/activeX/activeX{}." + extension)
    parts[part] = files[rel["file"]]
    _add_override(parts, part, controls.ACTIVEX_TYPE)
    lines = []
    for rel_id, name in sorted((rel.get("rels") or {}).items()):
        if name not in files:
            raise ValueError(f"missing file embeddings/{name} of an ActiveX control")
        binary = _free_part(parts, "xl/activeX/activeX{}.bin")
        parts[binary] = files[name]
        _add_override(parts, binary, controls.ACTIVEX_BINARY_TYPE)
        lines.append(f'<Relationship Id="{escape_attribute(rel_id)}" Type="{controls.ACTIVEX_BINARY_REL}" '
                     f'Target="{escape_attribute(posixpath.relpath(binary, posixpath.dirname(part)))}"/>')
    if lines:
        parts[get_rels_path(part)] = _RELATIONSHIPS_EMPTY.replace(
            "</Relationships>", "".join(lines) + "</Relationships>").encode("utf-8")
    return part


def _add_form_controls(parts, sheet_paths, form_controls: dict[str, dict], embeddings: dict[str, bytes],
                       media: dict[str, bytes]) -> None:
    for sheet_name, data in sorted(form_controls.items()):
        if not data:
            continue
        sheet_path = sheet_paths.get(sheet_name)
        if sheet_path is None:
            raise ValueError(f"no sheet named {sheet_name!r} for form controls")
        mapping = {}
        for old_id, xml in sorted((data.get("props") or {}).items()):
            part = _free_part(parts, "xl/ctrlProps/ctrlProp{}.xml")
            parts[part] = xml.encode("utf-8")
            _add_override(parts, part, controls.CTRL_PROP_TYPE)
            mapping[old_id] = _add_sheet_relationship(parts, sheet_path, controls.CTRL_PROP_REL, part)
        for old_id, rel in sorted((data.get("rels") or {}).items()):
            if rel["type"] == "image":
                if rel["file"] not in media:
                    raise ValueError(f"Sheet '{sheet_name}': missing picture media/{rel['file']} of a control")
                part = _add_media_part(parts, media[rel["file"]], rel["file"])
                mapping[old_id] = _add_sheet_relationship(parts, sheet_path, IMAGE_REL, part)
            else:
                part = _add_activex(parts, sheet_path, rel, embeddings)
                mapping[old_id] = _add_sheet_relationship(parts, sheet_path, controls.ACTIVEX_REL, part)
        sheet_xml = _declare_r(parts[sheet_path].decode("utf-8"))
        sheet_xml = insert_child(sheet_xml, controls.rewrite_rel_ids(data["xml"], mapping), _after("controls"))
        parts[sheet_path] = sheet_xml.encode("utf-8")
        _add_vml_shapes(parts, sheet_path, data["vml"], controls.shape_ids(data["xml"]), data.get("vmlRels") or {},
                        media)


def _add_loose_vml(parts, sheet_paths, loose: dict[str, dict], media: dict[str, bytes]) -> None:
    for sheet_name, data in sorted(loose.items()):
        if not data or not data.get("vml"):
            continue
        sheet_path = sheet_paths.get(sheet_name)
        if sheet_path is None:
            raise ValueError(f"no sheet named {sheet_name!r} for its legacy shapes")
        _add_vml_shapes(parts, sheet_path, data["vml"], controls.vml_ids(data["vml"]), data.get("vmlRels") or {},
                        media)


def _add_media_part(parts, content: bytes, name: str, pattern: str = "xl/media/image{}.") -> str:
    extension = posixpath.splitext(name)[1].lstrip(".") or "png"
    part = _free_part(parts, pattern + extension)
    parts[part] = content
    _ensure_default(parts, extension)
    return part


def _add_vml_shapes(parts, sheet_path: str, shapes: list[str], ids: set[str], pictures: dict[str, str],
                    media: dict[str, bytes]) -> None:
    """Add VML shapes to the sheet's legacy drawing (created if needed);
    ``pictures``: ``{relationship id: media name}`` the shapes refer to."""
    sheet_xml = parts[sheet_path].decode("utf-8")
    legacy = _LEGACY.search(sheet_xml)
    rels_path = get_rels_path(sheet_path)
    targets = ({rel.get("Id"): rel.get("Target") for rel in ElementTree.fromstring(parts[rels_path])}
               if rels_path in parts else {})
    if legacy and legacy.group(1) in targets:
        vml_part = _resolve(sheet_path, targets[legacy.group(1)])
        vml = parts[vml_part].decode("utf-8")
    else:
        vml_part = _free_part(parts, VML_DEFAULT_PART)
        vml = None
        _ensure_default(parts, "vml")
        rel_id = _add_sheet_relationship(parts, sheet_path, VML_REL, vml_part)
        sheet_xml = insert_child(_declare_r(sheet_xml), f'<legacyDrawing r:id="{rel_id}"/>', _after("legacyDrawing"))
        parts[sheet_path] = sheet_xml.encode("utf-8")
    if pictures:
        vml_rels_path = get_rels_path(vml_part)
        rels_xml = parts[vml_rels_path].decode("utf-8") if vml_rels_path in parts else _RELATIONSHIPS_EMPTY
        mapping = {}
        for old_id, name in sorted(pictures.items()):
            if name not in media:
                raise ValueError(f"missing picture media/{name} of a VML shape")
            target = posixpath.relpath(_add_media_part(parts, media[name], name), posixpath.dirname(vml_part))
            rels_xml, mapping[old_id] = _add_relationship(rels_xml, IMAGE_REL, target)
        parts[vml_rels_path] = rels_xml.encode("utf-8")
        shapes = [controls.rewrite_vml_rel_ids(shape, mapping) for shape in shapes]
    parts[vml_part] = controls.add_to_vml(vml, shapes, ids).encode("utf-8")


_EMBEDDING_TYPES = {"bin": "application/vnd.openxmlformats-officedocument.oleObject"}


def _add_ole_objects(parts, sheet_paths, ole_objects: dict[str, dict], embeddings: dict[str, bytes],
                     media: dict[str, bytes]) -> None:
    for sheet_name, data in sorted(ole_objects.items()):
        if not data:
            continue
        sheet_path = sheet_paths.get(sheet_name)
        if sheet_path is None:
            raise ValueError(f"no sheet named {sheet_name!r} for embedded objects")
        mapping = {}
        for old_id, rel in sorted((data.get("rels") or {}).items()):
            if rel.get("external"):
                rels_path = get_rels_path(sheet_path)
                rels_xml = parts[rels_path].decode("utf-8") if rels_path in parts else _RELATIONSHIPS_EMPTY
                rels_xml, mapping[old_id] = _add_relationship(rels_xml, controls.OLE_RELS["oleObject"], rel["target"],
                                                              external=True)
                parts[rels_path] = rels_xml.encode("utf-8")
                continue
            kind, name = rel["type"], rel["file"]
            store = media if kind == "image" else embeddings
            if name not in store:
                folder = "media" if kind == "image" else "embeddings"
                raise ValueError(f"Sheet '{sheet_name}': missing file {folder}/{name} of an embedded object")
            if kind == "image":
                part = _add_media_part(parts, store[name], name)
            else:
                extension = posixpath.splitext(name)[1].lstrip(".") or "bin"
                part = _free_part(parts, "xl/embeddings/oleObject{}." + extension)
                parts[part] = store[name]
                if extension.lower() in _EMBEDDING_TYPES:
                    _add_override(parts, part, _EMBEDDING_TYPES[extension.lower()])
                else:
                    _ensure_default(parts, extension)
            mapping[old_id] = _add_sheet_relationship(parts, sheet_path, controls.OLE_RELS[kind], part)
        sheet_xml = _declare_r(parts[sheet_path].decode("utf-8"))
        sheet_xml = insert_child(sheet_xml, controls.rewrite_rel_ids(data["xml"], mapping), _after("oleObjects"))
        parts[sheet_path] = sheet_xml.encode("utf-8")
        _add_vml_shapes(parts, sheet_path, data["vml"], controls.shape_ids(data["xml"]),
                        data.get("vmlRels") or {}, media)


def _add_rich_data(parts, entries: list[dict], files: dict[str, str], media: dict[str, bytes]) -> None:
    for entry in entries:
        name = entry["file"]
        if name not in files:
            raise ValueError(f"missing file richData/{name}")
        part = RICH_DATA_DIR + name
        parts[part] = files[name].encode("utf-8")
        _add_override(parts, part, entry["contentType"])
        _add_sheet_relationship(parts, "xl/workbook.xml", entry["type"], part)
        rels = entry.get("rels") or {}
        if not rels:
            continue
        lines = []
        for rel_id, picture in sorted(rels.items()):
            if picture not in media:
                raise ValueError(f"missing picture media/{picture} of richData/{name}")
            extension = posixpath.splitext(picture)[1].lstrip(".") or "png"
            media_part = _free_part(parts, "xl/media/image{}." + extension)
            parts[media_part] = media[picture]
            _ensure_default(parts, extension)
            target = posixpath.relpath(media_part, posixpath.dirname(part))
            lines.append(f'<Relationship Id="{escape_attribute(rel_id)}" Type="{IMAGE_REL}" Target="{escape_attribute(target)}"/>')
        parts[get_rels_path(part)] = _RELATIONSHIPS_EMPTY.replace(
            "</Relationships>", "".join(lines) + "</Relationships>").encode("utf-8")


def _outline_levels(parts, sheet_paths, levels: dict[str, dict[str, int]]) -> None:
    """openpyxl computes outlineLevelCol from the columns; keep the stored one."""
    for sheet_name, values in sorted(levels.items()):
        sheet_path = sheet_paths.get(sheet_name)
        if not values or sheet_path not in parts:
            continue
        xml = parts[sheet_path].decode("utf-8")
        found = re.search(r"<(?:\w+:)?sheetFormatPr\b[^>]*?/?>", xml)
        if not found:
            continue
        tag = found.group(0)
        for name, value in values.items():
            tag = re.sub(rf'\s{name}="[^"]*"', "", tag)
            end = len(tag) - (2 if tag.endswith("/>") else 1)
            tag = f'{tag[:end].rstrip()} {name}="{value}"{tag[end:]}'
        parts[sheet_path] = (xml[:found.start()] + tag + xml[found.end():]).encode("utf-8")


def read_table_extensions(path) -> dict[str, str]:
    """``{table name: <extLst>}`` of the tables (their alternative text...),
    which openpyxl drops."""
    result = {}
    with zipfile.ZipFile(path) as archive:
        for part in archive.namelist():
            if not re.match(r"xl/tables/[^/]+\.xml$", part):
                continue
            xml = archive.read(part).decode("utf-8", errors="replace")
            try:
                root, children = split_children(xml)
            except (AttributeError, ValueError):
                continue
            name = re.search(r'\bdisplayName="([^"]*)"', root)
            found = [child for child in children if local_name(child) == "extLst"]
            if name and found:
                result[html.unescape(name.group(1))] = self_contained(found[0], root)
    return result


def _table_extensions(parts, extensions: dict[str, str]) -> None:
    """Put the kept ``<extLst>`` of tables back (it comes last in a table)."""
    if not extensions:
        return
    for part in [p for p in parts if p.startswith("xl/tables/") and p.endswith(".xml")]:
        xml = parts[part].decode("utf-8")
        root = re.search(r"<(?:\w+:)?table\b[^>]*>", xml)
        name = re.search(r'\bdisplayName="([^"]*)"', root.group(0)) if root else None
        extension = extensions.get(html.unescape(name.group(1))) if name else None
        end = re.search(r"</(?:\w+:)?table>\s*$", xml)
        if extension and end and not re.search(r"<(?:\w+:)?extLst\b", xml):
            parts[part] = (xml[:end.start()] + extension + xml[end.start():]).encode("utf-8")


def _table_ids(parts, ids: dict[str, str]) -> None:
    """openpyxl numbers tables 1, 2...; keep the ids they had."""
    for part in [p for p in parts if p.startswith("xl/tables/") and p.endswith(".xml")]:
        xml = parts[part].decode("utf-8")
        root = re.search(r"<(?:\w+:)?table\b[^>]*>", xml)
        name = re.search(r'\bdisplayName="([^"]*)"', root.group(0)) if root else None
        if not name or html.unescape(name.group(1)) not in ids:
            continue
        tag = re.sub(r'\bid="\d+"', f'id="{ids[html.unescape(name.group(1))]}"', root.group(0), count=1)
        parts[part] = (xml[:root.start()] + tag + xml[root.end():]).encode("utf-8")


_EMPTY_INLINE = re.compile(r'(<(?:\w+:)?c\b[^>]*\bt="inlineStr"[^>]*?)\s*/>')


def _empty_strings(parts, sheet_paths) -> None:
    """openpyxl writes a cell holding "" as an empty inline string without
    text, which reads back as an empty cell; give it its empty text."""
    for sheet_path in sheet_paths.values():
        if sheet_path.startswith("xl/worksheets/") and sheet_path in parts:
            xml = parts[sheet_path].decode("utf-8")
            fixed = _EMPTY_INLINE.sub(r"\1><is><t></t></is></c>", xml)
            if fixed != xml:
                parts[sheet_path] = fixed.encode("utf-8")


def _add_workbook_xml(parts, workbook_elements: list[str], workbook_extensions: list[dict],
                      extension_parts: dict[str, bytes]) -> None:
    if not workbook_elements and not workbook_extensions:
        return
    workbook_extensions = _add_linked_parts(parts, "xl/workbook.xml", workbook_extensions, extension_parts)
    xml = parts["xl/workbook.xml"].decode("utf-8")
    xml = elements.write(xml, workbook_elements, elements.WORKBOOK_ORDER)
    xml = extensions.write_sheet(xml, workbook_extensions, {})
    parts["xl/workbook.xml"] = xml.encode("utf-8")


def _add_threads(parts, sheet_paths, sheet_threads: dict[str, list[dict]], persons: list[dict]) -> None:
    for sheet_name, records in sorted(sheet_threads.items()):
        if not records:
            continue
        sheet_path = sheet_paths.get(sheet_name)
        if sheet_path is None:
            raise ValueError(f"no sheet named {sheet_name!r} for threaded comments")
        part = _free_part(parts, "xl/threadedComments/threadedComment{}.xml")
        parts[part] = threads.write_threads(records).encode("utf-8")
        _add_sheet_relationship(parts, sheet_path, threads.THREAD_REL, part)
        _add_override(parts, part, threads.THREAD_TYPE)
    if persons:
        part = "xl/persons/person.xml"
        parts[part] = threads.write_persons(persons).encode("utf-8")
        _add_sheet_relationship(parts, "xl/workbook.xml", threads.PERSON_REL, part)
        _add_override(parts, part, threads.PERSON_TYPE)


def _has_placeholders(path: Path) -> bool:
    with zipfile.ZipFile(path) as archive:
        return "xl/styles.xml" in archive.namelist() and PLACEHOLDER_URI.encode() in archive.read("xl/styles.xml")


def patch_package(path, printer_settings: dict[str, bytes] | None = None,
                  shapes: dict[str, list[dict]] | None = None, media: dict[str, bytes] | None = None,
                  sheet_extensions: dict[str, list[dict]] | None = None,
                  cf_ids: dict[str, dict[str, str]] | None = None,
                  sheet_threads: dict[str, list[dict]] | None = None,
                  persons: list[dict] | None = None,
                  sheet_elements: dict[str, list[str]] | None = None,
                  cell_metadata: dict[str, dict[str, dict[str, int]]] | None = None,
                  metadata: str | None = None,
                  workbook_elements: list[str] | None = None,
                  workbook_extensions: list[dict] | None = None,
                  backgrounds: dict[str, str] | None = None,
                  header_footer_pictures: dict[str, dict] | None = None,
                  charts: dict[str, list[dict]] | None = None,
                  chart_parts: dict[str, bytes] | None = None,
                  form_controls: dict[str, dict] | None = None,
                  vml_shapes: dict[str, dict] | None = None,
                  rich_data: list[dict] | None = None,
                  rich_data_files: dict[str, str] | None = None,
                  ole_objects: dict[str, dict] | None = None,
                  embeddings: dict[str, bytes] | None = None,
                  absent_properties: list[str] | None = None,
                  no_theme: bool = False,
                  theme_rels: dict[str, dict[str, Any]] | None = None,
                  vba: dict[str, bytes] | None = None,
                  custom_properties: list[str | None] | None = None,
                  filter_ids: dict[str, dict[str, Any]] | None = None,
                  empty_strings: bool = False,
                  outline_levels: dict[str, dict[str, int]] | None = None,
                  table_ids: dict[str, str] | None = None,
                  diagrams: dict[str, bytes] | None = None,
                  extension_parts: dict[str, bytes] | None = None,
                  sheet_ids: dict[str, int] | None = None,
                  kept_parts: dict[str, list[dict]] | None = None,
                  part_files: dict[str, bytes] | None = None,
                  linked_elements: dict[str, list[dict]] | None = None,
                  sheet_kinds: dict[str, str] | None = None,
                  macro_enabled_workbook: bool = False,
                  root_relationships: list[dict] | None = None,
                  chartsheet_elements: dict[str, list[str]] | None = None,
                  stylesheet_extensions: str | None = None,
                  extended_properties: dict[str, str] | None = None,
                  table_extensions: dict[str, str] | None = None,
                  cell_phonetics: dict[str, dict[str, str]] | None = None,
                  layers: dict[str, list[int | None]] | None = None) -> None:
    """Add what openpyxl does not write to a file it saved (in place).

    ``printer_settings``: ``{sheet name: bytes}``; ``shapes``: ``{sheet name:
    [shape, ...]}`` as exported (see :mod:`xlsx2txt.shapes`); ``media``: the
    pictures shapes refer to; ``sheet_extensions`` / ``cf_ids``: see
    :mod:`xlsx2txt.extensions`; ``sheet_threads`` / ``persons``: see
    :mod:`xlsx2txt.threads`; ``cell_metadata`` (``{sheet name: {cell: {"cm"/"vm": n}}}``)
    and ``metadata`` (the ``xl/metadata.xml`` part): see
    :mod:`xlsx2txt.extensions`; ``sheet_elements`` (``{sheet name: [XML]}``),
    ``workbook_elements`` (``[XML]``): see :mod:`xlsx2txt.elements`;
    ``workbook_extensions``: the workbook's ``<extLst>`` entries;
    ``backgrounds``: ``{sheet name: media name}`` of background
    pictures; ``header_footer_pictures``: ``{sheet name: {"xml": VML,
    "rels": {...}}}``; ``charts``: ``{sheet name: [chart, ...]}`` as exported
    (the chart XML replaces what openpyxl wrote) with ``chart_parts``, the
    files they use; ``form_controls``: ``{sheet name: {"xml", "props",
    "vml"}}`` (see :mod:`xlsx2txt.controls`); ``vml_shapes``: ``{sheet name:
    {"vml", "vmlRels"}}``, other shapes of the legacy drawing; ``rich_data``: the
    ``xl/richData/`` parts (``[{"file", "type", "contentType", "rels"}]``)
    with ``rich_data_files``, their XML; ``ole_objects``: ``{sheet name:
    {"xml", "rels", "vml", "vmlRels"}}`` with ``embeddings``, the objects;
    ``absent_properties``: document properties openpyxl writes that the file
    did not have (``created``, ``modified``); ``no_theme``: the workbook had no
    theme (openpyxl always writes one); ``theme_rels``: the pictures it links
    (see :func:`read_theme`); ``vba``: the parts of the macros;
    ``custom_properties``: see :func:`_custom_property_values`;
    ``filter_ids``: see :func:`read_filter_ids`; ``empty_strings``: cells hold "";
    ``outline_levels``: ``{sheet name: {"outlineLevelRow"/"outlineLevelCol": n}}``;
    ``table_ids``: ``{table name: id}``; ``diagrams``: the
    SmartArt parts shapes refer to; ``extension_parts``: the parts extensions
    refer to (slicers, timelines); ``sheet_ids``: ``{sheet name: sheetId}``;
    ``kept_parts``: parts kept as they are
    (data connections, query tables, Power Query, XML maps, the data model,
    the thumbnail) by owner, with ``part_files``, their content;
    ``linked_elements``: ``{sheet name: [{"xml", "parts"}]}`` worksheet
    elements kept with the parts they refer to (``extension_parts``);
    ``sheet_kinds``: ``{sheet name: "macrosheet"/"intlMacrosheet"/"dialogsheet"}``
    Excel 4.0 macro sheets and Excel 5 dialog sheets (written as worksheets
    by openpyxl);
    ``macro_enabled_workbook``: store the workbook as macro-enabled without a
    VBA project;
    ``root_relationships``: ``[{"id", "type", "target"}]`` the package must
    have (openpyxl keeps only the first kind of ribbon customisation of a
    macro-enabled workbook);
    ``chartsheet_elements``: ``{chart sheet name: [XML fragment, ...]}``, put in
    place of what openpyxl writes;
    ``stylesheet_extensions``: the ``<extLst>`` of the styles part (custom
    slicer and timeline styles);
    ``extended_properties``: document properties of ``docProps/app.xml``
    openpyxl does not write (company, manager...; see ``EXTENDED_PROPERTIES``);
    ``table_extensions``: ``{table name: <extLst>}`` of tables (their
    alternative text);
    ``cell_phonetics``: ``{sheet name: {cell: XML}}`` phonetic guides of cell
    text (see :mod:`xlsx2txt.phonetic`);
    ``layers``: ``{sheet name: [layer, ...]}`` of the charts, then the
    pictures of a sheet (see :func:`xlsx2txt.drawings.set_layers`).
    """
    layers = {name: found for name, found in (layers or {}).items() if any(layer is not None for layer in found)}
    per_sheet = [shapes, sheet_extensions, cf_ids, sheet_threads, sheet_elements, cell_metadata, cell_phonetics,
                 backgrounds, header_footer_pictures, charts, form_controls, vml_shapes,
                 ole_objects, outline_levels, linked_elements, layers]
    whole = [printer_settings, persons, metadata, workbook_elements, workbook_extensions, rich_data,
             absent_properties, no_theme, theme_rels, vba, any(custom_properties or []), filter_ids, empty_strings, table_ids, sheet_ids, kept_parts,
             sheet_kinds, macro_enabled_workbook, root_relationships, chartsheet_elements, stylesheet_extensions,
             extended_properties is not None, table_extensions]
    path = Path(path)
    if not any(whole) and not any(any(m.values()) for m in per_sheet if m) and not _has_placeholders(path):
        return
    with zipfile.ZipFile(path) as source:
        parts = {info.filename: source.read(info.filename) for info in source.infolist()}
        sheet_paths = _sheet_paths(source)
        drawings = _sheet_drawings(source, set(parts))

    if "xl/styles.xml" in parts:  # kept extensions of cell formats (openpyxl_fixes) and of the part
        xml = restore_extensions(parts["xl/styles.xml"].decode("utf-8"))
        if stylesheet_extensions:
            xml = elements.write(xml, [stylesheet_extensions], ["extLst"])
        parts["xl/styles.xml"] = xml.encode("utf-8")
    # First: the printer settings are linked from a chart sheet's <pageSetup>.
    for sheet_name, fragments in sorted((chartsheet_elements or {}).items()):
        if fragments and sheet_paths.get(sheet_name) in parts:
            xml = parts[sheet_paths[sheet_name]].decode("utf-8")
            parts[sheet_paths[sheet_name]] = elements.replace(xml, fragments, elements.CHARTSHEET_ORDER).encode("utf-8")
    _add_printer_settings(parts, sheet_paths, printer_settings or {})
    _add_chart_sources(parts, sheet_paths, drawings, charts or {}, chart_parts or {}, media or {})
    _order_graphics(parts, drawings, layers)  # before the shapes, which go between them
    _add_shapes(parts, sheet_paths, drawings, shapes or {}, media or {}, diagrams or {}, chart_parts or {})
    _add_extensions(parts, sheet_paths, sheet_extensions or {}, cf_ids or {}, extension_parts or {})
    _add_threads(parts, sheet_paths, sheet_threads or {}, persons or [])
    _add_sheet_xml(parts, sheet_paths, sheet_elements or {}, cell_metadata or {}, metadata)
    _add_cell_phonetics(parts, sheet_paths, cell_phonetics or {})
    _add_workbook_xml(parts, workbook_elements or [], workbook_extensions or [], extension_parts or {})
    _add_backgrounds(parts, sheet_paths, backgrounds or {}, media or {})
    _add_header_footer_pictures(parts, sheet_paths, header_footer_pictures or {}, media or {})
    # Embedded objects first: <oleObjects> comes before <controls>.
    _add_ole_objects(parts, sheet_paths, ole_objects or {}, embeddings or {}, media or {})
    _add_form_controls(parts, sheet_paths, form_controls or {}, embeddings or {}, media or {})
    _add_rich_data(parts, rich_data or [], rich_data_files or {}, media or {})
    _remove_core_properties(parts, absent_properties or [])
    _add_extended_properties(parts, extended_properties or {})
    if no_theme:
        _remove_theme(parts)
    elif theme_rels:
        _add_theme_rels(parts, theme_rels, media or {})
    _add_vba_signature(parts, vba or {})
    if any(custom_properties or []):
        _custom_property_values(parts, custom_properties)
    if empty_strings:
        _empty_strings(parts, sheet_paths)
    _outline_levels(parts, sheet_paths, outline_levels or {})
    _table_ids(parts, table_ids or {})
    _table_extensions(parts, table_extensions or {})
    _set_sheet_ids(parts, sheet_ids or {})
    _add_kept_parts(parts, kept_parts or {}, part_files or {}, sheet_paths)
    _add_filter_ids(parts, sheet_paths, filter_ids or {})
    _add_root_relationships(parts, root_relationships or [])
    _add_linked_elements(parts, sheet_paths, linked_elements or {}, extension_parts or {})
    # After the parts kept as they are: they keep their names.
    _add_loose_vml(parts, sheet_paths, vml_shapes or {}, media or {})
    # Last: the sheets move to other parts.
    if sheet_kinds or macro_enabled_workbook:
        _sheet_kinds(parts, sheet_paths, sheet_kinds or {}, macro_enabled_workbook)

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as target_zip:
        # [Content_Types].xml first, as Office writes it.
        for name in ["[Content_Types].xml"] + [n for n in parts if n != "[Content_Types].xml"]:
            target_zip.writestr(name, parts[name])


def inject_printer_settings(path, settings: dict[str, bytes]) -> None:
    """Add printer settings to a file saved by openpyxl (in place)."""
    patch_package(path, printer_settings=settings)


def chart_name(content: bytes) -> str:
    """Content-addressed file name of a chart kept with the shapes."""
    return f"chart_{hashlib.sha256(content).hexdigest()[:16]}.xml"


def _drawing_shapes(archive: zipfile.ZipFile, names: set[str], drawing: str, control_ids: set[str] = frozenset(),
                    diagrams: dict[str, bytes] | None = None, chart_parts: dict[str, bytes] | None = None,
                    chart_media: dict[str, bytes] | None = None, keep_pictures: bool = False):
    """Shapes of a drawing (see shapes_from_drawing); ``chart_parts`` /
    ``chart_media`` receive the charts openpyxl cannot read, kept with the
    shapes, and the parts they use."""
    rels_path = get_rels_path(drawing)
    rels = {rel.Id: rel for rel in get_dependents(archive, rels_path)} if rels_path in names else {}
    xml = archive.read(drawing)
    chart_parts = {} if chart_parts is None else chart_parts
    chart_media = {} if chart_media is None else chart_media

    def keep_chart(part: str) -> dict | None:
        source, _ = chart_source(archive, names, part, chart_parts, chart_media)
        if source is None:
            return None
        content = source["xml"].encode("utf-8")
        chart_parts[chart_name(content)] = content
        entry = {"type": "chart", "file": chart_name(content)}
        if source["rels"]:
            entry["rels"] = source["rels"]
        return entry

    return shapes_from_drawing(xml.decode("utf-8", errors="replace"), rels, archive.read,
                               control_ids, diagrams, readable=drawing_readable(xml), keep_chart=keep_chart,
                               keep_pictures=keep_pictures)


def extract_shapes(path) -> tuple[dict[str, list[dict]], dict[str, bytes], dict[str, bytes], dict[str, bytes]]:
    """Return ``({sheet name: [shape, ...]}, {media name: bytes},
    {SmartArt part name: bytes}, {chart part name: bytes})``: charts
    openpyxl cannot read are kept with the shapes, and so are the pictures of
    a chart sheet."""
    result: dict[str, list[dict]] = {}
    media: dict[str, bytes] = {}
    diagrams: dict[str, bytes] = {}
    chart_parts: dict[str, bytes] = {}
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        sheet_paths = _sheet_paths(archive)
        for sheet_name, drawings in _sheet_drawings(archive, names).items():
            sheet_xml = archive.read(sheet_paths[sheet_name]).decode("utf-8", errors="replace")
            control_ids = _control_ids(_form_controls(archive, names, sheet_paths[sheet_name], sheet_xml)[0],
                                       _ole_objects(archive, names, sheet_paths[sheet_name], sheet_xml)[0])
            for drawing in drawings:
                shapes, _, shape_media = _drawing_shapes(archive, names, drawing, control_ids, diagrams,
                                                         chart_parts, media,
                                                         sheet_paths[sheet_name].startswith("xl/chartsheets/"))
                result.setdefault(sheet_name, []).extend(shapes)
                media.update(shape_media)
    return result, media, diagrams, chart_parts


def extract_sheet_extras(path, store: dict[str, bytes] | None = None) -> tuple[dict[str, dict], list[dict]]:
    """Extensions, conditional formatting links and threaded comments.

    Returns ``({worksheet name: {"extensions": [...], "cfIds": {...},
    "threadedComments": [...], "xmlElements": [...], "cellMetadata": {...},
    "background": (bytes, extension) | None, "headerFooterPictures": ({...},
    media) | None}},
    persons)``; for a chart sheet ``{"xmlElements", "background",
    "headerFooterPictures"}``. ``store``: receives the parts extensions refer to (slicers,
    timelines).
    """
    result: dict[str, dict] = {}
    persons: list[dict] = []
    store = {} if store is None else store
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        for sheet_name, sheet_path in _sheet_paths(archive).items():
            if sheet_path in names and sheet_path.startswith("xl/chartsheets/"):
                sheet_xml = archive.read(sheet_path).decode("utf-8")
                result[sheet_name] = {
                    "xmlElements": elements.read_chartsheet(sheet_xml)[0],
                    "background": _background(archive, names, sheet_path, sheet_xml),
                    "headerFooterPictures": _header_footer_pictures(archive, names, sheet_path, sheet_xml),
                }
                continue
            if sheet_path not in names or not sheet_path.startswith((*CELL_SHEETS, "xl/dialogsheets/")):
                continue
            sheet_xml = archive.read(sheet_path).decode("utf-8")
            keep = _extension_keeper(archive, names, sheet_path, store, set())
            exts, ids, _ = extensions.read_sheet(sheet_xml, keep)
            dialog = sheet_path.startswith("xl/dialogsheets/")
            linked_elements = _linked_elements(sheet_xml, keep, DIALOG_LINKED_ELEMENTS if dialog else LINKED_ELEMENTS)
            records = []
            rels_path = get_rels_path(sheet_path)
            if rels_path in names:
                for rel in get_dependents(archive, rels_path).find(threads.THREAD_REL):
                    if rel.target in names:
                        records.extend(threads.read_threads(archive.read(rel.target).decode("utf-8")))
            result[sheet_name] = {
                "background": _background(archive, names, sheet_path, sheet_xml),
                "headerFooterPictures": _header_footer_pictures(archive, names, sheet_path, sheet_xml),
                "formControls": _form_controls(archive, names, sheet_path, sheet_xml)[0],
                "vmlShapes": _loose_vml(archive, names, sheet_path, sheet_xml)[:2],
                "oleObjects": _ole_objects(archive, names, sheet_path, sheet_xml)[:3],
                "extensions": exts,
                "linkedElements": linked_elements,
                "cfIds": ids,
                "threadedComments": records,
                "xmlElements": elements.read(sheet_xml, elements.SHEET_KEPT)[0],
                "cellMetadata": extensions.read_cell_metadata(sheet_xml),
                "headerFooter": read_header_footer(sheet_xml),
                "commentShapes": _comment_shapes(archive, names, sheet_path, sheet_xml),
            }
        workbook_rels = "xl/_rels/workbook.xml.rels"
        if workbook_rels in names:
            for rel in get_dependents(archive, workbook_rels).find(threads.PERSON_REL):
                if rel.target in names:
                    persons.extend(threads.read_persons(archive.read(rel.target).decode("utf-8")))
    return result, persons


def extract_workbook_extras(path, store: dict[str, bytes] | None = None) -> dict[str, list]:
    """Workbook elements and ``<extLst>`` entries openpyxl drops (``store``:
    receives the parts the entries refer to, e.g. slicer caches)."""
    store = {} if store is None else store
    with zipfile.ZipFile(path) as archive:
        xml = archive.read("xl/workbook.xml").decode("utf-8")
        keep = _extension_keeper(archive, set(archive.namelist()), "xl/workbook.xml", store, set())
        return {
            "xmlElements": elements.read(xml, elements.WORKBOOK_KEPT)[0],
            "extensions": extensions.read_sheet(xml, keep)[0],
        }


def _keeps_metadata(xml: str) -> bool:
    """Cell metadata is kept unless it describes rich values (pictures in
    cells, rich data types), whose parts may not be exported; the values of
    CUBE functions (XLMDX) are described in the part itself."""
    return "XLRICHVALUE" not in xml


_SHEET_TAG = re.compile(r"<(?:\w+:)?sheet\b[^>]*>")


def sheet_ids(path) -> dict[str, int]:
    """``{sheet name: sheetId}`` when the ids are not 1, 2, 3... in order
    (slicer caches refer to sheets by id), else ``{}``."""
    with zipfile.ZipFile(path) as archive:
        xml = archive.read("xl/workbook.xml").decode("utf-8", errors="replace")
    ids = {}
    for tag in _SHEET_TAG.findall(xml):
        name = re.search(r'\bname="([^"]*)"', tag)
        sheet_id = re.search(r'\bsheetId="(\d+)"', tag)
        if name and sheet_id:
            ids[html.unescape(name.group(1))] = int(sheet_id.group(1))
    # (0 is none: Excel gives such sheets new ids)
    return ids if 0 not in ids.values() and list(ids.values()) != list(range(1, len(ids) + 1)) else {}


def listed_sheets(path) -> list[str]:
    """The names of the sheets ``xl/workbook.xml`` lists, in order."""
    with zipfile.ZipFile(path) as archive:
        xml = archive.read("xl/workbook.xml").decode("utf-8", errors="replace")
    names = (re.search(r'\bname="([^"]*)"', tag) for tag in _SHEET_TAG.findall(xml))
    return [html.unescape(name.group(1)) for name in names if name]


def sheet_states(path) -> dict[str, str]:
    """``{sheet name: "hidden"/"veryHidden"}`` of the sheets that are not
    visible (openpyxl reads it for worksheets only)."""
    with zipfile.ZipFile(path) as archive:
        xml = archive.read("xl/workbook.xml").decode("utf-8", errors="replace")
    states = {}
    for tag in _SHEET_TAG.findall(xml):
        name = re.search(r'\bname="([^"]*)"', tag)
        state = re.search(r'\bstate="([^"]*)"', tag)
        if name and state and state.group(1) != "visible":
            states[html.unescape(name.group(1))] = state.group(1)
    return states


def read_phonetics(path) -> dict[str, dict[str, dict]]:
    """``{sheet name: {"sheet": the sheet's own properties, "cells": {cell:
    phonetic guides}}}`` (see :mod:`xlsx2txt.phonetic`)."""
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        shared = next((rel.target for rel in get_dependents(archive, "xl/_rels/workbook.xml.rels")
                       if rel.Type.endswith("/sharedStrings") and rel.target in names), None) \
            if "xl/_rels/workbook.xml.rels" in names else None
        shared_xml = archive.read(shared) if shared else None
        if not (shared_xml and (b"rPh" in shared_xml or b"phoneticPr" in shared_xml)) and not any(
                phonetic.INLINE.search(archive.read(part).decode("utf-8", errors="replace"))
                for part in _sheet_paths(archive).values() if part in names):
            return {}
        sheets = {name: archive.read(part).decode("utf-8", errors="replace")
                  for name, part in _sheet_paths(archive).items() if part in names}
    found = phonetic.read(shared_xml, sheets)
    return {name: {"sheet": phonetic.sheet_props(sheets[name]), "cells": cells} for name, cells in found.items()}


def _add_cell_phonetics(parts, sheet_paths, cells: dict[str, dict[str, str]]) -> None:
    for sheet_name, fragments in sorted(cells.items()):
        if fragments and sheet_paths.get(sheet_name) in parts:
            xml = parts[sheet_paths[sheet_name]].decode("utf-8")
            parts[sheet_paths[sheet_name]] = phonetic.write(xml, fragments).encode("utf-8")


def _set_sheet_ids(parts, ids: dict[str, int]) -> None:
    if not ids or len(set(ids.values())) != len(ids):
        return
    xml = parts["xl/workbook.xml"].decode("utf-8")

    def tag(match: re.Match) -> str:
        name = re.search(r'\bname="([^"]*)"', match.group(0))
        new = ids.get(html.unescape(name.group(1))) if name else None
        return re.sub(r'\bsheetId="\d+"', f'sheetId="{new}"', match.group(0)) if new else match.group(0)
    parts["xl/workbook.xml"] = _SHEET_TAG.sub(tag, xml).encode("utf-8")


PIVOT_TABLE_REL = f"{REL_NS}/pivotTable"
PIVOT_CACHE_REL = f"{REL_NS}/pivotCacheDefinition"


def _ext_list(xml: str) -> str | None:
    root, children = split_children(xml)
    found = next((c for c in children if local_name(c) == "extLst"), None)
    if not found:
        return None
    if "Requires=" not in found and "Ignorable=" not in found:
        # Prefixes the extensions declare themselves are not taken from the
        # root, which may have them for something else (extensions of fields).
        alone = self_contained(found, re.sub(r"\sxmlns:[\w.-]+=(\"[^\"]*\"|'[^']*')", "", root))
        try:
            ElementTree.fromstring(alone)
            return alone
        except ElementTree.ParseError:
            pass
    return self_contained(found, root)


def read_pivots(path, sheets: set[str]) -> tuple[dict[str, list[dict[str, Any]]], list[dict[str, Any]]]:
    """The pivot tables of each sheet as stored: ``{sheet name: [{"content",
    "extLst", "cache": {"part", "id", "content", "records", "rels",
    "extLst"}}]}``. ``rels``: the links of a cache to its source in another
    file (``{id: {"type", "target", "external"}}``). The ``<extLst>`` of the
    parts (Excel 2010+ settings, the cache id slicers refer to) are kept
    apart, byte for byte. And the caches the workbook has without a pivot
    table (the data of cube functions), as in ``cache``. ``sheets``: the names
    of the sheets that are exported."""
    result: dict[str, list[dict[str, Any]]] = {}
    caches: dict[str, dict[str, Any]] = {}

    def ext_list(content: bytes) -> str | None:
        return _ext_list(content.decode("utf-8", errors="replace"))

    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        by_id = _cache_ids(archive, names)

        def cache_of(part: str, cache_id: str) -> dict[str, Any]:
            if part not in caches:
                content = archive.read(part)
                cache = {"part": part, "id": cache_id, "content": content, "records": None, "rels": {},
                         "extLst": ext_list(content)}
                for rel in _rels_of(archive, names, get_rels_path(part), part):
                    if rel.get("external"):
                        if not rel["id"]:  # nothing can refer to it (seen in a file of the Apache POI tests)
                            continue
                        cache["rels"][rel["id"]] = {key: rel[key] for key in ("type", "target", "external")}
                    elif rel["type"].endswith("/pivotCacheRecords") and rel["part"] in names:
                        cache["records"] = archive.read(rel["part"])
                caches[part] = cache
            return caches[part]

        for sheet_name, sheet_path in _sheet_paths(archive).items():
            if sheet_name not in sheets:
                continue
            for rel in _rels_of(archive, names, get_rels_path(sheet_path), sheet_path):
                if rel["type"] != PIVOT_TABLE_REL or rel.get("part") not in names:
                    continue
                content = archive.read(rel["part"])
                entry = {"content": content, "extLst": ext_list(content)}
                # The cache its id names in the workbook, or else the one the table links to.
                cache_id = ElementTree.fromstring(content).get("cacheId", "")
                linked = [r.get("part") for r in _rels_of(archive, names, get_rels_path(rel["part"]), rel["part"])
                          if r["type"] == PIVOT_CACHE_REL]
                part = by_id.get(cache_id) or next((p for p in linked if p in names), None)
                if not part:  # Excel does not open such a table; reported by unsupported_warnings()
                    continue
                entry["cache"] = cache_of(part, cache_id)
                result.setdefault(sheet_name, []).append(entry)
        loose = [cache_of(part, cache_id) for cache_id, part in by_id.items() if part not in caches]
    return result, loose


def _cache_ids(archive: zipfile.ZipFile, names: set[str]) -> dict[str, str]:
    """The pivot caches registered in the workbook: ``{cacheId: part}``."""
    parts = {rel["id"]: rel["part"] for rel in _rels_of(archive, names, "xl/_rels/workbook.xml.rels", "xl/workbook.xml")
             if rel["type"] == PIVOT_CACHE_REL and rel.get("part") in names}
    result: dict[str, str] = {}
    if parts:
        for element in ElementTree.fromstring(archive.read("xl/workbook.xml")).iter():
            if element.tag.endswith("}pivotCache") and element.get(f"{{{REL_NS}}}id") in parts:
                result.setdefault(element.get("cacheId", ""), parts[element.get(f"{{{REL_NS}}}id")])
    return result


def core_part(archive: zipfile.ZipFile) -> str | None:
    """The part with the document properties: ``docProps/core.xml`` from Excel,
    elsewhere from other writers (System.IO.Packaging: ``package/services/
    metadata/core-properties/*.psmdcp``); None if there is none."""
    names = set(archive.namelist())
    for rel in _rels_of(archive, names, "_rels/.rels", ""):
        # Some writers misspell the type ("meatadata"): its end is enough.
        if rel["type"].endswith("/core-properties") and rel.get("part") in names:
            return rel["part"]
    return "docProps/core.xml" if "docProps/core.xml" in names else None


def read_core_properties(path) -> bytes | None:
    """The document properties when openpyxl does not find them (stored
    elsewhere than ``docProps/core.xml``)."""
    with zipfile.ZipFile(path) as archive:
        part = core_part(archive)
        return archive.read(part) if part and part != "docProps/core.xml" else None


# Document properties openpyxl does not write into docProps/app.xml (File >
# Info > Properties), in the order Excel writes them: key in the model.
_OPENPYXL_VERSION = ".".join(openpyxl.__version__.split(".")[:2])
EXTENDED_PROPERTIES = {"Template": "template", "Manager": "manager", "Company": "company",
                       "HyperlinkBase": "hyperlinkBase"}
# The program that saved the file, which others go by. LibreOffice reads
# charts of Excel (and of Excel 2007, 12.0000) with other defaults, and
# showed data labels and tick marks that were not there; and it trusts files
# of Excel to have the results of their formulas, without which it showed 0
# (openpyxl gives its name as "Microsoft Excel Compatible").
GENERATOR_PROPERTIES = {"Application": "application", "AppVersion": "appVersion"}
_OWN_NAMES = ("openpyxl", "xlsx2txt")


def read_extended_properties(path) -> dict[str, str]:
    """``{key: text}`` of the document properties in ``docProps/app.xml``
    that openpyxl drops (see ``EXTENDED_PROPERTIES``); empty ones left out."""
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        part = next((rel["part"] for rel in _rels_of(archive, names, "_rels/.rels", "")
                     if rel["type"].endswith("/extended-properties") and rel.get("part") in names),
                    "docProps/app.xml" if "docProps/app.xml" in names else None)
        if part is None:
            return {}
        try:
            root = ElementTree.fromstring(archive.read(part))
        except ElementTree.ParseError:
            return {}
    result = {}
    for child in root:
        key = {**EXTENDED_PROPERTIES, **GENERATOR_PROPERTIES}.get(child.tag.rsplit("}", 1)[-1])
        if key and (child.text or "").strip():
            result[key] = child.text
    if any(name in result.get("application", "").lower() for name in _OWN_NAMES):  # nothing to keep
        del result["application"]
        if result.get("appVersion") == _OPENPYXL_VERSION:
            del result["appVersion"]
    return result


def _add_extended_properties(parts, properties: dict[str, str]) -> None:
    if "docProps/app.xml" not in parts:
        return
    added = "".join(f"<{name}>{escape_text(properties[key])}</{name}>"
                    for name, key in EXTENDED_PROPERTIES.items() if properties.get(key))
    xml = parts["docProps/app.xml"].decode("utf-8")
    xml = re.sub(r"(<Properties\b[^>]*>)", lambda m: m.group(1) + added, xml, count=1)
    for name, text in (("Application", properties.get("application") or "xlsx2txt"),
                       ("AppVersion", properties.get("appVersion"))):
        if text:
            value = escape_text(text)
            xml = re.sub(rf"(<{name}>)[^<]*", lambda m: m.group(1) + value, xml, count=1)
    parts["docProps/app.xml"] = xml.encode("utf-8")


def core_properties(path) -> set[str]:
    """Names of the document properties stored in the file."""
    with zipfile.ZipFile(path) as archive:
        part = core_part(archive)
        if part is None:
            return set()
        try:
            root = ElementTree.fromstring(archive.read(part))
        except ElementTree.ParseError:
            return set()
    return {child.tag.rsplit("}", 1)[-1] for child in root}


def _remove_core_properties(parts, names: list[str]) -> None:
    if not names or "docProps/core.xml" not in parts:
        return
    xml = parts["docProps/core.xml"].decode("utf-8")
    for name in names:
        xml = re.sub(rf"<(\w+:)?{name}\b[^>]*?(/>|>.*?</\1?{name}>)", "", xml, flags=re.S)
    parts["docProps/core.xml"] = xml.encode("utf-8")


CUSTOM_PROPERTIES_REL = f"{REL_NS}/custom-properties"
_PROPERTY = re.compile(r"(<(?:\w+:)?property\b[^>]*?)(?:/>|>(.*?)</(?:\w+:)?property>)", re.S)
# The types of custom document properties openpyxl knows.
_KNOWN_PROPERTIES = {"lpwstr", "i4", "r8", "filetime", "bool"}


def read_custom_properties(path) -> list[tuple[str, str | None]]:
    """``(name, XML of the value)`` of the custom document properties, the XML
    where openpyxl drops it: types other programs write (``vt:i8``,
    ``vt:decimal``...) and the last text of a property linked to a cell."""
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        part = next((rel["part"] for rel in _rels_of(archive, names, "_rels/.rels", "")
                     if rel["type"] == CUSTOM_PROPERTIES_REL and rel.get("part") in names), None)
        if part is None:
            return []
        xml = archive.read(part).decode("utf-8", errors="replace")
    root, children = split_children(xml)
    result = []
    for child in children:
        tag, values = split_children(child)
        name = re.search(r"""\bname=("[^"]*"|'[^']*')""", tag)
        value = values[0] if values else None
        kept = value is not None and (local_name(value) not in _KNOWN_PROPERTIES or "linkTarget=" in tag)
        result.append((html.unescape(name.group(1)[1:-1]) if name else "", self_contained(value, root) if kept else None))
    return result


def _custom_property_values(parts, values: list[str | None]) -> None:
    """Put the XML of the values kept as stored (None: openpyxl wrote it) into
    the custom document properties, in order."""
    left = iter(values)

    def write(match: re.Match) -> str:
        value = next(left, None)
        return f"{match.group(1)}>{value}</property>" if value else match.group(0)
    parts["docProps/custom.xml"] = _PROPERTY.sub(write, parts["docProps/custom.xml"].decode("utf-8")).encode("utf-8")


THEME_REL = f"{REL_NS}/theme"


def read_theme(path) -> tuple[str | None, dict[str, dict[str, Any]], dict[str, bytes]]:
    """The theme of the workbook, wherever it is (ClosedXML writes
    ``xl/theme/theme.xml``; openpyxl reads ``theme1.xml`` only), what it links
    to (``{relationship id: {"type", "file"}}``, the pictures of its fills)
    and those pictures."""
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        rels = _rels_of(archive, names, "xl/_rels/workbook.xml.rels", "xl/workbook.xml")
        linked = [rel.get("part") for rel in rels if rel["type"] == THEME_REL]
        part = next((p for p in linked + ["xl/theme/theme1.xml"] if p in names), None)
        if part is None:
            return None, {}, {}
        links, media = {}, {}
        for rel in _rels_of(archive, names, get_rels_path(part), part):
            if rel.get("external"):
                links[rel["id"]] = {"type": rel["type"], "target": rel["target"], "external": True}
            elif rel["type"] == IMAGE_REL and rel["part"] in names:
                content = archive.read(rel["part"])
                name = media_name(content, posixpath.splitext(rel["part"])[1].lstrip("."))
                media[name] = content
                links[rel["id"]] = {"type": "image", "file": name}
        return archive.read(part).decode("utf-8"), links, media


def _add_theme_rels(parts, links: dict[str, dict[str, Any]], media: dict[str, bytes]) -> None:
    theme, rels_xml = "xl/theme/theme1.xml", _RELATIONSHIPS_EMPTY
    for rel_id, link in sorted(links.items()):
        if "file" in link:
            if link["file"] not in media:
                raise ValueError(f"missing picture media/{link['file']} of the theme")
            target = posixpath.relpath(_add_media_part(parts, media[link["file"]], link["file"]), "xl/theme")
        else:
            target = link["target"]
        rels_xml, _ = _add_relationship(rels_xml, full_type(link["type"]), target, bool(link.get("external")), rel_id)
    parts[get_rels_path(theme)] = rels_xml.encode("utf-8")


_SIGNATURE = re.compile(r"xl/(vbaProjectSignature\w*)\.bin")


def _add_vba_signature(parts, vba: dict[str, bytes]) -> None:
    """The digital signature of the macros: openpyxl writes its parts without
    their types and the relationships of the project that link them."""
    for name, content in sorted(vba.items()):
        signature = _SIGNATURE.fullmatch(name)
        if signature:
            parts[name] = content
            _add_override(parts, name, f"application/vnd.ms-office.{signature.group(1)}")
        elif name.startswith("xl/_rels/vba"):
            parts[name] = content


def _remove_theme(parts) -> None:
    """Drop the default theme openpyxl writes into a workbook that had none."""
    rels_path = "xl/_rels/workbook.xml.rels"
    rels = parts[rels_path].decode("utf-8")
    found = re.search(r'<Relationship\b(?=[^>]*relationships/theme")[^>]*/>', rels)
    if not found:
        return
    target = re.search(r'\bTarget="([^"]+)"', found.group(0)).group(1)
    part = _resolve("xl/workbook.xml", target)
    parts.pop(part, None)
    parts[rels_path] = rels.replace(found.group(0), "").encode("utf-8")
    types = parts["[Content_Types].xml"].decode("utf-8")
    types = re.sub(rf'<Override\b[^>]*PartName="/{re.escape(part)}"[^>]*/>', "", types)
    parts["[Content_Types].xml"] = types.encode("utf-8")


def extract_metadata(path, values: bool = False) -> str | None:
    """The ``xl/metadata.xml`` part (dynamic arrays), if it can be kept:
    metadata that describes values only with the rich data (``values``)."""
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        workbook_rels = "xl/_rels/workbook.xml.rels"
        if workbook_rels not in names:
            return None
        for rel in get_dependents(archive, workbook_rels).find(extensions.METADATA_REL):
            if rel.target in names:
                xml = archive.read(rel.target).decode("utf-8")
                return xml if values or _keeps_metadata(xml) else None
    return None


RICH_DATA_DIR = "xl/richData/"


def _content_types(archive: zipfile.ZipFile) -> dict[str, str]:
    """``{part: content type}`` of the overrides, ``{"*.ext": type}`` of the defaults."""
    root = ElementTree.fromstring(archive.read("[Content_Types].xml"))
    result = {f"*.{el.get('Extension', '').lower()}": el.get("ContentType") for el in root if el.get("Extension")}
    result.update({el.get("PartName", "").lstrip("/"): el.get("ContentType") for el in root if el.get("PartName")})
    return result


def extract_rich_data(path) -> tuple[list[dict] | None, dict[str, bytes], set[str]]:
    """Pictures in cells and rich data types: the ``xl/richData/`` parts the
    workbook refers to, as ``([{"file", "type", "contentType", "xml",
    "rels"}], media, parts kept)``; ``(None, {}, set())`` when there are none
    or they cannot be kept (a part refers to something other than a picture).
    """
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        workbook_rels = "xl/_rels/workbook.xml.rels"
        if workbook_rels not in names:
            return None, {}, set()
        types = _content_types(archive)
        result: list[dict] = []
        media: dict[str, bytes] = {}
        kept: set[str] = set()
        for rel in get_dependents(archive, workbook_rels):
            if not rel.target.startswith(RICH_DATA_DIR) or rel.TargetMode == "External":
                continue
            if rel.target not in names:
                return None, {}, set()
            try:
                xml = archive.read(rel.target).decode("utf-8")
            except UnicodeDecodeError:
                return None, {}, set()
            entry = {"file": rel.target[len(RICH_DATA_DIR):], "type": rel.Type,
                     "contentType": types.get(rel.target, "application/xml"), "xml": xml}
            kept.add(rel.target)
            rels_path = get_rels_path(rel.target)
            if rels_path in names:
                pictures = {}
                for dep in get_dependents(archive, rels_path):
                    if dep.Id is None or dep.Type != IMAGE_REL or dep.TargetMode == "External" \
                            or dep.target not in names:
                        return None, {}, set()
                    content = archive.read(dep.target)
                    name = media_name(content, posixpath.splitext(dep.target)[1].lstrip(".") or "png")
                    media[name] = content
                    pictures[dep.Id] = name
                    kept.add(dep.target)
                entry["rels"] = pictures
            result.append(entry)
        if not result or "/" in "".join(e["file"] for e in result):
            return None, {}, set()
        if any(n.startswith(RICH_DATA_DIR) and not n.endswith(".rels") and n not in kept for n in names):
            return None, {}, set()  # parts the workbook does not refer to directly
        result.sort(key=lambda e: e["file"])
        return result, media, kept


# ---------------------------------------------------------------------------
# Parts and features that are not exported
# ---------------------------------------------------------------------------

# Parts xlsx2txt exports or that openpyxl regenerates from exported data.
_KNOWN_PARTS = re.compile(
    r"^(\[trash\]/.*|\[Content_Types\]\.xml|_rels/\.rels|docProps/(core|app|custom)\.xml"
    r"|xl/(workbook\.xml|_rels/workbook\.xml\.rels|styles\.xml|sharedStrings\.xml|calcChain\.xml"
    r"|theme/.*|worksheets/.*|chartsheets/.*|macrosheets/.*|dialogsheets/.*|drawings/.*|diagrams/.*|comments\d*\.xml|comments/.*|media/.*|charts/.*"
    r"|tables/.*|pivotTables/.*|pivotCache/.*|externalLinks/.*|printerSettings/.*"
    r"|threadedComments/.*|persons/.*"
    r"|vbaProject\.bin|vbaProjectSignature.*\.bin|_rels/vbaProject\.bin\.rels))$"
)

# Recognised groups of parts that are lost, with a readable description.
_LOST_PARTS = [
    (re.compile(r"^xl/(slicers|slicerCaches)/"), "slicers"),
    (re.compile(r"^xl/timelines?|^xl/timelineCaches/"), "timelines"),
    (re.compile(r"^xl/(ctrlProps|activeX)/"), "form controls / ActiveX controls"),
    (re.compile(r"^xl/embeddings/"), "embedded objects (OLE)"),
    (re.compile(r"^xl/(connections\.xml|queryTables/)"), "data connections / queries"),
    (re.compile(r"^customXml/"), "custom XML parts (e.g. Power Query)"),
    (re.compile(r"^xl/model/"), "data model (Power Pivot)"),
    (re.compile(r"^xl/richData/"), "pictures in cells / rich data types"),
    (re.compile(r"^xl/metadata\.xml$"), "cell metadata of pictures in cells / rich data types"),
    (re.compile(r"^xl/webextensions/"), "Office add-ins"),
    (re.compile(r"^customUI"), "ribbon customisation"),
]

_SMART_ART = re.compile(r"<(?:\w+:)?graphicData\b[^>]*uri=\"http://schemas\.openxmlformats\.org/drawingml/2006/diagram\"")
_ADD_IN = re.compile(r"<(?:\w+:)?graphicData\b[^>]*uri=\"" + re.escape(WEBEXTENSION_URI) + "\"")
WEBEXTENSION_REL = "http://schemas.microsoft.com/office/2011/relationships/webextension"


def _pivot_cache_parts(archive: zipfile.ZipFile, names: list[str]) -> set[str]:
    """Pivot caches wherever they are (some writers put them outside xl/):
    they are exported with the pivot tables."""
    result = set()
    for rel in _rels_of(archive, set(names), "xl/_rels/workbook.xml.rels", "xl/workbook.xml"):
        if rel["type"] == PIVOT_CACHE_REL and rel.get("part") in names:
            result.add(rel["part"])
            result.update(child["part"] for child in _rels_of(archive, set(names), get_rels_path(rel["part"]),
                                                              rel["part"]) if child.get("part"))
    return result


def _drawing_add_ins(archive: zipfile.ZipFile, names: list[str]) -> set[str]:
    """The content add-in parts drawings link (their frames say whether they are kept)."""
    result = set()
    for rels_path in names:
        if re.fullmatch(r"xl/drawings/_rels/[^/]+\.rels", rels_path):
            drawing = "xl/drawings/" + rels_path.rsplit("/", 1)[1][:-5]
            for rel in _rels_of(archive, set(names), rels_path, drawing):
                if rel["type"] == WEBEXTENSION_REL and not rel.get("external"):
                    result.add(rel["part"])
    return result


def _tables_without_cache(archive: zipfile.ZipFile, names: list[str]) -> dict[str, int]:
    """``{sheet name: number}`` of the pivot tables that name no cache of the workbook."""
    found, by_id = Counter(), _cache_ids(archive, set(names))
    for sheet_name, sheet_path in _sheet_paths(archive).items():
        for rel in _rels_of(archive, set(names), get_rels_path(sheet_path), sheet_path):
            if rel["type"] != PIVOT_TABLE_REL or rel.get("part") not in names:
                continue
            linked = {r.get("part") for r in _rels_of(archive, set(names), get_rels_path(rel["part"]), rel["part"])
                      if r["type"] == PIVOT_CACHE_REL}
            if not linked & set(names) \
                    and ElementTree.fromstring(archive.read(rel["part"])).get("cacheId") not in by_id:
                found[sheet_name] += 1
    return found


def _unused_pivot_caches(archive: zipfile.ZipFile, names: list[str]) -> set[str]:
    """Pivot caches that neither a pivot table nor the workbook's list refers to."""
    if "xl/_rels/workbook.xml.rels" not in names:
        return set()
    caches = {rel.target for rel in get_dependents(archive, "xl/_rels/workbook.xml.rels").find(PIVOT_CACHE_REL)}
    for name in names if caches else []:
        if name.startswith("xl/pivotTables/_rels/") and name.endswith(".rels"):
            caches -= {rel.target for rel in get_dependents(archive, name)}
    return (caches & set(names)) - set(_cache_ids(archive, set(names)).values())


def unsupported_warnings(path, keep_vba: bool = False, kept_parts: set[str] = frozenset()) -> list[str]:
    """Describe everything in the file that the export does not keep.

    ``keep_vba``: the VBA project and ribbon customisation are exported
    (macro-enabled workbooks); ``kept_parts``: other parts that are exported
    (e.g. the data embedded in a chart).
    """
    warnings: list[str] = []
    rich_data, _, rich_kept = extract_rich_data(path)
    kept_parts = set(kept_parts) | extract_kept_parts(path, {})[1]
    if rich_data:
        kept_parts = set(kept_parts) | rich_kept | {"xl/metadata.xml"}  # value metadata goes with it
    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
        sheet_controls = {}
        linked: set[str] = set()
        if "xl/workbook.xml" in names:
            extensions.read_sheet(archive.read("xl/workbook.xml").decode("utf-8", errors="replace"),
                                  _extension_keeper(archive, set(names), "xl/workbook.xml", {}, linked))
        for sheet_name, sheet_path in _sheet_paths(archive).items():
            if sheet_path in names:
                xml = archive.read(sheet_path).decode("utf-8", errors="replace")
                if sheet_path.startswith(CELL_SHEETS):
                    keep = _extension_keeper(archive, set(names), sheet_path, {}, linked)
                    extensions.read_sheet(xml, keep)
                    _linked_elements(xml, keep)
                elif sheet_path.startswith("xl/dialogsheets/"):
                    _linked_elements(xml, _extension_keeper(archive, set(names), sheet_path, {}, linked),
                                     DIALOG_LINKED_ELEMENTS)
                form, parts = _form_controls(archive, set(names), sheet_path, xml)
                ole, _, _, ole_parts = _ole_objects(archive, set(names), sheet_path, xml)
                sheet_controls[sheet_name] = (form, ole)
                kept_parts = set(kept_parts) | parts | ole_parts | _loose_vml(archive, set(names), sheet_path, xml)[2]
        kept_parts = set(kept_parts) | linked | _drawing_add_ins(archive, names) | _pivot_cache_parts(archive, names)
        core = core_part(archive)
        if core:
            kept_parts.add(core)  # exported as the document properties
        lost = Counter()
        unknown = []
        for name in names:
            # Folders and relationship files are covered by the parts they link.
            if name.endswith("/") or name.endswith(".rels") or _KNOWN_PARTS.match(name) or name in kept_parts:
                continue
            if name == "xl/metadata.xml" and _keeps_metadata(archive.read(name).decode("utf-8", errors="replace")):
                continue
            match = next(((pattern, text) for pattern, text in _LOST_PARTS if pattern.match(name)), None)
            if match is None:
                unknown.append(name)
            elif match[1] and not (keep_vba and match[1] == "ribbon customisation"):
                lost[match[1]] += 1
        for description, count in sorted(lost.items()):
            warnings.append(f"{description}: {count} part(s) are not exported")
        if unknown:
            shown = ", ".join(unknown[:5]) + (" …" if len(unknown) > 5 else "")
            warnings.append(f"{len(unknown)} unknown part(s) are not exported: {shown}")

        if "xl/workbook.xml" in names:
            workbook_xml = archive.read("xl/workbook.xml").decode("utf-8", errors="replace")
            for name in elements.read(workbook_xml, elements.WORKBOOK_KEPT)[1]:
                warnings.append(f"Workbook: <{name}> refers to other parts and is not exported")

        for sheet_name, count in _tables_without_cache(archive, names).items():
            warnings.append(f"[{sheet_name}] {count} pivot table(s) without their cache are not exported")
        if _unused_pivot_caches(archive, names):
            warnings.append(f"{len(_unused_pivot_caches(archive, names))} pivot cache(s) that neither a "
                            "pivot table nor the workbook's list of caches refers to are not exported")

        drawings = _sheet_drawings(archive, set(names))
        for sheet_name, sheet_path in _sheet_paths(archive).items():
            if sheet_path not in names:
                continue
            xml = archive.read(sheet_path).decode("utf-8", errors="replace")
            is_worksheet = sheet_path.startswith(CELL_SHEETS)
            keep = _extension_keeper(archive, set(names), sheet_path, {}, set()) if is_worksheet else None
            for description in sorted(set(extensions.read_sheet(xml, keep)[2])):
                warnings.append(f"Sheet '{sheet_name}': {description} are not exported")
            kept = set()
            if is_worksheet or sheet_path.startswith("xl/dialogsheets/"):
                kept.update(local_name(e["xml"]) for e in _linked_elements(
                    xml, _extension_keeper(archive, set(names), sheet_path, {}, set()),
                    LINKED_ELEMENTS if is_worksheet else DIALOG_LINKED_ELEMENTS))
            is_chartsheet = sheet_path.startswith("xl/chartsheets/")
            if (is_worksheet or is_chartsheet) and _background(archive, set(names), sheet_path, xml):
                kept.add("picture")
            if (is_worksheet or is_chartsheet) and _header_footer_pictures(archive, set(names), sheet_path, xml):
                kept.add("legacyDrawingHF")
            for description in elements.linked(xml, kept):
                warnings.append(f"Sheet '{sheet_name}': {description} are not exported")
            lost_elements = elements.read_chartsheet(xml)[1] if is_chartsheet else \
                elements.read(xml, elements.SHEET_KEPT)[1]
            for name in [n for n in lost_elements if n not in kept]:
                warnings.append(f"Sheet '{sheet_name}': <{name}> refers to other parts and is not exported")
            shapes = 0
            smart_art = add_ins = False
            for drawing_path in drawings.get(sheet_name, []):
                drawing = archive.read(drawing_path).decode("utf-8", errors="replace")
                control_ids = _control_ids(*sheet_controls.get(sheet_name, ()))
                found, lost, _ = _drawing_shapes(archive, set(names), drawing_path, control_ids, {},
                                                 keep_pictures=is_chartsheet)
                shapes += lost
                kept = sum(1 for shape in found if _SMART_ART.search(shape["xml"]))
                smart_art = smart_art or kept < len(_SMART_ART.findall(drawing))
                kept = sum(1 for shape in found if _ADD_IN.search(shape["xml"]))
                add_ins = add_ins or kept < len(_ADD_IN.findall(drawing))
            if shapes:
                warnings.append(f"Sheet '{sheet_name}': {shapes} form control(s) or shape(s) with unsupported links "
                                "are not exported")
            if smart_art:
                warnings.append(f"Sheet '{sheet_name}': SmartArt diagrams are not exported")
            if add_ins:
                warnings.append(f"Sheet '{sheet_name}': Office add-ins are not exported")
    return warnings


# ---------------------------------------------------------------------------
# Excel 4.0 macro sheets: openpyxl reads them as worksheets
# ---------------------------------------------------------------------------

# Sheets openpyxl reads as worksheets: {kind: (relationship type, content
# type, folder, root element)}.
SHEET_KINDS = {
    "macrosheet": ("http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet",
                   "application/vnd.ms-excel.macrosheet+xml", "macrosheets", "xm:macrosheet"),
    "intlMacrosheet": ("http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet",
                       "application/vnd.ms-excel.intlmacrosheet+xml", "macrosheets", "xm:macrosheet"),
    "dialogsheet": (f"{REL_NS}/dialogsheet", "application/vnd.openxmlformats-officedocument.spreadsheetml."
                    "dialogsheet+xml", "dialogsheets", "dialogsheet"),
}
MACRO_SHEETS = {"macrosheet", "intlMacrosheet"}
_SHEET_KINDS = {values[0]: kind for kind, values in SHEET_KINDS.items()}
# What a dialog sheet may hold (CT_Dialogsheet): openpyxl writes cells and a
# dimension for every sheet.
_DIALOG_CHILDREN = {"sheetPr", "sheetViews", "sheetFormatPr", "sheetProtection", "customSheetViews",
                    "printOptions", "pageMargins", "pageSetup", "headerFooter", "drawing", "legacyDrawing",
                    "legacyDrawingHF", "drawingHF", "oleObjects", "controls", "extLst"}
MACRO_ENABLED_MAIN = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
_WORKBOOK_MAIN = re.compile(r"application/vnd\.openxmlformats-officedocument\.spreadsheetml\.(sheet|template)"
                            r"\.main\+xml")
XM_NS = "http://schemas.microsoft.com/office/excel/2006/main"


def sheet_kinds(path) -> dict[str, str]:
    """``{sheet name: "macrosheet" / "intlMacrosheet" / "dialogsheet"}`` of
    the sheets that are not worksheets (openpyxl reads them as such)."""
    with zipfile.ZipFile(path) as archive:
        if "xl/workbook.xml" not in archive.namelist():
            return {}
        return {name: _SHEET_KINDS[kind] for name, _, kind in workbook_sheets(archive) if kind in _SHEET_KINDS}


def macro_enabled(path) -> bool:
    """The workbook is stored as macro-enabled (.xlsm, .xltm)."""
    with zipfile.ZipFile(path) as archive:
        return _content_types(archive).get("xl/workbook.xml", "").startswith("application/vnd.ms-excel.")


def _sheet_kinds(parts, sheet_paths: dict[str, str], kinds: dict[str, str], enabled: bool) -> None:
    """Turn the worksheets openpyxl wrote for macro and dialog sheets back
    into what they were; ``enabled``: store the workbook as macro-enabled
    (macro sheets need it; a VBA project makes openpyxl do it)."""
    types = parts["[Content_Types].xml"].decode("utf-8")
    if enabled or set(kinds.values()) & MACRO_SHEETS:
        types = _WORKBOOK_MAIN.sub(lambda m: MACRO_ENABLED_MAIN if m.group(1) == "sheet"
                                   else "application/vnd.ms-excel.template.macroEnabled.main+xml", types)
    workbook_rels = "xl/_rels/workbook.xml.rels"
    rels_xml = parts[workbook_rels].decode("utf-8")
    for name, kind in sorted(kinds.items()):
        old = sheet_paths.get(name)
        if old is None or old not in parts:
            raise ValueError(f"no sheet named {name!r} for a {kind}")
        rel_type, content_type, folder, element = SHEET_KINDS[kind]
        new = _free_part(parts, f"xl/{folder}/sheet{{}}.xml")
        xml = parts.pop(old).decode("utf-8")
        if kind == "dialogsheet":
            root, children = split_children(xml)
            kept = [child for child in children if local_name(child) in _DIALOG_CHILDREN]
            xml = xml[:xml.index(root) + len(root)] + "".join(kept) + "</worksheet>"
        root = re.search(r"<worksheet\b[^>]*>", xml)
        tag = root.group(0).replace("<worksheet", f"<{element}", 1)
        if element.startswith("xm:") and "xmlns:xm=" not in tag:
            tag = tag.replace(f"<{element}", f'<{element} xmlns:xm="{XM_NS}"', 1)
        xml = xml[:root.start()] + tag + xml[root.end():]
        xml = re.sub(r"</worksheet>\s*$", f"</{element}>", xml)
        parts[new] = xml.encode("utf-8")
        if get_rels_path(old) in parts:  # same depth under xl/: the targets stay valid
            parts[get_rels_path(new)] = parts.pop(get_rels_path(old))

        def relationship(match: re.Match) -> str:
            element = match.group(0)
            target = re.search(r'\bTarget="([^"]*)"', element).group(1)
            if _resolve("xl/workbook.xml", html.unescape(target)) != old:
                return element
            element = re.sub(r'\bTarget="[^"]*"', f'Target="/{new}"', element)
            return re.sub(r'\bType="[^"]*"', f'Type="{rel_type}"', element)

        rels_xml = re.sub(r"<Relationship\b[^>]*/>", relationship, rels_xml)
        types = re.sub(rf'<Override PartName="/{re.escape(old)}"[^>]*/>', "", types)
        types = types.replace("</Types>", f'<Override PartName="/{new}" ContentType="{content_type}"/></Types>')
    parts[workbook_rels] = rels_xml.encode("utf-8")
    parts["[Content_Types].xml"] = types.encode("utf-8")


# ---------------------------------------------------------------------------
# Parts kept as they are: data connections, query tables, Power Query
# (customXml), XML maps, the data model, the thumbnail, task pane add-ins,
# shared-workbook revision logs, ribbon customisation of workbooks without
# macros (customUI), and parts of types xlsx2txt does not know that belong to
# the workbook, a sheet or a table
# ---------------------------------------------------------------------------

# Relationship types (last segment) kept with everything they link, per owner.
PACKAGE_KEPT = {"thumbnail", "customXml", "webextensiontaskpanes", "classificationlabels"}
WORKBOOK_KEPT = {"connections", "customXml", "xmlMaps", "powerPivotData", "volatileDependencies",
                 "revisionHeaders", "usernames", "FeaturePropertyBag"}
TABLE_KEPT = {"queryTable"}
# Cells mapped one by one to an XML map (Developer > Source): the map is kept
# with the workbook, the cells with their sheet.
SHEET_KEPT = {"tableSingleCells", "queryTable", "namedSheetView"}
# Types (last segment) exported another way, or written anew.
_ELSEWHERE = {
    "worksheet", "chartsheet", "dialogsheet", "xlMacrosheet", "xlIntlMacrosheet", "styles", "theme", "sharedStrings",
    "calcChain", "externalLink", "pivotCacheDefinition", "slicerCache", "timelineCache", "sheetMetadata", "person",
    "vbaProject", "comments", "threadedComment", "vmlDrawing", "drawing", "hyperlink", "pivotTable", "table",
    "printerSettings", "ctrlProp", "control", "image", "oleObject", "package", "slicer", "timeline", "customProperty",
    "externalLinkPath", "xlPathMissing", "xlStartup", "xlAlternateStartup", "xlLibrary", "wsSortMap", "cellComments",
}


def _is_unknown(rel: dict, base_xml: str) -> bool:
    """A part of a type xlsx2txt does not know, which it can keep as it is:
    one the XML of its owner refers to by id takes more than that."""
    kind = rel["type"].rsplit("/", 1)[-1]
    return bool(kind and rel["id"]) and not rel.get("external") and kind not in _ELSEWHERE \
        and not kind.startswith(("rd", "rich")) and f'="{rel["id"]}"' not in base_xml
_PART_STEM = re.compile(r"\d*(\.\w+)$")


def _rels_of(archive: zipfile.ZipFile, names: set[str], rels_path: str, base: str) -> list[dict]:
    """The relationships in a .rels part, targets resolved against ``base``."""
    if rels_path not in names:
        return []
    result = []
    for rel in ElementTree.fromstring(archive.read(rels_path)):
        entry = {"id": rel.get("Id"), "type": rel.get("Type", ""), "target": rel.get("Target", "")}
        if rel.get("TargetMode") == "External":
            entry["external"] = True
        else:
            target = entry["target"]
            # From the package root: some files write "../customXml/item1.xml".
            entry["part"] = _resolve(base, target) if base else \
                re.sub(r"^(\.\./)+", "", posixpath.normpath(target.lstrip("/")))
        result.append(entry)
    return result


def _keep_tree(archive: zipfile.ZipFile, names: set[str], rel: dict, store: dict[str, bytes], types: dict[str, str],
               kept: set[str], seen: frozenset = frozenset()) -> dict | None:
    """A part with everything it links (``{"type", "file", "part",
    "contentType", "rels": {id: ...}}``); None if a part is missing."""
    if rel.get("external"):
        return {"type": rel["type"], "target": rel["target"], "external": True}
    part = rel["part"]
    if part not in names or part in seen:
        return None
    content = archive.read(part)
    extension = posixpath.splitext(part)[1].lstrip(".").lower()
    stem = posixpath.splitext(posixpath.basename(part))[0].rstrip("0123456789") or "part"
    name = f"{stem}_{hashlib.sha256(content).hexdigest()[:16]}{posixpath.splitext(part)[1]}"
    entry = {"type": rel["type"], "file": name, "part": part}
    content_type = types.get(part) or types.get(f"*.{extension}")
    if content_type:
        entry["contentType"] = content_type
    children = {}
    for child in _rels_of(archive, names, get_rels_path(part), part):
        kept_child = _keep_tree(archive, names, child, store, types, kept, seen | {part})
        if kept_child is None:
            return None
        children[child["id"]] = kept_child
    if children:
        entry["rels"] = children
    store[name] = content  # (only what an entry names: a part it links may be missing)
    kept.add(part)
    return entry


def extract_kept_parts(path, store: dict[str, bytes]) -> tuple[dict[str, list[dict]], set[str]]:
    """Parts openpyxl drops that are kept as they are, by owner: ``"package"``,
    ``"workbook"``, ``"sheet:<name>"`` and ``"table:<name>"``; and the part names kept."""
    result: dict[str, list[dict]] = {}
    kept: set[str] = set()
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        types = _content_types(archive)
        # Ribbon customisation goes with the VBA project when there is one
        # (exporter._extract_vba).
        package_kept = PACKAGE_KEPT if "xl/vbaProject.bin" in names else PACKAGE_KEPT | {"extensibility"}
        owners = [("package", "_rels/.rels", "", package_kept),
                  ("workbook", "xl/_rels/workbook.xml.rels", "xl/workbook.xml", WORKBOOK_KEPT)]
        for sheet_name, sheet_path in _sheet_paths(archive).items():
            if sheet_path in names:
                owners.append((f"sheet:{sheet_name}", get_rels_path(sheet_path), sheet_path, SHEET_KEPT))
        for table in sorted(n for n in names if re.fullmatch(r"xl/tables/table\d+\.xml", n)):
            root = re.search(r"<(?:\w+:)?table\b[^>]*>", archive.read(table).decode("utf-8", errors="replace"))
            name = re.search(r'\bdisplayName="([^"]*)"', root.group(0)) if root else None
            if name:
                owners.append((f"table:{html.unescape(name.group(1))}", get_rels_path(table), table, TABLE_KEPT))
        for owner, rels_path, base, wanted in owners:
            # In one order: that of the relationships can change with every save.
            for rel in sorted(_rels_of(archive, names, rels_path, base),
                              key=lambda r: (r["type"], r.get("part") or r["target"] or "")):
                if rel["type"].rsplit("/", 1)[-1] not in wanted and not (
                        base and _is_unknown(rel, archive.read(base).decode("utf-8", errors="replace"))):
                    continue
                entry = _keep_tree(archive, names, rel, store, types, kept)
                if entry is not None:
                    result.setdefault(owner, []).append(entry)
    return result, kept


def _write_tree(parts, owner_rels: str, owner_base: str, entry: dict, store: dict[str, bytes],
                written: dict[str, str], rel_id: str | None = None) -> None:
    """Write a kept part (and what it links) and link it from its owner;
    ``written``: parts already written (a custom XML part can be linked from
    both the package and the workbook); ``rel_id``: the relationship's id in
    the owner (kept parts name the parts they link by it)."""
    rels_xml = parts[owner_rels].decode("utf-8") if owner_rels in parts else _RELATIONSHIPS_EMPTY
    if entry.get("external"):
        rels_xml, _ = _add_relationship(rels_xml, entry["type"], entry["target"], external=True, rel_id=rel_id)
        parts[owner_rels] = rels_xml.encode("utf-8")
        return
    if entry["file"] not in store:
        raise ValueError(f"missing file parts/{entry['file']}")
    key = f'{entry.get("part")}|{entry["file"]}'  # the same part, linked from two owners
    if key in written:
        part = written[key]
    else:
        part = entry["part"] if entry["part"] not in parts else \
            _free_part(parts, _PART_STEM.sub(r"{}\1", entry["part"]))
        written[key] = part
        parts[part] = store[entry["file"]]
        if entry.get("contentType"):
            _add_override(parts, part, entry["contentType"])
        for child_id, child in (entry.get("rels") or {}).items():
            _write_tree(parts, get_rels_path(part), part, child, store, written, child_id)
    target = posixpath.relpath(part, posixpath.dirname(owner_base)) if owner_base else part
    rels_xml = parts[owner_rels].decode("utf-8") if owner_rels in parts else _RELATIONSHIPS_EMPTY
    rels_xml, _ = _add_relationship(rels_xml, entry["type"], target, rel_id=rel_id)
    parts[owner_rels] = rels_xml.encode("utf-8")


def ribbon_relationships(rels_xml: bytes | None) -> list[dict]:
    """The ribbon customisations (customUI) a package's relationships link."""
    if not rels_xml:
        return []
    return [{"id": rel.get("Id"), "type": rel.get("Type"), "target": rel.get("Target", "")}
            for rel in ElementTree.fromstring(rels_xml) if rel.get("Type", "").endswith("/ui/extensibility")]


def _add_root_relationships(parts, rels: list[dict]) -> None:
    if not rels:
        return
    xml = parts["_rels/.rels"].decode("utf-8") if "_rels/.rels" in parts else _RELATIONSHIPS_EMPTY
    linked = {target.lstrip("/") for target in re.findall(r'\bTarget="([^"]*)"', xml)}
    for rel in rels:
        if rel["target"].lstrip("/") not in linked and rel["target"].lstrip("/") in parts:
            xml, _ = _add_relationship(xml, rel["type"], rel["target"], rel_id=rel["id"])
    parts["_rels/.rels"] = xml.encode("utf-8")


# Named sheet views (Excel 365) name the filters they are of by ids that are
# otherwise left out: Excel makes new ones for every copy.
XR_NS = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
_UID = re.compile(r'\s+xr:uid="([^"]*)"')


def _uids(xml: str, element: str) -> dict[str, str]:
    """``{"id": of the root, "autoFilter": of its filter}``."""
    found = {}
    for key, name in (("id", element), ("autoFilter", "autoFilter")):
        tag = re.search(rf"<(?:\w+:)?{name}\b[^>]*>", xml)
        uid = _UID.search(tag.group(0)) if tag else None
        if uid:
            found[key] = uid.group(1)
    return found


def read_filter_ids(path) -> dict[str, dict[str, Any]]:
    """The ids named sheet views refer to: ``{sheet name: {"id",
    "autoFilter", "tables": {name: {"id", "autoFilter"}}}}`` of the sheets
    that have some."""
    result = {}
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        for sheet_name, sheet_path in _sheet_paths(archive).items():
            rels = _rels_of(archive, names, get_rels_path(sheet_path), sheet_path)
            if sheet_path not in names or not any(rel["type"].endswith("/namedSheetView") for rel in rels):
                continue
            ids: dict[str, Any] = _uids(archive.read(sheet_path).decode("utf-8", errors="replace"),
                                         "(?:worksheet|macrosheet)")
            tables = {}
            for rel in rels:
                if rel["type"].endswith("/table") and rel.get("part") in names:
                    xml = archive.read(rel["part"]).decode("utf-8", errors="replace")
                    name = re.search(r'\bdisplayName="([^"]*)"', xml)
                    found = _uids(xml, "table")
                    if name and found:
                        tables[html.unescape(name.group(1))] = found
            if tables:
                ids["tables"] = tables
            if ids:
                result[sheet_name] = ids
    return result


def _with_uids(xml: str, element: str, ids: dict[str, Any]) -> str:
    root = re.search(rf"<{element}\b[^>]*>", xml)
    tag = root.group(0)
    for prefix, uri in (("xr", XR_NS), ("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")):
        if f"xmlns:{prefix}=" not in tag:
            tag = f'{tag[:-1]} xmlns:{prefix}="{uri}">'
    ignorable = re.search(r'\bmc:Ignorable="([^"]*)"', tag)
    if ignorable is None:
        tag = f'{tag[:-1]} mc:Ignorable="xr">'
    elif "xr" not in ignorable.group(1).split():
        tag = tag.replace(ignorable.group(0), f'mc:Ignorable="{ignorable.group(1)} xr"')
    if "id" in ids:
        tag = f'{tag[:-1]} xr:uid="{escape_attribute(ids["id"])}">'
    rest = xml[root.end():]
    if "autoFilter" in ids:
        rest = re.sub(r"<autoFilter\b", lambda m: f'{m.group(0)} xr:uid="{escape_attribute(ids["autoFilter"])}"', rest,
                      count=1)
    return xml[:root.start()] + tag + rest


def _add_filter_ids(parts, sheet_paths, filter_ids: dict[str, dict[str, Any]]) -> None:
    for sheet_name, ids in filter_ids.items():
        sheet_path = sheet_paths.get(sheet_name)
        if sheet_path not in parts:
            raise ValueError(f"no sheet named {sheet_name!r} for the ids of its filters")
        parts[sheet_path] = _with_uids(parts[sheet_path].decode("utf-8"), "worksheet", ids).encode("utf-8")
        for part in [p for p in parts if ids.get("tables") and re.fullmatch(r"xl/tables/table\d+\.xml", p)]:
            xml = parts[part].decode("utf-8")
            name = re.search(r'\bdisplayName="([^"]*)"', xml)
            found = ids["tables"].get(html.unescape(name.group(1))) if name else None
            if found:
                parts[part] = _with_uids(xml, "table", found).encode("utf-8")


def _add_kept_parts(parts, kept: dict[str, list[dict]], store: dict[str, bytes],
                    sheet_paths: dict[str, str]) -> None:
    written: dict[str, str] = {}
    tables = {}
    for part in [p for p in parts if re.fullmatch(r"xl/tables/table\d+\.xml", p)]:
        root = re.search(r"<(?:\w+:)?table\b[^>]*>", parts[part].decode("utf-8"))
        name = re.search(r'\bdisplayName="([^"]*)"', root.group(0)) if root else None
        if name:
            tables[html.unescape(name.group(1))] = part
    for owner, entries in sorted(kept.items()):
        if owner == "package":
            owner_rels, base = "_rels/.rels", ""
        elif owner == "workbook":
            owner_rels, base = "xl/_rels/workbook.xml.rels", "xl/workbook.xml"
        elif owner.startswith("sheet:") and owner[6:] in sheet_paths:
            base = sheet_paths[owner[6:]]
            owner_rels = get_rels_path(base)
        elif owner.startswith("table:") and owner[6:] in tables:
            base = tables[owner[6:]]
            owner_rels = get_rels_path(base)
        elif owner.startswith("sheet:"):
            raise ValueError(f"no sheet named {owner[6:]!r} for its parts")
        else:
            raise ValueError(f"no table named {owner[6:]!r} for its parts")
        for entry in entries:
            _write_tree(parts, owner_rels, base, entry, store, written)
