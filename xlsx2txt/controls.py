"""Form controls (check boxes, buttons, lists... from the Developer tab) and
embedded objects (OLE: a Word document, a PDF... inserted with Insert >
Object).

A form control is stored in three places, all dropped by openpyxl:

- the worksheet's ``<controls>`` element (inside ``mc:AlternateContent`` in
  files written by Excel 2010+), which names the control and points at its
  properties (``xl/ctrlProps/ctrlPropN.xml``: linked cell, checked state,
  list range...);
- a VML shape in the sheet's legacy drawing, the part comments use too;
- optionally a copy of the shape in the sheet's drawing (``a14:compatExt``),
  kept with the other shapes (see :mod:`xlsx2txt.shapes`).

They are exported together as ``formControls``: ``xml`` (the worksheet
element), ``props`` (``{relationship id: ctrlProp XML}``) and ``vml`` (the
VML shapes and the shape types they use). ActiveX controls are kept the same
way: ``rels`` names their part (``xl/activeX/``, with its binary data) and
picture, ``vmlRels`` the pictures their VML shapes show.

Embedded objects are stored the same way in ``<oleObjects>``, with the
object itself (``xl/embeddings/``) and its picture as relationships of the
sheet, and a VML shape showing the picture. They are exported as
``oleObjects``: ``xml``, ``rels`` (``{relationship id: {"type", "file"}}``:
the object in ``data/embeddings/``, the picture in ``data/media/``), ``vml``
and ``vmlRels`` (``{relationship id: picture}`` of the VML shapes).
"""

import re
from typing import Any

from xlsx2txt.xmlfrag import local_name, self_contained, split_children

CTRL_PROP_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp"
CTRL_PROP_TYPE = "application/vnd.ms-excel.controlproperties+xml"
ACTIVEX_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/control"
ACTIVEX_BINARY_REL = "http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary"
ACTIVEX_TYPE = "application/vnd.ms-office.activeX+xml"
ACTIVEX_BINARY_TYPE = "application/vnd.ms-office.activeX"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
# Relationships of embedded objects: short name -> type.
OLE_RELS = {"package": f"{REL_NS}/package", "oleObject": f"{REL_NS}/oleObject", "image": f"{REL_NS}/image"}

_REL_ID = re.compile(r"\br:id=\"([^\"]*)\"")
_SHAPE_ID = re.compile(r"\bshapeId=\"(\d+)\"")
_SPID = re.compile(r"\bo:spid=\"_x0000_s(\d+)\"")
_VML_ID = re.compile(r"\bid=\"_x0000_s(\d+)\"")
_TYPE_REF = re.compile(r"\btype=\"#([^\"]+)\"")
_IDMAP = re.compile(r"(<(?:\w+:)?idmap\b[^>]*\bdata=\")([^\"]*)(\")")
# References from a VML shape to pictures of the VML part.
_VML_LINK = re.compile(r"\b(o:relid|r:id)=\"([^\"]*)\"")
_VML_HREF = re.compile(r"\bo:href=")


def find(sheet_xml: str, element: str = "controls") -> tuple[str, str] | None:
    """The worksheet child holding ``<controls>`` (or ``<oleObjects>``):
    ``(fragment, root tag)``."""
    root, children = split_children(sheet_xml)
    for child in children:
        name = local_name(child)
        if name == element or (name == "AlternateContent" and re.search(rf"<(?:\w+:)?{element}\b", child)):
            return child, root
    return None


def shape_ids(fragment: str) -> set[str]:
    return set(_SHAPE_ID.findall(fragment))


def rel_ids(fragment: str) -> list[str]:
    return list(dict.fromkeys(_REL_ID.findall(fragment)))


def vml_shapes(vml: str, ids: set[str], pictures: set[str] = frozenset()) -> tuple[list[str], list[str]] | None:
    """The VML shapes ``ids`` and the shape types they use, self-contained,
    and the relationship ids they refer to; None if one of them cannot be
    kept. ``pictures``: relationship ids of the VML part that are pictures."""
    root, children = split_children(vml)
    types = {}
    for child in children:
        if local_name(child) == "shapetype":
            found = re.search(r"\bid=\"([^\"]+)\"", child.split(">", 1)[0])
            if found:
                types[found.group(1)] = child
    shapes = []
    used_types = []
    links = []
    found_ids = set()
    for child in children:
        name = local_name(child)
        if name == "shape":
            spid = _SPID.search(child) or _VML_ID.search(child.split(">", 1)[0])
            inner = {spid.group(1)} if spid else set()
        elif name == "group":  # controls grouped together: kept as a whole
            inner = set(_SPID.findall(child))
        else:
            continue
        if not inner & ids:
            continue
        if _VML_HREF.search(child) or any(rel_id not in pictures for _, rel_id in _VML_LINK.findall(child)):
            return None
        links.extend(rel_id for _, rel_id in _VML_LINK.findall(child) if rel_id not in links)
        shapes.append(child)
        found_ids |= inner
        for found in _TYPE_REF.finditer(child):
            if found.group(1) in types and found.group(1) not in used_types:
                used_types.append(found.group(1))
    if not ids <= found_ids:
        return None
    return [self_contained(f, root) for f in [types[t] for t in used_types] + shapes], links


def read(sheet_xml: str, rels: dict[str, Any], read_part, vml: str | None, vml_rels: dict[str, Any] | None = None,
         linked=None) -> dict[str, Any] | None:
    """Export the form controls of a sheet, or None if there are none or they
    cannot be kept (missing parts, links of other kinds).

    ``rels``: ``{rId: openpyxl Relationship}`` of the sheet (targets
    resolved); ``read_part``: reads a part; ``vml``: the sheet's legacy
    drawing, ``vml_rels`` its relationships; ``linked``: called with a
    relationship other than control properties (an ActiveX control, a
    picture), returns ``{"type", "file", ...}`` to keep it or None.
    Pictures of the VML shapes are given to ``linked`` too.
    """
    found = find(sheet_xml)
    if found is None or vml is None:
        return None
    fragment, root = found
    props = {}
    other = {}
    mapping = {}
    for number, rel_id in enumerate(rel_ids(fragment), start=1):
        rel = rels.get(rel_id)
        if rel is None:
            return None
        # Numbered in order: the ids change on import.
        mapping[rel_id] = f"rId{number}"
        if rel.Type == CTRL_PROP_REL:
            try:
                props[mapping[rel_id]] = read_part(rel.target).decode("utf-8")
            except (KeyError, UnicodeDecodeError):
                return None
            continue
        kept = linked(rel) if linked else None
        if kept is None:
            return None
        other[mapping[rel_id]] = kept
    fragment = rewrite_rel_ids(fragment, mapping)
    pictures = {rel_id for rel_id, rel in (vml_rels or {}).items()
                if rel.Type == OLE_RELS["image"] and rel.TargetMode != "External"}
    found_shapes = vml_shapes(vml, shape_ids(fragment), pictures if linked else frozenset())
    if found_shapes is None:
        return None
    shapes, links = found_shapes
    vml_mapping = {rel_id: f"rId{number}" for number, rel_id in enumerate(links, start=1)}
    vml_files = {}
    for rel_id, new_id in vml_mapping.items():
        kept = linked(vml_rels[rel_id])
        if kept is None:
            return None
        vml_files[new_id] = kept["file"]
    data = {"xml": self_contained(fragment, root), "props": props,
            "vml": [rewrite_vml_rel_ids(shape, vml_mapping) for shape in shapes], "sourceIds": mapping}
    if other:
        data["rels"] = other
    if vml_files:
        data["vmlRels"] = vml_files
    return data


def read_ole(sheet_xml: str, rels: dict[str, Any], read_part, vml: str | None,
             vml_rels: dict[str, Any]) -> tuple[dict[str, Any], dict[str, tuple[bytes, str]]] | None:
    """Export the embedded objects of a sheet: ``(oleObjects, {relationship
    id: (content, extension)})`` with the files still to name, or None if
    there are none or they cannot be kept.

    ``vml_rels``: ``{rId: openpyxl Relationship}`` of the legacy drawing.
    """
    found = find(sheet_xml, "oleObjects")
    if found is None or vml is None:
        return None
    fragment, root = found
    kinds = {value: key for key, value in OLE_RELS.items()}
    rels_out: dict[str, dict] = {}
    files: dict[str, tuple[bytes, str]] = {}
    mapping = {}
    for number, rel_id in enumerate(rel_ids(fragment), start=1):
        rel = rels.get(rel_id)
        if rel is None or rel.Type not in kinds:
            return None
        mapping[rel_id] = f"rId{number}"
        if rel.TargetMode == "External":
            if kinds[rel.Type] != "oleObject":
                return None
            # A linked object: the path of the file it shows.
            rels_out[mapping[rel_id]] = {"type": "oleObject", "target": rel.Target, "external": True}
            continue
        try:
            content = read_part(rel.target)
        except KeyError:
            return None
        rels_out[mapping[rel_id]] = {"type": kinds[rel.Type]}
        files[mapping[rel_id]] = (content, rel.target.rsplit(".", 1)[-1] if "." in rel.target else "bin")
    fragment = rewrite_rel_ids(fragment, mapping)
    pictures = {rel_id for rel_id, rel in vml_rels.items()
                if rel.Type == OLE_RELS["image"] and rel.TargetMode != "External"}
    found_shapes = vml_shapes(vml, shape_ids(fragment), pictures)
    if found_shapes is None:
        return None
    shapes, links = found_shapes
    vml_mapping = {rel_id: f"rId{number}" for number, rel_id in enumerate(links, start=1)}
    shapes = [rewrite_vml_rel_ids(shape, vml_mapping) for shape in shapes]
    vml_files = {}
    for rel_id, new_id in vml_mapping.items():
        try:
            content = read_part(vml_rels[rel_id].target)
        except KeyError:
            return None
        target = vml_rels[rel_id].target
        vml_files[new_id] = (content, target.rsplit(".", 1)[-1] if "." in target else "png")
    data = {"xml": self_contained(fragment, root), "rels": rels_out, "vml": shapes,
            "sourceIds": {old: rels[old].target for old in mapping if rels[old].TargetMode != "External"}}
    return data, {"sheet": files, "vml": vml_files}


_OBJECT_TYPE = re.compile(r"\bObjectType=\"([^\"]*)\"")
_MACRO = re.compile(r"<(?:[\w.-]+:)?FmlaMacro>([^<]*)<")


def loose_shape_ids(vml: str) -> set[str]:
    """Ids of the legacy drawing's shapes that are neither comments nor
    nameless (buttons of older files, camera pictures...); the caller
    leaves out those the sheet's controls and embedded objects use."""
    try:
        _, children = split_children(vml)
    except (AttributeError, ValueError):
        return set()
    ids: set[str] = set()
    for child in children:
        name = local_name(child)
        types = set(_OBJECT_TYPE.findall(child))
        if name not in ("shape", "group") or not types or "Note" in types:
            continue
        if name == "group":
            ids |= set(_SPID.findall(child))
        else:
            spid = _SPID.search(child) or _VML_ID.search(child.split(">", 1)[0])
            if spid:
                ids.add(spid.group(1))
    return ids


def vml_ids(fragments: list[str]) -> set[str]:
    """Ids of the VML shapes among ``fragments`` (shape types left out)."""
    ids: set[str] = set()
    for fragment in fragments:
        if local_name(fragment) == "shapetype":
            continue
        found = _SPID.findall(fragment) or _VML_ID.findall(fragment.split(">", 1)[0])
        ids |= set(found)
    return ids


def loose_names(data: dict[str, Any]) -> list[str]:
    """``"button -> macro"`` summaries of loose VML shapes, for ``cat``."""
    result = []
    for fragment in data.get("vml") or []:
        if local_name(fragment) == "shapetype":
            continue
        kind = (_OBJECT_TYPE.findall(fragment) or ["shape"])[0].lower()
        macro = _MACRO.search(fragment)
        result.append(f"{kind} -> {macro.group(1).strip()}" if macro else kind)
    return result


def rewrite_vml_rel_ids(fragment: str, mapping: dict[str, str]) -> str:
    return _VML_LINK.sub(lambda m: f'{m.group(1)}="{mapping.get(m.group(2), m.group(2))}"', fragment)


# ---------------------------------------------------------------------------
# Writing
# ---------------------------------------------------------------------------

EMPTY_VML = ('<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
             'xmlns:x="urn:schemas-microsoft-com:office:excel">'
             '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="{blocks}"/></o:shapelayout></xml>')


def _blocks(ids: set[str]) -> set[int]:
    """VML shape id blocks (``o:idmap``): 1024 ids each."""
    return {int(i) // 1024 for i in ids}


def add_to_vml(vml: str | None, shapes: list[str], ids: set[str]) -> str:
    """Add control shapes to a legacy drawing (openpyxl's comments, or a new
    one): comment shapes whose ids clash are renumbered, the shape types are
    added once and the id map covers the controls' ids."""
    if vml is None:
        return EMPTY_VML.format(blocks=",".join(map(str, sorted(_blocks(ids))))).replace(
            "</xml>", "".join(shapes) + "</xml>")
    used = {int(i) for i in _VML_ID.findall(vml)} | {int(i) for i in ids}
    taken = {int(i) for i in ids}

    def renumber(match: re.Match) -> str:
        number = int(match.group(1))
        if number not in taken:
            return match.group(0)
        new = max(used) + 1
        used.add(new)
        return f'id="_x0000_s{new:04d}"'
    vml = _VML_ID.sub(renumber, vml)
    root, children = split_children(vml)
    existing_types = {}
    for child in children:
        type_id = re.search(r"\bid=\"([^\"]+)\"", child.split(">", 1)[0]) if local_name(child) == "shapetype" else None
        if type_id:
            existing_types.setdefault(type_id.group(1), child)
    additions = []
    for shape in shapes:
        if local_name(shape) == "shapetype":
            type_id = re.search(r"\bid=\"([^\"]+)\"", shape.split(">", 1)[0])
            if type_id and type_id.group(1) in existing_types:
                # The same type as the comments' boxes (openpyxl's): the kept one replaces it.
                vml = vml.replace(existing_types[type_id.group(1)], shape, 1)
                continue
        additions.append(shape)

    def idmap(match: re.Match) -> str:
        blocks = {int(b) for b in re.findall(r"\d+", match.group(2))} | _blocks(ids)
        return match.group(1) + ",".join(map(str, sorted(blocks))) + match.group(3)
    vml = _IDMAP.sub(idmap, vml, count=1)
    end = vml.rindex("</")
    return vml[:end] + "".join(additions) + vml[end:]


def names(data: dict[str, Any]) -> list[str]:
    """Names of the controls, for summaries (Excel repeats each in mc:Fallback)."""
    return list(dict.fromkeys(re.findall(r"<(?:\w+:)?control\b[^>]*\bname=\"([^\"]*)\"", data.get("xml", ""))))


def objects(data: dict[str, Any]) -> list[tuple[str, str | None]]:
    """``(program id, embedded file)`` of each embedded object, for summaries."""
    result = []
    for tag in re.findall(r"<(?:\w+:)?oleObject\b[^>]*>", data.get("xml", "")):
        prog_id = re.search(r"\bprogId=\"([^\"]*)\"", tag)
        rel_id = _REL_ID.search(tag)
        rel = (data.get("rels") or {}).get(rel_id.group(1)) if rel_id else None
        entry = (prog_id.group(1) if prog_id else "?",
                 (f"linked to {rel['target']}" if rel.get("external") else rel.get("file")) if rel else None)
        if entry not in result:  # Excel repeats each object in mc:Fallback
            result.append(entry)
    return result


def rewrite_rel_ids(fragment: str, mapping: dict[str, str]) -> str:
    return _REL_ID.sub(lambda m: f'r:id="{mapping.get(m.group(1), m.group(1))}"', fragment)
