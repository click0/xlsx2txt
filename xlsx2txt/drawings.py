"""Images and charts: extraction from the archive and (de)serialization."""

import hashlib
import posixpath
import re
import zipfile
from io import BytesIO
from typing import Any

from openpyxl.chart.chartspace import ChartSpace
from openpyxl.chart.reader import read_chart
from openpyxl.drawing.spreadsheet_drawing import (
    AbsoluteAnchor,
    AnchorClientData,
    AnchorMarker,
    OneCellAnchor,
    SpreadsheetDrawing,
    TwoCellAnchor,
)
from openpyxl.drawing.xdr import XDRPoint2D, XDRPositiveSize2D
from openpyxl.packaging.relationship import get_dependents, get_rel, get_rels_path
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
from openpyxl.xml.constants import IMAGE_NS
from openpyxl.xml.functions import fromstring, tostring

from xlsx2txt.names import workbook_sheets
from xlsx2txt.xmlfrag import local_name, self_contained, split_children

# ---------------------------------------------------------------------------
# Anchors
# ---------------------------------------------------------------------------


def _marker_to_json(marker: AnchorMarker) -> dict[str, Any]:
    result: dict[str, Any] = {"cell": f"{get_column_letter(marker.col + 1)}{marker.row + 1}"}
    if marker.colOff or marker.rowOff:
        result["offset"] = [marker.colOff, marker.rowOff]
    return result


def _marker_from_json(data: dict[str, Any]) -> AnchorMarker:
    letter, row = coordinate_from_string(data["cell"])
    col_off, row_off = data.get("offset", [0, 0])
    return AnchorMarker(col=column_index_from_string(letter) - 1, row=row - 1,
                        colOff=col_off, rowOff=row_off)


# Properties of a drawing object: "Locked" and "Print object", both on by default.
_CLIENT_DATA = {"locked": "fLocksWithSheet", "printed": "fPrintsWithSheet"}


def anchor_to_json(anchor: Any) -> dict[str, Any]:
    """Describe where a drawing object sits; sizes are in EMU."""
    if isinstance(anchor, str):
        return {"type": "oneCell", "from": {"cell": anchor}}
    result = _place_to_json(anchor)
    for key, name in _CLIENT_DATA.items():
        if getattr(anchor.clientData, name, None) is False:
            result[key] = False
    return result


def _place_to_json(anchor: Any) -> dict[str, Any]:
    if isinstance(anchor, TwoCellAnchor):
        result = {"type": "twoCell", "from": _marker_to_json(anchor._from), "to": _marker_to_json(anchor.to)}
        if anchor.editAs:
            result["editAs"] = anchor.editAs
        return result
    if isinstance(anchor, OneCellAnchor):
        result = {"type": "oneCell", "from": _marker_to_json(anchor._from)}
        if anchor.ext is not None:
            result["size"] = [anchor.ext.width, anchor.ext.height]
        return result
    if isinstance(anchor, AbsoluteAnchor):
        return {
            "type": "absolute",
            "position": [anchor.pos.x, anchor.pos.y],
            "size": [anchor.ext.width, anchor.ext.height],
        }
    raise ValueError(f"Unsupported anchor: {type(anchor).__name__}")


def anchor_from_json(data: dict[str, Any]) -> Any:
    anchor = _place_from_json(data)
    anchor.clientData = AnchorClientData(**{name: False for key, name in _CLIENT_DATA.items()
                                            if data.get(key) is False})
    return anchor


def _place_from_json(data: dict[str, Any]) -> Any:
    kind = data.get("type")
    if kind == "twoCell":
        return TwoCellAnchor(_from=_marker_from_json(data["from"]), to=_marker_from_json(data["to"]),
                             editAs=data.get("editAs"))
    if kind == "oneCell":
        ext = None
        if "size" in data:
            ext = XDRPositiveSize2D(cx=data["size"][0], cy=data["size"][1])
        return OneCellAnchor(_from=_marker_from_json(data["from"]), ext=ext)
    if kind == "absolute":
        return AbsoluteAnchor(pos=XDRPoint2D(x=data["position"][0], y=data["position"][1]),
                              ext=XDRPositiveSize2D(cx=data["size"][0], cy=data["size"][1]))
    raise ValueError(f"Unsupported anchor type: {kind!r}")


# ---------------------------------------------------------------------------
# The order of pictures and charts: the later ones cover the earlier ones.
# openpyxl reads the anchors of a drawing by kind and writes them by kind,
# charts before pictures.
# ---------------------------------------------------------------------------

_WRITTEN_KINDS = (TwoCellAnchor, OneCellAnchor, AbsoluteAnchor)  # the order openpyxl writes them in


def read_drawing(xml: str | bytes) -> SpreadsheetDrawing:
    """The drawing as openpyxl reads it, with the place of every anchor in
    it (``anchor.place``). Raises TypeError if openpyxl cannot read it."""
    tree = fromstring(xml)
    kinds = [element.tag.rsplit("}", 1)[-1] for element in tree]
    drawing = SpreadsheetDrawing.from_tree(tree)
    for kind in _ANCHOR_KINDS:
        places = (place for place, name in enumerate(kinds) if name == kind)
        for anchor, place in zip(getattr(drawing, kind), places):
            anchor.place = place
    return drawing


def set_layers(charts: list[tuple[dict, Any]], images: list[tuple[dict, Any]]) -> None:
    """Give the charts and pictures of a sheet, ``(entry, anchor)``, their
    ``layer``, the number of pictures and charts below them, when they are
    not drawn in the order openpyxl writes them in."""
    items = charts + images
    if any(getattr(anchor, "place", None) is None for _, anchor in items):
        return
    order = sorted(range(len(items)), key=lambda i: items[i][1].place)
    written = sorted(range(len(items)), key=lambda i: next(
        rank for rank, kind in enumerate(_WRITTEN_KINDS) if isinstance(items[i][1], kind)))
    if order == written:
        return
    for layer, index in enumerate(order):
        entry = items[index][0]
        rest = {key: entry.pop(key) for key in list(entry) if key not in ("file", "anchor")}
        entry["layer"] = layer
        entry.update(rest)


# ---------------------------------------------------------------------------
# Images
# ---------------------------------------------------------------------------

# openpyxl names pictures it writes by format: one name for both spellings.
_EXTENSIONS = {"jpg": "jpeg", "tif": "tiff"}


_SIGNATURES = ((b"\xff\xd8\xff", "jpeg"), (b"\x89PNG", "png"), (b"GIF8", "gif"), (b"BM", "bmp"),
               (b"II*\0", "tiff"), (b"MM\0*", "tiff"))


def image_format(content: bytes) -> str | None:
    """The format of a picture by its content: openpyxl writes pictures
    under the extension of their format, whatever the name they had (a JPEG
    picture named image1.png)."""
    return next((name for signature, name in _SIGNATURES if content.startswith(signature)), None)


def media_name(content: bytes, extension: str) -> str:
    """Content-addressed file name, stable across exports."""
    extension = extension.lower()
    return f"image_{hashlib.sha256(content).hexdigest()[:16]}.{_EXTENSIONS.get(extension, extension)}"


def drawing_readable(xml: str | bytes) -> bool:
    """openpyxl can read the drawing (otherwise it keeps none of its pictures
    and charts)."""
    try:
        SpreadsheetDrawing.from_tree(fromstring(xml))
    except TypeError:
        return False
    return True


# ---------------------------------------------------------------------------
# Pictures as stored: what openpyxl drops of them (name and alternative text,
# hyperlink, cropping, outline, rotation, locks...) is kept as the picture's
# ``pic`` element and written back in place of the frame openpyxl makes.
# ---------------------------------------------------------------------------

_ANCHOR_KINDS = ("absoluteAnchor", "oneCellAnchor", "twoCellAnchor")  # the order openpyxl reads them in
_EMBED = re.compile(r"(\br:embed=\")([^\"]*)(\")")
_CNVPR_ID = re.compile(r"(<(?:[\w.-]+:)?cNvPr\b[^>]*?\bid=\")([^\"]*)(\")")
_DEFAULT_NAME = re.compile(r"Image \d+")


def _raw_pictures(xml: str) -> list[tuple[str, str] | None]:
    """The pictures of a drawing as stored, one per picture openpyxl reads
    (``_blip_rels``, anchors by kind): ``(pic element, embed id)``, None for a
    picture in a group."""
    root, children = split_children(xml)
    anchors = sorted((c for c in children if local_name(c) in _ANCHOR_KINDS),
                     key=lambda c: _ANCHOR_KINDS.index(local_name(c)))
    result: list[tuple[str, str] | None] = []
    for anchor in anchors:
        start, inner = split_children(anchor)
        pic = next((c for c in inner if local_name(c) == "pic"), None)
        if pic is None:
            group = next((c for c in inner if local_name(c) == "grpSp"), None)
            group_pic = next((c for c in split_children(group)[1] if local_name(c) == "pic"), None) if group else None
            embed = _EMBED.search(group_pic) if group_pic else None
            if embed and embed.group(2):
                result.append(None)
            continue
        embed = _EMBED.search(pic)
        if embed and embed.group(2):
            result.append((_declare_all(self_contained(self_contained(pic, start), root)), embed.group(2)))
    return result


def _declare_all(fragment: str) -> str:
    """Declare on the first tag every prefix the fragment uses, also those
    declared further in (so a picture reads the same whether the drawing
    declares them or not)."""
    first = re.match(r"<[^>]*?(?=/?>)", fragment).group(0)
    declared = set(re.findall(r"\bxmlns:([\w.-]+)=", first))
    used = set(re.findall(r"</?([\w.-]+):", fragment)) | set(re.findall(r"\s([\w.-]+):[\w.-]+=", fragment))
    additions = ""
    for prefix in sorted(used - declared - {"xmlns", "xml"}):
        inner = re.search(rf"\bxmlns:{re.escape(prefix)}=(\"[^\"]*\"|'[^']*')", fragment)
        if inner:
            additions += f" xmlns:{prefix}={inner.group(1)}"
    return first + additions + fragment[len(first):]


def _normalized_picture(element) -> tuple:
    """A picture by local names (openpyxl writes its frame in the default
    namespace), without the ids the writer gives and openpyxl's own names."""
    def local(name: str) -> str:
        return name.rsplit("}", 1)[-1]

    def walk(node):
        attrib = {local(k): v for k, v in node.attrib.items()}
        if local(node.tag) == "cNvPr":
            attrib.pop("id", None)
            if _DEFAULT_NAME.fullmatch(attrib.get("name", "")):
                attrib.pop("name")
        attrib.pop("embed", None)
        return local(node.tag), sorted(attrib.items()), (node.text or "").strip(), [walk(c) for c in node]
    return walk(element)


def _default_picture(fragment: str) -> bool:
    """Whether a picture is what openpyxl writes for it anyway."""
    from xml.etree import ElementTree
    try:
        stored = ElementTree.fromstring(fragment)
    except ElementTree.ParseError:
        return False
    frame = ElementTree.fromstring(tostring(SpreadsheetDrawing()._picture_frame(1).to_tree()))
    return _normalized_picture(stored) == _normalized_picture(frame)


def picture_xml(pic: str, rels: dict, read, media: dict[str, bytes]) -> dict[str, Any]:
    """``{"pic", "rels"}`` of a picture as stored (``pic`` without the ids the
    writer gives: the shape id and the picture's relationship), or ``{}`` when
    it is the frame openpyxl writes or links what cannot be kept."""
    from xlsx2txt.shapes import picture_rels
    pic = _CNVPR_ID.sub(lambda m: f"{m.group(1)}{m.group(3)}", pic, count=1)
    pic = _EMBED.sub(lambda m: f"{m.group(1)}{m.group(3)}", pic, count=1)
    if _default_picture(pic):
        return {}
    links = picture_rels(pic, rels, read, media)
    if links is None:
        return {}  # links what cannot be kept: openpyxl's frame
    if not links:
        return {"pic": pic}
    # Numbered in order: the ids are the writer's.
    from xlsx2txt.shapes import rewrite_rel_ids
    mapping = {old: f"rId{number}" for number, old in enumerate(links, 1)}
    return {"pic": rewrite_rel_ids(pic, mapping), "rels": {mapping[old]: link for old, link in links.items()}}


def write_picture(pic: str, shape_id: int, embed: str, mapping: dict[str, str]) -> str:
    """A picture as written: its shape id, picture relationship ``embed`` and
    the ids of its other relationships (``mapping``)."""
    from xlsx2txt.shapes import rewrite_rel_ids
    pic = rewrite_rel_ids(pic, mapping)
    pic = _CNVPR_ID.sub(lambda m: f"{m.group(1)}{shape_id}{m.group(3)}", pic, count=1)
    return _EMBED.sub(lambda m: f"{m.group(1)}{embed}{m.group(3)}", pic, count=1)


def extract_images(path, media: dict[str, bytes] | None = None
                   ) -> tuple[dict[str, list[tuple[bytes, str, Any, dict]]], list[str]]:
    """Read images straight from the archive.

    Returns ``({sheet name: [(content, extension, anchor, stored), ...]},
    warnings)``; ``stored``: the picture as stored (see :func:`picture_xml`;
    pictures it links go to ``media``). openpyxl only keeps images when
    Pillow is installed and loses the original bytes, so the archive is
    parsed directly.
    """
    media = {} if media is None else media
    result: dict[str, list[tuple[bytes, str, Any]]] = {}
    warnings: list[str] = []
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        for sheet_name, sheet_path, _ in workbook_sheets(archive):
            rels_path = get_rels_path(sheet_path)
            if sheet_path not in names or rels_path not in names:
                continue
            for drawing_rel in get_dependents(archive, rels_path).find(SpreadsheetDrawing._rel_type):
                drawing_path = drawing_rel.target
                if drawing_path not in names:
                    continue
                try:
                    drawing = read_drawing(archive.read(drawing_path))
                except TypeError:
                    # openpyxl reads neither its pictures nor its charts: they
                    # are kept with the shapes (see xlsx2txt.shapes).
                    continue
                drawing_rels_path = get_rels_path(drawing_path)
                if drawing_rels_path not in names:
                    continue
                deps = get_dependents(archive, drawing_rels_path)
                blips = drawing._blip_rels
                try:
                    raw = _raw_pictures(archive.read(drawing_path).decode("utf-8"))
                except (UnicodeDecodeError, AttributeError):
                    raw = []
                if len(raw) != len(blips) or any(r is not None and r[1] != b.embed for r, b in zip(raw, blips)):
                    raw = [None] * len(blips)  # cannot tell which is which: openpyxl's frames
                rels = {rel.Id: rel for rel in deps}
                for blip, stored in zip(blips, raw):
                    if blip.anchor.pic is None:
                        continue  # a picture in a group: kept with the group (see xlsx2txt.shapes)
                    dep = deps.get(blip.embed)
                    if dep is None or dep.Type != IMAGE_NS or dep.target not in names:
                        continue
                    extension = posixpath.splitext(dep.target)[1].lstrip(".") or "png"
                    if extension.lower() in ("wmf", "emf", "webp"):
                        continue  # kept with the shapes (see xlsx2txt.shapes)
                    content = archive.read(dep.target)
                    kept = picture_xml(stored[0], rels, archive.read, media) if stored else {}
                    result.setdefault(sheet_name, []).append(
                        (content, image_format(content) or extension, blip.anchor, kept)
                    )
    return result, warnings


def build_image(content: bytes, anchor: dict[str, Any]):
    """Create an openpyxl image (requires Pillow)."""
    try:
        from openpyxl.drawing.image import Image
        image = Image(BytesIO(content))
    except ImportError:
        raise RuntimeError("Pillow is required to import images: pip install pillow")
    # openpyxl writes formats other than GIF, JPEG and PNG (BMP, TIFF) as PNG
    # under their own extension: keep the picture as it was.
    image._data = lambda: content
    image.anchor = anchor_from_json(anchor)
    # Keep the displayed size of one-cell anchors.
    if anchor.get("type") == "oneCell" and "size" in anchor:
        image.width = anchor["size"][0] / 9525
        image.height = anchor["size"][1] / 9525
    return image


# ---------------------------------------------------------------------------
# Charts
# ---------------------------------------------------------------------------

def chart_to_json(chart, source: dict[str, Any] | None = None) -> dict[str, Any]:
    """``source``: the chart as stored in the file (see extract_charts());
    without it the chart is written as openpyxl understands it."""
    anchor = (source or {}).get("anchor") or chart.anchor
    frame = {key: source[key] for key in ("frame", "frameRels") if key in source} if source else {}
    if source and "xml" in source:
        result = {"anchor": anchor_to_json(anchor), **frame, "xml": source["xml"]}
        if source["rels"]:
            result["rels"] = source["rels"]
        return result
    if source:
        chart.style = source["style"]
        chart.roundedCorners = source["roundedCorners"]
    return {
        "anchor": anchor_to_json(anchor),
        **frame,
        "xml": tostring(chart._write()).decode("utf-8"),
    }


_CHART_ID = re.compile(r"(<(?:[\w.-]+:)?chart\b[^>]*?\br:id=\")([^\"]*)(\")")


def _raw_chart_frame(children: list[str], root: str, place: int, rel_id: str) -> str | None:
    """The ``<graphicFrame>`` of the chart in the anchor number ``place`` of a
    drawing, as stored."""
    start, inner = split_children(children[place])
    frame = next((c for c in inner if local_name(c) == "graphicFrame"), None)
    found = _CHART_ID.search(frame) if frame else None
    if not found or found.group(2) != rel_id:
        return None
    return _declare_all(self_contained(self_contained(frame, start), root))


def _default_frame(fragment: str, number: int) -> bool:
    """Whether a chart's frame says what the one openpyxl writes for the
    chart number ``number`` does. Its ``<xfrm>`` means nothing: the anchor
    says where the chart is."""
    from xml.etree import ElementTree
    try:
        stored = ElementTree.fromstring(fragment)
    except ElementTree.ParseError:
        return False
    if stored.get("macro") == "":
        del stored.attrib["macro"]
    frame = ElementTree.fromstring(tostring(SpreadsheetDrawing()._chart_frame(number).to_tree()))

    def local(name: str) -> str:
        return name.rsplit("}", 1)[-1]

    def walk(node):
        attrib = sorted((local(key), value) for key, value in node.attrib.items()
                        if local(key) != "id" and (local(key), value) != ("hidden", "0"))
        children = [walk(child) for child in node if local(child.tag) != "xfrm"
                    and not (local(child.tag) == "graphicFrameLocks" and not child.attrib and not len(child))]
        return local(node.tag), attrib, (node.text or "").strip(), children
    return walk(stored) == walk(frame)


def frame_xml(frame: str, number: int, rels: dict, read, media: dict[str, bytes]) -> dict[str, Any]:
    """``{"frame", "frameRels"}`` of a chart: its frame as stored (name,
    alternative text, hyperlink, macro, locks) without the ids the writer
    gives, or ``{}`` when it is as openpyxl writes it for the chart number
    ``number`` of the sheet, or links what cannot be kept."""
    from xlsx2txt.shapes import picture_rels, rewrite_rel_ids
    if _default_frame(frame, number):
        return {}
    frame = _CNVPR_ID.sub(lambda m: f"{m.group(1)}{m.group(3)}", frame, count=1)
    frame = _CHART_ID.sub(lambda m: f"{m.group(1)}{m.group(3)}", frame, count=1)
    links = picture_rels(frame, rels, read, media)
    if links is None:
        return {}
    if not links:
        return {"frame": frame}
    mapping = {old: f"rId{n}" for n, old in enumerate(links, 1)}
    return {"frame": rewrite_rel_ids(frame, mapping), "frameRels": {mapping[old]: link for old, link in links.items()}}


def write_frame(frame: str, shape_id: int, chart: str, mapping: dict[str, str]) -> str:
    """The frame of a chart as written: its shape id, the relationship of
    the ``chart`` and the ids of its other relationships (``mapping``)."""
    from xlsx2txt.shapes import rewrite_rel_ids
    frame = rewrite_rel_ids(frame, mapping)
    frame = _CNVPR_ID.sub(lambda m: f"{m.group(1)}{shape_id}{m.group(3)}", frame, count=1)
    return _CHART_ID.sub(lambda m: f"{m.group(1)}{chart}{m.group(3)}", frame, count=1)


def chart_from_json(data: dict[str, Any]):
    space = ChartSpace.from_tree(fromstring(data["xml"]))
    chart = read_chart(space)
    # read_chart() drops these chart space settings.
    chart.style = space.style
    chart.roundedCorners = space.roundedCorners
    chart.anchor = anchor_from_json(data["anchor"])
    return chart


# Parts a chart may use that are kept with it: short name -> relationship type.
CHART_RELS = {
    "chartStyle": "http://schemas.microsoft.com/office/2011/relationships/chartStyle",
    "chartColorStyle": "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle",
    "chartUserShapes": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes",
    "package": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
    "themeOverride": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride",
    "image": IMAGE_NS,
}
# File name prefixes in data/charts/ (images go to data/media/).
_CHART_PART_PREFIX = {"chartStyle": "style", "chartColorStyle": "colors", "chartUserShapes": "shapes",
                      "package": "package", "themeOverride": "theme"}


def chart_part_name(kind: str, content: bytes, extension: str) -> str:
    """Content-addressed file name of a part a chart uses."""
    return f"{_CHART_PART_PREFIX.get(kind, 'part')}_{hashlib.sha256(content).hexdigest()[:16]}.{extension.lower()}"


class _NotKept(ValueError):
    """Why a chart cannot be kept as it is stored."""


def _chart_rels(archive: zipfile.ZipFile, names: set[str], part: str, xml: str, parts: dict[str, bytes],
                media: dict[str, bytes], kept: set[str], seen: frozenset = frozenset()) -> dict[str, dict]:
    """What a chart, or a part it uses, refers to: ``{id: {"type", "file"}}``
    (with the ``rels`` of that part; with ``part`` and ``contentType`` when it
    is of another type than those of CHART_RELS), or ``{"type", "target",
    "external": True}``."""
    from xlsx2txt.package import _content_types  # (imports this module)
    from xlsx2txt.shapes import _short_type, relationship_ids

    result: dict[str, dict] = {}
    rels_path = get_rels_path(part)
    kinds = {value: key for key, value in CHART_RELS.items()}
    for rel in get_dependents(archive, rels_path) if rels_path in names else []:
        if rel.Id is None:
            raise _NotKept("one of its relationships has no id")
        kind = kinds.get(rel.Type) or _short_type(rel.Type or "")
        if rel.TargetMode == "External":
            result[rel.Id] = {"type": kind, "target": rel.Target, "external": True}
            continue
        if rel.target not in names or rel.target in seen:
            if f'"{rel.Id}"' in xml:
                raise _NotKept(f"it refers to {kind.rsplit('/', 1)[-1]} {rel.Target}, which is not there")
            continue  # nothing needs it
        content = archive.read(rel.target)
        kept.add(rel.target)
        extension = posixpath.splitext(rel.target)[1].lstrip(".") or "xml"
        if kind == "image":
            name = media_name(content, extension)
            media[name] = content
            result[rel.Id] = {"type": kind, "file": name}
            continue
        name = chart_part_name(kind, content, extension)
        parts[name] = content
        entry: dict[str, Any] = {"type": kind, "file": name}
        if kind not in CHART_RELS:
            entry["part"] = rel.target
            types = _content_types(archive)
            content_type = types.get(rel.target) or types.get(f"*.{extension.lower()}")
            if content_type:
                entry["contentType"] = content_type
        nested = _chart_rels(archive, names, rel.target, content.decode("utf-8", errors="replace"), parts, media, kept,
                             seen | {part, rel.target})
        if nested:
            entry["rels"] = nested
        result[rel.Id] = entry
    missing = sorted(set(relationship_ids(xml)) - set(result))
    if missing:
        raise _NotKept(f"it refers to {', '.join(missing)}, which its relationships do not have")
    return result


def _sheet_charts(archive: zipfile.ZipFile):
    """Yield ``(sheet name, chart part, ChartSpace, anchor, frame, rels)`` for
    every chart, in the order openpyxl reads them; ``frame``: its frame as
    stored, or None; ``rels``: the relationships of the drawing by id."""
    names = set(archive.namelist())
    for sheet_name, sheet_path, _ in workbook_sheets(archive):
        rels_path = get_rels_path(sheet_path)
        if sheet_path not in names or rels_path not in names:
            continue
        for drawing_rel in get_dependents(archive, rels_path).find(SpreadsheetDrawing._rel_type):
            if drawing_rel.target not in names:
                continue
            try:
                drawing = read_drawing(archive.read(drawing_rel.target))
            except TypeError:
                continue
            try:
                root, children = split_children(archive.read(drawing_rel.target).decode("utf-8"))
            except (UnicodeDecodeError, AttributeError):
                root, children = "", []
            deps_path = get_rels_path(drawing_rel.target)
            deps = get_dependents(archive, deps_path) if deps_path in names else []
            for chart_rel in drawing._chart_rels:
                try:
                    space = get_rel(archive, deps, chart_rel.id, ChartSpace)
                    read_chart(space)
                except TypeError:
                    continue  # openpyxl skips such charts too (they are kept with the shapes)
                place = getattr(chart_rel.anchor, "place", None)
                frame = None
                if place is not None and place < len(children):
                    frame = _raw_chart_frame(children, root, place, chart_rel.id)
                yield (sheet_name, deps.get(chart_rel.id).target, space, chart_rel.anchor, frame,
                       {rel.Id: rel for rel in deps})


def chart_readable(content: bytes) -> bool:
    """openpyxl reads the chart (it drops the ones it cannot read)."""
    try:
        read_chart(ChartSpace.from_tree(fromstring(content)))
    except TypeError:
        return False
    return True


_EXTERNAL_DATA = re.compile(r'<((?:\w+:)?externalData)\b[^>]*?\br:id="([^"]*)"[^>]*?(?:/>|>.*?</\1>)', re.S)


def chart_source(archive: zipfile.ZipFile, names: set[str], part: str, parts: dict[str, bytes],
                 media: dict[str, bytes], kept: set[str] | None = None) -> tuple[dict | None, str | None]:
    """The chart XML as stored and the parts it uses: ``({"xml", "rels"},
    None)``, or ``(None, reason)`` when it cannot be kept as it is.
    ``kept``: receives the names of those parts in the file."""
    try:
        xml = archive.read(part).decode("utf-8")
    except UnicodeDecodeError:
        return None, "its XML is not UTF-8"
    rels_path = get_rels_path(part)
    ids = {rel.Id for rel in get_dependents(archive, rels_path)} if rels_path in names else set()
    # Data of another file that is not linked (some programs leave the element): it leads nowhere.
    xml = _EXTERNAL_DATA.sub(lambda m: m.group(0) if m.group(2) in ids else "", xml)
    try:
        found: set[str] = set()
        rels = _chart_rels(archive, names, part, xml, parts, media, found, frozenset({part}))
    except _NotKept as reason:
        return None, str(reason)
    if kept is not None:
        kept |= found
    return {"xml": xml, "rels": rels}, None


def extract_charts(path) -> tuple[dict[str, list[dict[str, Any]]], dict[str, bytes], dict[str, bytes],
                                  set[str], list[str]]:
    """Read every chart as stored in the file.

    Returns ``({sheet name: [chart info, ...]}, chart parts, media, parts
    kept, warnings)`` with one entry per chart, in the order openpyxl reads
    them, each with its ``anchor`` as stored: ``{"xml", "rels"}`` (the chart XML byte for byte and the style,
    colors, theme override, shapes, embedded data and pictures it uses), or ``{"style",
    "roundedCorners"}`` for a chart that is exported as openpyxl reads it
    (its reader drops both settings; without roundedCorners="0" Excel draws
    rounded corners).
    """
    result: dict[str, list[dict[str, Any]]] = {}
    parts: dict[str, bytes] = {}
    media: dict[str, bytes] = {}
    kept: set[str] = set()
    warnings: list[str] = []
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        for sheet_name, part, space, anchor, frame, rels in _sheet_charts(archive):
            charts = result.setdefault(sheet_name, [])
            source, reason = chart_source(archive, names, part, parts, media, kept)
            if source is None:
                warnings.append(f"Sheet '{sheet_name}': chart {len(charts) + 1} is exported as openpyxl reads it "
                                f"({reason}); features openpyxl does not know are lost")
                source = {"style": space.style, "roundedCorners": space.roundedCorners}
            # As stored: openpyxl gives the chart of a chart sheet an empty anchor.
            source["anchor"] = anchor
            charts.append(source)
            if frame:
                source.update(frame_xml(frame, len(charts), rels, archive.read, media))
    return result, parts, media, kept, warnings


def chart_title(data: dict[str, Any]) -> str | None:
    """Best-effort chart title for summaries."""
    try:
        tree = fromstring(data["xml"])
    except Exception:
        return None
    texts = [el.text for el in tree.iter() if el.tag.endswith("}t") and el.text]
    return texts[0] if texts else None
