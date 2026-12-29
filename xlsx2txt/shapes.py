"""Shapes (text boxes, arrows, rectangles, connectors, groups) of worksheets.

openpyxl reads only pictures and charts from drawings, so shapes are taken
from the drawing XML directly: each drawing anchor holding a shape is kept
as a self-contained XML fragment and written back into the drawing of the
saved file on import.

Relationships a shape uses (a picture fill, a hyperlink) are stored next to
it under ``rels``; pictures go to ``data/media/``. ``layer`` is the number of
pictures and charts drawn below the shape (omitted when it is above all).

SmartArt diagrams are kept the same way: the drawing's frame is a shape whose
``rels`` point at the diagram's data, layout, style and colors and at the
drawing Office caches for it (``data/diagrams/``, byte for byte, with the
pictures they use under ``rels`` of their own).
"""

import hashlib
import html
import json
import posixpath
import re
from typing import Any, Callable
from xml.etree import ElementTree

from xlsx2txt.drawings import chart_readable, media_name
from xlsx2txt.xmlfrag import escape_attribute, self_contained as _self_contained
from xlsx2txt.xmlfrag import split_children as drawing_children

REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
HDPHOTO = "http://schemas.microsoft.com/office/2007/relationships/hdphoto"  # a picture's HD photo (.wdp)

_ANCHORS = {"twoCellAnchor", "oneCellAnchor", "absoluteAnchor", "AlternateContent"}
# The first graphic object in an anchor decides what it is.
_OBJECT = re.compile(r"<(?:\w+:)?(sp|grpSp|cxnSp|pic|graphicFrame|contentPart)\b")
_SHAPE_KINDS = {"sp", "grpSp", "cxnSp"}
# Legacy VML pictures depend on parts that are not exported; form controls
# (compatExt) are kept when the sheet's controls are (see xlsx2txt.controls).
_UNSUPPORTED = re.compile(r"\br:pict=")
_CONTROL = re.compile(r"<(?:\w+:)?compatExt\b[^>]*\bspid=\"_x0000_s(\d+)\"")
# References to relationships of the drawing (picture fills, hyperlinks,
# the parts of a SmartArt diagram).
_REL_ATTR = re.compile(r"\br:(embed|link|id|dm|lo|qs|cs)=\"([^\"]*)\"")
DIAGRAM_URI = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
WEBEXTENSION_URI = "http://schemas.microsoft.com/office/webextensions/webextension/2010/11"
_SLICER_FRAME = re.compile(r'uri="http://schemas\.microsoft\.com/office/drawing/(2010/slicer|2012/timeslicer)"')
# SmartArt parts: relationship type -> (short name, part name, content type).
DIAGRAM_PARTS = {
    f"{REL_NS}/diagramData": ("diagramData", "data",
                              "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"),
    f"{REL_NS}/diagramLayout": ("diagramLayout", "layout",
                                "application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml"),
    f"{REL_NS}/diagramQuickStyle": ("diagramQuickStyle", "quickStyle",
                                    "application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml"),
    f"{REL_NS}/diagramColors": ("diagramColors", "colors",
                                "application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml"),
    "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing": (
        "diagramDrawing", "drawing", "application/vnd.ms-office.drawingml.diagramDrawing+xml"),
    # Content add-ins: the frame names the add-in's part (kept with the diagrams).
    "http://schemas.microsoft.com/office/2011/relationships/webextension": (
        "webextension", "webextension", "application/vnd.ms-office.webextension+xml"),
}
DIAGRAM_KINDS = {short: (full, part, content_type) for full, (short, part, content_type) in DIAGRAM_PARTS.items()}
# The data part names the cached drawing by a relationship of the sheet's drawing.
_DATA_MODEL_EXT = re.compile(r"<(?:\w+:)?dataModelExt\b[^>]*\brelId=\"([^\"]*)\"")
_ID_TAG = re.compile(r"<(?:\w+:)?(cNvPr|stCxn|endCxn)\b[^>]*>")
_ID_ATTR = re.compile(r"\bid=\"(\d+)\"")


def _local(name: str) -> str:
    return name.rsplit(":", 1)[-1]


def classify(fragment: str) -> str | None:
    """Return "shape", "control shape" (a form control's copy), "unsupported
    shape", "diagram" (SmartArt or a content add-in) or None."""
    match = re.match(r"<([\w.:-]+)", fragment)
    if not match or _local(match.group(1)) not in _ANCHORS:
        return None
    obj = _OBJECT.search(fragment)
    if obj and obj.group(1) == "graphicFrame" and (DIAGRAM_URI in fragment or f'uri="{WEBEXTENSION_URI}"' in fragment):
        return "diagram"  # SmartArt or a content add-in: parts kept with the diagrams
    if obj and obj.group(1) == "graphicFrame" and _SLICER_FRAME.search(fragment):
        return "shape"  # a slicer or timeline: the frame names it, the parts are kept with the sheet's extensions
    if not obj or obj.group(1) not in _SHAPE_KINDS:
        return None
    if _UNSUPPORTED.search(fragment):
        return "unsupported shape"
    return "control shape" if _CONTROL.search(fragment) else "shape"


def _is_graphic(fragment: str) -> bool:
    """A picture or chart anchor (what openpyxl writes back itself)."""
    obj = _OBJECT.search(fragment)
    return bool(obj) and (obj.group(1) == "pic"
                          or (obj.group(1) == "graphicFrame" and "drawingml/2006/chart" in fragment))


# Pictures openpyxl cannot write as they are (it reads them with Pillow, which
# does not know EMF/WMF and re-encodes WebP): kept as shapes.
VECTOR_PICTURES = {"emf", "wmf", "webp"}
_BLIP = re.compile(r"<(?:\w+:)?blip\b[^>]*\br:embed=\"([^\"]*)\"")


def _vector_picture(fragment: str, rels: dict) -> bool:
    """A picture openpyxl does not read: also one that is not in the file (a
    link to a picture on disk) or has none, which it drops."""
    obj = _OBJECT.search(fragment)
    blip = _BLIP.search(fragment)
    if obj and obj.group(1) == "pic" and not (blip and blip.group(1)):
        return True
    rel = rels.get(blip.group(1)) if obj and obj.group(1) == "pic" and blip else None
    return rel is not None and posixpath.splitext(rel.target)[1].lstrip(".").lower() in VECTOR_PICTURES


def _short_type(rel_type: str) -> str:
    return rel_type[len(REL_NS) + 1:] if rel_type.startswith(REL_NS + "/") else rel_type


def full_type(rel_type: str) -> str:
    return rel_type if "://" in rel_type else f"{REL_NS}/{rel_type}"


def diagram_name(kind: str, content: bytes) -> str:
    """Content-addressed file name of a SmartArt part."""
    return f"{DIAGRAM_KINDS[kind][1]}_{hashlib.sha256(content).hexdigest()[:16]}.xml"


def _part_pictures(part: str, read: Callable[[str], bytes], media: dict[str, bytes]) -> dict[str, str] | None:
    """``{relationship id: picture}`` of a part; None if it links anything else."""
    rels_path = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    try:
        root = ElementTree.fromstring(read(rels_path))
    except KeyError:
        return {}
    pictures = {}
    for rel in root:
        if rel.get("Id") is None or rel.get("Type") != f"{REL_NS}/image" or rel.get("TargetMode") == "External":
            return None
        target = rel.get("Target", "")
        target = target.lstrip("/") if target.startswith("/") else \
            posixpath.normpath(posixpath.join(posixpath.dirname(part), target))
        try:
            content = read(target)
        except KeyError:
            return None
        name = media_name(content, posixpath.splitext(target)[1].lstrip(".") or "png")
        media[name] = content
        pictures[rel.get("Id")] = name
    return pictures


def _shape_rels(fragment: str, rels: dict, read: Callable[[str], bytes],
                media: dict[str, bytes], parts: dict[str, bytes] | None = None,
                keep_chart: Callable[[str], dict | None] | None = None) -> dict[str, dict] | None:
    """Describe the relationships a shape uses; None if one cannot be kept.
    ``parts``: where SmartArt parts go (None: diagrams are not kept);
    ``keep_chart``: keeps a chart part, returns its relationship entry (None:
    charts are not kept)."""
    result: dict[str, dict] = {}
    rel_ids = [rel_id for _, rel_id in _REL_ATTR.findall(fragment)]
    while rel_ids:
        rel_id = rel_ids.pop(0)
        if not rel_id or rel_id in result:
            continue
        rel = rels.get(rel_id)
        if rel is None:
            return None
        rel_type = _short_type(rel.Type)
        if rel.Type in DIAGRAM_PARTS:
            if parts is None or rel.TargetMode == "External":
                return None
            try:
                content = read(rel.target)
            except KeyError:
                return None
            pictures = _part_pictures(rel.target, read, media)
            if pictures is None:
                return None
            kind = DIAGRAM_PARTS[rel.Type][0]
            name = diagram_name(kind, content)
            parts[name] = content
            result[rel_id] = {"type": kind, "file": name}
            if pictures:
                result[rel_id]["rels"] = pictures
            if kind == "diagramData":
                rel_ids.extend(_DATA_MODEL_EXT.findall(content.decode("utf-8", errors="replace")))
        elif rel.TargetMode == "External":
            result[rel_id] = {"type": rel_type, "target": rel.Target, "external": True}
        elif rel_type == "hyperlink" and "#" in rel.Target:
            # A place in the workbook ("#Sheet1!A1"; openpyxl resolved it against the drawing's folder).
            result[rel_id] = {"type": rel_type, "target": "#" + rel.Target.split("#", 1)[1]}
        elif rel_type == "chart":
            entry = keep_chart(rel.target) if keep_chart else None
            if entry is None:
                return None
            result[rel_id] = entry
        elif rel_type in ("image", HDPHOTO):
            try:
                content = read(rel.target)
            except KeyError:
                return None
            name = media_name(content, posixpath.splitext(rel.target)[1].lstrip(".") or "png")
            media[name] = content
            result[rel_id] = {"type": rel_type, "file": name}
        else:
            return None
    return result


def picture_rels(fragment: str, rels: dict, read: Callable[[str], bytes],
                 media: dict[str, bytes]) -> dict[str, dict] | None:
    """The relationships a picture uses besides its own (a hyperlink...)."""
    return _shape_rels(fragment, rels, read, media)


def _numbered(fragment: str, rels: dict[str, dict], parts: dict[str, bytes]) -> tuple[str, dict, dict]:
    """A diagram with its relationships numbered rId1, rId2... in order (they
    change on import, and the data part names one of them)."""
    mapping = {old: f"rId{n}" for n, old in enumerate(rels, start=1)}
    fragment = rewrite_rel_ids(fragment, mapping)
    new_rels, new_parts = {}, {}
    for old, rel in rels.items():
        rel = dict(rel)
        if rel.get("type") not in DIAGRAM_KINDS:  # a picture (an add-in's fallback) or an external link
            new_rels[mapping[old]] = rel
            continue
        content = parts[rel["file"]]
        if rel["type"] == "diagramData":
            content = re.sub(rb'(<(?:\w+:)?dataModelExt\b[^>]*\brelId=")([^"]*)"',
                             lambda m: m.group(1) + mapping.get(m.group(2).decode(), m.group(2).decode()).encode()
                             + b'"', content)
            rel["file"] = diagram_name(rel["type"], content)
        new_parts[rel["file"]] = content
        new_rels[mapping[old]] = rel
    return fragment, new_rels, new_parts


def _diagram_text(rels: dict[str, dict], parts: dict[str, bytes]) -> str:
    """The texts of a SmartArt diagram's points, for summaries."""
    data = next((parts.get(rel["file"]) for rel in rels.values() if rel.get("type") == "diagramData"), None)
    if not data:
        return ""
    texts = []
    for point in re.findall(r"<(?:\w+:)?pt\b[^>]*>.*?</(?:\w+:)?pt>", data.decode("utf-8", errors="replace"), re.S):
        if re.search(r'\btype="(parTrans|sibTrans|pres)"', point.split(">", 1)[0]):
            continue
        text = "".join(re.findall(r"<(?:\w+:)?t>([^<]*)</(?:\w+:)?t>", point))
        if text:
            texts.append(html.unescape(text))
    return "\n".join(texts)


def _text(fragment: str) -> str:
    paragraphs = re.split(r"</(?:\w+:)?p>", fragment)
    lines = ["".join(re.findall(r"<(?:\w+:)?t>([^<]*)</(?:\w+:)?t>", p)) for p in paragraphs]
    return html.unescape("\n".join(lines).strip("\n"))


def shapes_from_drawing(xml: str, rels: dict | None = None, read: Callable[[str], bytes] | None = None,
                        control_ids: set[str] = frozenset(),
                        parts: dict[str, bytes] | None = None,
                        readable: bool = True,
                        keep_chart: Callable[[str], dict | None] | None = None,
                        keep_pictures: bool = False,
                        ) -> tuple[list[dict[str, Any]], int, dict[str, bytes]]:
    """Return the exportable shapes of a drawing, the number of shapes that
    cannot be exported and the pictures the shapes use.

    ``rels``: ``{rId: openpyxl Relationship}`` of the drawing (targets
    resolved); ``read``: reads a part of the package; ``control_ids``: shape
    ids of the form controls that are kept (their copies here are kept too);
    ``parts``: receives the SmartArt parts (diagrams are kept only with it,
    and the ones that cannot be kept are not counted: they are reported as
    SmartArt); ``readable``: openpyxl reads the drawing's pictures and charts
    (otherwise they are kept here); ``keep_chart``: keeps the charts openpyxl
    cannot read (see :func:`_shape_rels`), their frames are kept as shapes;
    ``keep_pictures``: pictures are kept as shapes (of a chart sheet, whose
    pictures openpyxl drops).
    """
    root, children = drawing_children(xml)
    shapes = []
    unsupported = 0
    media: dict[str, bytes] = {}
    graphics = 0
    for child in children:
        obj = _OBJECT.search(child)
        if _vector_picture(child, rels or {}) or \
                ((keep_pictures or not readable) and obj and obj.group(1) == "pic"):
            kind = "shape"
        elif _is_graphic(child) and obj.group(1) == "graphicFrame" \
                and not (readable and _chart_readable(child, rels or {}, read)):
            kind = "chart"  # a chart openpyxl drops: its frame is kept as a shape
        elif _is_graphic(child):
            graphics += 1
            continue
        else:
            kind = classify(child)
        if kind == "control shape":
            kind = "shape" if _CONTROL.search(child).group(1) in control_ids else "unsupported shape"
        if kind == "unsupported shape":
            unsupported += 1
        elif kind == "diagram" and parts is None:
            continue
        elif kind in ("shape", "diagram", "chart"):
            shape_media: dict[str, bytes] = {}
            shape_parts: dict[str, bytes] = {}
            shape_rels = _shape_rels(child, rels or {}, read, shape_media, shape_parts if kind == "diagram" else None,
                                     keep_chart if kind == "chart" else None)
            if shape_rels is None:
                unsupported += kind in ("shape", "chart")
                continue
            if kind == "diagram":
                child, shape_rels, shape_parts = _numbered(child, shape_rels, shape_parts)
            media.update(shape_media)
            if parts is not None:
                parts.update(shape_parts)
            fragment = _self_contained(child, root)
            shape: dict[str, Any] = {}
            name = re.search(r"<(?:\w+:)?cNvPr\b[^>]*\bname=\"([^\"]*)\"", fragment)
            if name:
                shape["name"] = html.unescape(name.group(1))
            text = _text(fragment) or _diagram_text(shape_rels, shape_parts)
            if text:
                shape["text"] = text
            shape["layer"] = graphics
            if shape_rels:
                shape["rels"] = shape_rels
            shape["xml"] = fragment
            shapes.append(shape)
    for shape in shapes:
        if shape["layer"] >= graphics:
            del shape["layer"]
    return shapes, unsupported, media


def _chart_readable(fragment: str, rels: dict, read: Callable[[str], bytes] | None) -> bool:
    """openpyxl reads the chart of a chart frame (it drops the others)."""
    rel_id = next((rel_id for _, rel_id in _REL_ATTR.findall(fragment)), None)
    rel = rels.get(rel_id)
    if rel is None or read is None:
        return True  # nothing to keep: as before
    try:
        return chart_readable(read(rel.target))
    except KeyError:
        return True


def is_picture(fragment: str) -> bool:
    obj = _OBJECT.search(fragment)
    return bool(obj) and obj.group(1) == "pic"


def shape_cell(shape: dict[str, Any]) -> str | None:
    """Top-left cell of a shape, for summaries."""
    match = re.search(r"<(?:\w+:)?from>.*?<(?:\w+:)?col>(\d+)<.*?<(?:\w+:)?row>(\d+)<", shape.get("xml", ""), re.S)
    if not match:
        return None
    from openpyxl.utils import get_column_letter
    return f"{get_column_letter(int(match.group(1)) + 1)}{int(match.group(2)) + 1}"


def _renumber(fragments: list[str], mapping: dict[str, str]) -> list[str]:
    def tag(match: re.Match) -> str:
        return _ID_ATTR.sub(lambda m: f'id="{mapping.get(m.group(1), m.group(1))}"', match.group(0))
    return [_ID_TAG.sub(tag, fragment) for fragment in fragments]


def _shape_ids(fragments: list[str]) -> list[str]:
    ids = []
    for fragment in fragments:
        for match in _ID_TAG.finditer(fragment):
            if match.group(1) == "cNvPr":
                found = _ID_ATTR.search(match.group(0))
                if found and found.group(1) not in ids:
                    ids.append(found.group(1))
    return ids


def relationship_ids(fragment: str) -> list[str]:
    """The relationships a shape refers to by id."""
    return [rel_id for _, rel_id in _REL_ATTR.findall(fragment) if rel_id]


def without_part_names(rels: Any) -> Any:
    """Relationships of a chart without the names of the parts in the file,
    which can change on import."""
    if isinstance(rels, dict):
        return {key: without_part_names(value) for key, value in rels.items()
                if key != "part" or not isinstance(value, str)}
    return rels


def normalized(shapes: list[dict[str, Any]]) -> list[str]:
    """Shape XML with ids numbered in order and relationships resolved, for
    comparison: ids and relationship ids change on import.
    """
    fragments = []
    for shape in shapes:
        rels = shape.get("rels") or {}

        def resolve(match: re.Match) -> str:
            rel = rels.get(match.group(2))
            value = match.group(2)
            if rel:
                value = f"{rel.get('file') or rel.get('target')}|{rel.get('type')}|{bool(rel.get('external'))}"
                if rel.get("type") == "chart" and rel.get("rels"):
                    value += "|" + json.dumps(without_part_names(rel["rels"]), sort_keys=True)
            return f'r:{match.group(1)}="{escape_attribute(value)}"'
        fragment = _REL_ATTR.sub(resolve, shape.get("xml", ""))
        # Namespace declarations on the anchor depend on the drawing it came from.
        first = re.match(r"<[^>]*>", fragment)
        if first:
            fragment = re.sub(r'\sxmlns(:\w+)?="[^"]*"', "", first.group(0)) + fragment[first.end():]
        fragments.append(f"layer={shape.get('layer')}|{fragment}")
    # Refer to shapes by name: ids are renumbered on import.
    names: dict[str, str] = {}
    for fragment in fragments:
        for tag in re.findall(r"<(?:\w+:)?cNvPr\b[^>]*>", fragment):
            found = _ID_ATTR.search(tag)
            name = re.search(r"\bname=\"([^\"]*)\"", tag)
            if found and found.group(1) not in names:
                names[found.group(1)] = f"#{name.group(1) if name else len(names) + 1}"
    return _renumber(fragments, names)


def rewrite_rel_ids(fragment: str, mapping: dict[str, str]) -> str:
    return _REL_ATTR.sub(lambda m: f'r:{m.group(1)}="{mapping.get(m.group(2), m.group(2))}"', fragment)


def add_to_drawing(drawing_xml: str, shapes: list[tuple[str, int | None]]) -> str:
    """Insert ``(fragment, layer)`` shapes into a drawing, keeping shape ids unique.

    A shape goes before the picture or chart number ``layer`` (at the end
    when ``layer`` is None or beyond the last one).
    """
    fragments = [fragment for fragment, _ in shapes]
    used = {int(i) for i in re.findall(r"<(?:\w+:)?cNvPr\b[^>]*\bid=\"(\d+)\"", drawing_xml)}
    ids = _shape_ids(fragments)
    if used & {int(i) for i in ids}:
        start = max(used | {int(i) for i in ids}) + 1
        fragments = _renumber(fragments, {old: str(start + n) for n, old in enumerate(ids)})

    _, children = drawing_children(drawing_xml)
    graphic_starts = []
    position = 0
    for child in children:
        position = drawing_xml.index(child, position)
        if _is_graphic(child):
            graphic_starts.append(position)
        position += len(child)
    end = drawing_xml.rindex("</")
    inserts: dict[int, list[str]] = {}
    for fragment, (_, layer) in zip(fragments, shapes):
        at = graphic_starts[layer] if layer is not None and layer < len(graphic_starts) else end
        inserts.setdefault(at, []).append(fragment)
    for at in sorted(inserts, reverse=True):
        drawing_xml = drawing_xml[:at] + "".join(inserts[at]) + drawing_xml[at:]
    return drawing_xml


EMPTY_DRAWING = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"></xdr:wsDr>'
)
