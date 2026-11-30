"""Form controls (check boxes, buttons, lists... from the Developer tab).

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
VML shapes and the shape types they use). ActiveX controls, which refer to
binary parts, are not kept.
"""

import re
from typing import Any

from xlsx2txt.xmlfrag import local_name, self_contained, split_children

CTRL_PROP_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp"
CTRL_PROP_TYPE = "application/vnd.ms-excel.controlproperties+xml"

_REL_ID = re.compile(r"\br:id=\"([^\"]*)\"")
_SHAPE_ID = re.compile(r"\bshapeId=\"(\d+)\"")
_SPID = re.compile(r"\bo:spid=\"_x0000_s(\d+)\"")
_VML_ID = re.compile(r"\bid=\"_x0000_s(\d+)\"")
_TYPE_REF = re.compile(r"\btype=\"#([^\"]+)\"")
_IDMAP = re.compile(r"(<(?:\w+:)?idmap\b[^>]*\bdata=\")([^\"]*)(\")")
# References from a VML shape to other parts (pictures).
_VML_LINK = re.compile(r"\b(o:relid|r:id|o:href)=")


def find(sheet_xml: str) -> tuple[str, str] | None:
    """The worksheet child holding ``<controls>``: ``(fragment, root tag)``."""
    root, children = split_children(sheet_xml)
    for child in children:
        name = local_name(child)
        if name == "controls" or (name == "AlternateContent" and re.search(r"<(?:\w+:)?controls\b", child)):
            return child, root
    return None


def shape_ids(fragment: str) -> set[str]:
    return set(_SHAPE_ID.findall(fragment))


def rel_ids(fragment: str) -> list[str]:
    return list(dict.fromkeys(_REL_ID.findall(fragment)))


def vml_shapes(vml: str, ids: set[str]) -> list[str] | None:
    """The VML shapes of the controls ``ids`` and the shape types they use,
    self-contained; None if one of them cannot be kept."""
    root, children = split_children(vml)
    types = {}
    for child in children:
        if local_name(child) == "shapetype":
            found = re.search(r"\bid=\"([^\"]+)\"", child.split(">", 1)[0])
            if found:
                types[found.group(1)] = child
    shapes = []
    used_types = []
    for child in children:
        if local_name(child) != "shape":
            continue
        spid = _SPID.search(child) or _VML_ID.search(child.split(">", 1)[0])
        if not spid or spid.group(1) not in ids:
            continue
        if _VML_LINK.search(child):
            return None
        shapes.append(child)
        found = _TYPE_REF.search(child.split(">", 1)[0])
        if found and found.group(1) in types and found.group(1) not in used_types:
            used_types.append(found.group(1))
    found_ids = {(_SPID.search(s) or _VML_ID.search(s.split(">", 1)[0])).group(1) for s in shapes}
    if found_ids != ids:
        return None
    return [self_contained(f, root) for f in [types[t] for t in used_types] + shapes]


def read(sheet_xml: str, rels: dict[str, Any], read_part, vml: str | None) -> dict[str, Any] | None:
    """Export the form controls of a sheet, or None if there are none or they
    cannot be kept (ActiveX controls, missing parts).

    ``rels``: ``{rId: openpyxl Relationship}`` of the sheet (targets
    resolved); ``read_part``: reads a part; ``vml``: the sheet's legacy
    drawing.
    """
    found = find(sheet_xml)
    if found is None or vml is None:
        return None
    fragment, root = found
    props = {}
    mapping = {}
    for number, rel_id in enumerate(rel_ids(fragment), start=1):
        rel = rels.get(rel_id)
        if rel is None or rel.Type != CTRL_PROP_REL:
            return None
        try:
            # Numbered in order: the ids change on import.
            mapping[rel_id] = f"rId{number}"
            props[mapping[rel_id]] = read_part(rel.target).decode("utf-8")
        except (KeyError, UnicodeDecodeError):
            return None
    fragment = rewrite_rel_ids(fragment, mapping)
    shapes = vml_shapes(vml, shape_ids(fragment))
    if shapes is None:
        return None
    return {"xml": self_contained(fragment, root), "props": props, "vml": shapes, "sourceIds": mapping}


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
    existing_types = set(re.findall(r"<(?:\w+:)?shapetype\b[^>]*\bid=\"([^\"]+)\"", vml))
    additions = []
    for shape in shapes:
        if local_name(shape) == "shapetype":
            type_id = re.search(r"\bid=\"([^\"]+)\"", shape.split(">", 1)[0])
            if type_id and type_id.group(1) in existing_types:
                continue
        additions.append(shape)

    def idmap(match: re.Match) -> str:
        blocks = {int(b) for b in re.findall(r"\d+", match.group(2))} | _blocks(ids)
        return match.group(1) + ",".join(map(str, sorted(blocks))) + match.group(3)
    vml = _IDMAP.sub(idmap, vml, count=1)
    end = vml.rindex("</")
    return vml[:end] + "".join(additions) + vml[end:]


def names(data: dict[str, Any]) -> list[str]:
    """Names of the controls, for summaries."""
    return re.findall(r"<(?:\w+:)?control\b[^>]*\bname=\"([^\"]*)\"", data.get("xml", ""))


def rewrite_rel_ids(fragment: str, mapping: dict[str, str]) -> str:
    return _REL_ID.sub(lambda m: f'r:id="{mapping.get(m.group(1), m.group(1))}"', fragment)
