"""The boxes of comments (notes): their VML shapes.

A comment's text is in the comments part; its box is a VML shape in the
sheet's legacy drawing, tied to the cell by ``<x:Row>`` and ``<x:Column>``:
its size and position (``style``, ``<x:Anchor>``), whether it is always shown
(``visibility:visible``, ``<x:Visible/>``), its fill, shadow and text
alignment. openpyxl writes a box of its own for every comment.

A box is exported as the comment's ``shape``: the VML shape, self-contained,
without its ``id`` (the writer numbers the shapes); boxes that are what
openpyxl writes anyway are left out. It is written back byte for byte in
place of the box openpyxl writes (see ``openpyxl_fixes``).
"""

import re
from xml.etree import ElementTree

from openpyxl.comments.shape_writer import _shape_factory
from openpyxl.utils import get_column_letter
from openpyxl.xml.functions import tostring

from xlsx2txt.xmlfrag import local_name, self_contained, split_children

NOTE_TYPE = "#_x0000_t202"  # the shape type openpyxl writes for comment boxes
_ROW = re.compile(r"(<(?:[\w.-]+:)?Row>)\s*(\d+)\s*(</)")
_COLUMN = re.compile(r"(<(?:[\w.-]+:)?Column>)\s*(\d+)\s*(</)")
_ID = re.compile(r"\s+id=\"[^\"]*\"")


def _start_tag(fragment: str) -> str:
    return re.match(r"<[^>]*?(?=/?>)", fragment).group(0)


def _tree(element) -> tuple:
    return (element.tag, sorted(element.attrib.items()), (element.text or "").strip(),
            [_tree(child) for child in element])


def _is_default(fragment: str, row: int, column: int) -> bool:
    """Whether a box is what openpyxl writes for a comment of the default size."""
    try:
        element = ElementTree.fromstring(fragment)
    except ElementTree.ParseError:
        return False
    default = ElementTree.fromstring(tostring(_shape_factory(row, column, 79, 144)))
    return _tree(element) == _tree(default)


def read_shapes(vml: str) -> dict[str, str]:
    """``{cell: box}`` of the comments in a legacy drawing, without the boxes
    openpyxl would write anyway."""
    try:
        root, children = split_children(vml)
    except (AttributeError, ValueError):
        return {}
    shapes = {}
    for child in children:
        if local_name(child) != "shape" or "ObjectType=\"Note\"" not in child:
            continue
        type_ref = re.search(r"\btype=\"([^\"]*)\"", _start_tag(child))
        row, column = _ROW.search(child), _COLUMN.search(child)
        if not (row and column and type_ref and type_ref.group(1) == NOTE_TYPE):
            continue
        start = _start_tag(child)
        fragment = self_contained(_ID.sub("", start, count=1) + child[len(start):], root)
        row, column = int(row.group(2)), int(column.group(2))
        if not _is_default(fragment, row, column):
            shapes[f"{get_column_letter(column + 1)}{row + 1}"] = fragment
    return shapes


def write_shape(fragment: str, shape_id: str, row: int, column: int) -> str:
    """A box as written: numbered ``shape_id`` and tied to the comment's cell
    (``row``, ``column``: 0-based), which may have moved."""
    name = re.match(r"<[\w.:-]+", fragment).group(0)
    fragment = f'{name} id="{shape_id}"{fragment[len(name):]}'
    for pattern, number in ((_ROW, row), (_COLUMN, column)):
        fragment = pattern.sub(lambda m: m.group(0) if int(m.group(2)) == number
                               else f"{m.group(1)}{number}{m.group(3)}", fragment, count=1)
    return fragment
