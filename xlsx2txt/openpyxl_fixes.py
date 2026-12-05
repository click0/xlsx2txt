"""Fixes for parts of Excel files that openpyxl (3.1) cannot read.

openpyxl fails to load a workbook as a whole when one of these is in it, so
the fixes are applied once, when xlsx2txt is imported:

- Pivot cache fields grouped by hand (``<fieldGroup><discretePr><x v=".."/>``):
  openpyxl declares the items as a sequence of a descriptor and cannot read
  them.
- Pivot caches consolidating several ranges with page fields
  (``<pages><page><pageItem/></page></pages>``): openpyxl expects the page
  items right under ``<pages>``.
- Empty fills (``<fill/>``, written by LibreOffice): read as no fill.
- Conditional formatting rules with an operator the format does not have
  (``operator="expression"``, written by LibreOffice): the operator only
  matters for "cell value" rules; it is dropped with a warning.
- Cell styles without a name (the name is optional; Excel knows a built-in
  style by its number): named after the built-in style.
- Cells, rows and columns referring to a cell format the workbook does not
  have (``s="384"`` with 100 formats, seen in files from LibreOffice): they get
  the default format, with a warning.
"""

import warnings

from openpyxl.descriptors.base import Integer, NoneSet
from openpyxl.descriptors.sequence import NestedSequence, Sequence
from openpyxl.descriptors.serialisable import Serialisable
from openpyxl.formatting.rule import Rule
from openpyxl.pivot.cache import Consolidation, FieldGroup, PageItem
from openpyxl.styles.cell_style import CellStyleList
from openpyxl.styles.fills import Fill, PatternFill
from openpyxl.styles.named_styles import _NamedCellStyle
from openpyxl.styles.stylesheet import Stylesheet
from openpyxl.utils.indexed_list import IndexedList


class DiscreteItem(Serialisable):
    """``<x v="..">``: the group of one item of a grouped field."""

    tagname = "x"

    v = Integer()

    def __init__(self, v=None):
        self.v = v


class Page(Serialisable):
    """``<page>``: the items of one page field of a consolidation."""

    tagname = "page"

    count = Integer(allow_none=True)
    pageItem = Sequence(expected_type=PageItem)

    __elements__ = ("pageItem",)

    def __init__(self, count=None, pageItem=()):
        self.count = count
        self.pageItem = pageItem


class _KnownOperator(NoneSet):
    """An operator openpyxl does not know is dropped instead of failing."""

    def __set__(self, instance, value):
        if value is not None and value not in self.values:
            warnings.warn(f"Conditional formatting rule with an unknown operator {value!r}: the operator is dropped")
            value = None
        super().__set__(instance, value)


class _Fills(NestedSequence):
    """The fills of the stylesheet: ``<fill/>`` without a pattern is no fill
    (in a differential format an empty fill keeps meaning "unchanged")."""

    def from_tree(self, node):
        return [Fill.from_tree(el) or PatternFill() for el in node]


class _CellFormats(IndexedList):
    """The cell formats of a workbook being read: a number past the end is
    the default format (the first one) instead of an IndexError."""

    def __getitem__(self, index):
        if isinstance(index, int) and index >= len(self):
            warnings.warn(f"Cells refer to cell formats the workbook does not have (it has {len(self)}): "
                          "they get the default format")
            index = 0
        return super().__getitem__(index)


_cell_formats = CellStyleList._to_array


# ECMA-376 Part 1, 18.8.7 (cellStyle): the names of the built-in styles
# most often stored without one.
BUILTIN_STYLE_NAMES = {0: "Normal", 3: "Comma", 4: "Currency", 5: "Percent", 6: "Comma [0]", 7: "Currency [0]",
                       8: "Hyperlink", 9: "Followed Hyperlink"}

_named_style_init = _NamedCellStyle.__init__


def _named_style(self, name=None, xfId=None, builtinId=None, *args, **kwargs):
    if name is None:  # attributes come as text from the XML
        number = int(builtinId) if str(builtinId).isdigit() else None
        name = BUILTIN_STYLE_NAMES.get(number) or f"Style {builtinId if builtinId is not None else xfId}"
    _named_style_init(self, name, xfId, builtinId, *args, **kwargs)


def _replace(cls, name: str, descriptor) -> None:
    descriptor.name = name  # what openpyxl's metaclass sets for declared descriptors
    setattr(cls, name, descriptor)


_replace(FieldGroup, "discretePr", NestedSequence(expected_type=DiscreteItem, count=True))
_replace(Consolidation, "pages", NestedSequence(expected_type=Page, count=True))
_replace(Rule, "operator", _KnownOperator(values=Rule.operator.values))
_replace(Stylesheet, "fills", _Fills(expected_type=Fill, count=True))
_NamedCellStyle.__init__ = _named_style
CellStyleList._to_array = lambda self: _CellFormats(_cell_formats(self))
