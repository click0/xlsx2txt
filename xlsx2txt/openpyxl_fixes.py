"""Fixes for parts of Excel files that openpyxl (3.1) cannot read or drops.

An attribute openpyxl cannot take (a name it does not know, a value its model
refuses: a sheet state "show", a color "FED+") made it fail to read the whole
workbook; in styles, the workbook and the worksheets it is now dropped with a
warning (``DroppedAttributeWarning``, in the manifest), as Excel repairs such
files. A number with a date format that a date cannot give back exactly is
read as the number.

The fixes are applied once, when xlsx2txt is imported. openpyxl fails to load
a workbook as a whole when one of these is in it:

- Empty fills (``<fill/>``, written by LibreOffice): read as no fill.
- Conditional formatting rules with an operator the format does not have
  (``operator="expression"``, written by LibreOffice): the operator only
  matters for "cell value" rules; it is dropped with a warning.
- Cell styles without a name (the name is optional; Excel knows a built-in
  style by its number): named after the built-in style. Whether a built-in
  style was changed (``customBuiltin``) is kept: openpyxl dropped it.
- Print areas of whole rows or columns (``Sheet1!$1:$3``, ``Sheet1!$A:$C``):
  openpyxl reads ranges of cells only and dropped the print area with a
  warning. They are read as ranges over all columns or rows and written back
  as whole rows or columns, as Excel writes them.
- Cells, rows and columns referring to a cell format the workbook does not
  have (``s="384"`` with 100 formats, seen in files from LibreOffice): they get
  the default format, with a warning.

And it drops the extensions of cell formats and differential formats
(``<xf><extLst>``, ``<dxf><extLst>``): a checkbox in a cell (Excel 2024) is
a cell format whose extension points into ``xl/featurePropertyBag``. They
are kept as XML fragments (``ExtStyleArray``, ``ExtDifferentialStyle``) and
written back byte for byte: openpyxl writes a placeholder that
``package.patch_package`` replaces with the fragment.

Comments lose their formatting (the bold author name Excel puts first, fonts,
colors): the runs are kept as ``comment.rich`` and written back. Their boxes
(``comment.shape``) are written in place of the ones openpyxl makes, and so
are pictures kept as stored (``image.pic_xml``: name, alternative text,
hyperlink, cropping, outline...). The colors used last in the color pickers
(``<mruColors>``, ``wb.recent_colors``) are written with the palette.

openpyxl also writes only the code name and the date system of the workbook
options (``<workbookPr>``): the others are written from
``wb.workbook_properties`` when the importer sets it. And it writes the
protection of a sheet only when the sheet is protected: what a sheet that is
not protected allows (``<sheetProtection deleteRows="0"/>``) is written too.

Shared formulas, defined names of sheets, custom views and alternative content
of data validations are described where they are handled below. Pivot tables
are not read through openpyxl at all (``without_pivots``).
"""

import html
import inspect
import math
import re
import sys
import warnings
from contextlib import contextmanager
from copy import copy

from openpyxl.chartsheet import Chartsheet
from openpyxl.descriptors import base as _descriptors_base
from openpyxl.descriptors.base import Descriptor, NoneSet, Set, String
from openpyxl.descriptors.sequence import NestedSequence
from openpyxl.descriptors.serialisable import KEYWORDS, Serialisable
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import RichText, Text
from openpyxl.comments import Comment
from openpyxl.compat import safe_string, strings
from openpyxl.comments.comment_sheet import CommentRecord, CommentSheet
from openpyxl.comments.shape_writer import ShapeWriter, vmlns as VML_NS
from openpyxl.formatting.formatting import ConditionalFormatting
from openpyxl.formatting.rule import FormatObject, Rule
from openpyxl.packaging import manifest as _manifest
from openpyxl.packaging.relationship import Relationship, RelationshipList, get_rels_path
from openpyxl.packaging.workbook import PivotCache
from openpyxl.reader import excel as _excel_reader
from openpyxl.styles.alignment import Alignment
from openpyxl.styles.cell_style import CellStyle, CellStyleList, StyleArray
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles import fills as _fills
from openpyxl.styles.fills import Fill, PatternFill, Stop
from openpyxl.styles.numbers import BUILTIN_FORMATS_MAX_SIZE
from openpyxl.styles.named_styles import NamedStyle, _NamedCellStyle
from openpyxl.styles.protection import Protection
from openpyxl.styles.styleable import StyleableObject
from openpyxl.styles.stylesheet import Stylesheet
from openpyxl.utils.cell import (
    absolute_coordinate, column_index_from_string, coordinate_to_tuple, get_column_letter, quote_sheetname, range_boundaries,
)
from openpyxl.utils.datetime import WINDOWS_EPOCH, from_ISO8601, to_excel
from openpyxl.reader.workbook import WorkbookParser
from openpyxl.worksheet import _reader as _worksheet_reader
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.cell.cell import MergedCell
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.worksheet.dimensions import ColumnDimension, RowDimension
from openpyxl.worksheet.merge import MergedCellRange
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.worksheet import _writer as _worksheet_writer
from openpyxl.worksheet._writer import WorksheetWriter
from openpyxl.worksheet.print_settings import PRINT_AREA_RE, PrintArea, PrintTitles
from openpyxl.worksheet.protection import SheetProtection
from openpyxl.utils.indexed_list import IndexedList
from openpyxl.workbook._writer import WorkbookWriter
from openpyxl.workbook.function_group import FunctionGroup
from openpyxl.workbook.properties import WorkbookProperties
from openpyxl.styles.colors import ColorList, RgbColor
from openpyxl.writer import excel as _excel_writer
from openpyxl.writer.excel import ExcelWriter
from openpyxl.xml.constants import DRAWING_NS, REL_NS, SHEET_DRAWING_NS, SHEET_MAIN_NS
from openpyxl.workbook.defined_name import DefinedName, DefinedNameDict, DefinedNameList
from openpyxl.xml import functions as _xml_functions
from openpyxl.xml.constants import XML_NS
from openpyxl.xml.functions import Element, SubElement, tostring

from xlsx2txt.comments import write_shape
from xlsx2txt.drawings import write_picture
from xlsx2txt.shapes import full_type
from xlsx2txt.xmlfrag import local_name, self_contained, split_children


class _KnownOperator(NoneSet):
    """An operator openpyxl does not know is dropped instead of failing."""

    def __set__(self, instance, value):
        if value is not None and value not in self.values:
            warnings.warn(f"Conditional formatting rule with an unknown operator {value!r}: the operator is dropped")
            value = None
        super().__set__(instance, value)


class _NumberOrFormula(Descriptor):
    """The value of a conditional formatting threshold (``<cfvo val>``): a
    number, or a formula or name (``TotalMonthlyIncome``), which openpyxl
    refused (it took the rule, or the value, away)."""

    def __set__(self, instance, value):
        if value is not None and not isinstance(value, (int, float)):
            try:
                value = float(value)
            except (TypeError, ValueError):
                value = str(value)
        super().__set__(instance, value)


class _Fills(NestedSequence):
    """The fills of the stylesheet: ``<fill/>`` without a pattern is no fill
    (in a differential format an empty fill keeps meaning "unchanged")."""

    def from_tree(self, node):
        return [Fill.from_tree(el) or PatternFill() for el in node]


class _CellFormats(IndexedList):
    """The cell formats of a workbook being read: a number past the end, or
    something that is not a number, is the default format (the first one)
    instead of an error."""

    def __getitem__(self, index):
        if not isinstance(index, (int, slice)):
            try:
                index = int(index)
            except (TypeError, ValueError):
                warnings.warn(f"Cells refer to a cell format by {index!r}, not a number: they get the default format")
                index = 0
        if isinstance(index, int) and index >= len(self):
            warnings.warn(f"Cells refer to cell formats the workbook does not have (it has {len(self)}): "
                          "they get the default format")
            index = 0
        return super().__getitem__(index)


_cell_formats = CellStyleList._to_array


# The last column and row of a sheet (XFD, 1048576).
MAX_COLUMN, MAX_ROW = 16384, 1048576


def _print_area_from_string(cls, value):
    ranges = []
    for match in PRINT_AREA_RE.finditer(value):
        if match.group("cells"):
            min_col, min_row, max_col, max_row = range_boundaries(match.group("cells"))
            ranges.append(CellRange(min_col=min_col or 1, min_row=min_row or 1, max_col=max_col or MAX_COLUMN,
                                    max_row=max_row or MAX_ROW))
    return cls(ranges)


def _print_range(cells: CellRange) -> str:
    if (cells.min_col, cells.max_col) == (1, MAX_COLUMN):
        return f"${cells.min_row}:${cells.max_row}"  # whole rows
    if (cells.min_row, cells.max_row) == (1, MAX_ROW):
        return f"${get_column_letter(cells.min_col)}:${get_column_letter(cells.max_col)}"  # whole columns
    return absolute_coordinate(cells.coord)


def _print_area_text(self) -> str:
    return ",".join(f"{quote_sheetname(self.title)}!{_print_range(cells)}" for cells in _ordered_ranges(self))


# ---------------------------------------------------------------------------
# Defined names. openpyxl takes any cell-like text of a print area or print
# titles for a range (OFFSET($A$1,0,0,10,3) became $OFF:$OFF,$SET:$SET...),
# drops the names of advanced filters and fails on names of a chart sheet;
# when it writes, it counts the worksheets only for localSheetId, so with a
# chart sheet before them the names went to another sheet, and it takes any
# attribute called "Criteria" or "Extract" for a built-in name.
# ---------------------------------------------------------------------------

_PLAIN_AREA = r"\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?"
_PLAIN_COLS = r"\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}"
_PLAIN_ROWS = r"\$?\d+:\$?\d+"
_PLAIN_RANGE = re.compile(rf"(?:(?:'((?:[^']|'')*)'|([^\s'!,()\[\]]+))!)?({_PLAIN_AREA}|{_PLAIN_COLS}|{_PLAIN_ROWS})(?:,|$)")


def plain_ranges(value: str, title: str | None) -> list[str] | None:
    """The ranges of a list of ranges of the sheet ``title`` (None: of any), None if
    ``value`` is anything else (a formula, a name, #REF!, another sheet)."""
    ranges = []
    position = 0
    while position < len(value):
        match = _PLAIN_RANGE.match(value, position)
        if match is None:
            return None
        quoted, plain, cells = match.groups()
        sheet = quoted.replace("''", "'") if quoted is not None else plain
        if None not in (sheet, title) and sheet.casefold() != title.casefold():
            return None
        ranges.append(cells)
        position = match.end()
    return ranges if ranges and not value.endswith(",") else None


def _assign_names(self) -> None:
    """openpyxl's ``WorkbookParser.assign_names``, keeping the built-in names
    it does not understand as names of the sheet."""
    active = self.wb._active_sheet_index
    if len(self.sheets) != len(self.wb._sheets) and 0 <= active < len(self.sheets):  # some were not read
        names = self.wb.sheetnames
        name = self.sheets[active].name
        self.wb._active_sheet_index = names.index(name) if name in names else 0
    for index, names in self.defined_names.by_sheet().items():
        if index == "global":
            self.wb.defined_names = names
            continue
        # The number counts the sheets that were not read too (modules of
        # Excel 95, sheets whose part is missing): openpyxl took the next ones.
        name = self.sheets[index].name if 0 <= index < len(self.sheets) else None
        try:
            sheet = self.wb[name]
        except KeyError:
            warnings.warn(f"Defined names for sheet index {index} cannot be located")
            continue
        for name, defined in names.items():
            reserved = None if isinstance(sheet, Chartsheet) else defined.is_reserved
            ranges = plain_ranges(defined.value or "", sheet.title) if reserved in ("Print_Area", "Print_Titles") else None
            if reserved == "_FilterDatabase" and sheet.auto_filter:
                continue  # written again for the sheet's filter; without one it is the list of an advanced filter
            if reserved == "Print_Area" and ranges:
                sheet._print_area = PrintArea.from_string(defined.value)
            elif reserved == "Print_Titles" and ranges and _are_titles(ranges):
                titles = PrintTitles.from_string(defined.value)
                sheet._print_rows, sheet._print_cols = titles.rows, titles.cols
            else:
                if not hasattr(sheet, "defined_names"):
                    sheet.defined_names = DefinedNameDict()
                sheet.defined_names[name] = defined


def _are_titles(ranges: list[str]) -> bool:
    """Whole rows, whole columns or one of each."""
    rows = [r for r in ranges if re.fullmatch(_PLAIN_ROWS, r)]
    cols = [r for r in ranges if re.fullmatch(_PLAIN_COLS, r)]
    return len(rows) <= 1 and len(cols) <= 1 and len(rows) + len(cols) == len(ranges)


def _write_names(self) -> None:
    """openpyxl's ``WorkbookWriter.write_names``, with the number of a sheet
    among all sheets, chart sheets included, and names as they are."""
    result = list(self.wb.defined_names.values())
    for index, sheet in enumerate(self.wb._sheets):
        own = getattr(sheet, "defined_names", None) or {}
        for defined in own.values():
            if defined.name == "_xlnm._FilterDatabase" and getattr(sheet, "auto_filter", None):
                continue  # a filter added by hand
            defined.localSheetId = index
            result.append(defined)
        if isinstance(sheet, Chartsheet):
            continue
        if sheet.auto_filter:
            value = f"{quote_sheetname(sheet.title)}!{sheet.auto_filter}"
            result.append(DefinedName(name="_xlnm._FilterDatabase", localSheetId=index, hidden=True, attr_text=value))
        for name, value in (("_xlnm.Print_Titles", sheet.print_titles), ("_xlnm.Print_Area", sheet.print_area)):
            if value and name not in own:
                result.append(DefinedName(name=name, localSheetId=index, attr_text=value))
    self.package.definedNames = DefinedNameList(definedName=result)


def _defined_name_attributes(self):
    """openpyxl's ``DefinedName.__iter__`` without its prefix for built-in
    names, which have it already."""
    for key in self.__attrs__:
        value = getattr(self, key)
        if key != "attr_text" and value is not None:
            yield key, safe_string(value)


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


_named_style.__wrapped__ = _named_style_init  # the attributes it takes, for _bad_attributes


def _expand_named_style(self, style_ref):
    """openpyxl's ``Stylesheet._expand_named_style``, keeping whether a
    built-in style was changed (``customBuiltin``) and the level of an
    outline style (``iLevel``: RowLevel_1, ColLevel_2...)."""
    named = _openpyxl_expand_named_style(self, style_ref)
    named.customBuiltin = style_ref.customBuiltin
    named.iLevel = style_ref.iLevel
    named.format_number = style_ref.xfId
    xf = self.cellStyleXfs[style_ref.xfId]
    applied = {"font": xf.applyFont, "fill": xf.applyFill, "border": xf.applyBorder, "numFmt": xf.applyNumberFormat,
               **getattr(xf, "applied_as_read", {})}
    named.excludes = [part for part in STYLE_PARTS_APPLIED if applied.get(part) is not None
                      and str(applied[part]).lower() in ("0", "false")]
    return named


def _merge_named_styles(self):
    """openpyxl's ``Stylesheet._merge_named_styles``, with the style Normal
    of files that name no styles (Apache POI, SheetJS and others write such):
    it is the first format of a style, or the first font, and columns and rows
    are measured with its font. openpyxl took its own, Calibri 11 or 12."""
    named = self.cellStyles.cellStyle
    if self.fonts and self.fills and self.borders and not any(
            style.xfId == 0 or style.builtinId == 0 or style.name == "Normal" for style in named):
        if not self.cellStyleXfs.xf:
            self.cellStyleXfs.xf = [CellStyle()]
        self.cellStyles.cellStyle = [_NamedCellStyle(name="Normal", xfId=0, builtinId=0), *named]
    return _openpyxl_merge_named_styles(self)


_openpyxl_merge_named_styles = Stylesheet._merge_named_styles


# What a named style may leave out ("Style includes" in Excel: Percent is a
# number format only), and what a cell may have of its own.
STYLE_PARTS_APPLIED = {"numFmt": "applyNumberFormat", "font": "applyFont", "fill": "applyFill",
                       "border": "applyBorder", "alignment": "applyAlignment", "protection": "applyProtection"}


def _cell_style_init(self, *args, applyAlignment=None, applyProtection=None, **kwargs):
    """openpyxl works out these two; a named style may say 0."""
    _openpyxl_cell_style_init(self, *args, applyAlignment=applyAlignment, applyProtection=applyProtection, **kwargs)
    self.applied_as_read = {"alignment": applyAlignment, "protection": applyProtection}


_openpyxl_cell_style_init = CellStyle.__init__
_cell_style_init.__wrapped__ = _openpyxl_cell_style_init  # the attributes it takes, for _bad_attributes


def _mark_applied(wb, tree) -> None:
    """Write which parts of its format a cell has of its own, not from its
    named style (``applyFont="1"``...): openpyxl drops it, and changing the
    style in Excel would change those cells too. As Excel does, it is
    written where the part differs from the style's."""
    parts = {child.tag.rsplit("}", 1)[-1]: child for child in tree}
    styles = list(parts.get("cellStyleXfs", ()))
    for named, xf in zip(wb._named_styles, styles):
        for part in getattr(named, "excludes", None) or ():
            xf.set(STYLE_PARTS_APPLIED[part], "0")
    for xf in parts.get("cellXfs", ()):
        base = styles[int(xf.get("xfId", 0))] if int(xf.get("xfId", 0)) < len(styles) else {}
        for name, key in (("applyNumberFormat", "numFmtId"), ("applyFont", "fontId"), ("applyFill", "fillId"),
                          ("applyBorder", "borderId")):
            if xf.get(key, "0") != base.get(key, "0"):
                xf.set(name, "1")


def _as_name(self):
    """openpyxl's ``NamedStyle.as_name``, writing ``customBuiltin`` and ``iLevel``."""
    named = _openpyxl_as_name(self)
    named.customBuiltin = getattr(self, "customBuiltin", None)
    named.iLevel = getattr(self, "iLevel", None)
    return named


def _normalise_numbers(self) -> None:
    """openpyxl's ``Stylesheet._normalise_numbers``, which numbers the formats
    anew: a cell with a number the workbook has no format for got the one
    with that new number, and a percentage became a time."""
    custom = self.custom_formats
    missing = sorted({style.numFmtId for style in self.cell_styles
                      if style.numFmtId >= BUILTIN_FORMATS_MAX_SIZE and style.numFmtId not in custom})
    for style in self.cell_styles if missing else ():
        if style.numFmtId in missing:
            style.numFmtId = 0
    if missing:
        warnings.warn(f"Cells refer to number formats the workbook does not have ({', '.join(map(str, missing))}): "
                      "they get the format General")
    _openpyxl_normalise_numbers(self)


_openpyxl_normalise_numbers = Stylesheet._normalise_numbers
_openpyxl_expand_named_style = Stylesheet._expand_named_style
_openpyxl_as_name = NamedStyle.as_name


# ---------------------------------------------------------------------------
# Extensions of cell formats and differential formats
# ---------------------------------------------------------------------------

PLACEHOLDER_URI = "urn:xlsx2txt:extLst"
# What openpyxl writes for a kept <extLst> (see RawExtensions.to_tree).
PLACEHOLDER = re.compile(r'<extLst>\s*<ext uri="' + re.escape(PLACEHOLDER_URI) + r'" xml="([^"]*)"\s*/>\s*</extLst>')


def restore_extensions(xml: str) -> str:
    """Put the kept ``<extLst>`` fragments in place of openpyxl's placeholders."""
    if PLACEHOLDER_URI not in xml:
        return xml
    return PLACEHOLDER.sub(lambda match: html.unescape(match.group(1)), xml)


class RawExtensions:
    """An ``<extLst>`` kept as text. openpyxl writes it as a placeholder
    (``<extLst><ext uri=PLACEHOLDER_URI xml="..."/></extLst>``): parsing the
    fragment into openpyxl's tree would change its prefixes and namespace
    declarations."""

    def __init__(self, xml: str):
        self.xml = xml

    def to_tree(self, tagname=None, idx=None, namespace=None):
        node = Element("extLst")
        SubElement(node, "ext", {"uri": PLACEHOLDER_URI, "xml": self.xml})
        return node

    def __eq__(self, other):
        return isinstance(other, RawExtensions) and other.xml == self.xml

    def __hash__(self):
        return hash(self.xml)


class ExtStyleArray(StyleArray):
    """A cell format (openpyxl's array of ids) with its ``<extLst>``: two
    formats that differ only by it stay two formats."""

    def __new__(cls, args, extLst: str):
        self = super().__new__(cls, args)
        self.extLst = extLst
        return self

    def __eq__(self, other):
        return isinstance(other, StyleArray) and tuple(self) == tuple(other) \
            and getattr(other, "extLst", None) == self.extLst

    def __ne__(self, other):
        return not self == other

    def __hash__(self):
        return hash((tuple(self), self.extLst))

    def __copy__(self):
        return ExtStyleArray(self, self.extLst)

    def __deepcopy__(self, memo):
        return self.__copy__()


class ExtCellStyle(CellStyle):
    """``<xf>`` written with its kept ``<extLst>``."""

    extLst = None  # a RawExtensions, not openpyxl's (empty) ExtensionList
    # openpyxl's metaclass takes these from the class body only.
    __attrs__ = CellStyle.__attrs__
    __nested__ = CellStyle.__nested__
    __elements__ = CellStyle.__elements__ + ("extLst",)


class ExtDifferentialStyle(DifferentialStyle):
    """``<dxf>`` with its kept ``<extLst>`` (a RawExtensions)."""

    __attrs__ = DifferentialStyle.__attrs__
    __nested__ = DifferentialStyle.__nested__
    __elements__ = DifferentialStyle.__elements__ + ("extLst",)


ExtCellStyle.__namespaced__ = CellStyle.__namespaced__
ExtDifferentialStyle.__namespaced__ = DifferentialStyle.__namespaced__


def with_extensions(dxf: DifferentialStyle, xml: str) -> ExtDifferentialStyle:
    result = ExtDifferentialStyle(font=dxf.font, numFmt=dxf.numFmt, fill=dxf.fill, alignment=dxf.alignment,
                                  border=dxf.border, protection=dxf.protection)
    result.extLst = RawExtensions(xml)
    return result


def style_extensions(xml: str) -> tuple[dict[int, str], dict[int, str]]:
    """The ``<extLst>`` of the cell formats and of the differential formats
    of a styles part, by position, as self-contained fragments."""
    root, children = split_children(xml)
    found: dict[str, dict[int, str]] = {"cellXfs": {}, "dxfs": {}}
    for child in children:
        name = local_name(child)
        if name not in found or "extLst" not in child:
            continue
        for index, item in enumerate(split_children(child)[1]):
            ext = next((c for c in split_children(item)[1] if local_name(c) == "extLst"), None)
            if ext is not None:
                for owner in (item, child):  # namespaces declared on the format, the list, the root
                    ext = self_contained(ext, re.match(r"<[^>]*>", owner).group(0))
                found[name][index] = self_contained(ext, root)
    return found["cellXfs"], found["dxfs"]


# What a differential format switches off and openpyxl cannot write: bold,
# italic... off (it writes nothing for False), no underline, no fill (in a
# differential format a fill without a pattern is solid), no border (a side
# with style="none" or without a style: openpyxl writes <border/>).
_SIDE = r"<(?:\w+:)?(?:left|right|top|bottom|diagonal|vertical|horizontal|start|end)\b"
_DXF_OFF = re.compile(
    r'<(?:\w+:)?(?:b|i|strike|outline|shadow|condense|extend)\s+val="(?:0|false)"'
    r'|<(?:\w+:)?u\s+val="none"|\bpatternType="none"'
    rf'|{_SIDE}[^>]*\bstyle="none"|{_SIDE}(?![^>]*\bstyle=)[^>]*?/>')


def raw_dxfs(xml: str) -> dict[int, str]:
    """``{position: <dxf>}`` of the differential formats of a styles part
    that switch off what openpyxl cannot write (see ``_DXF_OFF``), as
    self-contained fragments."""
    if "dxf" not in xml:
        return {}
    root, children = split_children(xml)
    found = {}
    for child in children:
        if local_name(child) != "dxfs" or not _DXF_OFF.search(child):
            continue
        for index, item in enumerate(split_children(child)[1]):
            if _DXF_OFF.search(item):
                found[index] = _canonical_dxf(item, [re.match(r"<[^>]*>", child).group(0), root])
    return found


_MAIN_DECL = ' xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'


def _canonical_dxf(item: str, owners: list[str]) -> str:
    """``<dxf>`` in the main namespace with its children self-contained (the
    same text however the part was written: prefixed or not)."""
    start, children = split_children(item)
    parts = []
    for child in children:
        for owner in [start] + owners:  # namespaces declared on the format, the list, the root
            child = self_contained(child, owner)
        if not re.match(r"<\w+:", child):  # unprefixed: in the main namespace like the format
            child = child.replace(_MAIN_DECL, "", 1)
        parts.append(child)
    return f"<dxf{_MAIN_DECL}>" + "".join(parts) + "</dxf>"


class RawDifferentialStyle(ExtDifferentialStyle):
    """A ``<dxf>`` written as it was stored (``xml``); its parsed parts are
    kept for comparisons and summaries. openpyxl writes a placeholder that
    ``restore_extensions`` replaces with the format's children."""

    def to_tree(self, tagname=None, idx=None, namespace=None):
        node = Element("dxf")
        root, children = split_children(self.xml)
        # Prefixed children declare their namespace (see _canonical_dxf); the
        # others are in the main namespace, the styles part's default one.
        node.append(RawExtensions("".join(children)).to_tree())
        return node

    def __eq__(self, other):
        return isinstance(other, RawDifferentialStyle) and other.xml == self.xml

    def __hash__(self):
        return hash(self.xml)


def with_xml(dxf: DifferentialStyle, xml: str) -> RawDifferentialStyle:
    result = RawDifferentialStyle(font=dxf.font, numFmt=dxf.numFmt, fill=dxf.fill, alignment=dxf.alignment,
                                  border=dxf.border, protection=dxf.protection)
    result.extLst = getattr(dxf, "extLst", None)
    result.xml = xml
    return result


# What Excel writes in every styles part: the default slicer and timeline
# styles, the same as having none.
_DEFAULT_STYLE_EXTENSION = re.compile(
    r'<(?:\w+:)?(?:slicerStyles\s+defaultSlicerStyle="SlicerStyleLight1"'
    r'|timelineStyles\s+defaultTimelineStyle="TimeSlicerStyleLight1")\s*/>')


def stylesheet_extensions(xml: str) -> str | None:
    """The ``<extLst>`` of a styles part (custom slicer and timeline styles,
    their formats), self-contained; None when it holds only the defaults."""
    root, children = split_children(xml)
    ext_list = next((child for child in children if local_name(child) == "extLst"), None)
    if ext_list is None:
        return None
    for ext in split_children(ext_list)[1]:
        inner = split_children(ext)[1]
        if not (len(inner) == 1 and _DEFAULT_STYLE_EXTENSION.fullmatch(inner[0].strip())):
            return self_contained(ext_list, root)
    return None


_apply_stylesheet = _excel_reader.apply_stylesheet


# The parts of a cell format: the list of the workbook, the number in a format.
_FORMAT_PARTS = {"_fonts": "fontId", "_fills": "fillId", "_borders": "borderId", "_alignments": "alignmentId",
                 "_protections": "protectionId"}


def _number_formats_as_openpyxl(wb) -> None:
    """Number the parts of the cell formats read as openpyxl expects them.

    A cell refers to a named style by its place among the formats of styles
    (``cellStyleXfs``), openpyxl by the one in its list of named styles:
    where some formats have no name (LibreOffice writes such), cells got the
    name of another style. And a cell without a format has the first cell
    format, for openpyxl the first font, fill, border and no alignment: the
    parts of the first format change places with those."""
    formats = [copy(style) for style in wb._cell_styles]
    if not formats:
        return
    places = {getattr(named, "format_number", None): place for place, named in enumerate(wb._named_styles)}
    normal = next((place for place, named in enumerate(wb._named_styles) if named.builtinId == 0 or named.name == "Normal"),
                  len(wb._named_styles))  # (a number past the end: no named style)
    for style in formats:
        style.xfId = places.get(style.xfId, normal)
    wb.fonts_as_read = list(wb._fonts)  # phonetic guides refer to them by number
    for name, key in _FORMAT_PARTS.items():
        first = getattr(formats[0], key)
        parts = list(getattr(wb, name))
        if not 0 < first < len(parts):
            continue
        parts[0], parts[first] = parts[first], parts[0]
        setattr(wb, name, IndexedList(parts))
        for style in formats:
            number = getattr(style, key)
            setattr(style, key, first if number == 0 else 0 if number == first else number)
    wb._cell_styles = _CellFormats(formats)
    for named in wb._named_styles:
        named.bind(wb)


def _write_default_format(wb, tree) -> None:
    """Write the alignment and protection of the first cell format, which
    cells without a format have (Excel in Chinese, Japanese and Korean
    centers them): openpyxl writes none for the number 0. A fill of that
    format gets a number of its own: for Excel the first one is no fill,
    whatever it says."""
    parts = {child.tag.rsplit("}", 1)[-1]: child for child in tree}
    fills = parts.get("fills")
    if fills is not None and len(fills) and wb._fills[0] != PatternFill():
        fills.append(fills[0])
        fills[0] = PatternFill().to_tree("fill")
        fills.set("count", str(len(fills)))
        for kind in ("cellStyleXfs", "cellXfs"):
            for xf in parts.get(kind, ()):
                if xf.get("fillId", "0") == "0":
                    xf.set("fillId", str(len(fills) - 1))
    for name, key, tag, nothing in (("_protections", "protectionId", "protection", Protection()),
                                    ("_alignments", "alignmentId", "alignment", Alignment())):
        default = getattr(wb, name)[0]
        if default == nothing:
            continue
        styles = [named._style for named in wb._named_styles]
        for style, xf in [*zip(styles, parts.get("cellStyleXfs", ())), *zip(wb._cell_styles, parts.get("cellXfs", ()))]:
            if getattr(style, key) == 0 and not any(child.tag.rsplit("}", 1)[-1] == tag for child in xf):
                after = tag == "protection" and len(xf) and xf[0].tag.rsplit("}", 1)[-1] == "alignment"
                xf.insert(1 if after else 0, default.to_tree(tag))
        for style, xf in zip(wb._cell_styles, parts.get("cellXfs", ())):
            if getattr(style, key) == 0 and style.xfId < len(styles) and getattr(styles[style.xfId], key):
                xf.set(STYLE_PARTS_APPLIED[tag], "1")


def _apply_stylesheet_with_extensions(archive, wb):
    result = _apply_stylesheet(archive, wb)
    _number_formats_as_openpyxl(wb)
    try:
        xml = archive.read("xl/styles.xml").decode("utf-8")  # the part openpyxl reads
    except KeyError:
        return result
    differential = wb._differential_styles.styles
    for index, fragment in raw_dxfs(xml).items():
        if index < len(differential):
            differential[index] = with_xml(differential[index], fragment)
    if "extLst" not in xml:
        return result
    xfs, dxfs = style_extensions(xml)
    if xfs:
        formats = list(wb._cell_styles)
        for index, ext in xfs.items():
            if index < len(formats):
                formats[index] = ExtStyleArray(formats[index], ext)
        wb._cell_styles = _CellFormats(formats)
    for index, ext in dxfs.items():
        if index < len(differential) and not isinstance(differential[index], RawDifferentialStyle):
            differential[index] = with_extensions(differential[index], ext)
    return result


_xf_from_array = CellStyle.from_array.__func__


def _from_array(cls, style):
    ext = getattr(style, "extLst", None)
    if not ext:
        return _xf_from_array(cls, style)
    xf = _xf_from_array(ExtCellStyle, style)
    xf.extLst = RawExtensions(ext)
    return xf


_styleable_init = StyleableObject.__init__


def _styleable(self, sheet, style_array=None):
    _styleable_init(self, sheet, style_array)
    ext = getattr(style_array, "extLst", None)
    if ext:  # openpyxl copies the format into a plain array
        self._style = ExtStyleArray(self._style, ext)


def _has_style(self) -> bool:
    if self._style is not None and (any(self._style) or getattr(self._style, "extLst", None)):
        return True
    # A cell written with the default format on purpose, over that of its
    # row or column (set by the importer).
    cells = getattr(self.parent, "default_format_cells", None)
    return cells is not None and (getattr(self, "row", None), getattr(self, "column", None)) in cells


def _write_workbook_properties(self) -> None:
    """Write the workbook's options as they were read (``wb.workbook_properties``,
    set by the importer) instead of only the code name and the date system."""
    _write_properties(self)
    kept = getattr(self.wb, "workbook_properties", None)
    if kept is not None:
        props = copy(kept)
        props.codeName = self.package.workbookPr.codeName
        props.date1904 = self.package.workbookPr.date1904
        self.package.workbookPr = props


_write_properties = WorkbookWriter.write_properties


def _comment_sheet_from_tree(cls, node):
    """openpyxl's ``CommentSheet.from_tree``: an author without a name became
    "None", and the properties of a comment's box (``<commentPr>``, the same
    as in its VML shape, which xlsx2txt keeps) made the workbook unreadable."""
    for author in node.iter(f"{{{SHEET_MAIN_NS}}}author"):
        author.text = author.text or ""
    for comment in node.iter(f"{{{SHEET_MAIN_NS}}}comment"):
        for properties in comment.findall(f"{{{SHEET_MAIN_NS}}}commentPr"):
            comment.remove(properties)
    return _lenient_from_tree(cls, node)


def _comments(self):
    """Comments with their formatted runs (``comment.rich``): openpyxl keeps
    only the text."""
    authors = self.authors.author
    for record in self.commentList:
        # A broken file may refer to an author it does not have.
        author = authors[record.authorId] if 0 <= (record.authorId or 0) < len(authors) else ""
        comment = Comment(record.content, author, record.height, record.width)
        if any(run.rPr is not None for run in record.text.r):
            comment.rich = CellRichText.from_tree(record.text.to_tree())
        comment.shape = getattr(record, "box", None)  # set by _comment_record when writing
        yield record.ref, comment


_BOX_PLACEHOLDER = re.compile(rb"<[\w.:-]+ xlsx2txtBox=\"(\d+)\"\s*/>")


def _write_comment_shapes(self, root):
    """openpyxl's ``ShapeWriter.write``, writing the boxes kept with the
    comments (``comment.shape``, see :mod:`xlsx2txt.comments`) as they were."""
    if not hasattr(root, "findall"):
        root = Element("xml")
    for shape in root.findall(f"{{{VML_NS}}}shape[@type='#_x0000_t202']"):
        root.remove(shape)
    if root.find(f"{{{VML_NS}}}shapetype[@id='_x0000_t202']") is None:
        self.add_comment_shapetype(root)
    boxes = []
    for index, (coord, comment) in enumerate(self.comments, 1026):
        box = getattr(comment, "shape", None)
        if box:
            row, column = coordinate_to_tuple(coord)
            boxes.append(write_shape(box, "_x0000_s%04d" % index, row - 1, column - 1).encode("utf-8"))
            SubElement(root, f"{{{VML_NS}}}shape", {"xlsx2txtBox": str(len(boxes) - 1)})
        else:
            self.add_comment_shape(root, index, coord, comment.height, comment.width)
    return _BOX_PLACEHOLDER.sub(lambda match: boxes[int(match.group(1))], tostring(root))


def _comment_record(cls, cell):
    record = _comment_from_cell(cls, cell)
    record.box = getattr(cell._comment, "shape", None)
    rich = getattr(cell._comment, "rich", None)
    if rich:
        record.text = Text(r=[RichText(rPr=run.font, t=run.text) if isinstance(run, TextBlock) else RichText(t=run)
                              for run in rich])
    return record


_comment_from_cell = CommentRecord.from_cell.__func__


_PIC_PLACEHOLDER = re.compile(rb"<[\w.:-]+(?: xmlns(?::[\w.-]+)?=\"[^\"]*\")* xlsx2txtPic=\"(\d+)\"\s*/>")
_PIC = f"{{{SHEET_DRAWING_NS}}}pic"
_BLIP = f"{{{DRAWING_NS}}}blip"
_EMBED = f"{{{REL_NS}}}embed"


def _picture_part(writer, name: str, content: bytes) -> str:
    """Write a file a picture uses besides its image (once per writer); its
    part name, as a relationship target."""
    parts = writer.__dict__.setdefault("xlsx2txt_media", {})
    if name not in parts:
        from xlsx2txt.package import _IMAGE_TYPES
        extension = name.rsplit(".", 1)[-1] if "." in name else "bin"
        names = set(writer._archive.namelist())
        number = 1
        while f"xl/media/picture{number}.{extension}" in names:
            number += 1
        part = f"xl/media/picture{number}.{extension}"
        writer._archive.writestr(part, content)
        if f".{extension}" not in _manifest.mimetypes.types_map[True]:  # openpyxl declares the extensions it finds
            _manifest.mimetypes.add_type(_IMAGE_TYPES.get(extension.lower(), "application/octet-stream"),
                                         f".{extension}")
        parts[name] = "/" + part
    return parts[name]


def _write_drawing(self, drawing) -> None:
    """openpyxl's ``ExcelWriter._write_drawing``, writing pictures kept as
    stored (``image.pic_xml``, see :func:`xlsx2txt.drawings.picture_xml`) in
    place of the frames openpyxl makes, with their hyperlinks and other
    pictures (``image.pic_media``: an SVG, an HD photo)."""
    self._drawings.append(drawing)
    drawing._id = len(self._drawings)
    for chart in drawing.charts:
        self._charts.append(chart)
        chart._id = len(self._charts)
    for img in drawing.images:
        self._images.append(img)
        img._id = len(self._images)
    rels_path = get_rels_path(drawing.path)[1:]
    tree = drawing._write()
    stored = {index: obj for index, obj in enumerate(drawing.charts + drawing.images, 1)
              if getattr(obj, "pic_xml", None)}
    pictures = []
    if stored:
        parents = {child: parent for parent in tree.iter() for child in parent}
        # openpyxl's drawing elements have no namespace (it is the default one).
        for pic in [element for element in tree.iter() if element.tag in (_PIC, "pic")]:
            blip = next((element for element in pic.iter() if element.tag in (_BLIP, "blip")), None)
            embed = blip.get(_EMBED) if blip is not None else None
            obj = stored.get(int(embed[3:])) if embed and embed[3:].isdigit() else None
            if obj is None:
                continue
            mapping = {}
            for old_id, rel in obj.pic_rels.items():
                if "file" in rel:  # another picture of its own: an SVG, an HD photo
                    target = _picture_part(self, rel["file"], obj.pic_media[rel["file"]])
                else:
                    target = rel["target"]
                drawing._rels.append(Relationship(Type=full_type(rel["type"]), Target=target,
                                                  TargetMode="External" if rel.get("external") else None))
                mapping[old_id] = f"rId{len(drawing._rels)}"  # the ids _write_rels() gives
            shape_id = int(embed[3:])
            pictures.append(write_picture(obj.pic_xml, shape_id, embed, mapping).encode("utf-8"))
            parent = parents[pic]
            parent[list(parent).index(pic)] = Element(pic.tag, {"xlsx2txtPic": str(len(pictures) - 1)})
    xml = tostring(tree)
    if pictures:
        xml = _PIC_PLACEHOLDER.sub(lambda match: pictures[int(match.group(1))], xml)
    self._archive.writestr(drawing.path[1:], xml)
    self._archive.writestr(rels_path, tostring(drawing._write_rels()))
    self.manifest.append(drawing)


def _write_stylesheet(wb):
    """openpyxl's ``write_stylesheet``, also writing the colors used last in
    the color pickers (``wb.recent_colors``, set by the importer)."""
    tree = _openpyxl_write_stylesheet(wb)
    _write_default_format(wb, tree)
    _mark_applied(wb, tree)
    recent = getattr(wb, "recent_colors", None)
    if recent:
        colors = ColorList(indexedColors=wb._colors, mruColors=recent).to_tree()
        for index, child in enumerate(tree):
            if child.tag.rsplit("}", 1)[-1] == "colors":
                tree[index] = colors
                break
    return tree


_openpyxl_write_stylesheet = _excel_writer.write_stylesheet


def _write_format(self) -> None:
    """openpyxl's ``WorksheetWriter.write_format``, unless the sheet has no
    ``<sheetFormatPr>``: openpyxl writes a row height of 15, and without one
    Excel takes that of the default font."""
    if not getattr(self.ws, "no_sheet_format", False):
        _openpyxl_write_format(self)


_openpyxl_write_format = WorksheetWriter.write_format


def _bind_properties(self) -> None:
    """openpyxl's ``WorksheetReader.bind_properties``, noting that the sheet
    has no ``<sheetFormatPr>`` (see :func:`_write_format`)."""
    _openpyxl_bind_properties(self)
    self.ws.no_sheet_format = getattr(self.parser, "sheet_format", None) is None


_openpyxl_bind_properties = _worksheet_reader.WorksheetReader.bind_properties


def _write_protection(self) -> None:
    """openpyxl's ``WorksheetWriter.write_protection``, also writing what is
    allowed on a sheet that is not protected (Excel keeps it for the next
    time it is): openpyxl writes ``<sheetProtection>`` only when the sheet is
    protected."""
    protection = self.ws.protection
    if protection.sheet or protection.to_tree().attrib != _DEFAULT_PROTECTION:
        self.xf.send(protection.to_tree())


_DEFAULT_PROTECTION = SheetProtection().to_tree().attrib


class DroppedAttributeWarning(UserWarning):
    """An attribute openpyxl cannot take was dropped. Reported once, in the
    manifest (the exporter records the warnings of its read); the other
    reads of the same parts stay quiet."""


warnings.filterwarnings("ignore", category=DroppedAttributeWarning)


def _bad_attributes(cls, node) -> dict[str, str]:
    """``{attribute: why}`` of the attributes of ``node`` openpyxl's ``cls``
    cannot take: names it does not know, values its descriptors refuse."""
    parameters = inspect.signature(cls.__init__).parameters
    takes_any = any(p.kind is inspect.Parameter.VAR_KEYWORD for p in parameters.values())
    probe = cls.__new__(cls)
    bad = {}
    for key, value in node.attrib.items():
        if key.startswith("{"):
            continue  # openpyxl handles (or drops) namespaced attributes
        name = f"_{key}" if key in KEYWORDS else key.replace("-", "_")
        if name not in parameters and not takes_any:
            bad[key] = "unknown attribute"
            continue
        if isinstance(getattr(cls, name, None), Descriptor):
            try:
                setattr(probe, name, value)
            except (TypeError, ValueError) as error:
                bad[key] = str(error)
    return bad


def _lenient_from_tree(cls, node):
    """openpyxl's ``Serialisable.from_tree``, dropping with a warning the
    attributes it cannot take (an unknown name, an invalid value: a sheet
    state "show", a color "FED+") instead of failing to read the workbook:
    Excel repairs such files. An attribute spelled in another letter case
    (``builtInId``) is read under its name."""
    try:
        return _openpyxl_from_tree(cls, node)
    except (TypeError, ValueError) as error:
        # Drawings, charts and pivot tables have their own ways (kept as
        # stored, reported) when openpyxl cannot read them.
        if not cls.__module__.startswith(_LENIENT_MODULES):
            raise
        original = dict(node.attrib)
        respelled = _respell_attributes(cls, node)
        bad = _bad_attributes(cls, node)
        if not bad and not respelled:
            raise
        dropped = {key: node.attrib.pop(key) for key in bad}
        try:
            result = _openpyxl_from_tree(cls, node)
        except (TypeError, ValueError):
            node.attrib.clear()  # a required attribute: the first error says more
            node.attrib.update(original)
            raise error from None
        tag = node.tag.rsplit("}", 1)[-1] if isinstance(node.tag, str) else cls.__name__
        for key, name in respelled.items():
            warnings.warn(f"<{tag}>: attribute {key} is read as {name}", DroppedAttributeWarning)
        for key, why in bad.items():
            warnings.warn(f"<{tag}>: attribute {key}={dropped[key]!r} cannot be read and is dropped ({why})",
                          DroppedAttributeWarning)
        return result


def _respell_attributes(cls, node) -> dict[str, str]:
    """Rename in ``node`` the attributes ``cls`` knows in another letter case;
    returns ``{spelling: name}``."""
    parameters = inspect.signature(cls.__init__).parameters
    known = {name.lower(): name for name in parameters if name not in ("self", "args", "kwargs")}
    respelled = {}
    for key in list(node.attrib):
        name = known.get(key.lower())
        if not key.startswith("{") and key not in parameters and name and name not in node.attrib:
            node.attrib[name] = node.attrib.pop(key)
            respelled[key] = name
    return respelled


_openpyxl_from_tree = Serialisable.from_tree.__func__
_LENIENT_MODULES = ("openpyxl.styles.", "openpyxl.packaging.", "openpyxl.workbook.", "openpyxl.worksheet.",
                    "openpyxl.formatting.", "openpyxl.cell.", "openpyxl.comments.")


def _exact_from_excel(value, epoch=WINDOWS_EPOCH, timedelta=False):
    """openpyxl's ``from_excel`` for cells with a date format, giving the
    number itself when the date would not give it back to Excel's precision
    (15 significant digits): a fraction finer than a millisecond
    (45000.123456789), a number outside the dates (Excel shows ##### for
    2958466; openpyxl made it a #VALUE! error)."""
    try:
        result = _openpyxl_from_excel(value, epoch, timedelta=timedelta)
        back = to_excel(result, epoch)
        return result if back == value or f"{back:.15g}" == f"{value:.15g}" else value
    except (OverflowError, ValueError, TypeError):
        return value


_openpyxl_from_excel = _worksheet_reader.from_excel

_CELL_REFERENCE = re.compile(r"\$?([A-Z]{1,3})\$?([1-9][0-9]*)")


_NUMBER = re.compile(r"\s*[+-]?(?:[0-9]+\.?[0-9]*|\.[0-9]+)(?:[eE][+-]?[0-9]+)?\s*")


def _check_value(self, element) -> None:
    """Make the value of a cell that is not of the cell's type a text (a
    shared string the workbook does not have: no value), with a warning per
    sheet: openpyxl failed to read the whole workbook."""
    node = element.find(_worksheet_reader.VALUE_TAG)
    if node is None or not node.text:
        return
    kind, text = element.get("t", "n"), node.text
    if kind == "n":
        if _NUMBER.fullmatch(text) and math.isfinite(float(text)):
            return
        expected = "a number"
    elif kind == "s":
        if text.strip().isdecimal() and int(text) < len(self.shared_strings):
            return
        expected = "the number of a shared string"
    elif kind == "b":
        if _NUMBER.fullmatch(text) and text.strip().lstrip("+-").isdecimal():
            return
        expected = "a boolean"
    elif kind == "d":
        try:
            from_ISO8601(text)
            return
        except (TypeError, ValueError):
            expected = "a date"
    else:
        return
    if kind == "s":
        element.remove(node)
    else:
        element.set("t", "str")
    if not getattr(self, "_bad_value", False):  # once per sheet
        self._bad_value = True
        warnings.warn(f"Cell {element.get('r', '')}: the value {text[:40]!r} is not {expected}, it is "
                      f"{'dropped' if kind == 's' else 'read as text'}, as are any other such values on the sheet",
                      DroppedAttributeWarning)


def _parse_cell(self, element):
    """openpyxl's ``WorkSheetParser.parse_cell``, reading what Excel repairs
    instead of failing to read the workbook: a cell reference that is not
    one (``r="B"``, ``r="1_1"``) is dropped with a warning, and the cell takes
    its place after the one before, as when there is none; a boolean given
    as ``true`` or ``false`` is read as 1 or 0, a value that is not of the
    type of its cell (``<v>NaN</v>`` in a number) as text. The last result of
    a formula is kept in ``cached_values``."""
    coordinate = element.get("r")
    if coordinate is not None and not _CELL_REFERENCE.fullmatch(coordinate.upper()):
        del element.attrib["r"]
        if not getattr(self, "_bad_reference", False):  # once per sheet
            self._bad_reference = True
            warnings.warn(f"<c>: attribute r={coordinate!r} cannot be read and is dropped (not a cell "
                          "reference), as are any other such references on the sheet", DroppedAttributeWarning)
    if element.get("t") == "b":
        value = element.find(_worksheet_reader.VALUE_TAG)
        if value is not None and value.text and value.text.strip().lower() in ("true", "false"):
            value.text = "1" if value.text.strip().lower() == "true" else "0"
    _check_value(self, element)
    if self.data_only or element.find(_worksheet_reader.FORMULA_TAG) is None:
        return _openpyxl_parse_cell(self, element)
    # The last result of a formula, as reading the workbook again with
    # data_only would give it (which took as long as the first reading).
    counter, rich_text = self.col_counter, self.rich_text
    self.data_only, self.rich_text = True, False
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            cached = _openpyxl_parse_cell(self, element)
    finally:
        self.data_only, self.rich_text, self.col_counter = False, rich_text, counter
    cell = _openpyxl_parse_cell(self, element)
    self.__dict__.setdefault("cached_values", {})[cell["row"], cell["column"]] = cached["value"]
    return cell


def _bind_cells(self):
    """openpyxl's ``WorksheetReader.bind_cells``, keeping the last results of
    the formulas (``ws.cached_values``: ``{(row, column): value}``)."""
    _openpyxl_bind_cells(self)
    self.ws.cached_values = self.parser.__dict__.get("cached_values", {})
    # Empty cells with the default format: in a formatted row or column that
    # is a format of their own (see default_format_cells).
    self.ws.blank_cells = {coord for coord, cell in self.ws._cells.items()
                           if cell._value is None and not cell.has_style}


_openpyxl_bind_cells = _worksheet_reader.WorksheetReader.bind_cells


_openpyxl_parse_cell = _worksheet_reader.WorkSheetParser.parse_cell


def _clean_merge_range(self, mcr):
    """openpyxl's ``Worksheet._clean_merge_range``, which merging cells calls:
    it replaced every cell of the range but the top left one with an
    unformatted MergedCell, then gave those on the edges the borders of the
    top left cell and all of them its protection. Excel keeps the format of
    each cell of a merged range itself, and a range over a whole column made
    a million cells and took minutes to read; now only the cells there are
    become MergedCells, keeping their format. A cell with a value stays as it
    is: Excel keeps values under a merged cell (after pasting the format of
    one, for example), and formulas use them."""
    cells = self._cells
    (min_col, min_row, max_col, max_row) = mcr.bounds
    if mcr.size["rows"] * mcr.size["columns"] > len(cells):
        coords = [c for c in cells if min_row <= c[0] <= max_row and min_col <= c[1] <= max_col]
    else:
        coords = [c for c in mcr.cells if c in cells]
    for coord in coords:
        cell = cells[coord]
        if coord == (min_row, min_col) or isinstance(cell, MergedCell) or cell.value is not None:
            continue
        merged = MergedCell(self, row=coord[0], column=coord[1])
        merged._style = copy(cell._style)
        cells[coord] = merged


def _rich_text_from_tree(cls, node):
    """openpyxl's ``CellRichText.from_tree``, keeping the escape ``_x005F_``:
    ``_x005F_x0041_`` is how a file stores the text "_x0041_", and openpyxl
    dropped the escape without writing it back, so Excel showed "A"."""
    text = Text.from_tree(node)
    if text.t:
        return (text.t,)
    return cls([TextBlock(run.rPr, run.t or "") if run.rPr else run.t or "" for run in text.r])


def _whitespace(node) -> None:
    """openpyxl's ``whitespace``, for text that is nothing but spaces or
    line breaks too: Excel drops it without ``xml:space="preserve"``, and
    "red" and "green" with a space of its own between them became
    "redgreen"."""
    if not node.text or node.text == node.text.strip():
        return
    # (as openpyxl does; nothing but spaces: in texts, formulas and values only,
    # as other elements, a chart's separator for one, do not take the attribute)
    if node.text.strip() or node.tag.rsplit("}", 1)[-1] in ("t", "f", "v", "definedName"):
        node.set(f"{{{XML_NS}}}space", "preserve")


def _keep_spaces() -> None:
    """Use ``_whitespace`` wherever openpyxl's modules took its own."""
    original = _xml_functions.whitespace
    for name, module in list(sys.modules.items()):
        if name.startswith("openpyxl") and getattr(module, "whitespace", None) is original:
            module.whitespace = _whitespace


class _FormulaCell:
    """Passes a cell with a formula on to the file: the formula marked if it
    has spaces at an end (openpyxl marks texts only), and with its last
    result (``ws.formula_results``: ``{(row, column): (type, text)}``, set
    by the importer), which openpyxl does not write."""

    def __init__(self, xf, result):
        self._xf = xf
        self._result = result

    def write(self, element) -> None:
        for child in element:
            if child.tag == "f":
                _whitespace(child)
            elif child.tag == "v" and self._result is not None:
                kind, child.text = self._result
                _whitespace(child)
                if kind:
                    element.set("t", kind)
        self._xf.write(element)


def _write_cell(xf, worksheet, cell, styled=None):
    if cell.data_type == "f":
        xf = _FormulaCell(xf, getattr(worksheet, "formula_results", {}).get((cell.row, cell.column)))
    return _openpyxl_write_cell(xf, worksheet, cell, styled)


_openpyxl_write_cell = _worksheet_writer.write_cell


def _defined_name_to_tree(self, *args, **kwargs):
    tree = _openpyxl_defined_name_to_tree(self, *args, **kwargs)
    _whitespace(tree)
    return tree


_openpyxl_defined_name_to_tree = DefinedName.to_tree


# A list of items typed in a data validation, some with a comma (1,"2,3",4):
# Excel 2010+ stores it next to a list for older versions, where the items
# with a comma fall apart.
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
X12AC_NS = "http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac"


def _data_validation_from_tree(cls, node):
    """openpyxl's ``DataValidation.from_tree``, reading the alternative
    content it skips: the list as Excel 2010+ stores it (``item_list``) and
    the one for older versions as ``formula1``."""
    item_list = None
    for child in list(node):
        if child.tag != f"{{{MC_NS}}}AlternateContent":
            continue
        found = child.find(f"{{{MC_NS}}}Choice/{{{X12AC_NS}}}list")
        if found is not None:
            item_list = found.text or ""
        at = list(node).index(child)
        node.remove(child)
        fallback = child.find(f"{{{MC_NS}}}Fallback")
        for offset, element in enumerate(list(fallback) if fallback is not None else []):
            node.insert(at + offset, element)
    result = _lenient_from_tree(cls, node)
    if item_list is not None:
        result.item_list = item_list
    return result


def _data_validation_to_tree(self, *args, **kwargs):
    tree = _openpyxl_data_validation_to_tree(self, *args, **kwargs)
    item_list = getattr(self, "item_list", None)
    formula = next((child for child in tree if child.tag.rsplit("}", 1)[-1] == "formula1"), None)
    if item_list is not None and formula is not None:
        at = list(tree).index(formula)
        tree.remove(formula)
        content = Element(f"{{{MC_NS}}}AlternateContent")
        # The prefix Requires names must be declared there: written as it is.
        choice = SubElement(content, f"{{{MC_NS}}}Choice", {"xmlns:x12ac": X12AC_NS, "Requires": "x12ac"})
        SubElement(choice, "x12ac:list").text = item_list
        SubElement(content, f"{{{MC_NS}}}Fallback").append(formula)
        tree.insert(at, content)
    return tree


_openpyxl_data_validation_to_tree = DataValidation.to_tree


def _parse_sheet(self):
    """openpyxl's ``WorkSheetParser.parse``, which also took the filter, page
    setup, margins and header of a custom view (``<customSheetViews>``) for
    those of the sheet."""
    reader = _worksheet_reader
    dispatcher = {
        reader.COL_TAG: self.parse_column_dimensions, reader.PROT_TAG: self.parse_sheet_protection,
        reader.EXT_TAG: self.parse_extensions, reader.CF_TAG: self.parse_formatting,
        reader.LEGACY_TAG: self.parse_legacy, reader.ROW_BREAK_TAG: self.parse_row_breaks,
        reader.COL_BREAK_TAG: self.parse_col_breaks, reader.CUSTOM_VIEWS_TAG: self.parse_custom_views,
    }
    properties = {
        reader.PRINT_TAG: ("print_options", reader.PrintOptions), reader.MARGINS_TAG: ("page_margins", reader.PageMargins),
        reader.PAGE_TAG: ("page_setup", reader.PrintPageSetup), reader.HEADER_TAG: ("HeaderFooter", reader.HeaderFooter),
        reader.FILTER_TAG: ("auto_filter", reader.AutoFilter),
        reader.VALIDATION_TAG: ("data_validations", reader.DataValidationList),
        reader.PROPERTIES_TAG: ("sheet_properties", reader.WorksheetProperties),
        reader.VIEWS_TAG: ("views", reader.SheetViewList), reader.FORMAT_TAG: ("sheet_format", reader.SheetFormatProperties),
        reader.SCENARIOS_TAG: ("scenarios", reader.ScenarioList), reader.TABLE_TAG: ("tables", reader.TablePartList),
        reader.HYPERLINK_TAG: ("hyperlinks", reader.HyperlinkList), reader.MERGE_TAG: ("merged_cells", reader.MergeCells),
    }
    before: dict[str, list] = {}  # the values a property had
    for _, element in reader.iterparse(self.source):
        tag = element.tag
        if tag in dispatcher:
            if tag == reader.CUSTOM_VIEWS_TAG:
                for child in element.iter():  # the views are read by now: take back what they set
                    if child.tag in properties:
                        name = properties[child.tag][0]
                        value = before[name].pop()
                        if value is None:
                            vars(self).pop(name, None)
                        else:
                            setattr(self, name, value)
            dispatcher[tag](element)
            element.clear()
        elif tag in properties:
            name, cls = properties[tag]
            value = cls.from_tree(element)
            before.setdefault(name, []).append(vars(self).get(name))
            setattr(self, name, value)
            element.clear()
        elif tag == reader.ROW_TAG:
            row = self.parse_row(element)
            element.clear()
            yield row


# ---------------------------------------------------------------------------
# Shared formulas: Excel stores a formula filled down or across once, and the
# other cells refer to it. openpyxl's translation left the first cell of
# A1:INDEX(...) and A1:OFFSET(...) as it was, dropped the sheet of a name
# (Sheet1!Rate), took names like XYZ1 (beyond column XFD) for cells and
# failed on formulas its tokenizer does not know.
# ---------------------------------------------------------------------------

_FORMULA_PIECE = re.compile(
    r"""(?P<text>"(?:[^"]|"")*")"""
    r"""|(?P<sheet>'(?:[^']|'')*'!|(?:[\w.\\?]+:)?[\w.\\?]+!)"""
    r"""|(?P<rows>\$?[1-9]\d{0,6}:\$?[1-9]\d{0,6})(?![\w.$(\[!:])"""
    r"""|(?P<cols>\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3})(?![\w.$(\[!:])"""
    r"""|(?P<cell>(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6}))(?![\w.$(\[!])"""
    r"""|(?P<other>[\w.\\?$]+|.)""", re.S)
_LINE = re.compile(r"(\$?)(\w+)")


def _table_reference_end(formula: str, start: int) -> int:
    """The end of ``[...]`` (a table column, another workbook) at ``start``;
    an apostrophe escapes a bracket."""
    depth = 0
    position = start
    while position < len(formula):
        char = formula[position]
        if char == "'":
            position += 1
        elif char == "[":
            depth += 1
        elif char == "]":
            depth -= 1
            if not depth:
                return position + 1
        position += 1
    return len(formula)


def translate_formula(formula: str, rows: int, cols: int) -> str:
    """A formula moved by a number of rows and columns, as filled by Excel:
    the relative references move (beyond an edge of the sheet they continue
    at the other one, as in Excel), everything else stays."""
    def moved(dollar: str, line: str) -> str:
        if dollar:
            return dollar + line
        if line.isdigit():
            return str((int(line) - 1 + rows) % MAX_ROW + 1)
        return get_column_letter((column_index_from_string(line) - 1 + cols) % MAX_COLUMN + 1)

    def exists(line: str) -> bool:
        return int(line) <= MAX_ROW if line.isdigit() else column_index_from_string(line) <= MAX_COLUMN

    result = []
    position = 0
    while position < len(formula):
        if formula[position] == "[":
            end = _table_reference_end(formula, position)
            result.append(formula[position:end])
            position = end
            continue
        match = _FORMULA_PIECE.match(formula, position)
        kind = match.lastgroup
        text = match.group(0)
        if kind == "sheet" and ":" in text and text[0] != "'" and result and result[-1].endswith("!"):
            text = text[:text.index(":") + 1]  # Sheet1!A1:Sheet1!B2, not the sheets A1 to Sheet1
            match = _FORMULA_PIECE.match(text[:-1])
            kind = match.lastgroup
            position += 1
            text = text[:-1]
            tail = ":"
        else:
            tail = ""
        if kind in ("rows", "cols"):
            parts = [_LINE.fullmatch(part).groups() for part in text.split(":")]
            if all(exists(line) for _, line in parts):
                text = ":".join(moved(*part) for part in parts)
        elif kind == "cell":
            col_dollar, col, row_dollar, row = re.fullmatch(r"(\$?)([A-Za-z]+)(\$?)(\d+)", text).groups()
            if exists(col) and exists(row):  # else a name
                text = moved(col_dollar, col) + moved(row_dollar, row)
        result.append(text + tail)
        position += len(match.group(0))
    return "".join(result)


def _parse_formula(self, element):
    """openpyxl's ``WorkSheetParser.parse_formula`` with
    :func:`translate_formula`; a shared formula with a text of its own keeps
    it, whatever its number was used for before."""
    formula = element.find(_worksheet_reader.FORMULA_TAG)
    if formula.get("t") != "shared":
        return _openpyxl_parse_formula(self, element)
    index = formula.get("si")
    row, col = coordinate_to_tuple(element.get("r"))
    if formula.text:
        self.shared_formulae[index] = formula.text, row, col
        return "=" + formula.text
    if index not in self.shared_formulae:
        return "="
    text, first_row, first_col = self.shared_formulae[index]
    return "=" + translate_formula(text, row - first_row, col - first_col)


_openpyxl_parse_formula = _worksheet_reader.WorkSheetParser.parse_formula


def _chartsheet_from_tree(cls, node):
    """openpyxl's ``Chartsheet.from_tree`` without the custom views, whose
    optional zoom it requires: xlsx2txt keeps them (:mod:`xlsx2txt.elements`)."""
    for views in node.findall(f"{{{SHEET_MAIN_NS}}}customSheetViews"):
        node.remove(views)
    return _lenient_from_tree(cls, node)


def _chartsheet_to_tree(self):
    """openpyxl's ``Chartsheet.to_tree``: without a chart it refers to a
    drawing that is not written."""
    tree = _openpyxl_chartsheet_to_tree(self)
    for drawing in tree.findall("drawing") if not self._charts else ():
        tree.remove(drawing)
    return tree


_openpyxl_chartsheet_to_tree = Chartsheet.to_tree


def _read_chartsheet(self, sheet, rel) -> None:
    """openpyxl's ``ExcelReader.read_chartsheet``, reading a chart sheet
    without a chart too."""
    if get_rels_path(rel.target) in self.valid_files:
        return _openpyxl_read_chartsheet(self, sheet, rel)
    with self.archive.open(rel.target, "r") as src:
        chartsheet = Chartsheet.from_tree(_xml_functions.fromstring(src.read()))
    chartsheet._parent = self.wb
    chartsheet.title = sheet.name
    self.wb._add_sheet(chartsheet)


_openpyxl_read_chartsheet = _excel_reader.ExcelReader.read_chartsheet


def _write_worksheets(self) -> None:
    """openpyxl's ``ExcelWriter._write_worksheets``, writing the pivot caches
    without a pivot table too (``wb.loose_pivot_caches``, set by the importer)."""
    _openpyxl_write_worksheets(self)
    used = {id(pivot.cache) for pivot in self.workbook._pivots}
    for number, cache in enumerate(getattr(self.workbook, "loose_pivot_caches", ()), start=len(used) + 1):
        cache._id = number
        cache.write(self._archive, self.manifest)


def _write_pivots(self) -> None:
    """openpyxl's ``WorkbookWriter.write_pivots``, listing them."""
    _openpyxl_write_pivots(self)
    for cache in getattr(self.wb, "loose_pivot_caches", ()):
        rel = Relationship(Type=cache.rel_type, Target=cache.path)
        self.rels.append(rel)
        entry = PivotCache(cacheId=cache.cacheId)
        entry.id = rel.id
        self.package.pivotCaches.append(entry)


def _write_external_links(self) -> None:
    """openpyxl's ``ExcelWriter._write_external_links``, writing the links
    kept as stored (:mod:`xlsx2txt.links`) as they are."""
    for number, link in enumerate(self.workbook._external_links, start=1):
        link._id = number
        if hasattr(link, "write"):
            link.write(self._archive, self.manifest)
            continue
        self._archive.writestr(link.path[1:], tostring(link.to_tree()))
        rels = RelationshipList()
        rels.append(link.file_link)
        self._archive.writestr(get_rels_path(link.path[1:]), tostring(rels.to_tree()))
        self.manifest.append(link)


_openpyxl_write_worksheets = ExcelWriter._write_worksheets
_openpyxl_write_pivots = WorkbookWriter.write_pivots


@contextmanager
def without_pivots():
    """Workbooks are read without their pivot tables: xlsx2txt keeps those
    parts itself (:mod:`xlsx2txt.pivots`), and one that openpyxl's model does
    not take made the whole workbook unreadable."""
    original = _excel_reader.TableDefinition, WorkbookParser.pivot_caches
    _excel_reader.TableDefinition = type("NoPivotTables", (), {"rel_type": None})
    WorkbookParser.pivot_caches = {}
    try:
        yield
    finally:
        _excel_reader.TableDefinition, WorkbookParser.pivot_caches = original


@contextmanager
def exact_numbers():
    """openpyxl writes numbers with 16 significant digits ("%.16g"), so a
    value Excel stored with 17 (0.020833333333333332) would change slightly,
    and others got needless digits (9.567768 as 9.567767999999999); numbers
    are written in the shortest text that gives them back while saving
    (and in the XML an export keeps)."""
    original = strings.safe_string

    def safe_string(value):
        text = original(value)
        if isinstance(value, (int, float)) and not isinstance(value, bool) and text \
                and not (isinstance(value, float) and (math.isnan(value) or math.isinf(value))):
            shortest = repr(value)  # the shortest text giving the number back
            if float(text) != value or len(shortest) < len(text):
                text = shortest
        return text

    modules = [m for name, m in list(sys.modules.items())
               if name.startswith("openpyxl") and getattr(m, "safe_string", None) is original]
    for module in modules:
        module.safe_string = safe_string
    try:
        yield
    finally:
        for module in modules:
            module.safe_string = original


def _rule_from_tree(cls, node):
    """openpyxl's ``Rule.from_tree``, reading an empty ``<formula/>`` (some
    programs write one) as such: it became the formula "None"."""
    for child in node:
        if isinstance(child.tag, str) and child.tag.rsplit("}", 1)[-1] == "formula" and child.text is None:
            child.text = ""
    return _lenient_from_tree(cls, node)


def _is_true(value) -> bool:
    return str(value).lower() in ("1", "true")


def _drop_infinite(data: dict, key: str) -> None:
    """A height or width like "1e309" is none."""
    try:
        if math.isfinite(float(data.get(key, 0))):
            return
    except ValueError:
        return  # openpyxl says what it cannot read
    warnings.warn(f"<{'row' if key == 'ht' else 'col'}>: attribute {key}={data.pop(key)!r} cannot be read and is "
                  "dropped (not a finite number)", DroppedAttributeWarning)


def _bind_row_dimensions(self):
    """openpyxl's ``WorksheetReader.bind_row_dimensions``, keeping what
    openpyxl fills in: whether a height is Excel's own (it adapts to the
    text; openpyxl marked every height as set by hand), and that a row has
    the default format over those of the columns."""
    for data in self.parser.row_dimensions.values():
        _drop_infinite(data, "ht")
    _openpyxl_bind_rows(self)
    for number, data in self.parser.row_dimensions.items():
        dim = self.ws.row_dimensions[int(number)]
        if dim.ht is not None and not _is_true(data.get("customHeight")):
            dim.auto_height = dim.ht
        dim.default_format = _is_true(data.get("customFormat")) and not dim.has_style
        dim.ph = _is_true(data.get("ph"))


def _column_to_tree(self):
    """openpyxl's ``ColumnDimension.to_tree``, writing a width of 0 too
    (``zero_width``, set by the importer)."""
    if getattr(self, "zero_width", False):
        return Element("col", **dict(self), width="0", customWidth="1")
    return _openpyxl_column_to_tree(self)


_openpyxl_column_to_tree = ColumnDimension.to_tree


def _bind_col_dimensions(self):
    """The same for columns, whose width openpyxl also makes 13 when there
    is none (a column with a format only): here it is 0, which is not
    written. A column that shows its phonetic guides (``phonetic="1"``), an
    attribute openpyxl does not know, made the workbook unreadable."""
    read = self.parser.column_dimensions
    known = inspect.signature(ColumnDimension.__init__).parameters
    for data in read.values():
        _drop_infinite(data, "width")
    self.parser.column_dimensions = {letter: {key: value for key, value in data.items() if key in known}
                                     for letter, data in read.items()}
    _openpyxl_bind_cols(self)
    for letter, data in read.items():
        dim = self.ws.column_dimensions[letter]
        if "width" not in data:
            dim.no_width, dim.width = True, 0
        elif not _is_true(data.get("customWidth")):
            dim.auto_width = dim.width
        dim.phonetic = _is_true(data.get("phonetic"))


_openpyxl_bind_rows = _worksheet_reader.WorksheetReader.bind_row_dimensions
_openpyxl_bind_cols = _worksheet_reader.WorksheetReader.bind_col_dimensions


def _assign_position(values):
    """openpyxl's ``_assign_position``, taking two stops of a gradient at one
    position (a sharp edge): it could not read the workbook."""
    values = list(values)
    return values if all(isinstance(value, Stop) for value in values) and values \
        else _openpyxl_assign_position(values)


_openpyxl_assign_position = _fills._assign_position


def _bind_formatting(self):
    """openpyxl's ``WorksheetReader.bind_formatting``, which failed on a rule
    whose differential format is not in the workbook."""
    count = len(self.ws.parent._differential_styles.styles)
    for block in self.parser.formatting:
        for rule in block.rules:
            if rule.dxfId is not None and rule.dxfId >= count:
                warnings.warn(f"<cfRule>: attribute dxfId='{rule.dxfId}' cannot be read and is dropped (the workbook "
                              f"has {count} differential formats)", DroppedAttributeWarning)
                rule.dxfId = None
    _openpyxl_bind_formatting(self)


_openpyxl_bind_formatting = _worksheet_reader.WorksheetReader.bind_formatting


def _custom_height(self) -> bool:
    return self.ht is not None and self.ht != getattr(self, "auto_height", None)


def _custom_width(self) -> bool:
    return bool(self.width) and self.width != getattr(self, "auto_width", None)


def _custom_format(self) -> bool:
    return self.has_style or getattr(self, "default_format", False)


def _merged_start_cell(self):
    """openpyxl's ``MergedCellRange._get_borders``, which also gave the top
    left cell of a merged range the right and bottom borders of the bottom
    right one: Excel keeps the format of each cell, so that cell keeps its
    own (and a sheet with many merged ranges was slow to read)."""
    self.start_cell = self.ws._cells.get((self.min_row, self.min_col))
    if self.start_cell is None:
        self.start_cell = self.ws.cell(row=self.min_row, column=self.min_col)


def _whole_lines(text: str) -> str:
    """``A1:C1048576`` for ``A:C``, ``A1:XFD3`` for ``1:3``: openpyxl refused
    the rule or validation over them."""
    if found := re.fullmatch(r"\$?([A-Z]{1,3}):\$?([A-Z]{1,3})", text, re.I):
        return f"{found.group(1)}1:{found.group(2)}{MAX_ROW}"
    if found := re.fullmatch(r"\$?([1-9][0-9]*):\$?([1-9][0-9]*)", text):
        return f"A{found.group(1)}:XFD{found.group(2)}"
    return text


def _multi_cell_range(self, ranges=set()):
    """openpyxl's ``MultiCellRange``, remembering the order of the ranges
    it was given: it wrote them sorted, so a data validation or conditional
    format over "M7 J7 D7" came back as "D7 J7 M7"."""
    if isinstance(ranges, str):
        ranges = [CellRange(_whole_lines(r)) for r in ranges.split()]
    self._order = list(dict.fromkeys(ranges))
    self.ranges = set(self._order)


def _multi_cell_range_text(self) -> str:
    """The ranges in the order they were given, added ones sorted after them."""
    return " ".join(str(r) for r in _ordered_ranges(self))


def _copy_multi_cell_range(self):
    return MultiCellRange([copy(r) for r in _ordered_ranges(self)])


def _ordered_ranges(self) -> list:
    order = [r for r in getattr(self, "_order", []) if r in self.ranges]
    kept = set(order)
    return order + [r for r in self.sorted() if r not in kept]


def check_openpyxl() -> None:
    """Refuse to work with an openpyxl set to read and write with lxml (which
    xlsx2txt.openpyxl_backend switches off when xlsx2txt is imported):
    parts of workbooks would be lost."""
    from openpyxl import xml

    if xml.LXML:
        raise RuntimeError("openpyxl is set to read and write with lxml, which xlsx2txt does not support; "
                           "set the environment variable OPENPYXL_LXML=False")


def _finite(expected_type, value):
    """openpyxl's ``_convert``, refusing numbers that are not finite (a margin
    of "1e309"): neither JSON nor Excel has them. The attribute is dropped
    with a warning (see ``_lenient_from_tree``)."""
    value = _openpyxl_convert(expected_type, value)
    if isinstance(value, float) and not math.isfinite(value):
        raise ValueError("not a finite number")
    return value


_openpyxl_convert = _descriptors_base._convert
_descriptors_base._convert = _finite


def _replace(cls, name: str, descriptor) -> None:
    descriptor.name = name  # what openpyxl's metaclass sets for declared descriptors
    setattr(cls, name, descriptor)


Rule.__elements__ = ("formula", "colorScale", "dataBar", "iconSet")  # as the schema has them
_replace(Rule, "operator", _KnownOperator(values=Rule.operator.values))
_replace(FormatObject, "val", _NumberOrFormula())
_replace(Stylesheet, "fills", _Fills(expected_type=Fill, count=True))
_NamedCellStyle.__init__ = _named_style
Serialisable.from_tree = classmethod(_lenient_from_tree)
_worksheet_reader.from_excel = _exact_from_excel
_worksheet_reader.WorkSheetParser.parse_cell = _parse_cell
_worksheet_reader.WorksheetReader.bind_cells = _bind_cells
Worksheet._clean_merge_range = _clean_merge_range
MergedCellRange._get_borders = _merged_start_cell
CellRichText.from_tree = classmethod(_rich_text_from_tree)
_worksheet_reader.WorksheetReader.bind_row_dimensions = _bind_row_dimensions
_worksheet_reader.WorksheetReader.bind_col_dimensions = _bind_col_dimensions
_worksheet_reader.WorksheetReader.bind_formatting = _bind_formatting
# Rules of a pivot table and others over the same cells are not one block.
ConditionalFormatting.__eq__ = lambda self, other: isinstance(other, ConditionalFormatting) \
    and (self.sqref, bool(self.pivot)) == (other.sqref, bool(other.pivot))
ConditionalFormatting.__hash__ = lambda self: hash((self.sqref, bool(self.pivot)))
RowDimension.__fields__ += ("ph",)  # whether phonetic guides are shown
ColumnDimension.__fields__ += ("phonetic",)
# "none" hides all objects; openpyxl reads it as no value, which shows them.
_replace(WorkbookProperties, "showObjects", Set(values=["all", "placeholders", "none", None]))
_replace(FunctionGroup, "name", String(allow_none=True))  # optional in the format; kept by xlsx2txt.elements
RgbColor.__init__.__defaults__ = ("00000000",)  # the color is optional too
_fills._assign_position = _assign_position
RowDimension.customHeight = property(_custom_height)
RowDimension.customFormat = property(_custom_format)
ColumnDimension.customWidth = property(_custom_width)
Rule.from_tree = classmethod(_rule_from_tree)
_keep_spaces()
_worksheet_writer.write_cell = _write_cell
DefinedName.to_tree = _defined_name_to_tree
DefinedName.__iter__ = _defined_name_attributes
WorkbookParser.assign_names = _assign_names
WorkbookWriter.write_names = _write_names
WorkbookWriter.write_pivots = _write_pivots
ExcelWriter._write_worksheets = _write_worksheets
ExcelWriter._write_external_links = _write_external_links
DataValidation.from_tree = classmethod(_data_validation_from_tree)
DataValidation.to_tree = _data_validation_to_tree
_worksheet_reader.WorkSheetParser.parse = _parse_sheet
_worksheet_reader.WorkSheetParser.parse_formula = _parse_formula
_excel_reader.ExcelReader.read_chartsheet = _read_chartsheet
Chartsheet.from_tree = classmethod(_chartsheet_from_tree)
Chartsheet.to_tree = _chartsheet_to_tree
MultiCellRange.__init__ = _multi_cell_range
MultiCellRange.__str__ = _multi_cell_range_text
MultiCellRange.__copy__ = _copy_multi_cell_range
MultiCellRange.__hash__ = lambda self: hash(" ".join(str(r) for r in self.sorted()))  # whatever the order
Stylesheet._expand_named_style = _expand_named_style
Stylesheet._merge_named_styles = _merge_named_styles
Stylesheet._normalise_numbers = _normalise_numbers
ColumnDimension.to_tree = _column_to_tree
NamedStyle.as_name = _as_name
PrintArea.from_string = classmethod(_print_area_from_string)
PrintArea.__str__ = _print_area_text
CellStyleList._to_array = lambda self: _CellFormats(_cell_formats(self))
_excel_reader.apply_stylesheet = _apply_stylesheet_with_extensions
CellStyle.from_array = classmethod(_from_array)
CellStyle.__init__ = _cell_style_init
StyleableObject.__init__ = _styleable
StyleableObject.has_style = property(_has_style)
WorkbookWriter.write_properties = _write_workbook_properties
CommentSheet.comments = property(_comments)
CommentSheet.from_tree = classmethod(_comment_sheet_from_tree)
CommentRecord.from_cell = classmethod(_comment_record)
ShapeWriter.write = _write_comment_shapes
ExcelWriter._write_drawing = _write_drawing
_excel_writer.write_stylesheet = _write_stylesheet
WorksheetWriter.write_protection = _write_protection
WorksheetWriter.write_format = _write_format
_worksheet_reader.WorksheetReader.bind_properties = _bind_properties
