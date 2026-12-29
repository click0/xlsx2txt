"""Export an Excel workbook into the xlsx2txt model (a JSON-friendly dict)."""

import codecs
import datetime
import functools
import warnings as _warnings
import html
import posixpath
import re
import tempfile
import zipfile
from copy import copy
from io import BytesIO
from pathlib import Path
from typing import Any, Callable
from xml.etree import ElementTree

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ERROR_CODES, Cell as OpenpyxlCell, MergedCell
from openpyxl.cell.rich_text import CellRichText
from openpyxl.packaging.core import DocumentProperties
from openpyxl.workbook.properties import WorkbookProperties
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.protection import SheetProtection
from openpyxl.worksheet.views import SheetView
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
from openpyxl.xml.functions import tostring

from xlsx2txt import __version__
from xlsx2txt.extensions import cf_key
from xlsx2txt.package import (
    core_properties,
    macro_enabled,
    sheet_kinds,
    read_core_properties,
    read_custom_properties,
    read_extended_properties,
    read_phonetics,
    read_table_extensions,
    read_filter_ids,
    read_theme,
    extract_kept_parts,
    read_pivots,
    sheet_ids,
    sheet_states,
    listed_sheets,
    extract_metadata,
    extract_rich_data,
    extract_printer_settings,
    extract_sheet_extras,
    extract_workbook_extras,
    extract_shapes,
    printer_settings_name,
    unsupported_warnings,
)
from xlsx2txt import phonetic
from xlsx2txt.links import read_external_links
from xlsx2txt.pivots import export_pivots
from xlsx2txt.spelling import is_plain, part_names, plain_xml, relinked
from xlsx2txt.drawings import anchor_to_json, chart_to_json, extract_charts, extract_images, media_name, set_layers
from xlsx2txt.openpyxl_fixes import check_openpyxl, exact_numbers, stylesheet_extensions, without_pivots
from xlsx2txt.styles import (
    StyleTable,
    color_to_json,
    colors_to_json,
    dxf_to_json,
    font_to_json,
    referenced_dxfs,
    rich_text_to_json,
    table_styles_to_json,
)
from xlsx2txt.vba import extract_vba_sources
from xlsx2txt.xmlfrag import carriage_returns_kept, local_name

FORMAT_NAME = "xlsx2txt"
FORMAT_VERSION = 1

# openpyxl attribute names copied verbatim for various sheet-level objects.
SHEET_FORMAT_ATTRS = [
    "baseColWidth", "defaultColWidth", "defaultRowHeight", "customHeight",
    "zeroHeight", "thickTop", "thickBottom", "outlineLevelRow", "outlineLevelCol",
]
SHEET_VIEW_ATTRS = [
    "zoomScale", "showGridLines", "showRowColHeaders", "showZeros",
    "rightToLeft", "tabSelected", "view", "showFormulas", "showOutlineSymbols",
    "topLeftCell", "zoomScaleNormal", "zoomScalePageLayoutView", "zoomScaleSheetLayoutView",
    "defaultGridColor", "colorId", "windowProtection", "showRuler", "showWhiteSpace", "workbookViewId",
]
# <sheetPr> and its <outlinePr>, <pageSetUpPr> (tabColor and fitToPage are kept on their own).
SHEET_PROPERTY_ATTRS = [
    "codeName", "enableFormatConditionsCalculation", "filterMode", "published",
    "syncHorizontal", "syncVertical", "syncRef", "transitionEvaluation", "transitionEntry",
]
OUTLINE_ATTRS = ["summaryBelow", "summaryRight", "applyStyles", "showOutlineSymbols"]
OUTLINE_DEFAULTS = {"summaryBelow": True, "summaryRight": True}
_PHONETIC_FONT = re.compile(r'\s+fontId="(\d+)"')
PANE_ATTRS = ["xSplit", "ySplit", "topLeftCell", "activePane", "state"]
SELECTION_ATTRS = ["pane", "activeCell", "activeCellId", "sqref"]
PAGE_SETUP_ATTRS = [
    "orientation", "paperSize", "scale", "fitToWidth", "fitToHeight",
    "firstPageNumber", "useFirstPageNumber", "pageOrder", "blackAndWhite",
    "draft", "horizontalDpi", "verticalDpi", "paperHeight", "paperWidth",
    "cellComments", "errors", "copies", "usePrinterDefaults",
]
# Excel's defaults of the page setup attributes added later (not written to keep exports small).
PAGE_SETUP_DEFAULTS = {"errors": "displayed", "copies": 1}
PAGE_MARGIN_ATTRS = ["left", "right", "top", "bottom", "header", "footer"]
PRINT_OPTION_ATTRS = ["horizontalCentered", "verticalCentered", "headings", "gridLines"]
PROTECTION_ATTRS = [
    "sheet", "objects", "scenarios", "formatCells", "formatRows", "formatColumns",
    "insertColumns", "insertRows", "insertHyperlinks", "deleteColumns", "deleteRows",
    "selectLockedCells", "selectUnlockedCells", "sort", "autoFilter", "pivotTables",
    "password", "algorithmName", "hashValue", "saltValue", "spinCount",
]
DATA_VALIDATION_ATTRS = [
    "type", "operator", "formula1", "formula2", "allow_blank", "showDropDown",
    "showErrorMessage", "showInputMessage", "errorStyle", "errorTitle", "error",
    "promptTitle", "prompt", "imeMode",
]
RULE_ATTRS = [
    "type", "priority", "stopIfTrue", "aboveAverage", "percent", "bottom",
    "operator", "text", "timePeriod", "rank", "stdDev", "equalAverage",
]
RULE_XML_PARTS = ["colorScale", "dataBar", "iconSet"]
PROPERTY_ATTRS = [
    "title", "subject", "creator", "keywords", "description", "category",
    "lastModifiedBy", "language", "identifier", "version", "revision",
    "contentStatus", "created", "modified", "lastPrinted",
]
CALC_ATTRS = [
    "calcMode", "fullCalcOnLoad", "iterate", "iterateCount", "iterateDelta", "refMode",
    "fullPrecision", "calcOnSave", "concurrentCalc", "concurrentManualCount", "forceFullCalc", "calcCompleted",
]
# Workbook windows: the values openpyxl writes when a file has none.
BOOK_VIEW_DEFAULTS = {
    "visibility": "visible", "minimized": False, "showHorizontalScroll": True, "showVerticalScroll": True,
    "showSheetTabs": True, "xWindow": None, "yWindow": None, "windowWidth": None, "windowHeight": None,
    "tabRatio": 600, "firstSheet": 0, "activeTab": 0, "autoFilterDateGrouping": True,
}


def pick_attrs(obj: Any, names: list[str], skip_defaults: dict[str, Any] | None = None) -> dict[str, Any]:
    """Collect JSON-friendly attribute values of an object, skipping None."""
    result = {}
    if obj is None:
        return result
    for name in names:
        value = getattr(obj, name, None)
        if value is None:
            continue
        if skip_defaults and name in skip_defaults and skip_defaults[name] == value:
            continue
        if isinstance(value, (datetime.datetime, datetime.date, datetime.time)):
            value = value.isoformat()
        if not isinstance(value, (str, int, float, bool)):
            continue
        result[name] = value
    return result


# ---------------------------------------------------------------------------
# Cell values
# ---------------------------------------------------------------------------

def encode_value(value: Any) -> dict[str, Any]:
    """Encode a plain (non-formula) cell value as {"v": ..., "t": ...}."""
    if isinstance(value, CellRichText):
        return {"v": rich_text_to_json(value), "t": "rs"}
    if isinstance(value, bool):
        return {"v": value, "t": "b"}
    if isinstance(value, (int, float)):
        return {"v": value, "t": "n"}
    if isinstance(value, datetime.datetime):
        return {"v": value.isoformat(), "t": "d"}
    if isinstance(value, datetime.date):
        # Only a date written as text (t="d") reads as a date: as a number it
        # reads as midnight of that day, as it does after import.
        return {"v": datetime.datetime.combine(value, datetime.time()).isoformat(), "t": "d"}
    if isinstance(value, datetime.time):
        return {"v": value.isoformat(), "t": "d"}
    if isinstance(value, datetime.timedelta):
        return {"v": value.total_seconds(), "t": "td"}
    return {"v": str(value), "t": "s"}


def record_type(record: dict[str, Any]) -> str | None:
    """The type of a cell record: ``t``, or for one written by hand without
    it, what Excel would take the value for."""
    if record.get("t") is not None:
        return record["t"]
    if "f" in record or "fType" in record:
        return "f"
    value = record.get("v")
    if isinstance(value, bool):
        return "b"
    if isinstance(value, (int, float)):
        return "n"
    if isinstance(value, list):
        return "rs"
    if isinstance(value, str):
        return "f" if value.startswith("=") and len(value) > 1 else "e" if value in ERROR_CODES else "s"
    return None


MAX_TEXT = 32767  # characters in a cell


def _on_the_grid(row: int, col: int) -> bool:
    """A cell Excel can hold (a broken file may say A0 or row 16777214)."""
    return 1 <= row <= 1048576 and 1 <= col <= 16384


def _encode_cell(cell: OpenpyxlCell, cached: Any, styles: StyleTable) -> dict[str, Any] | None:
    record: dict[str, Any] = {}
    value = cell.value

    if isinstance(cell, MergedCell):
        pass
    elif cell.data_type == "f":
        record["t"] = "f"
        if isinstance(value, ArrayFormula):
            record["f"] = value.text
            record["fType"] = "array"
            record["fRef"] = value.ref or cell.coordinate  # (an array in one cell, when it is not said)
        elif isinstance(value, DataTableFormula):
            record["fType"] = "dataTable"
            record["fAttrs"] = {
                k: getattr(value, k)
                for k in ("ref", "ca", "dt2D", "dtr", "r1", "r2", "del1", "del2")
                if getattr(value, k)
            }
        else:
            record["f"] = value
        if cached is not None:
            encoded = encode_value(cached)
            record["v"] = encoded["v"]
            if encoded["t"] != "n":
                record["vt"] = encoded["t"]
    elif cell.data_type == "e":
        record = {"v": value, "t": "e"}
    elif value is not None:
        record = encode_value(value)

    style_index = styles.add(cell) if cell.has_style else 0
    if style_index:
        record["s"] = style_index

    if cell.hyperlink is not None:
        link = pick_attrs(cell.hyperlink, ["target", "location", "tooltip", "display"])
        if any(link.get(key) for key in ("target", "location")):  # (one that leads nowhere is none)
            record["link"] = link

    if cell.comment is not None:
        record["comment"] = {"text": cell.comment.text, "author": cell.comment.author}
        rich = getattr(cell.comment, "rich", None)  # read by openpyxl_fixes
        if rich:
            record["comment"]["runs"] = rich_text_to_json(rich)

    return record or None


# ---------------------------------------------------------------------------
# Sheets
# ---------------------------------------------------------------------------

def formatted_lines(dimensions: dict[str, Any]) -> Callable[[int, int], bool]:
    """Whether a cell (row, column) is in a row or column with a format."""
    rows = {int(number) for number, data in dimensions.get("rows", {}).items() if data.get("s")}
    columns = [(data.get("min") or column_index_from_string(letter), data.get("max") or column_index_from_string(letter))
               for letter, data in dimensions.get("columns", {}).items() if data.get("s")]
    return lambda row, column: row in rows or any(first <= column <= last for first, last in columns)


def _export_dimensions(ws, styles: StyleTable) -> dict[str, Any]:
    columns = {}
    for letter, dim in sorted(ws.column_dimensions.items(), key=lambda kv: kv[1].min or 0):
        data: dict[str, Any] = {}
        if dim.width is not None and not getattr(dim, "no_width", False):  # 0 is a real width (hidden columns)
            data["width"] = dim.width
            if dim.width and not dim.customWidth:
                data["autoWidth"] = True
        if dim.hidden:
            data["hidden"] = True
        if dim.outline_level:
            data["outlineLevel"] = dim.outline_level
        if dim.collapsed:
            data["collapsed"] = True
        if dim.bestFit:
            data["bestFit"] = True
        if getattr(dim, "phonetic", False):
            data["showPhonetic"] = True
        if dim.has_style:
            index = styles.add(dim)
            if index:
                data["s"] = index
        if not data:
            continue
        if dim.min and dim.max and dim.max != dim.min:
            data["min"] = dim.min
            data["max"] = dim.max
        columns[letter] = data

    formatted_columns = any("s" in data for data in columns.values())
    rows = {}
    for number, dim in sorted(ws.row_dimensions.items()):
        if not _on_the_grid(number, 1):
            continue
        data = {}
        if dim.height is not None:
            data["height"] = dim.height
            if not dim.customHeight:
                data["autoHeight"] = True
        if dim.hidden:
            data["hidden"] = True
        if dim.outline_level:
            data["outlineLevel"] = dim.outline_level
        if dim.collapsed:
            data["collapsed"] = True
        for name in ("thickTop", "thickBot"):
            if getattr(dim, name):
                data[name] = True
        if getattr(dim, "ph", False):
            data["showPhonetic"] = True
        if dim.has_style:
            index = styles.add(dim)
            if index:
                data["s"] = index
        elif getattr(dim, "default_format", False) and formatted_columns:
            data["s"] = 0  # over the formats of the columns
        if data:
            rows[str(number)] = data

    return {"columns": columns, "rows": rows}


def _export_conditional_formatting(ws) -> list[dict[str, Any]]:
    result = []
    for cf in ws.conditional_formatting:
        rules = []
        for rule in cf.rules:
            data = pick_attrs(rule, RULE_ATTRS)
            if rule.formula:
                data["formula"] = list(rule.formula)
            for part in RULE_XML_PARTS:
                obj = getattr(rule, part)
                if obj is not None:
                    data[part] = tostring(obj.to_tree()).decode("utf-8")
            dxf = dxf_to_json(rule.dxf)
            if dxf:
                data["dxf"] = dxf
            rules.append(data)
        block = {"range": str(cf.sqref), "rules": rules}
        if cf.pivot:  # rules of a pivot table
            block["pivot"] = True
        result.append(block)
    return result


def _export_data_validations(ws) -> list[dict[str, Any]]:
    result = []
    for dv in ws.data_validations.dataValidation:
        if not dv.sqref:  # of no cells (they could not be read, see the warnings)
            continue
        data = {"sqref": str(dv.sqref)}
        data.update(pick_attrs(dv, DATA_VALIDATION_ATTRS))
        if getattr(dv, "item_list", None) is not None:
            data["list"] = dv.item_list
        result.append(data)
    return result


BREAK_ATTRS = ["id", "min", "max", "man", "pt"]
BREAK_DEFAULTS = {"min": 0, "max": 16383, "man": True}
WORKBOOK_PROTECTION_ATTRS = [
    "workbookPassword", "workbookPasswordCharacterSet", "revisionsPassword", "revisionsPasswordCharacterSet",
    "lockStructure", "lockWindows", "lockRevision", "revisionsAlgorithmName", "revisionsHashValue",
    "revisionsSaltValue", "revisionsSpinCount", "workbookAlgorithmName", "workbookHashValue", "workbookSaltValue",
    "workbookSpinCount",
]


def _export_header_footer(ws) -> dict[str, Any]:
    """Page headers and footers: flags plus the text of each part, with
    Excel's codes (&P page, &N pages, &D date, &F file, &A sheet...)."""
    tree = ws.HeaderFooter.to_tree()
    if tree is None:
        return {}
    result: dict[str, Any] = {}
    for name in ("differentOddEven", "differentFirst", "scaleWithDoc", "alignWithMargins"):
        value = getattr(ws.HeaderFooter, name)
        if value is not None:
            result[name] = bool(value)
    for child in tree:
        if child.text:
            result[child.tag.rsplit("}", 1)[-1]] = child.text
    return result


def _export_sheet_properties(props) -> dict[str, Any]:
    """The sheet's VBA code name, where outline summary rows and columns go
    (below or above the details, right or left), whether page breaks are
    shown, conditional formats calculated, the sheet filtered..."""
    data = pick_attrs(props, SHEET_PROPERTY_ATTRS)
    data.update(pick_attrs(props.outlinePr, OUTLINE_ATTRS, OUTLINE_DEFAULTS))
    if props.pageSetUpPr is not None and props.pageSetUpPr.autoPageBreaks is not None:
        data["autoPageBreaks"] = props.pageSetUpPr.autoPageBreaks
    return data


@functools.lru_cache
def _openpyxl_view(freeze: str | None):
    """The sheet view openpyxl writes for panes frozen at ``freeze``, as read
    back (a selection written without a cell is read as A1)."""
    ws = Workbook().active
    ws.freeze_panes = freeze
    return SheetView.from_tree(ws.sheet_view.to_tree())


def _numbers(data: dict[str, Any]) -> dict[str, Any]:
    return {k: int(v) if isinstance(v, float) and v.is_integer() else v for k, v in data.items()}


def _export_sheet_view(sheet_view) -> dict[str, Any]:
    """The sheet's view: zoom, gridlines and their color, the cell scrolled
    to the top left, frozen or split panes and the selected cells.

    ``freezePanes`` is the first cell below and right of the frozen panes
    (openpyxl reports the top left cell of the scrolled pane instead). The
    panes and the selection are written only when they differ from what
    openpyxl makes of ``freezePanes``: a split window, a pane scrolled away
    from the frozen rows, a selection other than A1."""
    view = pick_attrs(sheet_view, SHEET_VIEW_ATTRS)
    if view.get("workbookViewId") == 0:
        del view["workbookViewId"]
    pane = sheet_view.pane
    freeze = None
    if pane is not None and pane.state in ("frozen", "frozenSplit"):
        freeze = f"{get_column_letter(int(pane.xSplit or 0) + 1)}{int(pane.ySplit or 0) + 1}"
        if freeze == "A1":
            freeze = None
    if freeze:
        view["freezePanes"] = freeze
    expected = _openpyxl_view(freeze)
    panes = [_numbers(pick_attrs(p, PANE_ATTRS)) if p is not None else None for p in (pane, expected.pane)]
    if panes[0] != panes[1]:
        view["pane"] = panes[0]
    selections = [[pick_attrs(s, SELECTION_ATTRS) for s in v.selection] for v in (sheet_view, expected)]
    if selections[0] != selections[1]:
        view["selection"] = selections[0]
    return view


def _export_sheet(ws, cached_values: bool, styles: StyleTable, header_footer: dict[str, Any] | None = None) -> dict[str, Any]:
    """``header_footer``: the sheet's headers and footers as written in the
    file (None: as openpyxl read them)."""
    sheet: dict[str, Any] = {"name": ws.title}
    if ws.sheet_state != "visible":
        sheet["state"] = ws.sheet_state

    tab_color = color_to_json(ws.sheet_properties.tabColor)
    if tab_color is not None:
        sheet["tabColor"] = tab_color

    properties = _export_sheet_properties(ws.sheet_properties)
    if properties:
        sheet["properties"] = properties

    view = _export_sheet_view(ws.sheet_view)
    if view:
        sheet["view"] = view
    others = [_export_sheet_view(other) for other in ws.views.sheetView[1:]]
    if others:  # in the other windows of the workbook (View > New Window)
        sheet["otherViews"] = others

    sheet_format = pick_attrs(ws.sheet_format, SHEET_FORMAT_ATTRS)
    # An outline level of 0 is the default (openpyxl does not write it back).
    for key in ("outlineLevelRow", "outlineLevelCol"):
        if sheet_format.get(key) == 0:
            del sheet_format[key]
    if sheet_format and not getattr(ws, "no_sheet_format", False):
        sheet["format"] = sheet_format

    sheet["usedRange"] = ws.dimensions
    sheet["dimensions"] = _export_dimensions(ws, styles)
    # openpyxl keeps them in a set: sorted by position for stable exports.
    sheet["mergedCells"] = [str(rng) for rng in sorted(ws.merged_cells.ranges, key=lambda r: (r.min_row, r.min_col))]

    if ws.auto_filter.ref:
        auto_filter = ws.auto_filter
        if auto_filter.filterColumn or auto_filter.sortState:
            # Filter criteria, colour filters and the sort state, as XML.
            sheet["autoFilter"] = {"ref": auto_filter.ref,
                                   "xml": tostring(auto_filter.to_tree()).decode("utf-8")}
        else:
            sheet["autoFilter"] = auto_filter.ref

    printing: dict[str, Any] = {}
    if ws.print_area:
        printing["area"] = ws.print_area
    if ws.print_title_rows:
        printing["titleRows"] = ws.print_title_rows
    if ws.print_title_cols:
        printing["titleCols"] = ws.print_title_cols
    page_setup = pick_attrs(ws.page_setup, PAGE_SETUP_ATTRS, PAGE_SETUP_DEFAULTS)
    if page_setup:
        printing["pageSetup"] = page_setup
    margins = pick_attrs(ws.page_margins, PAGE_MARGIN_ATTRS)
    if margins:
        printing["margins"] = margins
    options = pick_attrs(ws.print_options, PRINT_OPTION_ATTRS)
    options = {k: v for k, v in options.items() if v}
    if options.get("gridLines") and ws.print_options.gridLinesSet is False:
        options["gridLinesSet"] = False  # gridlines are not printed
    if options:
        printing["options"] = options
    if ws.sheet_properties.pageSetUpPr is not None and ws.sheet_properties.pageSetUpPr.fitToPage:
        printing["fitToPage"] = True
    if header_footer is None:
        header_footer = _export_header_footer(ws)
    if header_footer:
        printing["headerFooter"] = header_footer
    breaks = {kind: [pick_attrs(b, BREAK_ATTRS, BREAK_DEFAULTS) for b in getattr(ws, f"{kind}_breaks").brk]
              for kind in ("row", "col")}
    if breaks["row"] or breaks["col"]:
        printing["pageBreaks"] = {f"{kind}s": items for kind, items in breaks.items() if items}
    if printing:
        sheet["print"] = printing

    protection = pick_attrs(ws.protection, PROTECTION_ATTRS)
    if ws.protection.sheet or protection != pick_attrs(SheetProtection(), PROTECTION_ATTRS):
        # Not protected: what is allowed, which Excel keeps for the next time it is.
        sheet["protection"] = protection

    validations = _export_data_validations(ws)
    if validations:
        sheet["dataValidations"] = validations
        settings = pick_attrs(ws.data_validations, ["disablePrompts", "xWindow", "yWindow"])
        if settings:
            sheet["dataValidationSettings"] = settings

    conditional = _export_conditional_formatting(ws)
    if conditional:
        sheet["conditionalFormatting"] = conditional

    if ws.tables:
        sheet["tables"] = [
            tostring(table.to_tree()).decode("utf-8") for table in ws.tables.values()
        ]
    # Differential formats (bold header, red colour filter...) that tables and
    # the auto filter refer to by number; the numbers change on import.
    dxfs: dict[str, Any] = {}
    filter_xml = sheet["autoFilter"]["xml"] if isinstance(sheet.get("autoFilter"), dict) else ""
    for xml in sheet.get("tables", []) + [filter_xml]:
        dxfs.update(referenced_dxfs(xml, ws.parent._differential_styles))
    if dxfs:
        sheet["dxfs"] = dict(sorted(dxfs.items(), key=lambda item: int(item[0])))

    local_names = _export_defined_names(ws.defined_names.values())
    if local_names:
        sheet["definedNames"] = local_names

    cells = {}
    blank = getattr(ws, "blank_cells", ())
    formatted = formatted_lines(sheet.get("dimensions") or {})
    for (row, col) in sorted(ws._cells):
        if not _on_the_grid(row, col):  # reported by _export_model
            continue
        cell = ws._cells[(row, col)]
        cached = None
        if cell.data_type == "f" and cached_values:
            cached = getattr(ws, "cached_values", {}).get((row, col))
        record = _encode_cell(cell, cached, styles)
        if record is None and (row, col) in blank and formatted(row, col):
            record = {"s": 0}  # the default format, over that of the row or column
        if record is not None:
            cells[f"{get_column_letter(col)}{row}"] = record
    sheet["cells"] = cells
    return sheet


# What a name says besides its value: macro names (Excel 4.0 or VBA, with a
# shortcut key and a function category), text shown in Excel's dialogs.
DEFINED_NAME_ATTRS = ["comment", "hidden", "function", "vbProcedure", "xlm", "functionGroupId", "shortcutKey",
                      "customMenu", "description", "help", "statusBar", "publishToServer", "workbookParameter"]


def _export_defined_names(names) -> list[dict[str, Any]]:
    result = []
    for dn in names:
        data = {"name": dn.name, "value": dn.attr_text}
        data.update((k, v) for k, v in pick_attrs(dn, DEFINED_NAME_ATTRS).items() if v is not False)
        result.append(data)
    return result


def _export_workbook_settings(path) -> dict[str, Any]:
    """The workbook's options (``<workbookPr>``) as written in the file: the
    VBA code name, the theme version, whether to update links, compress
    pictures, keep a backup... (openpyxl keeps only the code name and the
    1904 date system, which is the ``epoch``)."""
    with zipfile.ZipFile(path) as archive:
        root = ElementTree.fromstring(archive.read("xl/workbook.xml"))
    element = next((child for child in root if child.tag.rsplit("}", 1)[-1] == "workbookPr"), None)
    if element is None:
        return {}
    present = {name.rsplit("}", 1)[-1] for name in element.attrib}
    return pick_attrs(WorkbookProperties.from_tree(element),
                      [name for name in WorkbookProperties.__attrs__ if name in present
                       and name not in ("date1904", "dateCompatibility")])  # the latter is of Strict workbooks only


def _texts(value) -> set[str]:
    """The texts in the entries of sheets or the workbook, the names of the
    files they refer to among them (cells name none)."""
    if isinstance(value, str):
        return {value}
    if isinstance(value, dict):
        value = [item for key, item in value.items() if key != "cells"]
    return set().union(*map(_texts, value)) if isinstance(value, list) else set()


def _named_files(files: dict[str, bytes], texts: set[str]) -> dict[str, bytes]:
    """The files something refers to: not those of a sheet that cannot be read."""
    return {name: content for name, content in files.items() if name in texts}


_TABLE_ID = re.compile(r"""(<(?:\w+:)?table\b[^>]*?\bid=")(-?\d+)(")""")


def _unique_table_ids(sheets: list[dict[str, Any]]) -> None:
    """Number the tables that have the id of another one, or none there can
    be, anew, as importing does: Excel does not open a workbook with two tables of one id."""
    seen: set[int] = set()
    everything = [int(m.group(2)) for sheet in sheets for xml in sheet.get("tables", []) if (m := _TABLE_ID.match(xml))]
    for sheet in sheets:
        for index, xml in enumerate(sheet.get("tables", [])):
            found = _TABLE_ID.match(xml)
            if not found:
                continue
            number = int(found.group(2))
            if number in seen or number < 1:
                number = max(0, *everything) + 1
                everything.append(number)
                sheet["tables"][index] = _TABLE_ID.sub(rf"\g<1>{number}\g<3>", xml, count=1)
            seen.add(number)


def _active_sheet(wb) -> int:
    """The number of the active sheet: a hidden one cannot be it, Excel (and
    openpyxl when it writes) then takes the first visible sheet."""
    active = wb.active
    if active is not None and active.sheet_state != "visible":
        active = next((sheet for sheet in wb._sheets if sheet.sheet_state == "visible"), active)
    return wb.worksheets.index(active) if active in wb.worksheets else 0


def _export_book_views(wb) -> list[dict[str, Any]]:
    """The workbook windows: position and size, scroll bars, sheet tabs and
    the width of the tab bar. The active sheet of the first window is the
    workbook's ``activeSheet``."""
    views = []
    for index, view in enumerate(wb.views):
        defaults = BOOK_VIEW_DEFAULTS if index else {**BOOK_VIEW_DEFAULTS, "activeTab": view.activeTab}
        views.append(pick_attrs(view, list(BOOK_VIEW_DEFAULTS), defaults))
    return views if any(views) or len(views) > 1 else []


def _export_custom_properties(wb, path) -> list[dict[str, Any]]:
    """User-defined document properties (File > Info > Properties > Custom)."""
    known = {}
    for prop in wb.custom_doc_props.props:
        value = prop.value
        if isinstance(value, datetime.datetime):
            value = value.isoformat()
        known[prop.name] = {"name": prop.name, "type": type(prop).__name__, "value": value}
    result = []
    for name, xml in read_custom_properties(path):
        entry = known.pop(name, None) or {"name": name}  # (no type: one openpyxl does not know)
        result.append({**entry, "xml": xml} if xml else entry)
    return [entry for entry in result if len(entry) > 1] + list(known.values())


def _charts_to_json(sheet, sources: dict[str, list[dict[str, Any]]]) -> list[dict[str, Any]]:
    found = sources.get(sheet.title, [])
    return [chart_to_json(chart, found[i] if i < len(found) else None) for i, chart in enumerate(sheet._charts)]


def _export_chartsheets(wb, chart_sources: dict[str, list[dict[str, Any]]], shapes: dict[str, list[dict]],
                        extras: dict[str, dict],
                        media: dict[str, bytes], printer: dict[str, bytes],
                        printer_files: dict[str, bytes], path) -> list[dict[str, Any]]:
    """Chart sheets: their chart and, as XML fragments, their other elements
    (page setup, header/footer, protection, views...: openpyxl writes the
    chart only)."""
    result = []
    states = sheet_states(path) if wb.chartsheets else {}  # openpyxl does not read it for chart sheets
    for position, sheet in enumerate(wb._sheets):
        if sheet not in wb.chartsheets:
            continue
        data: dict[str, Any] = {"name": sheet.title, "position": position}
        state = sheet.sheet_state if sheet.sheet_state != "visible" else states.get(sheet.title)
        if state:
            data["state"] = state
        if sheet is wb.active:
            data["active"] = True
        names = _export_defined_names((getattr(sheet, "defined_names", None) or {}).values())
        if names:
            data["definedNames"] = names
        data["charts"] = _charts_to_json(sheet, chart_sources)
        if shapes.get(sheet.title):
            data["shapes"] = shapes[sheet.title]
        found = extras.get(sheet.title, {})
        if found.get("xmlElements"):
            data["xmlElements"] = found["xmlElements"]
        if found.get("background"):
            content, extension = found["background"]
            data["background"] = media_name(content, extension)
            media[data["background"]] = content
        if found.get("headerFooterPictures"):
            data["headerFooterPictures"], hf_media = found["headerFooterPictures"]
            media.update(hf_media)
        if sheet.title in printer:
            data["printerSettings"] = printer_settings_name(printer[sheet.title])
            printer_files[data["printerSettings"]] = printer[sheet.title]
        result.append(data)
    return result


def _unused_dxfs(wb, sheets: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """The differential formats nothing refers to (conditional formatting
    rules, tables, the filter, pivot tables, table styles), in order: openpyxl
    writes only the ones in use."""
    used = {int(key) for sheet in sheets for key in (sheet.get("dxfs") or {})}
    for ws in wb.worksheets:
        for block in ws.conditional_formatting:
            used.update(rule.dxfId for rule in block.rules if rule.dxfId is not None)
    for style in getattr(wb._table_styles, "tableStyle", None) or []:
        used.update(element.dxfId for element in style.tableStyleElement if element.dxfId is not None)
    return [dxf_to_json(dxf) or {} for index, dxf in enumerate(wb._differential_styles.styles) if index not in used]


def _extract_vba(path: Path) -> dict[str, bytes]:
    """Read VBA related parts (xl/vbaProject.bin etc.) directly from the archive."""
    parts = {}
    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
        for name in names:
            if name.startswith(("xl/vba", "xl/_rels/vba", "customUI")):
                parts[name] = archive.read(name)
        # Ribbon customizations are referenced from the package relationships.
        if any(name.startswith("customUI") for name in parts) and "_rels/.rels" in names:
            parts["_rels/.rels"] = archive.read("_rels/.rels")
    return parts


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

@exact_numbers()
def export_model(path: str | Path, cached_values: bool = True) -> dict[str, Any]:
    """Load an Excel file and convert it into the xlsx2txt model.

    The model is a plain dict with the keys ``manifest``, ``workbook``,
    ``styles``, ``sheets``, ``theme``, ``vba``, ``vbaSources``, ``media``, ``pivots``,
    ``printerSettings``, ``chartParts``, ``richData``, ``embeddings``, ``diagrams``, ``extensionParts``, ``parts`` and ``metadata``.

    Args:
        path: Path to .xlsx / .xlsm file.
        cached_values: Also store the last calculated values of formula cells
            (read-only information, useful for review and diffs).
    """
    check_openpyxl()
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")
    _check_package(path)
    with tempfile.TemporaryDirectory() as tmp:
        readable, notes = readable_package(path, Path(tmp) / f"readable{path.suffix or '.xlsx'}")
        with carriage_returns_kept():
            model = _export_model(readable or path, cached_values)
    model["manifest"]["source"]["name"] = path.name
    model["manifest"]["warnings"][:0] = notes
    return model


# Compound files (OLE): Excel 97-2003 workbooks, and workbooks encrypted
# with a password to open (the package inside an "EncryptedPackage" stream).
_OLE_SIGNATURE = bytes.fromhex("d0cf11e0a1b11ae1")


def _check_package(path: Path) -> None:
    """Say what a file that is not a zip package is, instead of "File is not a
    zip file"."""
    if zipfile.is_zipfile(path):
        return
    with open(path, "rb") as file:
        content = file.read()
    if content.startswith(_OLE_SIGNATURE):
        if "EncryptedPackage".encode("utf-16-le") in content:
            raise ValueError("the workbook is encrypted with a password to open: save a copy without it "
                             "(File > Info > Protect Workbook > Encrypt with Password, an empty password) "
                             "and export that")
        raise ValueError("this is an Excel 97-2003 workbook (.xls) or another compound file, not an Open XML "
                         "workbook: save it as .xlsx or .xlsm in Excel and export that")
    raise ValueError("this is not an Excel workbook (.xlsx, .xlsm): it is not a zip package")


def readable_package(path: Path, target: Path) -> tuple[Path | None, list[str]]:
    """Rewrite what openpyxl (and xlsx2txt) cannot read into ``target``: part
    names with backslashes or in another letter case are corrected, XML with
    attributes in single quotes, on lines of their own... is written as Excel
    writes it (:mod:`xlsx2txt.spelling`), sheets
    stored outside their usual folder (``xl/sheet1.xml``) are moved into it,
    XML in another encoding than UTF-8 (ISO-8859-1, UTF-16) is converted,
    a Strict Open XML workbook, or one in a namespace of before the standard
    (beta versions of Excel 2007), both read as empty, gets the namespaces of a
    standard one, and alternative content in the styles (Hancom Office
    extensions) is replaced by its fallback. Returns ``(target or None when
    nothing was rewritten, warnings)``."""
    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
        # Custom XML and the ribbon are kept as they are.
        xml = [name for name in names if name.lower().endswith((".xml", ".rels", ".vml"))
               and not name.lower().startswith(("customxml", "customui"))]
        contents = {name: archive.read(name) for name in xml}
        rewritten = {}
        for name, content in contents.items():
            new = _to_utf8(content) if _xml_encoding(content[:200]) is not None else content
            if not is_plain(new, vml=name.lower().endswith(".vml")):
                new = plain_xml(new)
            if new is not content:
                rewritten[name] = new
        contents.update(rewritten)
        renamed = part_names(names, contents.get)
        fixed = {renamed.get(name, name): contents.get(name) for name in names}
        lower = {name.lower(): name for name in fixed}
        for name in list(fixed):
            if name.endswith(".rels") and fixed[name] is not None:
                new = relinked(name, fixed[name], set(fixed), lower)
                if new != fixed[name]:
                    fixed[name] = rewritten[name] = new
        strict = b"purl.oclc.org/ooxml/" in (fixed.get("xl/workbook.xml") or b"")
        early = _other_namespace(fixed.get("xl/workbook.xml") or b"")
        alternatives = bool(_ALTERNATE_CONTENT.search(fixed.get("xl/styles.xml") or b""))
        moves = _sheet_moves(fixed.__getitem__, set(fixed))
        if not (strict or early or alternatives or renamed or moves or rewritten):
            return None, []
        parts = {new: archive.read(name) if fixed[new] is None else fixed[new]
                 for name, new in ((name, renamed.get(name, name)) for name in names)}
    if moves:
        _move_sheets(parts, moves)
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as out:
        for name, content in parts.items():
            if strict and name.endswith((".xml", ".rels", ".vml")):
                content = STRICT_NS.sub(rb"http://schemas.openxmlformats.org/\1/2006/", content)
                content = content.replace(b' conformance="strict"', b"")
            if early and name.endswith((".xml", ".rels", ".vml")):
                content = _EARLY_NS.sub(rb"\1", content.replace(b'"%s"' % early, b'"%s"' % SHEET_MAIN_NS.encode()))
            if alternatives and name == "xl/styles.xml":
                content = _ALTERNATE_CONTENT.sub(lambda m: m.group(2) or b"", content)
            out.writestr(name, content)
    notes = []
    if renamed:
        notes.append("Names of parts written with backslashes or in another letter case "
                     f"({', '.join(sorted(renamed)[:3])}{', ...' if len(renamed) > 3 else ''}) are read as "
                     "Excel reads them")
    if strict:
        notes.append("The file is in Strict Open XML format; it is exported (and will be restored) as a standard "
                     "Excel workbook")
    if early:
        notes.append(f"The file is not in the standard's namespace ({early.decode('utf-8', errors='replace')}): it is "
                     "read as if it were, and will be restored as a standard Excel workbook")
    if alternatives:
        notes.append("Styles: alternative content for other applications (e.g. Hancom Office) is exported as its "
                     "fallback for applications without it")
    return target, notes


SHEET_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_EARLY_NS = re.compile(rb"(http://schemas\.openxmlformats\.org/(?:drawingml|officeDocument|package)/2006/)\d+/")
_WORKBOOK_ROOT = re.compile(rb"<(?:([\w.-]+):)?workbook\b[^>]*>")


def _other_namespace(workbook_xml: bytes) -> bytes | None:
    """The namespace of a workbook that is neither the standard's nor Strict."""
    root = _WORKBOOK_ROOT.search(workbook_xml)
    if root is None:
        return None
    attribute = b"xmlns:" + root.group(1) if root.group(1) else b"xmlns"
    found = re.search(rb"\s" + re.escape(attribute) + rb'="([^"]+)"', root.group(0))
    if found is None or found.group(1) == SHEET_MAIN_NS.encode() or b"purl.oclc.org/ooxml/" in found.group(1):
        return None
    return found.group(1)


_XML_DECLARATION = re.compile(rb"""<\?xml[^>]*?\bencoding=["']([\w.:-]+)["']""")


def _xml_encoding(start: bytes) -> str | None:
    """The encoding of an XML part that is not UTF-8, from its first bytes."""
    if start.startswith((b"\xff\xfe", b"\xfe\xff")):
        return "utf-16"
    match = _XML_DECLARATION.match(start.lstrip(b"\xef\xbb\xbf"))
    if match is None or match.group(1).decode("ascii").lower().replace("_", "-") in ("utf-8", "utf8"):
        return None
    return match.group(1).decode("ascii")


def _to_utf8(content: bytes) -> bytes:
    """An XML part in UTF-8, with a declaration that says so."""
    encoding = _xml_encoding(content[:200])
    try:
        codecs.lookup(encoding)
    except LookupError:
        encoding = "utf-8"  # a name that is none: what XML is written in without one
    try:
        text = content.decode(encoding)
    except (LookupError, UnicodeDecodeError):
        return content  # left as it is: openpyxl reports what it cannot read
    text = re.sub(r"""^(\ufeff?<\?xml[^>]*?\bencoding=)["'][\w.:-]+["']""", r'\1"UTF-8"', text.lstrip("\ufeff"))
    return text.encode("utf-8")


# The folder of each kind of sheet (by the type of its relationship from the
# workbook), where xlsx2txt looks for it.
_SHEET_FOLDERS = {"worksheet": "xl/worksheets/", "chartsheet": "xl/chartsheets/", "dialogsheet": "xl/dialogsheets/",
                  "xlMacrosheet": "xl/macrosheets/", "xlIntlMacrosheet": "xl/macrosheets/"}
_RELATIONSHIP = re.compile(rb"<(?:[\w.-]+:)?Relationship\b[^>]*>")
_TARGET = re.compile(rb'(\bTarget=")([^"]*)(")')


def _part_path(folder: str, target: str) -> str:
    """The part a relationship target names, from the folder of its source."""
    return target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))


def _relationships(rels: bytes) -> list[dict[str, str]]:
    return [{key.decode(): value.decode("utf-8", "replace") for key, value in
             re.findall(rb'([\w:]+)="([^"]*)"', match.group(0))} for match in _RELATIONSHIP.finditer(rels)]


def _sheet_moves(read, names: set[str]) -> dict[str, str]:
    """``{part: new name}`` of the sheets the workbook keeps outside their
    folder (some tools write ``xl/sheet1.xml``)."""
    rels = "xl/_rels/workbook.xml.rels"
    if rels not in names:
        return {}
    moves: dict[str, str] = {}
    for rel in _relationships(read(rels)):
        folder = _SHEET_FOLDERS.get(rel.get("Type", "").rsplit("/", 1)[-1])
        if folder is None or rel.get("TargetMode") == "External" or not rel.get("Target"):
            continue
        part = _part_path("xl", rel["Target"])
        if part not in names or posixpath.dirname(part) + "/" == folder or part in moves:
            continue
        new, number = folder + posixpath.basename(part), 1
        while new in names or new in moves.values():
            new, number = f"{folder}moved{number}_{posixpath.basename(part)}", number + 1
        moves[part] = new
    return moves


def _move_sheets(parts: dict[str, bytes], moves: dict[str, str]) -> None:
    """Move sheet parts (with their relationships) and update what names them."""
    def rels_of(part: str) -> str:
        return f"{posixpath.dirname(part)}/_rels/{posixpath.basename(part)}.rels"

    def retarget(rels: bytes, old_folder: str, new_folder: str) -> bytes:
        def tag(match):
            attributes = _relationships(match.group(0))[0]
            target = attributes.get("Target", "")
            if attributes.get("TargetMode") == "External" or not target:
                return match.group(0)
            part = _part_path(old_folder, target)
            if target.startswith("/"):
                if part not in moves:
                    return match.group(0)
                relative = f"/{moves[part]}".encode()
            else:
                relative = posixpath.relpath(moves.get(part, part), new_folder).encode()
            return _TARGET.sub(lambda m: m.group(1) + relative + m.group(3), match.group(0), count=1)
        return _RELATIONSHIP.sub(tag, rels)

    for old, new in moves.items():
        parts[new] = parts.pop(old)
        if rels_of(old) in parts:
            parts[rels_of(new)] = retarget(parts.pop(rels_of(old)), posixpath.dirname(old), posixpath.dirname(new))
    parts["xl/_rels/workbook.xml.rels"] = retarget(parts["xl/_rels/workbook.xml.rels"], "xl", "xl")
    if "[Content_Types].xml" in parts:
        types = parts["[Content_Types].xml"]
        for old, new in moves.items():
            types = types.replace(f'PartName="/{old}"'.encode(), f'PartName="/{new}"'.encode())
        parts["[Content_Types].xml"] = types


# Markup compatibility (ECMA-376 Part 3): an application that does not know
# the extensions a choice requires uses the fallback.
_ALTERNATE_CONTENT = re.compile(rb"<(\w+):AlternateContent\b.*?(?:<\1:Fallback\s*>(.*?)</\1:Fallback>.*?)?"
                                rb"</\1:AlternateContent>", re.S)


# Strict namespaces: http://purl.oclc.org/ooxml/spreadsheetml/main is
# http://schemas.openxmlformats.org/spreadsheetml/2006/main, and so on.
STRICT_NS = re.compile(rb"http://purl\.oclc\.org/ooxml/(spreadsheetml|drawingml|officeDocument|wordprocessingml"
                       rb"|presentationml)/")


def _export_model(path: Path, cached_values: bool) -> dict[str, Any]:
    with zipfile.ZipFile(path) as archive:
        # Detect macros by content: git textconv passes temporary file names.
        is_macro = "xl/vbaProject.bin" in archive.namelist()
    # Pass the content, not the path: openpyxl rejects names without an Excel
    # extension, and git textconv may hand over temporary files.
    content = path.read_bytes()
    # openpyxl reports what it drops as UserWarnings on stderr; collect them
    # into the manifest instead, next to xlsx2txt's own warnings.
    with _warnings.catch_warnings(record=True) as caught:
        _warnings.simplefilter("always")
        try:
            with without_pivots():
                wb = load_workbook(BytesIO(content), data_only=False, keep_links=False, rich_text=True)
        except ValueError as error:
            # "could not read worksheets from None. (...) Please see the exception for more details."
            step = re.match(r"Unable to read workbook: could not (.+?) from ", str(error))
            if not step:
                raise
            cause = error.__cause__ or error.__context__
            raise ValueError(f"the workbook cannot be read (openpyxl could not {step.group(1)}): "
                             f"{cause or 'invalid XML'}") from error
    core = read_core_properties(path)
    if core is not None:  # openpyxl reads only docProps/core.xml
        try:
            wb.properties = DocumentProperties.from_tree(ElementTree.fromstring(core))
        except (ElementTree.ParseError, TypeError, ValueError):
            pass
    for name in ("created", "modified", "lastPrinted"):  # written back in whole seconds
        value = getattr(wb.properties, name, None)
        if isinstance(value, datetime.datetime) and value.microsecond:
            setattr(wb.properties, name, value.replace(microsecond=0))
    # Worksheet extensions and EMF/WMF pictures are kept by xlsx2txt; what is
    # not is reported by unsupported_warnings().
    openpyxl_warnings = list(dict.fromkeys(
        f"openpyxl: {w.message}" for w in caught
        if "extension is not supported and will be removed" not in str(w.message)
        and not str(w.message).startswith("Unknown type for ")  # custom properties, kept as XML
        # Headers and footers are read from the file by xlsx2txt.
        and "Cannot parse header or footer" not in str(w.message)
        # Drawings openpyxl cannot read: xlsx2txt keeps their shapes and
        # pictures and reports what it loses.
        and "DrawingML support is incomplete" not in str(w.message)
        and not str(w.message).startswith("Unable to read chart")  # kept with the shapes
        and not re.match(r"(wmf|emf) image format is not supported|The image \S+\.(wmf|emf) will be removed",
                         str(w.message))
    ))

    styles = StyleTable()
    # Index 0 is the default style of the workbook.
    styles.add_named(wb._named_styles)  # first: it tells the default style's (localized) name
    default_cell = OpenpyxlCell(wb.worksheets[0]) if wb.worksheets else None
    if default_cell is not None:
        if wb._cell_styles:
            default_cell._style = copy(wb._cell_styles[0])
            default_cell._style.numFmtId = 0  # cells with another one name their format
            default_cell._style.quotePrefix = default_cell._style.pivotButton = 0  # of single cells only
        styles.add(default_cell)
    fonts = getattr(wb, "fonts_as_read", wb._fonts)  # phonetic guides refer to them by number

    chart_sources, chart_parts, chart_media, chart_kept, chart_warnings = extract_charts(path)
    picture_media: dict[str, bytes] = {}  # what pictures link (see drawings.picture_xml)
    images, warnings = extract_images(path, picture_media)
    warnings.extend(chart_warnings)
    rich_data, rich_media, _ = extract_rich_data(path)
    warnings.extend(unsupported_warnings(path, keep_vba=is_macro, kept_parts=chart_kept))
    warnings.extend(openpyxl_warnings)
    for ws in wb.worksheets:
        outside = [key for key in ws._cells if not _on_the_grid(*key)]
        if outside:
            warnings.append(f"Sheet '{ws.title}': {len(outside)} cell(s) outside the sheet (e.g. row "
                            f"{outside[0][0]}, column {outside[0][1]}) are left out, as Excel does")
        long = [cell.coordinate for cell in ws._cells.values()
                if isinstance(cell.value, str) and len(cell.value) > MAX_TEXT and cell.data_type == "s"]
        if long:
            warnings.append(f"Sheet '{ws.title}': the text of {', '.join(long[:3])}{'...' if len(long) > 3 else ''} is "
                            f"longer than Excel allows ({MAX_TEXT} characters); it is kept")
    # A sheet whose part is missing or cannot be read is skipped by openpyxl.
    read = set(wb.sheetnames)
    warnings.extend(f"Sheet '{name}' is listed in the workbook but its part is missing or cannot be read: "
                    "it is not exported" for name in listed_sheets(path) if name not in read)
    printer = extract_printer_settings(path)
    shapes, shape_media, diagrams, shape_charts = extract_shapes(path)
    chart_parts.update(shape_charts)
    extension_parts: dict[str, bytes] = {}
    sheet_extras, persons = extract_sheet_extras(path, extension_parts)
    metadata = extract_metadata(path, values=bool(rich_data))
    printer_files: dict[str, bytes] = {}
    media: dict[str, bytes] = dict(shape_media)
    media.update(picture_media)
    media.update(chart_media)
    media.update(rich_media)
    embeddings: dict[str, bytes] = {}
    pivots = export_pivots(*read_pivots(path, {ws.title for ws in wb.worksheets}))

    sheets = []
    kinds = sheet_kinds(path)
    filter_ids = read_filter_ids(path)
    for ws in wb.worksheets:
        sheet = _export_sheet(ws, cached_values, styles, sheet_extras.get(ws.title, {}).get("headerFooter"))
        if ws.title in kinds:  # a macro or dialog sheet, read as a worksheet
            sheet = {"name": sheet.pop("name"), "type": kinds[ws.title], **sheet}
        sheet_images = []
        for content, extension, anchor, stored in images.get(ws.title, []):
            name = media_name(content, extension)
            media[name] = content
            sheet_images.append({"file": name, "anchor": anchor_to_json(anchor), **stored})
        if sheet_images:
            sheet["images"] = sheet_images
        if ws._charts:
            sheet["charts"] = _charts_to_json(ws, chart_sources)
        set_layers([(chart, source["anchor"]) for chart, source in zip(sheet.get("charts", []),
                                                                       chart_sources.get(ws.title, []))],
                   [(image, found[2]) for image, found in zip(sheet_images, images.get(ws.title, []))])
        if shapes.get(ws.title):
            sheet["shapes"] = shapes[ws.title]
        if ws.title in pivots["sheets"]:
            sheet["pivotTables"] = pivots["sheets"][ws.title]
            # The formats of the pivot tables (<format dxfId>), renumbered on import like the tables'.
            dxfs = dict(sheet.get("dxfs") or {})
            for entry in sheet["pivotTables"]:
                dxfs.update(referenced_dxfs(pivots["files"][entry["table"]], wb._differential_styles))
            if dxfs:
                sheet["dxfs"] = dict(sorted(dxfs.items(), key=lambda item: int(item[0])))
                sheet["cells"] = sheet.pop("cells")  # cells last: the largest part of the file
        if ws.title in filter_ids:
            sheet["filterIds"] = filter_ids[ws.title]
        extras = sheet_extras.get(ws.title, {})
        cf_ids = extras.get("cfIds") or {}
        for block in sheet.get("conditionalFormatting", []):
            for rule in block["rules"]:
                ext_id = cf_ids.get(cf_key(block["range"], rule.get("priority", 0)))
                if ext_id:
                    rule["extId"] = ext_id
        if extras.get("extensions"):
            sheet["extensions"] = extras["extensions"]
        if extras.get("threadedComments"):
            sheet["threadedComments"] = extras["threadedComments"]
        for ref, box in (extras.get("commentShapes") or {}).items():
            comment = sheet["cells"].get(ref, {}).get("comment")
            if comment is not None:
                comment["shape"] = box
        if extras.get("xmlElements"):
            sheet["xmlElements"] = list(extras["xmlElements"])
            # The font of phonetic guides (furigana) is a font of the styles
            # part, by number, which changes on import: kept by content.
            for index, fragment in enumerate(sheet["xmlElements"]):
                found = _PHONETIC_FONT.search(fragment) if local_name(fragment) == "phoneticPr" else None
                if found and fonts:
                    number = int(found.group(1))
                    sheet["phoneticFont"] = font_to_json(fonts[number if number < len(fonts) else 0])
                    sheet["xmlElements"][index] = fragment[:found.start()] + fragment[found.end():]
        if extras.get("linkedElements"):
            sheet["linkedElements"] = extras["linkedElements"]
        if extras.get("background"):
            content, extension = extras["background"]
            name = media_name(content, extension)
            media[name] = content
            sheet["background"] = name
        if extras.get("formControls"):
            sheet["formControls"] = extras["formControls"]
            for name, content in sheet["formControls"].pop("files", {}).items():
                (embeddings if name.startswith("activeX_") else media)[name] = content
        loose, loose_media = extras.get("vmlShapes") or (None, {})
        if loose:
            sheet["vmlShapes"] = loose  # buttons without <controls>, camera pictures...
            media.update(loose_media)
        ole, ole_embeddings, ole_media = extras.get("oleObjects") or (None, {}, {})
        if ole:
            sheet["oleObjects"] = ole
            embeddings.update(ole_embeddings)
            media.update(ole_media)
        if extras.get("headerFooterPictures"):
            sheet["headerFooterPictures"], hf_media = extras["headerFooterPictures"]
            media.update(hf_media)
        for coord, values in (extras.get("cellMetadata") or {}).items():
            if coord not in sheet["cells"]:
                continue
            if metadata:
                sheet["cells"][coord].update((k, v) for k, v in values.items() if k in ("cm", "vm"))
            if values.get("ph"):
                sheet["cells"][coord]["showPhonetic"] = True
        # Keep cells last: they are the largest part of the file.
        if ws.title in printer:
            name = printer_settings_name(printer[ws.title])
            printer_files[name] = printer[ws.title]
            sheet["printerSettings"] = name
        sheet["cells"] = sheet.pop("cells")
        sheets.append(sheet)

    # Phonetic guides (furigana) of cell text, which openpyxl drops; their
    # font is a font of the styles part by number: kept by content.
    phonetics = read_phonetics(path)

    def by_content(guides: dict[str, Any]) -> dict[str, Any]:
        guides = dict(guides)
        font_id = guides.pop("fontId", None)
        if font_id is not None and fonts:  # (the default font for a number the workbook does not have)
            guides["font"] = font_to_json(fonts[font_id if font_id < len(fonts) else 0])
        return guides

    for sheet in sheets:
        found = phonetics.get(sheet["name"], {})
        own = by_content(found.get("sheet") or {})
        for coord, guides in (found.get("cells") or {}).items():
            record = sheet["cells"].get(coord)
            guides = by_content(guides)
            if record is not None and isinstance(record.get("v"), (str, list)) \
                    and not phonetic.is_sheet_default(guides, own):
                record["phonetic"] = guides
    # The tables' extensions (alternative text), which openpyxl drops, are
    # kept with their XML: <extLst> comes last in a table.
    table_extensions = read_table_extensions(path)
    for sheet in sheets:
        for index, xml in enumerate(sheet.get("tables", [])):
            name = re.search(r'\bdisplayName="([^"]*)"', xml)
            extension = table_extensions.get(html.unescape(name.group(1))) if name else None
            if extension and xml.endswith("</table>"):
                sheet["tables"][index] = xml[:-len("</table>")] + extension + "</table>"

    _unique_table_ids(sheets)

    # openpyxl fills in a creator and dates a file may not have.
    core_present = set(PROPERTY_ATTRS) - {"creator", "created", "modified"} | core_properties(path)
    workbook: dict[str, Any] = {
        "epoch": 1904 if wb.epoch.year == 1904 else 1900,
        "sheets": [ws.title for ws in wb.worksheets],
        "activeSheet": _active_sheet(wb),
        "properties": pick_attrs(wb.properties, [name for name in PROPERTY_ATTRS if name in core_present]),
        "definedNames": _export_defined_names(wb.defined_names.values()),
    }
    part_files: dict[str, bytes] = {}
    kept = {ws.title for ws in wb.worksheets} | {cs.title for cs in wb.chartsheets}
    owners = {f"sheet:{name}" for name in kept} | {f"table:{name}" for ws in wb.worksheets for name in ws.tables} \
        | {"package", "workbook"}
    kept_parts = {owner: entries for owner, entries in extract_kept_parts(path, part_files)[0].items() if owner in owners}
    if kept_parts:
        workbook["parts"] = kept_parts
    ids = {name: number for name, number in sheet_ids(path).items() if name in kept}
    if ids and list(ids.values()) != list(range(1, len(ids) + 1)):
        workbook["sheetIds"] = ids
    if persons:
        workbook["persons"] = persons
    if rich_data:
        workbook["richData"] = [{k: v for k, v in entry.items() if k != "xml"} for entry in rich_data]
    workbook_extras = extract_workbook_extras(path, extension_parts)
    if workbook_extras["xmlElements"]:
        workbook["xmlElements"] = workbook_extras["xmlElements"]
    if workbook_extras["extensions"]:
        workbook["extensions"] = workbook_extras["extensions"]
    if pivots["caches"]:
        workbook["pivotCaches"] = pivots["caches"]
    if not is_macro and macro_enabled(path):  # with a VBA project the workbook is macro-enabled anyway
        workbook["macroEnabled"] = True
    extended = read_extended_properties(path)  # company, manager...: openpyxl does not read them
    if extended:
        workbook["extendedProperties"] = extended
    custom = _export_custom_properties(wb, path)
    if custom:
        workbook["customProperties"] = custom
    chartsheets = _export_chartsheets(wb, chart_sources, shapes, sheet_extras, media, printer, printer_files, path)
    if chartsheets:
        workbook["chartsheets"] = chartsheets
    external_links = read_external_links(path)
    if external_links:
        workbook["externalLinks"] = external_links
    protection = pick_attrs(wb.security, WORKBOOK_PROTECTION_ATTRS) if wb.security else {}
    if protection:
        workbook["protection"] = protection
    calc = pick_attrs(wb.calculation, CALC_ATTRS)
    if calc:
        workbook["calculation"] = calc
    settings = _export_workbook_settings(path)
    if settings:
        workbook["settings"] = settings
    views = _export_book_views(wb)
    if views:
        workbook["views"] = views

    theme, theme_rels, theme_media = read_theme(path)
    if theme_rels:
        workbook["themeRels"] = theme_rels
        media.update(theme_media)

    vba = _extract_vba(path) if is_macro else {}
    vba_sources: dict[str, str] = {}
    if vba:
        vba_sources, vba_warnings = extract_vba_sources(path)
        warnings.extend(vba_warnings)

    manifest = {
        "format": FORMAT_NAME,
        "formatVersion": FORMAT_VERSION,
        "generator": f"xlsx2txt {__version__}",
        "source": {"name": path.name, "type": path.suffix.lower().lstrip(".") or "xlsx"},
        "sheetCount": len(sheets),
        "cellCount": sum(len(s["cells"]) for s in sheets),
        "hasVba": bool(vba),
        "warnings": warnings,
    }

    style_table = styles.to_json()
    table_styles = table_styles_to_json(wb._table_styles, wb._differential_styles) or {}
    styles_xml = None
    with zipfile.ZipFile(path) as archive:
        if "xl/styles.xml" in archive.namelist():
            styles_xml = archive.read("xl/styles.xml").decode("utf-8")
            # Custom slicer and timeline styles: the extensions of the styles part.
            ext_list = stylesheet_extensions(styles_xml)
            if ext_list:
                table_styles["extLst"] = ext_list
    if table_styles:
        style_table["tableStyles"] = table_styles
    unused = _unused_dxfs(wb, sheets)
    if unused:
        style_table["dxfs"] = unused
    colors = colors_to_json(wb._colors, styles_xml)
    if colors:
        style_table["colors"] = colors
    texts = _texts([sheets, workbook])
    return {
        "manifest": manifest,
        "workbook": workbook,
        "styles": style_table,
        "sheets": sheets,
        "theme": theme,
        "vba": vba,
        "vbaSources": vba_sources,
        "media": _named_files(media, texts),
        "pivots": pivots["files"],
        "printerSettings": _named_files(printer_files, texts),
        "chartParts": _named_files(chart_parts, texts),
        "richData": {entry["file"]: entry["xml"] for entry in rich_data or []},
        "embeddings": _named_files(embeddings, texts),
        "diagrams": _named_files(diagrams, texts),
        "extensionParts": _named_files(extension_parts, texts),
        "parts": _named_files(part_files, texts),
        "metadata": metadata,
    }
