"""Build an Excel workbook from the xlsx2txt model."""

import datetime
import html
import io
import json
import math
import re
import shutil
import tempfile
import zipfile
from contextlib import contextmanager
from pathlib import Path
from typing import Any
from xml.etree.ElementTree import ParseError
from xml.parsers import expat

from openpyxl import Workbook
from openpyxl.workbook.properties import WorkbookProperties
from openpyxl.workbook.views import BookView
from openpyxl.worksheet.views import Pane, Selection, SheetView
from openpyxl.packaging import manifest
from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment
from openpyxl.formatting.formatting import ConditionalFormatting
from openpyxl.formatting.rule import ColorScale, DataBar, IconSet, Rule
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
from openpyxl.cell.cell import ERROR_CODES
from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900, to_excel
from openpyxl.utils.indexed_list import IndexedList
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.workbook.protection import WorkbookProtection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
from openpyxl.worksheet.cell_range import MultiCellRange
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.merge import MergedCellRange
from openpyxl.worksheet.pagebreak import Break
from openpyxl.drawing.spreadsheet_drawing import AbsoluteAnchor
from openpyxl.utils.exceptions import CellCoordinatesException, IllegalCharacterError
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.worksheet.table import Table
from openpyxl.xml.functions import fromstring

from xlsx2txt.openpyxl_fixes import MAX_COLUMN, MAX_ROW, check_openpyxl, exact_numbers, plain_ranges
from xlsx2txt.drawings import build_image, chart_from_json
from xlsx2txt.extensions import cf_key
from xlsx2txt.exporter import formatted_lines, record_type
from xlsx2txt.package import MACRO_SHEETS, patch_package, ribbon_relationships
from xlsx2txt import phonetic
from xlsx2txt.links import StoredLink
from xlsx2txt.pivots import PivotBuilder
from xlsx2txt.styles import (
    StyleApplier,
    alignment_from_json,
    alignment_to_json,
    rich_text_from_json,
    border_from_json,
    border_to_json,
    color_from_json,
    colors_from_json,
    dxf_from_json,
    fill_from_json,
    fill_to_json,
    font_from_json,
    font_to_json,
    protection_from_json,
    protection_to_json,
    renumber_dxfs,
    table_styles_from_json,
)
from xlsx2txt.xmlfrag import carriage_returns_kept, escape_text, local_name, space_attribute


# Attributes of <outlinePr> in a sheet's "properties".
OUTLINE_ATTRS = ("summaryBelow", "summaryRight", "applyStyles", "showOutlineSymbols")
_RULE_XML_CLASSES = {"colorScale": ColorScale, "dataBar": DataBar, "iconSet": IconSet}

_ROOT_RELS = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
)


def decode_value(value: Any, value_type: str | None) -> Any:
    """Inverse of :func:`xlsx2txt.exporter.encode_value`. A value that is not
    of its type (written by hand) raises a ``ValueError``: it would become
    text without a word."""
    if value is None:
        return None
    if value_type == "n":
        if isinstance(value, str):
            try:
                value = float(value) if re.search(r"[.eE]", value) else int(value)
            except ValueError:
                raise ValueError(f"{value!r} is not a number (t is \"n\"; text has t \"s\")") from None
        if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
            raise ValueError(f"{value!r} is not a number (t is \"n\")")
        return value
    if value_type == "b":
        if isinstance(value, bool) or value in (0, 1):
            return bool(value)
        raise ValueError(f"{value!r} is not true or false (t is \"b\")")
    if value_type in ("s", "e"):
        if isinstance(value, (list, dict)):
            raise ValueError(f"the value is not text (t is {json.dumps(value_type)}; formatted text has t \"rs\")")
        return value if isinstance(value, str) else json.dumps(value)
    if value_type == "d":
        if "T" in value:
            return datetime.datetime.fromisoformat(value)
        if ":" in value:
            return datetime.time.fromisoformat(value)
        return datetime.date.fromisoformat(value)
    if value_type == "rs":
        return rich_text_from_json(value)
    if value_type == "td":
        return datetime.timedelta(seconds=value)
    raise ValueError(f"unknown type {value_type!r}")


def _set_attrs(obj: Any, data: dict[str, Any]) -> None:
    for name, value in data.items():
        setattr(obj, name, value)


def _apply_default_style(wb: Workbook, styles: dict[str, Any]) -> None:
    """Make the exported default style (index 0) the workbook default."""
    default = next(iter(styles.get("cellStyles") or []), None) or next(
        (named for named in styles.get("namedStyles") or [] if named.get("builtinId") == 0), None)  # chart sheets only
    if default is None:
        return
    wb._fonts = IndexedList([font_from_json(styles["fonts"][default["font"]])])
    fills = list(wb._fills)
    fills[0] = fill_from_json(styles["fills"][default["fill"]])
    wb._fills = IndexedList(fills)
    wb._borders = IndexedList([border_from_json(styles["borders"][default["border"]])])
    wb._alignments = IndexedList([alignment_from_json(styles["alignments"][default["alignment"]])])
    wb._protections = IndexedList([protection_from_json(styles["protections"][default["protection"]])])
    # openpyxl's "Normal" has a look of its own, unless the model says otherwise.
    for named in wb._named_styles:
        for key, table, value, to_json in (
                ("fontId", wb._fonts, named.font, font_to_json), ("fillId", wb._fills, named.fill, fill_to_json),
                ("borderId", wb._borders, named.border, border_to_json),
                ("alignmentId", wb._alignments, named.alignment, alignment_to_json),
                ("protectionId", wb._protections, named.protection, protection_to_json)):
            setattr(named._style, key, 0 if to_json(value) == to_json(table[0]) else table.add(value))


def _merge_cells(ws, refs: list[str]) -> None:
    """``ws.merge_cells`` for each range, at once: openpyxl checks each new
    range against all the others (a sheet with 50,000 merged ranges took
    hours). Ranges that overlap are left to openpyxl, which drops those
    inside another."""
    ranges = [MergedCellRange(ws, ref) for ref in dict.fromkeys(refs)]
    if _overlapping(ranges):
        for ref in refs:
            ws.merge_cells(ref)
        return
    for merged in ranges:
        ws._clean_merge_range(merged)
    ws.merged_cells = MultiCellRange(ranges)


def _overlapping(ranges: list) -> bool:
    active: list = []
    for cell_range in sorted(ranges, key=lambda r: r.min_row):
        active = [other for other in active if other.max_row >= cell_range.min_row]
        if any(other.min_col <= cell_range.max_col and cell_range.min_col <= other.max_col for other in active):
            return True
        active.append(cell_range)
    return False


def _write_cell(ws, coord: str, record: dict[str, Any], applier: StyleApplier) -> None:
    column_letter, row = coordinate_from_string(coord)
    column = column_index_from_string(column_letter)
    if row > MAX_ROW or column > MAX_COLUMN:
        raise ValueError("Excel has no such cell: the last one is XFD1048576")
    cell = ws.cell(row=row, column=column)

    if "s" in record:
        applier.apply(cell, record["s"])

    if isinstance(cell, MergedCell):
        return

    if "link" in record:
        cell.hyperlink = Hyperlink(ref=coord, **record["link"])

    value_type = record_type(record)
    if value_type == "f":
        f_type = record.get("fType")
        if f_type == "dataTable":
            cell.value = DataTableFormula(**record["fAttrs"])
        else:
            formula = record["f"] if "f" in record or "v" not in record else record["v"]
            if not isinstance(formula, str):
                raise ValueError(f"the formula is not text: {formula!r}")
            if not formula.startswith("="):  # openpyxl takes the first character for it
                formula = "=" + formula
            if f_type == "array":
                cell.value = ArrayFormula(ref=record["fRef"], text=formula)
            else:
                cell.value = formula
                cell.data_type = "f"  # an empty formula ("=") would become text
    else:
        value = decode_value(record.get("v"), value_type)
        try:
            cell.value = value
        except IllegalCharacterError:
            raise ValueError("the text has a control character, which Excel cannot hold") from None
        # Keep literal strings that look like formulas or errors as strings,
        # and errors openpyxl does not know (#SPILL!, #CALC!) as errors.
        if value is not None and value_type in ("s", "e"):
            cell.data_type = value_type
            cell._value = value  # openpyxl cuts text at 32767 characters

    if "comment" in record:
        comment = record["comment"]
        cell.comment = Comment(comment.get("text", ""), comment.get("author") or "")
        runs = comment.get("runs")
        # Formatted runs, unless the text was edited without them.
        if runs and "".join(run if isinstance(run, str) else run["text"] for run in runs) == cell.comment.text:
            cell.comment.rich = rich_text_from_json(runs)
        cell.comment.shape = comment.get("shape")  # the box, written by openpyxl_fixes


# What a cell of the model says that openpyxl does not write: ``{key: attribute}``.
_CELL_MARKS = {"cm": "cm", "vm": "vm", "showPhonetic": "ph"}


def _import_dimensions(ws, dims: dict[str, Any], applier: StyleApplier) -> None:
    for letter, data in dims.get("columns", {}).items():
        if column_index_from_string(letter) > MAX_COLUMN:
            raise ValueError(f"dimensions.columns: Excel has no column {letter}, the last one is XFD")
        dim = ws.column_dimensions[letter]
        dim.width = data.get("width", 0)  # (0 is not written: a column without a width)
        dim.zero_width = data.get("width") == 0  # (but for these, see openpyxl_fixes)
        if data.get("autoWidth"):
            dim.auto_width = dim.width
        dim.hidden = data.get("hidden", False)
        dim.outline_level = data.get("outlineLevel", 0)
        dim.collapsed = data.get("collapsed", False)
        dim.bestFit = data.get("bestFit", False)
        dim.phonetic = data.get("showPhonetic", False)
        if "min" in data:
            dim.min = data["min"]
            dim.max = data["max"]
        if "s" in data:
            applier.apply(dim, data["s"])

    for number, data in dims.get("rows", {}).items():
        if not str(number).isdecimal() or not 1 <= int(number) <= MAX_ROW:
            raise ValueError(f"dimensions.rows: Excel has no row {number!r}, they are 1 to {MAX_ROW}")
        dim = ws.row_dimensions[int(number)]
        if "height" in data:
            dim.height = data["height"]
            if data.get("autoHeight"):
                dim.auto_height = dim.height
        dim.thickTop, dim.thickBot = data.get("thickTop"), data.get("thickBot")
        dim.default_format = data.get("s") == 0
        dim.ph = data.get("showPhonetic", False)
        dim.hidden = data.get("hidden", False)
        dim.outline_level = data.get("outlineLevel", 0)
        dim.collapsed = data.get("collapsed", False)
        if "s" in data:
            applier.apply(dim, data["s"])


def _import_view(ws, data: dict[str, Any]) -> None:
    """Set ``ws.sheet_view``."""
    view = dict(data)
    freeze = view.pop("freezePanes", None)
    pane = view.pop("pane", False)
    selection = view.pop("selection", None)
    _set_attrs(ws.sheet_view, view)
    if freeze:
        ws.freeze_panes = freeze
    if pane is not False:  # a split window, or panes scrolled away from the frozen cells
        ws.sheet_view.pane = Pane(**pane) if pane else None
    if selection is not None:
        ws.sheet_view.selection = [Selection(**{"activeCell": None, "sqref": None, **data}) for data in selection]


class ModelError(ValueError):
    """A value of the model that cannot be written to a workbook."""


# What xlsx2txt, openpyxl and the XML parser raise for a value they cannot take.
_BAD_VALUES = (ValueError, TypeError, KeyError, AttributeError, IndexError, ParseError, CellCoordinatesException)


def _explain(error: BaseException) -> str:
    if isinstance(error, KeyError):
        return f"{error} is missing"
    return f"invalid XML: {error}" if isinstance(error, ParseError) else str(error)


@contextmanager
def _located(where: str):
    """Say in which part of the model a value is that cannot be written."""
    try:
        yield
    except _BAD_VALUES as error:
        raise ModelError(f"{where}{_explain(error)}") from error


def _import_sheet(wb: Workbook, sheet: dict[str, Any], applier: StyleApplier,
                  media: dict[str, bytes], pivots: PivotBuilder) -> None:
    ws = wb.create_sheet(sheet["name"])
    ws.sheet_state = sheet.get("state", "visible")

    if "tabColor" in sheet:
        ws.sheet_properties.tabColor = color_from_json(sheet["tabColor"])
    properties = dict(sheet.get("properties", {}))
    _set_attrs(ws.sheet_properties.outlinePr,
               {name: properties.pop(name) for name in OUTLINE_ATTRS if name in properties})
    ws.sheet_properties.pageSetUpPr.autoPageBreaks = properties.pop("autoPageBreaks", None)
    _set_attrs(ws.sheet_properties, properties)

    views = []
    for data in sheet.get("otherViews", []):
        ws.views.sheetView = [SheetView()]  # ws.sheet_view is the first one
        _import_view(ws, data)
        views += ws.views.sheetView
    ws.views.sheetView = [SheetView()]
    _import_view(ws, sheet.get("view", {}))
    ws.views.sheetView += views

    _set_attrs(ws.sheet_format, sheet.get("format", {}))
    ws.no_sheet_format = "format" not in sheet
    _import_dimensions(ws, sheet.get("dimensions", {}), applier)

    formatted = formatted_lines(sheet.get("dimensions", {}))
    ws.default_format_cells = set()  # written with s="0": see openpyxl_fixes
    for coord, record in sheet.get("cells", {}).items():
        try:
            if not record.get("s"):
                column, row = coordinate_from_string(coord)
                place = (row, column_index_from_string(column))
                if "s" in record or formatted(*place):
                    ws.default_format_cells.add(place)
            _write_cell(ws, coord, record, applier)
        except _BAD_VALUES as error:  # (not _located: a context manager per cell is slow)
            raise ModelError(f"{coord}: {_explain(error)}") from error

    # After the cells: merging keeps the format of the cells of the range.
    _merge_cells(ws, sheet.get("mergedCells", []))

    # Differential formats tables and the auto filter refer to: add them to
    # the workbook and renumber the references.
    dxf_ids = {key: wb._differential_styles.add(dxf_from_json(data))
               for key, data in (sheet.get("dxfs") or {}).items()}
    auto_filter = sheet.get("autoFilter")
    if isinstance(auto_filter, dict):
        ws.auto_filter = AutoFilter.from_tree(fromstring(renumber_dxfs(auto_filter["xml"], dxf_ids)))
    elif auto_filter:
        ws.auto_filter.ref = auto_filter

    printing = sheet.get("print", {})
    if "area" in printing:
        if plain_ranges(printing["area"], None):
            ws.print_area = printing["area"]
        else:  # a formula written by hand: exports have it in definedNames
            ws.defined_names["_xlnm.Print_Area"] = DefinedName("_xlnm.Print_Area",
                                                               attr_text=printing["area"].removeprefix("="))
    if "titleRows" in printing:
        ws.print_title_rows = printing["titleRows"]
    if "titleCols" in printing:
        ws.print_title_cols = printing["titleCols"]
    _set_attrs(ws.page_setup, printing.get("pageSetup", {}))
    _set_attrs(ws.page_margins, printing.get("margins", {}))
    _set_attrs(ws.print_options, printing.get("options", {}))
    if printing.get("fitToPage"):
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    for kind in ("row", "col"):
        for data in printing.get("pageBreaks", {}).get(f"{kind}s", []):
            getattr(ws, f"{kind}_breaks").append(Break(**data))

    if "protection" in sheet:
        protection = dict(sheet["protection"])
        password = protection.pop("password", None)
        _set_attrs(ws.protection, protection)
        if password:
            ws.protection.set_password(password, already_hashed=True)

    for data in sheet.get("dataValidations", []):
        data = dict(data)
        sqref = data.pop("sqref")
        item_list = data.pop("list", None)
        if item_list is not None and not data.get("formula1"):  # written by hand: for older versions of Excel
            data["formula1"] = '"' + item_list.replace('"', "") + '"'
        dv = DataValidation(**data)
        if item_list is not None:
            dv.item_list = item_list  # written by openpyxl_fixes
        dv.sqref = sqref
        ws.add_data_validation(dv)

    if sheet.get("dataValidationSettings"):
        _set_attrs(ws.data_validations, sheet["dataValidationSettings"])

    for block in sheet.get("conditionalFormatting", []):
        for data in block["rules"]:
            data = dict(data)
            kwargs = {}
            for part, cls in _RULE_XML_CLASSES.items():
                if part in data:
                    kwargs[part] = cls.from_tree(fromstring(data.pop(part)))
            dxf = dxf_from_json(data.pop("dxf", None))
            if dxf is not None:  # registered now, before the formats nothing refers to
                wb._differential_styles.add(dxf)
            data.pop("extId", None)  # linked after saving, see import_model()
            rule = Rule(dxf=dxf, **data, **kwargs)
            ws.conditional_formatting.add(ConditionalFormatting(block["range"], pivot=block.get("pivot")), rule)

    for image in sheet.get("images", []):
        if image["file"] not in media:
            raise ValueError(f"missing image file media/{image['file']}")
        picture = build_image(media[image["file"]], image["anchor"])
        if image.get("pic"):  # the picture as stored, written by openpyxl_fixes
            picture.pic_xml, picture.pic_rels = image["pic"], image.get("rels") or {}
            picture.pic_media = {}
            for rel in picture.pic_rels.values():
                if "file" in rel:
                    if rel["file"] not in media:
                        raise ValueError(f"missing image file media/{rel['file']}")
                    picture.pic_media[rel["file"]] = media[rel["file"]]
        ws.add_image(picture)

    for chart in sheet.get("charts", []):
        ws.add_chart(chart_from_json(chart))

    for entry in sheet.get("pivotTables", []):
        ws.add_pivot(pivots.table(entry, dxf_ids))

    for xml in sheet.get("tables", []):
        ws.add_table(Table.from_tree(fromstring(renumber_dxfs(xml, dxf_ids))))

    for data in sheet.get("definedNames", []):
        ws.defined_names[data["name"]] = _defined_name(data)


def _defined_name(data: dict[str, Any]) -> DefinedName:
    extra = {k: v for k, v in data.items() if k not in ("name", "value") and k in DefinedName.__attrs__}
    return DefinedName(name=data["name"], attr_text=str(data["value"]).removeprefix("="), **extra)


_CONTENT_TYPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>'
    '</Types>'
)


def _custom_property(data: dict[str, Any]):
    from openpyxl.packaging import custom

    if "xml" in data and "type" not in data:  # written by package.patch_package
        return custom.StringProperty(name=data["name"], value="")
    cls = getattr(custom, data.get("type", ""), None)
    if cls is None or not data.get("type", "").endswith("Property"):
        raise ValueError(f"Unknown custom property type: {data.get('type')!r}")
    value = data["value"]
    if cls is custom.DateTimeProperty:
        value = datetime.datetime.fromisoformat(value)
    return cls(name=data["name"], value=value)


def _vba_archive(parts: dict[str, bytes]) -> zipfile.ZipFile:
    """Build an in-memory archive that openpyxl merges into the saved file."""
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        archive.writestr("[Content_Types].xml", _CONTENT_TYPES)
        if "_rels/.rels" not in parts:
            archive.writestr("_rels/.rels", _ROOT_RELS)
        for name, content in parts.items():
            archive.writestr(name, content)
    buffer.seek(0)
    return zipfile.ZipFile(buffer, "r")


def build_workbook(model: dict[str, Any]) -> Workbook:
    """Create an openpyxl workbook from a model."""
    wb = Workbook()
    wb.remove(wb.active)

    workbook = model["workbook"]
    wb.epoch = CALENDAR_MAC_1904 if workbook.get("epoch") == 1904 else CALENDAR_WINDOWS_1900

    styles = model["styles"]
    _apply_default_style(wb, styles)
    table_styles_from_json(styles.get("tableStyles"), wb)
    colors_from_json(styles.get("colors"), wb)
    applier = StyleApplier(styles)
    applier.register_named(wb)
    pivots = PivotBuilder(model.get("pivots") or {})

    for sheet in model["sheets"]:
        with _located(f"[{sheet['name']}] "):
            _import_sheet(wb, sheet, applier, model.get("media") or {}, pivots)

    wb.loose_pivot_caches = [pivots.loose_cache(entry) for entry in workbook.get("pivotCaches", [])]

    for data in sorted(workbook.get("chartsheets", []), key=lambda d: d["position"]):
        chartsheet = wb.create_chartsheet(data["name"], data["position"])
        chartsheet.sheet_state = data.get("state", "visible")
        for name in data.get("definedNames", []):
            chartsheet.defined_names = getattr(chartsheet, "defined_names", None) or {}
            chartsheet.defined_names[name["name"]] = _defined_name(name)
        for chart in data.get("charts", []):
            built = chart_from_json(chart)
            anchor = built.anchor
            chartsheet.add_chart(built)  # gives the chart an empty anchor
            if isinstance(anchor, AbsoluteAnchor) and anchor.ext is not None:
                built.anchor = anchor  # the size stored for the chart, whether it is printed

    for data in workbook.get("customProperties", []):
        wb.custom_doc_props.append(_custom_property(data))

    for number, data in enumerate(workbook.get("externalLinks", []), start=1):
        with _located(f"external link [{number}]: "):
            wb._external_links.append(StoredLink(data))

    if wb.worksheets:
        active = workbook.get("activeSheet", 0)
        active = active if 0 <= active < len(wb.worksheets) else 0
        wb.active = wb._sheets.index(wb.worksheets[active])
    for data in workbook.get("chartsheets", []):
        if data.get("active") is True and data.get("state", "visible") == "visible":
            wb.active = wb._sheets.index(wb[data["name"]])

    if "creator" not in workbook.get("properties", {}):
        wb.properties.creator = None  # openpyxl's default is "openpyxl"
    for name, value in workbook.get("properties", {}).items():
        if name in ("created", "modified", "lastPrinted"):
            value = datetime.datetime.fromisoformat(value)
        setattr(wb.properties, name, value)

    _set_attrs(wb.calculation, workbook.get("calculation", {}))
    settings = dict(workbook.get("settings") or {})
    settings.pop("dateCompatibility", None)  # of Strict workbooks only (exports before 0.9.15 have it)
    wb.code_name = settings.get("codeName")
    wb.workbook_properties = WorkbookProperties(**settings)  # written by openpyxl_fixes
    if workbook.get("views"):
        wb.views = [BookView(**view) for view in workbook["views"]]
    if not workbook.get("protection"):
        wb.security = None  # openpyxl would write an empty <workbookProtection/>
    else:
        data = dict(workbook["protection"])
        # Passwords are stored hashed; do not hash them again.
        workbook_password = data.pop("workbookPassword", None)
        revisions_password = data.pop("revisionsPassword", None)
        wb.security = WorkbookProtection(**data)
        if workbook_password:
            wb.security.set_workbook_password(workbook_password, already_hashed=True)
        if revisions_password:
            wb.security.set_revisions_password(revisions_password, already_hashed=True)

    for data in workbook.get("definedNames", []):
        wb.defined_names[data["name"]] = _defined_name(data)

    if model.get("theme"):
        wb.loaded_theme = model["theme"].encode("utf-8")

    if model.get("vba"):
        wb.vba_archive = _vba_archive(model["vba"])

    # Excel (and openpyxl) need a sheet, and one that is not hidden.
    if not wb._sheets:
        raise ValueError("The workbook has no sheets: Excel needs at least one")
    if all(sheet.sheet_state != "visible" for sheet in wb._sheets):
        raise ValueError("Every sheet is hidden: Excel needs at least one visible sheet")

    # Differential formats nothing refers to, last: not merged with the
    # others (equal formats stay two), so references cannot land on them.
    for data in styles.get("dxfs") or []:
        wb._differential_styles.styles.append(dxf_from_json(data) or DifferentialStyle())

    return wb


def _table_extensions(model: dict[str, Any]) -> dict[str, str]:
    """``{table name: <extLst>}`` kept with the tables' XML (openpyxl drops it)."""
    result = {}
    for sheet in model["sheets"]:
        for xml in sheet.get("tables", []):
            name = re.search(r'\bdisplayName="([^"]*)"', xml)
            extension = re.search(r"<(?:\w+:)?extLst\b.*</(?:\w+:)?extLst>(?=\s*</(?:\w+:)?table>\s*$)", xml, re.S)
            if name and extension:
                result[html.unescape(name.group(1))] = extension.group(0)
    return result


def _table_ids(model: dict[str, Any]) -> dict[str, str]:
    ids = {}
    for sheet in model["sheets"]:
        for xml in sheet.get("tables", []):
            root = re.search(r"<(?:\w+:)?table\b[^>]*>", xml)
            table_id = re.search(r'\bid="(\d+)"', root.group(0)) if root else None
            name = re.search(r'\bdisplayName="([^"]*)"', root.group(0)) if root else None
            if table_id and name:
                ids[html.unescape(name.group(1))] = table_id.group(1)
    if len(set(ids.values())) != len(ids):
        return {}  # duplicate ids (edited by hand): let openpyxl number them
    return ids


_HEADER_FOOTER_FLAGS = ("differentOddEven", "differentFirst", "scaleWithDoc", "alignWithMargins")


def _header_footer(sheet: dict[str, Any]) -> list[str]:
    """The <headerFooter> element, written after saving: openpyxl rewrites
    the texts (and drops the ones it cannot parse) and writes no element
    with flags only."""
    data = sheet.get("print", {}).get("headerFooter") or {}
    if not data:
        return []
    flags = "".join(f' {name}="{int(data[name])}"' for name in _HEADER_FOOTER_FLAGS if name in data)
    parts = "".join(f"<{name}{space_attribute(data[name])}>{escape_text(data[name])}</{name}>" for name in
                    ("oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter")
                    if name in data)
    return [f'<headerFooter xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"{flags}>{parts}'
            "</headerFooter>"]


# openpyxl looks up the content type of pictures in its own (strict)
# mimetypes table, which lacks some formats.
manifest.mimetypes.add_type("image/webp", ".webp", strict=True)


def _cell_phonetics(model: dict[str, Any], wb: Workbook) -> dict[str, dict[str, str]]:
    """``{sheet name: {cell: XML}}`` of the phonetic guides of cell text, their
    fonts added to the workbook (see :mod:`xlsx2txt.phonetic`)."""
    result: dict[str, dict[str, str]] = {}
    for sheet in model["sheets"]:
        for coord, record in sheet.get("cells", {}).items():
            guides = record.get("phonetic")
            if guides:
                font_id = wb._fonts.add(font_from_json(guides["font"])) if guides.get("font") else None
                result.setdefault(sheet["name"], {})[coord] = phonetic.fragment(guides, font_id)
    return result


def _phonetic_elements(fragments: list[str], font_id: int | None) -> list[str]:
    """A sheet's elements with the number of its phonetic guides' font
    (exported by content as ``phoneticFont``) put back on ``<phoneticPr>``."""
    if font_id is None:
        return fragments
    return [re.sub(r"^(<[\w.:-]+)", rf'\1 fontId="{font_id}"', fragment, count=1)
            if local_name(fragment) == "phoneticPr" else fragment for fragment in fragments]


def _formula_result(record: dict[str, Any], epoch) -> tuple[str | None, str] | None:
    """The type and text of the last result of a formula, as in a file."""
    if record.get("t") != "f" or record.get("v") is None:
        return None
    value = decode_value(record["v"], record.get("vt", "n"))
    if isinstance(value, bool):
        return "b", str(int(value))
    if isinstance(value, (datetime.datetime, datetime.date, datetime.time, datetime.timedelta)):
        value = to_excel(value, epoch)
    if isinstance(value, (int, float)):
        if isinstance(value, float) and not math.isfinite(value):
            return None
        return None, str(int(value)) if abs(value) < 1e15 and value == int(value) else repr(value)
    text = str(value)
    return ("e" if text in ERROR_CODES else "str"), text


def _add_results(wb: Workbook, model: dict[str, Any]) -> bool:
    """Set the last results of formulas to be written (by openpyxl_fixes);
    whether there are any, or no formulas at all."""
    formulas = found = 0
    for sheet in model["sheets"]:
        results = {}
        for coord, record in sheet.get("cells", {}).items():
            if record.get("t") == "f":
                formulas += 1
                result = _formula_result(record, wb.epoch)
                if result is not None:
                    column, row = coordinate_from_string(coord)
                    results[row, column_index_from_string(column)] = result
        found += len(results)
        wb[sheet["name"]].formula_results = results
    return bool(found) or not formulas


def import_model(model: dict[str, Any], output: str | Path, results: bool = False) -> Path:
    """Build a workbook from a model and save it to ``output``.

    A model with a value that cannot be written raises a ``ValueError``; an
    existing ``output`` is replaced only once the workbook is complete.

    ``results``: also write the last results of formulas the model has. Only
    for a model that was not edited since it was exported: Excel calculates
    all formulas when it opens the file, other programs show what is there.
    """
    check_openpyxl()
    output = Path(output)
    with tempfile.TemporaryDirectory() as tmp:
        built = Path(tmp) / f"workbook{output.suffix.lower()}"
        try:
            with carriage_returns_kept():
                _write_workbook(model, built, results)
            _check_xml(built, model)
        except ValueError:
            raise
        except _BAD_VALUES as error:
            raise ModelError(f"The model has a value that cannot be written: {_explain(error)}") from error
        output.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(built, output)
    return output


def _check_xml(path: Path, model: dict[str, Any]) -> None:
    """Refuse XML fragments of the model that leave a part Excel cannot open
    (edited by hand, or badly merged). Files kept as they are, and VML,
    which Excel itself writes with HTML in it, are not checked."""
    kept = {content if isinstance(content, bytes) else content.encode("utf-8")
            for store in ("parts", "extensionParts", "diagrams", "chartParts", "richData", "vba")
            for content in (model.get(store) or {}).values()}
    with zipfile.ZipFile(path) as archive:
        for name in archive.namelist():
            if name.startswith("/") or ".." in name.split("/") or "\\" in name:
                raise ModelError(f"The model names a part {name!r}, which is not a place in a workbook")
            if not name.endswith((".xml", ".rels")):
                continue
            content = archive.read(name)
            if content in kept:
                continue
            parser = expat.ParserCreate(namespace_separator=" ")
            try:
                parser.Parse(content, True)
            except (expat.ExpatError, LookupError) as error:
                raise ModelError(f"The XML kept in the model makes {name} invalid: {error}") from error


def has_macros(model: dict[str, Any]) -> bool:
    return bool(model.get("vba")) or any(sheet.get("type") in MACRO_SHEETS for sheet in model["sheets"])


def _write_workbook(model: dict[str, Any], output: Path, results: bool) -> None:
    # Excel opens a file only if its content type is that of its extension.
    macro_enabled = {".xlsx": False, ".xltx": False, ".xlsm": True, ".xltm": True}.get(
        output.suffix, bool(model["workbook"].get("macroEnabled")))
    if has_macros(model) and not macro_enabled and output.suffix:
        raise ValueError(f"The workbook has macros, and Excel does not open a {output.suffix} file with macros: "
                         "import it as .xlsm (or .xltm)")
    with exact_numbers():
        wb = build_workbook(model)
        wb.template = output.suffix in (".xltx", ".xltm")
        properties = dict(model["workbook"].get("extendedProperties") or {})
        if not (results and _add_results(wb, model)):
            properties.pop("application", None)  # so that programs other than Excel calculate too
        # The font of each sheet's phonetic guides (see _phonetic_elements).
        phonetic_fonts = {s["name"]: wb._fonts.add(font_from_json(s["phoneticFont"]))
                          for s in model["sheets"] if s.get("phoneticFont")}
        cell_phonetics = _cell_phonetics(model, wb)
        wb.save(output)
    # openpyxl does not write printer settings, shapes, worksheet extensions
    # and threaded comments; add them to the saved package.
    files = model.get("printerSettings") or {}
    chartsheets = model["workbook"].get("chartsheets", [])
    settings = {
        sheet["name"]: files[sheet["printerSettings"]]
        for sheet in model["sheets"] + chartsheets
        if sheet.get("printerSettings") in files
    }
    shapes = {sheet["name"]: sheet.get("shapes", []) for sheet in model["sheets"] + chartsheets}
    cf_ids = {
        sheet["name"]: {
            cf_key(block["range"], rule.get("priority", 0)): rule["extId"]
            for block in sheet.get("conditionalFormatting", []) for rule in block["rules"] if rule.get("extId")
        }
        for sheet in model["sheets"]
    }
    patch_package(
        output,
        printer_settings=settings,
        shapes=shapes,
        media=model.get("media") or {},
        sheet_extensions={sheet["name"]: sheet.get("extensions", []) for sheet in model["sheets"]},
        cf_ids=cf_ids,
        sheet_threads={sheet["name"]: sheet.get("threadedComments", []) for sheet in model["sheets"]},
        persons=model["workbook"].get("persons") or [],
        sheet_elements={s["name"]: _phonetic_elements(s.get("xmlElements", []), phonetic_fonts.get(s["name"]))
                        + _header_footer(s) for s in model["sheets"]},
        cell_metadata={
            s["name"]: {coord: {name: int(r[key]) for key, name in _CELL_MARKS.items() if r.get(key)}
                        for coord, r in s.get("cells", {}).items() if any(r.get(key) for key in _CELL_MARKS)}
            for s in model["sheets"]
        },
        metadata=model.get("metadata"),
        workbook_elements=model["workbook"].get("xmlElements") or [],
        workbook_extensions=model["workbook"].get("extensions") or [],
        backgrounds={s["name"]: s["background"] for s in model["sheets"] + chartsheets if s.get("background")},
        header_footer_pictures={s["name"]: s["headerFooterPictures"] for s in model["sheets"] + chartsheets
                                if s.get("headerFooterPictures")},
        stylesheet_extensions=(model["styles"].get("tableStyles") or {}).get("extLst"),
        chartsheet_elements={s["name"]: s["xmlElements"] for s in chartsheets if s.get("xmlElements")},
        layers={s["name"]: [g.get("layer") for g in s.get("charts", []) + s.get("images", [])]
                for s in model["sheets"]},
        charts={s["name"]: s.get("charts", []) for s in model["sheets"] + model["workbook"].get("chartsheets", [])},
        chart_parts=model.get("chartParts") or {},
        form_controls={s["name"]: s["formControls"] for s in model["sheets"] if s.get("formControls")},
        vml_shapes={s["name"]: s["vmlShapes"] for s in model["sheets"] if s.get("vmlShapes")},
        ole_objects={s["name"]: s["oleObjects"] for s in model["sheets"] if s.get("oleObjects")},
        embeddings=model.get("embeddings") or {},
        rich_data=model["workbook"].get("richData") or [],
        no_theme=not model.get("theme"),
        theme_rels=model["workbook"].get("themeRels") if model.get("theme") else None,
        vba=model.get("vba") or {},
        filter_ids={s["name"]: s["filterIds"] for s in model["sheets"] if s.get("filterIds")},
        custom_properties=[entry.get("xml") for entry in model["workbook"].get("customProperties", [])],
        table_ids=_table_ids(model),
        diagrams=model.get("diagrams") or {},
        extension_parts=model.get("extensionParts") or {},
        sheet_ids=model["workbook"].get("sheetIds") or {},
        kept_parts=model["workbook"].get("parts") or {},
        linked_elements={s["name"]: s["linkedElements"] for s in model["sheets"] if s.get("linkedElements")},
        part_files=model.get("parts") or {},
        outline_levels={s["name"]: {k: v for k, v in s.get("format", {}).items()
                                    if k in ("outlineLevelRow", "outlineLevelCol")} for s in model["sheets"]},
        empty_strings=any(record.get("v") == "" for s in model["sheets"] for record in s.get("cells", {}).values()),
        absent_properties=[name for name in ("created", "modified")
                           if name not in model["workbook"].get("properties", {})],
        rich_data_files=model.get("richData") or {},
        sheet_kinds={s["name"]: s["type"] for s in model["sheets"] if s.get("type")},
        macro_enabled_workbook=macro_enabled,
        root_relationships=ribbon_relationships((model.get("vba") or {}).get("_rels/.rels")),
        extended_properties=properties,
        cell_phonetics=cell_phonetics,
        table_extensions=_table_extensions(model),
    )
