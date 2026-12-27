"""Fuzz tests.

Generative: random workbooks (values of every kind, rich text, styles, merged
cells, comments, hyperlinks, data validation, conditional formatting of several
kinds, tables, charts, pictures, outlines, print settings, headers and
footers, auto filters, views, formats of whole rows and columns, hidden sheets,
names, sizes, hidden rows and columns, frozen panes, tab
colors, protection, document properties, sheet names)
must come back unchanged through export, the directory and import.

Mutation: broken variants of the example workbooks (attributes and elements
changed or removed, parts missing) must either fail to export with an error or
export to a model that imports again.

The number of examples is small by default; set XLSX2TXT_FUZZ_EXAMPLES for a
longer run (e.g. 2000).
"""

import datetime
import io
import math
import random
import re
import traceback
import warnings
import zipfile
from pathlib import Path
from xml.etree import ElementTree
from xml.parsers import expat

import pytest

hypothesis = pytest.importorskip("hypothesis")
from hypothesis import assume, given  # noqa: E402
from hypothesis import strategies as st  # noqa: E402
from PIL import Image as PILImage  # noqa: E402
from openpyxl import Workbook, load_workbook  # noqa: E402
from openpyxl.comments import Comment  # noqa: E402
from openpyxl.drawing.image import Image  # noqa: E402
from openpyxl.cell.rich_text import CellRichText, TextBlock  # noqa: E402
from openpyxl.cell.text import InlineFont  # noqa: E402
from openpyxl.chart import BarChart, LineChart, PieChart, Reference  # noqa: E402
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule  # noqa: E402
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402
from openpyxl.utils.exceptions import IllegalCharacterError  # noqa: E402
from openpyxl.workbook.defined_name import DefinedName  # noqa: E402
from openpyxl.worksheet.datavalidation import DataValidation  # noqa: E402
from openpyxl.worksheet.pagebreak import Break  # noqa: E402
from openpyxl.worksheet.table import Table, TableStyleInfo  # noqa: E402

from xlsx2txt import diff_models, export_model, export_xlsx, import_dir, load_model  # noqa: E402
from xlsx2txt.converter import roundtrip_diff  # noqa: E402
from xlsx2txt.importer import import_model  # noqa: E402
from xlsx2txt.xmlfrag import carriage_returns_kept  # noqa: E402

from .fuzzing import FUZZ, kept_when_failing  # noqa: E402
from .packages import faults, links, read  # noqa: E402
from .test_xml_paths import ALLOWED, _collect  # noqa: E402

# Text a cell can hold: no surrogates, no characters XML 1.0 forbids.
_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")
TEXT = st.one_of(
    st.text(st.characters(blacklist_categories=("Cs",)), max_size=30),
    # What XML and Excel treat specially: line ends, escapes, spaces around.
    st.lists(st.sampled_from(["a", "\r", "\n", "\r\n", "\t", " ", "_x000D_", "_x005F_", "_x0041_", "&amp;", "<", "]]>",
                              '"', "'", "\u00a0", "\u2028", "\U0001f600"]), max_size=8).map("".join),
).map(lambda s: _ILLEGAL.sub("", s))
NUMBER = st.one_of(
    st.integers(min_value=-(2 ** 53), max_value=2 ** 53),
    st.floats(allow_nan=False, allow_infinity=False, width=64).filter(lambda x: abs(x) < 1e300 and x != 0 or x == 0),
)
DATE = st.datetimes(min_value=datetime.datetime(1900, 3, 1), max_value=datetime.datetime(9999, 12, 31)).map(
    lambda d: d.replace(microsecond=d.microsecond // 1000 * 1000))
# No empty text: openpyxl writes an empty cell for it, which is read as none.
VALUE = st.one_of(TEXT.filter(lambda s: s and not s.startswith("=")), NUMBER, st.booleans(), DATE,
                  st.sampled_from(["=1+2", "=SUM(A1:A3)", '="x"&"y"', "=TODAY()", "=A1*2"]))
COLOR = st.integers(0, 0xFFFFFF).map(lambda c: f"FF{c:06X}")
NUMBER_FORMAT = st.sampled_from(["General", "0", "0.00", "#,##0", "0%", "yyyy-mm-dd", "@", '"x" 0.0;[Red]-0.0',
                                 "hh:mm:ss", "# ?/?", "0.00E+00"])
SIDE = st.builds(Side, style=st.sampled_from([None, "thin", "medium", "dashed", "double", "thick"]), color=COLOR)


@st.composite
def styles(draw):
    return {
        "font": Font(name=draw(st.sampled_from(["Calibri", "Arial", "Times New Roman", "Noto Sans"])),
                     size=draw(st.sampled_from([8, 10, 11, 12.5, 14, 20])), bold=draw(st.booleans()),
                     italic=draw(st.booleans()), underline=draw(st.sampled_from([None, "single", "double"])),
                     strike=draw(st.booleans()), color=draw(COLOR)),
        "fill": draw(st.one_of(st.just(PatternFill()), st.builds(PatternFill, fill_type=st.just("solid"),
                                                                   fgColor=COLOR))),
        "border": Border(left=draw(SIDE), right=draw(SIDE), top=draw(SIDE), bottom=draw(SIDE)),
        "alignment": Alignment(horizontal=draw(st.sampled_from([None, "left", "center", "right"])),
                               vertical=draw(st.sampled_from([None, "top", "center", "bottom"])),
                               wrap_text=draw(st.booleans()), indent=draw(st.integers(0, 5))),
        "number_format": draw(NUMBER_FORMAT),
    }


SHEET_NAME = st.text(st.characters(blacklist_categories=("Cs", "Cc"), blacklist_characters="[]:*?/\\'\ufffe\uffff"),
                     min_size=1, max_size=31).filter(
    lambda s: s.strip() == s and s.lower() != "history" and len(s.encode("utf-16-le")) <= 62)  # as Excel counts


@st.composite
def workbooks(draw):
    wb = Workbook()
    wb.remove(wb.active)
    names = draw(st.lists(SHEET_NAME, min_size=1, max_size=3, unique_by=str.lower))
    for name in names:
        ws = wb.create_sheet(name)
        cells = draw(st.dictionaries(st.tuples(st.integers(1, 30), st.integers(1, 8)), VALUE, max_size=25))
        for (row, column), value in cells.items():
            ws.cell(row, column, value)
        for (row, column) in draw(st.lists(st.sampled_from(sorted(cells)), max_size=5)) if cells else []:
            style = draw(styles())
            cell = ws.cell(row, column)
            cell.font, cell.fill, cell.border = style["font"], style["fill"], style["border"]
            cell.alignment, cell.number_format = style["alignment"], style["number_format"]
        if cells and draw(st.booleans()):
            row, column = draw(st.sampled_from(sorted(cells)))
            ws.cell(row, column).comment = Comment(draw(TEXT) or "note", draw(TEXT.filter(bool)) or "author")
        if draw(st.booleans()):  # a merged block below the cells, not over them
            top = 32 + draw(st.integers(0, 5))
            ws.merge_cells(start_row=top, start_column=1, end_row=top + draw(st.integers(0, 2)),
                           end_column=1 + draw(st.integers(1, 3)))
        for column in draw(st.lists(st.integers(1, 8), max_size=3, unique=True)):
            dimension = ws.column_dimensions[get_column_letter(column)]
            dimension.width = draw(st.sampled_from([3, 8.43, 12.5, 40]))
            dimension.hidden = draw(st.booleans())
        for row in draw(st.lists(st.integers(1, 30), max_size=3, unique=True)):
            ws.row_dimensions[row].height = draw(st.sampled_from([9, 15, 30.75]))
            ws.row_dimensions[row].hidden = draw(st.booleans())
        if draw(st.booleans()):
            ws.freeze_panes = f"{get_column_letter(draw(st.integers(1, 4)))}{draw(st.integers(1, 6))}"
        if cells and draw(st.booleans()):
            row, column = draw(st.sampled_from(sorted(cells)))
            ws.cell(row, column).hyperlink = draw(st.sampled_from(
                ["https://example.com/a?b=1&c=2", "mailto:someone@example.com", f"#'{name}'!A1"]))
        if draw(st.booleans()):
            validation = DataValidation(type=draw(st.sampled_from(["list", "whole", "decimal", "textLength"])),
                                        operator="between", formula1='"a,b,c"', formula2="10",
                                        allow_blank=draw(st.booleans()), prompt=draw(TEXT) or None)
            validation.add(f"H1:H{draw(st.integers(1, 20))}")
            ws.add_data_validation(validation)
        if draw(st.booleans()):
            ws.conditional_formatting.add(f"A1:B{draw(st.integers(1, 20))}", CellIsRule(
                operator=draw(st.sampled_from(["greaterThan", "lessThan", "equal", "between"])),
                formula=["1", "5"], font=Font(color=draw(COLOR), bold=draw(st.booleans())),
                fill=PatternFill("solid", bgColor=draw(COLOR))))
        if draw(st.booleans()):
            ws.conditional_formatting.add(f"C1:C{draw(st.integers(1, 20))}", draw(st.sampled_from([
                ColorScaleRule(start_type="min", start_color="FFF8696B", end_type="max", end_color="FF63BE7B"),
                DataBarRule(start_type="min", end_type="max", color="FF638EC6", showValue=False),
                FormulaRule(formula=["ISBLANK(C1)"], fill=PatternFill("solid", bgColor="FFFFC7CE"),
                            stopIfTrue=True)])))
        if draw(st.booleans()):
            ws.sheet_properties.tabColor = draw(COLOR)
        if draw(st.booleans()):  # rich text below the cells
            blocks = [TextBlock(InlineFont(b=draw(st.booleans()), i=draw(st.booleans()), color=draw(COLOR),
                                           sz=draw(st.sampled_from([9, 11, 14]))), text)
                      for text in draw(st.lists(TEXT.map(lambda t: t or "x"), min_size=1, max_size=3))]
            ws.cell(40, draw(st.integers(1, 8))).value = CellRichText(*blocks)
        if draw(st.booleans()):  # a table below the cells
            top = 42
            width, height = draw(st.integers(1, 4)), draw(st.integers(1, 5))
            for column in range(1, width + 1):
                ws.cell(top, column, f"Head{column}")
                for row in range(top + 1, top + height + 1):
                    ws.cell(row, column, draw(st.one_of(NUMBER, TEXT.filter(lambda t: t and not t.startswith("=")))))
            table = Table(displayName=f"T{len(wb.sheetnames)}_{draw(st.integers(0, 999))}",
                          ref=f"A{top}:{get_column_letter(width)}{top + height}")
            table.tableStyleInfo = TableStyleInfo(name=draw(st.sampled_from(
                ["TableStyleMedium9", "TableStyleLight1", "TableStyleDark3"])), showRowStripes=draw(st.booleans()))
            ws.add_table(table)
        if draw(st.booleans()):  # a chart of the first columns
            chart = draw(st.sampled_from([BarChart, LineChart, PieChart]))()
            chart.title = draw(TEXT) or None
            chart.add_data(Reference(ws, min_col=1, min_row=1, max_col=draw(st.integers(1, 3)),
                                     max_row=draw(st.integers(2, 10))), titles_from_data=True)
            ws.add_chart(chart, f"J{draw(st.integers(1, 20))}")
        if draw(st.booleans()):
            for row in range(draw(st.integers(1, 5)), draw(st.integers(6, 12))):
                ws.row_dimensions[row].outlineLevel = draw(st.integers(1, 3))
            ws.column_dimensions.group("B", "C", outline_level=draw(st.integers(1, 2)),
                                       hidden=draw(st.booleans()))
        if draw(st.booleans()):  # print settings
            ws.page_setup.orientation = draw(st.sampled_from(["portrait", "landscape"]))
            ws.page_setup.paperSize = draw(st.sampled_from([1, 9, 11]))
            ws.page_setup.fitToWidth = draw(st.integers(0, 3))
            ws.page_margins.left = draw(st.sampled_from([0.25, 0.7, 1.0]))
            if draw(st.booleans()):  # (off is the default, which is not written back)
                ws.print_options.gridLines = True
            ws.print_area = f"A1:D{draw(st.integers(1, 30))}"
            ws.print_title_rows = "1:1"
            ws.oddHeader.center.text = draw(TEXT.filter(lambda t: "&" not in t)) or "Title"
            ws.oddFooter.right.text = "Page &P of &N"
            ws.row_breaks.append(Break(id=draw(st.integers(1, 30))))
        if draw(st.booleans()):
            ws.auto_filter.ref = f"A1:C{draw(st.integers(2, 30))}"
        if draw(st.booleans()):  # a picture
            buffer = io.BytesIO()
            PILImage.new("RGB", (draw(st.integers(1, 40)), draw(st.integers(1, 40))),
                         draw(st.tuples(st.integers(0, 255), st.integers(0, 255), st.integers(0, 255)))
                         ).save(buffer, format=draw(st.sampled_from(["PNG", "JPEG", "GIF"])))
            ws.add_image(Image(buffer), f"{get_column_letter(draw(st.integers(1, 12)))}{draw(st.integers(1, 40))}")
        if draw(st.booleans()):  # the view
            ws.sheet_view.zoomScale = draw(st.sampled_from([50, 85, 100, 150, 400]))
            ws.sheet_view.showGridLines = draw(st.booleans())
            ws.sheet_view.rightToLeft = draw(st.booleans())
        if draw(st.booleans()):  # formats of whole columns and rows
            style = draw(styles())
            column = ws.column_dimensions[get_column_letter(draw(st.integers(1, 8)))]
            column.font, column.fill = style["font"], style["fill"]
            row = ws.row_dimensions[draw(st.integers(1, 30))]
            row.font, row.number_format = style["font"], style["number_format"]
        if len(names) > 1 and draw(st.booleans()):
            ws.sheet_state = draw(st.sampled_from(["hidden", "veryHidden"]))
        if draw(st.booleans()):
            ws.protection.sheet = True
            ws.protection.formatCells = draw(st.booleans())
    if all(ws.sheet_state != "visible" for ws in wb.worksheets):
        wb.worksheets[0].sheet_state = "visible"
    wb.active = next(i for i, ws in enumerate(wb.worksheets) if ws.sheet_state == "visible")
    if draw(st.booleans()):
        wb.properties.title = draw(TEXT) or None
        wb.properties.creator = draw(TEXT) or None
    if draw(st.booleans()):
        sheet = wb.sheetnames[0].replace("'", "''")
        name = f"Data_{draw(st.integers(0, 99))}"
        wb.defined_names[name] = DefinedName(name, attr_text=f"'{sheet}'!$A$1:$B${draw(st.integers(1, 30))}")
    return wb


# Fonts, fills and borders no cell uses (openpyxl adds one each time a cell's
# is set) are not kept, nor an empty <alignment/>; the formats of the cells
# are compared in the models.
UNUSED = [(r"xl/styles\.xml", r"/styleSheet/(fonts|fills|borders|numFmts)/.*"),
          (r"xl/styles\.xml", r"/styleSheet/cellXfs/xf(/alignment|@applyAlignment)")]


def _values(path):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = load_workbook(path)
    return {(ws.title, cell.coordinate): cell.value for ws in wb.worksheets for row in ws.iter_rows()
            for cell in row if cell.value is not None}


def _same(a, b):
    if isinstance(a, float) and isinstance(b, float) and math.isnan(a) and math.isnan(b):
        return True
    return a == b and type(a) is type(b) or (isinstance(a, (int, float)) and isinstance(b, (int, float))
                                             and not isinstance(a, bool) and a == b)


@FUZZ
@given(wb=workbooks())
def test_random_workbooks_round_trip(tmp_path_factory, wb):
    tmp = tmp_path_factory.mktemp("fuzz")
    source = tmp / "source.xlsx"
    try:
        with carriage_returns_kept():  # (openpyxl alone writes them as line feeds)
            wb.save(source)
    except IllegalCharacterError:
        assume(False)
    with kept_when_failing(source, "random"):
        _check_round_trip(source, tmp)


def _check_round_trip(source, tmp):
    model = export_model(source)
    assert roundtrip_diff(model) == []
    # Through the directory, as `export` and `import` do.
    export_xlsx(source, tmp / "out")
    assert diff_models(model, load_model(tmp / "out")) == []
    import_dir(tmp / "out", tmp / "again.xlsx")
    before, after = _values(source), _values(tmp / "again.xlsx")
    assert before.keys() == after.keys()
    for key, value in before.items():
        assert _same(value, after[key]), (key, value, after[key])
    # No XML element or attribute vanishes (what neither openpyxl nor
    # xlsx2txt reads back).
    original, copy = _collect(source), _collect(tmp / "again.xlsx")
    assert sorted((part, path) for part, paths in original.items() for path in paths
                  if not copy.get(part, {}).get(path)
                  and not any(re.fullmatch(p, part) and re.fullmatch(x, path) for p, x in ALLOWED + UNUSED)) == []
    # Links and pictures are still those of the same cells and shapes.
    assert links(read(source)) == links(read(tmp / "again.xlsx"))


# ---------------------------------------------------------------------------
# Mutations of the example workbooks
# ---------------------------------------------------------------------------

EXAMPLE_FILES = sorted((Path(__file__).resolve().parent.parent / "examples").glob("*.xls[xm]"))
_ATTR = re.compile(rb'(\s[\w:.-]+=")([^"]*)(")')
_JUNK = [b"", b"0", b"-1", b"1e309", b"x", b"999999999999", b"A0", b"ZZZZ1", b"&amp;", b"\xc3\xa9",
         b"true", b"none", b"NaN", b"#REF!", b"1:1", b"''"]


def _mutate(content: bytes, rnd: random.Random) -> tuple[bytes, str]:
    """One random change to one XML part of a package, and what kind it is."""
    with zipfile.ZipFile(io.BytesIO(content)) as archive:
        parts = {info.filename: archive.read(info.filename) for info in archive.infolist()}
    xml_parts = sorted(name for name in parts if name.endswith((".xml", ".rels", ".vml")))
    name = rnd.choice(xml_parts)
    data = parts[name]
    kind = rnd.choice(["value", "value", "value", "drop attribute", "drop element", "duplicate element",
                       "drop part", "truncate"])
    attributes = list(_ATTR.finditer(data))
    if kind == "value" and attributes:
        match = rnd.choice(attributes)
        data = data[:match.start(2)] + rnd.choice(_JUNK) + data[match.end(2):]
    elif kind == "drop attribute" and attributes:
        match = rnd.choice(attributes)
        data = data[:match.start()] + data[match.end():]
    elif kind in ("drop element", "duplicate element"):
        elements = list(re.finditer(rb"<([\w:]+)\b[^<>]*/>", data))
        if elements:
            match = rnd.choice(elements)
            replacement = b"" if kind == "drop element" else match.group(0) * 2
            data = data[:match.start()] + replacement + data[match.end():]
    elif kind == "drop part" and name not in ("[Content_Types].xml",):
        del parts[name]
        data = None
    elif kind == "truncate" and len(data) > 10:
        data = data[:rnd.randrange(len(data))]
    if data is not None:
        parts[name] = data
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        for part, part_data in parts.items():
            archive.writestr(part, part_data)
    return buffer.getvalue(), kind


# Errors xlsx2txt's own code may raise for a broken file; anything else
# raised there (AttributeError, TypeError, IndexError...) is a bug.
OWN_ERRORS = (ValueError, KeyError, ElementTree.ParseError, expat.ExpatError, zipfile.BadZipFile, OSError)
_PACKAGE = str(Path(__file__).resolve().parent.parent / "xlsx2txt")


def _raised_by_xlsx2txt(error: BaseException) -> bool:
    frames = traceback.extract_tb(error.__traceback__)
    return bool(frames) and frames[-1].filename.startswith(_PACKAGE)


def _data(model):
    """What a workbook is about: the cells with their formats, tables, rules
    and names. Which parts of a broken drawing or of a sheet of no known type
    can be kept may differ from one export to the next."""
    keys = ("name", "cells", "dimensions", "mergedCells", "tables", "dxfs", "conditionalFormatting", "dataValidations",
            "autoFilter", "definedNames", "state", "protection")
    return {"manifest": model["manifest"], "styles": model["styles"],
            "workbook": {key: model["workbook"][key] for key in ("sheets", "definedNames", "epoch", "protection")
                         if key in model["workbook"]},
            "sheets": [{key: sheet[key] for key in keys if key in sheet} for sheet in model["sheets"]]}


@FUZZ
@given(seed=st.integers(0, 2 ** 32 - 1), example=st.sampled_from(EXAMPLE_FILES))
def test_broken_examples_export_or_fail_cleanly(tmp_path_factory, seed, example):
    """A broken file either fails to export (openpyxl or the XML parser
    refuses it, or xlsx2txt reports it), or exports to a model that imports
    again: what export writes, import must read (or reject with a
    ValueError, which the CLI reports). The restored file has the same data, and
    no fault the broken one did not have."""
    tmp = tmp_path_factory.mktemp("mutant")
    path = tmp / example.name
    content, kind = _mutate(example.read_bytes(), random.Random(seed))
    path.write_bytes(content)
    with warnings.catch_warnings(), kept_when_failing(path, "broken"):
        warnings.simplefilter("ignore")
        try:
            model = export_model(path)
        except Exception as error:  # noqa: BLE001 - which errors are fine is decided below
            if _raised_by_xlsx2txt(error) and not isinstance(error, OWN_ERRORS):
                raise
            return
        again = tmp / f"again{example.suffix}"
        try:
            import_model(model, again)
        except ValueError as error:  # the CLI reports it, but it must not hide an error of xlsx2txt itself
            cause = error.__cause__
            if cause is not None and _raised_by_xlsx2txt(cause) and not isinstance(cause, OWN_ERRORS):
                raise
            return
        before = faults(read(path))
        assert faults(read(again)) <= before
        repeated = export_model(again)
        # Not for two of what there can be one of (which one is read may differ), nor for XML that is none.
        if kind != "duplicate element" and not any(fault == "not well-formed" for fault, *_ in before):
            assert diff_models(_data(model), _data(repeated), ignore_cached=True) == []
