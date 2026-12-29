"""Generate the example workbooks and their xlsx2txt exports.

Run from the repository root:

    python examples/generate.py

Every example is built with openpyxl and saved with fixed document dates, so
running the script again produces the same content.
"""

import datetime
import io
import re
import struct
import sys
import zipfile
from copy import copy
from pathlib import Path

import xlsx2txt  # noqa: F401  (first: it loads openpyxl without lxml and applies its fixes)
from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart import (
    AreaChart,
    BarChart,
    DoughnutChart,
    LineChart,
    PieChart,
    Reference,
    ScatterChart,
    Series,
)
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chartsheet.properties import ChartsheetProperties
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import (
    AbsoluteAnchor,
    AnchorClientData,
    AnchorMarker,
    OneCellAnchor,
    TwoCellAnchor,
)
from openpyxl.drawing.xdr import XDRPoint2D, XDRPositiveSize2D
from openpyxl.formatting.formatting import ConditionalFormatting
from openpyxl.formatting.rule import (
    CellIsRule,
    ColorScaleRule,
    DataBarRule,
    FormulaRule,
    IconSetRule,
    Rule,
)
from openpyxl.packaging.custom import (
    BoolProperty,
    DateTimeProperty,
    FloatProperty,
    IntProperty,
    StringProperty,
)
from openpyxl.styles import (
    Alignment,
    Border,
    Color,
    Font,
    GradientFill,
    NamedStyle,
    PatternFill,
    Protection,
    Side,
)
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat
from openpyxl.styles.table import TableStyle, TableStyleElement, TableStyleList
from openpyxl.utils.indexed_list import IndexedList
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.workbook.properties import WorkbookProperties
from openpyxl.workbook.protection import WorkbookProtection
from openpyxl.workbook.views import BookView
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.filters import ColorFilter, FilterColumn, Filters, SortCondition, SortState
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.page import PageMargins, PrintPageSetup
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo
from openpyxl.worksheet.views import Pane, Selection, SheetView

from xlsx2txt.links import StoredLink
from xlsx2txt.pivots import PivotBuilder

EXAMPLES_DIR = Path(__file__).resolve().parent
FIXED_DATE = datetime.datetime(2026, 1, 1, 12, 0, 0)

PRODUCTS = [
    ("Widget", "Hardware", 120, 9.99, datetime.date(2026, 1, 5), True),
    ("Gadget", "Hardware", 45, 24.50, datetime.date(2026, 1, 12), True),
    ("Gizmo", "Hardware", 80, 14.25, datetime.date(2026, 2, 3), False),
    ("Support plan", "Services", 12, 199.00, datetime.date(2026, 2, 20), True),
    ("Training", "Services", 5, 450.00, datetime.date(2026, 3, 9), False),
    ("Консультація", "Послуги", 3, 1200.00, datetime.date(2026, 3, 30), True),
]
HEADER_FONT = Font(bold=True, color="FFFFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="FF305496")


def _new_workbook(title: str) -> Workbook:
    wb = Workbook()
    wb.properties.title = title
    wb.properties.creator = "xlsx2txt examples"
    wb.properties.created = FIXED_DATE
    return wb


def _header(ws, values) -> None:
    ws.append(values)
    for cell in ws[ws.max_row]:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")


def _devmode(printer: str, landscape: bool = False) -> bytes:
    """Printer settings as Windows stores them (a DEVMODEW structure): the
    printer name, A4 paper and the orientation; the rest left at defaults."""
    fields = 0x1 | 0x2  # DM_ORIENTATION | DM_PAPERSIZE
    head = struct.pack("<64sHHHHI", printer.encode("utf-16-le"), 0x0401, 0, 220, 0, fields)
    return (head + struct.pack("<hh", 2 if landscape else 1, 9)).ljust(220, b"\0")


def _png(color, size) -> bytes:
    from PIL import Image as PILImage

    buffer = io.BytesIO()
    PILImage.new("RGB", size, color).save(buffer, format="PNG")
    return buffer.getvalue()


# ---------------------------------------------------------------------------
# Examples
# ---------------------------------------------------------------------------

def basic_data() -> Workbook:
    """Values of every type on a larger sheet: numbers of all sizes, dates,
    times, durations, booleans, errors, text in several scripts; column
    widths, hidden and grouped rows (summary row above the group) and columns,
    frozen panes scrolled down, a filter."""
    wb = _new_workbook("Basic data")
    ws = wb.active
    ws.title = "Sales"
    _header(ws, ["Product", "Category", "Quantity", "Price", "Date", "In stock", "Code", "Note"])
    regions = ["North", "South", "East", "West"]
    for index in range(40):
        name, category, quantity, price, date, in_stock = PRODUCTS[index % len(PRODUCTS)]
        ws.append([
            f"{name} {index + 1:02d}", category, quantity * (index % 7 + 1), round(price * (1 + index / 50), 2),
            date + datetime.timedelta(days=index * 3), in_stock if index % 5 else not in_stock,
            f"{index * 37 % 1000:05d}",  # leading zeros: kept as text
            f"{regions[index % 4]} region" if index % 3 else None,
        ])
    for row in ws.iter_rows(min_row=2, min_col=4, max_col=4):
        row[0].number_format = "#,##0.00"
    for row in ws.iter_rows(min_row=2, min_col=5, max_col=5):
        row[0].number_format = "yyyy-mm-dd"
    for column, width in zip("ABCDEFGH", (18, 12, 10, 10, 12, 10, 8, 16)):
        ws.column_dimensions[column].width = width
    ws.column_dimensions["G"].hidden = True
    # Rows 12-21 grouped (collapsible), row 25 hidden.
    for row in range(12, 22):
        ws.row_dimensions[row].outline_level = 1
    ws.sheet_properties.outlinePr.summaryBelow = False  # the summary row is above the group
    ws.row_dimensions[25].hidden = True
    ws.freeze_panes = "B2"
    # Scrolled down to row 12 under the frozen header; cell C14 is selected.
    ws.sheet_view.pane.topLeftCell = "B12"
    ws.sheet_view.selection[-1].activeCell = ws.sheet_view.selection[-1].sqref = "C14"
    # A filter with criteria (two categories, a colour filter on the code)
    # and a sort by price, descending; the matching rows are hidden as Excel does.
    ws.auto_filter.ref = f"A1:H{ws.max_row}"
    ws.auto_filter.filterColumn.append(FilterColumn(colId=1, filters=Filters(filter=["Hardware", "Services"])))
    marked = wb._differential_styles.add(DifferentialStyle(fill=PatternFill("solid", bgColor="FFFFEB9C")))
    ws.auto_filter.filterColumn.append(FilterColumn(colId=6, colorFilter=ColorFilter(dxfId=marked)))
    ws.auto_filter.sortState = SortState(ref=f"A2:H{ws.max_row}", sortCondition=[
        SortCondition(ref=f"D2:D{ws.max_row}", descending=True)])
    for row in range(2, ws.max_row + 1):
        if ws.cell(row, 2).value not in ("Hardware", "Services"):
            ws.row_dimensions[row].hidden = True
    ws.column_dimensions["I"].hidden = True
    ws.column_dimensions["I"].zero_width = True  # written by xlsx2txt.openpyxl_fixes
    ws.column_dimensions["I"].width = 0  # hidden by dragging it to zero width

    values = wb.create_sheet("Values")
    _header(values, ["Kind", "Value", "Format"])
    samples = [
        ("Integer", 42, None), ("Negative", -1234567, "#,##0;[Red]-#,##0"), ("Large", 123456789012345, "0"),
        ("Small", 0.000001234, "0.00E+00"), ("Fraction", 0.75, "# ?/?"), ("Percent", 0.1234, "0.00%"),
        ("Currency", 1999.5, '#,##0.00 "₴"'), ("Accounting", -45.1, '_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-'),
        ("Date", datetime.date(2026, 2, 28), "dd.mm.yyyy"),
        ("Date and time", datetime.datetime(2026, 3, 1, 14, 30, 15), "yyyy-mm-dd hh:mm:ss"),
        ("Time", datetime.time(8, 45), "hh:mm"), ("Duration", datetime.timedelta(hours=26, minutes=5), "[h]:mm"),
        ("True", True, None), ("False", False, None), ("Error", "#N/A", None),
        ("Text as number", "00123", "@"), ("Multi-line", "First line\nSecond line", None),
        ("Українська", "Привіт, світе", None), ("日本語", "こんにちは", None), ("Emoji", "Ready ✅ 🚀", None),
        ("Long text", "Lorem ipsum dolor sit amet, " * 8, None),
    ]
    for kind, value, number_format in samples:
        values.append([kind, value, number_format or "General"])
        cell = values.cell(values.max_row, 2)
        if number_format:
            cell.number_format = number_format
        if kind == "Error":
            cell.data_type = "e"
        if kind == "Multi-line":
            cell.alignment = Alignment(wrap_text=True)
    values.column_dimensions["A"].width = 16
    values.column_dimensions["B"].width = 30
    values.column_dimensions["C"].width = 30
    return wb


def styles() -> tuple[Workbook, dict]:
    """Fonts, fills (solid, pattern, gradient), borders of every style,
    alignment, protection, number formats, a named style and a changed
    built-in one, merged cells, conditional formatting (one rule switching
    bold and the fill off, a format left over from a deleted rule), data validation of
    many kinds, checkboxes in cells, a color palette of its own and recent
    colors, text typed after an apostrophe."""
    from xlsx2txt.openpyxl_fixes import ExtStyleArray

    wb = _new_workbook("Styles")
    ws = wb.active
    ws.title = "Styles"

    ws.merge_cells("A1:E1")
    ws["A1"] = "Quarterly report"
    ws["A1"].font = Font(name="Arial", size=16, bold=True, color="FF1F4E79")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    thin = Side(style="thin", color="FF999999")
    _header(ws, ["Quarter", "Revenue", "Costs", "Margin", "Status"])
    rows = [("Q1", 125000, 98000), ("Q2", 142000, 101000), ("Q3", 98000, 105000), ("Q4", 171000, 120000)]
    for quarter, revenue, costs in rows:
        ws.append([quarter, revenue, costs, (revenue - costs) / revenue, "open"])
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=5):
        for cell in row:
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        row[1].number_format = '#,##0 "UAH"'
        row[2].number_format = '#,##0 "UAH"'
        row[3].number_format = "0.0%"

    ws["A8"] = "Wrapped text that does not fit into one line of the cell"
    ws["A8"].alignment = Alignment(wrap_text=True, vertical="top")
    ws["B8"] = "Rotated"
    ws["B8"].alignment = Alignment(text_rotation=45)
    ws["C8"] = "Italic strike"
    ws["C8"].font = Font(italic=True, strike=True)
    ws["D8"] = "Theme color"
    ws["D8"].fill = PatternFill("solid", fgColor="FFFFF2CC")

    # A gallery of fonts, fills, borders and alignment.
    gallery = [
        ("Double underline", Font(underline="double"), None, None, None),
        ("Subscript", Font(vertAlign="subscript"), None, None, None),
        ("Theme color + tint", Font(color=Color(theme=4, tint=-0.25), bold=True), None, None, None),
        ("Outline, shadow", Font(outline=True, shadow=True, size=12), None, None, None),
        ("Pattern fill", None, PatternFill("darkGrid", fgColor="FF9BC2E6", bgColor="FFFFFFFF"), None, None),
        ("Gradient fill", None, GradientFill(stop=("FFFFFFFF", "FF4472C4"), degree=90), None, None),
        ("Path gradient", None, GradientFill(type="path", left=0.5, right=0.5, top=0.5, bottom=0.5,
                                             stop=("FFFFFFFF", "FFED7D31")), None, None),
        ("Double/thick borders", None, None, Border(left=Side("double"), right=Side("thick", color="FFC00000"),
                                                    top=Side("dashDot"), bottom=Side("mediumDashed")), None),
        ("Diagonal border", None, None, Border(diagonal=Side("thin"), diagonalUp=True, diagonalDown=True), None),
        ("Indented, shrink to fit", None, None, None, Alignment(indent=2, shrink_to_fit=True)),
        ("Justified, bottom", None, None, None, Alignment(horizontal="justify", vertical="bottom")),
        ("Vertical text", None, None, None, Alignment(text_rotation=255)),
    ]
    for offset, (text, font, fill, border, alignment) in enumerate(gallery):
        cell = ws.cell(10 + offset, 1, text)
        for attr, value in (("font", font), ("fill", fill), ("border", border), ("alignment", alignment)):
            if value is not None:
                setattr(cell, attr, value)

    formats = [
        ("Date", datetime.date(2026, 4, 1), "d mmmm yyyy"), ("Scientific", 6.02214076e23, "0.000E+00"),
        ("Fraction", 1.375, "# ??/??"), ("Text", 12345, "@"), ("Thousands", 1234567.891, "#,##0.0,\" K\""),
        ("Colored sign", -12.5, "[Green]0.0;[Red]-0.0;[Blue]0"), ("Leading zeros", 42, "000000"),
    ]
    for offset, (label, value, number_format) in enumerate(formats):
        ws.cell(10 + offset, 3, label)
        cell = ws.cell(10 + offset, 4, value)
        cell.number_format = number_format

    # Cells that stay editable on a protected sheet, and a hidden formula.
    ws["F3"] = "Editable"
    ws["F3"].protection = Protection(locked=False)
    ws["F4"] = "=B3-C3"
    ws["F4"].protection = Protection(hidden=True)

    highlight = NamedStyle(name="Highlight", font=Font(bold=True, color="FF7030A0"),
                           fill=PatternFill("solid", fgColor="FFE4DFEC"), border=Border(bottom=thin))
    wb.add_named_style(highlight)
    ws["F6"] = "Named style"
    ws["F6"].style = "Highlight"
    # A column with the style: new cells in it get it (openpyxl has no .style for columns).
    ws.column_dimensions["K"]._style = copy(highlight.as_tuple())
    # A built-in style changed (Home > Cell Styles > Modify): Heading 1 in green.
    heading = NamedStyle(name="Heading 1", builtinId=16, font=Font(bold=True, size=15, color="FF00B050"),
                         border=Border(bottom=Side(style="thick", color="FF00B050")))
    heading.customBuiltin = True  # written by xlsx2txt.openpyxl_fixes
    wb.add_named_style(heading)
    ws["F7"] = "Changed built-in style"
    ws["F7"].style = "Heading 1"
    # The style outline rows take (Data > Group > Settings > Automatic styles):
    # one built-in style for each level.
    level = NamedStyle(name="RowLevel_1", builtinId=1, font=Font(bold=True))
    level.iLevel = 0
    wb.add_named_style(level)
    # Typed as '00123: text that looks like a number, with the apostrophe kept.
    ws["F8"] = "00123"
    ws["F8"].quotePrefix = True

    ws.conditional_formatting.add("D3:D6", CellIsRule(operator="lessThan", formula=["0"],
                                                       font=Font(color="FF9C0006"),
                                                       fill=PatternFill("solid", bgColor="FFFFC7CE")))
    ws.conditional_formatting.add("B3:B6", DataBarRule(start_type="min", end_type="max", color="FF638EC6"))
    ws.conditional_formatting.add("C3:C6", ColorScaleRule(start_type="min", start_color="FF63BE7B",
                                                          mid_type="percentile", mid_value=50, mid_color="FFFFEB84",
                                                          end_type="max", end_color="FFF8696B"))
    ws.conditional_formatting.add("B3:C6", IconSetRule("3Arrows", "percent", [0, 33, 67]))
    ws.conditional_formatting.add("A3:A6", FormulaRule(formula=['$D3<0.1'], font=Font(bold=True, color="FFC00000")))
    ws.conditional_formatting.add("B3:B6", Rule(type="top10", rank=1, dxf=DifferentialStyle(
        fill=PatternFill("solid", bgColor="FFC6EFCE"))))
    ws.conditional_formatting.add("E3:E6", Rule(type="duplicateValues", dxf=DifferentialStyle(
        font=Font(italic=True))))
    # A rule that switches formatting off: not bold, no fill (openpyxl cannot write "off").
    from xlsx2txt.styles import dxf_from_json
    plain = dxf_from_json({"xml": '<dxf xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><font>'
                                  '<b val="0"/><i val="0"/></font><fill><patternFill patternType="none"/></fill></dxf>'})
    ws.conditional_formatting.add("F6:F7", Rule(type="expression", formula=['F6="plain"'], dxf=plain))
    # A format left over from a deleted rule: nothing refers to it, Excel keeps it.
    wb._differential_styles.add(DifferentialStyle(font=Font(color="FF7030A0", u="double")))

    status = DataValidation(type="list", formula1='"open,closed,archived"', allow_blank=False,
                            showErrorMessage=True, error="Choose a status from the list")
    status.add("E3:E6")
    ws.add_data_validation(status)
    whole = DataValidation(type="whole", operator="between", formula1="0", formula2="1000000",
                           showInputMessage=True, promptTitle="Revenue", prompt="Whole number up to 1 000 000")
    whole.add("B3:C6")
    ws.add_data_validation(whole)
    date = DataValidation(type="date", operator="greaterThan", formula1="DATE(2026,1,1)")
    date.add("D10")
    ws.add_data_validation(date)
    # Over ranges in the order Excel keeps them (as they were selected), not sorted.
    length = DataValidation(type="textLength", operator="lessThanOrEqual", formula1="20", errorStyle="warning",
                            sqref="F3 C10 A10")
    ws.add_data_validation(length)
    custom = DataValidation(type="custom", formula1="=MOD(F5,5)=0", error="Multiples of 5 only",
                            showErrorMessage=True)
    custom.add("F5")
    ws.add_data_validation(custom)
    # A list with commas in its items, as Excel 2010+ stores it next to one
    # for older versions (written by xlsx2txt.openpyxl_fixes).
    sizes = DataValidation(type="list", formula1='"small,2,5 cm,large"')
    sizes.item_list = 'small,"2,5 cm",large'
    sizes.add("F9")
    ws.add_data_validation(sizes)
    # Where the input messages appear, once someone has moved them.
    ws.data_validations.xWindow, ws.data_validations.yWindow = 640, 240

    ws["G2"] = "Done"
    ws["G2"].font = Font(bold=True)
    for row, done in zip(range(3, 7), (True, True, False, False)):
        cell = ws.cell(row, 7, done)
        cell.protection = Protection(locked=False)  # can be ticked on the protected sheet
        cell._style = ExtStyleArray(cell._style, CHECKBOX_FORMAT)  # openpyxl has no checkboxes

    # A palette of its own: color 18 (dark blue in Excel's palette) is the
    # brand's teal, used by an indexed font color; and the colors used last.
    from openpyxl.styles.colors import COLOR_INDEX
    wb._colors = list(COLOR_INDEX[:64])
    wb._colors[18] = "00008C8C"
    ws["A23"] = "Brand color (palette entry 18)"
    ws["A23"].font = Font(bold=True, color=Color(indexed=18))
    wb.recent_colors = [Color(rgb="FF008C8C"), Color(rgb="FFF4B183")]  # written by xlsx2txt.openpyxl_fixes

    for column, width in zip("ABCDEFG", (24, 16, 16, 14, 12, 14, 8)):
        ws.column_dimensions[column].width = width
    # A formatted column at Excel's own width, with a cell and a row of the
    # default format over it; a row at the height Excel gave it (not set by
    # hand), below a thick border.
    column = ws.column_dimensions["H"]
    column.fill = PatternFill("solid", fgColor="FFF2F2F2")
    column.width = column.auto_width = 9.140625  # (auto_...: see xlsx2txt.openpyxl_fixes)
    ws["H24"]
    ws.default_format_cells = {(24, 8)}
    row = ws.row_dimensions[24]
    row.height = row.auto_height = 15.75
    row.thickBot = True
    ws.row_dimensions[25].default_format = True
    # A style that says nothing of the number format ("Style includes").
    wb._named_styles["Highlight"].excludes = ["numFmt", "protection"]
    ws.protection.sheet = True
    ws.protection.formatCells = False  # formatting stays allowed
    return wb, {"kept_parts": CHECKBOX_PARTS, "part_files": CHECKBOX_FILES}


# The box of a comment (its VML shape, see xlsx2txt.comments): always shown,
# with a green fill, to the right of its cell.
NOTE_BOX = (
    '<v:shape type="#_x0000_t202" style="position:absolute;margin-left:261pt;margin-top:1.5pt;width:180pt;'
    'height:66pt;z-index:1;visibility:visible" fillcolor="#e2efda" o:insetmode="auto" '
    'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
    'xmlns:x="urn:schemas-microsoft-com:office:excel"><v:fill color2="#e2efda"/>'
    '<v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>'
    '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>'
    '<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>'
    '<x:Anchor>4, 15, 0, 2, 7, 15, 4, 8</x:Anchor><x:AutoFill>False</x:AutoFill>'
    '<x:Row>0</x:Row><x:Column>3</x:Column><x:Visible/></x:ClientData></v:shape>'
)


TABLE_ALT_TEXT = (
    '<extLst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><ext '
    'uri="{504A1905-F514-4f6f-8877-14C23A59335A}" '
    'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:table altText="Orders" '
    'altTextSummary="One row per order: product, quantity, price, total and category"/></ext></extLst>'
)


def formulas() -> tuple[Workbook, dict]:
    """Formulas of many kinds: arithmetic, lookups, conditional sums, text and
    date functions, cross-sheet and 3D references, an array formula, named
    ranges and constants (workbook and sheet scope), tables with totals and
    structured references (one with alternative text), a custom table style, a
    hidden sheet, comments (one formatted and always shown in a green box) and
    hyperlinks; calculated with the precision as displayed, on one thread."""
    wb = _new_workbook("Formulas")
    wb.calculation.fullPrecision = False  # File → Options → Formulas: "Set precision as displayed"
    wb.calculation.concurrentCalc = False  # multi-threaded calculation off
    ws = wb.active
    ws.title = "Orders"
    _header(ws, ["Product", "Quantity", "Price", "Total", "Category"])
    for index, (name, category, quantity, price, _, _) in enumerate(PRODUCTS, start=2):
        ws.append([name, quantity, price, f"=B{index}*C{index}", category])
    last = ws.max_row
    ws[f"A{last + 1}"] = "Sum"
    ws[f"D{last + 1}"] = f"=SUM(D2:D{last})"
    ws[f"A{last + 2}"] = "Average price"
    ws[f"D{last + 2}"] = f"=AVERAGE(C2:C{last})"
    ws[f"A{last + 3}"] = "With VAT"
    ws[f"D{last + 3}"] = f"=D{last + 1}*(1+VAT)"
    ws[f"A{last + 4}"] = "Hardware total"
    ws[f"D{last + 4}"] = f'=SUMIFS(D2:D{last},E2:E{last},"Hardware")'
    ws[f"A{last + 5}"] = "Orders over 1000"
    ws[f"D{last + 5}"] = f'=COUNTIF(D2:D{last},">1000")'
    ws["G1"] = "Doubled"
    ws["G2"] = ArrayFormula(f"G2:G{last}", f"=B2:B{last}*2")

    table = Table(displayName="OrderList", ref=f"A1:E{last}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    # Table formatting of its own (differential formats): a header font and a
    # number format for the Total column.
    table.headerRowDxfId = wb._differential_styles.add(DifferentialStyle(font=Font(b=True, color="FFFFFFFF")))
    table._initialise_columns()
    for column, cell in zip(table.tableColumns, ws[1]):
        column.name = cell.value  # column names must match the header cells
        if column.name == "Total":
            column.dataDxfId = wb._differential_styles.add(DifferentialStyle(
                numFmt=NumberFormat(numFmtId=164, formatCode="#,##0.00 [$UAH]")))
    ws.add_table(table)

    ws["A1"].comment = Comment("Product names come from the catalog", "Analyst")
    ws["D1"].comment = Comment("Finance:\nTotal = Quantity × Price\nVAT is added in the summary", "Finance", 120, 240)
    # Formatted as Excel writes a comment: the author's name in bold first.
    import xlsx2txt.openpyxl_fixes  # noqa: F401  (writes comment.rich)
    font = {"rFont": "Tahoma", "sz": 9, "color": Color(indexed=81)}
    ws["D1"].comment.rich = CellRichText(TextBlock(InlineFont(b=True, **font), "Finance:"),
                                         TextBlock(InlineFont(**font), "\nTotal = Quantity × Price\n"),
                                         TextBlock(InlineFont(i=True, **font), "VAT is added in the summary"))
    ws["D1"].comment.shape = NOTE_BOX  # always shown, green, 180 × 66 pt
    ws[f"A{last + 7}"] = "Documentation"
    ws[f"A{last + 7}"].hyperlink = "https://github.com/click0/xlsx2txt"
    ws[f"A{last + 7}"].style = "Hyperlink"
    ws[f"A{last + 8}"] = "Go to the summary"
    ws[f"A{last + 8}"].hyperlink = Hyperlink(ref=f"A{last + 8}", location="Summary!A1", tooltip="Summary sheet")
    ws[f"A{last + 8}"].style = "Hyperlink"

    lookup = wb.create_sheet("Lookup")
    _header(lookup, ["Product", "Found price", "Row", "Label", "Due"])
    for row, (name, *_rest) in enumerate(PRODUCTS[:4], start=2):
        lookup.append([
            name,
            f"=VLOOKUP(A{row},Orders!$A$2:$C${last},3,FALSE)",
            f"=MATCH(A{row},Orders!$A$2:$A${last},0)",
            f'=UPPER(LEFT(A{row},3))&"-"&TEXT(B{row},"0.00")',
            f"=EDATE(DATE(2026,1,31),ROW()-1)",
        ])
    lookup["A7"] = "Safe division"
    lookup["B7"] = '=IFERROR(1/0,"n/a")'
    lookup["A8"] = "Index/match"
    lookup["B8"] = f'=INDEX(Orders!$D$2:$D${last},MATCH("Gadget",Orders!$A$2:$A${last},0))'
    lookup["A9"] = "Discount (sheet name)"
    lookup["B9"] = "=Discount"
    lookup.defined_names["Discount"] = DefinedName("Discount", attr_text="0.05")

    # Three months with the same layout for a 3D reference.
    for month, amount in (("Jan", 100), ("Feb", 150), ("Mar", 125)):
        sheet = wb.create_sheet(month)
        sheet["A1"], sheet["B1"] = "Amount", amount
    budget = wb.create_sheet("Budget")
    budget["A1"] = "Quarter"
    budget["B1"] = "=SUM(Jan:Mar!B1)"
    _header_row = ["Item", "Plan", "Actual", "Delta"]
    for column, value in enumerate(_header_row, start=1):
        budget.cell(3, column, value)
    for row, (item, plan, actual) in enumerate([("Rent", 1000, 1000), ("Staff", 5000, 5200),
                                                 ("Travel", 800, 650)], start=4):
        budget.cell(row, 1, item)
        budget.cell(row, 2, plan)
        budget.cell(row, 3, actual)
        budget.cell(row, 4, f"=BudgetTable[[#This Row],[Actual]]-BudgetTable[[#This Row],[Plan]]")
    budget["A7"] = "Total"
    budget["B7"] = "=SUBTOTAL(109,BudgetTable[Plan])"
    budget["C7"] = "=SUBTOTAL(109,BudgetTable[Actual])"
    budget["D7"] = "=SUBTOTAL(109,BudgetTable[Delta])"
    totals = Table(displayName="BudgetTable", ref="A3:D7", totalsRowCount=1)
    totals.tableStyleInfo = TableStyleInfo(name="Budget", showRowStripes=True)
    totals._initialise_columns()
    for column, name, function in zip(totals.tableColumns, _header_row, (None, "sum", "sum", "sum")):
        column.name = name  # column names must match the header cells
        if function:
            column.totalsRowFunction = function
        else:
            column.totalsRowLabel = "Total"
    budget.add_table(totals)
    # A custom table style (Home → Format as Table → New Table Style) and
    # Excel's default for new tables.
    line = Side(style="thin", color="FF305496")

    def element(kind, dxf, size=None):
        return TableStyleElement(type=kind, size=size, dxfId=wb._differential_styles.add(dxf))

    budget_style = [
        element("wholeTable", DifferentialStyle(border=Border(top=line, bottom=line))),
        element("headerRow", DifferentialStyle(font=Font(bold=True, color="FFFFFFFF"),
                                               fill=PatternFill("solid", bgColor="FF305496"))),
        element("totalRow", DifferentialStyle(font=Font(bold=True), border=Border(top=Side(style="double")))),
        element("firstRowStripe", DifferentialStyle(fill=PatternFill("solid", bgColor="FFDDEBF7")), size=1),
    ]
    wb._table_styles = TableStyleList(defaultTableStyle="TableStyleMedium2", tableStyle=[
        TableStyle(name="Budget", pivot=False, count=len(budget_style), tableStyleElement=budget_style)])

    settings = wb.create_sheet("Settings")
    settings["A1"] = "VAT"
    settings["B1"] = 0.2
    settings.sheet_state = "hidden"
    wb.defined_names["VAT"] = DefinedName("VAT", attr_text="Settings!$B$1")
    wb.defined_names["OrderProducts"] = DefinedName("OrderProducts", attr_text=f"Orders!$A$2:$A${last}")

    summary = wb.create_sheet("Summary")
    summary["A1"] = "Orders total"
    summary["B1"] = f"=Orders!D{last + 1}"
    summary["A2"] = "Largest order"
    summary["B2"] = f"=MAX(Orders!D2:D{last})"
    summary["A3"] = "Products"
    summary["B3"] = "=COUNTA(OrderProducts)"
    summary["A4"] = "Table total"
    summary["B4"] = "=SUM(OrderList[Total])"
    summary["A5"] = "Quarter budget"
    summary["B5"] = "=Budget!B1"
    # Table Design > Alt Text (openpyxl has no model for it): added to the saved file.
    return wb, {"table_extensions": {"OrderList": TABLE_ALT_TEXT}}


_CDR = "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing"
CHART_SHAPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    f'<cdr:relSizeAnchor xmlns:cdr="{_CDR}"><cdr:from><cdr:x>0.02</cdr:x><cdr:y>0.02</cdr:y></cdr:from><cdr:to>'
    '<cdr:x>0.08</cdr:x><cdr:y>0.12</cdr:y></cdr:to><cdr:pic><cdr:nvPicPr><cdr:cNvPr id="2" name="Logo 1">'
    '<a:hlinkClick r:id="rId2"/></cdr:cNvPr><cdr:cNvPicPr/></cdr:nvPicPr><cdr:blipFill><a:blip r:embed="rId1"/>'
    '<a:stretch><a:fillRect/></a:stretch></cdr:blipFill><cdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    '</cdr:spPr></cdr:pic></cdr:relSizeAnchor></c:userShapes>')


def _chart_theme() -> str:
    """A theme override (xl/theme/themeOverrideN.xml): the chart draws with
    its own colors, here the workbook theme with green and orange accents."""
    from openpyxl.writer.theme import theme_xml

    schemes = re.search(r"<a:clrScheme.*</a:fmtScheme>", theme_xml, re.S).group(0)
    schemes = schemes.replace('name="Office"', 'name="Chart"', 1)
    schemes = schemes.replace('"4F81BD"', '"2E7D32"', 1).replace('"C0504D"', '"EF6C00"', 1)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<a:themeOverride xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            + schemes + "</a:themeOverride>")


# The default chart colors Excel stores next to a chart (xl/charts/colorsN.xml).
CHART_COLORS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" meth="cycle" id="10">'
    + "".join(f'<a:schemeClr val="accent{i}"/>' for i in range(1, 7))
    + "<cs:variation/>"
    + "".join(f"<cs:variation>{v}</cs:variation>" for v in (
        '<a:lumMod val="60000"/>', '<a:lumMod val="80000"/><a:lumOff val="20000"/>', '<a:lumMod val="80000"/>',
        '<a:lumMod val="60000"/><a:lumOff val="40000"/>', '<a:lumMod val="50000"/>',
        '<a:lumMod val="70000"/><a:lumOff val="30000"/>', '<a:lumMod val="70000"/>',
        '<a:lumMod val="50000"/><a:lumOff val="50000"/>'))
    + "</cs:colorStyle>"
)
# What Excel adds to a chart and openpyxl does not read: the Excel 2010 chart
# style and "show #N/A as an empty cell" (Excel 2016).
CHART_STYLE_2010 = (
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
    '<mc:Choice Requires="c14" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart">'
    '<c14:style val="102"/></mc:Choice><mc:Fallback><style val="2"/></mc:Fallback></mc:AlternateContent>'
)
CHART_EXT_2016 = (
    '<extLst><ext uri="{56B9EC1D-385E-4148-901F-78D8002777C0}" '
    'xmlns:c16r3="http://schemas.microsoft.com/office/drawing/2017/03/chart">'
    '<c16r3:dataDisplayOptions16><c16r3:dispNaAsBlank val="1"/></c16r3:dataDisplayOptions16></ext></extLst>'
)


# Pictures placed in cells (Excel 365, Insert > Pictures > Place in Cell), as
# Excel stores them: the cell is an error value pointing (vm) at value
# metadata, which points at a rich value of the "_localImage" structure, whose
# first value is the picture's index in richValueRel.xml.
_RD = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"
_XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
CELL_PICTURES_METADATA = (
    _XML_DECL + '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    f'xmlns:xlrd="{_RD}"><metadataTypes count="1"><metadataType name="XLRICHVALUE" minSupportedVersion="120000" '
    'copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" '
    'clearComments="1" assign="1" coerce="1"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="2">'
    + "".join(f'<bk><extLst><ext uri="{{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}}"><xlrd:rvb i="{i}"/></ext></extLst></bk>'
              for i in range(2))
    + '</futureMetadata><valueMetadata count="2"><bk><rc t="1" v="0"/></bk><bk><rc t="1" v="1"/></bk>'
    "</valueMetadata></metadata>"
)
CELL_PICTURES = [
    {"file": "rdrichvalue.xml", "type": "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue",
     "contentType": "application/vnd.ms-excel.rdrichvalue+xml",
     "xml": _XML_DECL + f'<rvData xmlns="{_RD}" count="2"><rv s="0"><v>0</v><v>5</v></rv>'
            '<rv s="0"><v>1</v><v>5</v></rv></rvData>'},
    {"file": "rdrichvaluestructure.xml",
     "type": "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure",
     "contentType": "application/vnd.ms-excel.rdrichvaluestructure+xml",
     "xml": _XML_DECL + f'<rvStructures xmlns="{_RD}" count="1"><s t="_localImage">'
            '<k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s></rvStructures>'},
    {"file": "richValueRel.xml", "type": "http://schemas.microsoft.com/office/2022/10/relationships/richValueRel",
     "contentType": "application/vnd.ms-excel.richvaluerel+xml",
     "xml": _XML_DECL + '<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<rel r:id="rId1"/><rel r:id="rId2"/></richValueRels>',
     "rels": {"rId1": "apple.png", "rId2": "pear.png"}},
]


CHART_FRAME = (
    '<xdr:graphicFrame xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" macro=""><xdr:nvGraphicFramePr>'
    '<xdr:cNvPr id="" name="Revenue and costs" descr="Revenue grows faster than costs from January to June">'
    '<a:hlinkClick r:id="rId1" tooltip="Project page"/></xdr:cNvPr><xdr:cNvGraphicFramePr>'
    '<a:graphicFrameLocks noChangeAspect="1"/></xdr:cNvGraphicFramePr></xdr:nvGraphicFramePr><xdr:xfrm>'
    '<a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData '
    'uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart '
    'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id=""/></a:graphicData></a:graphic>'
    '</xdr:graphicFrame>'
)

PICTURE_XML = (
    '<xdr:pic xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:nvPicPr>'
    '<xdr:cNvPr id="" name="Banner" descr="xlsx2txt banner: a blue bar"><a:hlinkClick r:id="rId1" '
    'tooltip="Project page"/></xdr:cNvPr><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr>'
    '</xdr:nvPicPr><xdr:blipFill><a:blip r:embed=""/><a:srcRect l="10000" r="10000"/><a:stretch><a:fillRect/>'
    '</a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1143000" cy="381000"/>'
    '</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="12700"><a:solidFill><a:srgbClr '
    'val="7F7F7F"/></a:solidFill></a:ln></xdr:spPr></xdr:pic>'
)


# An icon as Excel inserts it: an SVG picture (rId1) with a PNG for programs
# that cannot show SVG.
ICON_SVG = (b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 48 48"><circle cx="24" cy="24" r="20" '
            b'fill="#2E7D32"/><path d="M14 25l7 7 13-15" fill="none" stroke="#fff" stroke-width="5"/></svg>')
ICON_XML = (
    '<xdr:pic xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:nvPicPr>'
    '<xdr:cNvPr id="" name="Graphic 1" descr="Done: a check mark"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/>'
    '</xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed=""><a:extLst>'
    '<a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip '
    'xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId1"/></a:ext></a:extLst>'
    '</a:blip><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/>'
    '<a:ext cx="457200" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>'
)


def images_and_charts() -> tuple[Workbook, dict]:
    """Images (PNG and JPEG, different anchors; one with alternative text, a
    hyperlink, cropping and an outline; an SVG icon) and charts of many types:
    clustered and stacked bars, lines with markers, area, scatter, doughnut,
    a bar/line combination with a secondary axis; a chart sheet with its own
    tab color, zoom, page setup and footer, a note and a logo over its chart,
    and a hidden one. The first
    chart has what Excel stores and openpyxl does not read: a colors part, its
    own theme colors (a theme override), the Excel 2010 style and an Excel
    2016 extension; it has a name, alternative text and a hyperlink, and a
    logo with a link drawn on it. Sheet
    "Report": a chart (not printed) over another one, both over a picture. Sheet "In cells": pictures placed in cells."""
    wb = _new_workbook("Images and charts")
    ws = wb.active
    ws.title = "Data"
    _header(ws, ["Month", "Revenue", "Costs", "Visitors", "Conversion"])
    months = [("Jan", 42, 30, 1200, 0.021), ("Feb", 47, 31, 1350, 0.024), ("Mar", 51, 35, 1600, 0.022),
              ("Apr", 49, 33, 1550, 0.026), ("May", 58, 36, 1800, 0.027), ("Jun", 63, 40, 2100, 0.025)]
    for row in months:
        ws.append(list(row))
    last = ws.max_row

    banner = Image(io.BytesIO(_png((48, 84, 150), (120, 40))))
    # As Excel stores it (see xlsx2txt.drawings.picture_xml): a name and
    # alternative text, a link to a web page, cropped by a tenth on the left
    # and right, with a gray outline.
    import xlsx2txt.openpyxl_fixes  # noqa: F401  (writes image.pic_xml)
    banner.pic_xml = PICTURE_XML
    banner.pic_rels = {"rId1": {"type": "hyperlink", "target": "https://github.com/click0/xlsx2txt", "external": True}}
    ws.add_image(banner, "H1")
    jpeg = io.BytesIO()
    from PIL import Image as PILImage
    PILImage.new("RGB", (60, 60), (237, 125, 49)).save(jpeg, format="JPEG", quality=90)
    photo = Image(io.BytesIO(jpeg.getvalue()))
    photo.anchor = OneCellAnchor(_from=AnchorMarker(col=10, row=0, colOff=95250, rowOff=0),
                                 ext=XDRPositiveSize2D(cx=571500, cy=571500))
    ws.add_image(photo)
    icon = Image(io.BytesIO(_png((46, 125, 50), (48, 48))))
    icon.pic_xml = ICON_XML
    icon.pic_rels = {"rId1": {"type": "image", "file": "icon.svg"}}
    icon.pic_media = {"icon.svg": ICON_SVG}
    ws.add_image(icon, "M1")

    categories = Reference(ws, min_col=1, min_row=2, max_row=last)
    bar = BarChart()
    bar.title = "Revenue and costs"
    bar.y_axis.title = "k UAH"
    bar.add_data(Reference(ws, min_col=2, max_col=3, min_row=1, max_row=last), titles_from_data=True)
    bar.set_categories(categories)
    ws.add_chart(bar, "H4")

    stacked = BarChart()
    stacked.type = "bar"
    stacked.grouping = "stacked"
    stacked.overlap = 100
    stacked.title = "Stacked (horizontal)"
    stacked.add_data(Reference(ws, min_col=2, max_col=3, min_row=1, max_row=last), titles_from_data=True)
    stacked.set_categories(categories)
    ws.add_chart(stacked, "P4")

    line = LineChart()
    line.title = "Revenue trend"
    line.add_data(Reference(ws, min_col=2, min_row=1, max_row=last), titles_from_data=True)
    line.set_categories(categories)
    line.series[0].marker.symbol = "circle"
    line.series[0].smooth = True
    ws.add_chart(line, "H20")

    area = AreaChart()
    area.title = "Costs (area)"
    area.add_data(Reference(ws, min_col=3, min_row=1, max_row=last), titles_from_data=True)
    area.set_categories(categories)
    ws.add_chart(area, "P20")

    scatter = ScatterChart()
    scatter.title = "Visitors vs revenue"
    scatter.style = 13
    scatter.x_axis.title = "Visitors"
    scatter.y_axis.title = "Revenue"
    series = Series(Reference(ws, min_col=2, min_row=2, max_row=last),
                    Reference(ws, min_col=4, min_row=2, max_row=last), title="Months")
    series.marker.symbol = "diamond"
    series.marker.size = 8
    series.marker.graphicalProperties = GraphicalProperties(solidFill="4472C4")
    series.graphicalProperties.line.noFill = True
    scatter.series.append(series)
    ws.add_chart(scatter, "H36")

    combo = BarChart()
    combo.title = "Visitors and conversion"
    combo.add_data(Reference(ws, min_col=4, min_row=1, max_row=last), titles_from_data=True)
    combo.set_categories(categories)
    rate = LineChart()
    rate.add_data(Reference(ws, min_col=5, min_row=1, max_row=last), titles_from_data=True)
    rate.y_axis.axId = 200
    rate.y_axis.title = "Conversion"
    rate.y_axis.crosses = "max"
    combo += rate
    ws.add_chart(combo, "P36")

    for chart in (bar, stacked, line, area, scatter, combo):
        chart.roundedCorners = False  # as Excel writes it

    pie = PieChart()
    pie.title = "Revenue share"
    pie.add_data(Reference(ws, min_col=2, min_row=1, max_row=last), titles_from_data=True)
    pie.set_categories(categories)
    pie_sheet = wb.create_chartsheet("Pie chart")
    pie_sheet.add_chart(pie)
    # The size Excel stores for the chart of a chart sheet (add_chart() leaves it empty).
    pie.anchor = AbsoluteAnchor(pos=XDRPoint2D(x=0, y=0), ext=XDRPositiveSize2D(cx=8661400, cy=6286500))
    # The chart sheet's own settings: tab color, zoom, page setup and footer.
    pie_sheet.sheetPr = ChartsheetProperties(tabColor=Color("FF2E7D32"))
    pie_sheet.sheetViews.sheetView[0].zoomScale = 90
    pie_sheet.pageMargins = PageMargins(left=0.4, right=0.4, top=0.6, bottom=0.6, header=0.3, footer=0.3)
    pie_sheet.pageSetup = PrintPageSetup(orientation="landscape", paperSize=9)
    pie_sheet.headerFooter.oddFooter.center.text = "&A, page &P"
    # A chart sheet hidden from the tabs (right-click a tab > Hide).
    old_chart = BarChart()
    old_chart.title = "Visitors (old layout)"
    old_chart.add_data(Reference(ws, min_col=4, min_row=1, max_row=last), titles_from_data=True)
    old_chart.set_categories(categories)
    hidden_sheet = wb.create_chartsheet("Old chart")
    hidden_sheet.add_chart(old_chart)
    hidden_sheet.sheet_state = "hidden"

    doughnut = DoughnutChart()
    doughnut.title = "Costs share"
    doughnut.add_data(Reference(ws, min_col=3, min_row=1, max_row=last), titles_from_data=True)
    doughnut.set_categories(categories)
    report = wb.create_sheet("Report")
    report["A1"] = "A chart on another sheet, built from the Data sheet"
    report.add_chart(doughnut, "A3")
    # A small chart that moves and sizes with its cells lies over the first
    # one, and both over a picture: the order is given by "layers" below.
    small = BarChart()
    small.title = "Visitors"
    small.add_data(Reference(ws, min_col=4, min_row=1, max_row=last), titles_from_data=True)
    small.set_categories(categories)
    small.anchor = TwoCellAnchor(_from=AnchorMarker(col=6, row=10), to=AnchorMarker(col=11, row=20))
    small.anchor.clientData = AnchorClientData(fLocksWithSheet=False, fPrintsWithSheet=False)  # not printed
    report.add_chart(small)
    panel = Image(io.BytesIO(_png((221, 235, 247), (760, 340))))
    report.add_image(panel, "A2")

    from xlsx2txt.drawings import chart_to_json

    in_cells = wb.create_sheet("In cells")
    _header(in_cells, ["Fruit", "Picture"])
    for row, fruit in enumerate(["Apple", "Pear"], start=2):
        in_cells.cell(row, 1, fruit)
        in_cells.cell(row, 2, "#VALUE!")  # what Excel stores as the cell's value

    xml = chart_to_json(bar)["xml"]
    xml = xml.replace('<roundedCorners val="0" />', '<roundedCorners val="0" />' + CHART_STYLE_2010, 1)
    xml = xml.replace("</chartSpace>", f'<userShapes xmlns:r="{_OFFICE_RELS}" r:id="rId3"/>{CHART_EXT_2016}</chartSpace>', 1)
    return wb, {
        "charts": {"Data": [{"xml": xml, "rels": {"rId1": {"type": "chartColorStyle", "file": "colors.xml"},
                                                  "rId2": {"type": "themeOverride", "file": "theme.xml"},
                                                  # A logo drawn on the chart, with a link.
                                                  "rId3": {"type": "chartUserShapes", "file": "shapes.xml", "rels": {
                                                      "rId1": {"type": "image", "file": "logo.png"},
                                                      "rId2": {"type": "hyperlink", "external": True,
                                                               "target": "https://github.com/click0/xlsx2txt"}}}},
                             "frame": CHART_FRAME,
                             "frameRels": {"rId1": {"type": "hyperlink", "external": True,
                                                    "target": "https://github.com/click0/xlsx2txt"}}}]},
        "layers": {"Report": [1, 2, 0]},  # doughnut, small, panel
        # A note and a logo over the chart of the chart sheet.
        "shapes": {"Pie chart": [
            {"xml": _on_chart((400000, 300000), (1900000, 500000),
                              _shape(5, "Note 4", "wedgeRectCallout", "FFF2CC", text=("Without returns",)))},
            {"rels": {"rId1": {"type": "image", "file": "logo.png"}},
             "xml": _on_chart((8000000, 200000), (400000, 400000), (
                 '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="6" name="Logo 5" descr="Green square"/><xdr:cNvPicPr/></xdr:nvPicPr>'
                 '<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>'
                 '<a:xfrm><a:off x="8000000" y="200000"/><a:ext cx="400000" cy="400000"/></a:xfrm>'
                 '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>'))},
        ]},
        "chart_parts": {"colors.xml": CHART_COLORS.encode(), "theme.xml": _chart_theme().encode(),
                        "shapes.xml": CHART_SHAPES.encode()},
        "metadata": CELL_PICTURES_METADATA,
        "cell_metadata": {"In cells": {"B2": {"vm": 1}, "B3": {"vm": 2}}},
        "rich_data": [{k: v for k, v in entry.items() if k != "xml"} for entry in CELL_PICTURES],
        "rich_data_files": {entry["file"]: entry["xml"] for entry in CELL_PICTURES},
        "media": {"apple.png": _png((200, 30, 30), (24, 24)), "pear.png": _png((150, 200, 40), (24, 24)),
                  "logo.png": _png((46, 125, 50), (24, 24))},
    }


def rich_text() -> tuple[Workbook, dict]:
    """Cells with several differently formatted runs of text: bold, italic,
    underline, strike, colors, fonts and sizes, super- and subscript, line
    breaks, several scripts; rich text in merged cells and next to formulas;
    Japanese text with its reading (furigana), a date in the format Excel in
    Japanese has under a number only, a value left under a merged cell. All
    cells are centered vertically by the default format, as Excel in Chinese,
    Japanese and Korean does."""
    wb = _new_workbook("Rich text")
    wb._alignments = IndexedList([Alignment(vertical="center")])
    wb._named_styles["Normal"].alignment = Alignment(vertical="center")
    ws = wb.active
    ws.title = "Notes"
    ws["A1"] = CellRichText([
        "Status: ",
        TextBlock(InlineFont(b=True, color="FF00B050"), "approved"),
        " by ",
        TextBlock(InlineFont(i=True), "finance"),
    ])
    ws["A2"] = CellRichText([
        TextBlock(InlineFont(rFont="Courier New", sz=10), "E=mc"),
        TextBlock(InlineFont(rFont="Courier New", sz=10, vertAlign="superscript"), "2"),
    ])
    ws["A3"] = CellRichText([
        "Увага: ",
        TextBlock(InlineFont(b=True, u="single", color="FFC00000"), "термін до 31.03"),
    ])
    ws["A4"] = CellRichText([
        "H", TextBlock(InlineFont(vertAlign="subscript"), "2"), "O and CO",
        TextBlock(InlineFont(vertAlign="subscript"), "2"),
    ])
    ws["A5"] = CellRichText([
        TextBlock(InlineFont(strike=True, color="FF7F7F7F"), "old price 120"), " ",
        TextBlock(InlineFont(b=True, sz=14, color="FFC00000"), "99"), " UAH",
    ])
    ws["A6"] = CellRichText([
        TextBlock(InlineFont(b=True), "Line one"), "\n",
        TextBlock(InlineFont(i=True, color="FF2F5597"), "line two"), "\n",
        TextBlock(InlineFont(u="double"), "line three"),
    ])
    ws["A6"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[6].height = 48
    ws["A7"] = CellRichText([
        TextBlock(InlineFont(rFont="Georgia", sz=12), "Georgia "),
        TextBlock(InlineFont(rFont="Verdana", sz=9), "Verdana "),
        TextBlock(InlineFont(rFont="Times New Roman", sz=11, i=True), "Times"),
    ])
    ws["A8"] = CellRichText([
        "日本語 ", TextBlock(InlineFont(b=True), "太字"), " · Ελληνικά ",
        TextBlock(InlineFont(i=True), "πλάγια"), " · ✅",
    ])
    ws["C11"] = 42  # under the merged cell: Excel keeps such values, and formulas see them
    ws["B17"] = "=C11*2"
    ws.merge_cells("A10:C11")
    ws["A10"] = CellRichText([
        TextBlock(InlineFont(b=True, sz=13, color="FF1F4E79"), "Merged: "),
        "rich text spanning three columns and two rows",
    ])
    ws["A10"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws["A13"] = "Plain text next to a formula"
    ws["B13"] = '=LEN(A13)'
    # Japanese text with its reading (furigana) shown above it: phonetic runs
    # over parts of the text, in a font of their own (openpyxl has no model:
    # added to the saved file). PHONETIC() returns the reading.
    ws["A15"] = "東京都"
    ws["B15"] = "=PHONETIC(A15)"
    ws["C15"] = 46022
    ws["C15"].number_format = "0"
    ws["C15"]._style.numFmtId = 31  # 2025年12月31日
    furigana = wb._fonts.add(Font(name="Yu Gothic", sz=6, family=3, charset=128))
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["A"].phonetic = True  # shown in new cells of the column too
    ws.column_dimensions["B"].width = 12
    return wb, {"cell_metadata": {"Notes": {"A15": {"ph": 1}}}, "cell_phonetics": {"Notes": {"A15": (
        '<rPh sb="0" eb="2"><t>トウキョウ</t></rPh><rPh sb="2" eb="3"><t>ト</t></rPh>'
        f'<phoneticPr fontId="{furigana}" type="Hiragana"/>')}}}


# A picture in the left part of the page header (&G), as Excel stores it.
HEADER_LOGO_VML = """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" \
xmlns:x="urn:schemas-microsoft-com:office:excel">
 <o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>
 <v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" \
path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">
  <v:stroke joinstyle="miter"/>
  <v:formulas>
   <v:f eqn="if lineDrawn pixelLineWidth 0"/>
   <v:f eqn="sum @0 1 0"/>
   <v:f eqn="sum 0 0 @1"/>
   <v:f eqn="prod @2 1 2"/>
   <v:f eqn="prod @3 21600 pixelWidth"/>
   <v:f eqn="prod @3 21600 pixelHeight"/>
   <v:f eqn="sum @0 0 1"/>
   <v:f eqn="prod @6 1 2"/>
   <v:f eqn="prod @7 21600 pixelWidth"/>
   <v:f eqn="sum @8 21600 0"/>
   <v:f eqn="prod @7 21600 pixelHeight"/>
   <v:f eqn="sum @10 21600 0"/>
  </v:formulas>
  <v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>
  <o:lock v:ext="edit" aspectratio="t"/>
 </v:shapetype>
 <v:shape id="LH" o:spid="_x0000_s1025" type="#_x0000_t75" \
style="position:absolute;margin-left:0;margin-top:0;width:18pt;height:18pt;z-index:1">
  <v:imagedata o:relid="rId1" o:title="logo"/>
  <o:lock v:ext="edit" rotation="t"/>
 </v:shape>
</xml>
"""


_SML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_OFFICE_RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_SHEET_MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'

# Checkboxes in cells (Excel 2024): a cell format whose extension points to
# the cell control in xl/featurePropertyBag, as Excel writes it.
_FPB = "http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"
CHECKBOX_FORMAT = (f'<extLst {_SHEET_MAIN}><ext uri="{{C7286773-470A-42A8-94C5-96B5CB345126}}" xmlns:xfpb="{_FPB}">'
                   '<xfpb:xfComplement i="0"/></ext></extLst>')
CHECKBOX_PARTS = {"workbook": [
    {"type": "http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag",
     "file": "featurePropertyBag.xml", "part": "xl/featurePropertyBag/featurePropertyBag.xml",
     "contentType": "application/vnd.ms-excel.featurepropertybag+xml"},
]}
CHECKBOX_FILES = {"featurePropertyBag.xml": (
    f'{_XML_DECL}<FeaturePropertyBags xmlns="{_FPB}"><bag type="Checkbox"/><bag type="XFControls"><bagId '
    'k="CellControl">0</bagId></bag><bag type="XFComplement"><bagId k="XFControls">1</bagId></bag><bag '
    'type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>2</bagId>'
    '</a></bag></FeaturePropertyBags>').encode()}

WEB_QUERY_FILES = {
    "customUI14.xml": (
        f'{_XML_DECL}<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"><ribbon><tabs><tab '
        'id="reportTab" label="Report"><group id="printGroup" label="Print"><control idMso="FilePrintPreview" '
        'size="large"/><control idMso="PageSetupPageDialog"/></group></tab></tabs></ribbon></customUI>').encode(),
    "connections.xml": (
        f'{_XML_DECL}<connections xmlns="{_SML}"><connection id="1" name="Exchange rates" type="4" '
        'refreshedVersion="6" background="1" saveData="1"><webPr sourceData="1" parsePre="1" consecutive="1" '
        'xl2000="1" url="https://example.com/rates.html"/></connection></connections>').encode(),
    "queryTable.xml": (
        f'{_XML_DECL}<queryTable xmlns="{_SML}" name="ExternalData_1" connectionId="1" autoFormatId="16" '
        'applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" '
        'applyAlignmentFormats="0" applyWidthHeightFormats="0"><queryTableRefresh nextId="3"><queryTableFields '
        'count="2"><queryTableField id="1" name="Currency" tableColumnId="1"/><queryTableField id="2" name="Rate" '
        'tableColumnId="2"/></queryTableFields></queryTableRefresh></queryTable>').encode(),
    "item.xml": (
        f'{_XML_DECL}<b:Sources xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" '
        'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" SelectedStyle="\\APA.XSL" '
        'StyleName="APA"/>').encode(),
    "itemProps.xml": (
        f'{_XML_DECL}<ds:datastoreItem ds:itemID="{{6C2B6F1E-3A0D-4B8E-9C61-1F2D3E4A5B6C}}" '
        'xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef '
        'ds:uri="http://schemas.openxmlformats.org/officeDocument/2006/bibliography"/></ds:schemaRefs>'
        "</ds:datastoreItem>").encode(),
}
_WE_NS = "http://schemas.microsoft.com/office/webextensions/webextension/2010/11"
_WE_REL = "http://schemas.microsoft.com/office/2011/relationships"


def _webextension(guid: str, store_id: str) -> bytes:
    """An Office add-in's part: which add-in (a made-up store id) and its settings."""
    return (f'{_XML_DECL}<we:webextension xmlns:we="{_WE_NS}" id="{guid}"><we:reference id="{store_id}" '
            'version="1.0.0.0" store="en-US" storeType="OMEX"/><we:alternateReferences/><we:properties>'
            '<we:property name="theme" value="&quot;light&quot;"/></we:properties><we:bindings/>'
            f'<we:snapshot xmlns:r="{_OFFICE_RELS}"/></we:webextension>').encode()


WEB_QUERY_FILES["taskpanes.xml"] = (
    f'{_XML_DECL}<wetp:taskpanes xmlns:wetp="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11">'
    '<wetp:taskpane dockstate="right" visibility="1" width="350" row="4"><wetp:webextensionref '
    f'xmlns:r="{_OFFICE_RELS}" r:id="rId1"/></wetp:taskpane></wetp:taskpanes>').encode()
WEB_QUERY_FILES["webextension.xml"] = _webextension("{5D7A2C1B-8E4F-4A6B-9C3D-2E1F0A9B8C7D}", "wa000000001")
# An XML map (Developer > Source) with the cells A2:B2 of "Contacts" mapped to it one by one.
WEB_QUERY_FILES["xmlMaps.xml"] = (
    f'{_XML_DECL}<MapInfo xmlns="{_SML}" SelectionNamespaces=""><Schema ID="Schema1"><xsd:schema '
    'xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns=""><xsd:element nillable="true" name="contact">'
    '<xsd:complexType><xsd:sequence minOccurs="0"><xsd:element minOccurs="0" nillable="true" type="xsd:string" '
    'name="name" form="unqualified"/><xsd:element minOccurs="0" nillable="true" type="xsd:string" name="phone" '
    'form="unqualified"/></xsd:sequence></xsd:complexType></xsd:element></xsd:schema></Schema><Map ID="1" '
    'Name="contact_Map" RootElement="contact" SchemaID="Schema1" ShowImportExportValidationErrors="false" '
    'AutoFit="true" Append="false" PreserveSortAFLayout="true" PreserveFormat="true"/></MapInfo>').encode()
WEB_QUERY_FILES["tableSingleCells.xml"] = (
    f'{_XML_DECL}<singleXmlCells xmlns="{_SML}"><singleXmlCell id="1" r="A2" connectionId="0"><xmlCellPr id="1" '
    'uniqueName="name"><xmlPr mapId="1" xpath="/contact/name" xmlDataType="string"/></xmlCellPr></singleXmlCell>'
    '<singleXmlCell id="2" r="B2" connectionId="0"><xmlCellPr id="1" uniqueName="phone"><xmlPr mapId="1" '
    'xpath="/contact/phone" xmlDataType="string"/></xmlCellPr></singleXmlCell></singleXmlCells>').encode()
WEB_QUERY_PARTS = {
    "package": [
        {"type": f"{_WE_REL}/webextensiontaskpanes", "file": "taskpanes.xml", "part": "xl/webextensions/taskpanes.xml",
         "contentType": "application/vnd.ms-office.webextensiontaskpanes+xml",
         "rels": {"rId1": {"type": f"{_WE_REL}/webextension", "file": "webextension.xml",
                           "part": "xl/webextensions/webextension1.xml",
                           "contentType": "application/vnd.ms-office.webextension+xml"}}},
        # A ribbon tab with built-in commands (no macros needed).
        {"type": "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility",
         "file": "customUI14.xml", "part": "customUI/customUI14.xml"},
    ],
    "workbook": [
        {"type": f"{_OFFICE_RELS}/connections", "file": "connections.xml", "part": "xl/connections.xml",
         "contentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"},
        {"type": f"{_OFFICE_RELS}/customXml", "file": "item.xml", "part": "customXml/item1.xml",
         "contentType": "application/xml",
         "rels": {"rId1": {"type": f"{_OFFICE_RELS}/customXmlProps", "file": "itemProps.xml",
                           "part": "customXml/itemProps1.xml",
                           "contentType": "application/vnd.openxmlformats-officedocument.customXmlProperties+xml"}}},
        {"type": f"{_OFFICE_RELS}/xmlMaps", "file": "xmlMaps.xml", "part": "xl/xmlMaps.xml",
         "contentType": "application/xml"},
    ],
    "sheet:Contacts": [
        {"type": f"{_OFFICE_RELS}/tableSingleCells", "file": "tableSingleCells.xml",
         "part": "xl/tables/tableSingleCells1.xml",
         "contentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.tableSingleCells+xml"},
    ],
    "table:Rates": [
        {"type": f"{_OFFICE_RELS}/queryTable", "file": "queryTable.xml", "part": "xl/queryTables/queryTable1.xml",
         "contentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"},
    ],
}


def workbook_features() -> tuple[Workbook, dict]:
    """Link to another workbook, document properties (with a manager, a
    company and a hyperlink base) and custom properties of every type,
    sheet and workbook protection, printing (area of whole columns, titles,
    headers/footers, page breaks, margins), views (zoom, gridlines, right-to-left), hidden and
    very hidden sheets, a sheet-scoped name, a print area given by a formula,
    the ranges of an advanced filter, an editable range with its own
    password and two scenarios for it, a custom view with its own printer settings, data consolidated
    from another workbook, a sheet background picture, a logo in the page
    header, "open as read-only" recommended, a web query (data
    connection, query table, custom XML part), an Office add-in in a task
    pane, a ribbon tab, workbook options (update links, keep a backup) and
    a link to a DDE server, two windows (position, size, tab bar width), the selected cell, red
    gridlines and a window split in four, a sheet code name for VBA, an XML
    map with two cells mapped to it, what a sheet that is not protected
    allows, the font of phonetic guides."""
    wb = _new_workbook("Workbook features")
    ws = wb.active
    ws.title = "Report"
    ws["A1"] = "Budget from another file"
    ws["B1"] = "=[1]Budget!B2"
    ws["A2"] = "Protected sheet, print settings: landscape, fit to width"
    ws["A3"] = "Cell B3 can be edited with its own password (range 'Input')"
    ws["B3"] = 0

    # A link with two addresses, as Excel 365 keeps them (the other one comes
    # first in the relationships), and one to a DDE server.
    link_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath"
    wb._external_links.append(StoredLink({
        "target": "budget-2026.xlsx", "targetMode": "External", "type": link_type,
        "xml": f'<externalLink xmlns="{_SML}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
               'mc:Ignorable="xxl21" xmlns:xxl21="http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021">'
               f'<externalBook {_R_NS} r:id="rId2"><xxl21:alternateUrls><xxl21:absoluteUrl r:id="rId1"/>'
               '</xxl21:alternateUrls><sheetNames><sheetName val="Budget"/></sheetNames><sheetDataSet><sheetData '
               'sheetId="0"><row r="2"><cell r="B2"><v>250000</v></cell></row></sheetData></sheetDataSet>'
               "</externalBook></externalLink>",
        "rels": {"rId1": {"type": link_type, "target": "file:///C:\\Reports\\budget-2026.xlsx", "external": True}}}))
    wb._external_links.append(StoredLink({
        "xml": f'<externalLink xmlns="{_SML}"><ddeLink ddeService="Quotes" ddeTopic="Rates"><ddeItems><ddeItem '
               'name="EUR" advise="1"><values><value><val>1.08</val></value></values></ddeItem></ddeItems></ddeLink>'
               "</externalLink>"}))
    ws["C1"] = "=[2]!EUR"

    wb.custom_doc_props.append(StringProperty(name="Department", value="Finance"))
    wb.custom_doc_props.append(BoolProperty(name="Approved", value=True))
    wb.custom_doc_props.append(IntProperty(name="Revision", value=7))
    wb.custom_doc_props.append(FloatProperty(name="Budget share", value=0.35))
    wb.custom_doc_props.append(DateTimeProperty(name="Review date", value=FIXED_DATE))
    wb.properties.subject = "Budget 2026"
    wb.properties.keywords = "budget; finance; example"
    wb.properties.category = "Reports"
    wb.properties.description = "Shows workbook-level features of xlsx2txt"
    wb.security = WorkbookProtection(lockStructure=True)
    import xlsx2txt.openpyxl_fixes  # noqa: F401  (writes wb.workbook_properties)
    # Workbook options and the window.
    wb.workbook_properties = WorkbookProperties(defaultThemeVersion=166925, filterPrivacy=True,
                                                updateLinks="always", backupFile=True)
    wb.views = [BookView(xWindow=240, yWindow=120, windowWidth=21600, windowHeight=11400, tabRatio=750),
                BookView(xWindow=900, yWindow=600, windowWidth=12000, windowHeight=8000)]

    for row in range(5, 45):
        ws.cell(row, 1, f"Line {row - 4}")
        ws.cell(row, 2, (row * 37) % 101)
    ws.print_area = "A:B"  # whole columns
    ws.row_breaks.append(Break(id=24))
    ws.col_breaks.append(Break(id=1))
    ws.page_margins = PageMargins(left=0.5, right=0.5, top=0.8, bottom=0.8, header=0.3, footer=0.3)
    ws.oddHeader.center.text = "&[File] — &[Tab]"
    ws.oddHeader.right.text = "&D"
    ws.oddHeader.left.text = "&G"  # the logo, see HEADER_LOGO_VML
    ws.oddFooter.center.text = "Page &[Page] of &N"
    ws.oddFooter.left.text = "Confidential"
    ws.print_options.gridLines = True
    ws.print_options.horizontalCentered = True
    ws.sheet_view.zoomScale = 90
    ws.sheet_view.showGridLines = False
    ws.sheet_view.selection[0].activeCell = ws.sheet_view.selection[0].sqref = "B3"  # the editable cell
    # The same sheet in the second window: larger, with the first row frozen.
    ws.views.sheetView.append(SheetView(
        zoomScale=150, workbookViewId=1, pane=Pane(ySplit=1, topLeftCell="A2", activePane="bottomLeft", state="frozen"),
        selection=[Selection(pane="bottomLeft", activeCell="A20", sqref="A20")]))

    ws.protection.sheet = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.cellComments = "atEnd"  # comments printed at the end of the sheet
    ws.page_setup.errors = "dash"  # cell errors printed as --
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:1"
    ws.sheet_properties.tabColor = "FFC00000"
    ws.sheet_properties.codeName = "shReport"  # the sheet's name in VBA
    ws.sheet_properties.pageSetUpPr.autoPageBreaks = False  # page breaks not shown
    ws.column_dimensions["A"].width = 60
    ws.protection.formatColumns = False
    ws.protection.sort = False

    contacts = wb.create_sheet("Contacts")
    contacts.sheet_view.rightToLeft = True
    contacts.sheet_properties.tabColor = "FF00B050"
    # Red gridlines (color 10 of the palette) in a window split in four.
    contacts.sheet_view.defaultGridColor = False
    contacts.sheet_view.colorId = 10
    contacts.sheet_view.pane = Pane(xSplit=3000, ySplit=900, topLeftCell="C4", activePane="bottomRight", state="split")
    contacts.sheet_view.selection = [Selection(pane="topRight"), Selection(pane="bottomLeft"),
                                     Selection(pane="bottomRight", activeCell="A2", sqref="A2:B2")]
    # Not protected, but rows may be added and deleted once it is (Excel
    # keeps what is allowed for the next time).
    contacts.protection.insertRows = contacts.protection.deleteRows = False
    contacts.append(["Name", "Phone"])
    contacts.append(["Olena", "+380 44 000 0000"])
    contacts.defined_names["FirstContact"] = DefinedName("FirstContact", attr_text="Contacts!$A$2")
    # A print area that grows with the list, and the ranges of an advanced filter.
    for name, value in (("_xlnm.Print_Area", "OFFSET(Contacts!$A$1,0,0,COUNTA(Contacts!$A:$A),2)"),
                        ("_xlnm._FilterDatabase", "Contacts!$A$1:$B$2"),
                        ("_xlnm.Criteria", "Contacts!$D$1:$D$2"), ("_xlnm.Extract", "Contacts!$F$1:$G$1")):
        contacts.defined_names[name] = DefinedName(name, attr_text=value)
    contacts.defined_names["_xlnm._FilterDatabase"].hidden = True
    archive = wb.create_sheet("Archive")
    archive["A1"] = "Hidden sheet"
    archive.sheet_state = "hidden"
    internal = wb.create_sheet("Internal")
    internal["A1"] = "Very hidden: only VBA or the XML can show it"
    internal.sheet_state = "veryHidden"

    # A web query: the data connection, the query table behind the table
    # "Rates", and a custom XML part (a bibliography store, as Office adds).
    rates = wb.create_sheet("Rates")
    rates.append(["Currency", "Rate"])
    for currency, rate in [("USD", 41.5), ("EUR", 48.2), ("PLN", 11.3)]:
        rates.append([currency, rate])
    table = Table(displayName="Rates", ref="A1:B4", tableType="queryTable", tableColumns=[
        TableColumn(id=n, uniqueName=str(n), name=name, queryTableFieldId=n)
        for n, name in enumerate(["Currency", "Rate"], start=1)])
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    rates.add_table(table)
    rates.defined_names["ExternalData_1"] = DefinedName("ExternalData_1", attr_text="Rates!$A$1:$B$4",
                                                        hidden=True)
    # The font of phonetic guides (furigana), a font of the styles part by number.
    phonetic_font = wb._fonts.add(Font(name="Yu Gothic", sz=6, family=3, charset=128))
    # openpyxl has no model for these; they are added to the saved file. The
    # password hash of the range is a placeholder, not a real password.
    return wb, {
        # File > Info > Properties: relative hyperlinks start from the base.
        "extended_properties": {"manager": "Olena Kovalenko", "company": "xlsx2txt examples",
                                "hyperlinkBase": "https://github.com/click0/xlsx2txt/"},
        "sheet_elements": {"Report": [
            '<protectedRanges><protectedRange sqref="B3" name="Input" algorithmName="SHA-512" '
            'hashValue="Dg5gGu0VbAqKeUzRz6dHo9nJ0mkPzqtNUnvWIBNExmuYrfgjeRUvePjPH8zhL2CrYhhlymzCP9Pyo6EZAwN7Vw==" '
            'saltValue="yMNjgUq6n7Hs2cRldfQ+Bg==" spinCount="100000"/></protectedRanges>',
            # What-If Analysis > Scenario Manager: values for B3 to switch between.
            '<scenarios current="0" show="0"><scenario name="Low" locked="1" count="1" user="xlsx2txt" '
            'comment="The smallest input"><inputCells r="B3" val="10"/></scenario><scenario name="High" locked="1" '
            'count="1" user="xlsx2txt"><inputCells r="B3" val="90"/></scenario></scenarios>',
            f'<phoneticPr fontId="{phonetic_font}" type="noConversion"/>',
        ]},
        # The custom view prints with its own printer settings; the
        # consolidated data comes from the workbook linked above.
        "linked_elements": {"Report": [
            {"xml": f'<customSheetViews {_SHEET_MAIN} xmlns:r="{_OFFICE_RELS}"><customSheetView '
                    'guid="{3F2504E0-4F89-11D3-9A0C-0305E82C3301}" scale="120" showGridLines="0"><pageMargins '
                    'left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup '
                    'paperSize="9" orientation="landscape" r:id="rId1"/></customSheetView></customSheetViews>',
             "parts": {"rId1": {"type": f"{_OFFICE_RELS}/printerSettings", "file": "printerSettings.bin",
                                "part": "xl/printerSettings/printerSettings1.bin",
                                "contentType": "application/vnd.openxmlformats-officedocument."
                                               "spreadsheetml.printerSettings"}}},
            {"xml": f'<dataConsolidate {_SHEET_MAIN} xmlns:r="{_OFFICE_RELS}" function="sum" topLabels="1">'
                    '<dataRefs count="1"><dataRef ref="A1:B5" sheet="Budget" r:id="rId1"/></dataRefs>'
                    '</dataConsolidate>',
             "parts": {"rId1": {"type": f"{_OFFICE_RELS}/externalLinkPath", "target": "budget-2026.xlsx"}}},
        ]},
        "extension_parts": {"printerSettings.bin": _devmode("Microsoft Print to PDF", landscape=True)},
        "workbook_elements": ['<fileSharing readOnlyRecommended="1"/>'],
        "kept_parts": WEB_QUERY_PARTS,
        "part_files": WEB_QUERY_FILES,
        "backgrounds": {"Contacts": "paper.png"},
        "header_footer_pictures": {"Report": {"xml": HEADER_LOGO_VML,
                                              "rels": {"rId1": {"type": "image", "file": "logo.png"}}}},
        "media": {"paper.png": _png((250, 245, 230), (32, 32)), "logo.png": _png((192, 0, 0), (24, 24))},
    }


# openpyxl cannot create pivot tables, so this one is described in XML the way
# Excel stores it: cache definition, cached records and the table itself.
PIVOT_MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
PIVOT_REL = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

# As Excel writes them, not through openpyxl's model (it has no conditional formats of a table).
PIVOT_DATA = [("Category", "Amount"), ("Fruit", 1), ("Veg", 2), ("Fruit", 3), ("Veg", 4)]

PIVOT_CACHE = f"""<pivotCacheDefinition {PIVOT_MAIN} {PIVOT_REL} refreshOnLoad="1" createdVersion="6"
    refreshedVersion="6" minRefreshableVersion="3" recordCount="4">
  <cacheSource type="worksheet"><worksheetSource ref="A1:B5" sheet="Data"/></cacheSource>
  <cacheFields count="2">
    <cacheField name="Category" numFmtId="0">
      <sharedItems count="2"><s v="Fruit"/><s v="Veg"/></sharedItems>
    </cacheField>
    <cacheField name="Amount" numFmtId="0">
      <sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1"
                   containsInteger="1" minValue="1" maxValue="4"/>
    </cacheField>
  </cacheFields>
</pivotCacheDefinition>"""

PIVOT_RECORDS = f"""<pivotCacheRecords {PIVOT_MAIN} count="4">
  <r><x v="0"/><n v="1"/></r>
  <r><x v="1"/><n v="2"/></r>
  <r><x v="0"/><n v="3"/></r>
  <r><x v="1"/><n v="4"/></r>
</pivotCacheRecords>"""

_X14_NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
PIVOT_TABLE = f"""<pivotTableDefinition {PIVOT_MAIN} name="Totals" cacheId="1" dataCaption="Values"
    applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0"
    applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1"
    updatedVersion="6" minRefreshableVersion="3" createdVersion="6" indent="0"
    outline="1" outlineData="1">
  <location ref="D1:E4" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>
  <pivotFields count="2">
    <pivotField axis="axisRow" showAll="0">
      <items count="3"><item x="0"/><item x="1"/><item t="default"/></items>
      <extLst><ext uri="{{2946ED86-A175-432a-8AC1-64E0C546D7DE}}" xmlns:x14="{_X14_NS}"><x14:pivotField
        fillDownLabels="1"/></ext></extLst>
    </pivotField>
    <pivotField dataField="1" showAll="0"/>
  </pivotFields>
  <rowFields count="1"><field x="0"/></rowFields>
  <rowItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></rowItems>
  <colItems count="1"><i/></colItems>
  <dataFields count="1"><dataField name="Sum of Amount" fld="1" baseField="0" baseItem="0"/></dataFields>
  <pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1"
      showRowStripes="0" showColStripes="0" showLastColumn="1"/>
</pivotTableDefinition>"""



PIVOT_COUNT = (PIVOT_TABLE.replace('name="Totals"', 'name="Counts"')
               .replace('<location ref="D1:E4"', '<location ref="A3:B6"')
               .replace('name="Sum of Amount" fld="1"', 'name="Count of Amount" fld="1" subtotal="count"'))


# A slicer filtering both pivot tables of the shared cache by category, as
# Excel stores it: the slicer (sheet extension -> xl/slicers/), its cache
# (workbook extension -> xl/slicerCaches/, which names the pivot tables and
# the cache's pivotCacheId) and its frame in the drawing.
_R_NS = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
_X14_ROOT = (f'xmlns="{_X14_NS}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
             'mc:Ignorable="x" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"')
SLICER = f'{_XML_DECL}<slicers {_X14_ROOT}><slicer name="Category" cache="Slicer_Category" caption="Category" ' \
         'style="Fruit slicer" rowHeight="241300"/></slicers>'
SLICER_CACHE = (f'{_XML_DECL}<slicerCacheDefinition {_X14_ROOT} name="Slicer_Category" sourceName="Category">'
                '<pivotTables><pivotTable tabId="1" name="Totals"/><pivotTable tabId="2" name="Counts"/></pivotTables>'
                '<data><tabular pivotCacheId="1"><items count="2"><i x="0" s="1"/><i x="1" s="1"/></items></tabular>'
                "</data></slicerCacheDefinition>")
def _slicer_frame() -> str:
    return (
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
        '<mc:Choice xmlns:sle15="http://schemas.microsoft.com/office/drawing/2012/slicer" Requires="sle15">'
        + _anchor((9, 0), (12, 8), (
            '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Category"/>'
            '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
            '</xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer">'
            '<sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="Category"/>'
            "</a:graphicData></a:graphic></xdr:graphicFrame>"))
        + "</mc:Choice><mc:Fallback>"
        + _anchor((9, 0), (12, 8), _shape(4, "Slicer fallback", "rect", "FFFFFF", text=(
            "This shape represents a slicer. Slicers are supported in Excel 2010 or later.",)))
        + "</mc:Fallback></mc:AlternateContent>"
    )


def pivot_table() -> tuple[Workbook, dict]:
    """Two pivot tables built on one cache: amounts summed by category next to
    the data, and counted by category on another sheet, both filtered by a
    slicer with a custom style; a third one with a cache of its own (other
    data). The row field's button is shown on its header cell, and the
    first table has a green grand total row (a format of the table), shows
    its amounts over 5 in blue (a conditional format of the table) and
    repeats its item labels."""
    wb = _new_workbook("Pivot table")
    ws = wb.active
    ws.title = "Data"
    for row in PIVOT_DATA:
        ws.append(row)
    # The values of the pivot table as Excel shows (and stores) them.
    for coord, value in {"D1": "Row Labels", "E1": "Sum of Amount", "D2": "Fruit", "E2": 4,
                         "D3": "Veg", "E3": 6, "D4": "Grand Total", "E4": 10}.items():
        ws[coord] = value
    ws["D1"].pivotButton = True  # the button of the row field (filter and sort)

    # Amounts over 3 in bold: this rule's format comes first in the workbook
    # (format numbers change on import).
    bold = DifferentialStyle(font=Font(b=True))
    wb._differential_styles.add(bold)
    ws.conditional_formatting.add("B2:B5", Rule(type="cellIs", operator="greaterThan", formula=["3"], dxf=bold))
    # The grand total row of the pivot table in green (a format of the table, <format dxfId>).
    total = wb._differential_styles.add(DifferentialStyle(fill=PatternFill("solid", bgColor="FFC6EFCE")))
    formats = (f'<formats count="1"><format dxfId="{total}"><pivotArea dataOnly="0" grandRow="1" outline="0" '
               'fieldPosition="0"/></format></formats>')
    # A rule for the sums of the categories: on the sheet, and in the table, which names the rule by its priority.
    ws.conditional_formatting.add(ConditionalFormatting("E2:E3", pivot=True), Rule(
        type="cellIs", operator="greaterThan", formula=["5"], dxf=DifferentialStyle(font=Font(color="FF0070C0")),
        priority=2))
    rule = ('<conditionalFormats count="1"><conditionalFormat priority="2"><pivotAreas count="1"><pivotArea type="data" '
            'collapsedLevelsAreSubtotals="1" fieldPosition="0"><references count="2"><reference field="4294967294" '
            'count="1" selected="0"><x v="0"/></reference><reference field="0" count="2"><x v="0"/><x v="1"/></reference></references>'
            '</pivotArea></pivotAreas></conditionalFormat></conditionalFormats>')

    cache_ext = (f'<extLst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><ext '
                 f'uri="{{725AE2AE-9491-48be-B2B4-4EB974FC3084}}" xmlns:x14="{_X14_NS}"><x14:pivotCacheDefinition '
                 'pivotCacheId="1"/></ext></extLst>')

    old_cache = PIVOT_CACHE.replace('ref="A1:B5"', 'ref="G1:H5"').replace('minValue="1" maxValue="4"',
                                                                          'minValue="10" maxValue="40"')
    pivots = PivotBuilder({
        "totals.xml": PIVOT_TABLE.replace("</dataFields>", "</dataFields>" + formats + rule),
        "count.xml": PIVOT_COUNT,
        "last_year.xml": PIVOT_TABLE.replace('name="Totals" cacheId="1"', 'name="LastYear" cacheId="2"')
                                    .replace('<location ref="D1:E4"', '<location ref="A1:B4"'),
        "cache.xml": PIVOT_CACHE, "cache_records.xml": PIVOT_RECORDS,
        "old.xml": old_cache, "old_records.xml": re.sub(r'<n v="(\d)"', r'<n v="\g<1>0"', PIVOT_RECORDS),
    })
    ws.add_pivot(pivots.table({"table": "totals.xml", "cache": "cache", "cacheExtLst": cache_ext}))

    summary = wb.create_sheet("Summary")
    summary["A1"] = "Orders per category (a second pivot table on the same cache)"
    for coord, value in {"A3": "Row Labels", "B3": "Count of Amount", "A4": "Fruit", "B4": 2,
                         "A5": "Veg", "B5": 2, "A6": "Grand Total", "B6": 4}.items():
        summary[coord] = value
    summary.add_pivot(pivots.table({"table": "count.xml", "cache": "cache"}))

    # A second cache: last year's amounts, ten times larger.
    for row, (category, amount) in enumerate(PIVOT_DATA, start=1):
        ws.cell(row, 7, category)
        ws.cell(row, 8, amount if row == 1 else amount * 10)
    last_year = wb.create_sheet("Last year")
    for coord, value in {"A1": "Row Labels", "B1": "Sum of Amount", "A2": "Fruit", "B2": 40,
                         "A3": "Veg", "B3": 60, "A4": "Grand Total", "B4": 100}.items():
        last_year[coord] = value
    last_year.add_pivot(pivots.table({"table": "last_year.xml", "cache": "old"}))
    wb.defined_names["Slicer_Category"] = DefinedName("Slicer_Category", attr_text="#N/A")
    parts = {"xl/slicers/slicer1.xml": SLICER, "xl/slicerCaches/slicerCache1.xml": SLICER_CACHE}
    # The slicer's custom style: a table style for neither tables nor pivot
    # tables, and the slicer elements in the extensions of the styles part
    # (with differential formats of their own).
    line = Side(style="thin", color="FF548235")
    elements = [TableStyleElement(type=kind, dxfId=wb._differential_styles.add(dxf)) for kind, dxf in (
        ("wholeTable", DifferentialStyle(border=Border(left=line, right=line, top=line, bottom=line))),
        ("headerRow", DifferentialStyle(font=Font(bold=True, color="FF375623"))))]
    wb._table_styles = TableStyleList(tableStyle=[TableStyle(name="Fruit slicer", pivot=False, table=False,
                                                             count=len(elements), tableStyleElement=elements)])
    styles_ext = (
        f'<extLst xmlns="{_SML}"><ext uri="{{46F421CA-312F-682f-3DD2-61675219B42D}}" xmlns:x14="{_X14_NS}">'
        '<x14:dxfs count="2"><dxf><font><color rgb="FFFFFFFF"/></font><fill><patternFill><bgColor rgb="FF548235"/>'
        '</patternFill></fill></dxf><dxf><font><color rgb="FF548235"/></font><fill><patternFill><bgColor '
        'rgb="FFE2EFDA"/></patternFill></fill></dxf></x14:dxfs></ext><ext uri="{EB79DEF2-80B8-43e5-95BD-'
        f'54CBDDF9020C}}" xmlns:x14="{_X14_NS}"><x14:slicerStyles defaultSlicerStyle="SlicerStyleLight1">'
        '<x14:slicerStyle name="Fruit slicer"><x14:slicerStyleElements><x14:slicerStyleElement '
        'type="selectedItemWithData" dxfId="0"/><x14:slicerStyleElement type="unselectedItemWithData" dxfId="1"/>'
        '</x14:slicerStyleElements></x14:slicerStyle></x14:slicerStyles></ext></extLst>')
    return wb, {
        "stylesheet_extensions": styles_ext,
        "sheet_extensions": {"Data": [{"type": "slicers", "xml": (
            f'<ext uri="{{A8765BA9-456A-4dab-B4F3-ACF838C121DE}}" xmlns:x14="{_X14_NS}" {_R_NS}>'
            '<x14:slicerList><x14:slicer r:id="rId1"/></x14:slicerList></ext>'),
            "parts": {"rId1": {"type": "http://schemas.microsoft.com/office/2007/relationships/slicer",
                               "file": "slicer.xml", "part": "xl/slicers/slicer1.xml",
                               "contentType": "application/vnd.ms-excel.slicer+xml"}}}]},
        "workbook_extensions": [{"type": "slicers", "xml": (
            f'<ext uri="{{BBE1A952-AA13-448e-AADC-164F8A28A991}}" xmlns:x14="{_X14_NS}" {_R_NS}>'
            '<x14:slicerCaches><x14:slicerCache r:id="rId1"/></x14:slicerCaches></ext>'),
            "parts": {"rId1": {"type": "http://schemas.microsoft.com/office/2007/relationships/slicerCache",
                               "file": "slicerCache.xml", "part": "xl/slicerCaches/slicerCache1.xml",
                               "contentType": "application/vnd.ms-excel.slicerCache+xml"}}}],
        "extension_parts": {"slicer.xml": SLICER.encode(), "slicerCache.xml": SLICER_CACHE.encode()},
        "shapes": {"Data": [{"xml": _slicer_frame()}]},
    }


# ---------------------------------------------------------------------------
# Shapes: openpyxl cannot create them, so their drawing XML (as Excel writes
# it) is added to the saved file.
# ---------------------------------------------------------------------------

_DRAWING_NS = ('xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
               'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
               'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')


def _anchor(start, end, body):
    (col1, row1), (col2, row2) = start, end
    return (f'<xdr:twoCellAnchor {_DRAWING_NS}>'
            f'<xdr:from><xdr:col>{col1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row1}</xdr:row>'
            f'<xdr:rowOff>0</xdr:rowOff></xdr:from>'
            f'<xdr:to><xdr:col>{col2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row2}</xdr:row>'
            f'<xdr:rowOff>0</xdr:rowOff></xdr:to>{body}<xdr:clientData/></xdr:twoCellAnchor>')


def _on_chart(position, size, body):
    """An anchor of a chart sheet, which has no cells."""
    return (f'<xdr:absoluteAnchor {_DRAWING_NS}><xdr:pos x="{position[0]}" y="{position[1]}"/>'
            f'<xdr:ext cx="{size[0]}" cy="{size[1]}"/>{body}<xdr:clientData/></xdr:absoluteAnchor>')


def _shape(shape_id, name, geometry, fill, text=(), text_box=False, offset=(0, 0), size=(0, 0),
           link=None, picture=None):
    paragraphs = "".join(f'<a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>{line}</a:t></a:r></a:p>'
                         for line in text) or '<a:p><a:endParaRPr lang="en-US" sz="1100"/></a:p>'
    text_box_attr = ' txBox="1"' if text_box else ""
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else "<a:noFill/>"
    if picture:
        fill_xml = f'<a:blipFill><a:blip r:embed="{picture}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>'
    link_xml = f'<a:hlinkClick r:id="{link}"/>' if link else ""
    return (f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{shape_id}" name="{name}">{link_xml}'
            f'</xdr:cNvPr>'
            f'<xdr:cNvSpPr{text_box_attr}/></xdr:nvSpPr>'
            f'<xdr:spPr><a:xfrm><a:off x="{offset[0]}" y="{offset[1]}"/><a:ext cx="{size[0]}" cy="{size[1]}"/>'
            f'</a:xfrm><a:prstGeom prst="{geometry}"><a:avLst/></a:prstGeom>{fill_xml}'
            f'<a:ln w="9525"><a:solidFill><a:srgbClr val="305496"/></a:solidFill></a:ln></xdr:spPr>'
            f'<xdr:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="t"/><a:lstStyle/>{paragraphs}</xdr:txBody>'
            f'</xdr:sp>')


_SHAPES_XML = {
    "Diagram": [
        _anchor((0, 1), (2, 7), _shape(9, "Frame 8", "rect", "D9D9D9", text=("Behind the picture",))),
        _anchor((4, 1), (8, 6), _shape(2, "TextBox 1", "rect", None, text_box=True, text=(
            "Text box with two paragraphs.", "Shapes are kept as drawing XML."))),
        _anchor((1, 8), (3, 12), _shape(3, "Rectangle 2", "rect", "DDEBF7", text=("Start",))),
        _anchor((6, 8), (8, 12), _shape(4, "Rounded Rectangle 3", "roundRect", "E2EFDA", text=("Finish",))),
        _anchor((3, 10), (6, 10), (
            '<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="5" name="Straight Arrow Connector 4"/>'
            '<xdr:cNvCxnSpPr><a:stCxn id="3" idx="3"/><a:endCxn id="4" idx="1"/></xdr:cNvCxnSpPr>'
            '</xdr:nvCxnSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm>'
            '<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>'
            '<a:ln w="19050"><a:solidFill><a:srgbClr val="305496"/></a:solidFill><a:tailEnd type="triangle"/>'
            '</a:ln></xdr:spPr></xdr:cxnSp>')),
        _anchor((1, 14), (5, 19), (
            '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="8" name="Group 7"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>'
            '<xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2400000" cy="900000"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="2400000" cy="900000"/></a:xfrm></xdr:grpSpPr>'
            + _shape(6, "Oval 5", "ellipse", "FCE4D6", text=("A",), size=(900000, 900000))
            + _shape(7, "Oval 6", "ellipse", "FFF2CC", text=("B",), offset=(1500000, 0), size=(900000, 900000))
            + '</xdr:grpSp>')),
        _anchor((9, 1), (12, 4), _shape(10, "Link 9", "roundRect", "DDEBF7", text=("Project page",), link="rId1")),
        _anchor((9, 8), (12, 12), _shape(11, "Picture fill 10", "ellipse", None, picture="rId1")),
        _anchor((6, 14), (9, 18), _shape(12, "Rotated 11", "star5", "FFD966", text=("Star",))
                .replace('<a:xfrm>', '<a:xfrm rot="1200000">', 1)
                .replace('</a:ln></xdr:spPr>', '</a:ln><a:effectLst><a:outerShdw blurRad="50800" dist="38100" '
                         'dir="2700000" algn="tl" rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/>'
                         '</a:prstClr></a:outerShdw></a:effectLst></xdr:spPr>', 1)),
        _anchor((12, 21), (16, 25), _shape(13, "Callout 12", "wedgeRectCallout", "FFFFFF", text=(
            "Above the chart,", "below the picture"))),
    ],
    "Notes": [
        _anchor((1, 1), (6, 5), _shape(2, "TextBox 1", "rect", "FFF2CC", text_box=True, text=(
            "A sheet with shapes only:", "the drawing is created on import."))),
        _anchor((1, 6), (4, 8), _shape(3, "Back 2", "roundRect", "DDEBF7", text=("Back to the diagram",),
                                       link="rId1")),
    ],
}


# Relationships and z-order of some shapes (see xlsx2txt.shapes).
_SHAPE_EXTRAS = {
    ("Diagram", 0): {"layer": 0},  # below the chart and the picture
    ("Diagram", 9): {"layer": 1},  # above the chart, below the picture
    ("Diagram", 6): {"rels": {"rId1": {"type": "hyperlink", "target": "https://github.com/click0/xlsx2txt",
                                       "external": True}}},
    ("Diagram", 7): {"rels": {"rId1": {"type": "image", "file": "fill.png"}}},
    ("Notes", 1): {"rels": {"rId1": {"type": "hyperlink", "target": "#Diagram!A1"}}},  # a place in the workbook
}
SHAPES = {
    sheet: [{"xml": xml, **_SHAPE_EXTRAS.get((sheet, number), {})} for number, xml in enumerate(fragments)]
    for sheet, fragments in _SHAPES_XML.items()
}


# Form controls as Excel stores them (see xlsx2txt.controls): a check box
# linked to a cell, a drop-down list filled from a range and a button.
_MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
_X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"'
_XDR = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
_VML_NS = ('xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
           'xmlns:x="urn:schemas-microsoft-com:office:excel"')
# (shape id, name, VML object type, ctrlProp attributes, text, VML client data, (from, to))
FORM_CONTROLS = [
    (1025, "Check Box 1", "Checkbox", 'objectType="CheckBox" checked="Checked" fmlaLink="$B$2" lockText="1" noThreeD="1"',
     "Approved", "<x:FmlaLink>$B$2</x:FmlaLink><x:Checked>1</x:Checked><x:NoThreeD/>", ((3, 1), (5, 2))),
    (1026, "Drop Down 2", "Drop", 'objectType="Drop" dropStyle="combo" dx="22" fmlaLink="$B$3" '
     'fmlaRange="$A$6:$A$8" noThreeD="1" sel="2" val="0"',
     "", "<x:FmlaLink>$B$3</x:FmlaLink><x:FmlaRange>$A$6:$A$8</x:FmlaRange><x:Sel>2</x:Sel>"
     "<x:NoThreeD/><x:Val>0</x:Val><x:DropStyle>Combo</x:DropStyle>", ((3, 2), (5, 3))),
    (1027, "Button 3", "Button", 'objectType="Button" lockText="1"',
     "Recalculate", "<x:TextHAlign>Center</x:TextHAlign><x:TextVAlign>Center</x:TextVAlign>", ((3, 4), (5, 6))),
]


def _form_controls() -> dict:
    controls = []
    props = {}
    vml = [f'<v:shapetype {_VML_NS} id="_x0000_t201" coordsize="21600,21600" o:spt="201" '
           'path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/>'
           '<v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/>'
           '<o:lock v:ext="edit" shapetype="t"/></v:shapetype>']
    for number, (shape_id, name, kind, attrs, text, client, (start, end)) in enumerate(FORM_CONTROLS, start=1):
        rel_id = f"rId{number}"
        props[rel_id] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<formControlPr '
                         f'xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" {attrs}/>')
        frm = "".join(f"<xdr:{k}>{v}</xdr:{k}>" for k, v in
                      (("col", start[0]), ("colOff", 0), ("row", start[1]), ("rowOff", 0)))
        to = "".join(f"<xdr:{k}>{v}</xdr:{k}>" for k, v in
                     (("col", end[0]), ("colOff", 0), ("row", end[1]), ("rowOff", 0)))
        controls.append(f'<mc:AlternateContent {_MC}><mc:Choice Requires="x14"><control shapeId="{shape_id}" '
                        f'r:id="{rel_id}" name="{name}"><controlPr defaultSize="0" autoFill="0" autoLine="0" '
                        f'autoPict="0"><anchor moveWithCells="1"><from>{frm}</from><to>{to}</to></anchor>'
                        "</controlPr></control></mc:Choice></mc:AlternateContent>")
        box = (f'<v:textbox style="mso-direction-alt:auto" o:singleclick="f"><div style="text-align:left">'
               f'<font face="Calibri" size="220" color="auto">{text}</font></div></v:textbox>' if text else "")
        anchor = f"{start[0]}, 0, {start[1]}, 0, {end[0]}, 0, {end[1]}, 0"
        vml.append(f'<v:shape {_VML_NS} id="{name.replace(" ", "_x0020_")}" o:spid="_x0000_s{shape_id}" '
                   f'type="#_x0000_t201" style="position:absolute;margin-left:0;margin-top:0;width:96pt;'
                   f'height:18pt;z-index:{number};mso-wrap-style:tight" filled="f" stroked="f" o:insetmode="auto">'
                   f'<v:path shadowok="t" strokeok="t" fillok="t"/><o:lock v:ext="edit" rotation="t"/>{box}'
                   f'<x:ClientData ObjectType="{kind}"><x:SizeWithCells/><x:Anchor>{anchor}</x:Anchor>'
                   f"<x:AutoFill>False</x:AutoFill>{client}</x:ClientData></v:shape>")
    # An ActiveX check box (properties kept as a property bag, no binary
    # data): its part, the picture Excel shows until it is activated and a
    # VML shape with that picture.
    frm, to = ("".join(f"<xdr:{k}>{v}</xdr:{k}>" for k, v in (("col", c), ("colOff", 0), ("row", r), ("rowOff", 0)))
               for c, r in ((3, 7), (5, 8)))
    controls.append(f'<mc:AlternateContent {_MC}><mc:Choice Requires="x14"><control shapeId="1030" r:id="rId4" '
                    'name="CheckBox1"><controlPr defaultSize="0" autoLine="0" r:id="rId5"><anchor moveWithCells="1">'
                    f"<from>{frm}</from><to>{to}</to></anchor></controlPr></control></mc:Choice><mc:Fallback>"
                    '<control shapeId="1030" r:id="rId4" name="CheckBox1"/></mc:Fallback></mc:AlternateContent>')
    vml.append(f'<v:shape {_VML_NS} id="CheckBox1" o:spid="_x0000_s1030" type="#_x0000_t201" '
               'style="position:absolute;margin-left:0;margin-top:0;width:96pt;height:18pt;z-index:5" stroked="f" '
               'strokecolor="windowText [64]" o:insetmode="auto"><v:imagedata o:relid="rId1" o:title=""/>'
               '<x:ClientData ObjectType="Pict"><x:SizeWithCells/><x:Anchor>3, 0, 7, 0, 5, 0, 8, 0</x:Anchor>'
               "<x:AutoLine>False</x:AutoLine><x:CF>Pict</x:CF><x:AutoPict/></x:ClientData></v:shape>")
    xml = (f'<mc:AlternateContent {_MC} {_X14} {_XDR} '
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
           f'<mc:Choice Requires="x14"><controls>{"".join(controls)}</controls></mc:Choice></mc:AlternateContent>')
    return {"xml": xml, "props": props, "vml": vml, "vmlRels": {"rId1": "activex.png"},
            "rels": {"rId4": {"type": "activeX", "file": "activeX_checkbox.xml"},
                     "rId5": {"type": "image", "file": "activex.png"}}}


ACTIVEX_CHECKBOX = (
    '<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ax:ocx ax:classid="{8BD21D40-EC42-11CE-9E0D-'
    '00AA006002F3}" ax:persistence="persistPropertyBag" xmlns:ax="http://schemas.microsoft.com/office/2006/activeX" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><ax:ocxPr ax:name="DisplayStyle" '
    'ax:value="4"/><ax:ocxPr ax:name="Caption" ax:value="Urgent"/><ax:ocxPr ax:name="Size" ax:value="3387;635"/>'
    '<ax:ocxPr ax:name="FontName" ax:value="Calibri"/><ax:ocxPr ax:name="FontHeight" ax:value="220"/></ax:ocx>'
)


# A SmartArt diagram (a three-step process) as Office stores it: its data,
# layout, style and colors, and the drawing Office caches for it.
_DGM = ('xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"')
_DSP_NS = "http://schemas.microsoft.com/office/drawing/2008/diagram"
_OFFICEART = "urn:microsoft.com/office/officeart/2005/8"
_EMPTY_TEXT = '<dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></dgm:t>'
_STEPS = ["Plan", "Build", "Test"]


def _guid(kind: int, number: int) -> str:
    return f"{{{kind:08d}-0000-4000-8000-{number:012d}}}"


def _smartart() -> tuple[str, dict, dict]:
    """The drawing frame of the diagram, its relationships and its parts."""
    doc = _guid(0, 0)
    points = [f'<dgm:pt modelId="{doc}" type="doc"><dgm:prSet loTypeId="{_OFFICEART}/layout/process1" '
              f'loCatId="process" qsTypeId="{_OFFICEART}/quickstyle/simple1" qsCatId="simple" '
              f'csTypeId="{_OFFICEART}/colors/accent1_2" csCatId="accent1"/><dgm:spPr/>{_EMPTY_TEXT}</dgm:pt>']
    connections = []
    for n, step in enumerate(_STEPS, start=1):
        node, par, cxn, sib = (_guid(k, n) for k in (1, 2, 3, 4))
        points.append(f'<dgm:pt modelId="{node}"><dgm:prSet phldrT="[Text]"/><dgm:spPr/><dgm:t><a:bodyPr/>'
                      f'<a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>{step}</a:t></a:r></a:p></dgm:t></dgm:pt>')
        for kind, point in (("parTrans", par), ("sibTrans", sib)):
            points.append(f'<dgm:pt modelId="{point}" type="{kind}" cxnId="{cxn}"><dgm:prSet/><dgm:spPr/>'
                          f"{_EMPTY_TEXT}</dgm:pt>")
        connections.append(f'<dgm:cxn modelId="{cxn}" srcId="{doc}" destId="{node}" srcOrd="{n - 1}" destOrd="0" '
                           f'parTransId="{par}" sibTransId="{sib}"/>')
    data = (f'{_XML_DECL}<dgm:dataModel {_DGM}><dgm:ptLst>{"".join(points)}</dgm:ptLst>'
            f'<dgm:cxnLst>{"".join(connections)}</dgm:cxnLst><dgm:bg/><dgm:whole/><dgm:extLst>'
            f'<a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt '
            f'xmlns:dsp="{_DSP_NS}" relId="rId5" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/>'
            "</a:ext></dgm:extLst></dgm:dataModel>")
    blip = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:blip=""'
    layout = (f'{_XML_DECL}<dgm:layoutDef {_DGM} uniqueId="{_OFFICEART}/layout/process1"><dgm:title val=""/>'
              '<dgm:desc val=""/><dgm:catLst><dgm:cat type="process" pri="1000"/></dgm:catLst>'
              '<dgm:layoutNode name="Name0"><dgm:varLst><dgm:dir/><dgm:resizeHandles val="exact"/></dgm:varLst>'
              f'<dgm:alg type="lin"/><dgm:shape {blip}><dgm:adjLst/></dgm:shape><dgm:presOf/><dgm:constrLst>'
              '<dgm:constr type="w" for="ch" forName="node" refType="w"/><dgm:constr type="h" for="ch" '
              'forName="node" refType="w" refFor="ch" refForName="node" fact="0.6"/><dgm:constr type="w" for="ch" '
              'forName="sibTrans" refType="w" refFor="ch" refForName="node" fact="0.2"/></dgm:constrLst>'
              '<dgm:ruleLst/><dgm:forEach name="Name1" axis="ch" ptType="node"><dgm:layoutNode name="node">'
              f'<dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst><dgm:alg type="tx"/><dgm:shape type="roundRect" '
              f'{blip}><dgm:adjLst><dgm:adj idx="1" val="0.1"/></dgm:adjLst></dgm:shape><dgm:presOf '
              'axis="desOrSelf" ptType="node"/><dgm:constrLst/><dgm:ruleLst/></dgm:layoutNode><dgm:forEach '
              'name="Name2" axis="followSib" ptType="sibTrans" cnt="1"><dgm:layoutNode name="sibTrans">'
              f'<dgm:alg type="sp"/><dgm:shape {blip}><dgm:adjLst/></dgm:shape><dgm:presOf/><dgm:constrLst/>'
              "<dgm:ruleLst/></dgm:layoutNode></dgm:forEach></dgm:forEach></dgm:layoutNode></dgm:layoutDef>")
    refs = ('<a:lnRef idx="2"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" '
            'b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef>'
            '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>')
    scene = '<dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d>'
    style = (f'{_XML_DECL}<dgm:styleDef {_DGM} uniqueId="{_OFFICEART}/quickstyle/simple1"><dgm:title val=""/>'
             f'<dgm:desc val=""/><dgm:catLst><dgm:cat type="simple" pri="10100"/></dgm:catLst>{scene}'
             f'<dgm:styleLbl name="node1">{scene}<dgm:sp3d/><dgm:txPr/><dgm:style>{refs}</dgm:style>'
             "</dgm:styleLbl></dgm:styleDef>")
    colors = (f'{_XML_DECL}<dgm:colorsDef {_DGM} uniqueId="{_OFFICEART}/colors/accent1_2"><dgm:title val=""/>'
              '<dgm:desc val=""/><dgm:catLst><dgm:cat type="accent1" pri="11200"/></dgm:catLst>'
              '<dgm:styleLbl name="node1"><dgm:fillClrLst meth="repeat"><a:schemeClr val="accent1"/>'
              '</dgm:fillClrLst><dgm:linClrLst meth="repeat"><a:schemeClr val="lt1"/></dgm:linClrLst>'
              '<dgm:effectClrLst/><dgm:txLinClrLst/><dgm:txFillClrLst meth="repeat"><a:schemeClr val="lt1"/>'
              "</dgm:txFillClrLst><dgm:txEffectClrLst/></dgm:styleLbl></dgm:colorsDef>")
    shapes = "".join(
        f'<dsp:sp modelId="{_guid(1, n)}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>'
        f'<dsp:spPr><a:xfrm><a:off x="{(n - 1) * 1600000}" y="300000"/><a:ext cx="1300000" cy="780000"/></a:xfrm>'
        '<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"/></a:solidFill>'
        f'</dsp:spPr><dsp:style>{refs}</dsp:style><dsp:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p>'
        f'<a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1800"/><a:t>{step}</a:t></a:r></a:p></dsp:txBody>'
        "</dsp:sp>" for n, step in enumerate(_STEPS, start=1))
    drawing = (f'{_XML_DECL}<dsp:drawing {_DGM} xmlns:dsp="{_DSP_NS}"><dsp:spTree><dsp:nvGrpSpPr>'
               '<dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>'
               f"{shapes}</dsp:spTree></dsp:drawing>")
    frame = _anchor((1, 2), (8, 8), (
        '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Diagram 1"/>'
        '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
        '</xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">'
        '<dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rId1" r:lo="rId2" '
        'r:qs="rId3" r:cs="rId4"/></a:graphicData></a:graphic></xdr:graphicFrame>'))
    parts = {"data.xml": data, "layout.xml": layout, "quickStyle.xml": style, "colors.xml": colors,
             "drawing.xml": drawing}
    rels = {"rId1": {"type": "diagramData", "file": "data.xml"},
            "rId2": {"type": "diagramLayout", "file": "layout.xml"},
            "rId3": {"type": "diagramQuickStyle", "file": "quickStyle.xml"},
            "rId4": {"type": "diagramColors", "file": "colors.xml"},
            "rId5": {"type": "diagramDrawing", "file": "drawing.xml"}}
    return frame, rels, {name: xml.encode() for name, xml in parts.items()}


def _content_add_in() -> dict:
    """An Office add-in placed on the sheet, with the picture shown by
    applications that do not run add-ins."""
    frame = _anchor((1, 10), (8, 20), (
        f'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
        f'<mc:Choice xmlns:we="{_WE_NS}" Requires="we"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>'
        '<xdr:cNvPr id="3" name="Add-in 1"/><xdr:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/>'
        '</xdr:cNvGraphicFramePr></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
        f'</xdr:xfrm><a:graphic><a:graphicData uri="{_WE_NS}"><we:webextensionref r:id="rId1"/></a:graphicData>'
        '</a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" '
        'name="Add-in 1"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId2"/><a:stretch>'
        '<a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</xdr:spPr></xdr:pic></mc:Fallback></mc:AlternateContent>"))
    return {"xml": frame, "rels": {"rId1": {"type": "webextension", "file": "webextension.xml"},
                                   "rId2": {"type": "image", "file": "add-in.png"}}}


def _docx(text: str) -> bytes:
    """A minimal Word document (to embed as an object)."""
    buffer = io.BytesIO()
    w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as docx:
        for name, xml in [
            ("[Content_Types].xml",
             '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
             '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
             '<Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" '
             'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
             "</Types>"),
            ("_rels/.rels",
             '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
             '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
             'officeDocument" Target="word/document.xml"/></Relationships>'),
            ("word/document.xml", f'<w:document xmlns:w="{w}"><w:body><w:p><w:r><w:t>{text}</w:t></w:r></w:p>'
                                  "</w:body></w:document>"),
        ]:
            docx.writestr(zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0)), xml)
    return buffer.getvalue()


def _ole_object() -> dict:
    """A Word document embedded as an object, as Excel stores it (see
    xlsx2txt.controls): the object and its picture, and a VML shape."""
    anchor = "".join(
        f"<{tag}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row>"
        f"<xdr:rowOff>0</xdr:rowOff></{tag}>" for tag, col, row in (("from", 1, 9), ("to", 3, 14)))
    plain = '<oleObject progId="Word.Document.12" shapeId="1028" r:id="rId1"/>'
    xml = (f'<mc:AlternateContent {_MC} {_X14} {_XDR} '
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
           f'<mc:Choice Requires="x14"><oleObjects><mc:AlternateContent {_MC}><mc:Choice Requires="x14">'
           '<oleObject progId="Word.Document.12" shapeId="1028" r:id="rId1"><objectPr defaultSize="0" r:id="rId2">'
           f'<anchor moveWithCells="1">{anchor}</anchor></objectPr></oleObject></mc:Choice>'
           f"<mc:Fallback>{plain}</mc:Fallback></mc:AlternateContent></oleObjects></mc:Choice>"
           f"<mc:Fallback><oleObjects>{plain}</oleObjects></mc:Fallback></mc:AlternateContent>")
    vml = [f'<v:shapetype {_VML_NS} id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" '
           'path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/><v:formulas>'
           + "".join(f'<v:f eqn="{eqn}"/>' for eqn in (
               "if lineDrawn pixelLineWidth 0", "sum @0 1 0", "sum 0 0 @1", "prod @2 1 2",
               "prod @3 21600 pixelWidth", "prod @3 21600 pixelHeight", "sum @0 0 1", "prod @6 1 2",
               "prod @7 21600 pixelWidth", "sum @8 21600 0", "prod @7 21600 pixelHeight", "sum @10 21600 0"))
           + '</v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
           '<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>',
           f'<v:shape {_VML_NS} id="_x0000_s1028" type="#_x0000_t75" style="position:absolute;margin-left:48pt;'
           'margin-top:135pt;width:96pt;height:75pt;z-index:4"><v:imagedata o:relid="rId1" o:title=""/>'
           '<x:ClientData ObjectType="Pict"><x:SizeWithCells/><x:Anchor>1, 0, 9, 0, 3, 0, 14, 0</x:Anchor>'
           "<x:CF>Pict</x:CF><x:AutoPict/></x:ClientData></v:shape>"]
    return {"xml": xml, "rels": {"rId1": {"type": "package", "file": "minutes.docx"},
                                 "rId2": {"type": "image", "file": "minutes.png"}},
            "vml": vml, "vmlRels": {"rId1": "minutes.png"}}


def shapes() -> tuple[Workbook, dict]:
    """Text box, shapes with text, a connector arrow, a group, a shape behind a
    picture, shapes with hyperlinks (a web page, a place in the workbook), one
    filled with a picture, a rotated shape with a shadow and a callout layered
    between a chart and a picture.
    Sheet "Form": form controls (check box, drop-down list, button), an
    ActiveX check box and an embedded Word document next to a comment, which
    shares their VML drawing. Sheet "Process": a SmartArt diagram and an
    Office add-in."""
    wb = _new_workbook("Shapes")
    ws = wb.active
    ws.title = "Diagram"
    ws["A1"] = "Process"
    ws.add_image(Image(io.BytesIO(_png((48, 84, 150), (48, 48)))), "A3")
    for row, (step, days) in enumerate([("Start", 2), ("Build", 5), ("Test", 3), ("Finish", 1)], start=21):
        ws.cell(row, 1, step)
        ws.cell(row, 2, days)
    chart = BarChart()
    chart.title = "Days per step"
    chart.add_data(Reference(ws, min_col=2, min_row=21, max_row=24))
    chart.set_categories(Reference(ws, min_col=1, min_row=21, max_row=24))
    chart.legend = None
    ws.add_chart(chart, "K20")
    wb.create_sheet("Notes")["A1"] = "See the note"
    form = wb.create_sheet("Form")
    form["A1"] = "Form controls"
    form["A2"], form["B2"] = "Approved", True
    form["A3"], form["B3"] = "Region", 2
    form["A5"] = "Regions"
    for row, region in enumerate(["North", "Centre", "South"], start=6):
        form.cell(row, 1, region)
    form["A1"].comment = Comment("The controls share the legacy drawing with this comment.", "xlsx2txt")
    form["A10"] = "Minutes (embedded Word document)"
    wb.create_sheet("Process")["A1"] = "A SmartArt diagram"
    frame, frame_rels, diagrams = _smartart()
    diagrams["webextension.xml"] = _webextension("{0B6E3F2A-7C1D-4E5F-8A9B-3C2D1E0F4A5B}", "wa000000002")
    return wb, {"shapes": dict(SHAPES, Process=[{"xml": frame, "rels": frame_rels}, _content_add_in()]),
                "diagrams": diagrams,
                "media": {"fill.png": _png((237, 125, 49), (16, 16)),
                          "add-in.png": _png((255, 255, 255), (160, 120)),
                                            "minutes.png": _png((68, 114, 196), (96, 75)),
                                            "activex.png": _png((240, 240, 240), (128, 24))},
                "form_controls": {"Form": _form_controls()},
                "ole_objects": {"Form": _ole_object()},
                "embeddings": {"minutes.docx": _docx("Minutes of the planning meeting"),
                               "activeX_checkbox.xml": ACTIVEX_CHECKBOX.encode()}}


# ---------------------------------------------------------------------------
# Worksheet extensions and threaded comments, as Excel writes them.
# ---------------------------------------------------------------------------

X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"'
XM = 'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"'
DATA_BAR_ID = "{9F0C2E1A-5B7D-4C3E-8A21-6D4F0B9E7C15}"
SPARKLINE_COLORS = "".join(
    f'<x14:{name} rgb="{rgb}"/>' for name, rgb in [
        ("colorSeries", "FF376092"), ("colorNegative", "FFD00000"), ("colorAxis", "FF000000"),
        ("colorMarkers", "FFD00000"), ("colorFirst", "FFD00000"), ("colorLast", "FFD00000"),
        ("colorHigh", "FFD00000"), ("colorLow", "FFD00000"),
    ]
)
EXTENSIONS = [
    {"type": "conditional formatting", "xml": (
        f'<ext uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}" {X14}><x14:conditionalFormattings>'
        f'<x14:conditionalFormatting {XM}><x14:cfRule type="dataBar" id="{DATA_BAR_ID}">'
        '<x14:dataBar minLength="0" maxLength="100" gradient="0" negativeBarColorSameAsPositive="0" '
        'axisPosition="middle"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>'
        '<x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule>'
        '<xm:sqref>F2:F5</xm:sqref></x14:conditionalFormatting>'
        # An icon set that exists only as an extension: custom icons per level.
        f'<x14:conditionalFormatting {XM}><x14:cfRule type="iconSet" priority="2" '
        'id="{9F0C2E1A-5B7D-4C3E-8A21-6D4F0B9E7C16}"><x14:iconSet iconSet="3Stars" custom="1">'
        '<x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo>'
        '<x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo><x14:cfIcon iconSet="3Flags" iconId="0"/>'
        '<x14:cfIcon iconSet="NoIcons" iconId="0"/><x14:cfIcon iconSet="3Stars" iconId="2"/></x14:iconSet>'
        '</x14:cfRule><xm:sqref>E2:E5</xm:sqref></x14:conditionalFormatting>'
        '</x14:conditionalFormattings></ext>')},
    {"type": "data validation", "xml": (
        f'<ext uri="{{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}}" {X14}><x14:dataValidations count="1" {XM}>'
        '<x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1">'
        '<x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>H2:H5</xm:sqref>'
        '</x14:dataValidation></x14:dataValidations></ext>')},
    {"type": "sparklines", "xml": (
        f'<ext uri="{{05C60535-1F16-4fd2-B633-F4F36F0B64E0}}" {X14}><x14:sparklineGroups {XM}>'
        f'<x14:sparklineGroup lineWeight="1.5" displayEmptyCellsAs="gap" markers="1">{SPARKLINE_COLORS}<x14:sparklines>'
        + "".join(f"<x14:sparkline><xm:f>Sales!B{row}:E{row}</xm:f><xm:sqref>G{row}</xm:sqref></x14:sparkline>"
                  for row in range(2, 6))
        + '</x14:sparklines></x14:sparklineGroup>'
        f'<x14:sparklineGroup type="column" negative="1" high="1" displayEmptyCellsAs="gap">{SPARKLINE_COLORS}'
        '<x14:sparklines><x14:sparkline><xm:f>Sales!F2:F5</xm:f><xm:sqref>F7</xm:sqref></x14:sparkline>'
        '</x14:sparklines></x14:sparklineGroup>'
        f'<x14:sparklineGroup type="stacked" negative="1" displayEmptyCellsAs="gap">{SPARKLINE_COLORS}'
        '<x14:sparklines><x14:sparkline><xm:f>Sales!F2:F5</xm:f><xm:sqref>F8</xm:sqref></x14:sparkline>'
        '</x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext>')},
]
PERSONS = [
    {"displayName": "Olena Koval", "id": "{4B1E7C2A-0D3F-4A5B-9C6D-7E8F9A0B1C2D}",
     "userId": "olena@example.com", "providerId": "None"},
    {"displayName": "Taras Melnyk", "id": "{5C2F8D3B-1E4A-4B6C-8D7E-9F0A1B2C3D4E}",
     "userId": "taras@example.com", "providerId": "None"},
]
THREAD_ID = "{6D3A9E4C-2F5B-4C7D-9E8F-0A1B2C3D4E5F}"
THREADS = [
    {"ref": "A3", "id": THREAD_ID, "personId": PERSONS[0]["id"], "dT": "2026-01-01T12:00:00.00",
     "text": "Is Q4 final?"},
    {"ref": "A3", "id": "{7E4B0F5D-3A6C-4D8E-8F9A-1B2C3D4E5F60}", "parentId": THREAD_ID,
     "personId": PERSONS[1]["id"], "dT": "2026-01-02T09:30:00.00", "text": "Yes, checked twice."},
    {"ref": "E4", "id": "{8F5C1A6E-4B7D-4E9F-9A0B-2C3D4E5F6071}", "personId": PERSONS[1]["id"],
     "dT": "2026-01-03T11:00:00.00", "done": "1", "text": "@Olena Koval East grew again, please check Q4",
     "xml": (f'<mentions xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">'
             f'<mention mentionpersonId="{PERSONS[0]["id"]}" '
             'mentionId="{9A6D2B7F-5C8E-4FA0-8B1C-3D4E5F607182}" startIndex="0" length="12"/></mentions>')},
]
LEGACY_NOTE = (
    "[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits "
    "to it will get removed if the file is opened in a newer version of Excel. Learn more: "
    "https://go.microsoft.com/fwlink/?linkid=870924\n\nComment:\n    Is Q4 final?\nReply:\n    Yes, checked twice."
)


# Cell metadata as Excel writes it for dynamic array formulas.
DYNAMIC_ARRAY_METADATA = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
    '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" '
    'pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" '
    'coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst>'
    '<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>'
    '</ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>'
    '</metadata>'
)


# Two views of the sheet (View > Sheet View in Excel 365), each with its own
# filter or order of the rows: a part of the sheet that names the sheet's
# filter by its id.
_SALES_FILTER = {"id": "{00000000-0001-0000-0000-000000000000}", "autoFilter": "{5B1D7A10-6C2E-4F3B-8A4D-1E2F3A4B5C6D}"}
SHEET_VIEWS = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<namedSheetViews xmlns="http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews" \
xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">\
<namedSheetView name="North and East" id="{{0C6A7B5E-2D41-4B7E-9C3F-7A8B9C0D1E2F}}">\
<nsvFilter filterId="{_SALES_FILTER['autoFilter']}" ref="A1:H5" tableId="0"><columnFilter colId="0"><filter colId="0">\
<x:filters><x:filter val="East"/><x:filter val="North"/></x:filters></filter></columnFilter></nsvFilter></namedSheetView>\
<namedSheetView name="Best quarter first" id="{{4E5F6071-8293-4A4B-B5C6-D7E8F9001122}}">\
<nsvFilter filterId="{_SALES_FILTER['autoFilter']}" ref="A1:H5" tableId="0"><sortRules><sortRule colId="4">\
<sortCondition descending="1" ref="E1:E5"/></sortRule></sortRules></nsvFilter></namedSheetView></namedSheetViews>
"""


def extensions() -> tuple[Workbook, dict]:
    """Sparklines, a data bar with extended options, a drop-down list from
    another sheet, a threaded comment with a reply, a dynamic array formula,
    a switched-off error check and named sheet views."""
    wb = _new_workbook("Extensions")
    ws = wb.active
    ws.title = "Sales"
    _header(ws, ["Region", "Q1", "Q2", "Q3", "Q4", "Change", "Trend", "Status"])
    for row, (region, *quarters) in enumerate([
        ("North", 120, 135, 128, 160), ("South", 90, 85, 70, 65),
        ("East", 60, 75, 95, 110), ("West", 140, 120, 150, 145),
    ], start=2):
        ws.append([region, *quarters, None, None, "Open"])
        ws[f"F{row}"] = f"=E{row}-B{row}"
    for column, width in zip("ABCDEFGH", (12, 8, 8, 8, 8, 10, 16, 12)):
        ws.column_dimensions[column].width = width
    ws.conditional_formatting.add("F2:F5", DataBarRule(start_type="min", end_type="max", color="FF638EC6"))
    ws["A3"].comment = Comment(LEGACY_NOTE, f"tc={THREAD_ID}")
    ws["E4"].comment = Comment("[Threaded comment]\n\nComment:\n    @Olena Koval East grew again, please check Q4",
                               "tc={8F5C1A6E-4B7D-4E9F-9A0B-2C3D4E5F6071}")
    ws["A7"], ws["A8"] = "Change (columns)", "Change (win/loss)"
    ws["J1"], ws["K1"] = "Sorted", "Code"
    ws["J2"] = ArrayFormula("J2:J5", "=_xlfn._xlws.SORT(A2:A5)")
    for row, region in enumerate(sorted(["North", "South", "East", "West"]), start=2):
        if row > 2:
            ws[f"J{row}"] = region  # the spilled values Excel stores
    ws.auto_filter.ref = "A1:H5"
    ws["K2"] = "0042"  # a number stored as text; its error check is switched off
    lists = wb.create_sheet("Lists")
    for value in ("Open", "In progress", "Done"):
        lists.append([value])
    return wb, {
        "sheet_extensions": {"Sales": EXTENSIONS},
        "cf_ids": {"Sales": {"F2:F5#1": DATA_BAR_ID}},
        "sheet_threads": {"Sales": THREADS},
        "persons": PERSONS,
        "cell_metadata": {"Sales": {"J2": {"cm": 1}}},
        "metadata": DYNAMIC_ARRAY_METADATA,
        "sheet_elements": {"Sales": ['<ignoredErrors><ignoredError sqref="K2" numberStoredAsText="1"/></ignoredErrors>']},
        "kept_parts": {"sheet:Sales": [{
            "type": "http://schemas.microsoft.com/office/2019/04/relationships/namedSheetView",
            "file": "namedSheetView.xml", "part": "xl/namedSheetViews/namedSheetView1.xml",
            "contentType": "application/vnd.ms-excel.namedsheetviews+xml"}]},
        "part_files": {"namedSheetView.xml": SHEET_VIEWS.encode()},
        "filter_ids": {"Sales": _SALES_FILTER},
    }


def complex_report() -> Workbook:
    """A small sales report: merged title, bold headers, formulas with a total,
    column widths and a taller title row (the file the CLI tests use)."""
    wb = _new_workbook("Complex")
    ws = wb.active
    ws.title = "Data"
    ws.merge_cells("A1:D1")
    ws["A1"] = "Sales Report Q1 2025"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A1"].alignment = Alignment(horizontal="center")
    for column, title in zip("ABCD", ("Product", "Quantity", "Price", "Total")):
        ws[f"{column}2"] = title
        ws[f"{column}2"].font = Font(bold=True)
    for row, (product, quantity, price) in enumerate([("Widget", 100, 9.99), ("Gadget", 50, 19.99),
                                                      ("Gizmo", 75, 14.99)], start=3):
        ws[f"A{row}"], ws[f"B{row}"], ws[f"C{row}"] = product, quantity, price
        ws[f"D{row}"] = f"=B{row}*C{row}"
    ws["A6"] = "Total"
    ws["A6"].font = Font(bold=True)
    ws["D6"] = "=SUM(D3:D5)"
    ws["D6"].font = Font(bold=True)
    for column, width in zip("ABCD", (15, 10, 10, 12)):
        ws.column_dimensions[column].width = width
    ws.row_dimensions[1].height = 25
    return wb


# An Excel 5 dialog: the frame, a text and an OK button, as VML shapes.
_VML_NS = ('xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
           'xmlns:x="urn:schemas-microsoft-com:office:excel"')
DIALOG_VML = f"""<xml {_VML_NS}>
 <o:shapelayout v:ext="edit">
  <o:idmap v:ext="edit" data="1"/>
 </o:shapelayout><v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201"
  path="m,l,21600r21600,l21600,xe">
  <v:stroke joinstyle="miter"/>
  <v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/>
  <o:lock v:ext="edit" shapetype="t"/>
 </v:shapetype><v:shape id="_x0000_s1025" type="#_x0000_t201" style='position:absolute;
  margin-left:12pt;margin-top:12pt;width:240pt;height:96pt;z-index:1' filled="f"
  stroked="f" o:insetmode="auto">
  <v:textbox o:singleclick="f">
   <div style='text-align:left'><font face="Segoe UI" size="180" color="auto">Greeting</font></div>
  </v:textbox>
  <x:ClientData ObjectType="Dialog">
   <x:Anchor>
    1, 0, 2, 0, 41, 0, 20, 0</x:Anchor>
   <x:AutoFill>False</x:AutoFill>
  </x:ClientData>
 </v:shape><v:shape id="_x0000_s1026" type="#_x0000_t201" style='position:absolute;
  margin-left:30pt;margin-top:40pt;width:160pt;height:20pt;z-index:2' filled="f"
  stroked="f" o:insetmode="auto">
  <v:textbox o:singleclick="f">
   <div style='text-align:left'><font face="Segoe UI" size="180" color="auto">Hello from a dialog sheet</font></div>
  </v:textbox>
  <x:ClientData ObjectType="Label">
   <x:Anchor>
    4, 0, 8, 0, 30, 0, 12, 0</x:Anchor>
   <x:AutoFill>False</x:AutoFill>
  </x:ClientData>
 </v:shape><v:shape id="_x0000_s1027" type="#_x0000_t201" style='position:absolute;
  margin-left:190pt;margin-top:70pt;width:50pt;height:20pt;z-index:3' o:button="t"
  fillcolor="buttonFace [67]" strokecolor="windowText [64]" o:insetmode="auto">
  <v:fill color2="buttonFace [67]" o:detectmouseclick="t"/>
  <v:textbox o:singleclick="f">
   <div style='text-align:center'><font face="Segoe UI" size="180" color="auto">OK</font></div>
  </v:textbox>
  <x:ClientData ObjectType="Button">
   <x:Anchor>
    32, 0, 14, 0, 40, 0, 18, 0</x:Anchor>
   <x:Default/>
   <x:Dismiss/>
   <x:AutoFill>False</x:AutoFill>
   <x:TextHAlign>Center</x:TextHAlign>
   <x:TextVAlign>Center</x:TextVAlign>
  </x:ClientData>
 </v:shape></xml>
"""


# A button running the macro, as XlsxWriter and older Excel write it: a VML
# shape only, without <controls>.
_VML = ('xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
        'xmlns:x="urn:schemas-microsoft-com:office:excel"')
GREETING_BUTTON = [
    f'<v:shapetype {_VML} id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe">'
    '<v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" '
    'o:connecttype="rect"/><o:lock v:ext="edit" shapetype="t"/></v:shapetype>',
    f'<v:shape {_VML} id="_x0000_s1025" type="#_x0000_t201" style="position:absolute;margin-left:12pt;'
    'margin-top:30pt;width:96pt;height:24pt;z-index:1;mso-wrap-style:tight" o:button="t" '
    'fillcolor="buttonFace [67]" strokecolor="windowText [64]" o:insetmode="auto"><v:fill color2="buttonFace [67]" '
    'o:detectmouseclick="t"/><o:lock v:ext="edit" rotation="t"/><v:textbox style="mso-direction-alt:auto" '
    'o:singleclick="f"><div style="text-align:center"><font face="Calibri" size="220" color="#000000">Greeting'
    '</font></div></v:textbox><x:ClientData ObjectType="Button"><x:Anchor>0, 16, 2, 0, 1, 64, 3, 12</x:Anchor>'
    '<x:PrintObject>False</x:PrintObject><x:AutoFill>False</x:AutoFill><x:FmlaMacro>Greeting</x:FmlaMacro>'
    '<x:TextHAlign>Center</x:TextHAlign><x:TextVAlign>Center</x:TextVAlign></x:ClientData></v:shape>',
]


def macro_sheet() -> tuple[Workbook, dict]:
    """An Excel 4.0 macro sheet next to a worksheet, in a macro-enabled
    workbook without VBA: the macro shows a message, its name runs it with
    Ctrl+Shift+G or the button on the first sheet (a VML shape without
    <controls>, as XlsxWriter writes it). An Excel 5 dialog sheet with a text
    and an OK button."""
    wb = _new_workbook("Macro sheet")
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = "Press Ctrl+Shift+G (or run the macro Greeting) to see a message."
    ws.column_dimensions["A"].width = 60
    macro = wb.create_sheet("Macro1")
    macro.sheet_view.showFormulas = True
    macro.column_dimensions["A"].width = 50
    macro["A1"] = "Greeting"
    macro["A2"] = '=ALERT("Hello from an Excel 4.0 macro sheet",2)'
    macro["A3"] = "=RETURN()"
    wb.defined_names["Greeting"] = DefinedName("Greeting", attr_text="Macro1!$A$2", xlm=True, shortcutKey="G",
                                               comment="Shows a message")
    dialog = wb.create_sheet("Dialog1")
    for name in ("showRowColHeaders", "showZeros", "showOutlineSymbols"):
        setattr(dialog.sheet_view, name, False)
    dialog.sheet_format.defaultColWidth = 1
    dialog.sheet_format.defaultRowHeight = 5.25
    dialog.sheet_format.customHeight = True
    dialog.protection.sheet = True
    legacy = ('<legacyDrawing xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
              f'xmlns:r="{_OFFICE_RELS}" r:id="rId1"/>')
    vml = {"rId1": {"type": f"{_OFFICE_RELS}/vmlDrawing", "file": "dialog.vml", "part": "xl/drawings/vmlDrawing1.vml",
                    "contentType": "application/vnd.openxmlformats-officedocument.vmlDrawing"}}
    return wb, {"sheet_kinds": {"Macro1": "macrosheet", "Dialog1": "dialogsheet"}, "macro_enabled_workbook": True,
                "vml_shapes": {"Data": {"vml": GREETING_BUTTON}},
                "linked_elements": {"Dialog1": [{"xml": legacy, "parts": vml}]},
                "extension_parts": {"dialog.vml": DIALOG_VML.encode()}}


EXAMPLES = {
    "01-basic-data": basic_data,
    "02-styles": styles,
    "03-formulas": formulas,
    "04-images-charts": images_and_charts,
    "05-rich-text": rich_text,
    "06-workbook-features": workbook_features,
    "07-pivot-table": pivot_table,
    "08-shapes": shapes,
    "09-extensions": extensions,
    "10-complex": complex_report,
    "11-macro-sheet": macro_sheet,
}


# ---------------------------------------------------------------------------
# Saving
# ---------------------------------------------------------------------------

_MODIFIED = re.compile(rb"<dcterms:modified([^>]*)>[^<]*</dcterms:modified>")


def save_deterministic(wb: Workbook, path: Path, patches: dict | None = None) -> None:
    """Save reproducibly: openpyxl stamps the document and zip entries with 'now'."""
    from xlsx2txt.package import patch_package

    wb.save(path)
    if patches:
        patch_package(path, **patches)
    buffer = io.BytesIO(path.read_bytes())
    stamp = FIXED_DATE.strftime("%Y-%m-%dT%H:%M:%SZ").encode()
    source = zipfile.ZipFile(io.BytesIO(buffer.getvalue()))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as target:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename == "docProps/core.xml":
                data = _MODIFIED.sub(lambda m: b"<dcterms:modified" + m.group(1) + b">" + stamp
                                     + b"</dcterms:modified>", data)
            info = zipfile.ZipInfo(item.filename, date_time=(1980, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            target.writestr(info, data)


def generate(target_dir: Path = EXAMPLES_DIR, export: bool = True) -> list:
    """Write every example workbook (and its export) into ``target_dir``."""
    from xlsx2txt import export_xlsx

    written = []
    for name, build in EXAMPLES.items():
        built = build()
        # Builders return the workbook, or the workbook and what to add to the
        # saved file that openpyxl cannot write (see xlsx2txt.package.patch_package).
        wb, patches = built if isinstance(built, tuple) else (built, None)
        path = target_dir / f"{name}.{'xlsm' if (patches or {}).get('macro_enabled_workbook') else 'xlsx'}"
        save_deterministic(wb, path, patches)
        written.append(path)
        if export:
            export_xlsx(path, target_dir / name, force=True)
    return written


if __name__ == "__main__":
    sys.path.insert(0, str(EXAMPLES_DIR.parent))
    for written_path in generate():
        print(f"{written_path.relative_to(EXAMPLES_DIR.parent)} -> {written_path.stem}/")
