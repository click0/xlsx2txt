"""Values the file format has and the round trip lost, or that made a workbook
unreadable: found by writing a file for every attribute and element of the
schema."""

import re
import zipfile

import pytest
from openpyxl import Workbook

from xlsx2txt import diff_models, export_model, import_model
from xlsx2txt.compare import validate_model
from xlsx2txt.converter import roundtrip_diff
from xlsx2txt.text import render_text

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
SHEET = "xl/worksheets/sheet1.xml"


def _edit(path, changes):
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    for part, change in changes.items():
        before = parts[part].decode()
        after = change(before)
        assert after != before, part
        parts[part] = after.encode()
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def _part(path, name):
    with zipfile.ZipFile(path) as archive:
        return archive.read(name).decode()


@pytest.fixture
def book(tmp_path):
    path = tmp_path / "book.xlsx"
    wb = Workbook()
    ws = wb.active
    for row in range(1, 5):
        ws.append([row, f"text {row}"])
    wb.save(path)
    return path


def _restored(path):
    model = export_model(path)
    assert roundtrip_diff(model) == []
    assert validate_model(model) == []
    target = path.with_name("restored.xlsx")
    import_model(model, target)
    return model, target


def test_shown_phonetic_guides(book):
    """Whether furigana is shown (ph of cells and rows, phonetic of columns):
    lost, and a column with it made the workbook unreadable."""
    _edit(book, {SHEET: lambda xml: re.sub(r'<c r="B2"', '<c r="B2" ph="1"', xml.replace(
        "<sheetData>", '<cols><col min="2" max="2" width="20" customWidth="1" phonetic="1"/></cols><sheetData>')
        .replace('<row r="3"', '<row r="3" ph="1"'))})
    model, restored = _restored(book)
    sheet = model["sheets"][0]
    assert sheet["cells"]["B2"] == {"v": "text 2", "t": "s", "showPhonetic": True}
    assert sheet["dimensions"] == {"columns": {"B": {"width": 20.0, "showPhonetic": True}},
                                   "rows": {"3": {"showPhonetic": True}}}
    xml = _part(restored, SHEET)
    assert re.search(r'<c r="B2"[^>]* ph="1"', xml) and len(re.findall(r'\bph="1"', xml)) == 2
    assert re.search(r'<col [^>]*phonetic="1"', xml)
    changed = export_model(book)
    del changed["sheets"][0]["cells"]["B2"]["showPhonetic"]
    assert len(diff_models(model, changed)) == 1


def test_phonetic_properties_of_a_font_that_is_not_there(book):
    """<phoneticPr> was written without its required font: the restored
    workbook could not be read."""
    _edit(book, {SHEET: lambda xml: re.sub(
        r'<c r="B1"[^>]*>.*?</c>', '<c r="B1" t="inlineStr"><is><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh>'
        '<phoneticPr fontId="99" type="Hiragana"/></is></c>', xml, count=1)})
    import_model(export_model(book), book.with_name("restored.xlsx"))
    assert '<phoneticPr fontId="0" type="Hiragana"/>' in _part(book.with_name("restored.xlsx"), SHEET)
    assert export_model(book.with_name("restored.xlsx"))["sheets"][0]["cells"]["B1"]["phonetic"]["type"] == "Hiragana"


RULE = ('<conditionalFormatting {}sqref="A1:A4"><cfRule type="cellIs" {}priority="{}" operator="greaterThan">'
        '<formula>2</formula></cfRule></conditionalFormatting>')


def test_rules_of_a_pivot_table(book):
    """Which rules are a pivot table's: two blocks over the same cells, one of them."""
    _edit(book, {SHEET: lambda xml: xml.replace("<pageMargins", RULE.format('pivot="1" ', "", 1) + RULE.format("", "", 2)
                                                + "<pageMargins")})
    model, restored = _restored(book)
    assert [(b["range"], b.get("pivot"), len(b["rules"])) for b in model["sheets"][0]["conditionalFormatting"]] \
        == [("A1:A4", True, 1), ("A1:A4", None, 1)]
    assert _part(restored, SHEET).count('pivot="1"') == 1


def test_a_rule_with_a_format_the_workbook_does_not_have(book):
    _edit(book, {SHEET: lambda xml: xml.replace("<pageMargins", RULE.format("", 'dxfId="7" ', 1) + "<pageMargins")})
    model, _ = _restored(book)
    assert "dxf" not in model["sheets"][0]["conditionalFormatting"][0]["rules"][0]
    assert any("dxfId='7' cannot be read" in warning for warning in model["manifest"]["warnings"])


def test_settings_of_the_data_validations(book):
    """Input messages switched off for the whole sheet, and where they appear."""
    _edit(book, {SHEET: lambda xml: xml.replace("<pageMargins", (
        '<dataValidations count="1" disablePrompts="1" xWindow="300" yWindow="200"><dataValidation type="whole" '
        'sqref="A1"><formula1>1</formula1><formula2>5</formula2></dataValidation></dataValidations><pageMargins'))})
    model, restored = _restored(book)
    assert model["sheets"][0]["dataValidationSettings"] == {"disablePrompts": True, "xWindow": 300, "yWindow": 200}
    tag = re.search(r"<dataValidations[^>]*>", _part(restored, SHEET)).group(0)
    assert all(text in tag for text in ('disablePrompts="1"', 'xWindow="300"', 'yWindow="200"'))


def test_start_and_end_borders_and_outline_styles(book):
    """Borders by the direction of the sheet (<start>, <end>) and the level of
    an outline style."""
    _edit(book, {
        "xl/styles.xml": lambda xml: re.sub(r"<borders.*?</borders>", (
            '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>'
            '<start style="thin"><color rgb="FF112233"/></start><end style="double"/></border></borders>'), re.sub(
            r"<cellXfs.*?</cellXfs>", '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0"/></cellXfs>', re.sub(
                r"<cellStyleXfs.*?</cellStyleXfs>", '<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" '
                'borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>', re.sub(
                    r"<cellStyles.*?</cellStyles>", '<cellStyles count="2"><cellStyle name="Normal" xfId="0" '
                    'builtinId="0"/><cellStyle name="RowLevel_3" xfId="1" builtinId="1" iLevel="2"/></cellStyles>',
                    xml, flags=re.S), flags=re.S), flags=re.S), flags=re.S),
        SHEET: lambda xml: xml.replace('<c r="A1"', '<c r="A1" s="1"')})
    model, restored = _restored(book)
    assert {"start": {"style": "thin", "color": "FF112233"}, "end": {"style": "double"}} in model["styles"]["borders"]
    assert model["styles"]["namedStyles"][-1]["iLevel"] == 2
    styles = _part(restored, "xl/styles.xml")
    assert re.search(r'<start style="thin"><color rgb="FF112233" ?/></start><end style="double" ?/>', styles)
    assert re.search(r'<cellStyle [^>]*iLevel="2"', styles)


def test_names_and_colors_that_are_optional(book):
    """A group of functions without a name, a palette color without a value."""
    _edit(book, {
        "xl/workbook.xml": lambda xml: xml.replace(
            "</sheets>", '</sheets><functionGroups builtInGroupCount="17"><functionGroup/></functionGroups>'),
        "xl/styles.xml": lambda xml: xml.replace(
            "</styleSheet>", "<colors><indexedColors><rgbColor/><rgbColor rgb=\"FFABCDEF\"/></indexedColors></colors>"
            "</styleSheet>")})
    _, restored = _restored(book)
    assert "<functionGroup/>" in _part(restored, "xl/workbook.xml")
    assert "FFABCDEF" in _part(restored, "xl/styles.xml")


@pytest.mark.parametrize("cell, record, expected", [
    ("<v>NaN</v>", {"v": "NaN", "t": "s"}, "is not a number"),
    ("<v>1,5</v>", {"v": "1,5", "t": "s"}, "is not a number"),
    ("<v>1E400</v>", {"v": "1E400", "t": "s"}, "is not a number"),
    ("<f>1/3</f><v>INF</v>", {"t": "f", "f": "=1/3", "v": "INF", "vt": "s"}, "is not a number"),
    ('t="b"<v>yes</v>', {"v": "yes", "t": "s"}, "is not a boolean"),
    ('t="d"<v>tomorrow</v>', {"v": "tomorrow", "t": "s"}, "is not a date"),
    ('t="s"<v>9999</v>', None, "is not the number of a shared string"),
])
def test_values_that_are_not_of_the_type_of_their_cell(book, cell, record, expected):
    """Some programs write <v>NaN</v>: the workbook could not be read at all."""
    kind, value = re.fullmatch(r'(t="\w")?(.*)', cell).groups()
    _edit(book, {SHEET: lambda xml: re.sub(r'<c r="A2"[^>]*>.*?</c>', f'<c r="A2" {kind or ""}>{value}</c>', xml)})
    model, _ = _restored(book)
    assert model["sheets"][0]["cells"].get("A2") == record
    assert model["sheets"][0]["cells"]["A3"] == {"v": 3, "t": "n"}
    assert [w for w in model["manifest"]["warnings"] if "Cell A2" in w and expected in w]


def test_a_workbook_openpyxl_cannot_read_says_why(book):
    """It said "could not read stylesheet from None. (...) Please see the exception for more details."."""
    _edit(book, {"xl/styles.xml": lambda xml: re.sub(
        r"<fills.*?</fills>", '<fills count="1"><fill><gradientFill><stop position="1.5"><color rgb="FF000000"/></stop>'
        "</gradientFill></fill></fills>", xml, flags=re.S)})
    with pytest.raises(ValueError, match=r"cannot be read \(openpyxl could not read stylesheet\): Max value is 1"):
        export_model(book)


def test_custom_views_of_a_chart_sheet(tmp_path):
    """A custom view of a chart sheet at 100% (no scale) made the workbook unreadable."""
    path = tmp_path / "chart.xlsx"
    wb = Workbook()
    wb.create_chartsheet("Chart")
    wb.save(path)
    view = '<customSheetView guid="{0B2C8A5B-6D5C-4F0E-9B0A-000000000001}" zoomToFit="1"/>'
    part = "xl/chartsheets/sheet1.xml"
    _edit(path, {part: lambda xml: re.sub(r"(<sheetViews.*?</sheetViews>)", rf"\1<customSheetViews>{view}"
                                          "</customSheetViews>", xml, flags=re.S)})
    _, restored = _restored(path)
    assert view in _part(restored, part)
    assert "Chart" in render_text(export_model(path))


def test_hidden_objects_and_windows_without_settings(book):
    """All objects hidden (Ctrl+6) came back shown; of several windows with
    nothing set one was left, and the sheets referred to the others."""
    _edit(book, {
        "xl/workbook.xml": lambda xml: re.sub(r"<workbookPr[^>]*/>", '<workbookPr showObjects="none"/>', re.sub(
            r"<bookViews>.*?</bookViews>", "<bookViews><workbookView/><workbookView/></bookViews>", xml)),
        SHEET: lambda xml: xml.replace("</sheetViews>", '<sheetView workbookViewId="1"/></sheetViews>')})
    model, restored = _restored(book)
    assert model["workbook"]["settings"] == {"showObjects": "none"}
    xml = _part(restored, "xl/workbook.xml")
    assert 'showObjects="none"' in xml and xml.count("<workbookView ") == 2


def test_numbers_that_are_not_finite(book):
    """"1e309" is infinite: the export had Infinity, which is no JSON and could not be imported."""
    _edit(book, {SHEET: lambda xml: re.sub(r'<pageMargins left="[^"]*"', '<pageMargins left="1e309"', xml.replace(
        "<sheetData>", '<cols><col min="2" max="2" width="1e309"/></cols><sheetData>').replace(
        '<row r="1"', '<row r="1" ht="1e309" customHeight="1"'))})
    model, _ = _restored(book)
    assert "inf" not in repr(model["sheets"]).lower()
    assert sum("not a finite number" in w for w in model["manifest"]["warnings"]) == 3


def test_a_drawing_linked_twice(tmp_path):
    from pathlib import Path

    source = tmp_path / "shapes.xlsx"
    source.write_bytes((Path(__file__).resolve().parent.parent / "examples" / "08-shapes.xlsx").read_bytes())
    before = export_model(source)
    _edit(source, {"xl/worksheets/_rels/sheet1.xml.rels": lambda xml: re.sub(
        r'(<Relationship [^>]*drawing1\.xml"[^>]*/>)', lambda m: m.group(1) + m.group(1).replace("rId1", "rId99"), xml)})
    assert diff_models(before, export_model(source)) == []


def test_two_tables_with_one_id(tmp_path):
    """Excel does not open such a workbook; the second table gets an id of its own, at export already."""
    from pathlib import Path

    source = tmp_path / "tables.xlsx"
    source.write_bytes((Path(__file__).resolve().parent.parent / "examples" / "03-formulas.xlsx").read_bytes())
    _edit(source, {"xl/tables/table2.xml": lambda xml: xml.replace('id="2"', 'id="1"', 1)})
    model, restored = _restored(source)
    ids = [re.search(r'\bid="(\d+)"', xml).group(1) for sheet in model["sheets"] for xml in sheet.get("tables", [])]
    assert sorted(ids) == ["1", "2"]


def test_an_encoding_that_does_not_exist(book):
    """A part that names an encoding there is none of is read as UTF-8; in a model it is an error that says where."""
    _edit(book, {SHEET: lambda xml: '<?xml version="1.0" encoding="none"?>' + re.sub(r"^<\?xml.*?\?>\s*", "", xml).replace(
        "text 1", "текст")})
    model, _ = _restored(book)
    assert model["sheets"][0]["cells"]["B1"]["v"] == "текст"
    model["theme"] = '<?xml version="1.0" encoding="none"?>' + re.sub(r"^<\?xml.*?\?>\s*", "", model["theme"])
    with pytest.raises(ValueError, match="theme1.xml"):
        import_model(model, book.with_name("again.xlsx"))


def test_a_number_format_that_is_not_there(book):
    """The cell got the format that took its number: a percentage became a time."""
    _edit(book, {
        "xl/styles.xml": lambda xml: re.sub(r"<cellXfs.*?</cellXfs>", (
            '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" '
            'fillId="0" borderId="0" xfId="0"/><xf numFmtId="170" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'),
            re.sub(r"<numFmts.*?(/>|</numFmts>)", "", xml, count=1, flags=re.S).replace(
                "<fonts", '<numFmts count="1"><numFmt numFmtId="170" formatCode="hh:mm:ss.0"/></numFmts><fonts', 1), flags=re.S),
        SHEET: lambda xml: xml.replace('<c r="A1"', '<c r="A1" s="1"').replace('<c r="A2"', '<c r="A2" s="2"')})
    model, _ = _restored(book)
    assert model["sheets"][0]["cells"]["A1"] == {"v": 1, "t": "n"}
    assert model["sheets"][0]["cells"]["A2"]["t"] != "n"  # a time
    assert any("number formats the workbook does not have (164)" in w for w in model["manifest"]["warnings"])


def test_rules_over_whole_rows_and_columns(book):
    """``A:B`` and ``2:3`` for A1:B1048576 and A2:XFD3, and a column of width 0 that is not hidden."""
    _edit(book, {SHEET: lambda xml: xml.replace("<pageMargins", RULE.format("", "", 1).replace("A1:A4", "A:B $C:$C") + (
        '<dataValidations count="1"><dataValidation type="whole" sqref="2:3"><formula1>1</formula1><formula2>5</formula2>'
        "</dataValidation></dataValidations><pageMargins")).replace(
        "<sheetData>", '<cols><col min="5" max="6" width="0" customWidth="1"/></cols><sheetData>')})
    model, restored = _restored(book)
    sheet = model["sheets"][0]
    assert sheet["conditionalFormatting"][0]["range"] == "A1:B1048576 C1:C1048576"
    assert sheet["dataValidations"][0]["sqref"] == "A2:XFD3"
    assert sheet["dimensions"]["columns"] == {"E": {"width": 0.0, "min": 5, "max": 6}}
    assert re.search(r'<col [^>]*width="0"', _part(restored, SHEET))
