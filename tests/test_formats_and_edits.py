"""Cell formats openpyxl reads or writes wrong, values under merged cells,
and cells written by hand."""

import json
import re
import zipfile
from copy import copy

import pytest
from click.testing import CliRunner
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, NamedStyle, PatternFill, Protection

from xlsx2txt import diff_models, export_model, export_xlsx, import_model
from xlsx2txt.cli import main
from xlsx2txt.compare import validate_model
from xlsx2txt.storage import FormatError, read_model


def _edit(path, part, change):
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts[part] = change(parts[part].decode()).encode()
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def _styles(path):
    with zipfile.ZipFile(path) as archive:
        return archive.read("xl/styles.xml").decode()


def _simple(tmp_path):
    wb = Workbook()
    wb.active["A1"] = 1
    wb.save(tmp_path / "a.xlsx")
    return tmp_path / "a.xlsx"


def _roundtrip(source, tmp_path):
    model = export_model(source)
    import_model(model, tmp_path / "b.xlsx")
    assert diff_models(model, export_model(tmp_path / "b.xlsx"), ignore_cached=True) == []
    return model, tmp_path / "b.xlsx"


# ---------------------------------------------------------------------------
# Formats
# ---------------------------------------------------------------------------

def test_default_format(tmp_path):
    """The first cell format has an alignment, protection, font and fill of
    its own: cells without a format have them."""
    wb = Workbook()
    ws = wb.active
    ws["A1"] = 1
    ws["B1"] = 2
    ws["B1"].font = Font(bold=True)
    ws["C1"] = 3
    ws["C1"].alignment = Alignment(horizontal="left")
    wb.save(tmp_path / "a.xlsx")

    def change(xml):
        xml = re.sub(r"<fonts[^>]*>(.*?)</fonts>", r'<fonts>\1<font><name val="MS Gothic"/><sz val="9"/></font></fonts>',
                     xml, flags=re.S)
        xml = re.sub(r"<fills[^>]*>(.*?)</fills>", r'<fills>\1<fill><patternFill patternType="solid"><fgColor '
                     r'rgb="FFFFFF00"/></patternFill></fill></fills>', xml, flags=re.S)
        first = ('<cellXfs count="3"><xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0"><alignment '
                 'vertical="center"/><protection locked="0"/></xf>')
        return re.sub(r'<cellXfs[^>]*><xf [^>]*/>', first, xml, count=1)
    _edit(tmp_path / "a.xlsx", "xl/styles.xml", change)
    _edit(tmp_path / "a.xlsx", "xl/worksheets/sheet1.xml", lambda xml: xml.replace(  # a font by number
        "<pageMargins", '<phoneticPr fontId="2" type="noConversion"/><pageMargins'))
    model, restored = _roundtrip(tmp_path / "a.xlsx", tmp_path)
    assert model["sheets"][0]["phoneticFont"]["name"] == "MS Gothic"
    assert "s" not in model["sheets"][0]["cells"]["A1"]
    xml = _styles(restored)
    first = re.search(r"<cellXfs[^>]*><xf ([^>]*)>(.*?)</xf>", xml)
    assert '<alignment vertical="center" /><protection locked="0"' in first.group(2)
    # Excel ignores what the first two fills say: the default one is another.
    fill = int(re.search(r'fillId="(\d+)"', first.group(1)).group(1))
    fills = re.findall(r"<fill>.*?</fill>", xml)
    assert fill >= 2 and "FFFFFF00" in fills[fill] and "FFFFFF00" not in fills[0]
    ws = load_workbook(restored).active
    assert ws["A1"].alignment.vertical == "center" and ws["A1"].font.name == "MS Gothic"
    assert ws["B1"].font.b and ws["B1"].alignment.vertical is None  # formats of their own stay
    assert ws["C1"].alignment.horizontal == "left" and ws["C1"].alignment.vertical is None


def test_default_number_format(tmp_path):
    """LibreOffice names "GENERAL" a format of its own; another one of the
    default format stays with the cells."""
    for code, stored in (("GENERAL", "General"), ("0.000", "0.000")):
        source = _simple(tmp_path)
        _edit(source, "xl/styles.xml", lambda xml: re.sub(
            r"(<cellXfs[^>]*><xf )numFmtId=\"0\"", r'\1numFmtId="164"', re.sub(
                r"<numFmts[^>]*/>", f'<numFmts count="1"><numFmt numFmtId="164" formatCode="{code}"/></numFmts>', xml)))
        model, restored = _roundtrip(source, tmp_path)
        assert model["styles"]["cellStyles"][model["sheets"][0]["cells"]["A1"].get("s", 0)]["numFmt"] == stored
        assert load_workbook(restored).active["A1"].number_format == stored


def test_named_styles_after_formats_without_a_name(tmp_path):
    wb = Workbook()
    ws = wb.active
    for number, name in enumerate(("One", "Two", "Three"), 1):
        wb.add_named_style(NamedStyle(name=name, font=Font(size=10 + number)))
        ws.cell(1, number, name).style = name
    ws["D1"] = "none"
    wb.save(tmp_path / "a.xlsx")

    def change(xml):  # a format without a name before "Two", as LibreOffice writes
        formats = re.search(r"<cellStyleXfs[^>]*>(.*?)</cellStyleXfs>", xml, re.S).group(1)
        entries = re.findall(r"<xf [^>]*?/>|<xf [^>]*>.*?</xf>", formats, re.S)
        xml = xml.replace(formats, "".join(entries[:2] + entries[:1] + entries[2:]))
        start = xml.index("<cellXfs")
        return xml[:start] + re.sub(r'xfId="([23])"', lambda m: f'xfId="{int(m.group(1)) + 1}"', xml[start:])
    _edit(tmp_path / "a.xlsx", "xl/styles.xml", change)
    model, restored = _roundtrip(tmp_path / "a.xlsx", tmp_path)
    ws = load_workbook(restored).active
    assert [ws.cell(1, n).style for n in (1, 2, 3, 4)] == ["One", "Two", "Three", "Normal"]


def test_named_styles_of_columns_and_rows(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = 1
    named = NamedStyle(name="Mine", font=Font(bold=True))
    wb.add_named_style(named)
    ws.column_dimensions["C"]._style = copy(named.as_tuple())
    ws.row_dimensions[3]._style = copy(named.as_tuple())
    wb.save(tmp_path / "a.xlsx")
    model, restored = _roundtrip(tmp_path / "a.xlsx", tmp_path)
    wb = load_workbook(restored)
    for dimension in (wb.active.column_dimensions["C"], wb.active.row_dimensions[3]):
        assert wb._named_styles[dimension._style.xfId].name == "Mine"
    del model["styles"]["cellStyles"][model["sheets"][0]["dimensions"]["columns"]["C"]["s"]]["style"]
    assert diff_models(model, export_model(restored), ignore_cached=True)


def test_number_formats_of_some_languages(tmp_path):
    source = _simple(tmp_path)
    _edit(source, "xl/styles.xml", lambda xml: re.sub(r'(<cellXfs[^>]*><xf )numFmtId="0"', r'\1numFmtId="0"', xml).replace(
        "</cellXfs>", '<xf numFmtId="31" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'))
    _edit(source, "xl/worksheets/sheet1.xml", lambda xml: xml.replace('<c r="A1"', '<c r="A1" s="1"', 1))
    model, restored = _roundtrip(source, tmp_path)
    assert model["styles"]["cellStyles"][1]["numFmtId"] == 31
    assert load_workbook(restored).active["A1"]._style.numFmtId == 31


def test_values_under_merged_cells(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "shown"
    ws["B1"] = 5
    ws["A2"] = "=B1*2"
    ws["B2"] = "text"
    ws["C1"].fill = PatternFill("solid", fgColor="FFFF0000")
    ws["D1"] = "=B1+A2"
    ws["A4"] = "alone"
    ws.merge_cells("A1:C2")
    ws.merge_cells("A4:B4")
    wb.save(tmp_path / "a.xlsx")
    model, restored = _roundtrip(tmp_path / "a.xlsx", tmp_path)
    cells = model["sheets"][0]["cells"]
    assert cells["B1"]["v"] == 5 and cells["A2"]["f"] == "=B1*2" and cells["B2"]["v"] == "text"
    assert "B4" not in cells
    with zipfile.ZipFile(restored) as archive:
        xml = archive.read("xl/worksheets/sheet1.xml").decode()
    assert re.search(r'<c r="B1"[^>]*><v>5</v>', xml) and "<f>B1*2</f>" in xml
    assert load_workbook(restored).active.merged_cells.ranges


# ---------------------------------------------------------------------------
# Cells written by hand
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("record, expected", [
    ({"v": 5}, {"v": 5, "t": "n"}),
    ({"v": "text"}, {"v": "text", "t": "s"}),
    ({"v": True}, {"v": True, "t": "b"}),
    ({"v": 1, "t": "b"}, {"v": True, "t": "b"}),
    ({"v": "#N/A"}, {"v": "#N/A", "t": "e"}),
    ({"v": "#SPILL!", "t": "e"}, {"v": "#SPILL!", "t": "e"}),
    ({"f": "=B3*C3"}, {"t": "f", "f": "=B3*C3"}),
    ({"f": "B3*C3"}, {"t": "f", "f": "=B3*C3"}),
    ({"t": "f", "f": "B3*C3"}, {"t": "f", "f": "=B3*C3"}),
    ({"v": "=B3*C3"}, {"t": "f", "f": "=B3*C3"}),
    ({"v": "=B3*C3", "t": "s"}, {"v": "=B3*C3", "t": "s"}),
    ({"t": "f", "f": "SUM(A1:A2)", "fType": "array", "fRef": "B2"},
     {"t": "f", "f": "=SUM(A1:A2)", "fType": "array", "fRef": "B2"}),
])
def test_cells_written_by_hand(tmp_path, record, expected):
    model = export_model(_simple(tmp_path))
    model["sheets"][0]["cells"]["B2"] = record
    assert validate_model(model) == []
    import_model(model, tmp_path / "b.xlsx")
    again = export_model(tmp_path / "b.xlsx")
    assert again["sheets"][0]["cells"]["B2"] == expected
    assert diff_models(model, again, ignore_cached=True) == []


@pytest.mark.parametrize("ref, record, message", [
    ("B2", {"v": "1,5", "t": "n"}, "'1,5' is not a number"),
    ("B2", {"v": True, "t": "n"}, "True is not a number"),
    ("B2", {"v": "yes", "t": "b"}, "not true or false"),
    ("B2", {"v": "x", "t": "text"}, "unknown type 'text'"),
    ("B2", {"v": ["a"], "t": "s"}, "not text"),
    ("B2", {"v": "a\x01", "t": "s"}, "control character"),
    ("B2", {"f": 5}, "the formula is not text"),
    ("XFE1", {"v": 1}, "no such cell"),
    ("A1048577", {"v": 1}, "no such cell"),
])
def test_cells_that_cannot_be_written(tmp_path, ref, record, message):
    model = export_model(_simple(tmp_path))
    model["sheets"][0]["cells"][ref] = record
    with pytest.raises(ValueError, match=re.escape(message)) as error:
        import_model(model, tmp_path / "b.xlsx")
    assert f"[Sheet] {ref}" in str(error.value)
    assert not (tmp_path / "b.xlsx").exists()


@pytest.mark.parametrize("kind, key", [("rows", "0"), ("rows", "1048577"), ("rows", "x"), ("columns", "XFE")])
def test_rows_and_columns_that_do_not_exist(tmp_path, kind, key):
    model = export_model(_simple(tmp_path))
    model["sheets"][0].setdefault("dimensions", {})[kind] = {key: {"hidden": True}}
    with pytest.raises(ValueError, match=f"Excel has no {kind[:-1]}"):
        import_model(model, tmp_path / "b.xlsx")


def test_long_text_and_sheet_names_are_reported(tmp_path):
    """Other programs allow longer text than Excel: it is not cut."""
    model = export_model(_simple(tmp_path))
    model["sheets"][0]["cells"]["B2"] = {"v": "x" * 32768, "t": "s"}
    import_model(model, tmp_path / "b.xlsx")
    again = export_model(tmp_path / "b.xlsx")
    assert len(again["sheets"][0]["cells"]["B2"]["v"]) == 32768
    assert "the text of B2 is longer than Excel allows" in again["manifest"]["warnings"][0]
    for name in ("x" * 32, "a/b", "'quoted'", "a:b"):
        model["sheets"][0]["name"] = name
        assert any("at most 31 characters" in error for error in validate_model(model))


def test_print_area_and_list_written_by_hand(tmp_path):
    model = export_model(_simple(tmp_path))
    model["sheets"][0]["print"] = {"area": "OFFSET(A1,0,0,2,2)"}
    model["sheets"][0]["dataValidations"] = [{"sqref": "B1", "type": "list", "list": 'a,"b,c"'}]
    import_model(model, tmp_path / "b.xlsx")
    sheet = export_model(tmp_path / "b.xlsx")["sheets"][0]
    assert sheet["definedNames"] == [{"name": "_xlnm.Print_Area", "value": "OFFSET(A1,0,0,2,2)"}]
    assert sheet["dataValidations"][0]["list"] == 'a,"b,c"' and sheet["dataValidations"][0]["formula1"] == '"a,b,c"'


def test_edited_export_verifies(tmp_path):
    export_xlsx(_simple(tmp_path), tmp_path / "out")
    path = tmp_path / "out" / "data" / "sheets" / "Sheet.json"
    sheet = json.loads(path.read_text(encoding="utf-8"))
    sheet["cells"].update({"B2": {"f": "=A1*2"}, "B3": {"v": "=A1"}, "B4": {"v": "x"}})
    path.write_text(json.dumps(sheet), encoding="utf-8")
    result = CliRunner().invoke(main, ["verify", str(tmp_path / "out")])
    assert "ROUNDTRIP" not in result.output and "ERROR" not in result.output
    text = CliRunner().invoke(main, ["cat", str(tmp_path / "out")]).output
    assert "B2: =A1*2" in text and "B3: =A1" in text and "B4: 'x'" in text
    path.write_text(json.dumps(sheet).replace('"v": 1', '"v": NaN'), encoding="utf-8")
    with pytest.raises(FormatError, match="NaN"):
        read_model(tmp_path / "out")


def test_unlocked_default_format_of_a_protected_sheet(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = 1
    ws["A1"].protection = Protection(locked=True)
    ws["B1"] = 2
    ws.protection.enable()
    wb.save(tmp_path / "a.xlsx")
    _edit(tmp_path / "a.xlsx", "xl/styles.xml", lambda xml: re.sub(
        r"(<cellXfs[^>]*><xf [^>]*?) ?/>", r'\1><protection locked="0"/></xf>', xml, count=1))
    _, restored = _roundtrip(tmp_path / "a.xlsx", tmp_path)
    assert load_workbook(restored).active["B1"].protection.locked is False


# ---------------------------------------------------------------------------
# What the format's schema does not allow (found by validating restored files)
# ---------------------------------------------------------------------------

def test_formula_comes_first_in_a_rule(tmp_path):
    source = _simple(tmp_path)
    rule = ('<conditionalFormatting sqref="A1:A3"><cfRule type="colorScale" priority="1"><formula>MAX($A$1:$A$3)'
            '</formula><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/>'
            '</colorScale></cfRule></conditionalFormatting>')
    _edit(source, "xl/worksheets/sheet1.xml", lambda xml: xml.replace("<pageMargins", rule + "<pageMargins"))
    _, restored = _roundtrip(source, tmp_path)
    with zipfile.ZipFile(restored) as archive:
        xml = archive.read("xl/worksheets/sheet1.xml").decode()
    assert re.search(r"<cfRule [^>]*><formula>MAX\(\$A\$1:\$A\$3\)</formula><colorScale>", xml)


def test_chosen_members_of_an_olap_pivot_table(tmp_path):
    from tests.test_robustness import EXAMPLES_DIR
    source = tmp_path / "pivot.xlsx"
    source.write_bytes((EXAMPLES_DIR / "07-pivot-table.xlsx").read_bytes())
    members = ('<members count="2" level="1"><member name="[C].[Canada]"/><member name="[C].[Mexico]"/></members>'
               '<members count="1" level="2"><member name=""/></members>')
    hierarchies = f'<pivotHierarchies count="1"><pivotHierarchy>{members}</pivotHierarchy></pivotHierarchies>'
    _edit(source, "xl/pivotTables/pivotTable1.xml",
          lambda xml: xml.replace("<pivotTableStyleInfo", hierarchies + "<pivotTableStyleInfo", 1))
    _, restored = _roundtrip(source, tmp_path)
    with zipfile.ZipFile(restored) as archive:
        xml = archive.read("xl/pivotTables/pivotTable1.xml").decode()
    assert members in xml.replace(" />", "/>")
    assert " r:id=" not in re.search(r"<pivotTableDefinition[^>]*>", xml).group(0)
