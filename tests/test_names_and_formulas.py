"""Defined names, shared formulas and what else openpyxl reads or writes
wrong, found by comparing every value of real files with their round-trip."""

import html
import re
import zipfile

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference

from xlsx2txt import diff_models, export_model, import_model
from xlsx2txt.compare import validate_model
from xlsx2txt.openpyxl_fixes import translate_formula


def _edit(path, changes):
    """Apply ``{part: function of its text}`` to a file."""
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    for part, change in changes.items():
        parts[part] = change(parts[part].decode()).encode()
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def _part(path, name):
    with zipfile.ZipFile(path) as archive:
        return archive.read(name).decode()


def _roundtrip(source, tmp_path):
    model = export_model(source)
    restored = tmp_path / "restored.xlsx"
    import_model(model, restored)
    assert diff_models(model, export_model(restored), ignore_cached=True) == []
    return model, restored


# ---------------------------------------------------------------------------
# Shared formulas
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("formula, rows, cols, expected", [
    ("A1+$A1+A$1+$A$1", 1, 1, "B2+$A2+B$1+$A$1"),
    ("SUM(A1:INDEX(B:B,3))", 1, 1, "SUM(B2:INDEX(C:C,3))"),
    ("SUM(B2:OFFSET(B10,-1,0))", 0, 1, "SUM(C2:OFFSET(C10,-1,0))"),
    ("INDEX(A1:A9,1):INDEX(A1:A9,3)", 1, 0, "INDEX(A2:A10,1):INDEX(A2:A10,3)"),
    ("Sheet1!Rate*A1+[1]!Rate", 1, 0, "Sheet1!Rate*A2+[1]!Rate"),
    ("'It''s A1'!B1+[1]Sheet1!A1+Лист1!A1", 1, 0, "'It''s A1'!B2+[1]Sheet1!A2+Лист1!A2"),
    ("SUM(Jan:Mar!A1,Sheet1!A1:Sheet1!B2)", 1, 0, "SUM(Jan:Mar!A2,Sheet1!A2:Sheet1!B3)"),
    ("XYZ1+Q1_total+x.A1+LOG10(A1)", 1, 0, "XYZ1+Q1_total+x.A1+LOG10(A2)"),
    ("SUM(3:4,$3:$4,C:D,$C:D)", 1, 1, "SUM(4:5,$3:$4,D:E,$C:E)"),
    ('IF(A1="A1","x""A1",1.5E3%)', 1, 0, 'IF(A2="A1","x""A1",1.5E3%)'),
    ("T[[#This Row],[A1]]+T[Hi']!A1]+T[A1]*A1", 1, 0, "T[[#This Row],[A1]]+T[Hi']!A1]+T[A1]*A2"),
    ("A1", -1, 0, "A1048576"),  # goes on at the other edge, as in Excel
    ("#REF!+{1,2;3,4}*A1#", 1, 0, "#REF!+{1,2;3,4}*A2#"),
    (" A1 +\n B1", 1, 0, " A2 +\n B2"),
])
def test_translate_formula(formula, rows, cols, expected):
    assert translate_formula(formula, rows, cols) == expected


def test_shared_formulas(tmp_path):
    wb = Workbook()
    wb.active["C2"] = 1
    source = tmp_path / "a.xlsx"
    wb.save(source)
    text = html.escape('SUM(A2:OFFSET(A9,-1,0))&"A2"', quote=False)
    rows = (f'<row r="2"><c r="C2"><f t="shared" ref="C2:C3" si="0">{text}</f><v>0</v></c></row>'
            '<row r="3"><c r="C3"><f t="shared" si="0"/><v>0</v></c></row>'
            # The number used again, for another formula.
            '<row r="4"><c r="C4"><f t="shared" ref="C4:D4" si="0">A4*2</f><v>0</v></c>'
            '<c r="D4"><f t="shared" si="0"/><v>0</v></c></row>')
    _edit(source, {"xl/worksheets/sheet1.xml": lambda xml: re.sub(
        r"<sheetData>.*</sheetData>", lambda _: f"<sheetData>{rows}</sheetData>", xml, flags=re.S)})
    model, _ = _roundtrip(source, tmp_path)
    cells = model["sheets"][0]["cells"]
    assert {c: r["f"] for c, r in cells.items()} == {
        "C2": '=SUM(A2:OFFSET(A9,-1,0))&"A2"', "C3": '=SUM(A3:OFFSET(A10,-1,0))&"A2"', "C4": "=A4*2", "D4": "=B4*2"}


# ---------------------------------------------------------------------------
# Defined names
# ---------------------------------------------------------------------------

def _named(tmp_path, names):
    """Sheets "My data", "Ch" (a chart sheet) and "S3" with the given
    ``(name, sheet number or None, value)``."""
    wb = Workbook()
    ws = wb.active
    ws.title = "My data"
    ws["A1"] = 1
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=1, min_row=1))
    wb.create_chartsheet("Ch").add_chart(chart)
    wb.create_sheet("S3")["A1"] = 3
    path = tmp_path / "names.xlsx"
    wb.save(path)
    xml = "".join(f'<definedName name="{name}"' + (f' localSheetId="{sheet}"' if sheet is not None else "")
                  + f">{html.escape(value, quote=False)}</definedName>" for name, sheet, value in names)
    _edit(path, {"xl/workbook.xml": lambda text: re.sub(
        r"<calcPr", f"<definedNames>{xml}</definedNames><calcPr", re.sub(r"<definedNames ?/>", "", text))})
    return path


def _names(path):
    found = re.findall(r'<definedName ([^>]*)>([^<]*)<', _part(path, "xl/workbook.xml"))
    result = []
    for attributes, value in found:
        sheet = re.search(r'localSheetId="(\d+)"', attributes)
        result.append((re.search(r'name="([^"]*)"', attributes).group(1), int(sheet.group(1)) if sheet else None,
                       html.unescape(value)))
    return sorted(result, key=str)


@pytest.mark.parametrize("names", [
    [("_xlnm.Print_Area", 0, "OFFSET('My data'!$A$1,0,0,10,3)")],
    [("_xlnm.Print_Area", 0, "MyRange"), ("MyRange", None, "'My data'!$A$1:$B$2")],
    [("_xlnm.Print_Area", 0, "'My data'!#REF!")],
    [("_xlnm.Print_Area", 0, "'My data'!$D$1:$E$5,'My data'!$A$1:$B$5")],  # printed in this order
    [("_xlnm.Print_Area", 0, "'My data'!$A:$C"), ("_xlnm.Print_Titles", 0, "'My data'!$1:$2,'My data'!$A:$B")],
    [("_xlnm.Print_Titles", 0, "OFFSET('My data'!$1:$1,0,0)")],
    [("_xlnm.Print_Area", 2, "'S3'!$A$1:$B$2"), ("_xlnm.Print_Titles", 2, "'S3'!$1:$1"), ("Local", 2, "S3!$A$1")],
    [("Local", 1, "S3!$A$1"), ("Local", 0, "'My data'!$A$1"), ("Local", None, "5")],
    [("_xlnm.Criteria", 0, "'My data'!$A$1:$B$2"), ("_xlnm.Extract", 0, "'My data'!$F$1:$G$1")],
    [("Criteria", None, "'My data'!$A$1"), ("Extract", 2, "S3!$A$1")],
])
def test_names_come_back(tmp_path, names):
    source = _named(tmp_path, names)
    _, restored = _roundtrip(source, tmp_path)
    assert _names(restored) == sorted(names, key=str)


def test_sheets_that_are_not_read_are_counted(tmp_path):
    """localSheetId and activeTab are places among all the sheets listed."""
    source = _named(tmp_path, [("_xlnm.Print_Area", 3, "'S3'!$A$1:$B$2"), ("Local", 3, "S3!$A$1"),
                               ("_xlnm.Print_Area", 0, "'My data'!$A$1:$A$9")])
    _edit(source, {"xl/workbook.xml": lambda xml: re.sub(r'activeTab="\d+"', 'activeTab="3"', re.sub(
        r'(<sheet [^>]*name="Ch"[^>]*>)', r'<sheet name="Module1" sheetId="77" state="visible" r:id=""/>\1', xml))})
    model = export_model(source)
    assert [s.get("print", {}).get("area") for s in model["sheets"]] == ["'My data'!$A$1:$A$9", "'S3'!$A$1:$B$2"]
    assert [d["name"] for d in model["sheets"][1]["definedNames"]] == ["Local"]
    assert model["workbook"]["activeSheet"] == 1


def test_plain_print_settings_stay_in_print(tmp_path):
    model = export_model(_named(tmp_path, [("_xlnm.Print_Area", 2, "S3!$A$1:$B$2"),
                                           ("_xlnm.Print_Titles", 2, "S3!$1:$2")]))
    sheet = model["sheets"][1]
    assert sheet["print"]["area"] == "'S3'!$A$1:$B$2" and sheet["print"]["titleRows"] == "$1:$2"
    assert "definedNames" not in sheet


# ---------------------------------------------------------------------------
# Chart sheets, custom views, validation, printing, pivot tables
# ---------------------------------------------------------------------------

def test_active_chart_sheet(tmp_path):
    source = _named(tmp_path, [("Local", 0, "1")])
    _edit(source, {"xl/workbook.xml": lambda xml: re.sub(r'activeTab="\d+"', 'activeTab="1"', xml)})
    model, restored = _roundtrip(source, tmp_path)
    assert model["workbook"]["chartsheets"][0]["active"] is True
    assert load_workbook(restored).active.title == "Ch"


def test_chart_sheet_without_chart(tmp_path):
    wb = Workbook()
    wb.create_chartsheet("Empty")
    wb.save(tmp_path / "a.xlsx")
    model, _ = _roundtrip(tmp_path / "a.xlsx", tmp_path)
    chartsheet = model["workbook"]["chartsheets"][0]
    assert (chartsheet["name"], chartsheet["charts"]) == ("Empty", [])


def test_custom_view_is_not_the_sheet(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "a"
    ws.auto_filter.ref = "A1:B5"
    wb.create_sheet("Plain")["A1"] = 1
    source = tmp_path / "a.xlsx"
    wb.save(source)
    views = ('<customSheetViews><customSheetView guid="{0B2C8A5B-6D5C-4F0E-9B0A-000000000001}">'
             '<pageMargins left="3" right="3" top="3" bottom="3" header="3" footer="3"/>'
             '<printOptions gridLines="1"/><pageSetup orientation="landscape"/>'
             '<headerFooter><oddFooter>&amp;Cview</oddFooter></headerFooter><autoFilter ref="A1:Z99"/>'
             '</customSheetView></customSheetViews>')

    def with_views(xml):
        xml = re.sub(r"<pageMargins[^>]*/>", "", xml)
        return xml.replace("</worksheet>", views + "</worksheet>")
    _edit(source, {"xl/worksheets/sheet1.xml": with_views, "xl/worksheets/sheet2.xml": with_views})
    model, _ = _roundtrip(source, tmp_path)
    first, second = model["sheets"]
    assert first["autoFilter"] == "A1:B5" and "autoFilter" not in second
    for sheet in model["sheets"]:
        printing = sheet.get("print", {})
        assert not {"headerFooter", "options", "pageSetup"} & set(printing)
        assert printing.get("margins", {}).get("left") != 3
        assert any("customSheetViews" in xml for xml in sheet["xmlElements"])


def test_list_with_commas_in_its_items(tmp_path):
    source = tmp_path / "a.xlsx"
    wb = Workbook()
    wb.active["A1"] = 1
    wb.save(source)
    validation = (
        '<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="A1"><mc:AlternateContent '
        'xmlns:x12ac="http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x12ac">'
        '<x12ac:list>1,"2,3",4 &amp; 5</x12ac:list></mc:Choice><mc:Fallback><formula1>"1,2,3,4 &amp; 5"</formula1>'
        '</mc:Fallback></mc:AlternateContent></dataValidation></dataValidations>')
    _edit(source, {"xl/worksheets/sheet1.xml": lambda xml: xml.replace("<pageMargins", validation + "<pageMargins")})
    model, restored = _roundtrip(source, tmp_path)
    entry = model["sheets"][0]["dataValidations"][0]
    assert entry["list"] == '1,"2,3",4 & 5' and entry["formula1"] == '"1,2,3,4 & 5"'
    xml = _part(restored, "xl/worksheets/sheet1.xml")
    # Excel needs the prefix Requires names to be declared.
    assert re.search(r'<mc:Choice [^>]*xmlns:x12ac="[^"]*" Requires="x12ac"><x12ac:list>1,"2,3",4 &amp; 5</x12ac:list>', xml)
    assert '<mc:Fallback><formula1>"1,2,3,4 &amp; 5"</formula1></mc:Fallback>' in xml


def test_gridlines_switched_off(tmp_path):
    source = tmp_path / "a.xlsx"
    wb = Workbook()
    wb.active["A1"] = 1
    wb.active.print_options.gridLines = True
    wb.active.print_options.gridLinesSet = False
    wb.save(source)
    model, restored = _roundtrip(source, tmp_path)
    assert model["sheets"][0]["print"]["options"] == {"gridLines": True, "gridLinesSet": False}
    assert load_workbook(restored).active.print_options.gridLinesSet is False


def test_extensions_inside_pivot_tables(tmp_path):
    from tests.test_robustness import EXAMPLES_DIR
    source = tmp_path / "pivot.xlsx"
    source.write_bytes((EXAMPLES_DIR / "07-pivot-table.xlsx").read_bytes())
    x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
    shown = (f'<extLst><ext uri="{{E15A36E0-9728-4e99-A89B-3F7291B0FE68}}" xmlns:x14="{x14}">'
             '<x14:dataField pivotShowAs="percentOfParentRow"/></ext></extLst>')
    hierarchy = '<pivotHierarchies count="1"><pivotHierarchy><mps count="1"><mp field="1"/></mps></pivotHierarchy>' \
                '</pivotHierarchies>'

    def change(xml):
        xml = re.sub(r"(<dataField [^>]*?) ?/>", lambda m: f"{m.group(1)}>{shown}</dataField>", xml, count=1)
        return xml.replace("<pivotTableStyleInfo", hierarchy + "<pivotTableStyleInfo", 1)
    _edit(source, {"xl/pivotTables/pivotTable1.xml": change})
    _, restored = _roundtrip(source, tmp_path)
    xml = _part(restored, "xl/pivotTables/pivotTable1.xml")
    assert re.search(r'<dataField [^>]*><extLst><ext [^>]*><x14:dataField [^>]*pivotShowAs="percentOfParentRow"', xml)
    assert re.search(r'<pivotField [^>]*>.*<x14:pivotField [^>]*fillDownLabels="1"', xml, re.S)
    assert '<mps count="1"><mp field="1" /></mps>' in xml


def test_pivot_cache_without_a_table(tmp_path):
    """The data of cube functions: it was not exported."""
    from tests.test_robustness import EXAMPLES_DIR
    source, restored = tmp_path / "pivot.xlsx", tmp_path / "restored.xlsx"
    source.write_bytes((EXAMPLES_DIR / "07-pivot-table.xlsx").read_bytes())
    assert "pivotCaches" not in export_model(source)["workbook"]
    with zipfile.ZipFile(source) as archive:
        sheets = [n for n in archive.namelist() if n.startswith("xl/worksheets/_rels/")]
        rels = next(n for n in archive.namelist() if n.startswith("xl/pivotTables/_rels/")
                    and "pivotCacheDefinition2" in archive.read(n).decode())
        table = rels.replace("_rels/", "").replace(".rels", "").rsplit("/", 1)[-1]
        sheet = next(n for n in sheets if table in archive.read(n).decode())
    _edit(source, {sheet: lambda xml: re.sub(rf"<Relationship [^>]*{table}[^>]*/>", "", xml),
                   rels: lambda xml: re.sub(r"<Relationship [^>]*/>", "", xml)})
    model = export_model(source)
    assert model["workbook"]["pivotCaches"] == [{"cacheId": 2, "cache": "pivotCache2"}]
    assert not any("pivot cache" in w for w in model["manifest"]["warnings"])
    import_model(model, restored)
    assert diff_models(model, export_model(restored)) == []
    records = "xl/pivotCache/pivotCacheRecords2.xml"
    assert _part(restored, records) == _part(source, records)
    assert '<pivotCache cacheId="2"' in _part(restored, "xl/workbook.xml")
    del model["pivots"]["pivotCache2.xml"]
    assert "pivot file not found: data/pivots/pivotCache2.xml (workbook.pivotCaches)" in validate_model(model)

    _edit(source, {"xl/workbook.xml": lambda xml: re.sub(r'<pivotCache cacheId="2"[^>]*/>', "", xml)})
    assert any(w.startswith("1 pivot cache(s) that neither") for w in export_model(source)["manifest"]["warnings"])
