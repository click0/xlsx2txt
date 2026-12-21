"""Round-trip tests: xlsx -> model/directory -> xlsx."""

import datetime

import pytest
from openpyxl import Workbook, load_workbook

from xlsx2txt import build_workbook, diff_models, export_model, export_xlsx, import_dir, load_model
from xlsx2txt.converter import roundtrip_diff
from xlsx2txt.importer import _vba_archive
from xlsx2txt.storage import read_model

from tests.conftest import FIXTURES_DIR


def _reexport(model, tmp_path, suffix=".xlsx"):
    target = tmp_path / f"again{suffix}"
    build_workbook(model).save(target)
    return target, export_model(target, cached_values=False)


@pytest.mark.parametrize("name", ["simple.xlsx", "styled.xlsx", "empty.xlsx", "formula.xlsx"])
def test_fixture_roundtrip(name):
    model = export_model(FIXTURES_DIR / name)
    assert roundtrip_diff(model) == []


def test_rich_roundtrip_via_directory(rich_xlsx, tmp_path):
    out_dir = tmp_path / "rich"
    original = export_xlsx(rich_xlsx, out_dir)
    restored = tmp_path / "restored.xlsx"
    import_dir(out_dir, restored)

    again = export_model(restored)
    assert diff_models(original, again, ignore_cached=True) == []
    assert read_model(out_dir)["sheets"] == original["sheets"]


def test_rich_values_and_types(rich_xlsx):
    model = export_model(rich_xlsx)
    cells = model["sheets"][0]["cells"]
    assert cells["A1"] == {"v": "Text", "t": "s"}
    assert cells["B1"] == {"v": 42, "t": "n"}
    assert cells["D1"] == {"v": True, "t": "b"}
    assert cells["E1"]["t"] == "d" and cells["E1"]["v"] == "2025-03-14T15:09:26"
    assert cells["G1"]["v"] == "12:30:00"
    assert cells["H1"] == {"v": "#N/A", "t": "e"}
    assert cells["A2"] == {"v": "=not a formula", "t": "s"}
    assert cells["B2"] == {"t": "f", "f": "=B1*2"}
    assert cells["C2"]["fType"] == "array" and cells["C2"]["fRef"] == "C2:C3"
    assert cells["A3"]["link"] == {"target": "https://example.com"}
    assert cells["A3"]["comment"] == {"text": "Check this", "author": "Reviewer"}
    assert "v" not in cells["C4"] and cells["C4"]["s"] > 0


def test_restored_workbook_content(rich_xlsx, tmp_path):
    path, _ = _reexport(export_model(rich_xlsx), tmp_path)
    wb = load_workbook(path)
    ws = wb["Main"]
    assert ws["A2"].value == "=not a formula" and ws["A2"].data_type == "s"
    assert ws["B2"].value == "=B1*2"
    assert ws["E1"].value == datetime.datetime(2025, 3, 14, 15, 9, 26)
    assert ws["B4"].font.name == "Arial" and ws["B4"].font.bold
    assert ws["B4"].font.color.theme == 4
    assert ws["B4"].number_format == "0.00%"
    assert ws["B4"].protection.locked is False
    assert "A6:C7" in [str(r) for r in ws.merged_cells.ranges]
    assert ws.freeze_panes == "B2"
    assert ws.column_dimensions["A"].width == 20
    assert ws.column_dimensions["B"].hidden
    assert ws.row_dimensions[2].height == 30
    assert wb["Hidden"].sheet_state == "hidden"
    assert wb.active.title == "Data <1>"
    assert "Items" in wb["Data <1>"].tables
    assert wb["Data <1>"].protection.sheet
    assert wb.defined_names["Total"].attr_text == "Main!$B$1"
    assert wb.properties.creator == "Tester"


def test_cached_values_exported(tmp_path):
    # openpyxl does not calculate formulas, so fake a cached value in the XML.
    import zipfile

    source = tmp_path / "calc.xlsx"
    wb = Workbook()
    wb.active["A1"] = 2
    wb.active["A2"] = "=A1*2"
    wb.save(source)
    patched = tmp_path / "patched.xlsx"
    with zipfile.ZipFile(source) as zin, zipfile.ZipFile(patched, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = data.replace(b"<f>A1*2</f><v />", b"<f>A1*2</f><v>4</v>")
            zout.writestr(item, data)

    model = export_model(patched)
    assert model["sheets"][0]["cells"]["A2"] == {"t": "f", "f": "=A1*2", "v": 4}
    assert export_model(patched, cached_values=False)["sheets"][0]["cells"]["A2"] == {"t": "f", "f": "=A1*2"}


def test_epoch_1904(tmp_path):
    from openpyxl.utils.datetime import CALENDAR_MAC_1904

    source = tmp_path / "mac.xlsx"
    wb = Workbook()
    wb.epoch = CALENDAR_MAC_1904
    wb.active["A1"] = datetime.datetime(2020, 5, 1)
    wb.save(source)

    model = export_model(source)
    assert model["workbook"]["epoch"] == 1904
    path, again = _reexport(model, tmp_path)
    assert diff_models(model, again, ignore_cached=True) == []
    assert load_workbook(path)["Sheet"]["A1"].value == datetime.datetime(2020, 5, 1)


def test_vba_roundtrip(tmp_path):
    source = tmp_path / "macro.xlsm"
    wb = Workbook()
    wb.active["A1"] = "macro"
    wb.vba_archive = _vba_archive({"xl/vbaProject.bin": b"\x00dummy-vba\xff"})
    wb.save(source)

    out_dir = tmp_path / "macro"
    model = export_xlsx(source, out_dir)
    assert model["vba"] == {"xl/vbaProject.bin": b"\x00dummy-vba\xff"}
    assert (out_dir / "vba" / "xl" / "vbaProject.bin").exists()

    restored = tmp_path / "restored.xlsm"
    import_dir(out_dir, restored)
    assert export_model(restored)["vba"] == model["vba"]


def test_vba_with_ribbon_customisation(tmp_path):
    """openpyxl keeps the relationship of customUI.xml only; Office 2010's
    customUI14.xml lost it (and the ribbon with it)."""
    import zipfile

    root = ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship '
            'Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/'
            'relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="'
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" '
            'Target="docProps/app.xml"/><Relationship Id="rId5" Type="http://schemas.microsoft.com/office/2006/'
            'relationships/ui/extensibility" Target="customUI/customUI.xml"/><Relationship Id="rId6" Type="http://'
            'schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
            '</Relationships>')
    source = tmp_path / "ribbon.xlsm"
    wb = Workbook()
    wb.vba_archive = _vba_archive({
        "xl/vbaProject.bin": b"\x00dummy-vba\xff",
        "_rels/.rels": root.encode(),
        "customUI/customUI.xml": b'<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui"/>',
        "customUI/customUI14.xml": b'<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"/>',
    })
    wb.save(source)  # with openpyxl's relationships: the package's are written as Excel has them
    with zipfile.ZipFile(source) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts["_rels/.rels"] = root.encode()
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    model = export_model(source)
    assert sorted(model["vba"]) == ["_rels/.rels", "customUI/customUI.xml", "customUI/customUI14.xml",
                                    "xl/vbaProject.bin"]
    assert roundtrip_diff(model) == []  # the package's other relationships are openpyxl's
    from xlsx2txt.importer import import_model

    import_model(model, tmp_path / "restored.xlsm")
    with zipfile.ZipFile(tmp_path / "restored.xlsm") as archive:
        rels = archive.read("_rels/.rels").decode()
    assert 'Target="customUI/customUI.xml"' in rels and 'Target="customUI/customUI14.xml"' in rels


def test_load_model_accepts_file_and_dir(tmp_path):
    out_dir = tmp_path / "simple"
    export_xlsx(FIXTURES_DIR / "simple.xlsx", out_dir)
    assert diff_models(load_model(FIXTURES_DIR / "simple.xlsx"), load_model(out_dir)) == []


def test_custom_properties_roundtrip(tmp_path):
    import datetime as dt
    from openpyxl.packaging.custom import BoolProperty, DateTimeProperty, IntProperty, StringProperty

    source = tmp_path / "props.xlsx"
    wb = Workbook()
    for prop in (StringProperty(name="Project", value="Q1"), IntProperty(name="Build", value=7),
                 BoolProperty(name="Final", value=True),
                 DateTimeProperty(name="Due", value=dt.datetime(2026, 1, 2, 3, 4, 5))):
        wb.custom_doc_props.append(prop)
    wb.save(source)

    model = export_model(source)
    assert model["workbook"]["customProperties"][:2] == [
        {"name": "Project", "type": "StringProperty", "value": "Q1"},
        {"name": "Build", "type": "IntProperty", "value": 7},
    ]
    _, again = _reexport(model, tmp_path)
    assert again["workbook"]["customProperties"] == model["workbook"]["customProperties"]


def test_extended_properties_roundtrip(tmp_path):
    """File > Info > Properties: the company, the manager and the base of
    relative hyperlinks are in docProps/app.xml, which openpyxl writes anew."""
    import zipfile

    source = tmp_path / "company.xlsx"
    Workbook().save(source)
    with zipfile.ZipFile(source) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts["docProps/app.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.'
        b'org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application><Manager>Olena'
        b'</Manager><Company>Smith &amp; Sons</Company><Template></Template><HyperlinkBase>https://example.com/docs/'
        b'</HyperlinkBase><AppVersion>16.0300</AppVersion></Properties>')
    with zipfile.ZipFile(source, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    model = export_model(source)
    assert model["workbook"]["extendedProperties"] == {
        "manager": "Olena", "company": "Smith & Sons", "hyperlinkBase": "https://example.com/docs/",
        "application": "Microsoft Excel", "appVersion": "16.0300"}
    assert roundtrip_diff(model) == []
    from xlsx2txt.importer import import_model

    restored = tmp_path / "restored.xlsx"
    import_model(model, restored, results=True)
    assert export_model(restored)["workbook"]["extendedProperties"] == model["workbook"]["extendedProperties"]
    with zipfile.ZipFile(restored) as archive:
        app = archive.read("docProps/app.xml").decode()
    assert "<Company>Smith &amp; Sons</Company>" in app and "<Template>" not in app

    plain = tmp_path / "plain.xlsx"
    Workbook().save(plain)
    assert "extendedProperties" not in export_model(plain)["workbook"]


def test_hidden_zero_width_column_roundtrip(tmp_path):
    import zipfile

    source = tmp_path / "cols.xlsx"
    wb = Workbook()
    wb.active["A1"] = 1
    wb.active.column_dimensions["B"].hidden = True
    wb.save(source)
    # Excel writes width="0" for such columns; openpyxl cannot, so patch the XML.
    patched = tmp_path / "patched.xlsx"
    with zipfile.ZipFile(source) as zin, zipfile.ZipFile(patched, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = data.replace(b'<col hidden="1" width="13"', b'<col hidden="1" width="0"')
            zout.writestr(item, data)

    model = export_model(patched)
    assert model["sheets"][0]["dimensions"]["columns"]["B"] == {"width": 0.0, "hidden": True}
    assert roundtrip_diff(model) == []


def test_theme_line_endings_preserved(tmp_path):
    out_dir = tmp_path / "out"
    model = export_xlsx(FIXTURES_DIR / "simple.xlsx", out_dir)
    model["theme"] = model["theme"].replace("\n", "\r\n")
    from xlsx2txt.storage import read_model, write_model

    write_model(model, out_dir)
    assert read_model(out_dir)["theme"] == model["theme"]


def test_zero_outline_levels_are_defaults(tmp_path):
    """LibreOffice writes outlineLevelCol="0"; openpyxl drops it on save."""
    import zipfile

    path = tmp_path / "outline.xlsx"
    wb = Workbook()
    wb.active["A1"] = 1
    wb.save(path)
    with zipfile.ZipFile(path) as source:
        parts = {name: source.read(name) for name in source.namelist()}
    sheet = parts["xl/worksheets/sheet1.xml"].decode()
    parts["xl/worksheets/sheet1.xml"] = sheet.replace(
        "<sheetFormatPr ", '<sheetFormatPr outlineLevelRow="0" outlineLevelCol="0" ', 1).encode()
    with zipfile.ZipFile(path, "w") as target:
        for name, content in parts.items():
            target.writestr(name, content)
    model = export_model(path)
    assert "outlineLevelCol" not in model["sheets"][0].get("format", {})
    assert roundtrip_diff(model) == []


def test_workbook_protection_and_named_styles(tmp_path):
    """Workbook protection keeps its password hash (not hashed twice); custom
    named styles and the cells using them survive."""
    from openpyxl.styles import Font, NamedStyle
    from openpyxl.workbook.protection import WorkbookProtection

    source = tmp_path / "protected.xlsx"
    wb = Workbook()
    wb.security = WorkbookProtection(lockStructure=True, lockWindows=True)
    wb.security.workbookPassword = "secret"
    wb.add_named_style(NamedStyle(name="Accent", font=Font(bold=True, color="FFC00000")))
    wb.active["A1"] = "styled"
    wb.active["A1"].style = "Accent"
    wb.active["A1"].font = Font(bold=True, italic=True, color="FFC00000")  # the cell differs from its style
    wb.save(source)

    model = export_model(source)
    assert model["workbook"]["protection"]["lockStructure"] is True
    assert [s["name"] for s in model["styles"]["namedStyles"]] == ["Accent"]
    restored = tmp_path / "restored.xlsx"
    export_xlsx(source, tmp_path / "out")
    import_dir(tmp_path / "out", restored)
    again = load_workbook(restored)
    assert again.security.workbookPassword == load_workbook(source).security.workbookPassword
    assert again.security.lockWindows is True
    assert again["Sheet"]["A1"].style == "Accent" and again["Sheet"]["A1"].font.italic
    assert diff_models(model, export_model(restored), ignore_cached=True) == []


def test_localized_default_style(tmp_path):
    """Excel in Ukrainian calls the default style "Звичайний": it stays the one
    default style, and cells do not carry its name."""
    from openpyxl.styles import Font

    source = tmp_path / "localized.xlsx"
    wb = Workbook()
    wb._named_styles["Normal"].name = "Звичайний"
    wb.active["A1"] = "bold"
    wb.active["A1"].font = Font(bold=True)
    wb.save(source)

    model = export_model(source)
    assert model["styles"]["namedStyles"][0]["name"] == "Звичайний"
    assert not any("style" in style for style in model["styles"]["cellStyles"])
    restored = tmp_path / "restored.xlsx"
    from xlsx2txt.importer import import_model
    import_model(model, restored)
    assert load_workbook(restored).named_styles == ["Звичайний"]
    assert diff_models(model, export_model(restored), ignore_cached=True) == []


def test_changed_builtin_style(tmp_path):
    """A built-in cell style changed in Excel (Heading 1 in another color) is
    marked ``customBuiltin``: openpyxl dropped the mark."""
    import re
    import zipfile

    from openpyxl.styles import Font, NamedStyle

    source = tmp_path / "heading.xlsx"
    wb = Workbook()
    heading = NamedStyle(name="Heading 1", builtinId=16, font=Font(bold=True, size=15, color="FF00B050"))
    heading.customBuiltin = True
    wb.add_named_style(heading)
    wb.active["A1"] = "Title"
    wb.active["A1"].style = "Heading 1"
    wb.save(source)
    with zipfile.ZipFile(source) as archive:
        assert re.search(r'<cellStyle name="Heading 1"[^>]*customBuiltin="1"', archive.read("xl/styles.xml").decode())

    model = export_model(source)
    (entry,) = [s for s in model["styles"]["namedStyles"] if s["name"] == "Heading 1"]
    assert entry["customBuiltin"] is True and entry["builtinId"] == 16
    restored = tmp_path / "restored.xlsx"
    export_xlsx(source, tmp_path / "out")
    import_dir(tmp_path / "out", restored)
    with zipfile.ZipFile(restored) as archive:
        assert re.search(r'<cellStyle name="Heading 1"[^>]*customBuiltin="1"', archive.read("xl/styles.xml").decode())
    assert diff_models(model, export_model(restored), ignore_cached=True) == []


def test_numbers_with_a_date_format_stay_exact(tmp_path):
    """openpyxl reads a number with a date format as a date to the
    millisecond: a finer fraction changed on the way back, a tiny number
    became 0, and a number outside the dates (Excel shows #####) became a
    #VALUE! error. Such numbers are kept as numbers; dates stay dates."""
    import zipfile

    from xlsx2txt.importer import import_model

    cases = [(45000.123456789, "yyyy-mm-dd hh:mm:ss"), (1e-10, "hh:mm:ss"), (2958466, "yyyy-mm-dd"),
             (45000, "yyyy-mm-dd"), (0.25, "hh:mm"), (1.5, "[h]:mm")]
    source = tmp_path / "dates.xlsx"
    wb = Workbook()
    for row, (value, number_format) in enumerate(cases, 1):
        cell = wb.active.cell(row, 1, value)
        cell.number_format = number_format
    wb.save(source)

    cells = export_model(source)["sheets"][0]["cells"]
    assert [cells[f"A{row}"]["t"] for row in range(1, len(cases) + 1)] == ["n", "n", "n", "d", "d", "td"]
    assert cells["A1"]["v"] == 45000.123456789 and cells["A3"]["v"] == 2958466
    import_model(export_model(source), tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        sheet = archive.read("xl/worksheets/sheet1.xml").decode()
    for value in ("45000.123456789", "1e-10", "2958466", "45000"):
        assert f"<v>{value}</v>" in sheet
    assert roundtrip_diff(export_model(source)) == []
