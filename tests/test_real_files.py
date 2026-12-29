"""Fixes for what a corpus of real workbooks showed (Apache POI test files):
each test rebuilds the situation in a small file."""

import re
import zipfile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.table import Table

from xlsx2txt import diff_models, export_model
from xlsx2txt.converter import roundtrip_diff
from xlsx2txt.importer import import_model
from xlsx2txt.text import render_text


def _rewrite(path, changes):
    """Apply ``{part: function(text) -> text or None to delete}`` to a package."""
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    for name, change in changes.items():
        result = change(parts[name].decode("utf-8") if name in parts else None)
        if result is None:
            parts.pop(name, None)
        else:
            parts[name] = result.encode("utf-8")
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def _roundtrip(model, tmp_path):
    restored = tmp_path / f"restored{'.xlsm' if model['workbook'].get('macroEnabled') else '.xlsx'}"
    import_model(model, restored)
    return restored, export_model(restored)


def test_values_need_17_digits(tmp_path):
    source = tmp_path / "numbers.xlsx"
    wb = Workbook()
    wb.active["A1"] = 0.5
    wb.active["A2"] = 2
    wb.save(source)
    # Excel writes 17 significant digits where needed (openpyxl writes 16).
    _rewrite(source, {"xl/worksheets/sheet1.xml": lambda xml: xml.replace("<v>0.5</v>", "<v>0.020833333333333332</v>")
                      .replace("<v>2</v>", "<v>12345678901234567</v>")})
    model = export_model(source)
    assert model["sheets"][0]["cells"]["A1"]["v"] == 0.020833333333333332
    restored, again = _roundtrip(model, tmp_path)
    assert load_workbook(restored).active["A1"].value == 0.020833333333333332
    assert load_workbook(restored).active["A2"].value == 12345678901234567
    assert diff_models(model, again, ignore_cached=True) == []


def test_empty_text_and_flags_only_header_footer(tmp_path):
    source = tmp_path / "empty.xlsx"
    wb = Workbook()
    wb.active["A1"] = "x"
    wb.save(source)
    _rewrite(source, {"xl/worksheets/sheet1.xml": lambda xml: xml.replace(
        '<c r="A1" t="inlineStr"><is><t>x</t></is></c>', '<c r="A1" t="inlineStr"><is><t></t></is></c>').replace(
        "</worksheet>", '<headerFooter alignWithMargins="0"/></worksheet>')})
    model = export_model(source)
    assert model["sheets"][0]["cells"]["A1"]["v"] == ""
    assert model["sheets"][0]["print"]["headerFooter"] == {"alignWithMargins": False}
    assert roundtrip_diff(model) == []


def test_no_theme_creator_or_dates(tmp_path):
    source = tmp_path / "bare.xlsx"
    Workbook().save(source)

    def without_theme(rels):
        return re.sub(r'<Relationship [^>]*theme[^>]*/>', "", rels)
    _rewrite(source, {
        "xl/theme/theme1.xml": lambda xml: None,
        "xl/_rels/workbook.xml.rels": without_theme,
        "docProps/core.xml": lambda xml: re.sub(r"<dc:creator>.*?</dc:creator>|<dcterms:created[^>]*>.*?"
                                                r"</dcterms:created>", "", xml),
    })
    model = export_model(source)
    assert model["theme"] is None
    assert not {"creator", "created"} & set(model["workbook"]["properties"])
    restored, again = _roundtrip(model, tmp_path)
    with zipfile.ZipFile(restored) as archive:
        assert not [n for n in archive.namelist() if "theme" in n]
        core = archive.read("docProps/core.xml").decode()
    assert "creator" not in core and "created" not in core
    assert diff_models(model, again, ignore_cached=True) == []


def test_default_style_and_missing_named_style(tmp_path):
    source = tmp_path / "styles.xlsx"
    wb = Workbook()
    wb._named_styles["Normal"].font = Font(name="Arial", size=10)
    wb.active["A1"] = 1
    wb.save(source)
    # A cell format pointing past the named styles (Excel repairs it as Normal).
    _rewrite(source, {"xl/styles.xml": lambda xml: re.sub(r'(<cellXfs[^>]*>\s*<xf\b[^>]*?)xfId="0"', r'\1xfId="7"',
                                                          xml, count=1)})
    model = export_model(source)
    normal = next(s for s in model["styles"]["namedStyles"] if s["name"] == "Normal")
    assert model["styles"]["fonts"][normal["font"]]["name"] == "Arial"
    restored, again = _roundtrip(model, tmp_path)
    assert load_workbook(restored)._named_styles["Normal"].font.name == "Arial"
    assert diff_models(model, again, ignore_cached=True) == []


def test_table_ids_outline_levels_and_merged_cells(tmp_path):
    source = tmp_path / "tables.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append(["Name", "Value"])
    ws.append(["a", 1])
    table = Table(displayName="Items", ref="A1:B2")
    ws.add_table(table)
    for ref in ("D5:E5", "D1:E1", "A10:B10"):
        ws.merge_cells(ref)
    wb.save(source)
    _rewrite(source, {
        "xl/tables/table1.xml": lambda xml: re.sub(r'\bid="1"', 'id="7"', xml, count=1),
        "xl/worksheets/sheet1.xml": lambda xml: re.sub(r"<sheetFormatPr\b", '<sheetFormatPr outlineLevelCol="1"',
                                                       xml, count=1),
    })
    model = export_model(source)
    assert model["sheets"][0]["mergedCells"] == ["D1:E1", "D5:E5", "A10:B10"]
    assert model["sheets"][0]["format"]["outlineLevelCol"] == 1
    restored, again = _roundtrip(model, tmp_path)
    with zipfile.ZipFile(restored) as archive:
        assert 'id="7"' in archive.read("xl/tables/table1.xml").decode()
    assert diff_models(model, again, ignore_cached=True) == []


def test_strict_open_xml(tmp_path):
    source = tmp_path / "strict.xlsx"
    wb = Workbook()
    wb.active.title = "Data"
    wb.active["A1"] = "strict"
    wb.save(source)
    with zipfile.ZipFile(source) as archive:
        names = archive.namelist()
    strict = {name: (lambda xml: xml.replace("http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                                             "http://purl.oclc.org/ooxml/spreadsheetml/main")
                     .replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships",
                              "http://purl.oclc.org/ooxml/officeDocument/relationships"))
              for name in names if name.endswith((".xml", ".rels")) and name != "[Content_Types].xml"}
    _rewrite(source, strict)
    model = export_model(source)
    assert model["sheets"][0]["cells"]["A1"]["v"] == "strict"
    assert model["manifest"]["warnings"][0].startswith("The file is in Strict Open XML format")
    assert roundtrip_diff(model) == []


def test_emf_picture_is_kept(tmp_path):
    from xlsx2txt.package import patch_package

    source = tmp_path / "emf.xlsx"
    wb = Workbook()
    wb.active["A1"] = "logo"
    wb.save(source)
    pic = ('<xdr:oneCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
           'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
           "<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff>"
           '</xdr:from><xdr:ext cx="952500" cy="476250"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo"/>'
           '<xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch>'
           '</xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>'
           "<xdr:clientData/></xdr:oneCellAnchor>")
    patch_package(source, shapes={"Sheet": [{"xml": pic, "rels": {"rId1": {"type": "image", "file": "logo.emf"}}}]},
                  media={"logo.emf": b"\x01\x00\x00\x00 EMF"})
    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    shape = model["sheets"][0]["shapes"][0]
    assert shape["name"] == "Logo" and model["media"][shape["rels"]["rId1"]["file"]] == b"\x01\x00\x00\x00 EMF"
    restored, again = _roundtrip(model, tmp_path)
    with zipfile.ZipFile(restored) as archive:
        assert [n for n in archive.namelist() if n.endswith(".emf")]
    assert diff_models(model, again, ignore_cached=True) == []


def test_connections_query_tables_and_custom_xml(tmp_path):
    from pathlib import Path

    from xlsx2txt.compare import validate_model

    source = Path(__file__).resolve().parent.parent / "examples" / "06-workbook-features.xlsx"
    with zipfile.ZipFile(source) as archive:
        original = {n: archive.read(n) for n in archive.namelist()
                    if n.startswith(("customXml/", "xl/connections", "xl/queryTables/", "xl/webextensions/"))
                    and not n.endswith(".rels")}
    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    assert set(model["workbook"]["parts"]) == {"package", "workbook", "sheet:Contacts", "table:Rates"}
    restored, again = _roundtrip(model, tmp_path)
    with zipfile.ZipFile(restored) as archive:
        assert {n: archive.read(n) for n in original} == original  # byte for byte, same names
        table_rels = archive.read("xl/tables/_rels/" + next(
            n.rsplit("/", 1)[1] for n in archive.namelist() if n.startswith("xl/tables/table")
            and b'displayName="Rates"' in archive.read(n)) + ".rels").decode()
    assert "relationships/queryTable" in table_rels
    assert diff_models(model, again, ignore_cached=True) == []

    del model["parts"][model["workbook"]["parts"]["table:Rates"][0]["file"]]
    assert validate_model(model) == [
        f"parts of table:Rates: file not found: data/parts/{model['workbook']['parts']['table:Rates'][0]['file']}"]


def test_thumbnail_and_sheet_custom_properties(tmp_path):
    source = tmp_path / "thumb.xlsx"
    wb = Workbook()
    wb.active["A1"] = 1
    wb.save(source)
    _rewrite(source, {
        "docProps/thumbnail.jpeg": lambda _: "JPEG",
        "_rels/.rels": lambda xml: xml.replace("</Relationships>", '<Relationship Id="rId9" Type="http://schemas.'
                                              'openxmlformats.org/package/2006/relationships/metadata/thumbnail" '
                                              'Target="docProps/thumbnail.jpeg"/></Relationships>'),
        "[Content_Types].xml": lambda xml: xml.replace("<Default ", '<Default Extension="jpeg" '
                                                       'ContentType="image/jpeg"/><Default ', 1),
        "xl/customProperty1.bin": lambda _: "PROPS",
        "xl/worksheets/_rels/sheet1.xml.rels": lambda xml: (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship '
            'Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customProperty" '
            'Target="../customProperty1.bin"/></Relationships>'),
        "xl/worksheets/sheet1.xml": lambda xml: xml.replace("<worksheet ", '<worksheet xmlns:r="http://schemas.'
                                                            'openxmlformats.org/officeDocument/2006/relationships" ', 1)
        .replace("</worksheet>", '<customProperties><customPr name="Owner" r:id="rId1"/></customProperties>'
                                 "</worksheet>"),
    })
    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    assert model["sheets"][0]["linkedElements"][0]["xml"].startswith("<customProperties")
    restored, again = _roundtrip(model, tmp_path)
    with zipfile.ZipFile(restored) as archive:
        assert archive.read("docProps/thumbnail.jpeg") == b"JPEG"
        assert archive.read("xl/customProperty1.bin") == b"PROPS"
        assert "<customPr name=\"Owner\"" in archive.read("xl/worksheets/sheet1.xml").decode()
        assert 'Extension="jpeg"' in archive.read("[Content_Types].xml").decode() or \
            "thumbnail.jpeg" in archive.read("[Content_Types].xml").decode()
    assert diff_models(model, again, ignore_cached=True) == []


def test_custom_view_printer_settings_and_consolidation(tmp_path):
    """A custom view prints with its own settings, data is consolidated from
    another workbook: both refer to other parts and are kept with them."""
    source = tmp_path / "views.xlsx"
    wb = Workbook()
    wb.active["A1"] = 1
    wb.active.page_setup.orientation = "landscape"
    wb.save(source)
    rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    view = ('<dataConsolidate topLabels="1"><dataRefs count="1"><dataRef ref="A1:B5" sheet="Data" r:id="rId3"/>'
            '</dataRefs></dataConsolidate><customSheetViews><customSheetView guid="{11111111-2222-3333-4444-'
            '555555555555}"><pageSetup orientation="portrait" r:id="rId2"/></customSheetView></customSheetViews>')
    _rewrite(source, {
        "xl/printerSettings/printerSettings1.bin": lambda _: "SHEET",
        "xl/printerSettings/printerSettings2.bin": lambda _: "VIEW",
        "[Content_Types].xml": lambda xml: xml.replace("<Default ", '<Default Extension="bin" ContentType="'
                                                       'application/vnd.openxmlformats-officedocument.spreadsheetml.'
                                                       'printerSettings"/><Default ', 1),
        "xl/worksheets/_rels/sheet1.xml.rels": lambda _: (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{rels}/printerSettings" Target="../printerSettings/printerSettings1.bin"/>'
            f'<Relationship Id="rId2" Type="{rels}/printerSettings" Target="../printerSettings/printerSettings2.bin"/>'
            f'<Relationship Id="rId3" Type="{rels}/externalLinkPath" Target="file:///C:/data/sales.xlsx" '
            'TargetMode="External"/></Relationships>'),
        "xl/worksheets/sheet1.xml": lambda xml: xml.replace("<worksheet ", f'<worksheet xmlns:r="{rels}" ', 1)
        .replace("<pageSetup ", '<pageSetup r:id="rId1" ').replace("</sheetData>", "</sheetData>" + view),
    })
    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    sheet = model["sheets"][0]
    assert model["printerSettings"][sheet["printerSettings"]] == b"SHEET"
    linked = {re.match(r"<(\w+)", e["xml"]).group(1): e for e in sheet["linkedElements"]}
    assert list(linked["dataConsolidate"]["parts"].values())[0]["target"] == "file:///C:/data/sales.xlsx"
    assert "<link file:///C:/data/sales.xlsx>" in render_text(model)
    restored, again = _roundtrip(model, tmp_path)
    with zipfile.ZipFile(restored) as archive:
        contents = sorted(archive.read(n) for n in archive.namelist() if n.startswith("xl/printerSettings/"))
        assert contents == [b"SHEET", b"VIEW"]
        assert 'Target="file:///C:/data/sales.xlsx" TargetMode="External"' in \
            archive.read("xl/worksheets/_rels/sheet1.xml.rels").decode()
    assert diff_models(model, again, ignore_cached=True) == []


def test_shared_workbook_revision_log(tmp_path):
    """Revision headers name each log by its relationship id: the ids are kept."""
    source = tmp_path / "shared.xlsx"
    wb = Workbook()
    wb.active["A1"] = 1
    wb.save(source)
    rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    headers = (f'<headers xmlns="{main}" xmlns:r="{rels}" guid="{{11111111-2222-3333-4444-555555555555}}" '
               'diskRevisions="1" revisionId="2" version="2"><header guid="{11111111-2222-3333-4444-555555555555}" '
               'dateTime="2026-01-01T10:00:00" maxSheetId="2" userName="A" r:id="rId7" minRId="1" maxRId="2">'
               '<sheetIdMap count="1"><sheetId val="1"/></sheetIdMap></header></headers>')
    log = f'<revisions xmlns="{main}" xmlns:r="{rels}"><rcc rId="1" sId="1"><nc r="A1" t="n"><v>2</v></nc></rcc></revisions>'
    users = f'<users xmlns="{main}" count="1"><userInfo guid="{{11111111-2222-3333-4444-555555555555}}" name="A" ' \
            'id="1" dateTime="2026-01-01T10:00:00"/></users>'
    revisions = "application/vnd.openxmlformats-officedocument.spreadsheetml."
    _rewrite(source, {
        "xl/revisions/revisionHeaders.xml": lambda _: headers,
        "xl/revisions/revisionLog1.xml": lambda _: log,
        "xl/revisions/userNames.xml": lambda _: users,
        "xl/revisions/_rels/revisionHeaders.xml.rels": lambda _: (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship '
            f'Id="rId7" Type="{rels}/revisionLog" Target="revisionLog1.xml"/></Relationships>'),
        "xl/_rels/workbook.xml.rels": lambda xml: xml.replace("</Relationships>", (
            f'<Relationship Id="rId20" Type="{rels}/revisionHeaders" Target="revisions/revisionHeaders.xml"/>'
            f'<Relationship Id="rId21" Type="{rels}/usernames" Target="revisions/userNames.xml"/></Relationships>')),
        "[Content_Types].xml": lambda xml: xml.replace("</Types>", (
            f'<Override PartName="/xl/revisions/revisionHeaders.xml" ContentType="{revisions}revisionHeaders+xml"/>'
            f'<Override PartName="/xl/revisions/revisionLog1.xml" ContentType="{revisions}revisionLog+xml"/>'
            f'<Override PartName="/xl/revisions/userNames.xml" ContentType="{revisions}userNames+xml"/></Types>')),
    })
    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    assert [entry["part"] for entry in model["workbook"]["parts"]["workbook"]] == [
        "xl/revisions/revisionHeaders.xml", "xl/revisions/userNames.xml"]
    restored, again = _roundtrip(model, tmp_path)
    with zipfile.ZipFile(restored) as archive:
        assert archive.read("xl/revisions/revisionHeaders.xml").decode() == headers
        assert archive.read("xl/revisions/revisionLog1.xml").decode() == log
        assert archive.read("xl/revisions/userNames.xml").decode() == users
        assert 'Id="rId7"' in archive.read("xl/revisions/_rels/revisionHeaders.xml.rels").decode()
        assert "revisionLog+xml" in archive.read("[Content_Types].xml").decode()
    assert diff_models(model, again, ignore_cached=True) == []


def test_core_properties_elsewhere_and_sensitivity_label(tmp_path):
    """System.IO.Packaging stores the document properties in a .psmdcp part
    (ClosedXML, 161 test files); a sensitivity label is kept as it is."""
    source = tmp_path / "psmdcp.xlsx"
    wb = Workbook()
    wb.active["A1"] = 1
    wb.save(source)
    core = ("﻿<?xml version=\"1.0\" encoding=\"utf-8\"?><coreProperties "
            'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" '
            'xmlns="http://schemas.openxmlformats.org/package/2006/metadata/core-properties">'
            "<dc:title>Report</dc:title><dc:description>Made by a tool</dc:description>"
            '<dcterms:created xsi:type="dcterms:W3CDTF">2024-05-10T16:56:16.1872015Z</dcterms:created>'
            "</coreProperties>")
    label = ('<clbl:labelList xmlns:clbl="http://schemas.microsoft.com/office/2020/mipLabelMetadata"><clbl:label '
             'id="{00000000-0000-0000-0000-000000000001}" enabled="1" method="Standard" '
             'siteId="{00000000-0000-0000-0000-000000000002}" removed="0"/></clbl:labelList>')
    _rewrite(source, {
        "docProps/core.xml": lambda _: None,
        "package/services/metadata/core-properties/0a1b2c.psmdcp": lambda _: core,
        "docMetadata/LabelInfo.xml": lambda _: label,
        "_rels/.rels": lambda xml: re.sub(
            r'<Relationship [^>]*Target="/?docProps/core.xml"[^>]*/>',
            '<Relationship Id="rId8" Type="http://schemas.openxmlformats.org/package/2006/relationships/meatadata/'
            'core-properties" Target="/package/services/metadata/core-properties/0a1b2c.psmdcp"/>', xml)
        .replace("</Relationships>", '<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2020/02/'
                 'relationships/classificationlabels" Target="docMetadata/LabelInfo.xml"/></Relationships>'),
        "[Content_Types].xml": lambda xml: re.sub(r'<Override PartName="/docProps/core.xml"[^>]*/>', "", xml)
        .replace("</Types>", '<Default Extension="psmdcp" ContentType="application/vnd.openxmlformats-package.'
                 'core-properties+xml"/><Override PartName="/docMetadata/LabelInfo.xml" ContentType="application/'
                 'vnd.ms-office.classificationlabels+xml"/></Types>'),
    })
    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    assert model["workbook"]["properties"] == {"title": "Report", "description": "Made by a tool",
                                               "created": "2024-05-10T16:56:16"}
    restored, again = _roundtrip(model, tmp_path)
    with zipfile.ZipFile(restored) as archive:
        assert archive.read("docMetadata/LabelInfo.xml").decode() == label
        assert "classificationlabels+xml" in archive.read("[Content_Types].xml").decode()
    assert again["workbook"]["properties"] == model["workbook"]["properties"]
    assert diff_models(model, again, ignore_cached=True) == []


def test_pivot_cache_outside_xl(tmp_path):
    """ClosedXML puts pivot caches in /pivotCache/: they are exported with the
    pivot tables, nothing to warn about."""
    from pathlib import Path

    source = tmp_path / "pivot.xlsx"
    with zipfile.ZipFile(Path(__file__).resolve().parent.parent / "examples" / "07-pivot-table.xlsx") as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    moved = {}
    for name in list(parts):
        if name.startswith("xl/pivotCache/"):
            moved[name] = name[3:]
            parts[name[3:]] = parts.pop(name)
    for name in list(parts):
        if name.endswith(".rels") or name == "[Content_Types].xml":
            text = parts[name].decode()
            for old, new in moved.items():
                text = text.replace(f"/{old}", f"/{new}")
                if name == "xl/_rels/workbook.xml.rels":
                    text = text.replace(f'"{old[3:]}"', f'"/{new}"')
                if name.startswith("xl/pivotTables/_rels/"):
                    text = text.replace(f'"../{old[3:]}"', f'"/{new}"')
            parts[name] = text.encode()
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    assert any(n.startswith("pivotCache/") for n in zipfile.ZipFile(source).namelist())
    model = export_model(source)
    assert not [w for w in model["manifest"]["warnings"] if "unknown" in w]
    assert model["sheets"][0].get("pivotTables") or any(s.get("pivotTables") for s in model["sheets"])


def test_macro_sheets(tmp_path):
    """Excel 4.0 macro sheets are read as worksheets by openpyxl: they are
    marked in the model and restored as macro sheets, in a macro-enabled
    workbook, with the names that run them."""
    from pathlib import Path

    from xlsx2txt.compare import validate_model

    source = Path(__file__).resolve().parent.parent / "examples" / "11-macro-sheet.xlsm"
    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    assert model["workbook"]["macroEnabled"] is True
    macro = next(s for s in model["sheets"] if s["name"] == "Macro1")
    assert macro["type"] == "macrosheet" and macro["view"]["showFormulas"] is True
    assert macro["cells"]["A2"]["f"].startswith("=ALERT(")
    assert model["workbook"]["definedNames"][0] == {"name": "Greeting", "value": "Macro1!$A$2",
                                                    "comment": "Shows a message", "xlm": True, "shortcutKey": "G"}
    restored, again = _roundtrip(model, tmp_path)
    with zipfile.ZipFile(restored) as archive:
        names = archive.namelist()
        types = archive.read("[Content_Types].xml").decode()
        rels = archive.read("xl/_rels/workbook.xml.rels").decode()
        sheet = archive.read("xl/macrosheets/sheet1.xml").decode()
    assert "xl/worksheets/sheet2.xml" not in names
    assert "application/vnd.ms-excel.sheet.macroEnabled.main+xml" in types
    assert '<Override PartName="/xl/macrosheets/sheet1.xml" ContentType="application/vnd.ms-excel.macrosheet+xml"/>' \
        in types and "/xl/worksheets/sheet2.xml" not in types
    assert 'Type="http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet" ' \
           'Target="/xl/macrosheets/sheet1.xml"' in rels
    assert sheet.startswith("<xm:macrosheet ") and sheet.endswith("</xm:macrosheet>")
    assert diff_models(model, again, ignore_cached=True) == []

    # Without macro sheets a macro-enabled workbook stays macro-enabled.
    del macro["type"]
    restored, again = _roundtrip(model, tmp_path)
    with zipfile.ZipFile(restored) as archive:
        assert "macroEnabled.main+xml" in archive.read("[Content_Types].xml").decode()
        assert "xl/macrosheets/sheet1.xml" not in archive.namelist()
    assert again["workbook"]["macroEnabled"] is True

    macro["type"] = "chartsheet"
    assert validate_model(model) == ["[Macro1] unknown sheet type 'chartsheet'"]


def test_dialog_sheets(tmp_path):
    """Excel 5 dialog sheets: openpyxl reads them as worksheets and drops the
    dialog (a VML drawing); it is kept as a linked element and the sheet is
    restored as a dialog sheet, without the cells openpyxl writes."""
    from pathlib import Path

    from xlsx2txt.text import render_text

    source = Path(__file__).resolve().parent.parent / "examples" / "11-macro-sheet.xlsm"
    with zipfile.ZipFile(source) as archive:
        vml = archive.read("xl/drawings/vmlDrawing1.vml")
    model = export_model(source)
    dialog = next(s for s in model["sheets"] if s["name"] == "Dialog1")
    assert dialog["type"] == "dialogsheet"
    assert dialog["view"] == {"showRowColHeaders": False, "showZeros": False, "showOutlineSymbols": False}
    entry = dialog["linkedElements"][0]
    assert entry["xml"].startswith("<legacyDrawing") and model["extensionParts"][entry["parts"]["rId1"]["file"]] == vml
    assert "  Button: 'OK'" in render_text(model)
    restored, again = _roundtrip(model, tmp_path)
    with zipfile.ZipFile(restored) as archive:
        names = archive.namelist()
        sheet = archive.read("xl/dialogsheets/sheet1.xml").decode()
        assert archive.read("xl/drawings/vmlDrawing1.vml") == vml
        assert "../drawings/vmlDrawing1.vml" in archive.read("xl/dialogsheets/_rels/sheet1.xml.rels").decode()
        types = archive.read("[Content_Types].xml").decode()
    assert not [n for n in names if n.startswith("xl/worksheets/sheet3")]
    assert sheet.startswith("<dialogsheet ") and sheet.endswith("</dialogsheet>")
    assert "<sheetData" not in sheet and "<dimension" not in sheet and "<legacyDrawing " in sheet
    assert "spreadsheetml.dialogsheet+xml" in types
    assert diff_models(model, again, ignore_cached=True) == []


def test_headers_openpyxl_cannot_parse(tmp_path):
    """openpyxl drops a header or footer whose text does not start with a
    section code (&L, &C, &R) or has an empty section; they are read from
    the file and written back as they are."""
    source = tmp_path / "headers.xlsx"
    wb = Workbook()
    wb.active["A1"] = 1
    wb.save(source)
    texts = {"oddHeader": "&C", "oddFooter": "&A&RPage &P", "firstFooter": "Page &P of &N"}
    element = ('<headerFooter differentFirst="1">'
               + "".join(f"<{name}>{text.replace('&', '&amp;')}</{name}>" for name, text in texts.items())
               + "</headerFooter>")
    _rewrite(source, {"xl/worksheets/sheet1.xml": lambda xml: re.sub(
        r"(<pageMargins\b[^>]*/>)", lambda m: m.group(1) + element, xml, count=1)})
    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    assert model["sheets"][0]["print"]["headerFooter"] == {"differentFirst": True, **texts}
    restored, again = _roundtrip(model, tmp_path)
    with zipfile.ZipFile(restored) as archive:
        sheet = archive.read("xl/worksheets/sheet1.xml").decode()
    assert "<firstFooter>Page &amp;P of &amp;N</firstFooter>" in sheet and "<oddHeader>&amp;C</oddHeader>" in sheet
    assert again["sheets"][0]["print"]["headerFooter"] == model["sheets"][0]["print"]["headerFooter"]


def test_empty_formula_and_date_written_as_text(tmp_path):
    """``<f/>`` stays a formula (openpyxl would write "=" as text); a date
    written as text (t="d") reads as midnight of that day, as after import."""
    source = tmp_path / "cells.xlsx"
    wb = Workbook()
    wb.active["A1"] = 1
    wb.active["A2"] = 2
    wb.active["A2"].number_format = "yyyy-mm-dd"
    wb.save(source)
    _rewrite(source, {"xl/worksheets/sheet1.xml": lambda xml: re.sub(
        r'<c r="A2"( s="\d+")?.*?</c>', r'<c r="A2"\1 t="d"><v>1990-01-01</v></c>', re.sub(
            r'<c r="A1".*?</c>', '<c r="A1"><f ca="1"/><v>0</v></c>', xml))})
    model = export_model(source)
    cells = model["sheets"][0]["cells"]
    assert cells["A1"]["t"] == "f" and cells["A1"]["f"] == "="
    assert cells["A2"]["v"] == "1990-01-01T00:00:00"
    assert roundtrip_diff(model) == []


def test_threaded_comment_text_preserving_spaces():
    from xlsx2txt.threads import read_threads

    xml = ('<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">'
           '<threadedComment ref="C2" id="{1}"><text xml:space="preserve">testing\n</text></threadedComment>'
           '<threadedComment ref="C3" id="{2}"><text xml:space="preserve"/></threadedComment></ThreadedComments>')
    assert read_threads(xml) == [{"ref": "C2", "id": "{1}", "text": "testing\n"},
                                 {"ref": "C3", "id": "{2}", "text": ""}]


def test_jpeg_picture_named_png(tmp_path):
    """openpyxl writes a picture under the extension of its format."""
    from io import BytesIO

    from openpyxl.drawing.image import Image
    from PIL import Image as PILImage

    buffer = BytesIO()
    PILImage.new("RGB", (4, 4), "green").save(buffer, format="JPEG")
    source = tmp_path / "jpeg.xlsx"
    wb = Workbook()
    wb.active.add_image(Image(BytesIO(buffer.getvalue())), "B2")
    wb.save(source)
    with zipfile.ZipFile(source) as archive:
        parts = {name.replace("image1.jpeg", "image1.png"): archive.read(name) for name in archive.namelist()}
    rels = "xl/drawings/_rels/drawing1.xml.rels"
    parts[rels] = parts[rels].replace(b"image1.jpeg", b"image1.png")
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    model = export_model(source)
    assert model["sheets"][0]["images"][0]["file"].endswith(".jpeg")
    assert roundtrip_diff(model) == []


def test_bmp_picture_kept_as_bmp(tmp_path):
    """openpyxl writes BMP and TIFF pictures as PNG data under their own
    extension: the picture is written as it was."""
    from io import BytesIO

    from openpyxl.drawing.image import Image
    from PIL import Image as PILImage

    buffer = BytesIO()
    PILImage.new("RGB", (4, 4), "green").save(buffer, format="BMP")
    bmp = buffer.getvalue()
    source = tmp_path / "bmp.xlsx"
    wb = Workbook()
    image = Image(BytesIO(bmp))
    image._data = lambda: bmp  # as Excel stores it
    wb.active.add_image(image, "B2")
    wb.save(source)
    model = export_model(source)
    assert model["sheets"][0]["images"][0]["file"].endswith(".bmp")
    assert roundtrip_diff(model) == []
    import_model(model, tmp_path / "out.xlsx")
    with zipfile.ZipFile(tmp_path / "out.xlsx") as archive:
        assert archive.read("xl/media/image1.bmp") == bmp


def test_ribbon_customisation_without_macros(tmp_path):
    """A custom ribbon tab (customUI) of a workbook without macros, with its
    picture; with macros it goes with the VBA project."""
    source = tmp_path / "ribbon.xlsx"
    wb = Workbook()
    wb.active["A1"] = 1
    wb.save(source)
    ui = ('<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"><ribbon><tabs><tab id="t" '
          'label="Tools"><group id="g" label="Print"><button id="b" image="logo" label="Preview" '
          'onAction="Preview"/></group></tab></tabs></ribbon></customUI>')
    _rewrite(source, {
        "customUI/customUI14.xml": lambda _: ui,
        "customUI/_rels/customUI14.xml.rels": lambda _: (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship '
            'Id="logo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
            'Target="images/logo.png"/></Relationships>'),
        "customUI/images/logo.png": lambda _: "PNG",
        "_rels/.rels": lambda xml: xml.replace("</Relationships>", '<Relationship Id="rId9" Type="http://schemas.'
                                              'microsoft.com/office/2007/relationships/ui/extensibility" '
                                              'Target="customUI/customUI14.xml"/></Relationships>'),
    })
    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    assert model["workbook"]["parts"]["package"][0]["part"] == "customUI/customUI14.xml"
    restored, again = _roundtrip(model, tmp_path)
    with zipfile.ZipFile(restored) as archive:
        assert archive.read("customUI/customUI14.xml").decode() == ui
        assert archive.read("customUI/images/logo.png") == b"PNG"
        assert 'Id="logo"' in archive.read("customUI/_rels/customUI14.xml.rels").decode()
        assert "ui/extensibility" in archive.read("_rels/.rels").decode()
    assert diff_models(model, again, ignore_cached=True) == []


def test_a_sheet_without_a_format_of_its_rows(tmp_path):
    """SheetJS writes no <sheetFormatPr>: rows are as high as the default font
    asks; the restored file had openpyxl's 15 points."""
    source, target = tmp_path / "book.xlsx", tmp_path / "restored.xlsx"
    wb = Workbook()
    wb.active["A1"] = 5
    wb.save(source)
    part = "xl/worksheets/sheet1.xml"
    _rewrite(source, {part: lambda xml: re.sub(r"<sheetFormatPr[^>]*/>", "", xml)})
    model = export_model(source)
    assert "format" not in model["sheets"][0]
    import_model(model, target)
    with zipfile.ZipFile(target) as archive:
        assert b"sheetFormatPr" not in archive.read(part)
    model["sheets"][0]["format"] = {"defaultRowHeight": 20, "customHeight": True}  # as added by hand
    import_model(model, target)
    assert export_model(target)["sheets"][0]["format"] == {
        "baseColWidth": 8, "defaultRowHeight": 20.0, "customHeight": True}


def test_the_list_of_an_advanced_filter(tmp_path):
    """Data > Advanced filters a list in place without an <autoFilter>: only
    a hidden name says which list, and it was dropped."""
    source, target = tmp_path / "book.xlsx", tmp_path / "restored.xlsx"
    wb = Workbook()
    wb.active.append(["Name"])
    wb.save(source)
    name = '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Sheet!$A$1:$B$9</definedName>'
    _rewrite(source, {"xl/workbook.xml": lambda xml: re.sub(
        r"<definedNames\s*/>|(?=<calcPr)", f"<definedNames>{name}</definedNames>", xml, count=1)})
    model = export_model(source)
    assert model["sheets"][0]["definedNames"] == [
        {"name": "_xlnm._FilterDatabase", "value": "Sheet!$A$1:$B$9", "hidden": True}]
    import_model(model, target)
    assert diff_models(model, export_model(target), ignore_cached=True) == []
    model["sheets"][0]["autoFilter"] = "A1:A5"  # a filter added by hand has a name of its own
    import_model(model, target)
    with zipfile.ZipFile(target) as archive:
        names = re.findall(r"<definedName\b.*?</definedName>", archive.read("xl/workbook.xml").decode())
    assert len(names) == 1 and "$A$1:$A$5" in names[0]
    assert "definedNames" not in export_model(target)["sheets"][0]


def test_the_font_of_a_book_without_named_styles(tmp_path):
    """Apache POI writes no <cellStyles>: openpyxl's own Normal (Calibri) took
    the place of the first format of a style, and columns and rows, which are
    measured with its font, got another size."""
    source, target = tmp_path / "book.xlsx", tmp_path / "restored.xlsx"
    for without in ("", r"|<cellStyleXfs.*?</cellStyleXfs>"):
        wb = Workbook()
        wb.active["A1"] = 5
        wb.active["A2"].font = Font(name="Courier New", sz=20)
        wb.save(source)
        _rewrite(source, {"xl/styles.xml": lambda xml: re.sub(
            "<cellStyles.*?</cellStyles>" + without, "", re.sub(
                "<fonts.*?</font>", '<fonts><font><sz val="10"/><name val="Arial"/></font>', xml, count=1))})
        model = export_model(source)
        assert model["manifest"]["warnings"] == []
        normal, = model["styles"]["namedStyles"]
        assert normal["name"] == "Normal" and model["styles"]["fonts"][normal["font"]]["name"] == "Arial"
        import_model(model, target)
        restored = load_workbook(target)
        assert (restored._named_styles["Normal"].font.name, restored._named_styles["Normal"].font.sz) == ("Arial", 10)
        assert restored.active["A2"].font.name == "Courier New"
        assert diff_models(model, export_model(target), ignore_cached=True) == []


def test_a_book_of_a_beta_of_excel_2007(tmp_path):
    """Its namespace is not the standard's: the export was empty, without a
    warning."""
    source, target = tmp_path / "book.xlsx", tmp_path / "restored.xlsx"
    wb = Workbook()
    wb.active["A1"] = 5
    wb.save(source)
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    beta = "http://schemas.microsoft.com/office/excel/2006/2"
    _rewrite(source, {**{part: lambda xml: xml.replace(main, beta) for part in (
        "xl/workbook.xml", "xl/styles.xml", "xl/worksheets/sheet1.xml")},
        "xl/theme/theme1.xml": lambda xml: xml.replace("drawingml/2006/main", "drawingml/2006/3/main")})
    model = export_model(source)
    assert model["sheets"][0]["cells"]["A1"]["v"] == 5
    assert any(beta in warning for warning in model["manifest"]["warnings"])
    import_model(model, target)
    with zipfile.ZipFile(target) as archive:
        assert b"2006/3/" not in archive.read("xl/theme/theme1.xml")
        assert main.encode() in archive.read("xl/workbook.xml")


def test_an_array_formula_without_a_range(tmp_path):
    """ref="" was exported as no text, and came back as none."""
    source, target = tmp_path / "book.xlsx", tmp_path / "restored.xlsx"
    wb = Workbook()
    wb.active["A1"] = ArrayFormula("A1", "=SUM(B1:B3*2)")
    wb.save(source)
    _rewrite(source, {"xl/worksheets/sheet1.xml": lambda xml: xml.replace('ref="A1"', 'ref=""')})
    model = export_model(source)
    assert model["sheets"][0]["cells"]["A1"]["fRef"] == "A1"
    import_model(model, target)
    assert diff_models(model, export_model(target), ignore_cached=True) == []


def test_a_table_with_an_id_there_cannot_be(tmp_path):
    source, target = tmp_path / "book.xlsx", tmp_path / "restored.xlsx"
    wb = Workbook()
    wb.active.append(["a", "b"])
    wb.active.append([1, 2])
    wb.active.add_table(Table(displayName="T", ref="A1:B2"))
    wb.save(source)
    _rewrite(source, {"xl/tables/table1.xml": lambda xml: re.sub(r'\bid="1"( name="T")', r'id="-1"\1', xml, count=1)})
    model = export_model(source)
    assert ' id="1"' in model["sheets"][0]["tables"][0].split(">")[0]
    import_model(model, target)
    assert diff_models(model, export_model(target), ignore_cached=True) == []
