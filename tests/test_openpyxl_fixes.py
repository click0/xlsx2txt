"""Parts of Excel files openpyxl cannot read on its own (xlsx2txt.openpyxl_fixes,
exporter.readable_package): the workbook is exported instead of failing."""

import re
import zipfile
from pathlib import Path
from xml.etree.ElementTree import fromstring, tostring

import pytest
from openpyxl import Workbook
from openpyxl.pivot.cache import CacheField, Consolidation

import xlsx2txt  # noqa: F401  (applies the fixes)
from xlsx2txt import export_model
from xlsx2txt.converter import roundtrip_diff

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _plain(xml: bytes) -> str:
    return re.sub(r"\s+", " ", re.sub(r"ns0:|:ns0| xmlns=\"[^\"]*\"", "", xml.decode()))


def test_grouped_cache_field():
    xml = (f'<cacheField xmlns="{MAIN}" name="Region2" numFmtId="0" databaseField="0"><fieldGroup base="0">'
           '<discretePr count="3"><x v="1"/><x v="0"/><x v="1"/></discretePr><groupItems count="2">'
           '<s v="Group1"/><s v="Group2"/></groupItems></fieldGroup></cacheField>')
    field = CacheField.from_tree(fromstring(xml))
    assert [item.v for item in field.fieldGroup.discretePr] == [1, 0, 1]
    written = _plain(tostring(field.to_tree()))
    assert '<discretePr count="3"><x v="1" /><x v="0" /><x v="1" /></discretePr>' in written


def test_consolidation_pages():
    xml = (f'<consolidation xmlns="{MAIN}"><pages count="2"><page count="2"><pageItem name="Cakes"/>'
           '<pageItem name="Taxes"/></page><page count="1"><pageItem name="Tax1"/></page></pages>'
           '<rangeSets count="1"><rangeSet i1="0" ref="A1:B3" sheet="Data"/></rangeSets></consolidation>')
    consolidation = Consolidation.from_tree(fromstring(xml))
    assert [[item.name for item in page.pageItem] for page in consolidation.pages] == [["Cakes", "Taxes"], ["Tax1"]]
    written = _plain(tostring(consolidation.to_tree()))
    assert ('<pages count="2"><page count="2"><pageItem name="Cakes" /><pageItem name="Taxes" /></page>'
            '<page count="1"><pageItem name="Tax1" /></page></pages>') in written


def _rewrite(path, part, change):
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts[part] = change(parts[part].decode()).encode()
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def _workbook(tmp_path):
    path = tmp_path / "book.xlsx"
    wb = Workbook()
    wb.active["A1"] = 1
    wb.active["A2"] = "text"
    wb.save(path)
    return path


def test_empty_fill_and_style_without_name(tmp_path):
    """LibreOffice writes <fill/>; a cell style's name is optional."""
    path = _workbook(tmp_path)
    _rewrite(path, "xl/styles.xml", lambda xml: re.sub(
        r'<fills count="\d+">', '<fills count="3"><fill/>', xml, count=1).replace(
        '<cellStyle name="Normal" xfId="0" builtinId="0"', '<cellStyle xfId="0" builtinId="0"'))
    model = export_model(path)
    assert model["manifest"]["warnings"] == []
    assert "namedStyles" not in model["styles"]  # only the default "Normal", not a style named "Style 0"
    assert roundtrip_diff(model) == []


def test_conditional_formatting_with_an_unknown_operator(tmp_path):
    path = _workbook(tmp_path)
    rule = ('<conditionalFormatting sqref="A1"><cfRule type="expression" dxfId="0" priority="1" '
            'operator="expression"><formula>A1&gt;0</formula></cfRule></conditionalFormatting>')
    _rewrite(path, "xl/worksheets/sheet1.xml", lambda xml: xml.replace("</sheetData>", "</sheetData>" + rule))
    _rewrite(path, "xl/styles.xml", lambda xml: re.sub(
        r'<dxfs count="0"\s*/>|(?=<tableStyles)', '<dxfs count="1"><dxf><font><b/></font></dxf></dxfs>', xml, count=1))
    model = export_model(path)
    assert model["manifest"]["warnings"] == [
        "openpyxl: Conditional formatting rule with an unknown operator 'expression': the operator is dropped"]
    assert len(model["sheets"][0]["conditionalFormatting"]) == 1
    assert roundtrip_diff(model) == []


def test_alternative_content_in_styles(tmp_path):
    """Hancom Office wraps fonts and formats in mc:AlternateContent: the
    fallback is what other applications read."""
    path = _workbook(tmp_path)
    mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    font = (f'<mc:AlternateContent xmlns:mc="{mc}"><mc:Choice xmlns:hs="urn:hs" Requires="hs"><font hs:extension="1">'
            '<sz val="9"/><name val="Batang"/><hs:ratio val="100"/></font></mc:Choice><mc:Fallback><font>'
            '<sz val="9"/><name val="Batang"/></font></mc:Fallback></mc:AlternateContent>')
    xf = (f'<mc:AlternateContent xmlns:mc="{mc}"><mc:Choice xmlns:hs="urn:hs" Requires="hs"><xf numFmtId="0" '
          'fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" hs:extension="1"/></mc:Choice><mc:Fallback>'
          '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></mc:Fallback>'
          '</mc:AlternateContent>')

    def change(xml):
        xml = re.sub(r'<fonts count="\d+">(.*?)</fonts>', lambda m: f'<fonts count="2">{m.group(1)}{font}</fonts>',
                     xml, count=1, flags=re.S)
        return re.sub(r'<cellXfs count="\d+">(.*?)</cellXfs>', lambda m: f'<cellXfs count="2">{m.group(1)}{xf}</cellXfs>',
                      xml, count=1, flags=re.S)

    _rewrite(path, "xl/styles.xml", change)
    _rewrite(path, "xl/worksheets/sheet1.xml", lambda xml: re.sub(r'<c r="A2"', '<c r="A2" s="1"', xml))
    model = export_model(path)
    assert model["manifest"]["warnings"] == [
        "Styles: alternative content for other applications (e.g. Hancom Office) is exported as its fallback "
        "for applications without it"]
    style = model["styles"]["cellStyles"][model["sheets"][0]["cells"]["A2"]["s"]]
    assert model["styles"]["fonts"][style["font"]]["name"] == "Batang"
    assert roundtrip_diff(model) == []


def test_cell_format_the_workbook_does_not_have(tmp_path):
    """A cell, row or column referring to a format past the end of the list
    gets the default format instead of failing."""
    path = _workbook(tmp_path)

    def change(xml):
        xml = xml.replace('<c r="A2"', '<c r="A2" s="384"').replace('<row r="2"', '<row r="2" s="57" customFormat="1"')
        return xml.replace("<sheetData>", '<cols><col min="2" max="2" width="12" style="71" customWidth="1"/></cols>'
                           "<sheetData>")

    _rewrite(path, "xl/worksheets/sheet1.xml", change)
    model = export_model(path)
    assert model["manifest"]["warnings"] == [
        "openpyxl: Cells refer to cell formats the workbook does not have (it has 1): they get the default format"]
    assert model["sheets"][0]["cells"]["A2"]["v"] == "text"
    assert roundtrip_diff(model) == []


FPB = "http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"
CHECKBOX = (f'<extLst><ext uri="{{C7286773-470A-42A8-94C5-96B5CB345126}}" xmlns:xfpb="{FPB}">'
            '<xfpb:xfComplement i="0"/></ext></extLst>')
TABLE_CHECKBOX = (f'<extLst><ext uri="{{0417FA29-78FA-4A13-93AC-8FF0FAFDF519}}" xmlns:xfpb="{FPB}">'
                  '<xfpb:DXFComplement i="0"/></ext></extLst>')


def test_checkboxes_in_cells(tmp_path):
    """A checkbox is a cell format with an extension (and a feature property
    bag part); a table column of checkboxes has one on its differential
    format. openpyxl drops both: a format that differs only by it is merged
    with the default one."""
    from openpyxl.worksheet.table import Table

    from xlsx2txt.importer import import_model
    from xlsx2txt.text import render_text

    path = tmp_path / "book.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append(["Task", "Done"])
    ws.append(["Plan", True])
    ws.append(["Build", False])
    ws.row_dimensions[5].height = 20
    ws.add_table(Table(displayName="Tasks", ref="A1:B3"))
    wb.save(path)

    bag = (f'<FeaturePropertyBags xmlns="{FPB}"><bag type="Checkbox"/><bag type="XFControls"><bagId '
           'k="CellControl">0</bagId></bag><bag type="XFComplement"><bagId k="XFControls">1</bagId></bag><bag '
           'type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>2'
           '</bagId></a></bag></FeaturePropertyBags>')
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name).decode() for name in archive.namelist()}
    styles = re.sub(r'<cellXfs count="1">(.*?)</cellXfs>', lambda m: (
        f'<cellXfs count="2">{m.group(1)}<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0">'
        f'{CHECKBOX}</xf></cellXfs>'), parts["xl/styles.xml"], flags=re.S)
    parts["xl/styles.xml"] = re.sub(r'<dxfs count="0"\s*/>|(?=<tableStyles)',
                                    f'<dxfs count="1"><dxf>{TABLE_CHECKBOX}</dxf></dxfs>', styles, count=1)
    sheet = parts["xl/worksheets/sheet1.xml"]
    sheet = re.sub(r'<c r="(B[23])"', r'<c r="\1" s="1"', sheet)
    parts["xl/worksheets/sheet1.xml"] = sheet.replace('<row r="5"', '<row r="5" s="1" customFormat="1"')
    table = next(name for name in parts if name.startswith("xl/tables/"))
    parts[table] = parts[table].replace('name="Done"', 'name="Done" dataDxfId="0"')
    parts["xl/featurePropertyBag/featurePropertyBag.xml"] = bag
    parts["xl/_rels/workbook.xml.rels"] = parts["xl/_rels/workbook.xml.rels"].replace(
        "</Relationships>", '<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2022/11/'
        'relationships/FeaturePropertyBag" Target="featurePropertyBag/featurePropertyBag.xml"/></Relationships>')
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
        "</Types>", '<Override PartName="/xl/featurePropertyBag/featurePropertyBag.xml" '
        'ContentType="application/vnd.ms-excel.featurepropertybag+xml"/></Types>')
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)

    model = export_model(path)
    assert model["manifest"]["warnings"] == []
    sheet_model = model["sheets"][0]
    checkbox = model["styles"]["cellStyles"][sheet_model["cells"]["B2"]["s"]]
    assert checkbox["extLst"] == CHECKBOX.replace("<extLst>", f'<extLst xmlns="{MAIN}">')
    assert sheet_model["cells"]["B3"]["s"] == sheet_model["cells"]["B2"]["s"]
    assert sheet_model["dimensions"]["rows"]["5"]["s"] == sheet_model["cells"]["B2"]["s"]
    assert "xfpb:DXFComplement" in next(iter(sheet_model["dxfs"].values()))["extLst"]
    assert "B2: True  [checkbox]" in render_text(model)
    assert roundtrip_diff(model) == []

    import_model(model, tmp_path / "out.xlsx")
    with zipfile.ZipFile(tmp_path / "out.xlsx") as archive:
        written = archive.read("xl/styles.xml").decode()
        assert written.count("<xfpb:xfComplement i=\"0\"/>") == 1  # one format, byte for byte
        assert "<xfpb:DXFComplement i=\"0\"/>" in written
        assert archive.read("xl/featurePropertyBag/featurePropertyBag.xml").decode() == bag


def test_print_area_of_whole_rows_and_columns(tmp_path):
    """openpyxl reads print areas of cells only and dropped these."""
    from openpyxl.reader.excel import load_workbook

    from xlsx2txt.importer import import_model

    path = _workbook(tmp_path)
    _rewrite(path, "xl/workbook.xml", lambda xml: re.sub(r"<definedNames\s*/>", (
        '<definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">'
        "Sheet!$A$1:$B$2,Sheet!$4:$6,Sheet!$D:$E</definedName></definedNames>"), xml))
    model = export_model(path)
    assert model["manifest"]["warnings"] == []
    assert model["sheets"][0]["print"]["area"] == "'Sheet'!$A$1:$B$2,'Sheet'!$4:$6,'Sheet'!$D:$E"
    assert roundtrip_diff(model) == []
    import_model(model, tmp_path / "out.xlsx")
    with zipfile.ZipFile(tmp_path / "out.xlsx") as archive:
        assert "'Sheet'!$4:$6,'Sheet'!$D:$E</definedName>" in archive.read("xl/workbook.xml").decode()
    assert load_workbook(tmp_path / "out.xlsx").active.print_area == "'Sheet'!$A$1:$B$2,'Sheet'!$4:$6,'Sheet'!$D:$E"


@pytest.mark.parametrize("prefix", ["", "x:"])
def test_differential_format_switching_off(tmp_path, prefix):
    """A conditional format that switches bold off and removes the fill and a
    border (<b val="0"/>, patternType="none", <right/>): openpyxl reads "none"
    as no fill (solid in a differential format) and writes nothing for False
    or for a side without a style."""
    import re
    import zipfile

    from openpyxl import Workbook
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Font
    from xml.etree import ElementTree

    from xlsx2txt import export_model
    from xlsx2txt.converter import roundtrip_diff
    from xlsx2txt.importer import import_model

    path = tmp_path / "off.xlsx"
    wb = Workbook()
    ws = wb.active
    ws["A1"] = 5
    ws["A1"].font = Font(b=True)
    ws.conditional_formatting.add("A1", CellIsRule(operator="greaterThan", formula=["1"], font=Font(color="FFFF0000")))
    wb.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    p = prefix
    dxf = (f'<{p}dxf{" xmlns:x=" + chr(34) + "http://schemas.openxmlformats.org/spreadsheetml/2006/main" + chr(34) if p else ""}>'
           f'<{p}font><{p}b val="0"/><{p}color rgb="FFFF0000"/></{p}font><{p}fill><{p}patternFill patternType="none"/>'
           f'</{p}fill><{p}border><{p}right/></{p}border></{p}dxf>')
    styles = re.sub(r"<dxf>.*?</dxf>", dxf, parts["xl/styles.xml"].decode(), count=1, flags=re.S)
    parts["xl/styles.xml"] = styles.encode()
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    model = export_model(path)
    rule = model["sheets"][0]["conditionalFormatting"][0]["rules"][0]
    assert '<b val="0"/>' in rule["dxf"]["xml"].replace(p, "") and 'patternType="none"' in rule["dxf"]["xml"]
    assert roundtrip_diff(model) == []
    import_model(model, tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        written = archive.read("xl/styles.xml").decode()
    ElementTree.fromstring(written)  # well-formed
    dxfs = re.search(r"<dxfs.*</dxfs>", written, re.S).group(0)
    assert f'<{p}b val="0"' in dxfs and 'patternType="none"' in dxfs and f"<{p}right" in dxfs
    assert export_model(tmp_path / "again.xlsx")["sheets"][0]["conditionalFormatting"] == \
        model["sheets"][0]["conditionalFormatting"]


def test_attributes_openpyxl_cannot_take_are_dropped(tmp_path):
    """Files Excel repairs: an attribute openpyxl does not know (added by some
    generator), a value its model refuses (a sheet state "show", a color
    "FED+", an indent "three"). openpyxl failed to read the whole workbook;
    the attribute is now dropped with a warning."""
    path = _workbook(tmp_path)
    _rewrite(path, "xl/workbook.xml", lambda xml: xml.replace('state="visible"', 'state="show"', 1))
    _rewrite(path, "xl/styles.xml", lambda xml: xml.replace('<cellXfs count="1"><xf ', '<cellXfs count="1"><xf '
                                                             'generatorCount="7" ', 1)
             .replace('<color theme="1"', '<color rgb="FED+"', 1))
    model = export_model(path)
    warnings = "\n".join(model["manifest"]["warnings"])
    assert "<sheet>: attribute state='show' cannot be read and is dropped" in warnings
    assert "<xf>: attribute generatorCount='7' cannot be read and is dropped (unknown attribute)" in warnings
    assert "attribute rgb='FED+' cannot be read and is dropped" in warnings
    assert model["sheets"][0]["cells"]["A1"]["v"] == 1
    assert roundtrip_diff(model) == []


def test_drawings_are_not_read_leniently(tmp_path):
    """Leniency is for the parts openpyxl must read; a drawing or chart it
    cannot read is handled by xlsx2txt (kept as stored), so its errors stay."""
    from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing
    from xml.etree.ElementTree import fromstring as parse

    node = parse('<wsDr xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" bogus="1"/>')
    with pytest.raises(TypeError):
        SpreadsheetDrawing.from_tree(node)


def test_threshold_given_by_a_name(tmp_path):
    """A data bar's threshold can be a formula or a name (<cfvo val=
    "TotalMonthlyIncome">); openpyxl took only numbers and dropped the rule."""
    path = _workbook(tmp_path)
    rule = ('<conditionalFormatting sqref="A1"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="num" '
            'val="0"/><cfvo type="num" val="Limit"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>')
    _rewrite(path, "xl/worksheets/sheet1.xml", lambda xml: xml.replace("</sheetData>", "</sheetData>" + rule))
    model = export_model(path)
    (block,) = model["sheets"][0]["conditionalFormatting"]
    assert 'val="Limit"' in block["rules"][0]["dataBar"]
    assert not [w for w in model["manifest"]["warnings"] if "dropped" in w or "discarded" in w]
    assert roundtrip_diff(model) == []


def test_sheet_without_its_part_is_reported(tmp_path):
    """openpyxl skips a sheet whose part is missing: the loss is reported, and
    a model left with no sheet is refused by import with a clear error."""
    from xlsx2txt.compare import validate_model
    from xlsx2txt.importer import import_model

    path = _workbook(tmp_path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist() if name != "xl/worksheets/sheet1.xml"}
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    model = export_model(path)
    assert model["sheets"] == []
    assert any("Sheet 'Sheet' is listed in the workbook but its part is missing" in w
               for w in model["manifest"]["warnings"])
    assert "the workbook has no sheets: Excel needs at least one" in validate_model(model)
    with pytest.raises(ValueError, match="no sheets"):
        import_model(model, tmp_path / "again.xlsx")


def test_cells_outside_the_sheet_are_left_out(tmp_path):
    """A broken file may hold a cell A0: openpyxl reads it but cannot write
    it, so the export could not be imported. Such cells are left out, as
    Excel does when it repairs the file, with a warning."""
    from xlsx2txt.importer import import_model

    path = _workbook(tmp_path)
    _rewrite(path, "xl/worksheets/sheet1.xml",
             lambda xml: xml.replace("<sheetData>", '<sheetData><row r="0"><c r="A0"><v>7</v></c></row>', 1))
    model = export_model(path)
    assert "A0" not in model["sheets"][0]["cells"] and model["sheets"][0]["cells"]["A1"]["v"] == 1
    assert any("1 cell(s) outside the sheet" in w for w in model["manifest"]["warnings"])
    import_model(model, tmp_path / "again.xlsx")


def test_merged_cells_keep_their_formats(tmp_path):
    """openpyxl replaced the cells of a merged range with unformatted ones and
    gave the edges the borders of the top left cell; Excel keeps the format
    of each cell. A range over a whole column made a million cells (and took
    minutes): only the cells the file has are kept."""
    from openpyxl.styles import Border, PatternFill, Side

    wb = Workbook()
    ws = wb.active
    ws["A1"] = "title"
    ws["A1"].border = Border(top=Side(style="thick"))
    ws["B2"].fill = PatternFill("solid", fgColor="FFFF00")
    ws["B2"].border = Border(bottom=Side(style="thin"))
    ws["D3"] = 4
    path = tmp_path / "merged.xlsx"
    wb.save(path)
    _rewrite(path, "xl/worksheets/sheet1.xml", lambda xml: xml.replace(
        "</sheetData>", '</sheetData><mergeCells count="2"><mergeCell ref="A1:B2"/>'
        '<mergeCell ref="C1:C1048576"/></mergeCells>', 1))
    model = export_model(path)
    cells = model["sheets"][0]["cells"]
    assert sorted(cells) == ["A1", "B2", "D3"]
    styles = model["styles"]["cellStyles"]
    b2 = styles[cells["B2"]["s"]]
    assert "v" not in cells["B2"] and b2.get("fill") and b2.get("border")
    assert roundtrip_diff(model) == []


def test_cell_references_that_are_not_ones(tmp_path):
    """A cell reference that is not one (r="B", r="1_1") made openpyxl fail to
    read the workbook; the cell now takes its place after the one before, as
    Excel does, with a warning. A boolean written true or false is read."""
    path = _workbook(tmp_path)
    _rewrite(path, "xl/worksheets/sheet1.xml", lambda xml: re.sub(
        r'<row r="1"[^>]*>.*?</row>',
        '<row r="1"><c r="A1"><v>1</v></c><c r="1_1"><v>2</v></c><c r="B"><v>3</v></c>'
        '<c r="D1" t="b"><v>true</v></c><c r="E1" t="b"><v>false</v></c></row>', xml, count=1))
    model = export_model(path)
    cells = model["sheets"][0]["cells"]
    assert [cells[c]["v"] for c in ("A1", "B1", "C1")] == [1, 2, 3]
    assert (cells["D1"]["v"], cells["E1"]["v"]) == (True, False)
    warnings = [w for w in model["manifest"]["warnings"] if "not a cell reference" in w]
    assert len(warnings) == 1 and "r='1_1'" in warnings[0]
    assert roundtrip_diff(model) == []


def test_external_link_without_cached_values(tmp_path):
    """An empty <sheetDataSet/> in a link to another workbook made openpyxl
    fail to read the workbook."""
    from openpyxl.workbook.external_link.external import ExternalSheetDataSet

    assert ExternalSheetDataSet.from_tree(fromstring(f'<sheetDataSet xmlns="{MAIN}"/>')).sheetData == []


def test_attribute_in_another_letter_case(tmp_path):
    """builtInId (for builtinId) made openpyxl fail to read the styles; it is
    read under its name, with a warning."""
    path = tmp_path / "book.xlsx"
    wb = Workbook()
    wb.active["A1"] = 1
    wb.active["A1"].style = "Good"
    wb.save(path)
    _rewrite(path, "xl/styles.xml", lambda xml: xml.replace('builtinId="26"', 'builtInId="26"'))
    model = export_model(path)
    assert any(style.get("builtinId") == 26 for style in model["styles"]["namedStyles"])
    assert any("attribute builtInId is read as builtinId" in w for w in model["manifest"]["warnings"])


def test_part_names_with_backslashes(tmp_path):
    """Some tools write part names with backslashes and [content_types].xml
    in lower case; Excel opens such files, openpyxl did not."""
    path = _workbook(tmp_path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            name = "[content_types].xml" if name == "[Content_Types].xml" else name.replace("/", "\\")
            archive.writestr(name, content)
    model = export_model(path)
    assert model["sheets"][0]["cells"]["A2"]["v"] == "text"
    assert any("backslashes" in w for w in model["manifest"]["warnings"])
    assert not any("unknown part" in w for w in model["manifest"]["warnings"])
    assert roundtrip_diff(model) == []


@pytest.mark.parametrize("content, message", [
    (bytes.fromhex("d0cf11e0a1b11ae1") + "EncryptedPackage".encode("utf-16-le"), "encrypted with a password"),
    (bytes.fromhex("d0cf11e0a1b11ae1") + b"\0" * 64, "Excel 97-2003"),
    (b"just text", "not a zip package"),
])
def test_files_that_are_not_packages(tmp_path, content, message):
    path = tmp_path / "book.xlsx"
    path.write_bytes(content)
    with pytest.raises(ValueError, match=message):
        export_model(path)


def test_top_left_cell_of_a_merged_range_keeps_its_borders(tmp_path):
    """openpyxl gave the top left cell of a merged range the right and
    bottom borders of the bottom right one when it read the file."""
    from openpyxl.styles import Border, Side

    wb = Workbook()
    ws = wb.active
    ws["A1"] = "title"
    ws["A3"].border = Border(right=Side(style="thick"), bottom=Side(style="thick"))
    path = tmp_path / "merged.xlsx"
    wb.save(path)
    _rewrite(path, "xl/worksheets/sheet1.xml", lambda xml: xml.replace(
        "</sheetData>", '</sheetData><mergeCells count="1"><mergeCell ref="A1:A3"/></mergeCells>', 1))
    model = export_model(path)
    assert "s" not in model["sheets"][0]["cells"]["A1"]
    assert roundtrip_diff(model) == []


def test_many_merged_ranges(tmp_path):
    """openpyxl checked each merged range against all the others when the
    workbook was built: 50,000 ranges took hours."""
    import time

    from xlsx2txt.importer import import_model

    model = export_model(_workbook(tmp_path))
    model["sheets"][0]["mergedCells"] = [f"C{row}:D{row}" for row in range(1, 20001)]
    start = time.perf_counter()
    import_model(model, tmp_path / "again.xlsx")
    assert time.perf_counter() - start < 30
    again = export_model(tmp_path / "again.xlsx")
    assert len(again["sheets"][0]["mergedCells"]) == 20000


def test_overlapping_merged_ranges_are_left_to_openpyxl(tmp_path):
    from xlsx2txt.importer import import_model

    model = export_model(_workbook(tmp_path))
    model["sheets"][0]["mergedCells"] = ["C1:D4", "C2:D3", "F1:F2"]
    import_model(model, tmp_path / "again.xlsx")
    assert sorted(export_model(tmp_path / "again.xlsx")["sheets"][0]["mergedCells"]) == ["C1:D4", "F1:F2"]


def test_last_results_of_formulas_in_one_reading(tmp_path, monkeypatch):
    """The last results of formulas were read by loading the workbook a
    second time (data_only), which took as long as the first: they are now
    kept while it is read."""
    from xlsx2txt import exporter

    wb = Workbook()
    ws = wb.active
    ws["A1"], ws["A2"], ws["B1"] = 2, "=A1*2", "=\"a\"&\"b\""
    path = tmp_path / "book.xlsx"
    wb.save(path)
    _rewrite(path, "xl/worksheets/sheet1.xml", lambda xml: xml.replace(
        "<f>A1*2</f><v />", "<f>A1*2</f><v>4</v>").replace(
        '<c r="B1"><f>"a"&amp;"b"</f><v />', '<c r="B1" t="str"><f>"a"&amp;"b"</f><v>ab</v>'))
    calls = []
    original = exporter.load_workbook
    monkeypatch.setattr(exporter, "load_workbook", lambda *a, **k: calls.append(k) or original(*a, **k))
    cells = export_model(path)["sheets"][0]["cells"]
    assert len(calls) == 1
    assert (cells["A2"]["v"], cells["B1"]["v"], cells["B1"]["vt"]) == (4, "ab", "s")


def _move_sheets_out(content: bytes) -> bytes:
    """The package with every sheet moved out of its folder into xl/ (as some
    tools write it), the workbook naming half of them with absolute paths."""
    import io

    with zipfile.ZipFile(io.BytesIO(content)) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    folders = ("worksheets", "chartsheets", "dialogsheets", "macrosheets")
    moved = {name: f"xl/out_{name.split('/')[1]}_{name.rsplit('/', 1)[1]}" for name in parts
             if re.fullmatch(rf"xl/({'|'.join(folders)})/[^/]+\.xml", name)}
    result = {}
    for name, data in parts.items():
        match = re.fullmatch(rf"xl/({'|'.join(folders)})/_rels/([^/]+\.xml)\.rels", name)
        if name in moved:
            result[moved[name]] = data
        elif match:  # targets were relative to xl/<folder>/, now to xl/
            new = moved[f"xl/{match.group(1)}/{match.group(2)}"]
            result[f"xl/_rels/{new[3:]}.rels"] = data.replace(b'Target="../', b'Target="')
        else:
            for number, (old, new) in enumerate(moved.items()):
                if name == "xl/_rels/workbook.xml.rels":
                    target = f"/{new}" if number % 2 else new[3:]
                    data = re.sub(rf'Target="(/xl/)?{old[3:]}"'.encode(), f'Target="{target}"'.encode(), data)
                elif name == "[Content_Types].xml":
                    data = data.replace(f'PartName="/{old}"'.encode(), f'PartName="/{new}"'.encode())
            result[name] = data
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        for name, data in result.items():
            archive.writestr(name, data)
    return buffer.getvalue()


EXAMPLE_FILES = sorted((Path(__file__).resolve().parent.parent / "examples").glob("*.xls[xm]"))


@pytest.mark.parametrize("example", EXAMPLE_FILES, ids=lambda p: p.stem)
def test_sheets_outside_their_folder(example, tmp_path):
    """Some tools write sheets as xl/sheet1.xml: their controls, shapes,
    extensions, threaded comments... were not read. Such sheets are now
    read as if they were in their folder."""
    from xlsx2txt import diff_models

    moved = tmp_path / example.name
    moved.write_bytes(_move_sheets_out(example.read_bytes()))
    with zipfile.ZipFile(moved) as archive:
        assert not any(n.startswith("xl/worksheets/") for n in archive.namelist())
    original, model = export_model(example), export_model(moved)
    assert diff_models(original, model) == []
    assert model["manifest"]["warnings"] == original["manifest"]["warnings"]


@pytest.mark.parametrize("encoding", ["ISO-8859-1", "UTF-16"])
def test_parts_in_another_encoding(tmp_path, encoding):
    """A sheet written in ISO-8859-1 (or UTF-16) made xlsx2txt fail: it reads
    the XML of parts as UTF-8. Such parts are converted first."""
    wb = Workbook()
    wb.active["A1"] = "Série"
    wb.active["A2"] = "x"
    path = tmp_path / "book.xlsx"
    wb.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    xml = parts["xl/worksheets/sheet1.xml"].decode("utf-8")
    xml = xml.replace("<sheetData>", '<sheetData><row r="3"><c r="A3" t="inlineStr"><is><t>Nº</t></is></c></row>', 1)
    xml = re.sub(r"^<\?xml[^>]*\?>", "", xml)
    parts["xl/worksheets/sheet1.xml"] = f'<?xml version="1.0" encoding="{encoding}"?>{xml}'.encode(
        encoding.lower())
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)
    model = export_model(path)
    cells = model["sheets"][0]["cells"]
    assert (cells["A1"]["v"], cells["A3"]["v"]) == ("Série", "Nº")
    assert roundtrip_diff(model) == []


def test_order_of_ranges_is_kept(tmp_path):
    """openpyxl wrote the ranges of a data validation or a conditional
    format sorted: "M7 J7 D7" came back as "D7 J7 M7"."""
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.worksheet.datavalidation import DataValidation

    from xlsx2txt.importer import import_model

    wb = Workbook()
    ws = wb.active
    ws["A1"] = 1
    ws.add_data_validation(DataValidation(type="whole", sqref="M7 J7 D7"))
    ws.conditional_formatting.add("G17:K17 D8:K8", CellIsRule(operator="equal", formula=["1"]))
    path = tmp_path / "book.xlsx"
    wb.save(path)
    _rewrite(path, "xl/worksheets/sheet1.xml", lambda xml: xml.replace('sqref="D7 J7 M7"', 'sqref="M7 J7 D7"')
             .replace('sqref="D8:K8 G17:K17"', 'sqref="G17:K17 D8:K8"'))
    model = export_model(path)
    assert model["sheets"][0]["dataValidations"][0]["sqref"] == "M7 J7 D7"
    import_model(model, tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        xml = archive.read("xl/worksheets/sheet1.xml").decode()
    assert 'sqref="M7 J7 D7"' in xml and 'sqref="G17:K17 D8:K8"' in xml


def test_openpyxl_is_loaded_without_lxml(tmp_path, monkeypatch):
    """openpyxl switches to lxml when it is installed, and xlsx2txt (which
    patches what ElementTree reads and writes) lost parts of workbooks.
    xlsx2txt loads openpyxl without it, leaving the environment as it was;
    export and import refuse to run if openpyxl were still set to use it."""
    import os
    import subprocess
    import sys

    from openpyxl import xml

    assert xml.LXML is False
    # A stand-in lxml: whether openpyxl would use it is all that matters.
    code = ("import os, sys, types; lxml = types.ModuleType('lxml'); etree = types.ModuleType('lxml.etree'); "
            "etree.LXML_VERSION = (9, 9, 9, 0); sys.modules.update({'lxml': lxml, 'lxml.etree': etree}); "
            "import xlsx2txt, openpyxl.xml; "
            "print(openpyxl.xml.lxml_available(), openpyxl.xml.lxml_env_set(), openpyxl.xml.LXML, "
            "os.environ.get('OPENPYXL_LXML'))")
    result = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, env={
        k: v for k, v in os.environ.items() if k != "OPENPYXL_LXML"})
    assert result.stdout.split() == ["True", "True", "False", "None"], result.stderr
    monkeypatch.setattr(xml, "LXML", True)
    with pytest.raises(RuntimeError, match="lxml"):
        export_model(_workbook(tmp_path))


def test_openpyxl_imported_with_lxml_is_switched(tmp_path):
    """When openpyxl was imported with lxml before xlsx2txt, xlsx2txt
    switches it to ElementTree: the export is the same as without lxml."""
    import json
    import subprocess
    import sys

    pytest.importorskip("lxml")
    example = Path(__file__).resolve().parent.parent / "examples" / "09-extensions.xlsx"
    code = ("import json, sys, openpyxl.xml; assert openpyxl.xml.LXML; import xlsx2txt; "
            "from xlsx2txt.importer import import_model; model = xlsx2txt.export_model(sys.argv[1]); "
            "import_model(model, sys.argv[2]); print(openpyxl.xml.LXML); print(json.dumps(model['sheets']))")
    again = tmp_path / "again.xlsx"
    result = subprocess.run([sys.executable, "-c", code, str(example), str(again)], capture_output=True, text=True,
                            env={k: v for k, v in __import__("os").environ.items() if k != "OPENPYXL_LXML"})
    assert result.returncode == 0, result.stderr
    switched, sheets = result.stdout.split("\n", 1)
    assert switched == "False"
    assert json.loads(sheets) == json.loads(json.dumps(export_model(example)["sheets"]))
    assert roundtrip_diff(export_model(again)) == []
