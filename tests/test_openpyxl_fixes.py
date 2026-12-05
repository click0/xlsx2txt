"""Parts of Excel files openpyxl cannot read on its own (xlsx2txt.openpyxl_fixes,
exporter.readable_package): the workbook is exported instead of failing."""

import re
import zipfile
from xml.etree.ElementTree import fromstring, tostring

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
