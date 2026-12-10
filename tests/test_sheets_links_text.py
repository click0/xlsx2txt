"""Tests for chart sheets, external links and the text rendering (cat)."""

import subprocess
import sys

import pytest
from click.testing import CliRunner
from openpyxl import Workbook, load_workbook
from openpyxl.chart import PieChart, Reference
from openpyxl.packaging.relationship import Relationship
from openpyxl.workbook.external_link.external import (
    ExternalBook,
    ExternalCell,
    ExternalLink,
    ExternalRow,
    ExternalSheetData,
    ExternalSheetDataSet,
    ExternalSheetNames,
)

from xlsx2txt import diff_models, export_model, export_xlsx, import_dir
from xlsx2txt.cli import main
from xlsx2txt.converter import roundtrip_diff
from xlsx2txt.importer import _vba_archive
from xlsx2txt.text import render_text

from tests.conftest import COMPLEX_XLSX, FIXTURES_DIR


@pytest.fixture
def linked_xlsx(tmp_path):
    path = tmp_path / "linked.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    for i in range(1, 4):
        ws.append([f"k{i}", i])
    ws["C1"] = "=[1]Other!A1"

    pie = PieChart()
    pie.add_data(Reference(ws, min_col=2, min_row=1, max_row=3))
    chartsheet = wb.create_chartsheet("Pie", 0)
    chartsheet.add_chart(pie)
    wb.create_sheet("Last")

    book = ExternalBook(
        sheetNames=ExternalSheetNames(sheetName=["Other"]),
        sheetDataSet=ExternalSheetDataSet(sheetData=[
            ExternalSheetData(sheetId=0, row=[ExternalRow(r=1, cell=[ExternalCell(r="A1", v="42")])]),
        ]),
        id="rId1",
    )
    link = ExternalLink(externalBook=book)
    link.file_link = Relationship(type="externalLinkPath", Target="other.xlsx", TargetMode="External")
    wb._external_links.append(link)
    wb.active = 2  # "Last"
    wb.save(path)
    return path


def test_chartsheet_and_links_exported(linked_xlsx):
    model = export_model(linked_xlsx)
    workbook = model["workbook"]
    assert workbook["sheets"] == ["Data", "Last"]
    assert workbook["activeSheet"] == 1
    (chartsheet,) = workbook["chartsheets"]
    assert chartsheet["name"] == "Pie" and chartsheet["position"] == 0
    assert "pieChart" in chartsheet["charts"][0]["xml"]
    (link,) = workbook["externalLinks"]
    assert link["target"] == "other.xlsx"
    assert "Other" in link["xml"]
    assert model["manifest"]["warnings"] == []


def test_chartsheet_and_links_roundtrip(linked_xlsx, tmp_path):
    out_dir = tmp_path / "linked"
    model = export_xlsx(linked_xlsx, out_dir)
    assert roundtrip_diff(model) == []

    restored = tmp_path / "restored.xlsx"
    import_dir(out_dir, restored)
    wb = load_workbook(restored, keep_links=True)
    assert wb.sheetnames == ["Pie", "Data", "Last"]
    assert wb.active.title == "Last"
    assert wb._external_links[0].file_link.Target == "other.xlsx"
    assert wb["Data"]["C1"].value == "=[1]Other!A1"
    assert diff_models(model, export_model(restored), ignore_cached=True) == []


def test_render_text(linked_xlsx):
    text = render_text(export_model(linked_xlsx))
    assert "external link [1] -> other.xlsx" in text
    assert "=== Data ===\nA1: 'k1'\nB1: 1\nC1: =[1]Other!A1\n" in text
    assert "=== Pie (chart sheet) ===\nchart" in text


def test_render_text_styles_and_details():
    model = export_model(COMPLEX_XLSX)
    text = render_text(model)
    assert "A1: 'Sales Report Q1 2025'  [font 14pt bold; align horizontal=center]" in text
    assert "merged A1:D1" in text
    assert "D3: =B3*C3\n" in text
    assert "[font" not in render_text(model, styles=False)


def test_cat_command_accepts_file_and_dir(tmp_path):
    runner = CliRunner()
    from_file = runner.invoke(main, ["cat", str(COMPLEX_XLSX)])
    assert from_file.exit_code == 0, from_file.output
    out_dir = tmp_path / "complex"
    export_xlsx(COMPLEX_XLSX, out_dir)
    from_dir = runner.invoke(main, ["cat", str(out_dir)])
    assert from_dir.output == from_file.output


def test_macros_detected_by_content(tmp_path):
    source = tmp_path / "macro.xlsm"
    wb = Workbook()
    wb.vba_archive = _vba_archive({"xl/vbaProject.bin": b"dummy"})
    wb.save(source)
    renamed = tmp_path / "tmp_git_file"  # git textconv may pass files without extension
    renamed.write_bytes(source.read_bytes())
    assert export_model(renamed)["vba"] == {"xl/vbaProject.bin": b"dummy"}


def test_git_textconv(tmp_path):
    git = subprocess.run(["git", "--version"], capture_output=True)
    if git.returncode != 0:
        pytest.skip("git is not available")
    repo = tmp_path / "repo"
    repo.mkdir()

    def run(*args):
        return subprocess.run(args, cwd=repo, capture_output=True, text=True, check=True).stdout

    run("git", "init", "-q")
    run("git", "config", "user.email", "test@example.com")
    run("git", "config", "user.name", "Test")
    run("git", "config", "diff.xlsx.textconv", f'"{sys.executable}" -m xlsx2txt.cli cat')
    (repo / ".gitattributes").write_text("*.xlsx diff=xlsx\n")
    (repo / "report.xlsx").write_bytes((COMPLEX_XLSX).read_bytes())
    run("git", "add", ".")
    run("git", "commit", "-qm", "init")

    wb = load_workbook(repo / "report.xlsx")
    wb["Data"]["B3"] = 150
    wb.save(repo / "report.xlsx")

    diff = run("git", "--no-pager", "diff")
    assert "-B3: 100\n+B3: 150" in diff


def test_chartsheet_settings(tmp_path):
    """openpyxl writes a chart sheet with its chart only: its page setup (with
    printer settings), header/footer (with a picture), protection, zoom and
    tab color were dropped."""
    import re
    import zipfile

    path = tmp_path / "chartsheet.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append([1])
    ws.append([2])
    pie = PieChart()
    pie.add_data(Reference(ws, min_col=1, min_row=1, max_row=2))
    wb.create_chartsheet("Pie").add_chart(pie)
    wb.save(path)

    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    vml = ('<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">'
           '<v:shape id="CH" o:spid="_x0000_s1025" type="#_x0000_t75" style="position:absolute;width:20pt;'
           'height:20pt"><v:imagedata o:relid="rId1" o:title="logo"/></v:shape></xml>')
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    sheet = parts["xl/chartsheets/sheet1.xml"].decode()
    settings = ('<sheetPr><tabColor rgb="FFC00000"/></sheetPr><sheetViews><sheetView zoomScale="80" '
                'workbookViewId="0"/></sheetViews><sheetProtection content="1" objects="1"/><pageMargins left="0.5" '
                'right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup paperSize="9" '
                'orientation="landscape" r:id="rId8"/><headerFooter><oddHeader>&amp;C&amp;G</oddHeader>'
                '<oddFooter>&amp;CPage &amp;P</oddFooter></headerFooter>')
    sheet = re.sub(r"<sheetViews>.*?</sheetViews>", settings, sheet)
    parts["xl/chartsheets/sheet1.xml"] = sheet.replace("</chartsheet>", '<legacyDrawingHF r:id="rId9"/></chartsheet>')
    rels = parts["xl/chartsheets/_rels/sheet1.xml.rels"].decode()
    parts["xl/chartsheets/_rels/sheet1.xml.rels"] = rels.replace("</Relationships>", (
        f'<Relationship Id="rId8" Type="{rel}/printerSettings" Target="../printerSettings/printerSettings1.bin"/>'
        f'<Relationship Id="rId9" Type="{rel}/vmlDrawing" Target="../drawings/vmlDrawingHF1.vml"/>'
        "</Relationships>"))
    parts["xl/printerSettings/printerSettings1.bin"] = b"DEVMODE"
    parts["xl/drawings/vmlDrawingHF1.vml"] = vml.encode()
    parts["xl/drawings/_rels/vmlDrawingHF1.vml.rels"] = (
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" '
        f'Type="{rel}/image" Target="../media/logo.png"/></Relationships>').encode()
    parts["xl/media/logo.png"] = b"\x89PNG logo"
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)

    model = export_model(path)
    assert model["manifest"]["warnings"] == []
    (chartsheet,) = model["workbook"]["chartsheets"]
    assert [fragment.split(" ")[0].split(">")[0] for fragment in chartsheet["xmlElements"]] == [
        "<sheetPr", "<sheetViews", "<sheetProtection", "<pageMargins", "<pageSetup", "<headerFooter"]
    assert 'r:id' not in chartsheet["xmlElements"][4]  # the printer settings are kept on their own
    assert model["printerSettings"][chartsheet["printerSettings"]] == b"DEVMODE"
    assert chartsheet["headerFooterPictures"]["xml"] == vml
    assert roundtrip_diff(model) == []

    from xlsx2txt.importer import import_model

    import_model(model, tmp_path / "out.xlsx")
    with zipfile.ZipFile(tmp_path / "out.xlsx") as archive:
        written = re.sub(r' xmlns="[^"]*"', "", archive.read("xl/chartsheets/sheet1.xml").decode())
        assert '<sheetView zoomScale="80" workbookViewId="0"/>' in written and "zoomToFit" not in written
        assert '<sheetProtection content="1" objects="1"/>' in written
        assert re.search(r'<pageSetup paperSize="9" orientation="landscape" r:id="rId\d+"/><headerFooter>', written)
        assert re.search(r'<drawing r:id="rId\d+" ?/><legacyDrawingHF r:id="rId\d+"/></chartsheet>', written)
        assert b"DEVMODE" in [archive.read(n) for n in archive.namelist() if n.startswith("xl/printerSettings/")]
        assert load_workbook(tmp_path / "out.xlsx")["Pie"].sheetViews.sheetView[0].zoomScale == 80


def test_custom_table_styles(tmp_path):
    """openpyxl writes the default table styles: a workbook's custom table
    styles (and its default style for new tables) were dropped."""
    from openpyxl.styles import Font
    from openpyxl.styles.differential import DifferentialStyle
    from openpyxl.styles.table import TableStyle, TableStyleElement, TableStyleList
    from openpyxl.worksheet.table import Table, TableStyleInfo

    path = tmp_path / "styled.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append(["Name", "Value"])
    ws.append(["a", 1])
    table = Table(displayName="Data", ref="A1:B2")
    table.tableStyleInfo = TableStyleInfo(name="Mine", showRowStripes=True)
    ws.add_table(table)
    wb._differential_styles.add(DifferentialStyle(font=Font(italic=True)))  # used by nothing
    bold = wb._differential_styles.add(DifferentialStyle(font=Font(bold=True)))
    wb._table_styles = TableStyleList(defaultTableStyle="TableStyleMedium2", tableStyle=[
        TableStyle(name="Mine", pivot=False, count=2, tableStyleElement=[
            TableStyleElement(type="headerRow", dxfId=bold), TableStyleElement(type="firstRowStripe", size=2)])])
    wb.save(path)

    model = export_model(path)
    assert model["styles"]["tableStyles"] == {"defaultTableStyle": "TableStyleMedium2", "styles": [
        {"name": "Mine", "pivot": False, "elements": [
            {"type": "headerRow", "dxf": {"font": {"bold": True}}}, {"type": "firstRowStripe", "size": 2}]}]}
    assert "table style Mine: headerRow, firstRowStripe" in render_text(model)
    assert roundtrip_diff(model) == []

    out = tmp_path / "out"
    export_xlsx(path, out)
    assert (out / "data" / "styles" / "tableStyles.json").exists()
    import_dir(out, tmp_path / "again.xlsx")
    styles = load_workbook(tmp_path / "again.xlsx")._table_styles
    assert styles.defaultTableStyle == "TableStyleMedium2"
    (mine,) = styles.tableStyle
    assert [(e.type, e.size) for e in mine.tableStyleElement] == [("headerRow", None), ("firstRowStripe", 2)]


def test_custom_slicer_styles(tmp_path):
    """Custom slicer styles live in the extensions of the styles part; Excel
    also writes the default slicer and timeline styles there, which are the
    same as nothing."""
    import re
    import zipfile

    x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
    defaults = (f'<extLst><ext uri="{{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}}" xmlns:x14="{x14}"><x14:slicerStyles '
                'defaultSlicerStyle="SlicerStyleLight1"/></ext><ext uri="{9260A510-F301-46a8-8635-F512D64BE5F5}" '
                'xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:timelineStyles '
                'defaultTimelineStyle="TimeSlicerStyleLight1"/></ext></extLst>')
    custom = (f'<extLst><ext uri="{{46F421CA-312F-682f-3DD2-61675219B42D}}" xmlns:x14="{x14}"><x14:dxfs count="1">'
              '<dxf><fill><patternFill><bgColor rgb="FFC6EFCE"/></patternFill></fill></dxf></x14:dxfs></ext>'
              f'<ext uri="{{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}}" xmlns:x14="{x14}"><x14:slicerStyles '
              'defaultSlicerStyle="Mine"><x14:slicerStyle name="Mine"><x14:slicerStyleElements><x14:slicerStyleElement '
              'type="selectedItemWithData" dxfId="0"/></x14:slicerStyleElements></x14:slicerStyle></x14:slicerStyles>'
              '</ext></extLst>')
    for ext_list, kept in ((defaults, False), (custom, True)):
        path = tmp_path / "slicer.xlsx"
        Workbook().save(path)
        with zipfile.ZipFile(path) as archive:
            parts = {name: archive.read(name) for name in archive.namelist()}
        parts["xl/styles.xml"] = parts["xl/styles.xml"].replace(b"</styleSheet>", ext_list.encode() + b"</styleSheet>")
        with zipfile.ZipFile(path, "w") as archive:
            for name, content in parts.items():
                archive.writestr(name, content)
        model = export_model(path)
        if not kept:
            assert "tableStyles" not in model["styles"]
            continue
        expected = custom.replace("<extLst>", '<extLst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
        assert model["styles"]["tableStyles"] == {"extLst": expected}
        assert roundtrip_diff(model) == []

        from xlsx2txt.importer import import_model

        import_model(model, tmp_path / "out.xlsx")
        with zipfile.ZipFile(tmp_path / "out.xlsx") as archive:
            written = archive.read("xl/styles.xml").decode()
        assert re.search(r"</colors>" + re.escape(expected) + "</styleSheet>$", written)


def test_workbook_settings_and_windows(tmp_path):
    """openpyxl wrote only the VBA code name and the date system of
    ``<workbookPr>``, and xlsx2txt dropped the code name and the workbook
    windows (position, size, hidden window, tab bar)."""
    import re
    import zipfile

    path = tmp_path / "settings.xlsx"
    wb = Workbook()
    wb.active.title = "One"
    wb.create_sheet("Two")
    wb.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    xml = parts["xl/workbook.xml"].decode()
    xml = re.sub(r"<workbookPr\b[^>]*>", '<workbookPr codeName="DieseArbeitsmappe" filterPrivacy="1" '
                 'updateLinks="never" defaultThemeVersion="124226"/>', xml)
    xml = re.sub(r"<bookViews>.*</bookViews>", '<bookViews><workbookView xWindow="120" yWindow="45" '
                 'windowWidth="19200" windowHeight="9000" tabRatio="750" activeTab="1"/><workbookView '
                 'visibility="hidden" showSheetTabs="0" xWindow="300" yWindow="200" windowWidth="8000" '
                 'windowHeight="4000" firstSheet="1" activeTab="1"/></bookViews>', xml)
    parts["xl/workbook.xml"] = xml.encode()
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    model = export_model(path)
    workbook = model["workbook"]
    assert workbook["settings"] == {"filterPrivacy": True, "updateLinks": "never", "codeName": "DieseArbeitsmappe",
                                    "defaultThemeVersion": 124226}
    assert workbook["activeSheet"] == 1
    assert workbook["views"] == [
        {"xWindow": 120, "yWindow": 45, "windowWidth": 19200, "windowHeight": 9000, "tabRatio": 750},
        {"visibility": "hidden", "showSheetTabs": False, "xWindow": 300, "yWindow": 200, "windowWidth": 8000,
         "windowHeight": 4000, "firstSheet": 1, "activeTab": 1}]
    assert roundtrip_diff(model) == []

    again = tmp_path / "again.xlsx"
    export_xlsx(path, tmp_path / "out")
    import_dir(tmp_path / "out", again)
    restored = load_workbook(again)
    assert restored.code_name == "DieseArbeitsmappe"
    assert [(v.visibility, v.windowWidth, v.tabRatio) for v in restored.views] == [
        ("visible", 19200, 750), ("hidden", 8000, 600)]
    with zipfile.ZipFile(again) as archive:
        written = archive.read("xl/workbook.xml").decode()
    assert re.search(r'<workbookPr filterPrivacy="1" updateLinks="never" codeName="DieseArbeitsmappe" '
                     r'defaultThemeVersion="124226"\s*/>', written)


def test_sheet_view_panes_and_selection(tmp_path):
    """openpyxl reports the top left cell of the scrolled pane as the frozen
    cell: panes frozen under row 1 and scrolled to row 7 came back frozen
    under row 6, and a split window came back frozen. The selected cell,
    the scroll position and the gridline color were dropped."""
    import re
    import zipfile

    path = tmp_path / "views.xlsx"
    wb = Workbook()
    wb.active.title = "Frozen"
    wb.create_sheet("Split")
    wb.save(path)
    views = {
        "xl/worksheets/sheet1.xml": '<sheetViews><sheetView tabSelected="1" topLeftCell="A1" workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A7" activePane="bottomLeft" state="frozen"/>'
        '<selection pane="bottomLeft" activeCell="C9" sqref="C9:D10"/></sheetView></sheetViews>',
        "xl/worksheets/sheet2.xml": '<sheetViews><sheetView defaultGridColor="0" colorId="10" topLeftCell="B3" '
        'zoomScaleNormal="85" workbookViewId="0"><pane xSplit="2400" topLeftCell="E3" activePane="topRight"/>'
        '<selection pane="topRight" activeCell="F5" sqref="F5"/></sheetView></sheetViews>',
    }
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    for name, xml in views.items():
        parts[name] = re.sub(r"<sheetViews>.*</sheetViews>", xml, parts[name].decode()).encode()
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    model = export_model(path)
    frozen, split = (sheet["view"] for sheet in model["sheets"])
    assert frozen["freezePanes"] == "A2"
    assert frozen["pane"]["topLeftCell"] == "A7"
    assert frozen["selection"] == [{"pane": "bottomLeft", "activeCell": "C9", "sqref": "C9:D10"}]
    assert "freezePanes" not in split
    assert split == {"topLeftCell": "B3", "zoomScaleNormal": 85, "defaultGridColor": False, "colorId": 10,
                     "pane": {"xSplit": 2400, "topLeftCell": "E3", "activePane": "topRight", "state": "split"},
                     "selection": [{"pane": "topRight", "activeCell": "F5", "sqref": "F5"}]}
    assert roundtrip_diff(model) == []

    export_xlsx(path, tmp_path / "out")
    again = tmp_path / "again.xlsx"
    import_dir(tmp_path / "out", again)
    restored = load_workbook(again)
    view = restored["Frozen"].sheet_view
    assert (view.pane.ySplit, view.pane.topLeftCell, view.pane.state) == (1, "A7", "frozen")
    assert view.selection[0].activeCell == "C9"
    view = restored["Split"].sheet_view
    assert (view.pane.xSplit, view.pane.state, view.colorId, view.topLeftCell) == (2400, "split", 10, "B3")


def test_sheet_properties(tmp_path):
    """The sheet's VBA code name, summary rows above their group, hidden page
    breaks and switched-off conditional formats were dropped (openpyxl wrote
    summaryBelow="1" back)."""
    import re
    import zipfile

    path = tmp_path / "props.xlsx"
    wb = Workbook()
    wb.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    xml = parts["xl/worksheets/sheet1.xml"].decode()
    xml = re.sub(r"<sheetPr>.*?</sheetPr>", '<sheetPr codeName="Tabelle1" enableFormatConditionsCalculation="0" '
                 'filterMode="1"><outlinePr summaryBelow="0" summaryRight="0"/><pageSetUpPr autoPageBreaks="0"/>'
                 '</sheetPr>', xml, flags=re.S)
    parts["xl/worksheets/sheet1.xml"] = xml.encode()
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    model = export_model(path)
    assert model["sheets"][0]["properties"] == {
        "codeName": "Tabelle1", "enableFormatConditionsCalculation": False, "filterMode": True,
        "summaryBelow": False, "summaryRight": False, "autoPageBreaks": False}
    assert roundtrip_diff(model) == []
    export_xlsx(path, tmp_path / "out")
    import_dir(tmp_path / "out", tmp_path / "again.xlsx")
    props = load_workbook(tmp_path / "again.xlsx").active.sheet_properties
    assert (props.codeName, props.outlinePr.summaryBelow, props.outlinePr.summaryRight,
            props.pageSetUpPr.autoPageBreaks) == ("Tabelle1", False, False, False)


def test_print_and_calculation_options(tmp_path):
    """Where comments and errors are printed, the number of copies, custom
    paper sizes and the calculation options other than mode, iterations
    and reference style (precision as displayed, multi-threaded
    calculation...) were dropped."""
    path = tmp_path / "options.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.page_setup.cellComments = "asDisplayed"
    ws.page_setup.errors = "NA"
    ws.page_setup.copies = 2
    ws.page_setup.paperHeight = "297mm"
    ws.page_setup.paperWidth = "210mm"
    wb.calculation.fullPrecision = False
    wb.calculation.concurrentCalc = False
    wb.calculation.calcOnSave = False
    wb.save(path)

    model = export_model(path)
    setup = model["sheets"][0]["print"]["pageSetup"]
    assert {k: setup[k] for k in ("cellComments", "errors", "copies", "paperHeight", "paperWidth")} == {
        "cellComments": "asDisplayed", "errors": "NA", "copies": 2, "paperHeight": "297mm", "paperWidth": "210mm"}
    calc = model["workbook"]["calculation"]
    assert (calc["fullPrecision"], calc["concurrentCalc"], calc["calcOnSave"]) == (False, False, False)
    assert roundtrip_diff(model) == []
    export_xlsx(path, tmp_path / "out")
    import_dir(tmp_path / "out", tmp_path / "again.xlsx")
    again = load_workbook(tmp_path / "again.xlsx")
    assert (again.active.page_setup.cellComments, again.active.page_setup.errors) == ("asDisplayed", "NA")
    assert again.calculation.fullPrecision is False


def test_comment_formatting(tmp_path):
    """openpyxl kept only the text of a comment: the bold author name Excel
    writes first, fonts and colors were dropped."""
    import re
    import zipfile

    path = tmp_path / "comments.xlsx"
    wb = Workbook()
    from openpyxl.comments import Comment
    wb.active["B2"].comment = Comment("placeholder", "Olena")
    wb.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    name = next(n for n in parts if n.startswith("xl/comments/"))
    parts[name] = re.sub(r"<text>.*</text>", '<text><r><rPr><b/><sz val="9"/><color indexed="81"/>'
                         '<rFont val="Tahoma"/></rPr><t>Olena:</t></r><r><rPr><sz val="9"/><color rgb="FFFF0000"/>'
                         '<rFont val="Tahoma"/></rPr><t xml:space="preserve">\ncheck this</t></r></text>',
                         parts[name].decode(), flags=re.S).encode()
    with zipfile.ZipFile(path, "w") as archive:
        for part, data in parts.items():
            archive.writestr(part, data)

    model = export_model(path)
    comment = model["sheets"][0]["cells"]["B2"]["comment"]
    assert comment["text"] == "Olena:\ncheck this"
    assert comment["runs"] == [
        {"text": "Olena:", "font": {"rFont": "Tahoma", "sz": 9.0, "b": True, "color": {"indexed": 81}}},
        {"text": "\ncheck this", "font": {"rFont": "Tahoma", "sz": 9.0, "color": "FFFF0000"}}]
    assert roundtrip_diff(model) == []

    # Edited text without its runs: the plain text wins.
    model["sheets"][0]["cells"]["B2"]["comment"]["text"] = "Olena:\nchecked"
    from xlsx2txt.importer import import_model
    import_model(model, tmp_path / "edited.xlsx")
    assert load_workbook(tmp_path / "edited.xlsx").active["B2"].comment.text == "Olena:\nchecked"

    export_xlsx(path, tmp_path / "out")
    import_dir(tmp_path / "out", tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        xml = next(archive.read(n) for n in archive.namelist() if n.startswith("xl/comments/")).decode()
    assert re.search(r"<r><rPr>.*<b val=\"1\" />.*<t>Olena:</t></r>", xml)
    assert export_model(tmp_path / "again.xlsx")["sheets"][0]["cells"]["B2"]["comment"]["runs"] == comment["runs"]


def test_comment_boxes(tmp_path):
    """openpyxl wrote a hidden box of its own size for every comment: comments
    shown all the time, the size and place of their boxes were dropped."""
    import re
    import zipfile

    from openpyxl.comments import Comment
    from openpyxl.comments.shape_writer import _shape_factory
    from openpyxl.xml.functions import tostring

    from xlsx2txt.importer import import_model

    path = tmp_path / "boxes.xlsx"
    wb = Workbook()
    wb.active["B2"].comment = Comment("shown", "Olena")
    wb.active["C5"].comment = Comment("hidden, default box", "Olena")
    wb.save(path)
    box = ('<v:shape id="_x0000_s2049" type="#_x0000_t202" style=\'position:absolute;\n margin-left:120pt;'
           'margin-top:6pt;width:150pt;height:80pt;z-index:1;visibility:visible\' fillcolor="#ffffe1" '
           'o:insetmode="auto">\n <v:fill color2="#ffffe1"/>\n <x:ClientData ObjectType="Note">\n'
           '  <x:Anchor>\n   2, 15, 0, 8, 4, 15, 5, 2</x:Anchor>\n  <x:Row>1</x:Row>\n  <x:Column>1</x:Column>\n'
           '  <x:Visible/>\n </x:ClientData>\n</v:shape>')
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    vml_name = next(n for n in parts if n.endswith(".vml"))
    vml = ('<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
           'xmlns:x="urn:schemas-microsoft-com:office:excel">' + box
           + tostring(_shape_factory(4, 2, 79, 144)).decode() + "</xml>")  # openpyxl's box for C5
    parts[vml_name] = vml.encode()
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    model = export_model(path)
    cells = model["sheets"][0]["cells"]
    shape = cells["B2"]["comment"]["shape"]
    assert "visibility:visible" in shape and "<x:Visible/>" in shape and "_x0000_s2049" not in shape
    assert "shape" not in cells["C5"]["comment"]  # what openpyxl writes anyway
    assert roundtrip_diff(model) == []

    # Moved to another cell: the box follows it.
    cells["D7"] = cells.pop("B2")
    import_model(model, tmp_path / "moved.xlsx")
    with zipfile.ZipFile(tmp_path / "moved.xlsx") as archive:
        written = next(archive.read(n) for n in archive.namelist() if n.endswith(".vml")).decode()
    assert re.search(r"<v:shape id=\"_x0000_s\d+\" type=\"#_x0000_t202\" style='position:absolute;\n "
                     r"margin-left:120pt;.*<x:Row>6</x:Row>\n  <x:Column>3</x:Column>\n  <x:Visible/>", written, re.S)
    assert export_model(tmp_path / "moved.xlsx")["sheets"][0]["cells"]["D7"]["comment"]["shape"] == shape.replace(
        "<x:Row>1<", "<x:Row>6<").replace("<x:Column>1<", "<x:Column>3<")


def test_cells_mapped_to_xml(tmp_path):
    """Cells mapped one by one to an XML map (``xl/tables/tableSingleCells``,
    linked from the sheet) were dropped without a warning; only the map was
    kept."""
    import zipfile

    rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    cells = (f'<singleXmlCells xmlns="{main}"><singleXmlCell id="1" r="B2" connectionId="0"><xmlCellPr id="1" '
             'uniqueName="total"><xmlPr mapId="1" xpath="/order/total" xmlDataType="double"/></xmlCellPr>'
             '</singleXmlCell></singleXmlCells>')
    maps = (f'<MapInfo xmlns="{main}" SelectionNamespaces=""><Schema ID="Schema1"/><Map ID="1" Name="order_Map" '
            'RootElement="order" SchemaID="Schema1" ShowImportExportValidationErrors="false" AutoFit="true" '
            'Append="false" PreserveSortAFLayout="true" PreserveFormat="true"/></MapInfo>')
    path = tmp_path / "mapped.xlsx"
    wb = Workbook()
    wb.active.title = "Order"
    wb.active["B2"] = 12.5
    wb.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts["xl/tables/tableSingleCells1.xml"] = cells.encode()
    parts["xl/xmlMaps.xml"] = maps.encode()
    parts["xl/worksheets/_rels/sheet1.xml.rels"] = (
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{rels}/tableSingleCells" Target="../tables/tableSingleCells1.xml"/>'
        '</Relationships>').encode()
    parts["xl/_rels/workbook.xml.rels"] = parts["xl/_rels/workbook.xml.rels"].replace(
        b"</Relationships>", f'<Relationship Id="rId99" Type="{rels}/xmlMaps" Target="xmlMaps.xml"/>'
        "</Relationships>".encode())
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
        b"</Types>", b'<Override PartName="/xl/tables/tableSingleCells1.xml" ContentType="application/'
        b'vnd.openxmlformats-officedocument.spreadsheetml.tableSingleCells+xml"/></Types>')
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    model = export_model(path)
    (entry,) = model["workbook"]["parts"]["sheet:Order"]
    assert entry["part"] == "xl/tables/tableSingleCells1.xml"
    assert roundtrip_diff(model) == []
    export_xlsx(path, tmp_path / "out")
    import_dir(tmp_path / "out", tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        assert archive.read("xl/tables/tableSingleCells1.xml").decode() == cells
        assert b"tableSingleCells1.xml" in archive.read("xl/worksheets/_rels/sheet1.xml.rels")
        assert b"tableSingleCells+xml" in archive.read("[Content_Types].xml")


def test_color_palette(tmp_path):
    """A workbook's own palette was replaced by openpyxl's, so indexed colors
    changed; the colors used last in the color pickers were dropped."""
    import re
    import zipfile

    from openpyxl.styles import Font
    from openpyxl.styles.colors import COLOR_INDEX, Color

    path = tmp_path / "palette.xlsx"
    wb = Workbook()
    wb.active["A1"] = "teal"
    wb.active["A1"].font = Font(color=Color(indexed=12))
    wb._colors = list(COLOR_INDEX[:64])
    wb._colors[12] = "00008080"
    wb.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts["xl/styles.xml"] = parts["xl/styles.xml"].replace(
        b"</indexedColors>", b'</indexedColors><mruColors><color rgb="FF00B050"/><color theme="4"/></mruColors>')
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    model = export_model(path)
    colors = model["styles"]["colors"]
    assert colors["indexed"][12] == "00008080" and len(colors["indexed"]) == 64
    assert colors["recent"] == ["FF00B050", {"theme": 4}]
    assert roundtrip_diff(model) == []
    export_xlsx(path, tmp_path / "out")
    assert (tmp_path / "out" / "data" / "styles" / "colors.json").exists()
    import_dir(tmp_path / "out", tmp_path / "again.xlsx")
    assert load_workbook(tmp_path / "again.xlsx")._colors[12] == "00008080"
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        styles = archive.read("xl/styles.xml").decode()
    assert re.search(r'<mruColors><color rgb="FF00B050" ?/><color theme="4" ?/></mruColors>', styles)

    plain = tmp_path / "plain.xlsx"
    Workbook().save(plain)
    assert "colors" not in export_model(plain)["styles"]  # openpyxl's palette


def test_protection_options_of_unprotected_sheet(tmp_path):
    """What a sheet allows (``<sheetProtection deleteRows="0"/>``) is kept
    for the next time it is protected: openpyxl wrote it only for protected
    sheets."""
    import re
    import zipfile

    from openpyxl import Workbook

    from xlsx2txt import export_model
    from xlsx2txt.converter import roundtrip_diff
    from xlsx2txt.importer import import_model

    plain = tmp_path / "plain.xlsx"
    Workbook().save(plain)
    assert "protection" not in export_model(plain)["sheets"][0]
    with zipfile.ZipFile(plain) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    assert b"sheetProtection" not in parts["xl/worksheets/sheet1.xml"]
    # As Excel writes it for a sheet that is not protected.
    parts["xl/worksheets/sheet1.xml"] = parts["xl/worksheets/sheet1.xml"].replace(
        b"<pageMargins", b'<sheetProtection deleteRows="0" sort="0"/><pageMargins')
    path = tmp_path / "options.xlsx"
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    model = export_model(path)
    protection = model["sheets"][0]["protection"]
    assert protection["sheet"] is False and protection["deleteRows"] is False and protection["sort"] is False
    assert roundtrip_diff(model) == []
    import_model(model, tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        written = re.search(r"<sheetProtection [^>]*>", archive.read("xl/worksheets/sheet1.xml").decode()).group(0)
    assert 'sheet="0"' in written and 'deleteRows="0"' in written and 'sort="0"' in written


def test_table_alternative_text(tmp_path):
    """Table Design > Alt Text is an extension of the table (``<extLst>``),
    which openpyxl drops."""
    import re
    import zipfile

    from openpyxl import Workbook
    from openpyxl.worksheet.table import Table

    from xlsx2txt import export_model
    from xlsx2txt.converter import roundtrip_diff
    from xlsx2txt.importer import import_model

    alt = ('<extLst><ext uri="{504A1905-F514-4f6f-8877-14C23A59335A}" xmlns:x14="http://schemas.microsoft.com/'
           'office/spreadsheetml/2009/9/main"><x14:table altText="Prices" altTextSummary="Price per item"/></ext>'
           '</extLst>')
    path = tmp_path / "table.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append(["Item", "Price"])
    ws.append(["Tea", 3])
    ws.add_table(Table(displayName="Prices", ref="A1:B2"))
    wb.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts["xl/tables/table1.xml"] = parts["xl/tables/table1.xml"].replace(b"</table>", alt.encode() + b"</table>")
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    model = export_model(path)
    (table,) = model["sheets"][0]["tables"]
    assert 'altTextSummary="Price per item"' in table and table.endswith("</extLst></table>")
    assert roundtrip_diff(model) == []
    import_model(model, tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        written = archive.read("xl/tables/table1.xml").decode()
    assert re.search(r'<x14:table altText="Prices" altTextSummary="Price per item"\s*/></ext></extLst></table>$', written)


def test_quote_prefix_and_pivot_button(tmp_path):
    """Two flags of a cell format openpyxl reads but xlsx2txt dropped: text
    typed after an apostrophe ('00123) and a pivot table field's button."""
    from openpyxl import Workbook, load_workbook

    from xlsx2txt import export_model
    from xlsx2txt.converter import roundtrip_diff
    from xlsx2txt.importer import import_model
    from xlsx2txt.text import render_text

    path = tmp_path / "flags.xlsx"
    wb = Workbook()
    ws = wb.active
    ws["A1"], ws["B1"] = "00123", "Row Labels"
    ws["A1"].quotePrefix = True
    ws["B1"].pivotButton = True
    wb.save(path)

    model = export_model(path)
    styles = model["styles"]["cellStyles"]
    cells = model["sheets"][0]["cells"]
    assert styles[cells["A1"]["s"]].get("quotePrefix") is True and "pivotButton" not in styles[cells["A1"]["s"]]
    assert styles[cells["B1"]["s"]].get("pivotButton") is True
    assert roundtrip_diff(model) == []
    import_model(model, tmp_path / "again.xlsx")
    again = load_workbook(tmp_path / "again.xlsx").active
    assert again["A1"].quotePrefix and not again["A1"].pivotButton and again["B1"].pivotButton
    text = render_text(model)
    assert "quote prefix" in text and "pivot button" in text


def test_hidden_chartsheet(tmp_path):
    """openpyxl reads whether a sheet is hidden for worksheets only: a hidden
    chart sheet came back visible."""
    import re
    import zipfile

    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference

    from xlsx2txt import export_model
    from xlsx2txt.importer import import_model

    path = tmp_path / "hidden.xlsx"
    wb = Workbook()
    ws = wb.active
    for value in (1, 2, 3):
        ws.append([value])
    for name, state in (("Hidden chart", "hidden"), ("Very hidden chart", "veryHidden")):
        chart = BarChart()
        chart.add_data(Reference(ws, min_col=1, min_row=1, max_row=3))
        sheet = wb.create_chartsheet(name)
        sheet.add_chart(chart)
        sheet.sheet_state = state
    wb.save(path)

    model = export_model(path)
    assert [(c["name"], c.get("state")) for c in model["workbook"]["chartsheets"]] == [
        ("Hidden chart", "hidden"), ("Very hidden chart", "veryHidden")]
    import_model(model, tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        workbook = archive.read("xl/workbook.xml").decode()
    assert re.search(r'<sheet name="Hidden chart"[^>]*state="hidden"', workbook)
    assert re.search(r'<sheet name="Very hidden chart"[^>]*state="veryHidden"', workbook)


def test_chartsheet_chart_size(tmp_path):
    """The size Excel stores for the chart of a chart sheet (used when the
    chart is not zoomed to fit the window): openpyxl gives the chart an empty
    anchor when it reads and when it writes."""
    import re
    import zipfile

    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.drawing.spreadsheet_drawing import AbsoluteAnchor
    from openpyxl.drawing.xdr import XDRPoint2D, XDRPositiveSize2D

    from xlsx2txt import export_model
    from xlsx2txt.importer import import_model

    path = tmp_path / "sized.xlsx"
    wb = Workbook()
    ws = wb.active
    for value in (1, 2, 3):
        ws.append([value])
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=1, min_row=1, max_row=3))
    wb.create_chartsheet("Chart").add_chart(chart)
    chart.anchor = AbsoluteAnchor(pos=XDRPoint2D(x=0, y=0), ext=XDRPositiveSize2D(cx=8661400, cy=6286500))
    wb.save(path)

    model = export_model(path)
    (sheet,) = model["workbook"]["chartsheets"]
    assert sheet["charts"][0]["anchor"] == {"type": "absolute", "position": [0, 0], "size": [8661400, 6286500]}
    import_model(model, tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        drawing = archive.read("xl/drawings/drawing1.xml").decode()
    assert re.search(r'<ext cx="8661400" cy="6286500"\s*/>', drawing)


def test_phonetic_guides_font(tmp_path):
    """<phoneticPr fontId> names the font of phonetic guides (furigana) by its
    number in the styles part, which changes on import: it pointed at another
    font or at none."""
    import re
    import zipfile

    from openpyxl import Workbook
    from openpyxl.styles import Font

    from xlsx2txt import export_model
    from xlsx2txt.converter import roundtrip_diff
    from xlsx2txt.importer import import_model

    path = tmp_path / "phonetic.xlsx"
    wb = Workbook()
    wb.active["A1"] = "東京"
    wb._fonts.add(Font(name="Arial", sz=14))  # a font the new file will not have
    font = wb._fonts.add(Font(name="Yu Gothic", sz=6, charset=128))
    wb.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts["xl/worksheets/sheet1.xml"] = parts["xl/worksheets/sheet1.xml"].replace(
        b"<pageMargins", f'<phoneticPr fontId="{font}" type="noConversion"/><pageMargins'.encode())
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    model = export_model(path)
    sheet = model["sheets"][0]
    assert sheet["phoneticFont"]["name"] == "Yu Gothic" and sheet["phoneticFont"]["charset"] == 128
    assert not any("fontId" in fragment for fragment in sheet["xmlElements"])
    assert roundtrip_diff(model) == []
    import_model(model, tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        styles = archive.read("xl/styles.xml").decode()
        written = archive.read("xl/worksheets/sheet1.xml").decode()
    font_id = int(re.search(r'<phoneticPr fontId="(\d+)"', written).group(1))
    fonts = re.findall(r"<font>.*?</font>", re.search(r"<fonts.*?</fonts>", styles, re.S).group(0), re.S)
    assert 'val="Yu Gothic"' in fonts[font_id] and 'charset val="128"' in fonts[font_id]


def test_phonetic_guides_of_cell_text(tmp_path):
    """Furigana of Japanese text (<rPh> runs and <phoneticPr> in a shared
    string) were dropped: openpyxl reads strings as text. PHONETIC() returns
    them. Strings with only the sheet's own properties are left alone."""
    import re
    import zipfile

    from openpyxl import Workbook
    from openpyxl.styles import Font

    from xlsx2txt import export_model
    from xlsx2txt.converter import roundtrip_diff
    from xlsx2txt.importer import import_model
    from xlsx2txt.text import render_text

    path = tmp_path / "furigana.xlsx"
    wb = Workbook()
    wb.active["A1"], wb.active["A2"] = "x", "y"
    wb._fonts.add(Font(name="Arial", sz=14))  # a font the new file will not have
    font = wb._fonts.add(Font(name="Yu Gothic", sz=6, charset=128))
    wb.save(path)
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    shared = (f'<sst xmlns="{main}" count="2" uniqueCount="2"><si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t>'
              f'</rPh><phoneticPr fontId="{font}" type="Hiragana"/></si><si><t>大阪</t><phoneticPr fontId="{font}"/>'
              '</si></sst>')
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    sheet = parts["xl/worksheets/sheet1.xml"].decode()
    sheet = re.sub(r'<c r="A1"[^>]*>.*?</c>', '<c r="A1" t="s"><v>0</v></c>', sheet, flags=re.S)
    sheet = re.sub(r'<c r="A2"[^>]*>.*?</c>', '<c r="A2" t="s"><v>1</v></c>', sheet, flags=re.S)
    sheet = sheet.replace("<pageMargins", f'<phoneticPr fontId="{font}"/><pageMargins')
    parts["xl/worksheets/sheet1.xml"] = sheet.encode()
    parts["xl/sharedStrings.xml"] = shared.encode()
    parts["xl/_rels/workbook.xml.rels"] = parts["xl/_rels/workbook.xml.rels"].replace(
        b"</Relationships>", b'<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
        b'relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
        b"</Types>", b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-'
        b'officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    model = export_model(path)
    cells = model["sheets"][0]["cells"]
    assert cells["A1"]["v"] == "東京"
    guides = cells["A1"]["phonetic"]
    assert guides["runs"] == [{"start": 0, "end": 2, "text": "トウキョウ"}] and guides["type"] == "Hiragana"
    assert guides["font"]["name"] == "Yu Gothic"
    assert "phonetic" not in cells["A2"]  # the sheet's own properties only
    assert "(phonetic: トウキョウ)" in render_text(model)
    assert roundtrip_diff(model) == []
    import_model(model, tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        written = archive.read("xl/worksheets/sheet1.xml").decode()
        styles = archive.read("xl/styles.xml").decode()
    cell = re.search(r'<c r="A1".*?</c>', written).group(0)
    assert '<rPh sb="0" eb="2"><t>トウキョウ</t></rPh>' in cell
    font_id = int(re.search(r'<phoneticPr fontId="(\d+)" type="Hiragana"', cell).group(1))
    fonts = re.findall(r"<font>.*?</font>", re.search(r"<fonts.*?</fonts>", styles, re.S).group(0), re.S)
    assert 'val="Yu Gothic"' in fonts[font_id]


def test_differential_formats_nothing_refers_to(tmp_path):
    """openpyxl writes the differential formats in use only: a format left
    over from a deleted rule, or a second copy of one, was dropped."""
    import re
    import zipfile

    from openpyxl import Workbook
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Font
    from openpyxl.styles.differential import DifferentialStyle

    from xlsx2txt import export_model
    from xlsx2txt.converter import roundtrip_diff
    from xlsx2txt.importer import import_model

    path = tmp_path / "dxfs.xlsx"
    wb = Workbook()
    ws = wb.active
    ws["A1"] = 5
    ws.conditional_formatting.add("A1", CellIsRule(operator="greaterThan", formula=["1"], font=Font(color="FFFF0000")))
    wb.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    used = '<dxf><font><color rgb="FFFF0000"/></font></dxf>'
    unused = '<dxf><font><i val="1"/></font></dxf>'
    parts["xl/styles.xml"] = re.sub(r'<dxfs count="1">.*?</dxfs>', f'<dxfs count="3">{unused}{used}{used}</dxfs>',
                                    parts["xl/styles.xml"].decode(), flags=re.S).encode()
    parts["xl/worksheets/sheet1.xml"] = parts["xl/worksheets/sheet1.xml"].replace(b'dxfId="0"', b'dxfId="1"')
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    model = export_model(path)
    assert model["styles"]["dxfs"] == [{"font": {"italic": True}}, {"font": {"color": "FFFF0000"}}]
    assert roundtrip_diff(model) == []
    import_model(model, tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        styles = archive.read("xl/styles.xml").decode()
        sheet = archive.read("xl/worksheets/sheet1.xml").decode()
    dxfs = re.findall(r"<dxf>.*?</dxf>", styles, re.S)
    assert len(dxfs) == 3
    rule = int(re.search(r'dxfId="(\d+)"', sheet).group(1))
    assert 'rgb="FFFF0000"' in dxfs[rule] and rule == 0  # the rule's format comes first
