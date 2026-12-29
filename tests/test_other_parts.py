"""Parts of types xlsx2txt does not know, named sheet views and the filters
they are of, shapes and pictures of chart sheets: compared with the parts of
the original, not only with a second export."""

import re
from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.chart import PieChart, Reference
from openpyxl.worksheet.table import Table

from xlsx2txt import diff_models, export_model, import_model
from xlsx2txt.compare import validate_model
from xlsx2txt.storage import FormatError, read_model, write_model
from xlsx2txt.text import render_text

from .packages import faults
from .test_package_links import REL, _parts, _relationship, _replace, _write

EXAMPLES_DIR = Path(__file__).resolve().parent.parent / "examples"
VIEW_REL = "http://schemas.microsoft.com/office/2019/04/relationships/namedSheetView"
VIEW_TYPE = "application/vnd.ms-excel.namedsheetviews+xml"
NEW_REL = "http://schemas.microsoft.com/office/2030/01/relationships/newFeature"
DRAWING = ('<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
           f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{REL}" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">{{}}</xdr:wsDr>')
PNG = next((EXAMPLES_DIR / "04-images-charts" / "data" / "media").glob("*.png")).read_bytes()


def _restored(path):
    model = export_model(path)
    assert validate_model(model) == []
    target = path.with_name("restored" + path.suffix)
    import_model(model, target)
    assert diff_models(model, export_model(target), ignore_cached=True) == []
    assert faults(_parts(target)) == set()
    return model, target


def _add(parts, part, content, content_type="application/xml"):
    parts[part] = content.encode() if isinstance(content, str) else content
    _replace(parts, "[Content_Types].xml", "</Types>", f'<Override PartName="/{part}" ContentType="{content_type}"/></Types>')


def _table_book(path):
    wb = Workbook()
    ws = wb.active
    for row in (["Name", "Count"], ["a", 1], ["b", 2]):
        ws.append(row)
    ws.add_table(Table(displayName="Counts", ref="A1:B3"))
    ws["D1"], ws["D2"] = "Code", 5
    ws.auto_filter.ref = "D1:D2"
    wb.save(path)
    return _parts(path)


def test_parts_of_unknown_types(tmp_path):
    """What Excel adds one day is kept as it is, of the workbook, a sheet and
    a table, with the parts it links."""
    path = tmp_path / "book.xlsx"
    parts = _table_book(path)
    owners = {"workbook": "xl/_rels/workbook.xml.rels", "sheet": "xl/worksheets/_rels/sheet1.xml.rels",
              "table": "xl/tables/_rels/table1.xml.rels"}
    for name, rels in owners.items():
        _add(parts, f"xl/new/{name}1.xml", f'<new of="{name}"/>', "application/vnd.new+xml")
        _relationship(parts, rels, "rIdNew", NEW_REL, f"/xl/new/{name}1.xml")
    parts["xl/new/data.bin"] = b"\0\1"
    _replace(parts, "[Content_Types].xml", "<Override", '<Default Extension="bin" ContentType="application/octet-stream"/>'
             "<Override")
    _relationship(parts, "xl/new/_rels/sheet1.xml.rels", "rId1", NEW_REL + "Data", "data.bin")
    _write(path, parts)

    model, target = _restored(path)
    assert not [w for w in model["manifest"]["warnings"] if "not exported" in w]
    assert set(model["workbook"]["parts"]) == {"workbook", "sheet:Sheet", "table:Counts"}
    restored = _parts(target)
    for name in owners:
        assert restored[f"xl/new/{name}1.xml"] == parts[f"xl/new/{name}1.xml"]
    assert restored["xl/new/data.bin"] == b"\0\1"
    assert restored["[Content_Types].xml"].decode().count("application/vnd.new+xml") == 3
    for rels in owners.values():
        assert restored[rels].decode().count(f'Type="{NEW_REL}"') == 1


def test_a_part_named_in_the_xml_is_not_enough(tmp_path):
    """Kept without the element that names it, a part would be of no use:
    it is reported instead."""
    path = tmp_path / "book.xlsx"
    parts = _table_book(path)
    _add(parts, "xl/new/sheet1.xml", "<new/>")
    _relationship(parts, "xl/worksheets/_rels/sheet1.xml.rels", "rIdNew", NEW_REL, "/xl/new/sheet1.xml")
    _replace(parts, "xl/worksheets/sheet1.xml", "</worksheet>", f'<n:new xmlns:n="urn:new" xmlns:r="{REL}" r:id="rIdNew"/>'
             "</worksheet>")
    _write(path, parts)
    model = export_model(path)
    assert "parts" not in model["workbook"]
    assert any("xl/new/sheet1.xml" in w for w in model["manifest"]["warnings"])


def test_named_sheet_views(tmp_path):
    """The views name the filter of the sheet and that of a table by ids,
    which are kept for that only."""
    ids = {name: f"{{00000000-0001-0000-000{n}-000000000000}}" for n, name in enumerate(("sheet", "filter", "table", "own"))}
    path = tmp_path / "book.xlsx"
    parts = _table_book(path)
    xr = 'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"'
    _replace(parts, "xl/worksheets/sheet1.xml", "<worksheet", f'<worksheet {xr} xr:uid="{ids["sheet"]}"')
    _replace(parts, "xl/worksheets/sheet1.xml", "<autoFilter", f'<autoFilter xr:uid="{ids["filter"]}"')
    _replace(parts, "xl/tables/table1.xml", "<table", f'<table {xr} xr:uid="{ids["table"]}"')
    _replace(parts, "xl/tables/table1.xml", "<autoFilter", f'<autoFilter xr:uid="{ids["own"]}"')
    _write(path, parts)
    assert "filterIds" not in export_model(path)["sheets"][0]  # of no use, and new with every copy of the sheet

    views = f'<namedSheetViews><nsvFilter filterId="{ids["filter"]}"/><nsvFilter filterId="{ids["own"]}"/></namedSheetViews>'
    _add(parts, "xl/namedSheetViews/namedSheetView1.xml", views, VIEW_TYPE)
    _relationship(parts, "xl/worksheets/_rels/sheet1.xml.rels", "rIdV", VIEW_REL, "../namedSheetViews/namedSheetView1.xml")
    _write(path, parts)
    model, target = _restored(path)
    assert model["sheets"][0]["filterIds"] == {"id": ids["sheet"], "autoFilter": ids["filter"],
                                               "tables": {"Counts": {"id": ids["table"], "autoFilter": ids["own"]}}}
    restored = _parts(target)
    assert restored["xl/namedSheetViews/namedSheetView1.xml"].decode() == views
    for part, root, own in (("xl/worksheets/sheet1.xml", "sheet", "filter"), ("xl/tables/table1.xml", "table", "own")):
        xml = restored[part].decode()
        assert re.findall(r'<(\w+)\b[^>]*? xr:uid="([^"]*)"', xml) == [
            ("worksheet" if root == "sheet" else "table", ids[root]), ("autoFilter", ids[own])]
        assert 'mc:Ignorable="xr"' in xml  # for programs that do not know the namespace


def test_query_table_of_a_sheet(tmp_path):
    """A query whose result is no table belongs to the sheet."""
    path = tmp_path / "book.xlsx"
    parts = _table_book(path)
    query = '<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="ExternalData_1" connectionId="1"/>'
    main = "application/vnd.openxmlformats-officedocument.spreadsheetml."
    _add(parts, "xl/queryTables/queryTable1.xml", query, main + "queryTable+xml")
    _relationship(parts, "xl/worksheets/_rels/sheet1.xml.rels", "rIdQ", "queryTable", "../queryTables/queryTable1.xml")
    _write(path, parts)
    model, target = _restored(path)
    assert not [w for w in model["manifest"]["warnings"] if "not exported" in w]
    assert _parts(target)["xl/queryTables/queryTable1.xml"].decode() == query


def _chart_book(path, chart=True):
    wb = Workbook()
    for row in (["Name", "Count"], ["a", 1], ["b", 2]):
        wb.active.append(row)
    sheet = wb.create_chartsheet("Pie")
    if chart:
        pie = PieChart()
        pie.add_data(Reference(wb.active, min_col=2, min_row=1, max_row=3), titles_from_data=True)
        sheet.add_chart(pie)
    wb.save(path)
    return _parts(path)


def _anchor(body, x=0):
    return (f'<xdr:absoluteAnchor><xdr:pos x="{x}" y="0"/><xdr:ext cx="500000" cy="400000"/>{body}<xdr:clientData/>'
            "</xdr:absoluteAnchor>")


def _box(shape_id, name, text):
    return _anchor(f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{shape_id}" name="{name}"/><xdr:cNvSpPr/>'
                   '</xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody>'
                   f"<a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></xdr:txBody></xdr:sp>", shape_id)


def _picture(shape_id, rel_id):
    return _anchor(f'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{shape_id}" name="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill>'
                   f'<a:blip r:embed="{rel_id}"/></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
                   "</xdr:spPr></xdr:pic>", shape_id)


def _objects(parts):
    """What the drawing of the chart sheet holds, in order."""
    rels = parts["xl/chartsheets/_rels/sheet1.xml.rels"].decode()
    part = "xl/drawings/" + re.search(r'Target="[^"]*/(drawing\d+\.xml)"', rels).group(1)
    return [next(kind for kind in ("graphicFrame", "pic", "sp") if re.search(rf"<(\w+:)?{kind}\b", anchor))
            for anchor in re.findall(r"<(?:xdr:)?absoluteAnchor\b.*?</(?:xdr:)?absoluteAnchor>", parts[part].decode(), re.S)]


def test_shapes_and_pictures_of_a_chart_sheet(tmp_path):
    """Both were lost, the pictures without a warning."""
    path = tmp_path / "book.xlsx"
    parts = _chart_book(path)
    drawing = parts["xl/drawings/drawing1.xml"].decode()
    root = re.match(r"(?:<\?xml[^>]*>\s*)?<[^>]*>", drawing).group(0)
    inner = drawing[len(root):drawing.rindex("</")]
    parts["xl/drawings/drawing1.xml"] = DRAWING.format(
        _box(7, "Behind", "Below") + "@" + _picture(8, "rIdP") + _box(9, "Front", "Above")).replace("@", re.sub(
            r"^<absoluteAnchor", '<absoluteAnchor xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"',
            inner)).encode()
    parts["xl/media/image1.png"] = PNG
    _replace(parts, "[Content_Types].xml", "<Override", '<Default Extension="png" ContentType="image/png"/><Override')
    _relationship(parts, "xl/drawings/_rels/drawing1.xml.rels", "rIdP", "image", "../media/image1.png")
    _write(path, parts)
    assert _objects(parts) == ["sp", "graphicFrame", "pic", "sp"]

    model, target = _restored(path)
    assert not [w for w in model["manifest"]["warnings"] if "not exported" in w]
    chartsheet, = model["workbook"]["chartsheets"]
    assert [s["name"] for s in chartsheet["shapes"]] == ["Behind", "Logo", "Front"] and len(chartsheet["charts"]) == 1
    restored = _parts(target)
    assert _objects(restored) == _objects(parts)
    assert [content for name, content in restored.items() if name.startswith("xl/media/")] == [PNG]
    text = render_text(model)
    assert "shape 'Front': 'Above'" in text and "shape 'Logo'  [picture image_" in text

    changed = export_model(path)
    changed["workbook"]["chartsheets"][0]["shapes"][2]["text"] = "Else"
    changed["workbook"]["chartsheets"][0]["shapes"][2]["xml"] = \
        chartsheet["shapes"][2]["xml"].replace("Above", "Else")
    assert diff_models(model, changed) == ["[Pie] shape 'Front': text changed"]


def test_a_chart_sheet_with_a_shape_only(tmp_path):
    path = tmp_path / "book.xlsx"
    parts = _chart_book(path, chart=False)
    _add(parts, "xl/drawings/drawing1.xml", DRAWING.format(_box(2, "Alone", "No chart")),
         "application/vnd.openxmlformats-officedocument.drawing+xml")
    _relationship(parts, "xl/chartsheets/_rels/sheet1.xml.rels", "rId1", "drawing", "../drawings/drawing1.xml")
    sheet = parts["xl/chartsheets/sheet1.xml"].decode()
    parts["xl/chartsheets/sheet1.xml"] = sheet.replace(
        "</chartsheet>", f'<drawing xmlns:r="{REL}" r:id="rId1"/></chartsheet>').encode()
    _write(path, parts)
    _, target = _restored(path)
    restored = _parts(target)
    assert _objects(restored) == ["sp"]
    assert re.search(r'<drawing r:id="rId1"\s*/>', restored["xl/chartsheets/sheet1.xml"].decode())


@pytest.mark.parametrize("folder, name", [("macrosheets", "Macro1"), ("dialogsheets", "Dialog1")])
def test_a_shape_on_a_macro_or_dialog_sheet(tmp_path, folder, name):
    path = tmp_path / "book.xlsm"
    parts = _parts(EXAMPLES_DIR / "11-macro-sheet.xlsm")
    _add(parts, "xl/drawings/drawing9.xml", DRAWING.format(_box(2, "Note", "What it does")),
         "application/vnd.openxmlformats-officedocument.drawing+xml")
    _relationship(parts, f"xl/{folder}/_rels/sheet1.xml.rels", "rId9", "drawing", "../drawings/drawing9.xml")
    sheet = parts[f"xl/{folder}/sheet1.xml"].decode()
    end = sheet.index("<legacyDrawing") if "<legacyDrawing" in sheet else sheet.rindex("</")
    parts[f"xl/{folder}/sheet1.xml"] = f'{sheet[:end]}<drawing xmlns:r="{REL}" r:id="rId9"/>{sheet[end:]}'.encode()
    _write(path, parts)
    model, target = _restored(path)
    assert [s["text"] for s in next(s for s in model["sheets"] if s["name"] == name)["shapes"]] == ["What it does"]
    assert not [w for w in model["manifest"]["warnings"] if "not exported" in w]
    assert any(b"What it does" in content for content in _parts(target).values())


def test_the_model_of_a_chart_sheet_is_checked(tmp_path):
    model = export_model(EXAMPLES_DIR / "04-images-charts.xlsx")
    model["workbook"]["chartsheets"][0]["shapes"][1]["rels"]["rId2"]["file"] = "none.png"
    assert validate_model(model) == ["[Pie chart] shape 2: file not found: data/media/none.png"]
    model["workbook"]["chartsheets"][0]["shapes"] = ["text"]
    write_model(model, tmp_path / "out")
    with pytest.raises(FormatError, match=r"workbook.json: chartsheets\[0\]: shapes"):
        read_model(tmp_path / "out")


def test_the_owner_of_a_part_renamed_by_hand(tmp_path):
    """The import failed with "no sheet named", which did not say where."""
    model = export_model(EXAMPLES_DIR / "06-workbook-features.xlsx")
    contacts = next(s for s in model["sheets"] if s["name"] == "Contacts")
    contacts["name"] = "People"
    model["workbook"].pop("sheets", None)
    write_model(model, tmp_path / "out")
    error, = validate_model(read_model(tmp_path / "out"))
    assert error == "workbook.json: parts: there is no 'sheet Contacts' (rename the entry with it, or remove it)"
    parts = model["workbook"]["parts"]
    parts["sheet:People"] = parts.pop("sheet:Contacts")
    import_model(model, tmp_path / "book.xlsx")
    assert faults(_parts(tmp_path / "book.xlsx")) == set()


@pytest.mark.parametrize("blip, link", [("", False), ('<a:blip r:link="rIdL"/>', True),
                                        ('<a:blip r:embed="" r:link="rIdL"/>', True)])
def test_a_picture_that_is_not_in_the_file(tmp_path, blip, link):
    """A link to a picture on disk, or none at all, was dropped silently."""
    path = tmp_path / "book.xlsx"
    parts = _chart_book(path)
    picture = _picture(8, "rIdP").replace('<a:blip r:embed="rIdP"/>', blip)
    _add(parts, "xl/drawings/drawing2.xml", DRAWING.format(picture),
         "application/vnd.openxmlformats-officedocument.drawing+xml")
    if link:
        _relationship(parts, "xl/drawings/_rels/drawing2.xml.rels", "rIdL", "image", "file:///C:/logo.png", external=True)
    _relationship(parts, "xl/worksheets/_rels/sheet1.xml.rels", "rId1", "drawing", "../drawings/drawing2.xml")
    _replace(parts, "xl/worksheets/sheet1.xml", "</worksheet>", f'<drawing xmlns:r="{REL}" r:id="rId1"/></worksheet>')
    _write(path, parts)
    model, target = _restored(path)
    shape, = model["sheets"][0]["shapes"]
    assert shape["name"] == "Logo" and not [w for w in model["manifest"]["warnings"] if "not exported" in w]
    assert (b"file:///C:/logo.png" in b"".join(_parts(target).values())) == link


@pytest.mark.parametrize("example", sorted(p.name for p in EXAMPLES_DIR.glob("*.xls?")))
def test_macro_sheets_hold_what_worksheets_do(tmp_path, example):
    """Buttons, sparklines, threaded comments, pictures in the header... of an
    Excel 4.0 macro sheet were lost, most of them without a warning."""
    model = export_model(EXAMPLES_DIR / example)
    for sheet in model["sheets"]:
        sheet.setdefault("type", "macrosheet")
    model["workbook"]["macroEnabled"] = True
    import_model(model, tmp_path / "book.xlsm")
    again = export_model(tmp_path / "book.xlsm")
    assert again["manifest"]["warnings"] == []
    # (The root element of a macro sheet declares this prefix.)
    for sheet in model["sheets"] + again["sheets"]:
        for ext in sheet.get("extensions", []):
            ext["xml"] = ext["xml"].replace(' xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"', "")
    assert diff_models(model, again, ignore_cached=True) == []
    assert faults(_parts(tmp_path / "book.xlsm")) == set()


def test_the_printer_settings_of_a_dialog_sheet(tmp_path):
    path = tmp_path / "book.xlsm"
    parts = _parts(EXAMPLES_DIR / "11-macro-sheet.xlsm")
    _add(parts, "xl/printerSettings/printerSettings9.bin", b"settings",
         "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings")
    _relationship(parts, "xl/dialogsheets/_rels/sheet1.xml.rels", "rId9", "printerSettings",
                  "../printerSettings/printerSettings9.bin")
    sheet = parts["xl/dialogsheets/sheet1.xml"].decode()
    parts["xl/dialogsheets/sheet1.xml"] = re.sub(r"<pageMargins[^>]*/>(<pageSetup[^>]*/>)?", lambda m: (
        re.match(r"<pageMargins[^>]*/>", m.group(0)).group(0)
        + f'<pageSetup xmlns:r="{REL}" orientation="landscape" r:id="rId9"/>'), sheet).encode()
    assert b"rId9" in parts["xl/dialogsheets/sheet1.xml"]
    _write(path, parts)
    _, target = _restored(path)
    restored = _parts(target)
    assert b"settings" in [content for name, content in restored.items() if name.startswith("xl/printerSettings/")]
    assert re.search(rb'<pageSetup[^>]* r:id="', restored["xl/dialogsheets/sheet1.xml"])


def test_a_shape_without_its_relationships(tmp_path):
    """The import wrote a file that refers to nothing: Excel repairs it."""
    model = export_model(EXAMPLES_DIR / "04-images-charts.xlsx")
    del model["workbook"]["chartsheets"][0]["shapes"][1]["rels"]
    write_model(model, tmp_path / "out")
    assert validate_model(read_model(tmp_path / "out")) == [
        "[Pie chart] shape 2: its XML refers to rId2, which its rels do not have"]


def test_what_refers_to_nothing_is_an_error(tmp_path):
    """Values an edit or a merge lost: the import wrote files Excel repairs."""
    def errors(example, change):
        model = export_model(EXAMPLES_DIR / example)
        change(model)
        return validate_model(model)

    def sheet(model, name):
        return next(s for s in model["sheets"] if s["name"] == name)
    error, = errors("04-images-charts.xlsx", lambda m: m["sheets"][0]["charts"][0].pop("frameRels"))
    assert error == "[Data] chart 1: frame: its XML refers to rId1, which its frameRels do not have"
    error, = errors("04-images-charts.xlsx", lambda m: m["workbook"]["richData"][2].pop("rels"))
    assert error.startswith("richData/richValueRel.xml: its XML refers to rId1, rId2")
    error, = errors("07-pivot-table.xlsx", lambda m: m["workbook"]["extensions"][0].pop("parts"))
    assert error.startswith("workbook extension 'slicers': its XML refers to")
    error, = errors("06-workbook-features.xlsx", lambda m: m["workbook"]["externalLinks"][0].pop("rels"))
    assert error.startswith("external link [1]: its XML refers to")
    error, = errors("11-macro-sheet.xlsm", lambda m: sheet(m, "Dialog1")["linkedElements"][0].pop("parts"))
    assert error.startswith("[Dialog1] <legacyDrawing>: its XML refers to")
    error, = errors("08-shapes.xlsx", lambda m: next(
        rel for s in sheet(m, "Notes")["shapes"] for rel in (s.get("rels") or {}).values()
        if rel.get("target", "").startswith("#")).update(target="x"))
    assert "its target 'x' is neither external nor a place in the workbook" in error
    error, = errors("04-images-charts.xlsx", lambda m: next(
        rel for rel in m["sheets"][0]["charts"][0]["rels"].values() if rel["type"] == "chartUserShapes")["rels"].pop("rId1"))
    assert re.fullmatch(r"\[Data\] chart 1: shapes_\w+\.xml: its XML refers to rId1, which its rels do not have", error)
    error, = errors("04-images-charts.xlsx", lambda m: m["sheets"][0]["charts"][0]["frameRels"]["rId1"].pop("external"))
    assert error.startswith("[Data] chart 1: frame: rId1 of its frameRels: its target ")
    error, = errors("06-workbook-features.xlsx", lambda m: m["workbook"]["externalLinks"][0].update(type=""))
    assert error == "external link [1]: it has no type"


def test_a_part_outside_the_package_is_refused(tmp_path):
    model = export_model(EXAMPLES_DIR / "07-pivot-table.xlsx")
    entry = next(ext for ext in model["sheets"][0]["extensions"] if ext.get("parts"))
    next(iter(entry["parts"].values()))["part"] = "../../x"
    with pytest.raises(ValueError, match="names a part '../../x'"):
        import_model(model, tmp_path / "book.xlsx")
