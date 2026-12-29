"""Shapes (text boxes, arrows, groups) are exported and restored."""

import re
import zipfile
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image
from PIL import Image as PILImage

from xlsx2txt import diff_models, export_model, export_xlsx, import_dir
from xlsx2txt.converter import roundtrip_diff
from xlsx2txt.shapes import drawing_children, shapes_from_drawing
from xlsx2txt.storage import write_model
from xlsx2txt.text import render_text

XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
HYPERLINK = f"{R}/hyperlink"
IMAGE = f"{R}/image"


def _anchor(col, row, body):
    return (f"<xdr:twoCellAnchor><xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff>"
            f"<xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
            f"<xdr:to><xdr:col>{col + 2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row + 2}</xdr:row>"
            f"<xdr:rowOff>0</xdr:rowOff></xdr:to>{body}<xdr:clientData/></xdr:twoCellAnchor>")


def _sp(shape_id, name, text, extra="", fill=""):
    return (f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{shape_id}" name="{name}">{extra}'
            f'</xdr:cNvPr><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/>'
            f'</a:prstGeom>{fill}</xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/>'
            f'<a:p><a:r><a:t>{text}</a:t></a:r></a:p></xdr:txBody></xdr:sp>')


# As Excel writes it: namespaces declared on the root only.
BELOW = _anchor(0, 2, _sp(9, "Under picture", "Below"))
SHAPES = [
    _anchor(3, 1, _sp(1, "TextBox 1", "Hello &amp; welcome")),
    f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice xmlns:a14="{A14}" Requires="a14">'
    + _anchor(3, 5, _sp(2, "Rectangle 2", "Choice")) + "</mc:Choice><mc:Fallback/></mc:AlternateContent>",
    _anchor(3, 9, '<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="3" name="Arrow 3"/><xdr:cNvCxnSpPr>'
                  '<a:stCxn id="1" idx="2"/><a:endCxn id="2" idx="0"/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr>'
                  '<xdr:spPr><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom></xdr:spPr></xdr:cxnSp>'),
    _anchor(8, 1, _sp(4, "Link 4", "Click", '<a:hlinkClick r:id="rId9"/>')),
    _anchor(8, 5, _sp(5, "Filled 5", "", fill='<a:blipFill><a:blip r:embed="rId10"/><a:stretch><a:fillRect/>'
                                              '</a:stretch></a:blipFill>')),
]
CONTROL = _anchor(8, 9, _sp(6, "Button 6", "Run", '<a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}">'
                                                  f'<a14:compatExt xmlns:a14="{A14}" spid="_x0000_s1025"/>'
                                                  '</a:ext></a:extLst>'))
NAMES = ["Under picture", "TextBox 1", "Rectangle 2", "Arrow 3", "Link 4", "Filled 5"]


def _png(color="red"):
    buffer = BytesIO()
    PILImage.new("RGB", (4, 4), color).save(buffer, format="PNG")
    return buffer.getvalue()


FILL = _png("blue")


def _excel_like(path):
    """A picture (id 1 after openpyxl) between shapes whose ids clash with it."""
    wb = Workbook()
    wb.active.title = "Data"
    wb.active["A1"] = "value"
    wb.active.add_image(Image(BytesIO(_png())), "A3")
    wb.create_sheet("Empty")
    wb.save(path)
    with zipfile.ZipFile(path) as source:
        parts = {name: source.read(name) for name in source.namelist()}
    drawing = parts["xl/drawings/drawing1.xml"].decode()
    root, children = drawing_children(drawing)
    new_root = (f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}" xmlns:r="{R}">')
    # Re-prefix openpyxl's picture anchor so the drawing looks like Excel's.
    picture = re.sub(r"<(/?)(?!a:)(\w+)", r"<\1xdr:\2", children[0])
    picture = re.sub(r"<(/?)xdr:(blip|stretch|fillRect|prstGeom|avLst|off|ext|xfrm|picLocks)\b", r"<\1a:\2",
                     picture)
    parts["xl/drawings/drawing1.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + new_root + BELOW + picture
        + "".join(SHAPES) + CONTROL + "</xdr:wsDr>"
    ).encode()
    rels = parts["xl/drawings/_rels/drawing1.xml.rels"].decode()
    parts["xl/drawings/_rels/drawing1.xml.rels"] = rels.replace("</Relationships>", (
        f'<Relationship Id="rId9" Type="{HYPERLINK}" Target="https://example.com/?a=1&amp;b=2" '
        'TargetMode="External"/>'
        f'<Relationship Id="rId10" Type="{IMAGE}" Target="../media/fill.png"/></Relationships>'
    )).encode()
    parts["xl/media/fill.png"] = FILL
    with zipfile.ZipFile(path, "w") as target:
        for name, content in parts.items():
            target.writestr(name, content)


def test_drawing_children_and_classification():
    xml = f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}" xmlns:r="{R}">' + "".join(SHAPES[:3]) + CONTROL + "</xdr:wsDr>"
    root, children = drawing_children(xml)
    assert root.startswith("<xdr:wsDr") and len(children) == 4
    shapes, unsupported, media = shapes_from_drawing(xml)
    assert unsupported == 1 and media == {}
    assert [s["name"] for s in shapes] == ["TextBox 1", "Rectangle 2", "Arrow 3"]
    assert shapes[0]["text"] == "Hello & welcome"
    assert "text" not in shapes[2]
    # Every fragment declares the namespaces it uses.
    assert shapes[0]["xml"].startswith(f'<xdr:twoCellAnchor xmlns:xdr="{XDR}" xmlns:a="{A}">')
    assert f'xmlns:mc="{MC}"' in shapes[1]["xml"] and f'xmlns:xdr="{XDR}"' in shapes[1]["xml"]
    # A reference to a relationship the drawing does not have cannot be kept.
    shapes, unsupported, _ = shapes_from_drawing(xml.replace("</xdr:wsDr>", SHAPES[3] + "</xdr:wsDr>"))
    assert unsupported == 2 and len(shapes) == 3


def test_shapes_exported(tmp_path):
    source = tmp_path / "shapes.xlsx"
    _excel_like(source)
    model = export_model(source)
    shapes = model["sheets"][0]["shapes"]
    assert [s["name"] for s in shapes] == NAMES
    assert shapes[0]["layer"] == 0  # drawn below the picture
    assert all("layer" not in s for s in shapes[1:])
    assert shapes[4]["rels"] == {"rId9": {"type": "hyperlink", "target": "https://example.com/?a=1&b=2",
                                          "external": True}}
    fill = shapes[5]["rels"]["rId10"]
    assert fill["type"] == "image" and model["media"][fill["file"]] == FILL
    assert len(model["media"]) == 2  # the picture and the fill
    assert model["manifest"]["warnings"] == [
        "Sheet 'Data': 1 form control(s) or shape(s) with unsupported links are not exported"
    ]


def test_shapes_roundtrip(tmp_path):
    source = tmp_path / "shapes.xlsx"
    _excel_like(source)
    out_dir = tmp_path / "out"
    model = export_xlsx(source, out_dir)
    assert roundtrip_diff(model) == []

    restored = tmp_path / "restored.xlsx"
    import_dir(out_dir, restored)
    with zipfile.ZipFile(restored) as archive:
        drawing = archive.read("xl/drawings/drawing1.xml").decode()
        rels = archive.read("xl/drawings/_rels/drawing1.xml.rels").decode()
        types = archive.read("[Content_Types].xml").decode()
        ids = re.findall(r'cNvPr id="(\d+)"', drawing)
        assert len(ids) == len(set(ids)) == 7  # picture + 6 shapes, clash with the picture resolved
        # The connector still points at the renumbered shapes.
        start, end = re.search(r'stCxn id="(\d+)".*?endCxn id="(\d+)"', drawing).groups()
        names = dict(re.findall(r'cNvPr id="(\d+)" name="([^"]+)"', drawing))
        assert (names[start], names[end]) == ("TextBox 1", "Rectangle 2")
        # Z-order: the first shape is still below the picture.
        order = [name for _, name in re.findall(r'cNvPr id="(\d+)" name="([^"]+)"', drawing)]
        assert order[0] == "Under picture" and order[1] != "TextBox 1"
        # Relationships of the shapes are recreated.
        link_id = re.search(r'hlinkClick r:id="([^"]+)"', drawing).group(1)
        assert re.search(rf'Id="{link_id}"[^>]*Target="https://example.com/\?a=1&amp;b=2" TargetMode="External"',
                         rels)
        fill_id = re.search(r'blipFill><a:blip r:embed="([^"]+)"', drawing).group(1)
        fill_target = re.search(rf'Id="{fill_id}"[^>]*Target="([^"]+)"', rels).group(1)
        assert archive.read("xl/" + fill_target.replace("../", "")) == FILL
        assert 'Extension="png"' in types
    load_workbook(restored)  # still readable
    again = export_model(restored)
    assert diff_models(model, again, ignore_cached=True) == []
    assert [s["name"] for s in again["sheets"][0]["shapes"]] == NAMES


def test_shapes_on_sheet_without_drawing(tmp_path):
    source = tmp_path / "shapes.xlsx"
    _excel_like(source)
    out_dir = tmp_path / "out"
    model = export_xlsx(source, out_dir)
    # Move the shapes to the sheet that has no drawing yet.
    model["sheets"][1]["shapes"] = model["sheets"][0].pop("shapes")
    write_model(model, out_dir)
    restored = tmp_path / "restored.xlsx"
    import_dir(out_dir, restored)
    with zipfile.ZipFile(restored) as archive:
        sheet = archive.read("xl/worksheets/sheet2.xml").decode()
        types = archive.read("[Content_Types].xml").decode()
        assert re.search(r'<drawing r:id="rId\d+"/></worksheet>', sheet)
        assert types.count("drawing+xml") == 2
    again = export_model(restored)
    assert "shapes" not in again["sheets"][0]
    shapes = again["sheets"][1]["shapes"]
    assert [s["name"] for s in shapes] == NAMES
    assert all("layer" not in s for s in shapes)  # no pictures there
    assert again["media"] == model["media"]


def test_shape_changes_in_diff_and_text(tmp_path):
    source = tmp_path / "shapes.xlsx"
    _excel_like(source)
    model = export_model(source)
    text = render_text(model)
    assert "shape 'TextBox 1' at D2: 'Hello & welcome'" in text
    assert "shape 'Arrow 3' at D10" in text
    assert "shape 'Link 4' at I2: 'Click'  <link https://example.com/?a=1&b=2>" in text

    edited = export_model(source)
    shapes = edited["sheets"][0]["shapes"]
    shapes[1]["xml"] = shapes[1]["xml"].replace("Hello &amp; welcome", "Bye")
    shapes[1]["text"] = "Bye"
    shapes[4]["rels"]["rId9"]["target"] = "https://example.org/"
    del shapes[0]["layer"]
    del shapes[3]
    assert diff_models(model, edited) == [
        "[Data] shape 'Under picture': changed",
        "[Data] shape 'TextBox 1': text changed",
        "[Data] shape 'Arrow 3': removed",
        "[Data] shape 'Link 4': changed",
    ]


def test_smartart_roundtrip(tmp_path):
    from xlsx2txt.compare import validate_model
    from xlsx2txt.importer import import_model

    source = Path(__file__).resolve().parent.parent / "examples" / "08-shapes.xlsx"
    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    shape = next(s for s in model["sheets"] if s["name"] == "Process")["shapes"][0]
    assert shape["text"] == "Plan\nBuild\nTest"
    kinds = {rel["type"] for rel in shape["rels"].values()}
    assert kinds == {"diagramData", "diagramLayout", "diagramQuickStyle", "diagramColors", "diagramDrawing"}
    assert len([name for name in model["diagrams"] if not name.startswith("webextension")]) == 5

    restored = tmp_path / "restored.xlsx"
    import_model(model, restored)
    with zipfile.ZipFile(restored) as archive:
        names = archive.namelist()
        drawing = next(n for n in names if n.startswith("xl/drawings/_rels/") and "diagram" in archive.read(n).decode())
        rels = dict(re.findall(r'Id="([^"]+)" Type="[^"]*/(diagramDrawing)"', archive.read(drawing).decode()))
        data = archive.read(next(n for n in names if n.startswith("xl/diagrams/data"))).decode()
        types = archive.read("[Content_Types].xml").decode()
    # The data part names the cached drawing by the drawing's relationship id.
    assert re.search(r'relId="([^"]+)"', data).group(1) in rels
    assert types.count("drawingml.diagram") == 5 and "diagramDrawing+xml" in types
    assert diff_models(model, export_model(restored)) == []

    model["diagrams"].pop(shape["rels"]["rId2"]["file"])
    assert len(validate_model(model)) == 1


def test_smartart_with_other_links_is_reported(tmp_path):
    source = tmp_path / "smartart.xlsx"
    with zipfile.ZipFile(Path(__file__).resolve().parent.parent / "examples" / "08-shapes.xlsx") as archive:
        parts = {n: archive.read(n) for n in archive.namelist()}
    data = next(n for n in parts if n.startswith("xl/diagrams/data"))
    parts[data.replace("diagrams/", "diagrams/_rels/") + ".rels"] = (
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship '
        b'Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
        b'Target="https://example.com" TargetMode="External"/></Relationships>')
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    model = export_model(source)
    shapes = next(s for s in model["sheets"] if s["name"] == "Process").get("shapes")
    assert [shape["name"] for shape in shapes] == ["Add-in 1"]
    assert "Sheet 'Process': SmartArt diagrams are not exported" in model["manifest"]["warnings"]


def test_content_add_in(tmp_path):
    from xlsx2txt.compare import validate_model
    from xlsx2txt.importer import import_model

    source = Path(__file__).resolve().parent.parent / "examples" / "08-shapes.xlsx"
    with zipfile.ZipFile(source) as archive:
        add_in = archive.read("xl/webextensions/webextension1.xml")
    model = export_model(source)
    shape = next(s for s in model["sheets"] if s["name"] == "Process")["shapes"][1]
    assert shape["name"] == "Add-in 1"
    assert [rel["type"] for rel in shape["rels"].values()] == ["webextension", "image"]
    assert model["diagrams"][shape["rels"]["rId1"]["file"]] == add_in

    restored = tmp_path / "restored.xlsx"
    import_model(model, restored)
    with zipfile.ZipFile(restored) as archive:
        names = archive.namelist()
        assert archive.read("xl/webextensions/webextension1.xml") == add_in
        assert "/xl/webextensions/webextension1.xml\" ContentType=\"application/vnd.ms-office.webextension+xml" \
            in archive.read("[Content_Types].xml").decode()
        drawing = next(n for n in names if n.startswith("xl/drawings/_rels/") and b"webextension" in archive.read(n))
        assert "../webextensions/webextension1.xml" in archive.read(drawing).decode()
    assert diff_models(model, export_model(restored)) == []

    model["diagrams"].pop(shape["rels"]["rId1"]["file"])
    assert validate_model(model) == [
        f"[Process] shape 2: file not found: data/diagrams/{shape['rels']['rId1']['file']}"]

    # An add-in whose part links what xlsx2txt does not keep is reported.
    broken = tmp_path / "broken.xlsx"
    with zipfile.ZipFile(source) as archive, zipfile.ZipFile(broken, "w") as out:
        for name in archive.namelist():
            out.writestr(name, archive.read(name))
        out.writestr("xl/webextensions/_rels/webextension1.xml.rels",
                     '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship '
                     'Id="rId1" Type="http://example.com/other" Target="other.bin"/></Relationships>')
    model = export_model(broken)
    assert [s["name"] for s in next(s for s in model["sheets"] if s["name"] == "Process")["shapes"]] == ["Diagram 1"]
    assert "Sheet 'Process': Office add-ins are not exported" in model["manifest"]["warnings"]


def test_shape_linking_to_a_place_in_the_workbook(tmp_path):
    """A shape's hyperlink to "#Sheet!A1" is a relationship without
    TargetMode="External" (and openpyxl resolves it as a part)."""
    from xlsx2txt.importer import import_model

    source = Path(__file__).resolve().parent.parent / "examples" / "08-shapes.xlsx"
    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    shape = next(s for s in model["sheets"] if s["name"] == "Notes")["shapes"][1]
    assert shape["rels"] == {"rId1": {"type": "hyperlink", "target": "#Diagram!A1"}}
    restored = tmp_path / "restored.xlsx"
    import_model(model, restored)
    with zipfile.ZipFile(restored) as archive:
        rels = "".join(archive.read(n).decode() for n in archive.namelist() if n.startswith("xl/drawings/_rels/"))
    link = re.search(r'<Relationship [^>]*Target="#Diagram!A1"[^>]*/>', rels).group(0)
    assert "TargetMode" not in link and "relationships/hyperlink" in link
    assert diff_models(model, export_model(restored)) == []


def test_drawing_openpyxl_cannot_read(tmp_path):
    """openpyxl drops every picture and chart of a drawing it cannot read
    (here a group lock it does not know): the pictures are kept with the
    shapes, nothing is reported lost."""
    from xlsx2txt.importer import import_model

    source = tmp_path / "unreadable.xlsx"
    _excel_like(source)
    before = export_model(source)["manifest"]["warnings"]  # the fixture's control copy
    with zipfile.ZipFile(source) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    group = (f'<xdr:twoCellAnchor><xdr:from><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row>'
             '<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff>'
             '<xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="40" '
             'name="Locked group"/><xdr:cNvGrpSpPr><a:grpSpLocks noTextEdit="1"/></xdr:cNvGrpSpPr></xdr:nvGrpSpPr>'
             '<xdr:grpSpPr/>' + SHAPES[0][SHAPES[0].index("<xdr:sp "):SHAPES[0].index("</xdr:sp>") + 9]
             + "</xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor>")
    parts["xl/drawings/drawing1.xml"] = parts["xl/drawings/drawing1.xml"].replace(b"</xdr:wsDr>",
                                                                                group.encode() + b"</xdr:wsDr>")
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    model = export_model(source)
    assert model["manifest"]["warnings"] == before
    sheet = model["sheets"][0]
    assert "images" not in sheet
    picture = next(s for s in sheet["shapes"] if "<xdr:pic>" in s["xml"])
    assert [rel["type"] for rel in picture["rels"].values()] == ["image"]
    assert sheet["shapes"][-1]["name"] == "Locked group"
    restored = tmp_path / "restored.xlsx"
    import_model(model, restored)
    assert diff_models(model, export_model(restored)) == []


def test_picture_in_a_group(tmp_path):
    """openpyxl reads the picture of a group as a picture of its own: it is
    kept with the group only, not written twice."""
    from xlsx2txt.importer import import_model

    source = tmp_path / "group.xlsx"
    _excel_like(source)
    with zipfile.ZipFile(source) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    group = ('<xdr:twoCellAnchor><xdr:from><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row>'
             '<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>14</xdr:col><xdr:colOff>0</xdr:colOff>'
             '<xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="50" '
             'name="Logo group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/><xdr:pic><xdr:nvPicPr>'
             '<xdr:cNvPr id="51" name="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId10"/>'
             '<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/>'
             '</a:prstGeom></xdr:spPr></xdr:pic></xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor>')
    parts["xl/drawings/drawing1.xml"] = parts["xl/drawings/drawing1.xml"].replace(b"</xdr:wsDr>",
                                                                                group.encode() + b"</xdr:wsDr>")
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    model = export_model(source)
    sheet = model["sheets"][0]
    assert len(sheet["images"]) == 1  # the picture outside the group
    group = next(s for s in sheet["shapes"] if s.get("name") == "Logo group")
    assert [rel["type"] for rel in group["rels"].values()] == ["image"]
    restored = tmp_path / "restored.xlsx"
    import_model(model, restored)
    with zipfile.ZipFile(restored) as archive:
        drawing = archive.read("xl/drawings/drawing1.xml").decode()
    assert len(re.findall(r"<(?:\w+:)?pic[\s>]", drawing)) == 2  # the picture and the one in the group
    assert diff_models(model, export_model(restored)) == []


def test_chart_openpyxl_cannot_read(tmp_path):
    """openpyxl drops a chart it cannot read: it is kept with the shapes,
    the chart XML byte for byte."""
    from openpyxl.chart import BarChart, Reference

    from xlsx2txt.compare import validate_model
    from xlsx2txt.importer import import_model

    source = tmp_path / "chart.xlsx"
    wb = Workbook()
    ws = wb.active
    for row in range(1, 5):
        ws.append([row, row * 2])
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=4))
    ws.add_chart(chart, "D2")
    wb.save(source)
    with zipfile.ZipFile(source) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts["xl/charts/chart1.xml"] = parts["xl/charts/chart1.xml"].replace(b'<idx val="0"', b'<idx val="zero"')
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)

    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    sheet = model["sheets"][0]
    assert "charts" not in sheet
    rel = sheet["shapes"][0]["rels"]["rId1"]
    assert rel["type"] == "chart" and model["chartParts"][rel["file"]] == parts["xl/charts/chart1.xml"]
    assert "[chart]" in render_text(model)
    restored = tmp_path / "restored.xlsx"
    import_model(model, restored)
    with zipfile.ZipFile(restored) as archive:
        assert archive.read("xl/charts/chart1.xml") == parts["xl/charts/chart1.xml"]
        assert "drawingml.chart+xml" in archive.read("[Content_Types].xml").decode()
    assert diff_models(model, export_model(restored)) == []

    del model["chartParts"][rel["file"]]
    assert validate_model(model) == [f"[Sheet] shape 1: file not found: data/charts/{rel['file']}"]
