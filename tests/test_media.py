"""Tests for images, charts, rich text and VBA sources."""

import re
import zipfile
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import AbsoluteAnchor, AnchorMarker, OneCellAnchor, TwoCellAnchor
from openpyxl.drawing.xdr import XDRPoint2D, XDRPositiveSize2D
from PIL import Image as PILImage

from xlsx2txt import diff_models, export_model, export_xlsx, import_dir, import_model, load_model
from xlsx2txt.compare import validate_model
from xlsx2txt.converter import roundtrip_diff
from xlsx2txt.drawings import anchor_from_json, anchor_to_json
from xlsx2txt.importer import _vba_archive
from xlsx2txt.storage import FormatError, read_model
from xlsx2txt.xmlfrag import local_name, split_children


def _png(color, size=(20, 10)):
    buffer = BytesIO()
    PILImage.new("RGB", size, color).save(buffer, format="PNG")
    return buffer.getvalue()


@pytest.fixture
def media_xlsx(tmp_path):
    path = tmp_path / "media.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    for i in range(1, 6):
        ws.append([i, i * i])
    ws.add_image(Image(BytesIO(_png("red"))), "D2")

    bar = BarChart()
    bar.title = "Squares"
    bar.add_data(Reference(ws, min_col=2, min_row=1, max_row=5), titles_from_data=True)
    ws.add_chart(bar, "F2")

    ws["A8"] = CellRichText(["Plain ", TextBlock(InlineFont(b=True, color="FFFF0000"), "bold red"), " tail"])

    other = wb.create_sheet("Other")
    image = Image(BytesIO(_png("blue", (30, 30))))
    image.anchor = TwoCellAnchor(_from=AnchorMarker(col=1, row=1), to=AnchorMarker(col=3, row=4), editAs="oneCell")
    other.add_image(image)
    other.add_image(Image(BytesIO(_png("red"))), "H1")  # same content as on Data
    line = LineChart()
    line.add_data(Reference(ws, min_col=1, min_row=1, max_row=5))
    other.add_chart(line, "B10")
    wb.save(path)
    return path


def test_images_charts_rich_text_exported(media_xlsx):
    model = export_model(media_xlsx)
    data, other = model["sheets"]

    assert len(model["media"]) == 2  # identical images are stored once
    assert data["images"][0]["anchor"]["from"] == {"cell": "D2"}
    assert data["images"][0]["file"] in model["media"]
    # Drawings keep their anchors grouped by type: one-cell anchors come first.
    one_cell, two_cell = other["images"]
    assert one_cell["file"] == data["images"][0]["file"]
    assert two_cell["anchor"] == {
        "type": "twoCell", "from": {"cell": "B2"}, "to": {"cell": "D5"}, "editAs": "oneCell",
    }

    assert data["charts"][0]["anchor"]["from"] == {"cell": "F2"}
    assert "Squares" in data["charts"][0]["xml"]
    assert "lineChart" in other["charts"][0]["xml"]

    assert data["cells"]["A8"] == {
        "t": "rs",
        "v": ["Plain ", {"text": "bold red", "font": {"b": True, "color": "FFFF0000"}}, " tail"],
    }
    assert not model["manifest"]["warnings"]


def test_media_roundtrip(media_xlsx, tmp_path):
    out_dir = tmp_path / "media"
    model = export_xlsx(media_xlsx, out_dir)
    assert len(list((out_dir / "data" / "media").iterdir())) == 2
    assert roundtrip_diff(load_model(out_dir)) == []

    restored = tmp_path / "restored.xlsx"
    import_dir(out_dir, restored)
    assert diff_models(model, export_model(restored), ignore_cached=True) == []

    wb = load_workbook(restored, rich_text=True)
    assert len(wb["Data"]._charts) == 1 and len(wb["Other"]._charts) == 1
    assert len(wb["Data"]._images) == 1 and len(wb["Other"]._images) == 2
    assert str(wb["Data"]["A8"].value) == "Plain bold red tail"


def test_changed_image_shows_in_diff(media_xlsx):
    a = export_model(media_xlsx)
    b = export_model(media_xlsx)
    old = b["sheets"][0]["images"][0]["file"]
    b["media"]["image_new.png"] = _png("green")
    b["sheets"][0]["images"][0]["file"] = "image_new.png"
    changes = diff_models(a, b)
    assert "media/image_new.png: added" in changes
    assert any(line.startswith("[Data] images") and old in line for line in changes)


def test_missing_image_file_is_invalid(media_xlsx):
    model = export_model(media_xlsx)
    model["media"] = {}
    assert any("image file not found" in e for e in validate_model(model))


@pytest.mark.parametrize("anchor", [
    {"type": "oneCell", "from": {"cell": "C3", "offset": [10, 20]}, "size": [100, 200]},
    {"type": "twoCell", "from": {"cell": "A1"}, "to": {"cell": "E9", "offset": [5, 0]}},
    {"type": "absolute", "position": [1000, 2000], "size": [300, 400]},
])
def test_anchor_conversion(anchor):
    assert anchor_to_json(anchor_from_json(anchor)) == anchor


def test_vba_sources(tmp_path, monkeypatch):
    class FakeParser:
        def __init__(self, path):
            pass

        def detect_vba_macros(self):
            return True

        def extract_macros(self):
            yield "f", "VBA/Module1", "Module1.bas", 'Sub Hello()\r\n  MsgBox "hi"\r\nEnd Sub\r\n'
            yield "f", "VBA/ThisWorkbook", "ThisWorkbook.cls", "' workbook\r\n"

        def close(self):
            pass

    olevba = pytest.importorskip("oletools.olevba")
    monkeypatch.setattr(olevba, "VBA_Parser", FakeParser)

    source = tmp_path / "macro.xlsm"
    wb = Workbook()
    wb.vba_archive = _vba_archive({"xl/vbaProject.bin": b"dummy"})
    wb.save(source)

    out_dir = tmp_path / "macro"
    model = export_xlsx(source, out_dir)
    assert model["vbaSources"]["Module1.bas"] == 'Sub Hello()\n  MsgBox "hi"\nEnd Sub\n'
    assert (out_dir / "vba" / "modules" / "ThisWorkbook.cls").read_text() == "' workbook\n"

    loaded = load_model(out_dir)
    assert loaded["vbaSources"] == model["vbaSources"]
    assert loaded["vba"] == {"xl/vbaProject.bin": b"dummy"}  # sources are not packed into the file


def _chart_file(path, extra_rels):
    """A workbook with one bar chart whose part has the given relationships
    ``[(id, type, target, content or None for external)]``."""
    import zipfile
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference

    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    for row in range(1, 4):
        ws.append([row, row * 2])
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=3))
    ws.add_chart(chart, "D2")
    wb.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    rels = []
    for rel_id, rel_type, target, content in extra_rels:
        mode = ' TargetMode="External"' if content is None else ""
        rels.append(f'<Relationship Id="{rel_id}" Type="{rel_type}" Target="{target}"{mode}/>')
        if content is not None:
            parts["xl/charts/" + target if not target.startswith("..") else "xl/" + target[3:]] = content
    parts["xl/charts/_rels/chart1.xml.rels"] = (
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(rels) + "</Relationships>").encode()
    parts["xl/charts/chart1.xml"] = parts["xl/charts/chart1.xml"].replace(
        b"</chartSpace>", b'<extLst><ext uri="{X}"><keep/></ext></extLst></chartSpace>')
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def test_chart_kept_byte_for_byte(tmp_path):
    import zipfile
    from xlsx2txt.compare import validate_model
    from xlsx2txt.drawings import CHART_RELS

    source = tmp_path / "chart.xlsx"
    _chart_file(source, [
        ("rId1", CHART_RELS["chartStyle"], "style1.xml", b"<style/>"),
        ("rId2", CHART_RELS["chartColorStyle"], "colors1.xml", b"<colors/>"),
        ("rId3", CHART_RELS["package"], "../embeddings/Microsoft_Excel_Worksheet.xlsx", b"PK data"),
    ])
    with zipfile.ZipFile(source) as archive:
        original = archive.read("xl/charts/chart1.xml").decode()
    model = export_model(source)
    assert model["manifest"]["warnings"] == []  # the embedded data is kept with the chart
    chart = model["sheets"][0]["charts"][0]
    assert chart["xml"] == original and "<keep/>" in original
    assert {rel["type"] for rel in chart["rels"].values()} == {"chartStyle", "chartColorStyle", "package"}
    assert sorted(model["chartParts"].values()) == [b"<colors/>", b"<style/>", b"PK data"]

    out_dir = tmp_path / "out"
    export_xlsx(source, out_dir)
    assert len(list((out_dir / "data" / "charts").iterdir())) == 3
    restored = tmp_path / "restored.xlsx"
    import_dir(out_dir, restored)
    with zipfile.ZipFile(restored) as archive:
        assert archive.read("xl/charts/chart1.xml").decode() == original
        rels = archive.read("xl/charts/_rels/chart1.xml.rels").decode()
        types = archive.read("[Content_Types].xml").decode()
        names = archive.namelist()
    assert 'Id="rId3"' in rels and "relationships/package" in rels
    assert "chartstyle+xml" in types and "chartcolorstyle+xml" in types and 'Extension="xlsx"' in types
    assert any(n.startswith("xl/embeddings/") for n in names)
    restored_model = export_model(restored)
    assert diff_models(model, restored_model) == []

    restored_model["chartParts"] = {}
    assert len(validate_model(restored_model)) == 3


def test_a_chart_with_a_logo_and_links(tmp_path):
    """A picture among the shapes drawn on a chart, a link in its title and
    parts of types to come: the whole chart was exported as openpyxl reads it."""
    from xlsx2txt.drawings import CHART_RELS

    from .packages import faults, links, read

    source, target = tmp_path / "chart.xlsx", tmp_path / "restored.xlsx"
    new, image = "http://example.com/unknown", CHART_RELS["image"]
    link = image.replace("image", "hyperlink")
    shapes = (b'<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.'
              b'openxmlformats.org/officeDocument/2006/relationships"><logo r:embed="rId1" r:link="rId2"/></c:userShapes>')
    _chart_file(source, [
        ("rId1", CHART_RELS["chartUserShapes"], "../drawings/drawing7.xml", shapes),
        ("rId2", link, "https://example.com/", None),
        ("rId3", new, "../new/thing3.xml", b"<thing/>"),
        ("rId4", new, "../new/gone.xml", b""),  # not there, and nothing names it
    ])
    parts = read(source)
    del parts["xl/new/gone.xml"]
    rels = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{}</Relationships>'
    parts["xl/drawings/_rels/drawing7.xml.rels"] = rels.format(
        f'<Relationship Id="rId1" Type="{image}" Target="../media/image1.png"/>'
        f'<Relationship Id="rId2" Type="{link}" Target="mailto:a@example.com" TargetMode="External"/>').encode()
    parts["xl/media/image1.png"] = _png("red")
    parts["xl/new/_rels/thing3.xml.rels"] = rels.format(
        f'<Relationship Id="rId1" Type="{new}" Target="data.bin"/>').encode()
    parts["xl/new/data.bin"] = b"\0\1"
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(b"</Types>", (
        b'<Default Extension="bin" ContentType="application/x-data"/><Override PartName="/xl/new/thing3.xml" '
        b'ContentType="application/x-thing+xml"/></Types>'))
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)

    model = export_model(source)
    assert model["manifest"]["warnings"] == [] and validate_model(model) == []
    chart, = model["sheets"][0]["charts"]
    assert "<keep/>" in chart["xml"] and set(chart["rels"]) == {"rId1", "rId2", "rId3"}
    import_model(model, target)
    restored = read(target)
    assert faults(restored) == set()
    assert restored["xl/charts/chart1.xml"] == parts["xl/charts/chart1.xml"]
    assert restored["xl/new/thing3.xml"] == b"<thing/>" and restored["xl/new/data.bin"] == b"\0\1"
    assert b"application/x-thing+xml" in restored["[Content_Types].xml"]
    all_rels = b"".join(content for name, content in restored.items() if name.endswith(".rels")).decode()
    assert "mailto:a@example.com" in all_rels and "https://example.com/" in all_rels
    assert [content for name, content in restored.items() if name.startswith("xl/media/")] == [_png("red")]
    again = export_model(target)
    assert diff_models(model, again) == []
    again["sheets"][0]["charts"][0]["rels"]["rId1"]["rels"]["rId2"]["target"] = "mailto:b@example.com"
    assert len(diff_models(model, again)) == 1
    model["media"].clear()
    assert len(validate_model(model)) == 1


def test_a_chart_whose_part_is_missing_falls_back(tmp_path):
    from xlsx2txt.drawings import CHART_RELS
    from .packages import read

    source = tmp_path / "chart.xlsx"
    _chart_file(source, [("rId1", CHART_RELS["package"], "../embeddings/gone.xlsx", b"")])
    parts = read(source)
    del parts["xl/embeddings/gone.xlsx"]
    parts["xl/charts/chart1.xml"] = parts["xl/charts/chart1.xml"].replace(b"<keep/>", b'<keep id="rId1"/>')
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    model = export_model(source)
    chart = model["sheets"][0]["charts"][0]
    assert "rels" not in chart and "<keep" not in chart["xml"]
    assert any("chart 1 is exported as openpyxl reads it" in w and "not there" in w for w in model["manifest"]["warnings"])


def test_a_chart_whose_relationships_cannot_be_read(tmp_path):
    """openpyxl reads none of them when one has no target: the restored chart
    named shapes that were not there."""
    from xlsx2txt.drawings import CHART_RELS
    from .packages import faults, read

    source, target = tmp_path / "chart.xlsx", tmp_path / "restored.xlsx"
    _chart_file(source, [("rId1", CHART_RELS["chartUserShapes"], "../drawings/drawing7.xml", b"<shapes/>"),
                         ("rId2", CHART_RELS["chartStyle"], "style1.xml", b"<style/>")])
    parts = read(source)
    parts["xl/charts/_rels/chart1.xml.rels"] = parts["xl/charts/_rels/chart1.xml.rels"].replace(b' Target="style1.xml"', b"")
    parts["xl/charts/chart1.xml"] = parts["xl/charts/chart1.xml"].replace(b"<extLst>", (
        b'<userShapes xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/><extLst>'))
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    model = export_model(source)
    assert any("chart 1 is exported as openpyxl reads it (it refers to rId1" in w for w in model["manifest"]["warnings"])
    import_model(model, target)
    assert faults(read(target)) == set()


@pytest.mark.parametrize("readable", [True, False])
def test_a_chart_with_data_linked_to_nothing(tmp_path, readable):
    """<externalData> without its relationship: the chart is kept without it."""
    from .packages import faults, read

    source, target = tmp_path / "chart.xlsx", tmp_path / "restored.xlsx"
    _chart_file(source, [])
    parts = read(source)
    del parts["xl/charts/_rels/chart1.xml.rels"]
    chart = parts["xl/charts/chart1.xml"]
    if not readable:  # by openpyxl: the chart is kept with the shapes
        chart = re.sub(rb'<idx val="0"', b'<idx val="zero"', chart, count=1)
    parts["xl/charts/chart1.xml"] = chart.replace(b"<extLst>", (
        b'<externalData xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">'
        b'<autoUpdate val="0"/></externalData><extLst>'))
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    model = export_model(source)
    assert model["manifest"]["warnings"] == [] and validate_model(model) == []
    import_model(model, target)
    restored = read(target)
    assert faults(restored) == set() and restored["xl/charts/chart1.xml"] == chart


EXAMPLE_04 = Path(__file__).resolve().parent.parent / "examples" / "04-images-charts.xlsx"


def test_pictures_in_cells(tmp_path):
    import zipfile
    from xlsx2txt.richdata import cell_pictures

    model = export_model(EXAMPLE_04)
    assert model["manifest"]["warnings"] == []
    sheet = next(s for s in model["sheets"] if s["name"] == "In cells")
    assert sheet["cells"]["B2"] == {"v": "#VALUE!", "t": "e", "vm": 1}
    assert sorted(model["richData"]) == ["rdrichvalue.xml", "rdrichvaluestructure.xml", "richValueRel.xml"]
    pictures = cell_pictures(model)
    assert sorted(pictures) == [1, 2] and all(name in model["media"] for name in pictures.values())

    restored = tmp_path / "restored.xlsx"
    from xlsx2txt.importer import import_model
    import_model(model, restored)
    with zipfile.ZipFile(EXAMPLE_04) as a, zipfile.ZipFile(restored) as b:
        for name in ["xl/metadata.xml", "xl/richData/rdrichvalue.xml", "xl/richData/richValueRel.xml"]:
            assert a.read(name) == b.read(name), name
        assert 'vm="1"' in b.read("xl/worksheets/sheet3.xml").decode()
    assert diff_models(model, export_model(restored)) == []

    model["media"].pop(pictures[1])
    del model["richData"]["rdrichvalue.xml"]
    assert validate_model(model) == [
        "rich data file not found: data/richData/rdrichvalue.xml",
        f"picture of richData/richValueRel.xml not found: data/media/{pictures[1]}",
    ]


def test_rich_data_with_unknown_links_is_reported(tmp_path):
    import zipfile

    source = tmp_path / "rich.xlsx"
    with zipfile.ZipFile(EXAMPLE_04) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    rels = "xl/richData/_rels/richValueRel.xml.rels"
    parts[rels] = parts[rels].replace(b'TargetMode', b'X', 1).replace(
        b"</Relationships>", b'<Relationship Id="rId9" Type="http://example.com/x" Target="http://example.com" '
        b'TargetMode="External"/></Relationships>')
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    model = export_model(source)
    assert "richData" not in model["workbook"] and model["metadata"] is None
    assert "vm" not in next(s for s in model["sheets"] if s["name"] == "In cells")["cells"]["B2"]
    assert any(w.startswith("pictures in cells / rich data types:") for w in model["manifest"]["warnings"])


def test_picture_as_stored(tmp_path):
    """openpyxl writes a frame of its own for every picture: its name and
    alternative text, hyperlink, cropping and outline were dropped."""
    import re
    import zipfile

    from xlsx2txt.converter import roundtrip_diff

    path = tmp_path / "picture.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.add_image(Image(BytesIO(_png((200, 30, 30)))), "B2")
    wb.save(path)
    pic = ('<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo" descr="Company logo"><a:hlinkClick '
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId2"/></xdr:cNvPr>'
           '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip '
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId1"/>'
           '<a:srcRect t="5000" b="5000"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm>'
           '<a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
           '</a:prstGeom><a:ln w="9525"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></xdr:spPr>'
           '</xdr:pic>')
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    drawing = parts["xl/drawings/drawing1.xml"].decode()
    drawing = re.sub(r"<pic>.*</pic>", pic, drawing, flags=re.S).replace(
        "<wsDr ", '<wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ', 1)
    parts["xl/drawings/drawing1.xml"] = drawing.encode()
    parts["xl/drawings/_rels/drawing1.xml.rels"] = parts["xl/drawings/_rels/drawing1.xml.rels"].replace(
        b"</Relationships>", b'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
        b'relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>')
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    model = export_model(path)
    (image,) = model["sheets"][0]["images"]
    assert 'descr="Company logo"' in image["pic"] and '<a:srcRect t="5000" b="5000"/>' in image["pic"]
    assert 'id=""' in image["pic"] and 'r:embed=""' in image["pic"] and 'r:id="rId1"' in image["pic"]
    assert image["rels"] == {"rId1": {"type": "hyperlink", "target": "https://example.com/", "external": True}}
    assert roundtrip_diff(model) == []

    out = tmp_path / "out"
    export_xlsx(path, out)
    import_dir(out, tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        written = archive.read("xl/drawings/drawing1.xml").decode()
        rels = archive.read("xl/drawings/_rels/drawing1.xml.rels").decode()
    link = re.search(r'<a:hlinkClick [^>]*r:id="(rId\d+)"', written).group(1)
    assert re.search(rf'<Relationship [^>]*Target="https://example.com/"[^>]*Id="{link}"', rels)
    assert "https://example.com/" in rels and 'TargetMode="External"' in rels
    assert re.search(r'<a:blip [^>]*r:embed="rId1"', written)
    assert export_model(tmp_path / "again.xlsx")["sheets"][0]["images"] == model["sheets"][0]["images"]

    # openpyxl's own frame is not kept.
    plain = tmp_path / "plain.xlsx"
    wb = Workbook()
    wb.active.add_image(Image(BytesIO(_png((200, 30, 30)))), "B2")
    wb.save(plain)
    assert "pic" not in export_model(plain)["sheets"][0]["images"][0]


def test_picture_with_svg(tmp_path):
    """An icon Excel inserts is an SVG picture with a PNG for older readers:
    the SVG (a picture of its own) was lost, and so was an HD photo."""
    import re
    import zipfile

    from xlsx2txt.converter import roundtrip_diff

    svg = b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 8 8"><circle cx="4" cy="4" r="3"/></svg>'
    path = tmp_path / "icon.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.add_image(Image(BytesIO(_png((30, 30, 200)))), "B2")
    wb.save(path)
    pic = ('<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Graphic 1" descr="A dot"/><xdr:cNvPicPr>'
           '<a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip '
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId1"><a:extLst>'
           '<a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip '
           'xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId2"/></a:ext>'
           '</a:extLst></a:blip><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm>'
           '<a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
           '</a:prstGeom></xdr:spPr></xdr:pic>')
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    drawing = parts["xl/drawings/drawing1.xml"].decode()
    drawing = re.sub(r"<pic>.*</pic>", pic, drawing, flags=re.S).replace(
        "<wsDr ", '<wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ', 1)
    parts["xl/drawings/drawing1.xml"] = drawing.encode()
    parts["xl/drawings/_rels/drawing1.xml.rels"] = parts["xl/drawings/_rels/drawing1.xml.rels"].replace(
        b"</Relationships>", b'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
        b'relationships/image" Target="../media/image2.svg"/></Relationships>')
    parts["xl/media/image2.svg"] = svg
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
        b"<Default ", b'<Default Extension="svg" ContentType="image/svg+xml"/><Default ', 1)
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    model = export_model(path)
    (image,) = model["sheets"][0]["images"]
    assert "svgBlip" in image["pic"]
    (name,) = [rel["file"] for rel in image["rels"].values()]
    assert name.endswith(".svg") and model["media"][name] == svg
    assert roundtrip_diff(model) == []

    out = tmp_path / "out"
    export_xlsx(path, out)
    assert (out / "data" / "media" / name).read_bytes() == svg
    import_dir(out, tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        written = archive.read("xl/drawings/drawing1.xml").decode()
        rels = archive.read("xl/drawings/_rels/drawing1.xml.rels").decode()
        types = archive.read("[Content_Types].xml").decode()
        link = re.search(r'<asvg:svgBlip [^>]*r:embed="(rId\d+)"', written).group(1)
        target = re.search(rf'<Relationship [^>]*Target="/(xl/media/[^"]+)"[^>]*Id="{link}"', rels).group(1)
        assert archive.read(target) == svg
    assert 'Extension="svg" ContentType="image/svg+xml"' in types
    assert export_model(tmp_path / "again.xlsx")["sheets"][0]["images"] == model["sheets"][0]["images"]


# ---------------------------------------------------------------------------
# The order of pictures and charts
# ---------------------------------------------------------------------------

def _layered(path, order):
    """A picture, three charts of all kinds of anchors and a text box, drawn
    in the given order of names."""
    anchors = {
        "one": OneCellAnchor(_from=AnchorMarker(col=1, row=1), ext=XDRPositiveSize2D(cx=3000000, cy=2000000)),
        "two": TwoCellAnchor(_from=AnchorMarker(col=2, row=2), to=AnchorMarker(col=6, row=9)),
        "abs": AbsoluteAnchor(pos=XDRPoint2D(x=9525, y=9525), ext=XDRPositiveSize2D(cx=3000000, cy=2000000)),
    }
    wb = Workbook()
    ws = wb.active
    ws.append([1, 2, 3])
    for title, anchor in anchors.items():
        chart = BarChart()
        chart.title = title
        chart.add_data(Reference(ws, min_col=1, max_col=3, min_row=1))
        chart.anchor = anchor
        ws.add_chart(chart)
    buffer = BytesIO()
    PILImage.new("RGB", (9, 9)).save(buffer, format="PNG")
    ws.add_image(Image(buffer), "C3")
    wb.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    drawing = "xl/drawings/drawing1.xml"
    root, children = split_children(parts[drawing].decode())
    numbers = {"one": 1, "two": 2, "abs": 3, "picture": 4}
    found = {name: next(c for c in children if f'r:id="rId{n}"' in c or f'r:embed="rId{n}"' in c)
             for name, n in numbers.items()}
    found["box"] = ('<twoCellAnchor><from><col>1</col><colOff>0</colOff><row>1</row><rowOff>0</rowOff></from>'
                    '<to><col>3</col><colOff>0</colOff><row>3</row><rowOff>0</rowOff></to><sp><nvSpPr>'
                    '<cNvPr id="50" name="Box"/><cNvSpPr/></nvSpPr><spPr/></sp><clientData/></twoCellAnchor>')
    xml = parts[drawing].decode()
    start = xml.index(children[0])
    parts[drawing] = (xml[:start] + "".join(found[name] for name in order) + "</wsDr>").encode()
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def _drawn(path):
    """What is drawn on the first sheet, from the bottom up: the title of a
    chart with the kind of its anchor, or the picture or box."""
    result = []
    with zipfile.ZipFile(path) as archive:
        rels = dict(re.findall(r'Target="([^"]*)" Id="([^"]*)"', archive.read(
            "xl/drawings/_rels/drawing1.xml.rels").decode()))
        targets = {rel_id: target for target, rel_id in rels.items()}
        for anchor in split_children(archive.read("xl/drawings/drawing1.xml").decode())[1]:
            chart = re.search(r'chart\b[^>]* r:id="([^"]*)"', anchor)
            if chart:
                title = re.search(r"<(?:a:)?t>(\w+)<", archive.read(targets[chart.group(1)].lstrip("/")).decode())
                result.append((title.group(1), local_name(anchor)))
            else:
                result.append("picture" if "pic>" in anchor else "box")
    return result


@pytest.mark.parametrize("order", [
    ["picture", "one", "box", "two", "abs"],
    ["two", "one", "picture", "abs", "box"],  # as openpyxl writes them: by kind of anchor
    ["abs", "picture", "two", "one", "box"],
    ["box", "one", "two", "picture", "abs"],
])
def test_order_of_pictures_and_charts(tmp_path, order):
    _layered(tmp_path / "a.xlsx", order)
    before = _drawn(tmp_path / "a.xlsx")
    assert [x if isinstance(x, str) else x[0] for x in before] == order
    model = export_xlsx(tmp_path / "a.xlsx", tmp_path / "out")
    sheet = model["sheets"][0]
    assert ["layer" in g for g in sheet["charts"] + sheet["images"]] == [order[0] != "two"] * 4
    import_dir(tmp_path / "out", tmp_path / "b.xlsx")
    assert _drawn(tmp_path / "b.xlsx") == before
    assert diff_models(model, export_model(tmp_path / "b.xlsx"), ignore_cached=True) == []


def test_picture_without_layer_goes_on_top(tmp_path):
    _layered(tmp_path / "a.xlsx", ["picture", "one", "box", "two", "abs"])
    model = export_model(tmp_path / "a.xlsx")
    del model["sheets"][0]["images"][0]["layer"]
    import_model(model, tmp_path / "b.xlsx")
    assert [x for x in _drawn(tmp_path / "b.xlsx") if x != "box"][-1] == "picture"


def test_order_is_seen_by_diff_and_checked(tmp_path):
    _layered(tmp_path / "a.xlsx", ["picture", "one", "two", "abs", "box"])
    _layered(tmp_path / "b.xlsx", ["one", "picture", "two", "abs", "box"])
    assert diff_models(export_model(tmp_path / "a.xlsx"), export_model(tmp_path / "b.xlsx"))
    export_xlsx(tmp_path / "a.xlsx", tmp_path / "out")
    path = tmp_path / "out" / "data" / "sheets" / "Sheet.json"
    path.write_text(path.read_text(encoding="utf-8").replace('"layer": 0', '"layer": "low"', 1), encoding="utf-8")
    with pytest.raises(FormatError, match="layer"):
        read_model(tmp_path / "out")


# ---------------------------------------------------------------------------
# Frames of charts: name, alternative text, hyperlink, macro, locks
# ---------------------------------------------------------------------------

def _framed(path, frames, client_data="<clientData/>"):
    """A sheet with a chart per frame (name -> the start tag's attributes and
    content of ``cNvPr``) and a picture, and a chart sheet with a named chart."""
    wb = Workbook()
    ws = wb.active
    ws.append([1, 2, 3])

    def chart():
        result = BarChart()
        result.add_data(Reference(ws, min_col=1, max_col=3, min_row=1))
        return result
    for number in range(len(frames)):
        ws.add_chart(chart(), f"C{number * 20 + 1}")
    ws.add_image(Image(BytesIO(_png("red"))), "A9")
    wb.create_chartsheet("Alone").add_chart(chart())
    wb.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    for drawing, names in (("drawing1", frames), ("drawing2", ['name="Alone at last"/>'])):
        part = f"xl/drawings/{drawing}.xml"
        xml = parts[part].decode()
        for number, frame in enumerate(names, 1):
            xml = xml.replace(f'<cNvPr id="{number}" name="Chart {number}" />', f'<cNvPr id="{number}" {frame}', 1)
        parts[part] = re.sub(r"<clientData />", client_data, xml).encode()
    rels = "xl/drawings/_rels/drawing1.xml.rels"
    parts[rels] = parts[rels].replace(b"</Relationships>", (
        '<Relationship Id="rId70" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
        'Target="https://example.com/?a=1&amp;b=2" TargetMode="External"/></Relationships>').encode())
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def test_chart_frames(tmp_path):
    _framed(tmp_path / "a.xlsx", [
        'name="Chart 1"/>',  # as openpyxl writes it
        'name="Продажі &amp; &quot;co&quot;" descr="Sales by month" title="Sales">'
        '<a:hlinkClick r:id="rId70" tooltip="More"/></cNvPr>',
        'name="Chart 7"/>',  # Excel's own name, of another number
    ])
    model = export_xlsx(tmp_path / "a.xlsx", tmp_path / "out")
    charts = model["sheets"][0]["charts"]
    assert ["frame" in chart for chart in charts] == [False, True, True]
    assert charts[1]["frameRels"] == {
        "rId1": {"type": "hyperlink", "target": "https://example.com/?a=1&b=2", "external": True}}
    assert "frameRels" not in charts[2]
    assert "Alone at last" in model["workbook"]["chartsheets"][0]["charts"][0]["frame"]
    import_dir(tmp_path / "out", tmp_path / "b.xlsx")
    with zipfile.ZipFile(tmp_path / "b.xlsx") as archive:
        drawing = archive.read("xl/drawings/drawing1.xml").decode()
        rels = archive.read("xl/drawings/_rels/drawing1.xml.rels").decode()
        assert 'name="Alone at last"' in archive.read("xl/drawings/drawing2.xml").decode()
    assert re.findall(r'<(?:\w+:)?cNvPr id="(\d+)" name="([^"]*)"', drawing)[:3] == [
        ("1", "Chart 1"), ("2", "Продажі &amp; &quot;co&quot;"), ("3", "Chart 7")]
    assert 'descr="Sales by month" title="Sales"' in drawing
    link = re.search(r'hlinkClick[^>]* r:id="([^"]*)"', drawing).group(1)
    assert re.search(rf'Id="{link}"[^>]*Target="https://example.com/\?a=1&amp;b=2" TargetMode="External"', rels)
    assert len(load_workbook(tmp_path / "b.xlsx").worksheets[0]._charts) == 3
    assert diff_models(model, export_model(tmp_path / "b.xlsx"), ignore_cached=True) == []


def test_not_printed_and_not_locked(tmp_path):
    _framed(tmp_path / "a.xlsx", ['name="Chart 1"/>'], '<clientData fLocksWithSheet="0" fPrintsWithSheet="0"/>')
    model = export_xlsx(tmp_path / "a.xlsx", tmp_path / "out")
    sheet = model["sheets"][0]
    for entry in sheet["charts"] + sheet["images"]:
        assert entry["anchor"]["locked"] is False and entry["anchor"]["printed"] is False
    import_dir(tmp_path / "out", tmp_path / "b.xlsx")
    with zipfile.ZipFile(tmp_path / "b.xlsx") as archive:
        drawing = archive.read("xl/drawings/drawing1.xml").decode()
    assert re.findall(r"<clientData[^>]*>", drawing) == ['<clientData fLocksWithSheet="0" fPrintsWithSheet="0" />'] * 2
    assert diff_models(model, export_model(tmp_path / "b.xlsx"), ignore_cached=True) == []


def test_missing_picture_of_a_chart_frame(tmp_path):
    _framed(tmp_path / "a.xlsx", ['name="Sales"/>'])
    model = export_model(tmp_path / "a.xlsx")
    model["sheets"][0]["charts"][0]["frameRels"] = {"rId1": {"type": "image", "file": "gone.png"}}
    assert any("gone.png" in error for error in validate_model(model))
    with pytest.raises(ValueError, match="gone.png"):
        import_model(model, tmp_path / "b.xlsx")
