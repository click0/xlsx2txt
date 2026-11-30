"""Tests for images, charts, rich text and VBA sources."""

from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from PIL import Image as PILImage

from xlsx2txt import diff_models, export_model, export_xlsx, import_dir, load_model
from xlsx2txt.compare import validate_model
from xlsx2txt.converter import roundtrip_diff
from xlsx2txt.drawings import anchor_from_json, anchor_to_json
from xlsx2txt.importer import _vba_archive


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


def test_chart_with_unknown_part_falls_back(tmp_path):
    source = tmp_path / "chart.xlsx"
    _chart_file(source, [("rId1", "http://example.com/unknown", "http://example.com/x", None)])
    model = export_model(source)
    chart = model["sheets"][0]["charts"][0]
    assert "rels" not in chart and "<keep/>" not in chart["xml"]
    assert any("chart 1 is exported as openpyxl reads it" in w for w in model["manifest"]["warnings"])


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
