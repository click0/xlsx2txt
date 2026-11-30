"""Form controls are kept (see xlsx2txt.controls)."""

import importlib.util
import re
import zipfile
from pathlib import Path

from openpyxl import Workbook, load_workbook

from xlsx2txt import diff_models, export_model
from xlsx2txt.importer import import_model
from xlsx2txt.package import patch_package

_spec = importlib.util.spec_from_file_location(
    "generate", Path(__file__).resolve().parent.parent / "examples" / "generate.py")
generate = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(generate)

COMPAT = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
          '<mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">'
          '<xdr:twoCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
          'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" editAs="oneCell">'
          '<xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff>'
          '</xdr:from><xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row>'
          '<xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink=""><xdr:nvSpPr>'
          '<xdr:cNvPr id="1025" name="Check Box 1" hidden="1"><a:extLst><a:ext '
          'uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt spid="_x0000_s1025"/></a:ext></a:extLst>'
          '</xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
          '</xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></mc:Choice><mc:Fallback/>'
          '</mc:AlternateContent>')


def _source(path, comment=False, drawing=False):
    wb = Workbook()
    ws = wb.active
    ws.title = "Form"
    ws["B2"] = True
    if comment:
        from openpyxl.comments import Comment
        ws["A1"].comment = Comment("note", "me")
    wb.save(path)
    patches = {"form_controls": {"Form": generate._form_controls()}}
    if drawing:
        patches["shapes"] = {"Form": [{"xml": COMPAT}]}
    patch_package(path, **patches)


def _vml_ids(path):
    with zipfile.ZipFile(path) as archive:
        vml = "".join(archive.read(n).decode() for n in archive.namelist() if n.endswith(".vml"))
    return sorted(re.findall(r'(?:o:spid|\bid)="_x0000_s(\d+)"', vml))


def test_form_controls_roundtrip(tmp_path):
    source = tmp_path / "form.xlsx"
    _source(source, drawing=True)
    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    controls = model["sheets"][0]["formControls"]
    assert sorted(controls["props"]) == ["rId1", "rId2", "rId3"]  # numbered in order
    assert len(controls["vml"]) == 4  # the shape type and three shapes
    assert len(model["sheets"][0]["shapes"]) == 1  # the drawing copy of the check box

    restored = tmp_path / "restored.xlsx"
    import_model(model, restored)
    with zipfile.ZipFile(restored) as archive:
        sheet = archive.read("xl/worksheets/sheet1.xml").decode()
        names = archive.namelist()
        types = archive.read("[Content_Types].xml").decode()
    assert sheet.index("<legacyDrawing") < sheet.index("<mc:AlternateContent")
    assert len([n for n in names if n.startswith("xl/ctrlProps/")]) == 3
    assert types.count("controlproperties+xml") == 3 and 'Extension="vml"' in types
    assert _vml_ids(restored) == ["1025", "1026", "1027"]
    load_workbook(restored)
    assert diff_models(model, export_model(restored)) == []


def test_form_controls_with_comments(tmp_path):
    source = tmp_path / "form.xlsx"
    _source(source, comment=True)
    model = export_model(source)
    restored = tmp_path / "restored.xlsx"
    import_model(model, restored)
    # openpyxl numbers comment shapes from 1026: the clashing one moves.
    assert _vml_ids(restored) == ["1025", "1026", "1027", "1028"]
    restored_model = export_model(restored)
    assert diff_models(model, restored_model) == []
    assert restored_model["sheets"][0]["cells"]["A1"].get("comment")


def test_activex_controls_are_reported(tmp_path):
    source = tmp_path / "form.xlsx"
    _source(source, drawing=True)
    with zipfile.ZipFile(source) as archive:
        parts = {n: archive.read(n) for n in archive.namelist()}
    rels = "xl/worksheets/_rels/sheet1.xml.rels"
    parts[rels] = parts[rels].replace(b'relationships/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"',
                                      b'relationships/control" Target="../activeX/activeX1.xml"', 1)
    parts["xl/activeX/activeX1.xml"] = b"<ax/>"
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    model = export_model(source)
    assert "formControls" not in model["sheets"][0] and "shapes" not in model["sheets"][0]
    warnings = model["manifest"]["warnings"]
    assert "form controls / ActiveX controls: 4 part(s) are not exported" in warnings
    assert "Sheet 'Form': 1 form control(s) or shape(s) with unsupported links are not exported" in warnings


def test_form_controls_in_text_and_validation(tmp_path):
    from xlsx2txt.compare import validate_model
    from xlsx2txt.text import render_text

    source = tmp_path / "form.xlsx"
    _source(source)
    model = export_model(source)
    text = render_text(model)
    assert "form control 'Check Box 1'" in text and "form control 'Button 3'" in text
    del model["sheets"][0]["formControls"]["props"]["rId2"]
    assert validate_model(model) == ["[Form] form control: no properties for rId2 (formControls.props)"]


EXAMPLE_08 = Path(__file__).resolve().parent.parent / "examples" / "08-shapes.xlsx"


def test_embedded_objects_roundtrip(tmp_path):
    from xlsx2txt.compare import validate_model

    model = export_model(EXAMPLE_08)
    assert model["manifest"]["warnings"] == []
    form = next(s for s in model["sheets"] if s["name"] == "Form")
    ole = form["oleObjects"]
    assert {rel["type"] for rel in ole["rels"].values()} == {"package", "image"}
    docx = next(rel["file"] for rel in ole["rels"].values() if rel["type"] == "package")
    assert model["embeddings"][docx].startswith(b"PK")
    assert list(ole["vmlRels"]) == ["rId1"] and 'o:relid="rId1"' in ole["vml"][-1]

    restored = tmp_path / "restored.xlsx"
    import_model(model, restored)
    with zipfile.ZipFile(restored) as archive:
        embedded = [n for n in archive.namelist() if n.startswith("xl/embeddings/")]
        assert [archive.read(n) for n in embedded] == [model["embeddings"][docx]]
        sheet = archive.read("xl/worksheets/sheet3.xml").decode()
    # <oleObjects> before <controls>, both after <legacyDrawing>.
    assert sheet.index("<legacyDrawing") < sheet.index("<oleObjects") < sheet.index("<controls")
    assert diff_models(model, export_model(restored)) == []

    del model["embeddings"][docx]
    assert validate_model(model) == [f"[Form] embedded object: file not found: data/embeddings/{docx}"]


def test_linked_objects_are_reported(tmp_path):
    source = tmp_path / "linked.xlsx"
    with zipfile.ZipFile(EXAMPLE_08) as archive:
        parts = {n: archive.read(n) for n in archive.namelist()}
    rels = "xl/worksheets/_rels/sheet3.xml.rels"
    parts[rels] = re.sub(rb'Type="[^"]*/package" Target="[^"]*"',
                         b'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" '
                         b'Target="file:///C:/minutes.docx" TargetMode="External"', parts[rels])
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    model = export_model(source)
    form = next(s for s in model["sheets"] if s["name"] == "Form")
    assert "oleObjects" not in form and "formControls" in form
    assert any(w.startswith("embedded objects (OLE)") for w in model["manifest"]["warnings"])
