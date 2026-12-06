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
    patches = {"form_controls": {"Form": generate._form_controls()},
               "embeddings": {"activeX_checkbox.xml": generate.ACTIVEX_CHECKBOX.encode()},
               "media": {"activex.png": generate._png((240, 240, 240), (128, 24))}}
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
    assert len(controls["vml"]) == 5  # the shape type, three form controls and an ActiveX control
    assert controls["rels"]["rId4"]["type"] == "activeX" and controls["vmlRels"] == {"rId1": controls["rels"]["rId5"]["file"]}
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
    assert _vml_ids(restored) == ["1025", "1026", "1027", "1030"]
    load_workbook(restored)
    assert diff_models(model, export_model(restored)) == []


def test_form_controls_with_comments(tmp_path):
    source = tmp_path / "form.xlsx"
    _source(source, comment=True)
    model = export_model(source)
    restored = tmp_path / "restored.xlsx"
    import_model(model, restored)
    # openpyxl numbers comment shapes from 1026: the clashing one moves.
    assert _vml_ids(restored) == ["1025", "1026", "1027", "1030", "1031"]
    restored_model = export_model(restored)
    assert diff_models(model, restored_model) == []
    assert restored_model["sheets"][0]["cells"]["A1"].get("comment")


def _with_activex(source, external=False):
    """Turn the first form control into an ActiveX control (its part and binary data)."""
    with zipfile.ZipFile(source) as archive:
        parts = {n: archive.read(n) for n in archive.namelist()}
    rels = "xl/worksheets/_rels/sheet1.xml.rels"
    target = b'Target="file:///C:/x.ocx" TargetMode="External"' if external else b'Target="../activeX/activeX1.xml"'
    parts[rels] = parts[rels].replace(b'relationships/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"',
                                      b'relationships/control" ' + target, 1)
    parts["xl/activeX/activeX1.xml"] = (
        b'<ax:ocx ax:classid="{8BD21D40-EC42-11CE-9E0D-00AA006002F3}" ax:persistence="persistStreamInit" r:id="rId1" '
        b'xmlns:ax="http://schemas.microsoft.com/office/2006/activeX" '
        b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>')
    parts["xl/activeX/_rels/activeX1.xml.rels"] = (
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" '
        b'Type="http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary" Target="activeX1.bin"/>'
        b'</Relationships>')
    parts["xl/activeX/activeX1.bin"] = b"\x00binary state"
    del parts["xl/ctrlProps/ctrlProp1.xml"]  # the form control it replaces
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def test_activex_controls_roundtrip(tmp_path):
    source = tmp_path / "activex.xlsx"
    _source(source, drawing=True)
    _with_activex(source)
    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    controls = model["sheets"][0]["formControls"]
    activex = controls["rels"]["rId1"]
    assert activex["type"] == "activeX" and model["embeddings"][activex["rels"]["rId1"]] == b"\x00binary state"
    assert sorted(controls["props"]) == ["rId2", "rId3"]

    restored = tmp_path / "restored.xlsx"
    import_model(model, restored)
    with zipfile.ZipFile(restored) as archive:
        names = archive.namelist()
        types = archive.read("[Content_Types].xml").decode()
    assert {"xl/activeX/activeX1.xml", "xl/activeX/activeX1.bin", "xl/activeX/_rels/activeX1.xml.rels"} <= set(names)
    assert "activeX+xml" in types
    assert diff_models(model, export_model(restored)) == []


def test_linked_activex_controls_are_reported(tmp_path):
    source = tmp_path / "activex.xlsx"
    _source(source, drawing=True)
    _with_activex(source, external=True)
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


def test_linked_objects_roundtrip(tmp_path):
    source = tmp_path / "linked.xlsx"
    with zipfile.ZipFile(EXAMPLE_08) as archive:
        parts = {n: archive.read(n) for n in archive.namelist() if not n.startswith("xl/embeddings/")}
    rels = "xl/worksheets/_rels/sheet3.xml.rels"
    parts[rels] = re.sub(rb'Type="[^"]*/package" Target="[^"]*"',
                         b'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" '
                         b'Target="file:///C:/minutes.docx" TargetMode="External"', parts[rels])
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    form = next(s for s in model["sheets"] if s["name"] == "Form")
    assert {"type": "oleObject", "target": "file:///C:/minutes.docx", "external": True} in form["oleObjects"]["rels"].values()
    restored = tmp_path / "restored.xlsx"
    import_model(model, restored)
    with zipfile.ZipFile(restored) as archive:
        restored_rels = archive.read(rels).decode()
    assert 'Target="file:///C:/minutes.docx" TargetMode="External"' in restored_rels
    assert diff_models(model, export_model(restored)) == []

def test_buttons_without_controls(tmp_path):
    """Buttons written as VML shapes only (XlsxWriter, older Excel: no
    <controls>) were dropped without a warning; next to a comment they share
    the legacy drawing."""
    import re
    import zipfile

    from openpyxl import Workbook, load_workbook
    from openpyxl.comments import Comment

    from xlsx2txt import export_model, export_xlsx, import_dir
    from xlsx2txt.converter import roundtrip_diff
    from xlsx2txt.text import render_text

    button = ('<v:shape id="_x0000_s1026" type="#_x0000_t201" style="position:absolute;margin-left:96pt;'
              'margin-top:15pt;width:48pt;height:15pt;z-index:2" o:button="t" fillcolor="buttonFace [67]">'
              '<v:textbox><div style="text-align:center"><font face="Calibri" size="220">Run</font></div>'
              '</v:textbox><x:ClientData ObjectType="Button"><x:Anchor>2, 0, 1, 0, 3, 0, 2, 0</x:Anchor>'
              '<x:FmlaMacro>[0]!say_hello</x:FmlaMacro></x:ClientData></v:shape>')
    shape_type = ('<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" '
                  'path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/></v:shapetype>')
    path = tmp_path / "button.xlsx"
    wb = Workbook()
    wb.active["A1"].comment = Comment("a note", "Olena")
    wb.save(path)
    note = ('<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">'
            '<v:stroke joinstyle="miter"/></v:shapetype><v:shape id="_x0000_s1025" type="#_x0000_t202" '
            'style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;'
            'z-index:1;visibility:hidden" fillcolor="#ffffe1"><x:ClientData ObjectType="Note"><x:Row>0</x:Row>'
            '<x:Column>0</x:Column></x:ClientData></v:shape>')
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    name = next(n for n in parts if n.endswith(".vml"))
    parts[name] = ('<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
                   'xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap '
                   f'v:ext="edit" data="1"/></o:shapelayout>{note}{shape_type}{button}</xml>').encode()
    with zipfile.ZipFile(path, "w") as archive:
        for part, data in parts.items():
            archive.writestr(part, data)

    model = export_model(path)
    sheet = model["sheets"][0]
    assert [local for local in (re.match(r"<\w+:(\w+)", f).group(1) for f in sheet["vmlShapes"]["vml"])] == [
        "shapetype", "shape"]
    assert sheet["cells"]["A1"]["comment"]["text"] == "a note"
    assert "legacy button -> [0]!say_hello" in render_text(model)
    assert roundtrip_diff(model) == []

    export_xlsx(path, tmp_path / "out")
    import_dir(tmp_path / "out", tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        written = next(archive.read(n) for n in archive.namelist() if n.endswith(".vml")).decode()
    ids = re.findall(r'<\w+:shape [^>]*?\bid="(_x0000_s\d+)"', written)
    assert len(ids) == 2 and len(set(ids)) == 2  # the comment's box was renumbered
    assert "[0]!say_hello" in written
    assert load_workbook(tmp_path / "again.xlsx").active["A1"].comment.text == "a note"
    assert export_model(tmp_path / "again.xlsx")["sheets"][0]["vmlShapes"] == sheet["vmlShapes"]
