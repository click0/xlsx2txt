"""What the relationships of a package link: other workbooks, the pictures of
the theme, the signature of the macros. Compared with the parts of the
original, not only with a second export: a link that is read wrong comes back
wrong the same way."""

import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree

import pytest
from openpyxl import Workbook

from xlsx2txt import diff_models, export_model, import_model
from xlsx2txt.compare import validate_model
from xlsx2txt.text import render_text

EXAMPLES_DIR = Path(__file__).resolve().parent.parent / "examples"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _parts(path):
    with zipfile.ZipFile(path) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


def _write(path, parts):
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def _book(path, change):
    """A workbook with its parts changed by ``change(parts)``."""
    wb = Workbook()
    wb.active["A1"] = 5
    wb.save(path)
    parts = _parts(path)
    change(parts)
    _write(path, parts)
    return path


def _replace(parts, name, old, new):
    text = parts[name].decode()
    assert old in text, name
    parts[name] = text.replace(old, new, 1).encode()


def _relationship(parts, rels, rel_id, kind, target, external=False):
    parts.setdefault(rels, b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                           b"</Relationships>")
    kind = kind if "/" in kind else f"{REL}/{kind}"
    mode = ' TargetMode="External"' if external else ""
    _replace(parts, rels, "</Relationships>", f'<Relationship Id="{rel_id}" Type="{kind}" Target="{target}"{mode}/>'
             "</Relationships>")


def _links(path):
    """``{(part, id): (type, target)}`` of the external relationships."""
    return {(name, rel.get("Id")): (rel.get("Type"), rel.get("Target"))
            for name, content in _parts(path).items() if name.endswith(".rels")
            for rel in ElementTree.fromstring(content) if rel.get("TargetMode") == "External"}


def _restored(path):
    model = export_model(path)
    assert validate_model(model) == []
    target = path.with_name("restored" + path.suffix)
    import_model(model, target)
    assert diff_models(model, export_model(target), ignore_cached=True) == []
    return model, target


def _external(parts, *links):
    for number, xml in enumerate(links, start=1):
        part = f"xl/externalLinks/externalLink{number}.xml"
        parts[part] = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n{xml}'.encode()
        _relationship(parts, "xl/_rels/workbook.xml.rels", f"rIdLink{number}", "externalLink", f"/{part}")
        _replace(parts, "[Content_Types].xml", "</Types>", (
            f'<Override PartName="/{part}" ContentType="application/vnd.openxmlformats-officedocument.'
            'spreadsheetml.externalLink+xml"/></Types>'))
    references = "".join(f'<externalReference xmlns:r="{REL}" r:id="rIdLink{n}"/>' for n in range(1, len(links) + 1))
    _replace(parts, "xl/workbook.xml", "</sheets>", f"</sheets><externalReferences>{references}</externalReferences>")


DDE = (f'<externalLink xmlns="{MAIN}"><ddeLink ddeService="Quotes" ddeTopic="Rates"><ddeItems><ddeItem name="EUR" '
       'advise="1"/></ddeItems></ddeLink></externalLink>')


def test_the_address_of_a_link_with_two(tmp_path):
    """Excel 365 keeps another address of a linked workbook; the first one in
    the file was taken, and the restored formulas read another file."""
    xml = (f'<externalLink xmlns="{MAIN}" xmlns:x="http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021" '
           f'xmlns:r="{REL}"><externalBook r:id="rId1"><x:alternateUrls><x:absoluteUrl r:id="rId2"/></x:alternateUrls>'
           '<sheetNames><sheetName val="Data"/></sheetNames></externalBook></externalLink>')
    rels = "xl/externalLinks/_rels/externalLink1.xml.rels"

    def change(parts):
        _external(parts, xml)
        _relationship(parts, rels, "rId2", "externalLinkPath", "file:///C:/src/Prices.xlsx", external=True)
        _relationship(parts, rels, "rId1", "externalLinkPath", "Prices.xlsx", external=True)
    path = _book(tmp_path / "book.xlsx", change)
    model, restored = _restored(path)
    link, = model["workbook"]["externalLinks"]
    assert link["target"] == "Prices.xlsx" and link["xml"] == xml
    assert link["rels"] == {"rId2": {"type": f"{REL}/externalLinkPath", "target": "file:///C:/src/Prices.xlsx",
                                     "external": True}}
    assert _links(restored) == _links(path)
    assert _parts(restored)["xl/externalLinks/externalLink1.xml"].decode().endswith(xml)


def test_dde_and_ole_links(tmp_path):
    """A DDE link has no relationships: the workbook could not be read."""
    ole = (f'<externalLink xmlns="{MAIN}"><oleLink xmlns:r="{REL}" r:id="rId1" progId="Word.Document.12"><oleItems>'
           '<oleItem name="part"/></oleItems></oleLink></externalLink>')

    def change(parts):
        _external(parts, DDE, ole)
        _relationship(parts, "xl/externalLinks/_rels/externalLink2.xml.rels", "rId1", "oleObject", "file:///C:/a.docx",
                      external=True)
    path = _book(tmp_path / "book.xlsx", change)
    model, restored = _restored(path)
    assert [link["xml"] for link in model["workbook"]["externalLinks"]] == [DDE, ole]
    assert _links(restored) == _links(path)
    assert "xl/externalLinks/_rels/externalLink1.xml.rels" not in _parts(restored)
    text = render_text(model)
    assert "external link [1] -> DDE Quotes|Rates" in text and "external link [2] -> file:///C:/a.docx" in text


@pytest.mark.parametrize("xml, message", [
    ("<externalLink", "external link [1]: not valid XML"),
    ("<other/>", "external link [1]: <externalLink> expected, not <other>"),
])
def test_damaged_link_says_where(tmp_path, xml, message):
    model = export_model(_book(tmp_path / "book.xlsx", lambda parts: _external(parts, DDE)))
    model["workbook"]["externalLinks"][0]["xml"] = xml
    with pytest.raises(ValueError, match=re.escape(message)):
        import_model(model, tmp_path / "restored.xlsx")


def test_theme_with_a_picture_and_another_name(tmp_path):
    """The pictures a theme fills shapes with were lost, and the theme still
    referred to them; a theme named theme.xml (ClosedXML) was lost."""
    picture = (EXAMPLES_DIR / "04-images-charts" / "data" / "media").glob("*.png")
    picture = sorted(picture)[0].read_bytes()

    def change(parts):
        theme = parts.pop("xl/theme/theme1.xml").decode()
        parts["xl/theme/theme.xml"] = theme.replace("</a:bgFillStyleLst>", (
            f'<a:blipFill><a:blip xmlns:r="{REL}" r:embed="rId7"/><a:stretch/></a:blipFill></a:bgFillStyleLst>')).encode()
        _replace(parts, "xl/_rels/workbook.xml.rels", "theme/theme1.xml", "theme/theme.xml")
        _replace(parts, "[Content_Types].xml", "theme/theme1.xml", "theme/theme.xml")
        _replace(parts, "[Content_Types].xml", "<Override ", '<Default Extension="png" ContentType="image/png"/><Override ')
        _relationship(parts, "xl/theme/_rels/theme.xml.rels", "rId7", "image", "../media/image9.png")
        parts["xl/media/image9.png"] = picture
    path = _book(tmp_path / "book.xlsx", change)
    model, restored = _restored(path)
    (rel_id, link), = model["workbook"]["themeRels"].items()
    assert rel_id == "rId7" and model["media"][link["file"]] == picture
    parts = _parts(restored)
    assert parts["xl/theme/theme1.xml"] == _parts(path)["xl/theme/theme.xml"]
    target = re.search(r'Id="rId7"[^>]*Target="\.\./([^"]+)"', parts["xl/theme/_rels/theme1.xml.rels"].decode()).group(1)
    assert parts[f"xl/{target}"] == picture
    model["media"].clear()
    assert validate_model(model) == [f"picture of the theme not found: data/media/{link['file']}"]


def test_signature_of_the_macros(tmp_path):
    """The signature was written without the relationship that makes it one."""
    kind = "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature"
    rels = "xl/_rels/vbaProject.bin.rels"

    def change(parts):
        parts["xl/vbaProject.bin"], parts["xl/vbaProjectSignature.bin"] = b"project", b"signature"
        _relationship(parts, "xl/_rels/workbook.xml.rels", "rIdVba",
                      "http://schemas.microsoft.com/office/2006/relationships/vbaProject", "vbaProject.bin")
        _relationship(parts, rels, "rId1", kind, "vbaProjectSignature.bin")
        _replace(parts, "[Content_Types].xml", "</Types>", (
            '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>'
            '<Override PartName="/xl/vbaProjectSignature.bin" ContentType="application/vnd.ms-office.'
            'vbaProjectSignature"/></Types>'))
        _replace(parts, "[Content_Types].xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                 "application/vnd.ms-excel.sheet.macroEnabled.main+xml")
    path = _book(tmp_path / "book.xlsm", change)
    _, restored = _restored(path)
    parts = _parts(restored)
    assert parts["xl/vbaProjectSignature.bin"] == b"signature" and parts[rels] == _parts(path)[rels]
    types = parts["[Content_Types].xml"].decode()
    assert types.count('PartName="/xl/vbaProjectSignature.bin" ContentType="application/vnd.ms-office.'
                       'vbaProjectSignature"') == 1


def test_relationships_in_another_letter_case(tmp_path):
    """_rels/sheet1.xml.rels of Sheet1.xml: Excel finds it, and the charts were lost."""
    path = tmp_path / "charts.xlsx"
    parts = _parts(EXAMPLES_DIR / "04-images-charts.xlsx")
    parts["xl/worksheets/Sheet1.xml"] = parts.pop("xl/worksheets/sheet1.xml")
    for name in ("[Content_Types].xml", "xl/_rels/workbook.xml.rels"):
        _replace(parts, name, "worksheets/sheet1.xml", "worksheets/Sheet1.xml")
    _write(path, parts)
    original = export_model(EXAMPLES_DIR / "04-images-charts.xlsx")
    assert diff_models(original, export_model(path)) == []


def test_views_in_other_windows(tmp_path):
    """View > New Window: the zoom, panes and selection of the second window were lost."""
    view = ('<sheetView showGridLines="0" zoomScale="150" workbookViewId="1"><pane xSplit="1" ySplit="2" topLeftCell="D9" '
            'activePane="bottomRight" state="frozen"/><selection pane="topRight" activeCell="B1" sqref="B1"/><selection '
            'pane="bottomLeft" activeCell="A3" sqref="A3"/><selection pane="bottomRight" activeCell="E9" sqref="E9:F10"/>'
            "</sheetView>")

    def change(parts):
        _replace(parts, "xl/worksheets/sheet1.xml", "</sheetViews>", view + "</sheetViews>")
        _replace(parts, "xl/workbook.xml", "</bookViews>", '<workbookView xWindow="9"/></bookViews>')
    model, restored = _restored(_book(tmp_path / "book.xlsx", change))
    other, = model["sheets"][0]["otherViews"]
    assert other["freezePanes"] == "B3" and other["workbookViewId"] == 1
    xml = _parts(restored)["xl/worksheets/sheet1.xml"].decode().replace(" />", "/>")
    assert xml.count("<sheetView ") == 2
    found = ElementTree.fromstring(re.search(r'<sheetView [^>]*workbookViewId="1".*?</sheetView>', xml).group(0))
    expected = ElementTree.fromstring(view)
    assert [(e.tag, e.attrib) for e in found.iter()] == [(e.tag, e.attrib) for e in expected.iter()]


def test_comments_without_an_author_and_with_properties(tmp_path):
    """An author without a name became "None"; <commentPr> made the workbook unreadable."""
    from openpyxl.comments import Comment

    path = tmp_path / "book.xlsx"
    wb = Workbook()
    wb.active["A1"].comment = Comment("text", "somebody")
    wb.save(path)
    parts = _parts(path)
    _replace(parts, "xl/comments/comment1.xml", "<author>somebody</author>", "<author/>")
    _replace(parts, "xl/comments/comment1.xml", "</comment>", (
        '<commentPr autoFill="0" print="0"><anchor moveWithCells="1"/></commentPr></comment>'))
    _write(path, parts)
    model, _ = _restored(path)
    comment = model["sheets"][0]["cells"]["A1"]["comment"]
    assert (comment["text"], comment["author"]) == ("text", "")


def test_gradient_with_a_sharp_edge(tmp_path):
    """Two stops at one position made the workbook unreadable."""
    stops = "".join(f'<stop position="{at}"><color rgb="FF{color}"/></stop>' for at, color in (
        ("0", "FF0000"), ("0.5", "FF0000"), ("0.5", "0000FF"), ("1", "0000FF")))

    def change(parts):
        xml = parts["xl/styles.xml"].decode()
        xml = re.sub(r"<fills.*?</fills>", '<fills count="3"><fill><patternFill/></fill><fill><patternFill '
                     f'patternType="gray125"/></fill><fill><gradientFill degree="90">{stops}</gradientFill></fill></fills>',
                     xml, flags=re.S)
        xml = re.sub(r"<cellXfs.*?</cellXfs>", '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" '
                     'xfId="0"/><xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0"/></cellXfs>', xml, flags=re.S)
        parts["xl/styles.xml"] = xml.encode()
        _replace(parts, "xl/worksheets/sheet1.xml", '<c r="A1"', '<c r="A1" s="1"')
    _, restored = _restored(_book(tmp_path / "book.xlsx", change))
    assert re.findall(r'<stop position="([\d.]+)"', _parts(restored)["xl/styles.xml"].decode()) == ["0", "0.5", "0.5", "1"]


def test_custom_properties_of_other_types(tmp_path):
    """Types other programs write were dropped, and a property linked to a
    name of the workbook lost its text."""
    from openpyxl.packaging.custom import IntProperty, StringProperty

    path = tmp_path / "book.xlsx"
    wb = Workbook()
    wb.active["A1"] = 1
    for name in ("big", "text", "linked", "list <&>"):
        wb.custom_doc_props.append(StringProperty(name=name, value=name[0]))
    wb.custom_doc_props.append(IntProperty(name="last", value=7))
    wb.save(path)
    parts = _parts(path)
    _replace(parts, "docProps/custom.xml", "<vt:lpwstr>b</vt:lpwstr>", "<vt:i8>5000000000</vt:i8>")
    _replace(parts, "docProps/custom.xml", 'name="linked"', 'name="linked" linkTarget="Total"')
    vector = '<vt:vector size="1" baseType="i4"><vt:i4>3</vt:i4></vt:vector>'
    xml = parts["docProps/custom.xml"].decode()
    head, _, tail = xml.rpartition("<vt:lpwstr>l</vt:lpwstr>")
    parts["docProps/custom.xml"] = (head + vector + tail).encode()
    _write(path, parts)

    model, restored = _restored(path)
    assert [p["name"] for p in model["workbook"]["customProperties"]] == ["big", "text", "linked", "list <&>", "last"]
    assert model["manifest"]["warnings"] == []
    assert not any("xml" in p for p in model["workbook"]["customProperties"] if p["name"] in ("text", "last"))

    def values(content):
        return [(p.get("name"), p.get("linkTarget"), [(e.tag, e.attrib, e.text) for e in p.iter()][1:])
                for p in ElementTree.fromstring(content)]
    assert values(_parts(restored)["docProps/custom.xml"]) == values(parts["docProps/custom.xml"])


def test_two_parts_that_differ_in_letter_case(tmp_path):
    """Of sheet1.xml and Sheet1.xml the one the relationships name is read."""
    def change(parts):
        parts["xl/worksheets/Sheet1.xml"] = parts["xl/worksheets/sheet1.xml"].replace(b"<v>5</v>", b"<v>6</v>")
    for order in (1, -1):
        path = _book(tmp_path / "book.xlsx", change)
        _write(path, dict(list(_parts(path).items())[::order]))
        assert export_model(path)["sheets"][0]["cells"] == {"A1": {"v": 5, "t": "n"}}
