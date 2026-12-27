"""Files with one element or attribute of the format each, built from the
schema (tests/spreadsheetml.json), and whether it is still there afterwards.

openpyxl's model lacks much of what Excel writes, so workbooks made with
openpyxl cannot show what xlsx2txt loses of it. These start from a small
workbook that has one part of each kind (``base()``) and enough formats,
styles and sheets for the numbers the samples refer to.
"""

import copy
import functools
import json
import re
import zipfile
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_TABLE = json.loads((Path(__file__).parent / "spreadsheetml.json").read_text(encoding="utf-8"))
TYPES = _TABLE["types"]

# Which part of the base workbook has which root.
PARTS = {
    "worksheet": "xl/worksheets/sheet1.xml", "workbook": "xl/workbook.xml", "styleSheet": "xl/styles.xml",
    "table": "xl/tables/table1.xml", "chartsheet": "xl/chartsheets/sheet1.xml", "comments": "xl/comments/comment1.xml",
    "externalLink": "xl/externalLinks/externalLink1.xml", "pivotTableDefinition": "xl/pivotTables/pivotTable1.xml",
    "pivotCacheDefinition": "xl/pivotCache/pivotCacheDefinition1.xml",
    "pivotCacheRecords": "xl/pivotCache/pivotCacheRecords1.xml",
}


@dataclass(frozen=True)
class Case:
    """An element (``path``: ``((name, type), ...)`` from the root) with an
    attribute, or ``copies`` of the element."""
    path: tuple
    attribute: str | None = None
    value: str | None = None
    copies: int = 1

    def __str__(self):
        text = "/".join(name for name, _ in self.path)
        if self.attribute:
            text += f"@{self.attribute}={self.value}"
        return text + (f" x{self.copies}" if self.copies > 1 else "")


# ---------------------------------------------------------------------------
# What is not kept, and why that is right
# ---------------------------------------------------------------------------

# Elements that refer to parts the base workbook does not have, or that make
# another workbook of it.
_LINKS = (r"(worksheet|chartsheet)/(drawing|legacyDrawing|legacyDrawingHF|drawingHF|picture|oleObjects|controls|tableParts"
          r"|customProperties|webPublishItems|smartTags)\b", r"workbook/(externalReferences|pivotCaches|sheets|smartTag)",
          r"workbook/webPublishObjects", r"pivotTableDefinition@cacheId")
NOT_KEPT = {
    r".*@(count|uniqueCount)=.*": "counted when written",
    r".*/(color|fgColor|bgColor|tabColor)@auto=0|.*/(u|scheme)@val=none|.*@patternType=none": "the same as without it",
    r"(worksheet|chartsheet)/(sheetProtection|printOptions|pageSetup|headerFooter|rowBreaks|colBreaks)|workbook/"
    r"(workbookProtection|bookViews|calcPr)|styleSheet/.*/(start|end|vertical|horizontal|alignment|protection|fill|scheme)"
    r"|comments/commentList": "an element that says nothing",
    r"worksheet/printOptions@gridLinesSet=0": "counts with gridLines only",
    r"worksheet/hyperlinks/hyperlink@ref=.*": "a link over several cells is written for each",
    r"worksheet/cols/col@style=.*": "renumbered when written",
    r"worksheet/sheetData/row(/c)?( x3)?|worksheet/sheetData/row@s=.*": "empty; their formats have tests of their own",
    r"comments/authors/author x3": "authors of no comment",
    r"styleSheet/cellStyleXfs/xf@(quotePrefix|pivotButton)=1": "of a cell, not of a style",
    r"styleSheet/.*/alignment@(wrapText|justifyLastLine|shrinkToFit)=0|styleSheet/.*/protection@(locked=1|hidden=0)|"
    r"styleSheet/.*/border@diagonal(Up|Down)=0|styleSheet/cellStyles/cellStyle@customBuiltin=0": "the default",
    r"styleSheet/cellXfs/xf@apply\w+=0": "the format is written as the cell has it",
    r"styleSheet/(numFmts/numFmt|(fills|borders|cellStyleXfs|cellXfs|cellStyles)/\w+) x3": "formats nothing uses, "
                                                                                       "styles of one name",
    r"workbook/fileVersion.*|workbook/calcPr@calcId=.*": "of the program that wrote the file; Excel writes its own",
    r"workbook@conformance.*": "a Strict workbook is restored as a transitional one",
    r"worksheet/dimension.*": "worked out from the cells",
    r"worksheet/(row|col)Breaks@manualBreakCount.*": "counted when written",
    r"worksheet/sheetViews/sheetView/pivotSelection.*": "which pivot field was selected",
    r"worksheet/sheetData/row@(spans|r|customFormat|customHeight)=.*": "an optimization; follows from the row",
    r"worksheet/sheetData/row/c@(r|s|t|cm|vm)=.*": "the place and kind of the cell; metadata that is not there",
    r"worksheet/sheetData/row/c/(f|is|v)\b.*": "formulas and texts have tests of their own; calculation flags are Excel's",
    r"comments/commentList/comment/text\b.*": "the text has tests of its own",
    r"comments/commentList/comment@(ref|authorId|guid|shapeId)=.*": "numbered when written",
    r"comments/commentList/comment/commentPr.*": "repeats the box of the comment (VML), which is kept",
    r"styleSheet/(fonts|dxfs/dxf|comments).*/(b|i|strike|outline|shadow|condense|extend)@val=0": "the same as no element",
    r"styleSheet/cell(Style)?Xfs/xf@(xfId|numFmtId|fontId|fillId|borderId)=.*": "renumbered when written",
    r"styleSheet/cell(Style)?Xfs/xf@apply\w+=1": "written where a part differs from the style's",
    r"styleSheet/cellStyles/cellStyle@xfId=.*|styleSheet/numFmts/numFmt@numFmtId=.*": "renumbered when written",
    r".*@(dxfId|\w+DxfId)=.*": "renumbered when written (test_formats_and_edits, test_pivots)",
}


@functools.lru_cache(maxsize=None)
def reason(case_text: str) -> str | None:
    """Why it is right that a round trip does not keep it, or None."""
    return next((why for pattern, why in NOT_KEPT.items() if re.fullmatch(pattern, case_text)), None)


# ---------------------------------------------------------------------------
# The cases
# ---------------------------------------------------------------------------

def _paths(name, kind, seen=()):
    yield ((name, kind),)
    if kind.startswith("=") or kind in seen or len(seen) > 6:
        return
    for child, child_kind, _, _ in TYPES[kind].get("children", []):
        for path in _paths(child, child_kind, seen + (kind,)):
            yield ((name, kind),) + path


def _repeats(path) -> bool:
    return len(path) > 2 and any(name == path[-1][0] and many
                                 for name, _, _, many in TYPES[path[-2][1]]["children"])


def cases() -> list[Case]:
    """Every element, every value of its attributes that is not the default,
    and three copies of the elements that may repeat."""
    result = []
    for root, kind in _TABLE["roots"].items():
        for path in _paths(root, kind):
            text = "/".join(name for name, _ in path)
            if any(re.match(pattern, text) for pattern in _LINKS):
                continue
            if len(path) > 1:
                result.append(Case(path))
            if _repeats(path) and path[-2][1] not in ("CT_Font", "CT_RPrElt"):  # (of a font, one of each counts)
                result.append(Case(path, copies=3))
            if not path[-1][1].startswith("="):
                for name, attribute in TYPES[path[-1][1]].get("attributes", {}).items():
                    for value in attribute["values"]:
                        if _norm(value) != _norm(attribute.get("default")):
                            result.append(Case(path, name, value))
    return [case for case in result if reason(str(case)) is None
            and not any(re.match(pattern, str(case)) for pattern in _LINKS)]


def _norm(value):
    value = {"true": "1", "false": "0"}.get(value, value)
    try:
        return repr(float(value))
    except (TypeError, ValueError):
        return value


# ---------------------------------------------------------------------------
# Building a file
# ---------------------------------------------------------------------------

def _q(name):
    return f"{{{MAIN}}}{name}"


def _local(element):
    return element.tag.rsplit("}", 1)[-1]


def _build(name, kind):
    """The least the schema allows an element to be."""
    element = ElementTree.Element(_q(name))
    if kind.startswith("="):
        element.text = kind[1:]
        return element
    entry = TYPES[kind]
    for attribute, data in entry.get("attributes", {}).items():
        if data.get("required"):
            element.set(attribute, data["values"][0])
    for child, child_kind, required, _ in entry.get("children", []):
        if required:
            element.append(_build(child, child_kind))
    element.text = entry.get("text")
    return element


def _add_child(parent, kind, child) -> None:
    """Where the schema has it."""
    order = [name for name, *_ in TYPES[kind]["children"]]
    place = order.index(_local(child))
    index = next((i for i, other in enumerate(parent) if order.index(_local(other)) > place), len(parent))
    parent.insert(index, child)


# What makes an element one Excel would write: values that go together.
_CONTEXT = {
    "autoFilter": {"ref": "A1:C9"}, "col": {"min": "3", "max": "3", "width": "12"}, "row": {"r": "3"}, "c": {"r": "B3"},
    "cfRule": {"type": "expression", "priority": "9"}, "conditionalFormatting": {"sqref": "A1:A9"},
    "cfvo": {"type": "num", "val": "5"}, "brk": {"id": "3", "max": "16383", "man": "1"},
    "dataValidation": {"type": "whole", "sqref": "D1"}, "hyperlink": {"ref": "D2", "location": "Second!A1"},
    "sortState": {"ref": "A2:C9"}, "sortCondition": {"ref": "A2:A9"}, "definedName": {"name": "Foo"},
    "protectedRange": {"name": "R", "sqref": "A1:B2"}, "customFilter": {"val": "5"}, "ignoredError": {"sqref": "A1"},
    "dataRef": {"ref": "A1:B2", "sheet": "Second"}, "selection": {"activeCell": "B2", "sqref": "B2"},
    "pane": {"xSplit": "1", "ySplit": "1", "topLeftCell": "B2", "state": "frozen", "activePane": "bottomRight"},
    "scenario": {"name": "Sc"}, "inputCells": {"r": "A1", "val": "5"}, "top10": {"val": "5"},
    "dynamicFilter": {"type": "today"}, "iconFilter": {"iconSet": "3Arrows"}, "cellWatch": {"r": "A1"},
    "dateGroupItem": {"year": "2020", "dateTimeGrouping": "year"}, "stop": {"position": "0.5"},
    "tableColumn": {"name": "x"}, "comment": {"ref": "B2", "authorId": "0"}, "cellStyle": {"name": "Mine", "xfId": "1"},
    "xf": {"numFmtId": "0", "fontId": "0", "fillId": "0", "borderId": "0"}, "numFmt": {"numFmtId": "170"},
}
_SAMPLES = {"cfRule": ("formula", "A1>1"), "dataValidation": ("formula1", "1")}


def _make_sense(root, target, attribute) -> None:
    for element in root.iter():
        name = _local(element)
        for key, value in _CONTEXT.get(name, {}).items():
            if element is not target or key != attribute:
                element.set(key, value)
        children = [_local(child) for child in element]
        if name == "filter" and "fld" not in element.attrib and "val" not in element.attrib:
            element.set("val", "5")
        if name == "c" and not children:
            ElementTree.SubElement(element, _q("v")).text = "5"
        if name == "cfRule" and not (element is target and attribute == "type"):
            element.set("type", next((k for k in ("colorScale", "dataBar", "iconSet") if k in children), "expression"))
        if name in _SAMPLES and _SAMPLES[name][0] not in children and element.get("type") not in (
                "colorScale", "dataBar", "iconSet"):
            sample = ElementTree.Element(_q(_SAMPLES[name][0]))
            sample.text = _SAMPLES[name][1]
            element.insert(0, sample)
        for wanted, number in {"colorScale": (("cfvo", 2), ("color", 2)), "dataBar": (("cfvo", 2),),
                               "iconSet": (("cfvo", 3),)}.get(name, ()):
            found = [child for child in element if _local(child) == wanted]
            while found and len(found) < number:
                found.append(copy.deepcopy(found[-1]))
                element.insert(list(element).index(found[-2]) + 1, found[-1])
        if name in ("color", "fgColor", "bgColor", "tabColor"):
            if element.get("tint"):
                element.set("theme", "3")
            elif not element.attrib:
                element.set("rgb", "FF112233")


def _vary(element, number) -> None:
    """Make a copy of an element another one."""
    if (element.text or "").strip():
        element.text = f"A{number + 1}+1" if _local(element).startswith("formula") else f"{element.text}{number}"
    for key, value in element.attrib.items():
        if re.fullmatch(r"[A-Z]\d+(:[A-Z]\d+)?", value):
            element.set(key, f"{'ABCDEFG'[number + 2]}{number + 4}")
        elif key in ("name", "uniqueName") or value == "txt":
            element.set(key, f"{value}{number}")
        elif re.fullmatch(r"\d+", value) and key in ("id", "min", "max", "priority", "xWindow", "sheetId", "position",
                                                     "r", "v", "x", "fld", "field", "index", "numFmtId"):
            element.set(key, str(int(value) + number))
    if _local(element) == "stop":
        element.set("position", str(number / 2))


def build(case: Case) -> tuple[ElementTree.Element, ElementTree.Element]:
    """``(the child of the root with the case in it, the element of the case)``."""
    if len(case.path) == 1:
        root = ElementTree.Element(_q(case.path[0][0]))
        root.set(case.attribute, case.value)
        return root, root
    parent = first = _build(*case.path[1])
    for (_, kind), (name, child_kind) in zip(case.path[1:], case.path[2:]):
        found = next((child for child in parent if _local(child) == name), None)
        if found is None:
            found = _build(name, child_kind)
            _add_child(parent, kind, found)
        parent = found
    if case.attribute:
        parent.set(case.attribute, case.value)
    _make_sense(first, parent, case.attribute)
    if case.copies > 1:
        holder = next(element for element in first.iter() if parent in list(element))
        for number in range(1, case.copies):
            another = copy.deepcopy(parent)
            _vary(another, number)
            holder.insert(list(holder).index(parent) + number, another)
    return first, parent


# Of the styles, one of each list is what the first cell of the base
# workbook uses: the case takes its place.
_USED_STYLES = {"numFmts": 0, "fonts": 3, "fills": 3, "borders": 3, "cellXfs": 4, "cellStyleXfs": 1, "cellStyles": 1,
                "dxfs": 3}


def insert(root, kind, child) -> None:
    """Put the element of a case into its part."""
    name = _local(child)
    old = next((element for element in root if _local(element) == name), None)
    if name in _USED_STYLES and kind == "CT_Stylesheet":
        if len(child):
            place = _USED_STYLES[name]
            if name == "cellXfs":
                child[0].set("xfId", "1")
            old[place:place + 1] = list(child)
        return
    if old is None:
        _add_child(root, kind, child)
        return
    root.insert(list(root).index(old), child)
    root.remove(old)


def _register_namespaces():
    ElementTree.register_namespace("", MAIN)
    ElementTree.register_namespace("r", REL)


def write(case: Case, path) -> ElementTree.Element:
    """Write the base workbook with the case in it; returns its element."""
    parts = dict(base())
    root_name, kind = case.path[0]
    root = ElementTree.fromstring(parts[PARTS[root_name]])
    first, target = build(case)
    if first is target and len(case.path) == 1:
        root.set(case.attribute, case.value)
    else:
        insert(root, kind, first)
    _register_namespaces()
    parts[PARTS[root_name]] = ElementTree.tostring(root, encoding="UTF-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    return target


# ---------------------------------------------------------------------------
# Is it still there?
# ---------------------------------------------------------------------------

def _at(root, path):
    level = [root]
    for name, _ in path[1:]:
        level = [child for element in level for child in element if _local(child) == name]
    return level


def survived(case: Case, path) -> bool:
    """Whether the restored workbook has the element (as often), with the value."""
    part = PARTS[case.path[0][0]]
    with zipfile.ZipFile(path) as archive:
        if part not in archive.namelist():
            return False
        root = ElementTree.fromstring(archive.read(part))
    if case.copies > 1:
        name = case.path[-1][0]
        return any(sum(_local(child) == name for child in parent) >= case.copies for parent in _at(root, case.path[:-1]))
    found = _at(root, case.path)
    if case.attribute is None:
        return bool(found)
    return any(_norm(element.get(case.attribute)) == _norm(case.value) for element in found)


# ---------------------------------------------------------------------------
# The base workbook
# ---------------------------------------------------------------------------

_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml."
_CONTENT_TYPES = {
    "xl/workbook.xml": "sheet.main", "xl/worksheets/sheet1.xml": "worksheet", "xl/worksheets/sheet2.xml": "worksheet",
    "xl/chartsheets/sheet1.xml": "chartsheet", "xl/styles.xml": "styles", "xl/sharedStrings.xml": "sharedStrings",
    "xl/tables/table1.xml": "table", "xl/comments/comment1.xml": "comments",
    "xl/externalLinks/externalLink1.xml": "externalLink", "xl/pivotTables/pivotTable1.xml": "pivotTable",
    "xl/pivotCache/pivotCacheDefinition1.xml": "pivotCacheDefinition",
    "xl/pivotCache/pivotCacheRecords1.xml": "pivotCacheRecords",
}


def _rels(*links) -> str:
    return ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + "".join(
        f'<Relationship Id="rId{number}" Type="{REL}/{kind}" Target="{target}"{mode}/>'
        for number, (kind, target, mode) in enumerate(((*link, "")[:3] for link in links), start=1)) + "</Relationships>")


@functools.lru_cache
def base() -> dict[str, bytes]:
    """The parts of a workbook with one of each kind of part."""
    ns = f'xmlns="{MAIN}" xmlns:r="{REL}"'
    texts = ["Name", "Amount"] + [f"text {n}" for n in range(8)]
    rows = "".join(f'<row r="{row}"><c r="A{row}"{style}><v>{row}</v></c><c r="B{row}" t="s"><v>{row}</v></c></row>'
                   for row, style in ((n, ' s="4"' if n == 1 else "") for n in range(1, 10)))
    fonts = "".join(f'<font><sz val="{size}"/><name val="Calibri"/></font>' for size in (11, 12, 13, 14, 15))
    fills = '<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' + "".join(
        f'<fill><patternFill patternType="solid"><fgColor rgb="FF0000{n}0"/></patternFill></fill>' for n in range(1, 4))
    borders = "<border><left/><right/><top/><bottom/><diagonal/></border>" + "".join(
        f'<border><left style="{style}"/><right/><top/><bottom/><diagonal/></border>'
        for style in ("thin", "thick", "double", "hair"))
    xfs = "".join(f'<xf numFmtId="0" fontId="{n}" fillId="0" borderId="0" xfId="0"/>' for n in (0, 1, 2, 4))
    dxfs = "".join(f'<dxf><font><color rgb="FF00{n}000"/></font></dxf>' for n in range(1, 6))
    parts = {
        "_rels/.rels": _rels(("officeDocument", "xl/workbook.xml")),
        "xl/workbook.xml": (
            f'<workbook {ns}><bookViews><workbookView/></bookViews><sheets><sheet name="First" sheetId="1" r:id="rId1"/>'
            '<sheet name="Second" sheetId="2" r:id="rId2"/><sheet name="Third" sheetId="3" r:id="rId3"/>'
            '<sheet name="Fourth" sheetId="4" r:id="rId4"/><sheet name="Chart" sheetId="5" r:id="rId5"/></sheets>'
            '<externalReferences><externalReference r:id="rId8"/></externalReferences><definedNames><definedName '
            'name="Bar">First!$A$1</definedName></definedNames><calcPr/><pivotCaches><pivotCache cacheId="3" '
            'r:id="rId9"/></pivotCaches></workbook>'),
        "xl/_rels/workbook.xml.rels": _rels(
            *(("worksheet", f"worksheets/sheet{n}.xml") for n in range(1, 5)), ("chartsheet", "chartsheets/sheet1.xml"),
            ("styles", "styles.xml"), ("sharedStrings", "sharedStrings.xml"),
            ("externalLink", "externalLinks/externalLink1.xml"),
            ("pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml")),
        "xl/worksheets/sheet1.xml": (
            f'<worksheet {ns}><sheetData>{rows}</sheetData><conditionalFormatting sqref="C1:C9"><cfRule type="expression" '
            'dxfId="3" priority="8"><formula>C1&gt;1</formula></cfRule></conditionalFormatting>'
            '<legacyDrawing r:id="rId2"/></worksheet>'),
        "xl/worksheets/_rels/sheet1.xml.rels": _rels(("comments", "../comments/comment1.xml"),
                                                     ("vmlDrawing", "../drawings/vmlDrawing1.vml")),
        "xl/worksheets/sheet2.xml": (
            f'<worksheet {ns}><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>'
            '<row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>2</v></c></row></sheetData><tableParts count="1"><tablePart '
            'r:id="rId1"/></tableParts></worksheet>'),
        "xl/worksheets/_rels/sheet2.xml.rels": _rels(("table", "../tables/table1.xml")),
        "xl/worksheets/sheet3.xml": f"<worksheet {ns}><sheetData/></worksheet>",
        "xl/worksheets/_rels/sheet3.xml.rels": _rels(("pivotTable", "../pivotTables/pivotTable1.xml")),
        "xl/worksheets/sheet4.xml": f"<worksheet {ns}><sheetData/></worksheet>",
        "xl/chartsheets/sheet1.xml": f'<chartsheet {ns}><sheetViews><sheetView workbookViewId="0"/></sheetViews></chartsheet>',
        "xl/styles.xml": (
            f'<styleSheet {ns}><numFmts count="1"><numFmt numFmtId="170" formatCode="0.000"/></numFmts><fonts>{fonts}'
            f"</fonts><fills>{fills}</fills><borders>{borders}</borders><cellStyleXfs><xf numFmtId=\"0\" fontId=\"0\" "
            'fillId="0" borderId="0"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0"/></cellStyleXfs><cellXfs>'
            f'{xfs}<xf numFmtId="170" fontId="3" fillId="3" borderId="3" xfId="1"/></cellXfs><cellStyles><cellStyle '
            'name="Normal" xfId="0" builtinId="0"/><cellStyle name="Mine" xfId="1"/></cellStyles>'
            f"<dxfs>{dxfs}</dxfs></styleSheet>"),
        "xl/sharedStrings.xml": f"<sst {ns}>" + "".join(f"<si><t>{text}</t></si>" for text in texts) + "</sst>",
        "xl/tables/table1.xml": (
            f'<table {ns} id="1" name="Sales" displayName="Sales" ref="A1:B2"><autoFilter ref="A1:B2"/><tableColumns '
            'count="2"><tableColumn id="1" name="Name"/><tableColumn id="2" name="Amount"/></tableColumns></table>'),
        "xl/comments/comment1.xml": (
            f'<comments {ns}><authors><author>me</author></authors><commentList><comment ref="B2" authorId="0"><text>'
            "<t>note</t></text></comment></commentList></comments>"),
        "xl/drawings/vmlDrawing1.vml": (
            '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
            'xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="_x0000_s1025" type="#_x0000_t202" '
            'style="visibility:hidden"><x:ClientData ObjectType="Note"><x:Row>1</x:Row><x:Column>1</x:Column>'
            "</x:ClientData></v:shape></xml>"),
        "xl/externalLinks/externalLink1.xml": (
            f'<externalLink {ns}><externalBook r:id="rId1"><sheetNames><sheetName val="Data"/></sheetNames></externalBook>'
            "</externalLink>"),
        "xl/externalLinks/_rels/externalLink1.xml.rels": _rels(
            ("externalLinkPath", "other.xlsx", ' TargetMode="External"')),
        "xl/pivotTables/pivotTable1.xml": (
            f'<pivotTableDefinition {ns} name="Totals" cacheId="3" dataCaption="Values"><location ref="D1:E4" '
            'firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="1"><pivotField axis="axisRow"/>'
            "</pivotFields></pivotTableDefinition>"),
        "xl/pivotTables/_rels/pivotTable1.xml.rels": _rels(
            ("pivotCacheDefinition", "../pivotCache/pivotCacheDefinition1.xml")),
        "xl/pivotCache/pivotCacheDefinition1.xml": (
            f'<pivotCacheDefinition {ns} r:id="rId1"><cacheSource type="worksheet"><worksheetSource ref="A1:B2" '
            'sheet="Second"/></cacheSource><cacheFields count="1"><cacheField name="Name"><sharedItems/></cacheField>'
            "</cacheFields></pivotCacheDefinition>"),
        "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels": _rels(("pivotCacheRecords", "pivotCacheRecords1.xml")),
        "xl/pivotCache/pivotCacheRecords1.xml": f'<pivotCacheRecords {ns}><r><n v="1"/></r></pivotCacheRecords>',
    }
    types = dict(_CONTENT_TYPES, **{f"xl/worksheets/sheet{n}.xml": "worksheet" for n in (3, 4)})
    parts["[Content_Types].xml"] = (
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" '
        'ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="vml" '
        'ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Default Extension="xml" '
        'ContentType="application/xml"/>' + "".join(
            f'<Override PartName="/{name}" ContentType="{_TYPE}{kind}+xml"/>' for name, kind in types.items()) + "</Types>")
    return {name: content.encode("utf-8") for name, content in parts.items()}
