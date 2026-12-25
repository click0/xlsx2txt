"""Pivot tables: definitions and caches survive export/import."""

import importlib.util
from pathlib import Path

import pytest
from openpyxl import load_workbook

from xlsx2txt import diff_models, export_model, export_xlsx, import_dir
from xlsx2txt.compare import validate_model
from xlsx2txt.converter import roundtrip_diff
from xlsx2txt.text import render_text

EXAMPLES_DIR = Path(__file__).resolve().parent.parent / "examples"


def _generator():
    spec = importlib.util.spec_from_file_location("examples_generate", EXAMPLES_DIR / "generate.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


@pytest.fixture
def pivot_xlsx(tmp_path):
    """One pivot table (the example without its second sheet)."""
    wb, _ = _generator().pivot_table()
    del wb["Summary"]
    del wb["Last year"]
    path = tmp_path / "pivot.xlsx"
    wb.save(path)
    return path


@pytest.fixture
def two_pivots_xlsx(tmp_path):
    """Two pivot tables on different sheets sharing one cache."""
    wb, _ = _generator().pivot_table()
    del wb["Last year"]
    path = tmp_path / "two.xlsx"
    wb.save(path)
    return path


def test_pivot_exported(pivot_xlsx):
    model = export_model(pivot_xlsx)
    entry, = model["sheets"][0]["pivotTables"]
    assert "pivotCacheId=" in entry.pop("cacheExtLst")  # what slicers refer to
    assert entry == {"table": "pivotTable1.xml", "cache": "pivotCache1"}
    assert "pivotCaches" not in model["workbook"]
    assert sorted(model["pivots"]) == ["pivotCache1.xml", "pivotCache1_records.xml", "pivotTable1.xml"]
    assert 'name="Totals"' in model["pivots"]["pivotTable1.xml"]
    assert '<worksheetSource ref="A1:B5" sheet="Data"' in model["pivots"]["pivotCache1.xml"]
    assert model["pivots"]["pivotTable1.xml"].count("\n") > 10  # indented, one element per line
    assert model["manifest"]["warnings"] == []


def test_pivot_roundtrip(pivot_xlsx, tmp_path):
    out_dir = tmp_path / "out"
    model = export_xlsx(pivot_xlsx, out_dir)
    assert (out_dir / "data" / "pivots" / "pivotTable1.xml").is_file()
    assert roundtrip_diff(model) == []

    restored = tmp_path / "restored.xlsx"
    import_dir(out_dir, restored)
    pivot = load_workbook(restored)["Data"]._pivots[0]
    assert pivot.name == "Totals"
    assert pivot.location.ref == "D1:E4"
    assert len(pivot.cache.records.r) == 4
    assert diff_models(model, export_model(restored), ignore_cached=True) == []


def test_cache_without_records_id(pivot_xlsx):
    """The id of a cache's records is left out (openpyxl sets it on import);
    an export made with it still matches."""
    model = export_model(pivot_xlsx)
    cache = model["pivots"]["pivotCache1.xml"]
    assert "r:id=" not in cache.split(">", 1)[0]
    rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    model["pivots"]["pivotCache1.xml"] = cache.replace(
        "<pivotCacheDefinition ", f'<pivotCacheDefinition xmlns:r="{rels}" ', 1).replace(">", ' r:id="rId1">', 1)
    assert roundtrip_diff(model) == []
    changed = dict(model, pivots=dict(model["pivots"]))
    changed["pivots"]["pivotCache1.xml"] = cache.replace('recordCount="4"', 'recordCount="5"')
    assert diff_models(model, changed) == ["pivots/pivotCache1.xml: changed"]


def test_shared_cache_stored_once(two_pivots_xlsx, tmp_path):
    model = export_model(two_pivots_xlsx)
    assert [s["pivotTables"][0]["cache"] for s in model["sheets"]] == ["pivotCache1", "pivotCache1"]
    assert sorted(model["pivots"]) == [
        "pivotCache1.xml", "pivotCache1_records.xml", "pivotTable1.xml", "pivotTable2.xml",
    ]
    assert roundtrip_diff(model) == []

    restored = tmp_path / "restored.xlsx"
    export_xlsx(two_pivots_xlsx, tmp_path / "out")
    import_dir(tmp_path / "out", restored)
    wb = load_workbook(restored)
    assert [ws._pivots[0].name for ws in wb.worksheets] == ["Totals", "Counts"]
    again = export_model(restored)
    assert sorted(again["pivots"]) == sorted(model["pivots"])  # still one shared cache


def test_each_cache_keeps_its_records(tmp_path):
    """openpyxl links every cache to the first records part; import fixes it."""
    import re
    import zipfile

    source = EXAMPLES_DIR / "07-pivot-table.xlsx"
    model = export_model(source)
    assert sorted(n for n in model["pivots"] if n.endswith("_records.xml")) == [
        "pivotCache1_records.xml", "pivotCache2_records.xml"]
    restored = tmp_path / "restored.xlsx"
    from xlsx2txt.importer import import_model
    import_model(model, restored)
    with zipfile.ZipFile(restored) as archive:
        for name in archive.namelist():
            found = re.fullmatch(r"xl/pivotCache/_rels/pivotCacheDefinition(\d+)\.xml\.rels", name)
            if found:
                assert f"pivotCacheRecords{found.group(1)}.xml" in archive.read(name).decode()
    wb = load_workbook(restored)
    assert [v for r in wb["Last year"]._pivots[0].cache.records.r for v in [r._fields[1].v]] == [10, 20, 30, 40]
    assert diff_models(model, export_model(restored), ignore_cached=True) == []


def test_missing_pivot_file_is_invalid(pivot_xlsx):
    model = export_model(pivot_xlsx)
    del model["pivots"]["pivotCache1.xml"]
    assert any("pivot file not found: data/pivots/pivotCache1.xml" in e for e in validate_model(model))


def test_changed_pivot_in_diff_and_text(pivot_xlsx):
    a = export_model(pivot_xlsx)
    b = export_model(pivot_xlsx)
    b["pivots"]["pivotTable1.xml"] = b["pivots"]["pivotTable1.xml"].replace('name="Totals"', 'name="Sums"')
    assert "pivots/pivotTable1.xml: changed" in diff_models(a, b)
    assert "pivot table Totals at D1:E4" in render_text(a)


def test_slicer_roundtrip(tmp_path):
    import re
    import zipfile

    from xlsx2txt.importer import import_model

    source = EXAMPLES_DIR / "07-pivot-table.xlsx"
    model = export_model(source)
    assert model["manifest"]["warnings"] == []
    sheet_ext = next(e for e in model["sheets"][0]["extensions"] if e.get("parts"))
    workbook_ext = next(e for e in model["workbook"]["extensions"] if e.get("parts"))
    assert "x14:slicerList" in sheet_ext["xml"] and "x14:slicerCaches" in workbook_ext["xml"]
    assert len(model["extensionParts"]) == 2
    assert "pivotCacheId" in model["sheets"][0]["pivotTables"][0]["cacheExtLst"]
    assert any("2010/slicer" in shape["xml"] for shape in model["sheets"][0]["shapes"])

    restored = tmp_path / "restored.xlsx"
    import_model(model, restored)
    with zipfile.ZipFile(restored) as archive:
        names = archive.namelist()
        workbook_rels = archive.read("xl/_rels/workbook.xml.rels").decode()
        workbook = archive.read("xl/workbook.xml").decode()
        caches = [n for n in names if re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", n)]
        cache_xml = "".join(archive.read(n).decode() for n in caches)
    assert {"xl/slicers/slicer1.xml", "xl/slicerCaches/slicerCache1.xml"} <= set(names)
    rel_id = re.search(r'<x14:slicerCache r:id="([^"]+)"', workbook).group(1)
    assert re.search(rf'Id="{rel_id}"[^>]*slicerCache"', workbook_rels) or \
        re.search(rf'slicerCache"[^>]*Id="{rel_id}"', workbook_rels)
    assert len(caches) == 2 and cache_xml.count('pivotCacheId="1"') == 1  # one shared cache, no copy
    assert diff_models(model, export_model(restored)) == []


def test_sheet_ids_are_kept(tmp_path):
    import re
    import zipfile

    from openpyxl import Workbook

    from xlsx2txt.importer import import_model

    source = tmp_path / "ids.xlsx"
    wb = Workbook()
    wb.create_sheet("Second")
    wb.save(source)
    with zipfile.ZipFile(source) as archive:
        parts = {n: archive.read(n) for n in archive.namelist()}
    parts["xl/workbook.xml"] = parts["xl/workbook.xml"].replace(b'sheetId="1"', b'sheetId="4"').replace(
        b'sheetId="2"', b'sheetId="7"')
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    model = export_model(source)
    assert model["workbook"]["sheetIds"] == {"Sheet": 4, "Second": 7}
    restored = tmp_path / "restored.xlsx"
    import_model(model, restored)
    with zipfile.ZipFile(restored) as archive:
        assert re.findall(r'sheetId="(\d+)"', archive.read("xl/workbook.xml").decode()) == ["4", "7"]


def test_pivot_table_formats_follow_their_differential_formats(tmp_path):
    """A pivot table's formats (<format dxfId>) point at differential formats
    by number, and the numbers change on import: the green grand total of
    example 07 must stay green, not take the bold of a conditional format."""
    import re
    import zipfile

    from xlsx2txt import export_model
    from xlsx2txt.importer import import_model

    source = EXAMPLES_DIR / "07-pivot-table.xlsx"

    def grand_total_format(path):
        with zipfile.ZipFile(path) as archive:
            styles = archive.read("xl/styles.xml").decode()
            pivot = archive.read("xl/pivotTables/pivotTable1.xml").decode()
        dxfs = re.findall(r"<dxf>.*?</dxf>", re.search(r"<dxfs.*?</dxfs>", styles, re.S).group(0), re.S)
        return dxfs[int(re.search(r'<format [^>]*dxfId="(\d+)"', pivot).group(1))]

    assert "FFC6EFCE" in grand_total_format(source)
    model = export_model(source)
    assert any(d.get("fill", {}).get("bgColor") == "FFC6EFCE" for d in model["sheets"][0]["dxfs"].values())
    import_model(model, tmp_path / "again.xlsx")
    assert "FFC6EFCE" in grand_total_format(tmp_path / "again.xlsx")


# ---------------------------------------------------------------------------
# What openpyxl's model of pivot tables loses or cannot read
# ---------------------------------------------------------------------------

def _edit(path, changes, added=None):
    import zipfile

    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    for name, change in changes.items():
        before = parts[name].decode()
        after = change(before)
        assert after != before, name
        parts[name] = after.encode()
    parts.update(added or {})
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def _part(path, name):
    import zipfile

    with zipfile.ZipFile(path) as archive:
        return archive.read(name).decode()


def _restore(path):
    from xlsx2txt.importer import import_model

    model = export_model(path)
    assert roundtrip_diff(model) == []
    target = path.with_name("restored.xlsx")
    import_model(model, target)
    return model, target


TABLE, CACHE = "xl/pivotTables/pivotTable1.xml", "xl/pivotCache/pivotCacheDefinition1.xml"


def test_conditional_formats_and_all_filters_are_kept(pivot_xlsx):
    """openpyxl wrote no conditional formats, and the last of the filters."""
    import re

    filters = "".join(
        f'<filter fld="{field}" type="captionBeginsWith" evalOrder="-1" id="{field + 1}" stringValue1="F"><autoFilter '
        f'ref="A1"><filterColumn colId="0"><customFilters><customFilter val="F*"/></customFilters></filterColumn>'
        "</autoFilter></filter>" for field in (0, 1))
    _edit(pivot_xlsx, {TABLE: lambda xml: xml.replace("</pivotTableDefinition>",
                                                      f'<filters count="2">{filters}</filters></pivotTableDefinition>')})
    _, restored = _restore(pivot_xlsx)
    xml = _part(restored, TABLE)
    assert re.findall(r'<filter fld="(\d)"', xml) == ["0", "1"]
    assert re.search(r'<conditionalFormat priority="2"><pivotAreas count="1"><pivotArea [^>]*><references count="2">', xml)
    assert '<conditionalFormatting sqref="E2:E3" pivot="1">' in _part(restored, "xl/worksheets/sheet1.xml")


EXTERNAL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath"


def test_source_in_another_workbook(pivot_xlsx, tmp_path):
    """The data of a cache can be in another file: a relationship of the
    cache, which openpyxl dropped with its id."""
    rels = "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels"
    link = f'<Relationship Id="rId1" Type="{EXTERNAL}" Target="sales.xlsx" TargetMode="External"/>'
    _edit(pivot_xlsx, {
        rels: lambda xml: xml.replace('Id="rId1"', 'Id="rId2"').replace("</Relationships>", link + "</Relationships>"),
        CACHE: lambda xml: xml.replace('r:id="rId1"', 'r:id="rId2"').replace("<worksheetSource ",
                                                                             '<worksheetSource r:id="rId1" ')})
    model, restored = _restore(pivot_xlsx)
    assert model["sheets"][0]["pivotTables"][0]["cacheRels"] == {
        "rId1": {"type": EXTERNAL, "target": "sales.xlsx", "external": True}}
    import re
    xml, links = _part(restored, CACHE), _part(restored, rels)
    assert re.search(r'<worksheetSource [^>]*r:id="rId1"', xml)
    assert re.search(r'<pivotCacheDefinition [^>]*r:id="rId2"', xml)
    assert re.search(r'Target="sales.xlsx" TargetMode="External" Id="rId1"', links)
    assert re.search(r'Target="/xl/pivotCache/pivotCacheRecords1.xml" Id="rId2"', links)
    export_xlsx(pivot_xlsx, tmp_path / "out")
    assert diff_models(model, export_model(import_dir(tmp_path / "out", tmp_path / "again.xlsx"))) == []


def test_link_without_an_id_is_left_out(pivot_xlsx):
    rels = "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels"
    _edit(pivot_xlsx, {rels: lambda xml: xml.replace(
        "</Relationships>", f'<Relationship Type="{EXTERNAL}" TargetMode="External"/></Relationships>')})
    model, _ = _restore(pivot_xlsx)
    assert "cacheRels" not in model["sheets"][0]["pivotTables"][0]


def test_caches_openpyxl_cannot_read(pivot_xlsx):
    """Grouped fields, several ranges (named ones too), sets of cubes with
    several entries: each made the workbook unreadable or lost items."""
    import re

    consolidation = (
        '<cacheSource type="consolidation"><consolidation autoPage="0"><pages count="2"><page count="2"><pageItem '
        'name="Cakes"/><pageItem name="Taxes"/></page><page count="1"><pageItem name="Tax1"/></page></pages><rangeSets '
        'count="2"><rangeSet i1="0" ref="A1:B3" sheet="Data"/><rangeSet i1="1" name="Range2"/></rangeSets>'
        "</consolidation></cacheSource>")
    group = ('<fieldGroup base="0"><discretePr count="2"><x v="1"/><x v="0"/></discretePr><groupItems count="2">'
             '<s v="Group1"/><s v="Group2"/></groupItems></fieldGroup></cacheField>')
    tuples = '<tupleCache><entries count="3"><n v="1"/><n v="2"/><s v="x"/></entries></tupleCache>'

    def change(xml):
        xml = re.sub(r"<cacheSource.*?</cacheSource>", consolidation, xml, flags=re.S)
        return xml.replace("</cacheField>", group, 1).replace("<extLst", tuples + "<extLst", 1)
    _edit(pivot_xlsx, {CACHE: change})
    _, restored = _restore(pivot_xlsx)
    xml = _part(restored, CACHE).replace(" />", "/>")
    assert all(text in xml for text in (consolidation, group, tuples))


def test_ids_of_revisions_are_left_out(pivot_xlsx):
    """xr:uid changes in Excel with every copy; readers may ignore it (mc:Ignorable)."""
    _edit(pivot_xlsx, {TABLE: lambda xml: xml.replace("<pivotTableDefinition ", (
        '<pivotTableDefinition xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr" '
        'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xr:uid="{0B2C8A5B}" '))})
    model, restored = _restore(pivot_xlsx)
    assert "uid" not in model["pivots"]["pivotTable1.xml"] and "Ignorable" not in model["pivots"]["pivotTable1.xml"]
    assert "x14:pivotField" in model["pivots"]["pivotTable1.xml"]
    assert "uid" not in _part(restored, TABLE)


def test_cache_the_workbook_does_not_list(pivot_xlsx):
    """The table links to its cache: it is found without the workbook's list."""
    import re

    _edit(pivot_xlsx, {"xl/workbook.xml": lambda xml: re.sub(r"<pivotCaches>.*?</pivotCaches>", "", xml)})
    model, restored = _restore(pivot_xlsx)
    assert model["sheets"][0]["pivotTables"][0]["cache"] == "pivotCache1"
    assert '<pivotCache cacheId="1"' in _part(restored, "xl/workbook.xml")


def test_table_without_a_cache_is_reported(pivot_xlsx):
    """Excel does not open such a table; it made the workbook unreadable."""
    import re

    _edit(pivot_xlsx, {"xl/workbook.xml": lambda xml: re.sub(r"<pivotCaches>.*?</pivotCaches>", "", xml),
                       "xl/pivotTables/_rels/pivotTable1.xml.rels":
                           lambda xml: re.sub(r"<Relationship [^>]*/>", "", xml)})
    model, _ = _restore(pivot_xlsx)
    assert "pivotTables" not in model["sheets"][0]
    assert "[Data] 1 pivot table(s) without their cache are not exported" in model["manifest"]["warnings"]


@pytest.mark.parametrize("change, message", [
    (lambda xml: xml.replace("</pivotFields>", ""), "data/pivots/pivotTable1.xml: not valid XML"),
    (lambda xml: xml.replace(' cacheId="1"', ""), "data/pivots/pivotTable1.xml: cacheId is missing"),
    (lambda xml: xml.replace("pivotTableDefinition", "table"), "<pivotTableDefinition> expected, not <table>"),
])
def test_damaged_pivot_files_say_where(pivot_xlsx, change, message):
    import re

    from xlsx2txt.importer import import_model

    model = export_model(pivot_xlsx)
    model["pivots"]["pivotTable1.xml"] = change(model["pivots"]["pivotTable1.xml"])
    with pytest.raises(ValueError, match=re.escape(message)):
        import_model(model, pivot_xlsx.with_name("again.xlsx"))
