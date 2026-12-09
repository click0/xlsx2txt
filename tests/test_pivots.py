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
    assert model["sheets"][0]["pivotTables"] == [{"table": "pivotTable1.xml", "cache": "pivotCache1"}]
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
