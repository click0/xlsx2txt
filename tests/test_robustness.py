"""What must hold whatever the input: nothing outside an export is deleted,
every difference is reported, damaged exports give an error that says where,
an interrupted import leaves the existing file alone, and characters that
XML treats specially come back."""

import copy
import json
import os
import random
import re
import shutil
import unicodedata
import zipfile
from pathlib import Path

import pytest
from click.testing import CliRunner
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

from xlsx2txt import diff_models, export_model, export_xlsx, import_dir, load_model
from xlsx2txt.cli import main
from xlsx2txt.converter import roundtrip_diff, verify_dir
from xlsx2txt.importer import import_model
from xlsx2txt.storage import FormatError, sheet_file_names

EXAMPLES_DIR = Path(__file__).resolve().parent.parent / "examples"
EXAMPLE_FILES = sorted(EXAMPLES_DIR.glob("*.xls[xm]"))
BASIC = EXAMPLES_DIR / "01-basic-data.xlsx"


# ---------------------------------------------------------------------------
# Directories of others
# ---------------------------------------------------------------------------

@pytest.fixture
def web_app(tmp_path):
    """A directory with its own manifest.json and data folder."""
    app = tmp_path / "app"
    (app / "data").mkdir(parents=True)
    (app / "manifest.json").write_text('{"name": "my app"}')
    (app / "data" / "precious.txt").write_text("precious")
    return app


def test_a_manifest_of_another_program_is_not_an_export(web_app):
    """Any manifest.json made the directory count as an earlier export, and
    its data folder was deleted."""
    with pytest.raises(FileExistsError, match="not an xlsx2txt export"):
        export_xlsx(BASIC, web_app)
    assert (web_app / "data" / "precious.txt").read_text() == "precious"
    assert (web_app / "manifest.json").read_text() == '{"name": "my app"}'


def test_force_keeps_the_files_of_others(web_app):
    export_xlsx(BASIC, web_app, force=True)
    assert (web_app / "data" / "precious.txt").read_text() == "precious"
    assert diff_models(export_model(BASIC), load_model(web_app)) == []


def test_an_export_with_merge_conflicts_is_exported_over(tmp_path):
    export_xlsx(BASIC, tmp_path / "out")
    manifest = tmp_path / "out" / "manifest.json"
    manifest.write_text("<<<<<<< HEAD\n" + manifest.read_text() + "=======\n>>>>>>> other\n")
    (tmp_path / "out" / "data" / "sheets" / "Stale.json").write_text("{}")
    export_xlsx(BASIC, tmp_path / "out")
    assert not (tmp_path / "out" / "data" / "sheets" / "Stale.json").exists()
    assert verify_dir(tmp_path / "out")["ok"]


def test_file_names_that_are_one_on_macos():
    """macOS does not tell a letter with an accent from the letter and a
    combining accent: the second sheet overwrote the first."""
    composed, decomposed = "\u00e9", unicodedata.normalize("NFD", "\u00e9")
    names = sheet_file_names([composed, decomposed, "\u00c9"])
    assert len({unicodedata.normalize("NFC", name).lower() for name in names}) == 3


# ---------------------------------------------------------------------------
# Import: all or nothing
# ---------------------------------------------------------------------------

def test_a_failing_import_leaves_the_existing_file(tmp_path):
    """The workbook was built in place: an error half way left a file that
    opened, without the shapes, instead of the one that was there."""
    model = export_model(EXAMPLES_DIR / "08-shapes.xlsx")
    model["sheets"][0]["shapes"][0]["rels"] = 5
    target = tmp_path / "book.xlsx"
    shutil.copy(BASIC, target)
    with pytest.raises(ValueError):
        import_model(model, target)
    assert target.read_bytes() == BASIC.read_bytes()
    assert os.listdir(tmp_path) == ["book.xlsx"]


@pytest.mark.parametrize("fragment", ["<sheetCalcPr", "<sheetCalcPr></other>", '<x:sheetCalcPr fullCalcOnLoad="1"/>'],
                         ids=["cut", "mismatched", "undeclared prefix"])
def test_broken_xml_is_refused(tmp_path, fragment):
    """An XML fragment broken by hand or by a merge made a workbook Excel
    cannot open, and import said it was done."""
    model = export_model(BASIC)
    model["sheets"][0].setdefault("xmlElements", []).append(fragment)
    with pytest.raises(ValueError, match=r"xl/worksheets/sheet1\.xml|XML"):
        import_model(model, tmp_path / "book.xlsx")
    assert not (tmp_path / "book.xlsx").exists()


def test_errors_say_where(tmp_path):
    export_xlsx(BASIC, tmp_path / "out")
    path = tmp_path / "out" / "data" / "sheets" / "Sales.json"
    good = json.loads(path.read_text(encoding="utf-8"))

    def error(change) -> str:
        sheet = copy.deepcopy(good)
        change(sheet)
        path.write_text(json.dumps(sheet), encoding="utf-8")
        with pytest.raises((ValueError, FormatError)) as caught:
            import_dir(tmp_path / "out", tmp_path / "again.xlsx")
        return str(caught.value)

    assert "data/sheets/Sales.json: cells: expected an object, found []" in error(lambda s: s.update(cells=[]))
    assert "data/sheets/Sales.json: cells.B2: expected an object, found 5" in error(lambda s: s["cells"].update(B2=5))
    assert "data/sheets/Sales.json: mergedCells[0]: expected a text" in error(lambda s: s.update(mergedCells=[1]))
    assert "[Sales] B2: " in error(lambda s: s["cells"].update(B2={"v": "not a date", "t": "d"}))


# ---------------------------------------------------------------------------
# diff sees everything
# ---------------------------------------------------------------------------

# Values that may change without a difference: derived from others, or given
# anew by Excel or openpyxl.
UNSEEN = re.compile(r"workbook\.properties\.modified|.*\.dxfs\.\*\.numFmt\.id"  # (a number for the format's code)
                    r"|.*\.parts\.(.*\.)?\*?\.?part|.*\.rels\.\*\.part"  # part names in the package
                    r"|sheets\.\*\.shapes\.\*\.text")  # of the shape's XML


def _leaves(node, path=()):
    if isinstance(node, (dict, list)):
        for key in list(node) if isinstance(node, dict) else range(len(node)):
            yield from _leaves(node[key], path + (key,))
    else:
        yield path, node


def _changed(value):
    if isinstance(value, bool):
        return not value
    if isinstance(value, (int, float)):
        return value + 1
    return value + (b"x" if isinstance(value, bytes) else "x") if value is not None else "x"


@pytest.mark.parametrize("example", EXAMPLE_FILES, ids=lambda p: p.stem)
def test_every_change_of_a_model_is_a_difference(example):
    """`diff` said "No differences" for changed connections, queries, custom
    XML and slicers (data/parts, data/extensions)."""
    base = export_model(example)
    model = copy.deepcopy(base)
    seen, unseen = {}, set()
    for path, value in list(_leaves(base)):
        kind = ".".join("*" if isinstance(key, int) or re.fullmatch(r"[A-Z]+\d+|\d+|[A-Z]{1,3}|rId\d+", str(key))
                        else str(key) for key in path)
        seen[kind] = seen.get(kind, 0) + 1
        if path[0] == "manifest" or seen[kind] > 2 or UNSEEN.fullmatch(kind):
            continue
        node = model
        for key in path[:-1]:
            node = node[key]
        node[path[-1]] = _changed(value)
        try:
            if not diff_models(base, model):
                unseen.add(kind)
        except ValueError:  # a reference to a style that does not exist, reported as such
            pass
        node[path[-1]] = value
    assert sorted(unseen) == []


# ---------------------------------------------------------------------------
# Damaged exports
# ---------------------------------------------------------------------------

_JUNK = [None, "", "x", -1, 0, 10 ** 12, 1.5, True, [], {}, ["x"], {"x": 1}, "A0", "<x", "<a/>", "../../x"]


def _damage(directory: Path, rnd: random.Random) -> str:
    """One random change to an export, as editing or a merge may make."""
    files = sorted(p for p in directory.rglob("*") if p.is_file())
    kind = rnd.choice(["value"] * 6 + ["drop"] * 3 + ["file", "cut"])
    if kind in ("file", "cut"):
        path = rnd.choice(files)
        content = path.read_bytes()
        path.unlink()
        if kind == "cut":
            path.write_bytes(content[:rnd.randrange(len(content) + 1)])
        return f"{kind} {path.relative_to(directory)}"
    path = rnd.choice([p for p in files if p.suffix == ".json" and "_verify" not in p.parts])
    data = json.loads(path.read_text(encoding="utf-8"))
    places = []

    def walk(node):
        for key in list(node) if isinstance(node, dict) else range(len(node)):
            places.append((node, key))
            if isinstance(node[key], (dict, list)):
                walk(node[key])
    walk(data)
    if places:
        node, key = rnd.choice(places)
        if kind == "drop":
            del node[key]
        else:
            node[key] = rnd.choice(_JUNK)
        path.write_text(json.dumps(data), encoding="utf-8")
    return f"{kind} {path.relative_to(directory)}"


@pytest.mark.parametrize("start", range(0, 100, 20))
def test_damaged_exports_give_errors(tmp_path, start):
    """Every command either works on a damaged export or says what is wrong,
    in one line, without a traceback. A longer run:
    XLSX2TXT_FUZZ_EXAMPLES (tests/test_fuzz.py)."""
    exports = sorted(p.parent for p in EXAMPLES_DIR.glob("*/manifest.json"))
    longer = int(os.environ.get("XLSX2TXT_FUZZ_EXAMPLES", "0")) // 5
    for seed in list(range(start, start + 20)) + [random.randrange(2 ** 32) for _ in range(longer)]:
        rnd = random.Random(seed)
        source = rnd.choice(exports)
        directory, output = tmp_path / f"d{seed}", tmp_path / f"d{seed}.xlsx"
        shutil.copytree(source, directory)
        what = f"seed {seed}: {source.name}, {_damage(directory, rnd)}"
        for command in (["import", str(directory), str(output)], ["verify", str(directory)], ["cat", str(directory)],
                        ["info", str(directory)], ["diff", str(source), str(directory)]):
            result = CliRunner().invoke(main, command)
            assert result.exception is None or isinstance(result.exception, SystemExit), (what, command[0])
            if command[0] == "import":
                assert output.exists() == (result.exit_code == 0), what
        if output.exists():  # what import writes, export reads
            export_model(output)
        shutil.rmtree(directory)


# ---------------------------------------------------------------------------
# Characters
# ---------------------------------------------------------------------------

# Markers (openpyxl itself writes some of these wrong) and what the file holds.
CHARACTERS = {
    "QCRQ": "a&#13;b", "QCRLFQ": "a&#13;&#10;b", "QTABQ": "a&#9;b&#10;c", "QESCAPEQ": "a_x000D_b_x0001_",
    "QLITERALQ": "_x005F_x0041_", "QSPACESQ": "  a  ", "QNBSPQ": "&#160;a", "QLINEQ": "a&#8232;b&#8233;",
    "QEMOJIQ": "&#128512;", "QNELQ": "a&#133;b",
}


def test_special_characters_come_back(tmp_path):
    """A carriage return in a text came back as a line feed (ElementTree
    writes it bare, and XML parsers read that as a line end), and the escape
    of a text that looks like one (_x005F_x0041_ for "_x0041_") was lost."""
    wb = Workbook()
    ws = wb.active
    for row, marker in enumerate(CHARACTERS, 1):
        ws.cell(row, 1, marker)
        ws.cell(row, 2, f'="{marker}"')
    ws["C1"].comment = Comment(" ".join(CHARACTERS), "author QTABQ")
    validation = DataValidation(type="list", formula1='"a,b"', prompt="QTABQ QCRQ", error="QCRLFQ")
    validation.add("D1")
    ws.add_data_validation(validation)
    ws.oddHeader.center.text = "QTABQ QCRQ"
    wb.defined_names["name"] = DefinedName("name", attr_text='"QTABQ"', comment="QTABQ")
    wb.properties.title, wb.properties.description = "QCRQ", "QCRLFQ"
    path = tmp_path / "book.xlsx"
    wb.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            for marker, text in CHARACTERS.items():
                content = content.replace(marker.encode(), text.encode())
            archive.writestr(name, content)

    model = export_model(path)
    cells = model["sheets"][0]["cells"]
    assert [cells[f"A{row}"]["v"] for row in (1, 2, 5)] == ["a\rb", "a\r\nb", "_x005F_x0041_"]
    assert cells["B2"]["f"] == '="a\r\nb"'
    assert "a\rb a\r\nb" in cells["C1"]["comment"]["text"]
    assert model["workbook"]["properties"]["description"] == "a\r\nb"
    assert roundtrip_diff(model) == []
    export_xlsx(path, tmp_path / "out")
    assert diff_models(model, load_model(tmp_path / "out")) == []


# ---------------------------------------------------------------------------
# Work that must not be repeated
# ---------------------------------------------------------------------------

def test_the_workbook_is_read_once(monkeypatch):
    """openpyxl's reader of the workbook part (with all links to other
    workbooks) ran fifteen times per export, to find the names of sheets,
    and every pivot cache was read again for each sheet."""
    from openpyxl.pivot.record import RecordList
    from openpyxl.reader.workbook import WorkbookParser

    calls = {"parse": 0, "records": 0}
    parse, from_tree = WorkbookParser.parse, RecordList.from_tree.__func__

    def counted_parse(self):
        calls["parse"] += 1
        return parse(self)

    def counted_records(cls, node):
        calls["records"] += 1
        return from_tree(cls, node)

    monkeypatch.setattr(WorkbookParser, "parse", counted_parse)
    monkeypatch.setattr(RecordList, "from_tree", classmethod(counted_records))
    model = export_model(EXAMPLES_DIR / "07-pivot-table.xlsx")
    assert len(model["sheets"]) > 1
    records = [name for name in model["pivots"] if name.endswith("_records.xml")]
    assert calls == {"parse": 1, "records": len(records)}


def test_many_named_styles(tmp_path):
    """openpyxl compares the name of each new style with all the others: a
    workbook with 22,000 styles (copied between workbooks for years) took
    half a minute to import."""
    import time

    model = export_model(BASIC)
    entry = dict(model["styles"]["cellStyles"][0], numFmt="General")
    entry.pop("style", None)
    model["styles"]["namedStyles"] = [dict(entry, name=f"Style {number}") for number in range(8000)]
    start = time.perf_counter()
    import_model(model, tmp_path / "book.xlsx")
    assert time.perf_counter() - start < 20
    assert len(export_model(tmp_path / "book.xlsx")["styles"]["namedStyles"]) >= 8000


def test_the_active_sheet_is_a_visible_one(tmp_path):
    """A workbook that names no active sheet and hides its first one: `verify`
    reported a difference (Excel and openpyxl take the first visible)."""
    wb = Workbook()
    wb.active.sheet_state = "hidden"
    wb.create_sheet("Visible")
    path = tmp_path / "book.xlsx"
    wb.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts["xl/workbook.xml"] = re.sub(rb' activeTab="\d+"', b"", parts["xl/workbook.xml"])
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    model = export_model(path)
    assert model["workbook"]["activeSheet"] == 1
    assert roundtrip_diff(model) == []
