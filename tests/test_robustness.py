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
from xlsx2txt.compare import validate_model
from xlsx2txt.converter import roundtrip_diff, verify_dir
from xlsx2txt.importer import import_model
from xlsx2txt.storage import FormatError, sheet_file_names

from .packages import faults, read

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
                    r"|(workbook\.chart)?sheets\.\*\.shapes\.\*\.text")  # of the shape's XML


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
        if output.exists():  # what import writes is sound, and export reads it
            assert faults(read(output)) == set(), what
            export_model(output)
        shutil.rmtree(directory)


_LINKS = {"rels", "frameRels", "vmlRels", "parts", "props", "externalLinks", "headerFooterPictures", "linkedElements"}


def _link_places(node, path=()):
    """Where a model says what refers to what, but for the names of parts."""
    for key in list(node) if isinstance(node, dict) else range(len(node)):
        if key in ("cells", "styles", "manifest"):
            continue
        here = path + (key,)
        if _LINKS & set(here):
            yield here
        if isinstance(node[key], (dict, list)):
            yield from _link_places(node[key], here)


@pytest.mark.parametrize("example", sorted(p.name for p in EXAMPLES_DIR.glob("*.xls?")))
def test_no_link_may_be_lost_in_silence(tmp_path, example):
    """Every one of them, removed or emptied: the import says so, or writes a
    file that refers to nothing that is not there."""
    base = export_model(EXAMPLES_DIR / example)
    for path in _link_places({"workbook": base["workbook"], "sheets": base["sheets"]}):
        for value in (None, ""):
            model = copy.deepcopy({key: base[key] for key in ("workbook", "sheets")})
            node = model
            for key in path[:-1]:
                node = node[key]
            if value is None:
                del node[path[-1]]
            else:
                node[path[-1]] = value
            model = {**base, **model}
            target = tmp_path / f"book{Path(example).suffix}"
            try:
                if validate_model(model):
                    continue
                import_model(model, target)
            except (ValueError, TypeError, AttributeError, KeyError):
                continue  # not for a value of another kind: reading the export refuses it
            assert faults(read(target)) == set(), (path, value)


def test_a_broken_file_of_a_part_is_named(tmp_path):
    """The import wrote a workbook Excel cannot open. Files as they were
    exported are not looked at: Excel may have written them so."""
    export_xlsx(EXAMPLES_DIR / "04-images-charts.xlsx", tmp_path / "out")
    path, = (tmp_path / "out" / "data" / "charts").glob("theme_*.xml")
    good = path.read_bytes()
    path.write_bytes(b"<<<<<<< HEAD\n" + good)
    with pytest.raises(ValueError, match=rf"data/charts/{path.name}: not valid XML: .*line 1"):
        import_dir(tmp_path / "out", tmp_path / "again.xlsx")
    path.write_bytes(good.replace(b"\n", b"\r\n"))  # as Git may do
    import_dir(tmp_path / "out", tmp_path / "again.xlsx")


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
    from openpyxl.reader.workbook import WorkbookParser

    from xlsx2txt import pivots

    calls = {"parse": 0, "records": 0}
    parse, pretty_part = WorkbookParser.parse, pivots.pretty_part

    def counted_parse(self):
        calls["parse"] += 1
        return parse(self)

    def counted_records(content):
        calls["records"] += b"pivotCacheRecords" in content[:200]
        return pretty_part(content)

    monkeypatch.setattr(WorkbookParser, "parse", counted_parse)
    monkeypatch.setattr(pivots, "pretty_part", counted_records)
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


def test_spaces_at_the_ends_of_texts_are_marked(tmp_path):
    """Excel drops spaces at the ends of a text without xml:space="preserve",
    which openpyxl leaves out for a text of nothing but spaces: "Red Green"
    with a space of its own between two colored words became "RedGreen".
    (openpyxl reads such texts whole, so this looks at the XML.)"""
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont

    wb = Workbook()
    ws = wb.active
    ws["A1"], ws["A2"], ws["A3"], ws["A4"] = " ", "\n", " a", '=" "&A1 '
    ws["A5"] = CellRichText(TextBlock(InlineFont(b=True), "Red"), " ", TextBlock(InlineFont(i=True), "Green"))
    ws["A6"] = "a b"
    ws["A1"].comment = Comment(" ", "author")
    ws.oddHeader.center.text = "x "
    wb.defined_names["name"] = DefinedName("name", attr_text="Sheet!$A$1 ")
    wb.save(tmp_path / "book.xlsx")
    model = export_model(tmp_path / "book.xlsx")
    import_model(model, tmp_path / "again.xlsx")
    marked = {}
    with zipfile.ZipFile(tmp_path / "again.xlsx") as archive:
        for name in archive.namelist():
            for tag, attributes, text in re.findall(r"<(t|f|v|oddHeader|definedName)\b([^>]*)>([^<]*)</",
                                                    archive.read(name).decode("utf-8", "replace")):
                if text != text.strip():
                    marked.setdefault(tag, []).append('xml:space="preserve"' in attributes)
    assert {tag: all(found) for tag, found in marked.items()} == dict.fromkeys(
        ("t", "f", "oddHeader", "definedName"), True)
    assert len(marked["t"]) == 5
    assert diff_models(model, export_model(tmp_path / "again.xlsx"), ignore_cached=True) == []


# ---------------------------------------------------------------------------
# Files as Excel and Git want them
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("suffix, content_type", [
    (".xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"),
    (".xltx", "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml"),
    (".xlsm", "application/vnd.ms-excel.sheet.macroEnabled.main+xml"),
    (".xltm", "application/vnd.ms-excel.template.macroEnabled.main+xml"),
    (".XLTX", "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml"),
])
def test_the_content_type_is_that_of_the_extension(tmp_path, suffix, content_type):
    """Templates were restored with the type of a workbook, and a workbook
    without macros imported as .xlsm with that of an .xlsx: Excel refuses to
    open a file whose type is not that of its extension."""
    path = import_model(export_model(BASIC), tmp_path / f"book{suffix}")
    with zipfile.ZipFile(path) as archive:
        types = archive.read("[Content_Types].xml").decode()
    override = next(tag for tag in re.findall(r"<Override[^>]*>", types) if '"/xl/workbook.xml"' in tag)
    assert f'"{content_type}"' in override
    assert diff_models(export_model(BASIC), {**export_model(path), "workbook": {
        k: v for k, v in export_model(path)["workbook"].items() if k != "macroEnabled"}}) == []


def test_macros_need_a_file_for_macros(tmp_path):
    export_xlsx(EXAMPLES_DIR / "11-macro-sheet.xlsm", tmp_path / "out")
    result = CliRunner().invoke(main, ["import", str(tmp_path / "out"), str(tmp_path / "book.xlsx")])
    assert result.exit_code == 1 and "import it as .xlsm" in result.output
    assert not (tmp_path / "book.xlsx").exists()


def test_git_keeps_line_ends(tmp_path):
    """Git on Windows converted the line ends of an export: `verify` found
    every file modified, and parts kept byte for byte changed."""
    if shutil.which("git") is None:
        pytest.skip("needs git")
    import subprocess

    def git(*args):
        subprocess.run(["git", "-c", "user.name=t", "-c", "user.email=t@example.com", "-c", "core.autocrlf=true",
                        "-c", "core.safecrlf=false", *args], cwd=tmp_path, check=True, capture_output=True)
    for name in ("06-workbook-features.xlsx", "11-macro-sheet.xlsm"):
        export_xlsx(EXAMPLES_DIR / name, tmp_path / Path(name).stem)
    git("init", "-q")
    git("add", ".")
    git("commit", "-q", "-m", "exports")
    for name in ("06-workbook-features", "11-macro-sheet"):
        shutil.rmtree(tmp_path / name)
    git("checkout", "--", ".")
    for name in ("06-workbook-features", "11-macro-sheet"):
        assert verify_dir(tmp_path / name)["ok"]


def test_converted_line_ends_are_named(tmp_path):
    export_xlsx(BASIC, tmp_path / "out")
    path = tmp_path / "out" / "data" / "workbook.json"
    path.write_bytes(path.read_bytes().replace(b"\n", b"\r\n"))
    result = CliRunner().invoke(main, ["verify", str(tmp_path / "out")])
    assert result.exit_code == 1
    assert "MODIFIED  data/workbook.json (line ends only)" in result.output and ".gitattributes" in result.output


def test_gitattributes_of_the_user_stay(tmp_path):
    (tmp_path / "out").mkdir()
    (tmp_path / "out" / ".gitattributes").write_text("mine\n")
    export_xlsx(BASIC, tmp_path / "out", force=True)
    export_xlsx(BASIC, tmp_path / "out")
    assert (tmp_path / "out" / ".gitattributes").read_text() == "mine\n"


# ---------------------------------------------------------------------------
# What the pages look like (found by rendering files and their restored
# copies in LibreOffice, and by reading both with another library)
# ---------------------------------------------------------------------------

def _edit(path, part, change):
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts[part] = change(parts[part].decode()).encode()
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def _part(path, part):
    with zipfile.ZipFile(path) as archive:
        return archive.read(part).decode()


SHEET = "xl/worksheets/sheet1.xml"


def _tags(xml, name):
    return [dict(re.findall(r'([\w:]+)="([^"]*)"', tag)) for tag in re.findall(rf"<{name}\b[^>]*>", xml)]


@pytest.fixture
def lines_book(tmp_path):
    """Rows and columns as Excel writes them: heights and widths of its own,
    formats, and cells with the default format over those of a column."""
    from openpyxl.styles import Font

    wb = Workbook()
    wb.active["A1"], wb.active["B1"], wb.active["A5"] = "a", "b", 5
    wb.active["B1"].font = Font(bold=True)
    path = tmp_path / "lines.xlsx"
    wb.save(path)
    _edit(path, SHEET, lambda xml: re.sub(r"<sheetData>.*</sheetData>", (
        '<cols><col min="1" max="1" width="9.5" style="1"/><col min="2" max="2" style="1"/>'
        '<col min="3" max="3" width="20" customWidth="1"/></cols><sheetData>'
        '<row r="1" ht="18.75"><c r="A1" s="1" t="inlineStr"><is><t>a</t></is></c><c r="B1"/></row>'
        '<row r="2" ht="30" customHeight="1"><c r="A2" t="n"><v>2</v></c></row>'
        '<row r="3" s="0" customFormat="1" thickTop="1"/><row r="4" thickBot="1" ht="15.75"/></sheetData>'), xml,
        flags=re.S))
    return path


def test_rows_and_columns_as_excel_wrote_them(lines_book, tmp_path):
    """Every row with a height came back with one set by hand (Excel then no
    longer adapts it to the text), columns without a width got 13, and cells
    and rows with the default format took on that of their column."""
    model = export_model(lines_book)
    sheet = model["sheets"][0]
    assert sheet["dimensions"] == {
        "columns": {"A": {"width": 9.5, "autoWidth": True, "s": 1}, "B": {"s": 1}, "C": {"width": 20.0}},
        "rows": {"1": {"height": 18.75, "autoHeight": True}, "2": {"height": 30.0}, "3": {"thickTop": True, "s": 0},
                 "4": {"height": 15.75, "autoHeight": True, "thickBot": True}}}
    assert sheet["cells"]["B1"] == {"s": 0}
    import_model(model, tmp_path / "again.xlsx")
    xml = _part(tmp_path / "again.xlsx", SHEET)
    a, b, c = _tags(xml, "col")
    assert "customWidth" not in a and "width" not in b and c["customWidth"] == "1"
    rows = {row["r"]: row for row in _tags(xml, "row")}
    assert ["customHeight" in rows[r] for r in "1234"] == [False, True, False, False]
    assert rows["3"]["customFormat"] == "1" and rows["3"]["thickTop"] == "1" and rows["4"]["thickBot"] == "1"
    cells = {cell["r"]: cell for cell in _tags(xml, "c")}
    assert cells["B1"]["s"] == "0" and cells["A2"]["s"] == "0"
    assert diff_models(model, export_model(tmp_path / "again.xlsx"), ignore_cached=True) == []


def test_a_height_changed_later_is_set_by_hand(lines_book, tmp_path):
    """The automatic height is the one read: other programs in the same
    process that change it still get theirs."""
    from openpyxl import load_workbook

    wb = load_workbook(lines_book)
    wb.active.row_dimensions[1].height = 50
    wb.save(tmp_path / "changed.xlsx")
    assert _tags(_part(tmp_path / "changed.xlsx", SHEET), "row")[0]["customHeight"] == "1"


def test_formats_of_a_cell_are_marked_as_its_own(tmp_path):
    """Without applyFont="1"... a cell's font is that of its named style:
    changing the style in Excel changed the cell too. And a style that is a
    number format only (Percent) became one of everything."""
    from openpyxl.styles import Font

    wb = Workbook()
    ws = wb.active
    ws["A1"], ws["A2"] = 0.5, 1
    ws["A1"].style = "Percent"
    ws["A2"].font = Font(bold=True)
    path = tmp_path / "book.xlsx"
    wb.save(path)
    parts = '<xf numFmtId="9" fontId="0" fillId="0" borderId="0" applyFont="0" applyFill="0" applyBorder="0" ' \
            'applyAlignment="0" applyProtection="0"/>'
    _edit(path, "xl/styles.xml", lambda xml: re.sub(r'<xf numFmtId="9"[^>]*/>', parts, xml, count=1))
    model = export_model(path)
    percent = next(style for style in model["styles"]["namedStyles"] if style["name"] == "Percent")
    assert percent["excludes"] == ["font", "fill", "border", "alignment", "protection"]
    import_model(model, tmp_path / "again.xlsx")
    xml = _part(tmp_path / "again.xlsx", "xl/styles.xml")
    named = _tags(re.search(r"<cellStyleXfs.*?</cellStyleXfs>", xml).group(0), "xf")
    assert named[-1]["applyFont"] == "0" and named[-1]["applyProtection"] == "0"
    index = int(next(cell["s"] for cell in _tags(_part(tmp_path / "again.xlsx", SHEET), "c") if cell["r"] == "A2"))
    bold = _tags(re.search(r"<cellXfs.*?</cellXfs>", xml).group(0), "xf")[index]
    assert bold["applyFont"] == "1" and "applyFill" not in bold and "applyNumberFormat" not in bold
    assert roundtrip_diff(model) == []


def test_an_empty_formula_of_a_rule_stays_empty(tmp_path):
    """<formula/> became the formula "None", and the rule no longer held."""
    from openpyxl.formatting.rule import FormulaRule

    wb = Workbook()
    wb.active.conditional_formatting.add("A1", FormulaRule(formula=["$C$1=5"], font=None))
    path = tmp_path / "book.xlsx"
    wb.save(path)
    _edit(path, SHEET, lambda xml: xml.replace("<formula>", "<formula></formula><formula>"))
    model = export_model(path)
    assert model["sheets"][0]["conditionalFormatting"][0]["rules"][0]["formula"] == ["", "$C$1=5"]
    import_model(model, tmp_path / "again.xlsx")
    assert "None" not in _part(tmp_path / "again.xlsx", SHEET)


@pytest.fixture
def results_book(tmp_path):
    """Formulas with last results of every type, saved by Excel."""
    wb = Workbook()
    ws = wb.active
    kinds = {"A1": ("", "4.5"), "A2": (' t="str"', " a"), "A3": (' t="b"', "1"), "A4": (' t="e"', "#N/A"),
             "A5": ("", "46000")}
    for coord in kinds:
        ws[coord] = "=B1"
    ws["A5"].number_format = "yyyy-mm-dd"
    ws["B1"] = 1
    path = tmp_path / "results.xlsx"
    wb.save(path)

    def change(xml):
        for coord, (kind, value) in kinds.items():
            xml = re.sub(rf'(<c r="{coord}"[^>]*)>(<f>B1</f>)<v ?/>', rf"\1{kind}>\2<v>{value}</v>", xml)
        return xml
    _edit(path, SHEET, change)
    _edit(path, "docProps/app.xml", lambda xml: re.sub(r"(<Application>)[^<]*(.*<AppVersion>)[^<]*",
                                                       r"\1Microsoft Excel\g<2>12.0000", xml))
    return path


def _results(path):
    return re.findall(r'<c r="A(\d)"[^>]*?(?: t="(\w+)")?><f>B1</f><v[^>]*>([^<]*)</v>', _part(path, SHEET))


def test_results_of_formulas_come_back(results_book, tmp_path):
    """LibreOffice showed 0 for every formula of a restored workbook, and
    programs that do not calculate (pandas) nothing."""
    export_xlsx(results_book, tmp_path / "out")
    import_dir(tmp_path / "out", tmp_path / "again.xlsx")
    assert _results(tmp_path / "again.xlsx") == [
        ("1", "", "4.5"), ("2", "str", " a"), ("3", "b", "1"), ("4", "e", "#N/A"), ("5", "", "46000")]
    app = _part(tmp_path / "again.xlsx", "docProps/app.xml")
    assert "<Application>Microsoft Excel</Application>" in app and "<AppVersion>12.0000</AppVersion>" in app
    assert 'fullCalcOnLoad="1"' in _part(tmp_path / "again.xlsx", "xl/workbook.xml")


@pytest.mark.parametrize("edited", ["data/sheets/Sheet.json", "data/workbook.json"])
def test_results_of_an_edited_export_are_not_written(results_book, tmp_path, edited):
    """They may no longer be right. The file then does not say it is of Excel,
    so that LibreOffice calculates it."""
    export_xlsx(results_book, tmp_path / "out")
    path = tmp_path / "out" / edited
    path.write_text(path.read_text(encoding="utf-8").replace("}", " }", 1), encoding="utf-8")
    import_dir(tmp_path / "out", tmp_path / "again.xlsx")
    assert _results(tmp_path / "again.xlsx") == []
    assert "<Application>xlsx2txt</Application>" in _part(tmp_path / "again.xlsx", "docProps/app.xml")
