"""LibreOffice sees the same in a workbook and in its restored copy (see
tests/libreoffice.py). Skipped where it is not installed; the fuzz workflow
installs it."""

import datetime
import re
import zipfile
from pathlib import Path

import pytest
from hypothesis import given
from openpyxl import Workbook

from xlsx2txt import export_model
from xlsx2txt.importer import import_model
from xlsx2txt.xmlfrag import carriage_returns_kept

from . import libreoffice
from .fuzzing import fuzz, kept_when_failing
from .packages import read
from .test_fuzz import workbooks

pytestmark = pytest.mark.skipif(libreoffice.PROGRAM is None, reason="LibreOffice is not installed")
EXAMPLES = sorted((Path(__file__).resolve().parent.parent / "examples").glob("*.xls?"))


@pytest.fixture(scope="module")
def profile(tmp_path_factory):
    return tmp_path_factory.mktemp("libreoffice")


def _as_excel_reads(source, restored):
    """Take away what LibreOffice reads in another way than Excel. It rounds
    row heights otherwise for files by Excel, and a restored file is not said
    to be one when it has no results of formulas. A cell that names no format
    has the first one, for LibreOffice that of its row or column. Excel counts
    with 15 digits, and so exactly are dates kept (openpyxl_fixes.py,
    _exact_from_excel); LibreOffice shows 0:59:59 for a 16th digit less.
    (test_fuzz.py compares the numbers themselves.)"""
    parts, others = read(source), read(restored)
    others["docProps/app.xml"] = parts["docProps/app.xml"]
    for path, contents in ((source, parts), (restored, others)):
        for part in contents:
            if part.startswith("xl/worksheets/sheet"):
                contents[part] = re.sub(rb'<c (?![^>]*?\bs=")', b'<c s="0" ', contents[part])
                contents[part] = re.sub(rb"(?<=<v>)-?\d+\.\d+(?:[eE][+-]?\d+)?(?=</v>)",
                                        lambda m: b"%.15g" % float(m.group(0)), contents[part])
        with zipfile.ZipFile(path, "w") as archive:
            for part, content in contents.items():
                archive.writestr(part, content)


def _differences(source, profile):
    restored = source.with_name(f"restored{source.suffix}")
    import_model(export_model(source), restored, results=True)
    _as_excel_reads(source, restored)
    return libreoffice.differences(source, restored, source.parent, profile)


@pytest.mark.parametrize("example", EXAMPLES, ids=lambda path: path.stem)
def test_examples(tmp_path, profile, example):
    source = tmp_path / f"original{example.suffix}"
    source.write_bytes(example.read_bytes())
    assert _differences(source, profile) == []


# ---------------------------------------------------------------------------
# The comparison itself
# ---------------------------------------------------------------------------

def _without_a_height(model):
    del model["sheets"][0]["dimensions"]["rows"]["1"]


def _without_bold(model):
    for font in model["styles"]["fonts"]:
        font.pop("bold", None)


def _without_comments(model):
    for sheet in model["sheets"]:
        for record in sheet["cells"].values():
            record.pop("comment", None)


def _another_value(model):
    model["sheets"][0]["cells"]["B3"]["v"] = 12345


@pytest.mark.parametrize("example, change", [
    ("10-complex", _without_a_height), ("10-complex", _without_bold), ("10-complex", _another_value),
    ("03-formulas", _without_comments)])
def test_a_loss_is_seen(tmp_path, profile, example, change):
    """What is not compared (see ATTEMPTS) must not hide what is lost."""
    source = tmp_path / "original.xlsx"
    source.write_bytes(next(p for p in EXAMPLES if p.stem == example).read_bytes())
    model = export_model(source)
    change(model)
    restored = tmp_path / "restored.xlsx"
    import_model(model, restored, results=True)
    _as_excel_reads(source, restored)
    if change is _without_comments:
        original, = libreoffice.convert([source], tmp_path, profile)
        if not any("<annotation" in fact for fact in libreoffice.seen(original).values()):
            pytest.skip("this LibreOffice (24.2) does not read comments that have a box")
    assert libreoffice.differences(source, restored, tmp_path, profile) != []


def test_only_what_differs_every_time_counts(tmp_path, monkeypatch):
    """LibreOffice reads the same file now this way, now that."""
    height, text = ("Sheet", "row", 1), ("Sheet", "cell", "1:1")
    runs = [({height: "1", text: "a"}, {height: "2", text: "b"}), ({height: "2", text: "a"}, {height: "2", text: "b"}),
            ({height: "1", text: "a"}, {height: "2", text: "b"})] * 2
    reads = iter(facts for run in runs for facts in run)
    monkeypatch.setattr(libreoffice, "convert", lambda files, *_: files)
    monkeypatch.setattr(libreoffice, "seen", lambda _: next(reads))
    line, = libreoffice.differences(Path("a.xlsx"), Path("b.xlsx"), tmp_path, tmp_path)
    assert line == "Sheet cell 1:1: 'a' -> 'b'"


def test_durations_are_numbers():
    """LibreOffice writes one in several ways."""
    def seconds(text):
        return libreoffice._DURATION.sub(libreoffice._seconds, text)
    assert seconds("PT810865H0-1M60.000000105S") == seconds("PT810865H00M00S") == "2919114000.000"
    assert seconds("PT14H16M33.0019967S") == seconds("PT14H16M33.002S") != seconds("PT14H16M34S")
    assert seconds("2020-01-01T10:20:59.9999999") == seconds("2020-01-01T10:20:60")
    assert seconds("2020-01-01") == "2020-01-01"


def test_dates_in_the_precision_of_excel(tmp_path, profile):
    """The same time to Excel, a second apart to LibreOffice."""
    source = tmp_path / "original.xlsx"
    wb = Workbook()
    wb.active["A1"] = datetime.datetime(1997, 1, 1, 1)
    wb.save(source)
    parts = read(source)
    part = "xl/worksheets/sheet1.xml"
    parts[part], count = re.subn(rb"<v>35431\.0416\d*</v>", b"<v>35431.04166666666</v>", parts[part])
    assert count == 1
    with zipfile.ZipFile(source, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    assert export_model(source)["sheets"][0]["cells"]["A1"]["v"] == "1997-01-01T01:00:00"
    assert _differences(source, profile) == []


# Parts of a file other programs than Excel leave out.
LEFT_OUT = {
    "xl/styles.xml": r"<cellStyles.*?</cellStyles>",
    "xl/worksheets/sheet1.xml": r"<sheetFormatPr[^>]*/>|<dimension[^>]*/>|<sheetViews>.*?</sheetViews>",
}


@pytest.mark.parametrize("part", LEFT_OUT)
def test_what_other_programs_leave_out(tmp_path, profile, part):
    """The rows and columns of a file that does not say how high and wide they
    are, or with which font to measure them."""
    source = tmp_path / "original.xlsx"
    with zipfile.ZipFile(EXAMPLES[1]) as archive, zipfile.ZipFile(source, "w") as out:
        for name in archive.namelist():
            content = archive.read(name)
            if name == part:
                content, count = re.subn(LEFT_OUT[part].encode(), b"", content, flags=re.S)
                assert count
            out.writestr(name, content)
    # (Without named styles LibreOffice has a default format of its own, which looks the same.)
    assert [line for line in _differences(source, profile) if not re.match(r"\S+ look ", line)] == []


@fuzz(0.08)
@given(wb=workbooks())
def test_random_workbooks(tmp_path_factory, profile, wb):
    source = tmp_path_factory.mktemp("random") / "original.xlsx"
    with carriage_returns_kept():
        wb.save(source)
    with kept_when_failing(source, "libreoffice"):
        try:
            found = _differences(source, profile)
        except libreoffice.Unreadable:
            return  # by LibreOffice alone: some of these files keep it busy forever
        assert found == []
