"""LibreOffice sees the same in a workbook and in its restored copy (see
tests/libreoffice.py). Skipped where it is not installed; the fuzz workflow
installs it."""

import re
import zipfile
from pathlib import Path

import pytest
from hypothesis import given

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
    has the first one, for LibreOffice that of its row or column."""
    parts, others = read(source), read(restored)
    others["docProps/app.xml"] = parts["docProps/app.xml"]
    for path, contents in ((source, parts), (restored, others)):
        for part in contents:
            if part.startswith("xl/worksheets/sheet"):
                contents[part] = re.sub(rb'<c (?![^>]*?\bs=")', b'<c s="0" ', contents[part])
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
