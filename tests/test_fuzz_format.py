"""Fuzz tests of the file format.

Random workbooks (test_fuzz.py) are made with openpyxl and have only what it
can write. Here the files come from the schema of the format
(tests/schema_cases.py): every element, every value of an attribute and
repeated elements must still be there after a round trip. Three hundred are
tried in the usual run, all of them with XLSX2TXT_FUZZ_EXAMPLES=500.

And the same workbook written another way (tests/packages.py: single quotes,
prefixes, another order of the relationships, part names in another letter
case...) must give the same export, and what its relationships lead to must be
the same in the restored file.
"""

import random
import warnings
from pathlib import Path

import pytest

pytest.importorskip("hypothesis")
from hypothesis import given  # noqa: E402
from hypothesis import strategies as st  # noqa: E402

from xlsx2txt import diff_models, export_model  # noqa: E402
from xlsx2txt.importer import import_model  # noqa: E402

from . import packages, schema_cases  # noqa: E402
from .fuzzing import FUZZ, fuzz, kept_when_failing  # noqa: E402

CASES = schema_cases.cases()
EXAMPLE_FILES = sorted((Path(__file__).resolve().parent.parent / "examples").glob("*.xls[xm]"))


def test_the_base_workbook_comes_back(tmp_path):
    """The workbook the cases are put into is itself in order."""
    packages.write(tmp_path / "base.xlsx", schema_cases.base())
    model = export_model(tmp_path / "base.xlsx")
    assert model["manifest"]["warnings"] == []
    import_model(model, tmp_path / "again.xlsx")
    assert diff_models(model, export_model(tmp_path / "again.xlsx")) == []
    assert packages.links(packages.read(tmp_path / "again.xlsx")) == packages.links(schema_cases.base())
    assert len(CASES) > 3000  # the table and what is left out of it


@fuzz(12)
@given(case=st.sampled_from(CASES))
def test_nothing_of_the_format_is_lost(tmp_path_factory, case):
    tmp = tmp_path_factory.mktemp("format")
    source, restored = tmp / "source.xlsx", tmp / "restored.xlsx"
    schema_cases.write(case, source)
    with warnings.catch_warnings(), kept_when_failing(source, "format"):
        warnings.simplefilter("ignore")
        model = export_model(source)
        import_model(model, restored)
        assert schema_cases.survived(case, restored), f"{case} is lost"
        assert diff_models(model, export_model(restored), ignore_cached=True) == [], str(case)


@pytest.mark.parametrize("path", EXAMPLE_FILES, ids=lambda p: p.stem)
def test_relationships_lead_to_the_same(path, tmp_path):
    """Checked against the original, not a second export: a link read wrong
    comes back wrong the same way."""
    restored = tmp_path / path.name
    import_model(export_model(path), restored)
    before, after = packages.links(packages.read(path)), packages.links(packages.read(restored))
    assert before - after == {} and after - before == {}


@pytest.mark.parametrize("name", ["04-images-charts", "06-workbook-features", "08-shapes"])
@pytest.mark.parametrize("change", packages.SAME, ids=lambda change: change.__name__)
def test_each_way_to_write_a_workbook(tmp_path, change, name):
    path = next(path for path in EXAMPLE_FILES if path.stem == name)
    other = tmp_path / path.name
    packages.write(other, change(packages.read(path), random.Random(1)))
    model, again = _exported(path), export_model(other)
    found = packages.differences(model, again)
    assert not found or diff_models(model, again) == [], found[:5]


@FUZZ
@given(path=st.sampled_from(EXAMPLE_FILES), changes=st.lists(st.sampled_from(packages.SAME), min_size=1, max_size=4,
                                                                     unique=True),
       seed=st.integers(0, 2 ** 32 - 1))
def test_the_same_workbook_written_another_way(tmp_path_factory, path, changes, seed):
    parts, rnd = packages.read(path), random.Random(seed)
    for change in sorted(changes, key=lambda c: c is packages.other_encoding):  # (last: the others read UTF-8)
        parts = change(parts, rnd)
    other = tmp_path_factory.mktemp("same") / path.name
    packages.write(other, parts)
    with kept_when_failing(other, "same"):
        model, again = _exported(path), export_model(other)
        found = packages.differences(model, again)
        assert not found or diff_models(model, again) == [], found[:5]


_MODELS = {}


def _exported(path):
    if path not in _MODELS:
        _MODELS[path] = export_model(path)
    return _MODELS[path]
