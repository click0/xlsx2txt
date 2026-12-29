# CLAUDE.md

Guidance for Claude Code working in this repository.

## Project

xlsx2txt — bidirectional converter between Excel (.xlsx/.xlsm) and a
Git-friendly JSON directory layout, with full round-trip.

- `xlsx2txt/exporter.py` — xlsx → model (plain dict)
- `xlsx2txt/importer.py` — model → xlsx
- `xlsx2txt/storage.py` — model ↔ directory (`manifest.json`, `data/`, `vba/`, `_verify/`)
- `xlsx2txt/styles.py`, `drawings.py`, `shapes.py`, `pivots.py`, `vba.py` — styles, images/charts, shapes (SmartArt, content add-ins), pivot tables (parts kept as stored, not through openpyxl's model), VBA sources
- `xlsx2txt/extensions.py`, `threads.py` — `<extLst>` (sparklines, x14 rules, slicers/timelines with their parts), dynamic array cell metadata; threaded comments
- `xlsx2txt/comments.py` — the boxes of comments (their VML shapes)
- `xlsx2txt/controls.py` — form and ActiveX controls, embedded (OLE) objects (`<controls>`, `<oleObjects>`, VML shapes shared with comments), other VML shapes (buttons without `<controls>`)
- `xlsx2txt/richdata.py` — pictures in cells (which picture a `vm` points at; the parts are kept by `package.py`)
- `xlsx2txt/links.py` — links to other workbooks, DDE servers and OLE objects (parts kept as stored)
- `xlsx2txt/phonetic.py` — phonetic guides (furigana) of cell text
- `xlsx2txt/elements.py` — other worksheet/workbook elements openpyxl drops (`xmlElements`, schema order)
- `xlsx2txt/spelling.py` — files written another way than Excel writes them (quotes, letter case of part names), rewritten before reading
- `xlsx2txt/xmlfrag.py` — XML fragments kept byte for byte (split children, inherited namespaces)
- `xlsx2txt/package.py` — direct zip work: printer settings, shapes, extensions, threaded comments, background and header/footer pictures, charts as stored, parts kept as they are (connections, queries, Power Query, data model), Excel 4.0 macro sheets and Excel 5 dialog sheets, document properties openpyxl does not write (company, manager), warnings about parts that are not exported
- `xlsx2txt/openpyxl_backend.py` — makes openpyxl read and write with ElementTree, not lxml
- `xlsx2txt/openpyxl_fixes.py` — fixes for parts openpyxl cannot read, and what it drops: extensions of cell and differential formats (checkboxes in cells), workbook options, comment formatting and boxes, pictures as stored, recent colors, attributes openpyxl cannot take (dropped with a warning) (applied when xlsx2txt is imported); `exporter.readable_package()` rewrites Strict files and alternative content in the styles before reading
- `xlsx2txt/compare.py` — semantic diff and validation
- `xlsx2txt/text.py` — plain-text rendering for `cat` / git textconv
- `xlsx2txt/cli.py` — `export`, `import`, `verify`, `diff`, `info`, `cat`

## Checks

```bash
pip install -e ".[dev]"
pytest -q
```

Example workbooks live in `examples/` (built by `examples/generate.py`, with
their exports next to them); test-only data lives in `tests/fixtures/`.
`tests/test_fuzz.py` fuzzes with Hypothesis (random workbooks must
round-trip; broken copies of the examples must fail cleanly or import again), and
`tests/test_fuzz_format.py` with files made from the schema of the format
(`tests/schema_cases.py`; what is rightly not kept is listed there in `NOT_KEPT`, with
the reason) and with the examples written another way (`tests/packages.py`). A few fixed
examples by default; `XLSX2TXT_FUZZ_EXAMPLES=500` draws new ones. CI does so for every
push (`.github/workflows/fuzz.yml`): a failure it finds is a bug to fix, with a test of
its own, also when it is older than the change.
`tests/test_libreoffice.py` compares what LibreOffice, an independent reader, sees in
the examples and in random workbooks with what it sees in the restored copies
(`tests/libreoffice.py`); it is skipped without LibreOffice, CI installs it (a newer
version than others may have). LibreOffice reads the same file not always the same way:
only what differs in every attempt counts.
`tests/test_robustness.py` holds what is true of any input: `diff` sees every change
of a model, damaged exports give errors that say where, a failing import leaves the
existing file, files of others are never deleted.
`tests/test_fidelity.py` compares every example with its round-trip directly
through openpyxl, and `tests/test_xml_paths.py` checks that no XML element or
attribute vanishes: make new examples exercise what you add. After
changing the export format or the examples, run `python examples/generate.py`
and commit the result — `tests/test_examples.py` fails otherwise. Never commit
users' own Excel files.

xlsx2txt loads openpyxl without lxml, or switches it to ElementTree when it
was imported first (`xlsx2txt/openpyxl_backend.py`); CI also runs the tests
with lxml installed, both ways (`python -m pytest -p tests.openpyxl_first`).

Python 3.11 or newer is required (`requires-python = ">=3.11"`); CI
(`.github/workflows/tests.yml`) runs the tests on Python 3.11–3.14. Use syntax
available in 3.11 (`list[str]`, `X | None` are fine; no `type X = ...`
statements or other 3.12+ features).

## Workflow

- **Merge your own PRs into `main` automatically** as soon as CI is green on
  the latest commit and there is no merge conflict — do not wait for
  confirmation. If CI fails, fix it first and merge only after it is green.
- Record every user-visible change under `## [Unreleased]` in both
  `CHANGELOG.md` and `CHANGELOG_UK.md`. Before a release, bump `__version__`
  and rename that section to `## [X.Y.Z] - date` in both files: the release
  description is built from it (`scripts/release_notes.py`) and the release
  workflow fails without it.
- The package version lives only in `xlsx2txt/__init__.py` (`__version__`).
- Releases are made from the GitHub web UI (`.github/workflows/release.yml`);
  the release tag must match `__version__`.
- Keep `README.md` and `README_UK.md` in sync when changing documented behavior.
