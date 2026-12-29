# xlsx2txt

[Українською](https://github.com/click0/xlsx2txt/blob/main/README_UK.md)

**Bidirectional converter between Excel (.xlsx/.xlsm) and text-based JSON format with full round-trip support.**

Unlike simple text extractors, xlsx2txt preserves everything — formulas, styles, merged cells, VBA macros — and can fully restore the original Excel file.

## Why?

- 📊 **Git-friendly** — meaningful diffs for Excel files
- 🔄 **Round-trip** — xlsx → text → xlsx without data loss
- 👁️ **Human-readable** — JSON format for easy review
- ✅ **Verifiable** — built-in integrity checks

## Features

| Feature | Status |
|---------|--------|
| Cell values & formulas (incl. array formulas) | ✅ |
| Styles (fonts, fills, borders, alignment, number formats, protection; text typed after an apostrophe, pivot table field buttons) | ✅ |
| Checkboxes in cells (Excel 2024: Insert → Checkbox) | ✅ (`extLst` of the cell's style in `cellStyles.json`, the feature property bag in `parts` of `workbook.json`; `cat` shows `[checkbox]`) |
| Merged cells | ✅ |
| Named ranges (workbook and sheet scope), macro names with their shortcut keys | ✅ |
| Document properties (title, author, tags...; company, manager, hyperlink base) and custom properties | ✅ (`properties`, `extendedProperties` and `customProperties` in `workbook.json`) |
| Comments, with their formatting (the bold author name, fonts, colors) and their boxes (size, place, shown all the time) | ✅ (`comment` of the cell: `text`, `author`, `runs`, `shape`) |
| Hyperlinks | ✅ |
| Column widths / row heights, hidden & outline levels | ✅ |
| Sheet properties: the VBA code name, outline summary rows above or left of their group, automatic page breaks shown or not | ✅ (`properties` in the sheet file) |
| Freeze panes and split windows, the selected cells, scroll position, zoom, gridlines and their color, tab colors, hidden sheets | ✅ (`view` in the sheet file; `otherViews` for the other windows of the workbook) |
| Auto filter, print settings (area, titles, headers/footers, page breaks, printing of comments and errors, copies, paper size), calculation options, sheet and workbook protection (and what a sheet that is not protected allows once it is) | ✅ |
| Named styles (the cell styles gallery, incl. localized "Normal" and changed built-in styles) | ✅ (`data/styles/namedStyles.json`) |
| A color palette of its own (what indexed colors mean), the colors used last in the color pickers | ✅ (`data/styles/colors.json`: `indexed`, `recent`) |
| Custom table and slicer styles, the default style for new tables and pivot tables | ✅ (`data/styles/tableStyles.json`, slicer and timeline styles as the styles' `extLst`; `cat` lists the custom ones) |
| Tables (ListObjects), with their alternative text | ✅ |
| Conditional formatting (incl. rules that switch bold, italic, the fill or borders off) | ✅ |
| Data validation | ✅ |
| VBA macros (.xlsm) | ✅ (binary `vbaProject.bin` preserved, source code in `vba/modules/` for review) |
| Excel 4.0 macro sheets (XLM) | ✅ (a sheet file with `"type": "macrosheet"`: the macros are cells with formulas) |
| Excel 5 dialog sheets | ✅ (a sheet file with `"type": "dialogsheet"`, the dialog's VML drawing in `data/extensions/`; `cat` lists its controls) |
| Rich text (formatted runs inside a cell) | ✅ |
| Phonetic guides (furigana) of Japanese text | ✅ (`phonetic` of the cell: the runs of the reading, their font, type and alignment, and `showPhonetic` of cells, rows and columns that show it; `cat` shows the reading) |
| Images, with their name and alternative text, hyperlink, cropping, outline; SVG icons | ✅ (stored in `data/media/`; `images` in the sheet file: `anchor`, and `pic`, the picture as Excel stores it, with `rels` for its hyperlink and its other pictures: the SVG of an icon, an HD photo) |
| Sheet background picture, pictures in the page header/footer | ✅ (`background` and `headerFooterPictures` in the sheet file, pictures in `data/media/`) |
| Charts, with their name and alternative text, hyperlink, macro | ✅ (chart XML byte for byte + anchor; `frame`, the chart's frame as Excel stores it, when it says more than the default one, with `frameRels` for its hyperlink; chart styles, colors, theme overrides, shapes (with their pictures and links), embedded data and any other part it uses in `data/charts/`; a chart openpyxl cannot read is kept as a shape with its chart) |
| Chart sheets (with their page setup, printer settings, header/footer and its pictures, protection, zoom, tab color, the chart's size, shapes and pictures over the chart; hidden or not) | ✅ (`chartsheets` in `workbook.json`: the chart, `shapes` and the other elements as `xmlElements`) |
| Shapes (text boxes, arrows, connectors, groups) | ✅ (drawing XML in the sheet file) |
| SmartArt diagrams | ✅ (a shape in the sheet file, the diagram's parts in `data/diagrams/`) |
| Form controls (check boxes, lists, buttons…) and ActiveX controls | ✅ (`formControls` in the sheet file, ActiveX parts in `data/embeddings/`) |
| Buttons and other shapes of the legacy drawing without `<controls>` (XlsxWriter, older Excel), camera pictures | ✅ (`vmlShapes` in the sheet file: the VML shapes, pictures in `data/media/`; `cat` shows the macro a button runs) |
| Embedded and linked objects (OLE: Word documents, PDFs… via Insert → Object) | ✅ (`oleObjects` in the sheet file, embedded objects in `data/embeddings/`, linked ones by path) |
| Sparklines, extended conditional formatting and data validation (Excel 2010+) | ✅ (`extensions` in the sheet file) |
| Threaded comments (Excel 365 conversations) | ✅ (`threadedComments` in the sheet file, authors in `workbook.json`) |
| Dynamic array formulas (FILTER, SORT, UNIQUE…) | ✅ (`cm` on the cell, `data/metadata.xml`) |
| Pictures in cells (Place in Cell), rich data types | ✅ (`vm` on the cell, `data/richData/`, pictures in `data/media/`) |
| Workbook options (VBA code name, theme version, updating links, keeping a backup…) and workbook windows (position, size, hidden window, sheet tabs, tab bar width) | ✅ (`settings` and `views` in `workbook.json`) |
| Other sheet and workbook settings openpyxl drops: switched-off error checks, ranges with their own password, custom views, sort state, "open as read-only" recommended… | ✅ (`xmlElements` in the sheet file and `workbook.json`) |
| Pivot tables | ✅ (definition and cache as Excel stores them, as indented XML in `data/pivots/`; a source in another file is in `cacheRels`, the data of cube functions in `pivotCaches` of the workbook) |
| Slicers and timelines | ✅ (`extensions` of the sheet and `workbook.json`, their parts in `data/extensions/`) |
| Printer driver settings | ✅ (`data/printer/`, restored byte for byte) |
| External links to other workbooks, DDE servers and OLE objects | ✅ (as Excel stores them, `externalLinks` of the workbook) |
| Named sheet views (Excel 365) | ✅ (kept as they are in `data/parts/`; the ids of the filters they are of are `filterIds` in the sheet file) |
| Data connections, query tables, Power Query, the data model, XML maps (with the cells mapped to them), custom XML parts, the thumbnail, sensitivity labels, task pane add-ins, shared-workbook revision logs, ribbon customisation (customUI; with macros it goes with the VBA project) | ✅ (kept as they are: `parts` in `workbook.json`, files in `data/parts/`) |
| Office add-ins placed on a sheet (content add-ins) | ✅ (a shape in the sheet file, the add-in's part in `data/diagrams/`) |

## Installation

Requires Python 3.11 or newer.

```bash
pip install xlsx2txt

# with VBA source extraction
pip install "xlsx2txt[vba]"

# or the current main branch from GitHub
pip install git+https://github.com/click0/xlsx2txt.git
```

openpyxl reads and writes with lxml when it is installed; xlsx2txt needs the
standard library's ElementTree, so importing `xlsx2txt` loads openpyxl
without lxml, or switches an openpyxl already imported with it to
ElementTree, for the whole program. Exports are the same either way.

## Quick Start

```bash
# Export Excel to text format
xlsx2txt export report.xlsx ./report/

# Edit JSON files or commit to Git
git add report/
git commit -m "Q1 2025 updates"

# Restore Excel file
xlsx2txt import ./report/ report_new.xlsx

# Verify integrity (checksums + import/export round-trip)
xlsx2txt verify ./report/
xlsx2txt verify ./report/ --against report.xlsx

# Compare two exports and/or Excel files
xlsx2txt diff report.xlsx report_new.xlsx

# Summary of a file or directory
xlsx2txt info report.xlsx
```

## Examples

The [`examples/`](https://github.com/click0/xlsx2txt/tree/main/examples/) directory contains small workbooks for every group of
features together with their exports, e.g. [`examples/02-styles/`](https://github.com/click0/xlsx2txt/tree/main/examples/02-styles/).

## Commands

| Command | Description |
|---------|-------------|
| `export FILE [DIR]` | Export `.xlsx`/`.xlsm` into a directory (default: file name without extension). `--no-cached-values` skips last calculated formula results, `--force` writes into a non-empty foreign directory (its other files stay), `--mode debug` lists written files. |
| `import DIR [FILE]` | Build an Excel file (default: directory name + original extension). Refuses to overwrite an existing file without `--force`, and replaces it only once the new one is complete. |
| `verify DIR` | Checks checksums, internal consistency and that the data survives an import → export round-trip (`--no-roundtrip` to skip). `--against FILE` also compares with an Excel file. Exit code 1 on problems. |
| `diff A B` | Semantic diff of two exports or Excel files (styles are compared by content, not by index). `--ignore-cached` ignores cached formula results. Exit code 1 when different. |
| `info PATH` | Sheets, cell/formula counts, VBA presence and unsupported features. |
| `cat PATH` | Print an Excel file or export as plain text, one line per cell (`--no-styles`, `--no-cached-values`). Used for `git diff`, see below. |

The same operations are available from Python:

```python
from xlsx2txt import export_xlsx, import_dir, verify_dir, load_model, diff_models

export_xlsx("report.xlsx", "report/")
import_dir("report/", "report_new.xlsx")
print(diff_models(load_model("report.xlsx"), load_model("report_new.xlsx")))
```

## Output Structure

```
report/
├── .gitattributes          # Keeps Git from converting line ends
├── manifest.json           # Format version, source file, warnings
├── data/
│   ├── workbook.json       # Properties, sheet order, defined names, epoch, options, windows, comment authors
│   ├── sheets/
│   │   ├── _index.json     # Sheet name -> file name
│   │   └── Sheet1.json     # Cells, formulas, dimensions, merges, rules
│   ├── styles/
│   │   ├── fonts.json
│   │   ├── fills.json
│   │   ├── borders.json
│   │   ├── alignments.json
│   │   ├── protections.json
│   │   ├── cellStyles.json # Combinations referenced by cells ("s")
│   │   ├── namedStyles.json # Named styles other than the default (optional)
│   │   ├── tableStyles.json # Default and custom table styles (optional)
│   │   ├── colors.json     # Color palette of its own, recent colors (optional)
│   │   └── dxfs.json       # Differential formats nothing refers to (optional)
│   ├── theme/theme1.xml    # Workbook theme (theme colors)
│   ├── media/              # Images, named by content hash
│   ├── charts/             # Chart styles, colors, themes, shapes, embedded data
│   ├── pivots/             # Pivot tables and their caches (XML)
│   ├── printer/            # Printer driver settings of sheets (binary)
│   ├── richData/           # Pictures in cells, rich data types (XML)
│   ├── embeddings/         # Embedded objects (OLE), named by content hash
│   ├── diagrams/           # SmartArt diagrams (data, layout, style, colors, drawing), content add-ins
│   ├── extensions/         # Slicers, timelines and their caches
│   ├── parts/              # Data connections, queries, Power Query, data model, XML maps, add-ins, revisions
│   └── metadata.xml        # Cell metadata (dynamic arrays, pictures in cells)
├── vba/                    # VBA project (for .xlsm)
│   ├── xl/vbaProject.bin
│   └── modules/*.bas       # VBA source code (read-only, needs oletools)
└── _verify/                # Verification data
    └── checksums.json
```

Every cell is written on its own line, so Git diffs stay readable:

```json
"cells": {
  "A1": {"v": "Sales Report Q1 2025", "t": "s", "s": 1},
  "B3": {"v": 100, "t": "n"},
  "D3": {"t": "f", "f": "=B3*C3", "v": 999},
  "E3": {"v": "2025-03-14T00:00:00", "t": "d", "s": 3}
}
```

Cell keys: `v` value, `t` type (`s` string, `n` number, `b` boolean,
`rs` rich text, `d` date/time in ISO 8601, `td` duration in seconds, `e` error, `f` formula),
`f` formula, `s` style index in `cellStyles.json` (omitted for the default
style), `link` hyperlink, `comment` comment (`text`, `author` and, for formatted
text, `runs` as in rich text values; if `text` is edited so that it no longer
matches the runs, the plain text is imported; `shape` is the comment's box as
Excel stores it, a VML shape, left out when it is the box openpyxl writes). For formula cells `v` is the last
value calculated by Excel (written back only when the export was not edited).
A cell written by hand needs no `t`: text, numbers, `true`/`false` and
formulas (`{"f": "=B3*C3"}`) are told by the value. A value that is not of its
type is an error. In an empty cell `s` is 0 when it has the default format over that of its row or
column. In `dimensions`, `autoHeight` and `autoWidth` mark sizes that Excel set
itself.

Shapes are listed in the sheet file under `shapes`: `name` and `text` are a
preview for diffs, `xml` is the shape as Excel stores it and is what import
uses — edit the text inside `xml`. `rels` holds what the shape links to (a
hyperlink target, or a picture fill stored in `data/media/`), `layer` the
number of pictures and charts drawn below it (absent when it is on top).
Pictures and charts have a `layer` too when the sheet draws them in another
order than openpyxl writes (by the type of `anchor`: twoCell, oneCell,
absolute, and charts before pictures in each); those added without one go on top.
`"printed": false` and `"locked": false` in an `anchor` are the options
"Print object" and "Locked" switched off.

A print area or print titles given by a formula or a name (not by ranges, which
are in `print`) are in the sheet's `definedNames` under Excel's own names
(`_xlnm.Print_Area`), as are the ranges of advanced filters. A drop-down list
with commas in its items has them in `list`, and in `formula1` the list for
older versions of Excel.

`extensions` keeps the sheet's Excel 2010+ extensions (sparklines, extended
conditional formatting such as negative data bars, drop-down lists from
other sheets) as XML; a conditional formatting rule linked to one has
`extId`. `threadedComments` has one record per comment or reply: `ref` cell,
`personId` (see `persons` in `workbook.json`), `dT` date, `text`, `parentId`
for replies, `done` for resolved threads; `xml` keeps mentions.

A formula cell with `"cm": 1` is a dynamic array formula: it spills over
`fRef` in Excel 365 (without `cm` it is a legacy `{=...}` array formula).
`xmlElements` (in a sheet file and in `workbook.json`) keeps, as XML, the
elements openpyxl has no model for — e.g. `<ignoredErrors>` (switched-off
error checks), `<protectedRanges>`, `<scenarios>` (What-If Analysis >
Scenario Manager), `<customSheetViews>`, `<sortState>`,
`<fileSharing>` — and `extensions` in `workbook.json` the workbook's own
Excel extensions. The font of phonetic guides (`<phoneticPr>`, furigana) is
kept by content as the sheet's `phoneticFont`: its number changes on import. Elements that refer to other parts are in `linkedElements`
with what they refer to: a custom view with its own printer settings (the
file in `data/extensions/`), data consolidated from other workbooks (the
paths of those workbooks).

`autoFilter` is the filtered range, or `{"ref", "xml"}` when the filter has
criteria, colour filters or a sort. Formats that tables, the filter and
pivot tables refer to by number (a bold table header, a colour filter, a
pivot table's own formatting) are stored in the sheet's `dxfs`, so they still
match after import. Formats nothing refers to (left over from deleted rules)
are in `data/styles/dxfs.json`.

## Git integration

Let `git diff` show what changed inside `.xlsx` files, without exporting them:

```bash
echo '*.xlsx diff=xlsx' >> .gitattributes
echo '*.xlsm diff=xlsx' >> .gitattributes
git config diff.xlsx.textconv "xlsx2txt cat"
```

```diff
-B3: 100
+B3: 150
-A4: 'Gadget'
+A4: 'Gadget'  [font bold color FFFF0000]
+A7: 'New row'
```

## Limitations

- A part of a type xlsx2txt does not know is kept as it is when the workbook,
  a sheet or a table links it and does not name it in its XML. The others are
  not exported (e.g. digital signatures, which hold for the original file
  only); `export` and `info` warn about each of them, so nothing is lost
  silently.
- VBA is restored from the binary `vbaProject.bin`. The sources in
  `vba/modules/` are extracted for review and diffs only (install the `vba`
  extra: `pip install xlsx2txt[vba]`); editing them does not change the macros.
- The calculation chain is not kept; Excel recreates it when the file is
  opened.
- Not kept on purpose, because Excel rewrites them on every save and they
  would only add noise to diffs: the Excel build (`fileVersion`), the file's
  local path and revision ids (but those named sheet views refer to).
- A chart is stored as openpyxl understands it (and `export` warns about it)
  only when a part it names is missing from the file; then features openpyxl
  does not know are lost.
- Formulas are not calculated. The last results are written back when the
  export was not edited, else left out; Excel calculates all formulas when
  the restored file is opened, and so does LibreOffice when there are none.
- Strict Open XML workbooks are restored as standard (transitional) ones.
- Some files openpyxl alone cannot open are read anyway: any pivot tables (they
  are not read through openpyxl), empty fills and conditional formatting
  operators the format does not have (LibreOffice), cell styles without a name,
  Hancom Office alternative content in the styles (its fallback is exported;
  `export` says so), cells referring to a cell format the workbook does not
  have (they get the default format, with a warning), numbers that are not
  numbers (`<v>NaN</v>`: read as text, with a warning), cell references that
  are not ones and attributes in another letter case (with a warning), part
  names written with backslashes, sheets outside their folder, XML in another
  encoding than UTF-8. Workbooks openpyxl still cannot read are reported as
  such.
- Workbooks encrypted with a password to open and Excel 97-2003 workbooks
  (`.xls`) are not read: save a copy without the password, or as `.xlsx`,
  in Excel first. `export` says which it is.

## Tests

`pytest -q` runs the tests, among them fuzz tests (with
[Hypothesis](https://hypothesis.readthedocs.io/)):

- **random workbooks** (`tests/test_fuzz.py`: values of every kind, styles, tables, charts, pictures,
  print settings…) must come back unchanged — in the model, in the values openpyxl reads and in the XML,
  where no element or attribute may vanish;
- **broken copies of the examples** must either fail to export with an error, or export to a model that
  imports again, to a file with no fault the broken one did not have;
- **every element and attribute of the file format** (`tests/test_fuzz_format.py`, some 3,600 files made
  from the schema) must still be there after a round trip, also what openpyxl has no model for;
- **the same workbook written another way** (single quotes, prefixes, another order of the relationships,
  UTF-16, part names in another letter case…) must give the same export;
- **LibreOffice** (`tests/test_libreoffice.py`, where it is installed) must see the same in a workbook and in its
  restored copy: the look and content of every cell, rows, columns, rules, names, objects.

They try a few fixed examples by default. With `XLSX2TXT_FUZZ_EXAMPLES=500` they draw new ones, that many per
test; `XLSX2TXT_FUZZ_FAILURES=DIR` keeps the workbook of a failing one. The `fuzz` workflow does so for every push
and pull request (and so before every release), and ten times as long every week and on demand; it attaches the
workbooks that fail to its run.

## Releasing

Releases are made from the GitHub web UI (workflow `.github/workflows/release.yml`):

1. Bump `__version__` in `xlsx2txt/__init__.py` (the package version is read from it), describe the
   version in [CHANGELOG.md](https://github.com/click0/xlsx2txt/blob/main/CHANGELOG.md) and [CHANGELOG_UK.md](https://github.com/click0/xlsx2txt/blob/main/CHANGELOG_UK.md) (section
   `## [X.Y.Z] - date`) and merge to `main`. That section becomes the release description.
2. Either
   - **Actions → release → Run workflow**, enter the version (e.g. `0.1.0`); the workflow runs the tests,
     builds the wheel and sdist, creates the tag `v0.1.0` and a GitHub Release with the files; or
   - **Releases → Draft a new release**, create tag `v0.1.0`, press **Publish**; the workflow runs the tests
     and attaches the built files to that release. Leave the description empty (or use
     "Generate release notes"): it is replaced by the changelog text; a description typed by hand is kept.
3. Optional PyPI publishing (no tokens needed, [trusted publishing](https://docs.pypi.org/trusted-publishers/)):
   - on pypi.org: **Your projects → Publishing → Add a new pending publisher → GitHub**, with
     PyPI project name `xlsx2txt`, owner `click0`, repository `xlsx2txt`, workflow `release.yml`,
     environment `pypi`;
   - then either tick **pypi** when running the workflow, or set the repository variable
     `PUBLISH_TO_PYPI=true` (**Settings → Secrets and variables → Actions → Variables**) so that
     releases published from the Releases page go to PyPI too. The first upload creates the project.

## Comparison

| Tool | Direction | Formulas | Styles | Round-trip |
|------|-----------|----------|--------|------------|
| **xlsx2txt** | ↔️ bidirectional | ✅ | ✅ | ✅ |
| xlsx2csv | → one-way | ❌ | ❌ | ❌ |
| xlsxgrep | → one-way | ❌ | ❌ | ❌ |

## License

BSD 3-Clause License

## Copyright

Copyright (c) 2025-2026, Vladyslav V. Prodan

## Acknowledgments

Inspired by the need for proper Excel version control.
Name used with permission from [@cloudwu](https://github.com/cloudwu/xlsx2txt).
