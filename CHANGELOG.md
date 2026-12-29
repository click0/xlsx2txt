# Changelog

All notable changes to xlsx2txt. The section of a version is used as the
text of its GitHub release (see `scripts/release_notes.py`).
Ukrainian version: [CHANGELOG_UK.md](CHANGELOG_UK.md).

## [Unreleased]

## [0.9.21] - 2026-12-29

### Fixed
- **A chart with a logo or a link in it** (a picture among the shapes drawn
  on the chart, a hyperlink, a part of a type to come) was exported as
  openpyxl reads it, with a warning, and lost what openpyxl does not know. It
  is kept as Excel stores it, with everything it refers to.
- **Excel 4.0 macro sheets** lost what they have besides cells, most of it
  without a warning: buttons and other controls, embedded objects, sparklines
  and extended rules, threaded comments, dynamic arrays, pictures in cells and
  in the header, the background, custom views, protected ranges. They are read
  like worksheets now.
- Shapes and printer settings of dialog sheets are kept.
- An export in which an edit or a merge lost the relationships of a shape,
  chart, picture, link or part, broke the XML of a file in `data/`, or gave a
  part a place outside the workbook, was imported to a file Excel repairs or
  does not open. `import` and `verify` say what is wrong and where.

## [0.9.20] - 2026-12-28

### Fixed
- **Workbooks that name no cell styles** (written by Apache POI and others)
  were restored with openpyxl's font, Calibri, as the font of the style
  Normal: columns and rows are measured with it, and got another size.
- Rows of a sheet without `<sheetFormatPr>` came back 15 points high, not
  as high as the default font asks.
- A workbook of a beta version of Excel 2007 was exported empty, without a
  warning; it is read now.
- A picture that is a link to a file on disk, or has no picture at all, was
  dropped without a warning.
- The list an advanced filter (Data > Advanced) was applied to is kept.
- After a sheet or table was renamed or removed in an export by hand, the
  import failed with "no sheet named..." and did not say where: `verify` and
  `import` name the entry of `parts` in `workbook.json`.

## [0.9.19] - 2026-12-27

### Added
- **Named sheet views** (View > Sheet View in Excel 365) are kept, with the
  ids of the filters they are of (`filterIds` in the sheet file).
- **Shapes and pictures on chart sheets** are kept (`shapes` of the chart
  sheet in `workbook.json`); the pictures were lost without a warning.
  `cat`, `info` and `diff` show them. So are shapes on Excel 4.0 macro sheets.
- Parts of types xlsx2txt does not know are kept as they are when the
  workbook, a sheet or a table links them, instead of being left out with a
  warning.

### Fixed
- A query whose result is not a table (a query table of the sheet itself)
  was lost, and its connection was left with nothing to refresh.
- Leftovers of an editing program (`[trash]`) gave a warning.
- The part of `workbook.json` about chart sheets is checked like the sheet
  files: an error says where it is.

## [0.9.18] - 2026-12-27

### Fixed
- **Files whose XML is written another way than Excel writes it** lost much
  of what xlsx2txt reads itself: with attributes in single quotes or on
  lines of their own, shapes, frames of charts, boxes of comments,
  furigana, slicers and differential formats were missing, mostly without
  a warning. Such files are now read as Excel reads them.
- Files that name their parts in another letter case than the content types
  or relationships do could not be read, or lost their formats.
- A cell that refers to a number format the file does not have got another
  cell's format, and a percentage became a time: it is General, with a warning.
- Rules and validations over whole rows or columns written as `A:C` or `1:3`
  were lost; so was a width of 0 of a column that is not hidden.
- Objects hidden for the whole workbook (Ctrl+6) came back shown.
- A chart sheet without a chart came back with a link to a drawing that is
  not there; of several windows without settings only one was left.
- An infinite number (a margin of `1e309`) made an export that could not be
  imported; a drawing linked twice gave its shapes twice; pivot tables of
  sheets that cannot be read left files nothing refers to; of two tables
  with one id, one gets a new id at export already.

### Changed
- Connections, queries, XML maps and other parts kept as they are come in
  one order in `workbook.parts`: it followed the relationships, which can
  change with every save.

## [0.9.17] - 2026-12-25

### Fixed
- **Links to other workbooks could change their address.** Excel 365 keeps
  two addresses of a linked workbook (on OneDrive or SharePoint, for
  example), and the first one in the file was exported, so formulas of the
  restored workbook read another file. If your exports have external links,
  export them again.
- **Workbooks with links to DDE servers** could not be read, and links to OLE
  objects were lost. All links are now kept as Excel stores them.
- The pictures of a theme were lost while the theme still referred to them,
  and a theme stored under another name than `theme1.xml` (ClosedXML writes
  `theme.xml`) was lost, and the colors of the workbook with it.
- The digital signature of macros was written without what links it to them.
- Views of sheets in the second and further windows of a workbook (zoom,
  frozen panes, selection) were lost: they are `otherViews` of the sheet.
- Charts and pictures of a sheet were lost when its relationships are named
  in another letter case (`Sheet1.xml`, `_rels/sheet1.xml.rels`).
- Custom document properties of types Excel does not offer (`vt:i8`,
  `vt:decimal`…, written by other programs) were lost, and properties linked
  to a cell lost their text.
- Comments without an author got the author "None". Comments with
  `<commentPr>` and gradients with two colors at one position made the
  workbook unreadable.

## [0.9.16] - 2026-12-25

### Fixed
- **Pivot tables lost what openpyxl does not know**: their conditional
  formatting, all filters but the last, the link to source data in another
  workbook, several values of an OLAP cache. Some made the whole workbook
  unreadable (a named range among several sources, calculated items without
  a formula, OLAP groups). They are now kept as Excel stores them, and
  `data/pivots/` no longer has the default values openpyxl added: exporting
  again changes those files once. Older exports are read as before.
- The data of cube functions (pivot caches without a pivot table) was not
  exported: it is kept as `pivotCaches` of the workbook.
- **Workbooks that could not be read**: with columns that show their
  phonetic guides (furigana), a value like `<v>NaN</v>` in a number (some
  programs write it; it is read as text, with a warning), a conditional
  format that refers to a missing format, a custom view of a chart sheet at
  100% zoom. When a workbook still cannot be read, the error says why.
- Whether phonetic guides are shown was lost: `showPhonetic` of cells, rows
  and columns. Guides whose font is missing gave a file that could not be
  read again.
- Lost settings: which conditional formatting rules are a pivot table's
  (`pivot`), input messages switched off for the whole sheet and their place
  (`dataValidationSettings`), borders by the direction of the sheet (`start`,
  `end`), the level of outline styles (`iLevel`).

## [0.9.15] - 2026-12-23

### Fixed
- **Cells written or edited by hand**: a formula without its `=` lost its
  first letter (`B3*C3` became `=3*C3`), one without `"t": "f"` was dropped,
  `"t": "b"` with 1 and errors like `#SPILL!` became other types, a value
  that is no number became text, and cells, rows and columns beyond the last
  ones made a file Excel cannot open. Now `t` may be left out, and what
  cannot be written is an error naming the cell.
- **Values and formulas under merged cells** were lost. Excel keeps them
  (after pasting a merged format, for example), and other formulas use them.
- The alignment of the default cell format was lost: Excel in Chinese,
  Japanese and Korean centers all cells vertically this way, and new or
  empty cells were no longer centered.
- In files where some formats of styles have no name (LibreOffice), cells got
  another named style or none; columns and rows always lost theirs.
- Dates in number formats Excel in Chinese, Japanese, Korean and Thai has
  under a number only came back as plain numbers: kept as `numFmtId`.
- In workbooks with sheets that cannot be read (modules of Excel 95), print
  areas and local names went to other sheets or were lost.
- Restored files had XML the format does not allow: a color scale or data bar
  with a formula in the wrong order, the members chosen in OLAP pivot tables
  (all but the last level were lost too), an attribute of Strict workbooks.
- `import` and `verify` report sheet names Excel does not take (over 31
  characters...).
- Text over 32,767 characters (other programs allow it) was cut without a
  word: it is kept, and `export` warns that Excel does not take it.

## [0.9.14] - 2026-12-23

### Fixed
- **Formulas filled down or across** (shared formulas) were exported wrong
  when they had a reference like `B2:OFFSET(…)` or `A1:INDEX(…)`: its first
  cell stayed that of the first formula. Names of a sheet or another
  workbook lost it (`Sheet1!Rate` became `Rate`), names like `XYZ1` were
  taken for cells, and a formula openpyxl cannot split into tokens made the
  whole file unreadable. If your exports have such formulas, export them again.
- **Print areas and titles given by a formula or a name**
  (`OFFSET(Sheet1!$A$1,0,0,…)`) came back as nonsense (`$OFF:$OFF,$SET:$SET`),
  those with `#REF!` vanished, and several areas were printed in another
  order. Such ones are kept in `definedNames` of the sheet as they are.
- With a chart sheet before a worksheet, the print area, print titles,
  filter and local names of the worksheet went to another sheet, and the
  file could not be exported again.
- Pivot tables lost repeated item labels, values shown as a percentage of
  the parent, a rank or a running total, and other Excel 2010+ options of
  fields; those on OLAP cubes with member properties came back invalid.
- A drop-down list with commas in its items (`small,"2,5 cm",large`) lost
  all of its items: it is kept as `list`.
- A sheet with custom views took the filter, page setup, margins and header
  of the last view for its own.
- The ranges of advanced filters (`_xlnm.Criteria`, `_xlnm.Extract`) were
  lost; a name called just `Criteria` or `Extract` was renamed.
- Printing without gridlines (`gridLinesSet="0"`) came back with them.
- A workbook saved on a chart sheet opened on the first worksheet: the chart
  sheet has `active` now. A chart sheet without a chart or with a name of its
  own could not be read.
- Numbers of pivot caches and filters lost their 17th digit.

### Added
- A warning about pivot caches without a pivot table (the data of cube
  functions), which are not exported.

## [0.9.13] - 2026-12-23

### Fixed
- Charts of a sheet changed places when their anchors were of different
  kinds (one moves and sizes with its cells, another only moves): each came
  back where the other one was.
- Pictures and charts lying over each other came back in another order,
  charts first: a picture under a chart then covered it. Their order is kept
  as `layer`, written only when it is not the one openpyxl writes. Shapes
  between them are put back in the right place too.
- Charts lost their name (every one came back as `Chart 1`, `Chart 2`…, so
  macros did not find it), alternative text, hyperlink, macro and locks: the
  frame of such a chart is kept as `frame`, in chart sheets too.
- "Print object" and "Locked" switched off for a picture or chart came back
  switched on: kept as `printed` and `locked` in the `anchor`.
- README, limitations: the selected cell and the windows of a workbook are
  kept, though it said they are not.

## [0.9.12] - 2026-12-22

### Changed
- The package is prepared for PyPI: the README installs it with
  `pip install xlsx2txt`, and its development status is Beta instead of
  Pre-Alpha. The converter itself works as in 0.9.11.

## [0.9.11] - 2026-12-21

### Fixed
- Restored workbooks showed 0 for every formula in LibreOffice, and nothing
  in programs that do not calculate (pandas): the last results of formulas
  were exported but not written back, while openpyxl's name for itself
  ("Microsoft Excel Compatible") made LibreOffice expect them. `import` now
  writes them when the export was not edited (by its checksums); else the
  file says it is of `xlsx2txt`, and LibreOffice calculates. Excel
  calculates either way.
- Every row with a height came back with one set by hand, so Excel no longer
  adapted it to the text: 210 of 2246 test files. Such heights and column
  widths are now marked `autoHeight` and `autoWidth`; columns without a
  width no longer get 13; `thickTop` and `thickBot` of rows are kept.
- An empty cell or a row with the default format in a formatted column took
  on the column's format; it is now exported (`"s": 0`).
- Text of nothing but spaces or line breaks was dropped by Excel: "Red
  Green" with a space of its own between two formatted words became
  "RedGreen" (46 test files). Spaces at the ends of formulas, headers, names
  and threaded comments are kept too.
- Charts looked different in LibreOffice (data labels and tick marks that
  were not there), which goes by the version of Excel that saved the file:
  it is now kept (`application` and `appVersion` in `extendedProperties`).
- Cells lost the marks of what is their own format and not their style's
  (`applyFont`...): changing a style in Excel could change them, and
  LibreOffice drew borders of pivot tables differently. Named styles keep
  what they do not include (`excludes`: Percent is a number format only).
- An empty formula of a conditional format became the formula "None".
- Templates (`.xltx`, `.xltm`) were restored with the type of a workbook, and
  a workbook without macros as `.xlsm` with that of an `.xlsx`: Excel does
  not open such files. Importing a workbook with macros as `.xlsx` is now an
  error that says to use `.xlsm`.
- Git on Windows converted the line ends of an export: `verify` found every
  file modified, and parts kept byte for byte changed. `export` now writes a
  `.gitattributes` that prevents it (unless there is one), and `verify` says
  when only line ends differ.

## [0.9.10] - 2026-12-21

### Changed
- Numbers in restored files are written in the shortest text that gives
  them back (a column width of 9.567768 was written 9.567767999999999,
  which is the same number). Restored files are a little smaller and
  their XML reads closer to the original.
- Files with many links to other workbooks, pivot tables on many sheets or
  thousands of named styles are much faster: openpyxl read the whole
  workbook part fifteen times per export (to find the names of sheets) and
  every pivot cache again for each sheet, and compared each new style with
  all the others. Test files went from 35 to 2.4 seconds (export) and from
  26 to 3.8 (import).

### Fixed
- Sheets some tools store outside their folder (`xl/sheet1.xml` instead
  of `xl/worksheets/sheet1.xml`) lost their controls, shapes, extensions,
  threaded comments, pictures in cells and more: xlsx2txt looked for them
  by path. They are now read as if they were in their folder. XML parts
  of the workbook in another encoding than UTF-8 (ISO-8859-1, UTF-16) made
  the export fail; they are converted first. Found on a test file
  (LibreOffice); every example with its sheets moved out exports the same.
- The ranges of a data validation or a conditional format came back
  sorted (`M7 J7 D7` as `D7 J7 M7`): openpyxl keeps them in a set. Their
  order is now kept in the export and written back. Example 02 has a data
  validation over ranges out of order; found on 13 test files.
- With lxml installed (as it often is, e.g. with pandas), openpyxl reads
  and writes through it, and xlsx2txt lost parts of workbooks: comment
  boxes and formatting, sheet elements, pictures as stored, chart sheet
  settings, the last results of formulas and more (22 tests failed).
  The same file also exported differently (`<x/>` or `<x />` in the model)
  depending on whether lxml was installed. xlsx2txt now loads openpyxl
  without lxml, and switches an openpyxl already imported with it to
  ElementTree, so exports are the same either way. CI also runs the tests
  with lxml and defusedxml installed, with openpyxl imported before
  xlsx2txt or after.
- Exporting into a directory of another program deleted its `data` and
  `vba` folders: any `manifest.json` (a web app's, a browser extension's)
  made it count as an earlier export. Only a manifest of xlsx2txt does now,
  and `--force` leaves the files of others in place.
- A failing `import --force` left a half-built workbook in place of the
  existing one: the file is now replaced only once the new one is complete.
- An XML fragment broken by hand or by a merge was written into the
  workbook, which Excel then could not open, and `import` said it was done;
  it now names the part and the error.
- Carriage returns in texts (`&#13;`, which ClosedXML, EPPlus and others
  write) came back as line feeds in cells, formulas, comments, headers and
  document properties, and a text that looks like an escape
  (`_x005F_x0041_`, shown as `_x0041_`) came back as the character it
  names.
- `diff` said "No differences" when only the contents of `data/parts` or
  `data/extensions` (connections, queries, custom XML, slicers) or the kind
  of a shape's link had changed.
- Damaged exports (a value of the wrong type after a merge, a missing key)
  made `import`, `verify`, `cat`, `diff` and `info` stop with a Python
  traceback: they now say which file, sheet and cell is wrong
  (`data/sheets/Sales.json: cells.B2: expected an object, found 5`).
- Two sheets whose names differ only in the Unicode form of an accent got
  file names that are the same file on macOS.
- `verify` reported a difference for a workbook whose first sheet is hidden
  and that names no active sheet, and for a column with the default format.

## [0.9.9] - 2026-12-21

### Added
- Fuzz tests (`tests/test_fuzz.py`, with Hypothesis): random workbooks
  (values of every kind, rich text, styles, merged cells, comments,
  tables, charts, pictures, conditional formatting, print settings,
  outlines, hidden sheets and more) must come back unchanged through
  export, the directory and import, with no XML element or attribute
  vanishing; broken copies of the examples (values and attributes changed
  or removed, elements dropped or doubled, parts missing or cut short)
  must either fail to export with an error or export to a model that
  imports again. `XLSX2TXT_FUZZ_EXAMPLES` sets how many examples to try;
  the `fuzz` workflow runs 2000 every week and on demand.

### Changed
- Exporting is about four times faster on large sheets: the last results
  of formulas were read by loading the workbook a second time, and the
  sheet's XML was scanned cell by cell to find the elements around the
  cells. A sheet of 220,000 cells now exports in about 5 seconds instead
  of 21.

### Fixed
- Document properties in `docProps/app.xml` (File > Info > Properties: the
  company, the manager, the hyperlink base relative links start from, the
  template) were dropped: openpyxl writes that part anew without them. They
  are now kept as `extendedProperties` in `workbook.json` and written back.
  Example 06 has a manager, a company and a hyperlink base; found on 263
  test files with a company, 3 with a manager.
- The alternative text of tables (Table Design > Alt Text: a title and a
  description for screen readers) was dropped: it is an extension of the
  table (`<extLst>`), which openpyxl does not read. The table's `<extLst>` is
  now kept at the end of its XML in the sheet file and written back. Example
  03 has a table with alternative text; found on 7 test files (LibreOffice).
- Two flags of cell formats were dropped: text typed after an apostrophe
  (`'00123`: a number kept as text, `quotePrefix`) and the button of a pivot
  table field on its header cell (`pivotButton`). They are now kept as
  `quotePrefix` and `pivotButton` in `cellStyles.json`; `cat` shows them.
  Examples 02 and 07 have one each; found on 35 and 128 test files.
- Hidden chart sheets came back visible: openpyxl reads whether a sheet is
  hidden for worksheets only. The state of a chart sheet is now read from
  the workbook part. Example 04 has a hidden chart sheet; found on one test
  file (XlsxWriter).
- The chart of a chart sheet lost its size (used when it is not zoomed to
  fit the window): openpyxl gives it an empty anchor when it reads and when
  it writes, so it was written 0 × 0. The anchor stored in the drawing is
  now exported and written back. Example 04 has a chart sheet with the size
  Excel stores; found on 31 test files.
- Formats of conditional formatting rules (and of tables and pivot tables)
  that switch something off — bold or italic off, no underline, no fill, no
  border (also a border side without a style) —
  were written as if they changed nothing, and "no fill" became a solid
  fill: openpyxl reads `patternType="none"` as no pattern (solid in such a
  format) and writes nothing for False. These formats are now kept as XML
  (`xml` in the format) and written back as they were. Example 02 has a
  rule that switches bold and the fill off; found on 52 test files.
- The formatting of pivot tables (cells formatted in a pivot table: a
  green grand total, bold subtotals...) pointed at the wrong formats after
  import, or at formats that did not exist: a pivot table refers to its
  formats by number, and the numbers change on import. These formats are
  now stored in the sheet's `dxfs` like those of tables and renumbered;
  `diff` compares them by content. Example 07 has a green grand total row;
  found on all 40 test files with formatted pivot tables.
- The font of phonetic guides (furigana, `<phoneticPr fontId>`) pointed at
  another font after import, or at a font the file did not have: it names a
  font of the styles part by number, and the numbers change on import. The
  font is now kept by content as the sheet's `phoneticFont` and its new
  number written back. Example 06 has phonetic guides in Yu Gothic; found on
  147 test files, 96 of which were affected.
- Phonetic guides (furigana) of Japanese text were dropped without a
  warning: the reading Excel shows above the text and the PHONETIC function
  returns (`<rPh>` runs and `<phoneticPr>` of a string). openpyxl reads
  strings as text. They are now kept as the cell's `phonetic` (the runs,
  their font by content, type and alignment) and written back into the
  cell's text; `cat` shows the reading. Strings that only repeat the sheet's
  own settings (Excel writes them on every Japanese string) are left alone.
  Example 05 has a place name with its reading and a PHONETIC formula;
  found on 5 test files with furigana.
- Differential formats nothing refers to (left over from deleted
  conditional formatting rules, or second copies of a format) were dropped:
  openpyxl writes the ones in use only. They are now kept in the optional
  `data/styles/dxfs.json` and written after the others, so references
  cannot land on them. Example 02 has one; found on 50 test files.
- Workbooks with an attribute openpyxl cannot take could not be exported at
  all: a name it does not know (generators add their own, e.g.
  `ZMIENNA_contentFontsCount` on a cell format) or a value its model refuses
  (a sheet state "show", a color "FED+", an indent "three"). Excel repairs
  such files. In styles, the workbook and the worksheets the attribute is
  now dropped with a warning in the manifest, and the rest is exported;
  drawings, charts and pivot tables keep their own handling. Found on 4
  test files that failed before (ClosedXML, LibreOffice, Apache POI).
- Numbers with a date format came back changed when a date could not hold
  them: openpyxl reads them as dates to the millisecond, so a finer
  fraction changed (45000.123456789 became 45000.12345679398), a tiny
  number became 0, and a number outside the dates (Excel shows #####)
  became a #VALUE! error. Such numbers are now exported as numbers (with
  their date format); numbers a date gives back to Excel's precision stay
  dates. Found by the new fuzz tests.
- A conditional formatting threshold given by a formula or a name
  (`<cfvo val="TotalMonthlyIncome">`) made openpyxl drop the whole rule:
  it took numbers only. Such thresholds are now kept. Found on one test
  file (Apache POI).
- A sheet whose part is missing or cannot be read was left out without a
  word: openpyxl skips it. It is now reported in the manifest, and a model
  left with no sheet, or with only hidden ones, is refused by `import` and
  `verify` with a clear error instead of a crash in openpyxl. Found by the
  fuzz tests.
- Broken files made xlsx2txt crash instead of reporting them, or exported
  to a model that could not be imported (found by the fuzz tests): a
  relationship without an id (charts, pictures in cells, ActiveX
  controls, SmartArt pictures), a cell format given by something other
  than a number, a comment by an author the file does not list, a cell
  outside the sheet (A0, left out with a warning, as Excel does), a value
  openpyxl refuses when the model is imported (now an error `import`
  reports, e.g. an infinite number in a pivot cache).
- Merged cells lost their own formats: openpyxl replaced every cell of a
  merged range but the top left one with an unformatted cell, then gave the
  edges the borders of the top left cell and all of them its protection.
  Excel keeps the format of each cell of a merged range (the fill and
  borders of the cells under it), and these are now kept. A range over a
  whole column also made a million cells: a test file with one
  (ClosedXML) took five minutes to export and gave a model of a million
  cells; it now takes seconds.
- Files Excel opens (repairing them) that xlsx2txt could not read: a cell
  reference that is not one (`r="B"`, `r="1_1"`: the cell takes its place
  after the one before, as Excel does, with a warning), a boolean written
  `true` or `false`, a link to another workbook without cached values
  (an empty `<sheetDataSet/>`), an attribute in another letter case
  (`builtInId`: read under its name, with a warning), part names written
  with backslashes or `[content_types].xml` in lower case. Found on 7 test
  files (Apache POI, LibreOffice).
- A file that is not an Open XML workbook gave "File is not a zip file":
  xlsx2txt now says whether it is encrypted with a password to open (and
  how to save a copy without it), an Excel 97-2003 workbook, or not an
  Excel file at all.
- A sheet with many merged ranges took hours to import (openpyxl checked
  each range against all the others) and long to export; the top left cell
  of a merged range was also given the right and bottom borders of the
  bottom right one when read. Found on a test file with 50,000 merged
  ranges (Apache POI): it now round-trips in seconds.

## [0.9.8] - 2026-12-08

### Added
- Checkboxes in cells (Excel 2024: Insert → Checkbox). A checkbox is a cell
  format with an extension (`<xf><extLst>`) pointing to
  `xl/featurePropertyBag`; a table column of checkboxes has one on its
  differential format. openpyxl dropped both, and the part, silently: the
  checkboxes became plain TRUE/FALSE cells. The extension is now kept on the
  cell's style in `cellStyles.json` (`extLst`, written back byte for byte)
  and on differential formats; the part is kept with the workbook's `parts`.
  `cat` shows `[checkbox]` and `diff` reports a checkbox added or removed.
  Example 02 has a column of checkboxes; checked on XlsxWriter's test files
  with checkboxes, which Excel saved.

### Fixed
- A workbook whose cells, rows or columns refer to a cell format it does not
  have (`s="384"` with 100 formats; seen in a file from LibreOffice) could not
  be exported: openpyxl failed with an IndexError. Those cells get the
  default format and `export` warns about it.
- BMP and TIFF pictures were imported as PNG data under their own name
  (`image1.bmp`): openpyxl converts every format but GIF, JPEG and PNG. They
  are now written as they were. Found on XlsxWriter's test files, which
  Excel saved.
- A print area of whole rows or columns (`Sheet1!$1:$3`, `Sheet1!$A:$C`) was
  dropped with an openpyxl warning: openpyxl reads ranges of cells only. It
  is now exported and written back as whole rows or columns, as Excel writes
  it. Example 06 prints whole columns; found on XlsxWriter's test files.
- Ribbon customisation (`customUI/customUI.xml`, `customUI14.xml`, with
  their pictures) of a workbook without macros was dropped with a warning:
  only macro-enabled workbooks kept it, with the VBA project. It is now kept
  with the workbook's `parts`. Example 06 has a ribbon tab with built-in
  commands; found on XlsxWriter's test files.
- In a macro-enabled workbook, the Office 2010 ribbon customisation
  (`customUI14.xml`) lost its relationship on import, so Excel did not show
  it: openpyxl keeps only the relationship of `customUI.xml`. And after a
  round-trip the package relationships kept with the VBA project
  (`vba/_rels/.rels`) were reported as changed; only the ribbon
  relationships in it are compared now.
- Chart sheets kept only their chart: their page setup and margins,
  printer settings, header/footer (and the pictures in it, with a warning),
  protection, zoom, tab color and background were dropped, and the import
  added "zoom to fit". They are now kept as XML fragments (`xmlElements` of
  the chart sheet in `workbook.json`) and written back in place of what
  openpyxl writes; the printer settings, background and header/footer
  pictures as for worksheets. Example 04's chart sheet has its own tab
  color, zoom, page setup and footer; found on XlsxWriter's test files.
- Custom table styles (Format as Table → New Table Style) were dropped
  without a warning, so a table using one lost its look, and the workbook's
  default style for new tables and pivot tables went back to openpyxl's.
  They are now kept in `data/styles/tableStyles.json`, each element of a
  custom style with its formatting; `cat` lists the custom styles and
  `diff` compares them. Example 03's budget table has a custom style; checked
  on the 19 test files with custom table styles (Apache POI, ClosedXML).
- Custom slicer and timeline styles were dropped with the extensions of
  the styles part (`<styleSheet><extLst>`: the slicer elements and their
  formats; the table style part of a custom slicer style is kept with the
  table styles above). The extensions are now kept as they are in
  `tableStyles.json` (`extLst`) when they hold more than the defaults Excel
  writes in every file. Example 07's slicer has a custom style.
- Workbook options (`<workbookPr>`) other than the 1904 date system were
  dropped: the VBA code name of the workbook (`ThisWorkbook`), the theme
  version, "update links", "keep a backup", "remove personal information",
  picture compression… openpyxl writes only the code name, and xlsx2txt did
  not export it. So were the workbook windows (`<bookViews>`): their
  position and size, a hidden window, hidden sheet tabs or scroll bars, the
  width of the tab bar. They are now kept as `settings` and `views` in
  `workbook.json`. Example 06 has its own options and window; found on most
  test files (Apache POI, ClosedXML, LibreOffice).
- Frozen panes came back frozen at the wrong place when the sheet was
  scrolled: openpyxl reports the top left cell of the scrolled pane as the
  frozen cell, so a header row frozen with the sheet scrolled to row 7 came
  back as six frozen rows. A window split in panes (not frozen) came back
  frozen. The frozen cell is now worked out from the size of the frozen
  panes, and the panes are kept as they are when they differ from what
  freezing makes (`pane` in the sheet's `view`). The selected cells (the
  active cell) went back to A1, and the cell scrolled to the top left, the
  gridline color, the zoom of the other views and "protect window" were
  dropped: they are now kept in `view` as well (`selection`, `topLeftCell`,
  `colorId`...). Examples 01 and 06 have a scrolled sheet with frozen panes,
  a selected cell, red gridlines and a split window; found on 19 sheets with
  scrolled frozen panes and 8 split windows in the test files.
- Sheet properties (`<sheetPr>`) were dropped: the sheet's VBA code name,
  "summary rows below detail" and "summary columns right of detail" turned
  off (openpyxl wrote them back on, so the outline buttons moved to the
  other side of each group), automatic page breaks hidden, conditional
  formats not calculated, the sheet marked as filtered. They are now kept
  as `properties` in the sheet file. Example 01's group has its summary row
  above it, example 06's sheet has a code name; found on 171 test files.
- Page setup: where comments are printed (at the end, as displayed), how
  cell errors are printed (blank, dashes, #N/A), the number of copies, a
  custom paper size and "use printer defaults" were dropped. So were
  calculation options other than the mode, iterations and reference style:
  "precision as displayed", multi-threaded calculation, "recalculate before
  saving". They are now kept in the sheet's `pageSetup` and the workbook's
  `calculation`. Examples 03 and 06 use some of them.
- Comments lost their formatting: openpyxl keeps only the text, so the
  author's name Excel writes in bold at the start of every comment, the
  fonts, sizes and colors were dropped. The formatted runs are now kept
  in the cell's `comment` as `runs` (as in rich text values) and written
  back; when `text` is edited so it no longer matches them, the plain text
  is imported. Example 03 has a formatted comment; the 2553 formatted runs
  of the comments in the test files all come back.
- The boxes of comments were replaced by openpyxl's: a hidden box of its own
  size next to the cell. Comments shown all the time (Show/Hide Comment)
  came back hidden, and the size, place, fill and text alignment of the
  boxes were dropped. The box (the comment's VML shape) is now kept as the
  comment's `shape` and written back as it was; it follows the comment when
  the comment is moved to another cell, and is left out when it is the box
  openpyxl writes anyway. Example 03 has a comment always shown in a green
  box.
- Cells mapped one by one to an XML map (Developer > Source: the part
  `xl/tables/tableSingleCells`, linked from the sheet) were dropped without
  a warning, while the map itself was kept. The part is now kept with its
  sheet (`sheet:<name>` in the `parts` of `workbook.json`). Example 06 has an
  XML map with two cells mapped to it; found on 15 test files (Apache POI).
- Pictures were written back in a frame of openpyxl's: their name and
  alternative text, hyperlink (Insert > Link on a picture), cropping,
  outline, rotation, locks and effects were dropped without a warning. The
  picture as stored (its `pic` element) is now kept with the image in the
  sheet file, with `rels` for its hyperlink and the other pictures it uses
  (the SVG of an icon, an HD photo; in `data/media/`), and written back in
  place of openpyxl's frame; pictures that are openpyxl's frame anyway are
  left as they were. Example 04 has a picture with alternative text, a
  hyperlink, cropping and an outline, and an SVG icon; all 331 pictures in
  the test files come back as they were.
- A workbook's own color palette (`<indexedColors>`) was replaced by
  openpyxl's, so cells, fonts and borders with an indexed color came back
  in other colors; the colors used last in the color pickers
  (`<mruColors>`) were dropped. Both are now kept in
  `data/styles/colors.json` (`indexed`, `recent`) and written back. Example 02
  has a palette of its own and recent colors; found on 30 test files with
  their own palette (Apache POI, LibreOffice, ClosedXML) and 31 with recent
  colors.
- Buttons written as shapes of the legacy drawing only, without
  `<controls>` (XlsxWriter writes them so, and so did older Excel; the button
  runs a macro), and camera pictures (a live picture of a range) were
  dropped without a warning. They are now kept as `vmlShapes` in the sheet
  file (the VML shapes, their pictures in `data/media/`) and written back
  into the sheet's legacy drawing, next to the comments' boxes; `cat` shows
  the macro a button runs. Example 11 has a button running its macro; found
  on 9 test files with buttons (XlsxWriter, Apache POI) and one with camera
  pictures (LibreOffice).
- What-If scenarios (Data > What-If Analysis > Scenario Manager: named
  sets of values for input cells) were dropped without a warning. They are
  now kept with the sheet's `xmlElements`. Example 06 has two scenarios;
  found on 3 test files (LibreOffice, ClosedXML).
- What a sheet that is not protected allows (Review > Protect Sheet: the
  actions users may take once it is; Excel keeps them after the protection
  is removed) was dropped: openpyxl writes `<sheetProtection>` only for
  protected sheets. It is now exported as the sheet's `protection` with
  `"sheet": false` and written back. Example 06 has a sheet allowing rows
  to be added and deleted; found on 13 test files (Apache POI, LibreOffice).
- Built-in cell styles changed in Excel (Home > Cell Styles > Modify) lost
  their mark (`customBuiltin`): openpyxl drops it when it reads and writes
  the styles. It is now kept as `customBuiltin` in `namedStyles.json` and
  written back. Example 02 has Heading 1 in green; found on 63 test files.

## [0.9.7] - 2026-12-05

### Changed
- Pivot cache files (`data/pivots/pivotCacheN.xml`) no longer carry the
  relationship id of their records (`r:id`): openpyxl sets it on import, and
  a cache saved without one changed after a round-trip. Exports made by
  earlier versions still verify and import as before.

### Fixed
- Custom views with their own printer settings (`<customSheetViews>` with
  `<pageSetup r:id>`) and data consolidated from other workbooks
  (`<dataConsolidate>` with `<dataRef r:id>`) were dropped with a warning.
  They are kept in the sheet's `linkedElements` with the printer settings
  (`data/extensions/`) or the paths of the workbooks. `cat` shows those
  paths. Example 06 has both; checked on the test files with them
  (ClosedXML, Open-XML-SDK).
- A sheet whose custom view had its own printer settings could be exported
  with the view's settings as its own: the sheet's settings are now the ones
  its `<pageSetup>` refers to.
- A chart with its own theme colors (a theme override,
  `xl/theme/themeOverrideN.xml`) was exported as openpyxl reads it, with a
  warning, and lost what openpyxl does not know. The chart is now kept as
  stored, with its theme override in `data/charts/`. Example 04 has one;
  checked on the test files with them (Apache POI, Open-XML-SDK).
- A picture in a group of shapes was written twice on import: openpyxl
  also read it as a picture of its own. It is now kept with the group only.
- An empty formula (`<f/>`, as LibreOffice writes in spilled ranges) was
  imported as the text "=".
- The text of a threaded comment written with `xml:space="preserve"` was not
  read (it stayed in the comment's `xml` only).
- A date written as text (`t="d"`, as in Strict Open XML files) changed from
  `1990-01-01` to `1990-01-01T00:00:00` after import; it is now exported as
  the date and time it is, like any other date.
- A JPEG picture stored under a `.png` name changed its name after import:
  its file in `data/media/` now has the extension of its format.
- `diff` and `verify` reported an extension referring to a part (such as
  the Google Sheets workbook data) as changed after import: only the
  relationship id had changed.
- Workbooks openpyxl could not open at all are exported (9 of the 24
  unreadable test files):
  - pivot caches with items grouped by hand (`<fieldGroup><discretePr>`)
    or consolidating ranges with page fields (`<pages><page>`): openpyxl
    3.1 failed on them; they are now read and written back as they were;
  - empty fills (`<fill/>`, LibreOffice) are read as no fill;
  - a conditional formatting rule with an operator the format does not
    have (`operator="expression"`, LibreOffice): the operator is dropped
    with a warning;
  - a cell style without a name (the name is optional) is named after its
    built-in style ("Normal" and so on);
  - alternative content in the styles (`mc:AlternateContent`, Hancom
    Office): its fallback is exported, with a warning.

## [0.9.6] - 2026-12-04

### Added
- Excel 5 dialog sheets are kept: openpyxl read them as worksheets, dropped
  the dialog (a VML drawing) and wrote an ordinary worksheet back. The sheet
  file says `"type": "dialogsheet"`, the dialog's drawing is kept as it is
  (`linkedElements`, `data/extensions/`), the import restores the dialog
  sheet. `cat` lists the dialog's controls and their texts. Example 11 has
  one; checked on the two test files with dialog sheets (ClosedXML,
  Open-XML-SDK).
- Sheet views keep "Show outline symbols" (`showOutlineSymbols`).
- Excel 4.0 macro sheets are kept: openpyxl read them as worksheets and
  wrote them back as such (the macros no longer ran, and a warning named the
  part as unknown). The sheet file says `"type": "macrosheet"` (or
  `"intlMacrosheet"`), the macros are its cells; on import the sheet becomes
  a macro sheet again. Example 11 (`.xlsm`) has one.
- A macro-enabled workbook without VBA stays macro-enabled
  (`"macroEnabled": true` in `workbook.json`).
- Defined names keep what makes them macros (`xlm`, `function`,
  `vbProcedure`, `functionGroupId`), their shortcut key and the texts shown
  in Excel's dialogs (`description`, `help`, `statusBar`, `customMenu`).
- Sheet views keep "Show formulas" (`showFormulas`).

### Fixed
- Shapes with a hyperlink to a place in the workbook (`#Sheet1!A1`) were not
  exported ("shape(s) with unsupported links"): the link is kept. Found in
  three of the test files (POI, ClosedXML), one with such a button on each of
  its 19 sheets. Example 08 has one.
- Page headers and footers openpyxl cannot parse (text before the first
  section code, such as `Page &P of &N`, or an empty section, such as `&C`)
  were dropped with a warning; openpyxl also rewrote the others. They are
  now read from the file and written back as they are, empty parts included
  (9 test files).
- Drawings openpyxl cannot read (a shape setting it does not know) lost
  their pictures; they are now kept with the shapes. The warning that the
  drawing's pictures and charts were lost, and openpyxl's own about
  DrawingML, no longer appear when nothing is lost: in the four test files
  concerned all shapes were kept already.
- Charts openpyxl cannot read (it drops them with "Unable to read chart")
  are kept: the chart's frame is a shape whose relationship names the chart,
  kept byte for byte in `data/charts/` with the parts it uses; so are the
  charts of a drawing openpyxl cannot read. `cat` marks them. Two test files
  had such charts. The other charts of the sheet are no longer matched with
  the wrong chart XML when openpyxl skips one.

## [0.9.5] - 2026-12-03

### Added
- Office add-ins are kept: add-ins in a task pane with the package's parts
  (`parts` in `workbook.json`, `data/parts/`), add-ins placed on a sheet as
  shapes with their part in `data/diagrams/` and the picture shown by
  applications without them. `cat` marks them. Examples 06 and 08 have one.
- Shared-workbook revision logs (revision headers, logs, user names) are kept
  as they are with the workbook's parts. Checked with the add-ins on the 9
  workbooks that have them in the POI, ClosedXML and Open-XML-SDK test files:
  parts restored byte for byte, no warning, no difference after a round-trip.
- Kept parts keep the relationship ids they use to name the parts they link
  (a revision header names its log by it).
- Sensitivity labels (Microsoft Purview, `docMetadata/LabelInfo.xml`) are
  kept as they are with the package's parts.

### Fixed
- Document properties stored elsewhere than `docProps/core.xml` (System.IO.
  Packaging, used by ClosedXML and others, writes them to
  `package/services/metadata/core-properties/*.psmdcp`) were lost with an
  "unknown part" warning; 161 of the test files have them. Dates with
  fractions of a second are exported in whole seconds, as they are restored.
- Pivot caches stored outside `xl/` (ClosedXML) were reported as unknown
  parts although they are exported with the pivot tables.

## [0.9.4] - 2026-12-03

### Added
- Data connections, query tables, Power Query (custom XML parts), the data
  model (Power Pivot), XML maps, sheet custom properties and the workbook's
  thumbnail are kept as they are: `parts` in `workbook.json` lists them by
  owner (package, workbook, table) with everything they link, the files go
  to `data/parts/` byte for byte. They were dropped with a warning before.
  Checked on the 71 workbooks of the POI, ClosedXML, LibreOffice and
  Open-XML-SDK test files that have them. Example 06 has a web query.
- The cell metadata of CUBE functions is kept.
- SmartArt diagrams are kept: the diagram's frame is a shape in the sheet
  file, its data, layout, style, colors and the drawing Office caches for it
  go to `data/diagrams/` byte for byte, pictures to `data/media/`. `cat`
  shows the diagram's text. They were dropped with a warning before.
- Slicers and timelines are kept: the sheet and workbook extensions that
  list them keep the parts they refer to (`data/extensions/`, byte for
  byte), the frames in the drawing are kept with the shapes. They were
  dropped with a warning before. Example 07 has a slicer on both pivot
  tables of the shared cache.
- ActiveX controls are kept with the form controls: `formControls` names
  each control's part and its binary data (`data/embeddings/`), its picture
  and the VML shape showing it (`rels`, `vmlRels`); controls grouped in the
  VML drawing are kept as a group. Checked on the five workbooks with
  ActiveX controls in the POI, ClosedXML, LibreOffice and Open-XML-SDK
  test files. Example 08 has an ActiveX check box.
- Linked OLE objects (Insert → Object → Link to file) are kept with the
  embedded ones: `oleObjects` keeps the path of the linked file. `cat`
  shows it.

### Fixed
- The Excel 2010+ settings of pivot tables and caches (their `<extLst>`,
  e.g. the cache id slicers refer to) were dropped.
- openpyxl wrote a copy of a pivot cache shared by several pivot tables for
  each of them; the tables now use the one cache again.
- Sheet ids (`sheetId`, which slicers and some formulas refer to) were
  renumbered 1, 2, 3…; they are kept (`sheetIds` in `workbook.json`).
- WebP pictures were re-encoded and failed to import on some systems; they
  are kept as they are, with the shapes.
- The ids inside a SmartArt diagram changed with every round-trip.

Found by round-tripping 366 workbooks from the Apache POI test files: 156 of
the 328 that could be read came back different; now 335 are read and 4
differ in details (a line break at the end of a header, a date without a
time in a Strict file, an empty threaded comment):
- Restored workbooks with several pivot caches linked every cache to the
  records of the first one, so pivot tables showed the wrong data.
- Numbers that need 17 significant digits (e.g. 0:30 as a time,
  0.020833333333333332) lost the last digit; openpyxl writes 16.
- Cells holding an empty text came back empty.
- Strict Open XML workbooks were exported as empty workbooks; they are now
  read (and restored as standard workbooks, with a warning).
- EMF and WMF pictures were dropped; they are kept with the shapes.
- The default cell style ("Normal") lost a font or alignment of its own,
  and a cell pointing at a missing named style stopped the export.
- Workbooks without a theme, an author or creation date got openpyxl's;
  sheets with only header/footer options lost them; tables were
  renumbered; the column outline level was recalculated.
- Merged cells are listed in a stable order (top to bottom), and `verify`
  no longer reports differences that are not ones: merged or renumbered
  differential formats of tables, namespace declarations of shapes, the
  link of a pivot table to its cache, the used range, Excel's request to
  recalculate on opening.

## [0.9.3] - 2026-11-30

### Added
- Form controls (check boxes, option buttons, lists, buttons… from the
  Developer tab) are kept: `formControls` in the sheet file holds the
  worksheet's `<controls>`, each control's properties (linked cell, list
  range, state) and its VML shape; copies of the controls in the sheet's
  drawing are kept with the shapes. They were dropped with a warning
  before. ActiveX controls are still reported and not exported.
- Pictures placed in cells (Excel 365, "Place in Cell") are kept: the cell's
  `vm`, `data/metadata.xml`, the `xl/richData/` parts as they are
  (`data/richData/`, listed in `workbook.json` under `richData`) and the
  pictures (`data/media/`). `cat` shows which picture a cell holds. Rich data
  types that refer only to pictures are kept the same way.
- Embedded objects (OLE: a Word document, a PDF… inserted with Insert →
  Object) are kept: `oleObjects` in the sheet file holds the worksheet's
  `<oleObjects>`, the VML shape showing the object and the relationships to
  the object (`data/embeddings/`) and its picture (`data/media/`). `cat`
  lists them. Linked objects (a path to another file) are still reported
  and not exported.

## [0.9.2] - 2026-10-31

### Added
- A worksheet's background picture (Page Layout → Background) is kept:
  `background` in the sheet file names the picture in `data/media/`. It was
  dropped with a warning before.
- Charts are kept byte for byte: the chart XML as Excel stored it (in the
  sheet file, as before) and the parts it uses — chart style and colors,
  shapes drawn on the chart and its embedded data (`data/charts/`), pictures
  (`data/media/`). Before, charts were rewritten as openpyxl understands
  them and the style and colors parts, the Excel 2010 style and newer chart
  extensions were dropped without a warning.
- Pictures in the page header/footer (`&G`) are kept: `headerFooterPictures`
  in the sheet file holds their VML drawing, the pictures go to
  `data/media/`.

## [0.9.1] - 2026-10-04

### Fixed
- Auto filter criteria, colour filters and the filter's sort state are kept
  (`autoFilter` holds them as XML); only the range was kept before.
- Formatting that tables and auto filters refer to (a table's header or
  column formats, a colour filter) pointed at the wrong format after a
  round-trip; the formats are now stored with the sheet (`dxfs`).
- Chart styles and "no rounded corners" are kept: charts made in Excel came
  back with rounded corners.
- Hidden columns with width 0 keep width 0.
- Example `03-formulas`: the budget table's column names now match its
  header, which Excel requires (it would repair the file).

### Added
- `tests/test_xml_paths.py`: no XML element or attribute of an example may
  vanish in a round-trip, apart from a short list of known, harmless
  differences.

## [0.8.0] - 2026-10-03

### Added
- Named styles (Excel's cell styles gallery) are exported to
  `data/styles/namedStyles.json` and restored, and cells keep the style they
  are based on (`style` in `cellStyles.json`). Before, custom styles and
  built-in ones such as "Hyperlink" disappeared from the gallery.
- Page headers and footers, manual page breaks and workbook protection
  (structure/windows, with the password hash kept as is) are exported and
  restored; they were lost before.
- `tests/test_fidelity.py` opens every example and its restored copy with
  openpyxl and compares cells, styles and sheet/workbook settings directly,
  so losses the exporter never sees are caught too.

### Changed
- The examples are much richer (more data, more kinds of styles, formulas,
  charts, rules, printing settings; two pivot tables on one cache; more
  shapes, sparklines and comments). `tests/fixtures/complex.xlsx` moved to
  `examples/10-complex`.

### Fixed
- A localized default style (e.g. "Звичайний" in Ukrainian Excel) no longer
  becomes a second style next to "Normal" after a round-trip, and cells no
  longer carry its name.
- A restored workbook no longer gets an empty `<workbookProtection/>` it did
  not have.

## [0.7.0] - 2026-09-28

### Added
- Dynamic array formulas (FILTER, SORT, UNIQUE, XLOOKUP spilling over
  several cells) stay dynamic: the cell metadata (`xl/metadata.xml`, stored as
  `data/metadata.xml`) and the `cm` mark of the cell are exported and
  restored. Before, Excel showed them as legacy `{=...}` array formulas after
  a round-trip. `cat` shows them as "spills over".
- Sheet and workbook elements openpyxl has no model for are kept as XML
  (`xmlElements`) and put back in schema order: switched-off error checks
  (`ignoredErrors`), ranges editable with their own password
  (`protectedRanges`), custom views, sort state, cell watches, "open as
  read-only" recommended (`fileSharing`) and more. They were lost before
  without a warning. The workbook's own Excel extensions are kept too.
- Warnings for a sheet's background picture and pictures in its header or
  footer, which were lost silently.
- Examples: `09-extensions` shows a dynamic array and a switched-off error
  check, `06-workbook-features` a password-protected range, a custom view and
  "open as read-only" recommended.

## [0.6.0] - 2026-09-26

### Added
- Sparklines, extended conditional formatting (e.g. data bars with negative
  values and an axis, custom icon sets) and extended data validation
  (drop-down lists from other sheets) — the Excel 2010+ extensions of a sheet
  — are exported (`extensions`) and restored, including the link between a
  conditional formatting rule and its extended options (`extId`).
- Threaded comments (Excel 365 conversations): every comment and reply with
  its cell, author, date, text, resolved state and mentions is exported
  (`threadedComments`, authors in `workbook.persons`) and restored; `cat`
  shows the conversations and `diff` the changed comments.
- Example `09-extensions`.

### Changed
- openpyxl's "extension is not supported and will be removed" notes are no
  longer copied into the warnings: extensions are kept now, and the ones that
  are not (slicers, timelines) get their own warning.

## [0.5.0] - 2026-09-26

### Added
- Shapes: text boxes, rectangles and other preset shapes, connector arrows
  and groups are exported with the sheet (`shapes`: name, text and the
  drawing XML) and restored on import, also on sheets without pictures or
  charts. Picture fills (stored in `data/media/`), hyperlinks of shapes and
  their drawing order relative to pictures and charts are kept too. `cat`,
  `info` and `diff` show them. Form controls are still only reported in the
  warnings.
- Example `08-shapes`.
- The README links work on PyPI (absolute URLs) and describe the exact
  PyPI trusted-publisher settings.

### Fixed
- `outlineLevelRow="0"` / `outlineLevelCol="0"` (written e.g. by
  LibreOffice) no longer make `verify` report a difference.

## [0.4.0] - 2026-09-25

**Python 3.11 or newer is now required.** On Python 3.9/3.10 keep using 0.3.0.

### Added
- Pivot tables: the table definition, its cache and cached records are
  exported to `data/pivots/` as indented XML and restored on import; caches
  shared by several pivot tables are stored once. `cat` and `info` list them.
- Example `07-pivot-table`.
- Printer driver settings of sheets (`printerSettings*.bin`) are exported to
  `data/printer/` and restored byte for byte.
- Warnings for everything that is not exported: shapes, SmartArt, threaded
  comments, sparklines, slicers, timelines, form/ActiveX controls, embedded
  objects, data connections, Power Query, the data model, pictures in cells,
  extended conditional formatting/validation and any unknown part of the
  file. openpyxl's own notes are collected into the same list instead of
  being printed to the console.

### Changed
- Python 3.11 or newer is required (was 3.9); tests run on 3.11–3.14.

## [0.3.0] - 2026-09-25

### Added
- `xlsx2txt cat` prints a workbook or an export as plain text, one line per
  cell (values, formulas, formatting, links, comments, VBA code). Used as a
  Git textconv driver, it makes `git diff` show changes inside `.xlsx` files.
- Chart sheets are exported and restored in their original position.
- Links to other workbooks (`[1]Sheet!A1` in formulas) are kept together with
  their cached values.
- Custom document properties (File → Info → Properties → Custom).
- `examples/`: six example workbooks, one per group of features, each with
  its export next to it.

### Fixed
- The workbook theme was reported as changed after reading an export back
  (CRLF line endings were lost).
- Hidden columns with width 0 lost their width.
- Macros are detected by content, so files without an Excel extension
  (for example Git's temporary files) work.

### Changed
- Installation instructions: the package is installed from GitHub releases,
  it is not published on PyPI.
- Excel files in the repository root are ignored by Git.
- Release descriptions are taken from this changelog (English and Ukrainian)
  instead of a generated list of pull requests.

## [0.2.0] - 2026-09-25

### Added
- Images are exported to `data/media/` (one file per distinct image) with
  readable anchors, and restored on import.
- Charts on worksheets (bar, line, pie, …).
- Rich text: cells with several differently formatted runs.
- VBA source code is extracted to `vba/modules/` for review and diffs
  (optional, `pip install xlsx2txt[vba]`); macros are still restored from
  `vbaProject.bin`.
- `info` shows the number of images and charts.

### Changed
- Pillow is now a dependency (needed to write images back).

## [0.1.0] - 2026-09-25

First working version.

### Added
- `export`, `import`, `verify`, `diff` and `info` commands with a full
  xlsx → text → xlsx round-trip.
- Cell values of every type, formulas (including array formulas) and their
  last calculated values, styles, merged cells, row and column sizes,
  frozen panes, hidden sheets, auto filter, print settings, sheet
  protection, data validation, conditional formatting, tables, named ranges,
  comments, hyperlinks, workbook theme and VBA (`vbaProject.bin`).
- One cell per line in the JSON files for readable Git diffs; SHA-256
  checksums in `_verify/`.
- Releases from the GitHub web interface.

[Unreleased]: https://github.com/click0/xlsx2txt/compare/v0.9.21...HEAD
[0.9.21]: https://github.com/click0/xlsx2txt/compare/v0.9.20...v0.9.21
[0.9.20]: https://github.com/click0/xlsx2txt/compare/v0.9.19...v0.9.20
[0.9.19]: https://github.com/click0/xlsx2txt/compare/v0.9.18...v0.9.19
[0.9.18]: https://github.com/click0/xlsx2txt/compare/v0.9.17...v0.9.18
[0.9.17]: https://github.com/click0/xlsx2txt/compare/v0.9.16...v0.9.17
[0.9.16]: https://github.com/click0/xlsx2txt/compare/v0.9.15...v0.9.16
[0.9.15]: https://github.com/click0/xlsx2txt/compare/v0.9.14...v0.9.15
[0.9.14]: https://github.com/click0/xlsx2txt/compare/v0.9.13...v0.9.14
[0.9.13]: https://github.com/click0/xlsx2txt/compare/v0.9.12...v0.9.13
[0.9.12]: https://github.com/click0/xlsx2txt/compare/v0.9.11...v0.9.12
[0.9.11]: https://github.com/click0/xlsx2txt/compare/v0.9.10...v0.9.11
[0.9.10]: https://github.com/click0/xlsx2txt/compare/v0.9.9...v0.9.10
[0.9.9]: https://github.com/click0/xlsx2txt/compare/v0.9.8...v0.9.9
[0.9.8]: https://github.com/click0/xlsx2txt/compare/v0.9.7...v0.9.8
[0.9.7]: https://github.com/click0/xlsx2txt/compare/v0.9.6...v0.9.7
[0.9.6]: https://github.com/click0/xlsx2txt/compare/v0.9.5...v0.9.6
[0.9.5]: https://github.com/click0/xlsx2txt/compare/v0.9.4...v0.9.5
[0.9.4]: https://github.com/click0/xlsx2txt/compare/v0.9.3...v0.9.4
[0.9.3]: https://github.com/click0/xlsx2txt/compare/v0.9.2...v0.9.3
[0.9.2]: https://github.com/click0/xlsx2txt/compare/v0.9.1...v0.9.2
[0.9.1]: https://github.com/click0/xlsx2txt/compare/v0.8.0...v0.9.1
[0.8.0]: https://github.com/click0/xlsx2txt/compare/v0.7.0...v0.8.0
[0.7.0]: https://github.com/click0/xlsx2txt/compare/v0.6.0...v0.7.0
[0.6.0]: https://github.com/click0/xlsx2txt/compare/v0.5.0...v0.6.0
[0.5.0]: https://github.com/click0/xlsx2txt/compare/v0.4.0...v0.5.0
[0.4.0]: https://github.com/click0/xlsx2txt/compare/v0.3.0...v0.4.0
[0.3.0]: https://github.com/click0/xlsx2txt/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/click0/xlsx2txt/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/click0/xlsx2txt/releases/tag/v0.1.0
