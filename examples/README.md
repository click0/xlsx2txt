# Examples

Each `NN-name.xlsx` is a small workbook that shows one group of features;
the directory with the same name is its `xlsx2txt export`, so you can see
what the text format looks like without running anything.

| Example | What it shows |
|---------|---------------|
| `01-basic-data` | 40 rows and a second sheet with values of every type: numbers of all sizes and formats, dates, times, durations, booleans, an error, text in several scripts and with line breaks; column widths, a hidden column, grouped and hidden rows (summary row above the group), frozen panes scrolled down with a selected cell, auto filter |
| `02-styles` | Fonts (underline, sub/superscript, theme colors with tint), solid/pattern/gradient fills, every border style incl. diagonal, alignment (indent, rotation, shrink), protection, many number formats, a named style (also of a whole column) and a changed built-in one (Heading 1), merged cells; conditional formatting (cell value, data bar, 3-color scale, icon set, formula, top-N, duplicates, a rule switching bold and the fill off, a format left over from a deleted rule) and data validation (list, whole number, date, text length, custom formula, a list with commas in its items); checkboxes in cells; a protected sheet; a color palette of its own and recent colors; text typed after an apostrophe ('00123) |
| `03-formulas` | Arithmetic, lookups (VLOOKUP, INDEX/MATCH), SUMIFS/COUNTIF, text and date functions, IFERROR, cross-sheet and 3D references (`Jan:Mar`), an array formula, named ranges and constants (workbook and sheet scope), tables with a totals row and structured references (one with alternative text), a custom table style, a hidden sheet, comments (one formatted and always shown in a green box), external and internal hyperlinks; calculated with the precision as displayed, on one thread |
| `04-images-charts` | PNG and JPEG images with different anchors (one with alternative text, a hyperlink, cropping and an outline) and an SVG icon; clustered and stacked bar, line with markers, area, scatter, a bar/line combination with a secondary axis, a doughnut on another sheet, over a picture and under a small chart that is not printed; a chart sheet with a pie chart of the size Excel stores and its own tab color, zoom, page setup and footer, a note and a logo over the chart, and a hidden chart sheet; a chart with what Excel adds and openpyxl does not read (colors part, theme override, Excel 2010 style, Excel 2016 extension), its name, alternative text and hyperlink, a logo with a link drawn on it; pictures placed in cells |
| `05-rich-text` | Runs with bold, italic, (double) underline, strike, colors, fonts and sizes, super- and subscript, line breaks, several scripts; rich text in merged cells; Japanese text with its reading (furigana) and a date in a number format Excel in Japanese has; a value left under a merged cell; all cells centered vertically by the default format |
| `06-workbook-features` | Link to another workbook, document properties (incl. manager, company, hyperlink base) and custom properties of every type, sheet and workbook protection, a range with its own password and two scenarios for it, a custom view with its own printer settings, data consolidated from another workbook, "open as read-only" recommended, printing (area of whole columns, titles, headers and footers, page breaks, margins, options), zoom, gridlines, a right-to-left sheet, tab colors, hidden and very hidden sheets, a sheet-scoped name, a print area given by a formula, the ranges of an advanced filter, a sheet background picture, a logo in the page header, a web query (data connection, query table, custom XML part), an Office add-in in a task pane, a ribbon tab with built-in commands, workbook options (update links, keep a backup) and the window's position, size and tab bar width, the selected cell, red gridlines and a window split in four, a sheet code name for VBA, comments printed at the end and errors as dashes, an XML map with two cells mapped to it, what a sheet that is not protected allows (adding and deleting rows), the font of phonetic guides (furigana) |
| `07-pivot-table` | Two pivot tables on different sheets sharing one cache, a third one with a cache of its own (`data/pivots/`); a slicer with a custom style filtering the two tables of the shared cache; the row field's button on its header cell; a green grand total row (a format of the table); repeated item labels |
| `08-shapes` | Text box, shapes with text, a connector arrow, a group, a shape behind a picture, shapes with hyperlinks (to a web page, to a place in the workbook), one filled with a picture, a rotated shape with a shadow, a callout layered between a chart and a picture; a sheet with shapes only; form controls (check box, drop-down list, button), an ActiveX check box and an embedded Word document sharing the VML drawing with a comment; a SmartArt diagram; an Office add-in on a sheet |
| `09-extensions` | Sparklines (line, column, win/loss), a data bar with negative values, an icon set with custom icons, a drop-down list from another sheet, threaded comments (a reply, a resolved thread with a mention), a dynamic array formula, a switched-off error check, two named sheet views (Excel 365), each with its own filter or order |
| `10-complex` | A small sales report: merged title, bold headers, formulas with a total (used by the CLI tests) |
| `11-macro-sheet` | A macro-enabled workbook (`.xlsm`) without VBA: an Excel 4.0 macro sheet with a macro that shows a message, and the name that runs it with Ctrl+Shift+G or a button (a VML shape without `<controls>`); an Excel 5 dialog sheet (a text and an OK button) |

Try it:

```bash
xlsx2txt cat examples/02-styles.xlsx
xlsx2txt info examples/04-images-charts.xlsx
xlsx2txt diff examples/01-basic-data.xlsx examples/01-basic-data/
```

The workbooks are generated by `generate.py` (reproducibly, with fixed dates):

```bash
python examples/generate.py
```

`tests/test_examples.py` checks that every example survives an
import/export round-trip and that the committed exports are up to date.
