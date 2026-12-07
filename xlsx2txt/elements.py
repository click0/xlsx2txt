"""Elements of the worksheet and workbook XML that openpyxl drops.

openpyxl reads what it has a model for and silently leaves out the rest of
``xl/worksheets/*.xml`` and ``xl/workbook.xml``: switched-off error checks,
ranges with their own password, custom views, "read-only recommended" and
more. Those elements are kept as self-contained XML fragments (``xmlElements``
of a sheet or of the workbook) and inserted back in the order the schema
requires.

openpyxl writes a chart sheet with its chart only: its other elements (page
setup, header/footer, protection, zoom, tab color...) are kept the same way
and put in place of what openpyxl writes.

Elements that refer to other parts through relationships cannot be kept this
way. A worksheet's background picture and the pictures in its header/footer
are exported by :mod:`xlsx2txt.package` (``background``,
``headerFooterPictures``); the others are reported in the warnings.
"""

import re

from xlsx2txt.xmlfrag import child_spans, insert_child, local_name, self_contained, split_children

# ECMA-376 CT_Worksheet, in schema order.
SHEET_ORDER = [
    "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr",
    "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate",
    "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks",
    "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "customProperties",
    "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF",
    "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst",
]
# Worksheet elements openpyxl drops that stand on their own.
SHEET_KEPT = {
    "sheetCalcPr", "protectedRanges", "scenarios", "sortState", "dataConsolidate", "customSheetViews", "phoneticPr",
    "cellWatches", "ignoredErrors", "smartTags", "webPublishItems",
}
# Worksheet elements openpyxl drops that use relationships.
SHEET_LINKED = {
    "picture": "background picture",
    "legacyDrawingHF": "pictures in the header/footer",
    "drawingHF": "pictures in the header/footer",
    "customProperties": "custom sheet properties",
}

# ECMA-376 CT_Chartsheet, in schema order.
CHARTSHEET_ORDER = [
    "sheetPr", "sheetViews", "sheetProtection", "customSheetViews", "pageMargins", "pageSetup", "headerFooter",
    "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "webPublishItems", "extLst",
]
# Chart sheet elements written another way: the chart (drawing), the
# background picture and the pictures in the header/footer (see package.py).
CHARTSHEET_LINKED = {"drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture"}

# ECMA-376 CT_Workbook, in schema order.
WORKBOOK_ORDER = [
    "fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups",
    "externalReferences", "definedNames", "calcPr", "oleSize", "customWorkbookViews", "pivotCaches",
    "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst",
]
# Workbook elements openpyxl drops that stand on their own. fileVersion is
# left out on purpose: Excel rewrites it (build numbers) on every save.
WORKBOOK_KEPT = {
    "fileSharing", "functionGroups", "oleSize", "customWorkbookViews", "smartTagPr", "smartTagTypes",
    "webPublishing", "fileRecoveryPr", "webPublishObjects",
}

_REL_REF = re.compile(r"\sr:\w+=")


def read(xml: str, kept: set[str]) -> tuple[list[str], list[str]]:
    """Return ``(fragments to keep, names of elements that cannot be kept)``."""
    root, children = split_children(xml)
    fragments, lost = [], []
    for child in children:
        name = local_name(child)
        if name not in kept:
            continue
        if _REL_REF.search(child):  # e.g. a custom view with its own printer settings
            lost.append(name)
        else:
            fragments.append(self_contained(child, root))
    return fragments, lost


def read_chartsheet(xml: str) -> tuple[list[str], list[str]]:
    """The elements of a chart sheet but its chart, background and header/footer
    pictures: ``(fragments to keep, names of elements that cannot be kept)``.
    The printer settings of ``<pageSetup r:id>`` are kept on their own."""
    root, children = split_children(xml)
    fragments, lost = [], []
    for child in children:
        name = local_name(child)
        if name in CHARTSHEET_LINKED:
            continue
        if name == "pageSetup":
            child = re.sub(r'\s+r:id="[^"]*"', "", child, count=1)
        if _REL_REF.search(child):
            lost.append(name)
        else:
            fragments.append(self_contained(child, root))
    return fragments, lost


def replace(xml: str, fragments: list[str], order: list[str]) -> str:
    """Put fragments in place of the elements of the same name (or where the
    schema puts them)."""
    names = {local_name(fragment) for fragment in fragments}
    _, spans = child_spans(xml)
    for start, end in reversed(spans):
        if local_name(xml[start:end]) in names:
            xml = xml[:start] + xml[end:]
    return write(xml, fragments, order)


def linked(xml: str, kept: set[str] = frozenset()) -> list[str]:
    """Descriptions of worksheet elements that use relationships and are lost
    (except the ``kept`` ones, which are exported another way)."""
    _, children = split_children(xml)
    return [SHEET_LINKED[local_name(c)] for c in children if local_name(c) in set(SHEET_LINKED) - kept]


def write(xml: str, fragments: list[str], order: list[str]) -> str:
    """Insert fragments where the schema puts them."""
    for fragment in fragments:
        name = local_name(fragment)
        after = set(order[order.index(name) + 1:]) if name in order else set()
        xml = insert_child(xml, fragment, after)
    return xml


def name(fragment: str) -> str:
    return local_name(fragment)
