"""Phonetic guides (furigana) of cell text.

Japanese text can carry its reading: runs of phonetic text over parts of
the string (``<rPh sb eb><t>``) and the properties of the guides
(``<phoneticPr>``: their font, type and alignment). Excel shows them above
the text and the PHONETIC function returns them. openpyxl drops them: it
reads strings as text (or rich text) and writes them inline.

A cell's guides are exported as its ``phonetic``: ``{"runs": [{"start",
"end", "text"}], "font", "type", "alignment"}`` (``font`` by content: it is
a font of the styles part by number, see the exporter). Properties that are
the sheet's own (``<phoneticPr>`` of the sheet, which Excel repeats on every
Japanese string) are left out unless the string has guides. They are written
back into the cell's inline string.
"""

import re
from typing import Any
from xml.etree import ElementTree

from xlsx2txt.xmlfrag import escape_attribute, escape_text

_PROPS = ("fontId", "type", "alignment")
_SHEET_PHONETIC = re.compile(r"<(?:\w+:)?phoneticPr\b([^>]*?)/?>")
_ATTR = re.compile(r'([\w:]+)="([^"]*)"')
# A cell with content (not <c .../>): its start tag, content and end tag.
_CELL = re.compile(r'(<(?:\w+:)?c\b(?:[^>/]|/(?!>))*>)(.*?)(</(?:\w+:)?c>)', re.S)
_REF = re.compile(r'\br="([A-Z]+[0-9]+)"')
# Guides in a cell's inline string (not the sheet's own <phoneticPr>).
INLINE = re.compile(r"<(?:\w+:)?rPh\b|</(?:\w+:)?(?:t|r)>\s*<(?:\w+:)?phoneticPr\b")


def _local(tag) -> str:
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def _guides(string) -> dict[str, Any] | None:
    """The guides of a string element (``<si>``, ``<is>``)."""
    runs, props = [], None
    for child in string:
        name = _local(child.tag)
        if name == "rPh":
            text = "".join(t.text or "" for t in child if _local(t.tag) == "t")
            runs.append({"start": int(child.get("sb", 0)), "end": int(child.get("eb", 0)), "text": text})
        elif name == "phoneticPr":
            props = {key: child.get(key) for key in _PROPS if child.get(key) is not None}
    if not runs and props is None:
        return None
    result: dict[str, Any] = {}
    if runs:
        result["runs"] = runs
    for key, value in (props or {}).items():
        result[key] = int(value) if key == "fontId" else value
    return result


def sheet_props(xml: str) -> dict[str, Any]:
    """The sheet's own ``<phoneticPr>`` (after the cells), as guides."""
    end = xml.rfind("</sheetData>")
    if end < 0:
        end = max(xml.rfind(":sheetData>"), 0)
    found = _SHEET_PHONETIC.search(xml, end)
    props = {key: value for key, value in _ATTR.findall(found.group(1)) if key in _PROPS} if found else {}
    return {key: int(value) if key == "fontId" else value for key, value in props.items()}


def read(shared_strings: bytes | None, sheets: dict[str, str]) -> dict[str, dict[str, dict[str, Any]]]:
    """``{sheet name: {cell: guides}}`` of every string with guides or
    properties of its own (see :func:`is_sheet_default`); ``sheets``:
    ``{name: sheet XML}``."""
    in_shared = bool(shared_strings) and (b"rPh" in shared_strings or b"phoneticPr" in shared_strings)
    if not in_shared and not any(INLINE.search(xml) for xml in sheets.values()):
        return {}
    strings = []
    if in_shared:
        try:
            strings = [child for child in ElementTree.fromstring(shared_strings) if _local(child.tag) == "si"]
        except ElementTree.ParseError:
            strings = []
    result: dict[str, dict[str, dict[str, Any]]] = {}
    for name, xml in sheets.items():
        if not strings and not INLINE.search(xml):
            continue
        cache: dict[int, dict[str, Any] | None] = {}
        found: dict[str, dict[str, Any]] = {}
        for start, content, _ in _CELL.findall(xml):
            kind = re.search(r'\bt="(\w+)"', start)
            ref = _REF.search(start)
            if not kind or not ref:
                continue
            guides = None
            if kind.group(1) == "s" and strings:
                value = re.search(r"<(?:\w+:)?v>\s*(\d+)\s*<", content)
                index = int(value.group(1)) if value else -1
                if 0 <= index < len(strings):
                    if index not in cache:
                        cache[index] = _guides(strings[index])
                    guides = cache[index]
            elif kind.group(1) == "inlineStr" and INLINE.search(content):
                inline = re.search(r"<(?:\w+:)?is\b.*?</(?:\w+:)?is>", content, re.S)
                try:
                    root = ElementTree.fromstring(re.sub(r"<(/?)\w+:", r"<\1", inline.group(0))) if inline else None
                except ElementTree.ParseError:
                    root = None
                guides = _guides(root) if root is not None else None
            if guides:
                found[ref.group(1)] = guides
        if found:
            result[name] = found
    return result


def is_sheet_default(guides: dict[str, Any], sheet: dict[str, Any]) -> bool:
    """Guides with no runs and the sheet's own properties (``font`` compared
    by content): Excel repeats the sheet's on every Japanese string."""
    return not guides.get("runs") and {k: v for k, v in guides.items() if k != "runs"} == sheet


def fragment(guides: dict[str, Any], font_id: int | None) -> str:
    """The ``<rPh>`` and ``<phoneticPr>`` of a cell's inline string."""
    parts = []
    for run in guides.get("runs", []):
        text = escape_text(run.get("text", ""))
        space = ' xml:space="preserve"' if text != text.strip() else ""
        parts.append(f'<rPh sb="{int(run.get("start", 0))}" eb="{int(run.get("end", 0))}"><t{space}>{text}</t></rPh>')
    props = {"fontId": font_id, "type": guides.get("type"), "alignment": guides.get("alignment")}
    attrs = "".join(f' {key}="{escape_attribute(value)}"' for key, value in props.items() if value is not None)
    if attrs:
        if font_id is None:  # required: without it Excel and openpyxl do not take the element
            attrs = ' fontId="0"' + attrs
        parts.append(f"<phoneticPr{attrs}/>")
    return "".join(parts)


def write(sheet_xml: str, cells: dict[str, str]) -> str:
    """Put the guides (``{cell: fragment}``) into the cells' inline strings."""
    def cell(match: re.Match) -> str:
        ref = _REF.search(match.group(1))
        added = cells.get(ref.group(1)) if ref else None
        content = match.group(2)
        end = content.rfind("</is>")
        if not added or end < 0:
            return match.group(0)
        return match.group(1) + content[:end] + added + content[end:] + match.group(3)
    return _CELL.sub(cell, sheet_xml)

