"""Work with fragments of XML parts as text, keeping them byte for byte.

Parts that openpyxl does not understand are kept as XML fragments cut out of
the original part; parsing and re-serializing them would change prefixes and
namespace declarations (and break ``mc:Ignorable``).
"""

import html
import re
import xml.etree.ElementTree as ElementTree
from contextlib import contextmanager

def escape_text(text: str) -> str:
    """Text of an XML element. A carriage return is written as a reference:
    XML parsers read a bare one (and CR LF) as a line feed."""
    return html.escape(text, quote=False).replace("\r", "&#13;")


def space_attribute(text: str) -> str:
    """`` xml:space="preserve"`` for text with spaces or line breaks at an
    end, which Excel drops without it."""
    return ' xml:space="preserve"' if text != text.strip() else ""


def escape_attribute(value: object) -> str:
    """The value of an XML attribute, where a bare line break or tab would be
    read as a space."""
    return html.escape(str(value)).replace("\r", "&#13;").replace("\n", "&#10;").replace("\t", "&#9;")


@contextmanager
def carriage_returns_kept():
    """ElementTree, which openpyxl writes with, escapes a carriage return in
    attributes but not in text (see ``escape_text``): it does here."""
    original = ElementTree._escape_cdata

    def escape(text):
        text = original(text)
        return text.replace("\r", "&#13;") if "\r" in text else text

    ElementTree._escape_cdata = escape
    try:
        yield
    finally:
        ElementTree._escape_cdata = original


# Tags of an XML part (comments and processing instructions included so
# they can be skipped when tracking nesting).
_TAG = re.compile(r"<!--.*?-->|<\?.*?\?>|<!\[CDATA\[.*?\]\]>|<(/?)([\w.:-]+)((?:[^>\"']|\"[^\"]*\"|'[^']*')*?)(/?)>",
                  re.S)
_XMLNS = re.compile(r"\bxmlns(?::([\w.-]+))?=(\"[^\"]*\"|'[^']*')")


# Top-level elements whose content is skipped over: the cells of a sheet
# are most of its part, and hold no other element of the same name.
_SKIPPED = re.compile(r"(?:[\w.-]+:)?sheetData")


def child_spans(xml: str) -> tuple[str, list[tuple[int, int]]]:
    """The root start tag of an XML part and the spans of its top-level elements."""
    depth = 0
    root = ""
    start = None
    spans = []
    position = 0
    while (match := _TAG.search(xml, position)) is not None:
        position = match.end()
        closing, name, _, self_closing = match.groups()
        if name is None:
            continue
        if closing:
            depth -= 1
            if depth == 1 and start is not None:
                spans.append((start, match.end()))
                start = None
        else:
            if depth == 0:
                root = match.group(0)
            elif depth == 1:
                start = match.start()
                if self_closing:
                    spans.append((start, match.end()))
                    start = None
                elif _SKIPPED.fullmatch(name):
                    end = xml.find(f"</{name}", position)
                    if end != -1:
                        position = end  # its end tag comes next
            if not self_closing:
                depth += 1
    return root, spans


def split_children(xml: str) -> tuple[str, list[str]]:
    """Split an XML part into its root start tag and its top-level elements."""
    root, spans = child_spans(xml)
    return root, [xml[a:b] for a, b in spans]


def local_name(fragment: str) -> str:
    return re.match(r"<([\w.:-]+)", fragment).group(1).rsplit(":", 1)[-1]


def insert_child(xml: str, fragment: str, before: set[str]) -> str:
    """Insert a top-level element before the first top-level element named in
    ``before`` (schemas fix the order of children), or at the end."""
    _, spans = child_spans(xml)
    position = next((a for a, b in spans if local_name(xml[a:b]) in before), xml.rindex("</"))
    return xml[:position] + fragment + xml[position:]


def self_contained(fragment: str, root: str) -> str:
    """Declare on a fragment the namespaces it inherits from the root element."""
    first_tag = re.match(r"<[^>]*?(?=/?>)", fragment).group(0)
    declared = {prefix or "" for prefix, _ in _XMLNS.findall(first_tag)}
    used = set(re.findall(r"</?([\w.-]+):", fragment))
    used |= set(re.findall(r"\s([\w.-]+):[\w.-]+=", fragment)) - {"xmlns"}
    for value in re.findall(r"\b(?:Ignorable|Requires)=\"([^\"]*)\"", fragment):
        used |= set(value.split())
    if re.search(r"<(?![\w.-]+:)[\w.-]+[\s/>]", fragment):
        used.add("")
    additions = [
        f" xmlns:{prefix}={value}" if prefix else f" xmlns={value}"
        for prefix, value in _XMLNS.findall(root)
        if (prefix or "") in used - declared
    ]
    if not additions:
        return fragment
    return first_tag.rstrip() + "".join(additions) + fragment[len(first_tag):]
