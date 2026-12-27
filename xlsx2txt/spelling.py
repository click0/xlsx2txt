"""One spelling of a package.

XML and part names can be written in more than one way: attributes in single
quotes, on lines of their own or with a bare ``>`` in them, ``xl/Styles.xml``
where the relationships say ``xl/styles.xml``. xlsx2txt reads much of a file
as text, and openpyxl looks parts up by name, so files written another way
than Excel writes them are rewritten before reading
(``exporter.readable_package``).
"""

import posixpath
import re

from openpyxl.packaging.relationship import get_rels_path

# A start tag that is not written as Excel writes them: one space before each
# attribute, double quotes, no > in the values.
_UNUSUAL_TAG = re.compile(rb'<(?![/!?])(?![\w:.-]+(?: [\w:.-]+="[^"<>]*")*\s?/?>)')
_TAG = re.compile(rb"""<!--.*?-->|<!\[CDATA\[.*?\]\]>|<\?.*?\?>|<([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)"""
                  rb"""\s*(/?)>""", re.S)
_ATTRIBUTE = re.compile(rb"""([\w:.-]+)\s*=\s*("[^"]*"|'[^']*')""")


# Excel itself writes VML with line breaks between attributes and style='...'.
_UNUSUAL_VML = re.compile(rb"""<[\w:.-]+(?:\s+>|\s{2,}/>|[\r\n\t]/>)|\s=|=\s|\b(?:id|type|ObjectType|spid|relid|data|href)='""")


def is_plain(content: bytes, vml: bool = False) -> bool:
    return (_UNUSUAL_VML if vml else _UNUSUAL_TAG).search(content) is None


def plain_xml(content: bytes) -> bytes:
    """XML with its start tags as Excel writes them; comments, CDATA and what
    is not XML stay as they are."""
    def attribute(match: re.Match) -> bytes:
        value = match.group(2)[1:-1].replace(b">", b"&gt;")
        return b" " + match.group(1) + b'="' + value.replace(b'"', b"&quot;") + b'"'

    def tag(match: re.Match) -> bytes:
        if match.group(1) is None:
            return match.group(0)
        return b"<" + match.group(1) + b"".join(attribute(m) for m in _ATTRIBUTE.finditer(match.group(2))) \
            + match.group(3) + b">"
    return _TAG.sub(tag, content)


_REFERENCE = re.compile(r"""\b(?:PartName|Target)=(?:"([^"]*)"|'([^']*)')""")


def part_names(names: list[str], read) -> dict[str, str]:
    """Names of parts to correct, as Excel reads them: some tools write
    ``xl\\workbook.xml`` with backslashes, or part names in another letter case
    than the content types give (part names are not case sensitive), or
    ``_rels/sheet1.xml.rels`` for ``Sheet1.xml``."""
    lower = {name.replace("\\", "/").lower(): name for name in names}
    types = lower.get("[content_types].xml")
    spellings = {"[content_types].xml": "[Content_Types].xml"}
    if types:
        for value in _REFERENCE.findall(read(types).decode("utf-8", "replace")):
            part = "".join(value).lstrip("/")
            spellings.setdefault(part.lower(), part)
    result = {}
    for name in names:
        new = name.replace("\\", "/")
        result[name] = spellings.get(new.lower(), new)
    # The parts have their names now: their relationships are named after them.
    by_lower = {name.lower(): name for name in result.values()}
    for name, new in result.items():
        source = re.fullmatch(r"(.*/|)_rels/([^/]*)\.rels", new, re.I)
        if source and source.group(2):
            part = by_lower.get((source.group(1) + source.group(2)).lower())
            result[name] = get_rels_path(part).lstrip("/") if part else new
        elif new.lower() == "_rels/.rels":
            result[name] = "_rels/.rels"
    # An archive can have both sheet1.xml and Sheet1.xml: the one named as the
    # content types have it is the part, the other one keeps its name.
    taken = set(names)
    corrected = {}
    for name, new in result.items():
        if new != name and new not in taken:
            taken.add(new)
            corrected[name] = new
    return corrected


def relinked(rels_path: str, content: bytes, names: set[str], lower: dict[str, str]) -> bytes:
    """Relationships with the targets that name a part in another letter case
    corrected (``lower``: ``{lower case name: name}``), and a drawing linked
    once: its shapes and pictures were read for each link."""
    folder = posixpath.dirname(posixpath.dirname(rels_path))

    def target(match: re.Match) -> bytes:
        value = match.group(2).decode("utf-8", "replace")
        part = value.lstrip("/") if value.startswith("/") else posixpath.normpath(posixpath.join(folder, value))
        if part in names or part.lower() not in lower or "://" in value:
            return match.group(0)
        return match.group(1) + b"/" + lower[part.lower()].encode("utf-8") + match.group(3)
    content = re.sub(rb'(\bTarget=")([^"]*)(")', target, content)
    seen = set()

    def once(match: re.Match) -> bytes:
        value = re.search(rb'\bTarget="([^"]*)"', match.group(0))
        if not value or not re.search(rb'\bType="[^"]*/relationships/drawing"', match.group(0)):
            return match.group(0)
        part = posixpath.normpath(posixpath.join("/" + folder, value.group(1).decode("utf-8", "replace")))
        if part in seen:
            return b""
        seen.add(part)
        return match.group(0)
    content = re.sub(rb"<(?:[\w.-]+:)?Relationship\b[^>]*/>", once, content)
    return content
