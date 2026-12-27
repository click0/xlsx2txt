"""Workbooks as packages: the same one written another way, and what its
relationships lead to. Nothing here uses xlsx2txt: a part it reads wrong is
read wrong the same way after a round trip, and its own comparison is
satisfied."""

import hashlib
import posixpath
import re
import zipfile
from collections import Counter
from xml.etree import ElementTree

from .test_xml_paths import _local

RELS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def read(path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as archive:
        return {info.filename: archive.read(info.filename) for info in archive.infolist()}


def write(path, parts: dict[str, bytes]) -> None:
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


# ---------------------------------------------------------------------------
# What the relationships lead to
# ---------------------------------------------------------------------------

# Parts compared by content; of the others, that they are there.
_CONTENT = {"image", "printerSettings", "oleObject", "package", "vbaProject", "vbaProjectSignature", "theme"}
_NAMED = {"hyperlink", "blip", "hlinkClick", "sheet"}


def links(parts: dict[str, bytes]) -> Counter:
    """Every relationship id in the XML with the element that has it and what
    it leads to: an address, the content of a picture, a kind of part."""
    lower = {name.lower(): name for name in parts}
    found: Counter = Counter()
    for name, content in parts.items():
        if not name.endswith((".xml", ".vml")):
            continue
        rels = lower.get(posixpath.join(posixpath.dirname(name), "_rels", posixpath.basename(name) + ".rels").lower())
        targets = {}
        for rel in ElementTree.fromstring(parts[rels]) if rels else ():
            kind, target = (rel.get("Type") or "").rsplit("/", 1)[-1], rel.get("Target") or ""
            if rel.get("TargetMode") != "External" and not target.startswith("#"):  # (#: a place in the workbook)
                part = lower.get(posixpath.normpath(posixpath.join("/" + posixpath.dirname(name), target)).lstrip("/").lower())
                target = "missing" if part is None else \
                    hashlib.sha256(parts[part]).hexdigest() if kind in _CONTENT else "a part"
            if kind and rel.get("Target"):  # (one without a type or a target is none)
                targets[rel.get("Id")] = (kind, target)

        def walk(element, owner):
            owner = element.get("ref") or element.get("name") or owner
            for key, value in element.attrib.items():
                if key.startswith(RELS) and value:
                    tag = _local(element.tag)
                    found[tag, key[len(RELS):], owner if tag in _NAMED else "", targets.get(value, ("no relationship", ""))] += 1
            for child in element:
                walk(child, owner)
        walk(ElementTree.fromstring(content), "")
    return found


def faults(parts: dict[str, bytes]) -> set[tuple]:
    """XML that is not well-formed, ids in it without a relationship and
    relationships to parts that are not there: Excel repairs such a file, or
    does not open it."""
    found, sound = set(), {}
    for name, content in parts.items():
        try:
            if name.endswith((".xml", ".vml", ".rels")):
                ElementTree.fromstring(content)
            sound[name] = content
        except (ElementTree.ParseError, LookupError, ValueError):  # (an unknown encoding)
            found.add(("not well-formed", re.sub(r"\d+", "", name)))
    return found | {(tag, kind, target) for tag, _, _, (kind, target) in links(sound)
                    if kind == "no relationship" or target == "missing"}


# ---------------------------------------------------------------------------
# The same workbook written another way
# ---------------------------------------------------------------------------

def _xml(parts):
    return [name for name in parts if name.endswith((".xml", ".rels", ".vml"))]


def _tags(content: bytes, change) -> bytes:
    """Change the start tags (not in comments, CDATA or the declaration)."""
    return re.sub(rb"<!--.*?-->|<!\[CDATA\[.*?\]\]>|<\?.*?\?>|<[A-Za-z_][^<>]*>",
                  lambda m: change(m.group(0)) if m.group(0)[1:2].isalpha() or m.group(0)[1:2] == b"_" else m.group(0),
                  content, flags=re.S)


_ATTRIBUTE = re.compile(rb"""\s+([\w:.-]+)\s*=\s*("[^"]*"|'[^']*')""")


def shuffled_attributes(parts, rnd):
    def change(tag):
        head = re.match(rb"<[\w:.-]+", tag).group(0)
        attributes = [m.group(0) for m in _ATTRIBUTE.finditer(tag)]
        if tag.count(b" r:") < 2:  # (relationships of a shape are numbered as they come)
            rnd.shuffle(attributes)
        return head + b"".join(attributes) + (b"/>" if tag.endswith(b"/>") else b">")
    return {name: _tags(content, change) if name in _xml(parts) else content for name, content in parts.items()}


def single_quotes(parts, rnd):
    def quote(match):
        value = match.group(2)[1:-1]
        return b" " + match.group(1) + (b"='" + value + b"'" if b"'" not in value else b'="' + value + b'"')
    return {name: _tags(content, lambda tag: _ATTRIBUTE.sub(quote, tag)) if name in _xml(parts) else content
            for name, content in parts.items()}


def spaces_in_tags(parts, rnd):
    """Line breaks between attributes, as some programs indent them."""
    def change(tag):
        return re.sub(rb"\s*(/?>)$", rb" \1", _ATTRIBUTE.sub(lambda m: b"\n   " + m.group(1) + b"=" + m.group(2), tag))
    return {name: _tags(content, change) if name in _xml(parts) else content for name, content in parts.items()}


def end_tags(parts, rnd):
    """``<a></a>`` for ``<a/>``."""
    def change(tag):
        if not tag.endswith(b"/>"):
            return tag
        return tag[:-2].rstrip() + b"></" + re.match(rb"<([\w:.-]+)", tag).group(1) + b">"
    return {name: _tags(content, change) if name in _xml(parts) else content for name, content in parts.items()}


def shuffled_relationships(parts, rnd):
    result = dict(parts)
    for name in parts:
        if name.endswith(".rels"):
            found = re.findall(rb"<Relationship\b[^>]*?(?:/>|></Relationship>)", parts[name])
            new = list(found)
            rnd.shuffle(new)
            new = iter(new)
            result[name] = re.sub(rb"<Relationship\b[^>]*?(?:/>|></Relationship>)", lambda m: next(new), parts[name])
    return result


def absolute_targets(parts, rnd):
    """``/xl/media/image1.png`` for ``../media/image1.png``."""
    result = dict(parts)
    for name in parts:
        if name.endswith(".rels"):
            folder = "/" + posixpath.dirname(posixpath.dirname(name))

            def change(match):
                if b'TargetMode="External"' in match.group(0):
                    return match.group(0)
                return re.sub(rb'Target="([^"]*)"', lambda m: b'Target="' + posixpath.normpath(
                    posixpath.join(folder, m.group(1).decode())).encode() + b'"', match.group(0))
            result[name] = re.sub(rb"<Relationship\b[^>]*>", change, parts[name])
    return result


def letter_case(parts, rnd):
    """Part names in the archive in another letter case than the
    relationships give: names of parts are not case sensitive."""
    names = [name for name in parts if name.startswith("xl/") and rnd.random() < 0.4]
    return {re.sub(r"[^/]+$", lambda m: m.group(0).capitalize(), name) if name in names else name: content
            for name, content in parts.items()}


def other_encoding(parts, rnd):
    result = dict(parts)
    for name in _xml(parts):
        if name.startswith("xl/") and rnd.random() < 0.3:
            text = re.sub(r"^\ufeff?\s*<\?xml[^>]*\?>\s*", "", parts[name].decode("utf-8"))
            result[name] = f'<?xml version="1.0" encoding="UTF-16"?>{text}'.encode("utf-16")
    return result


def shuffled_archive(parts, rnd):
    names = list(parts)
    rnd.shuffle(names)
    return {name: parts[name] for name in names}


def comments_in_xml(parts, rnd):
    """A comment before the root."""
    return {name: re.sub(rb"^((?:\xef\xbb\xbf)?(?:<\?xml[^>]*\?>)?\s*)", rb"\1<!-- <sheet name='x'/> -->", content,
                         count=1) if name in _xml(parts) else content for name, content in parts.items()}


def prefixes(parts, rnd):
    """``<x:row>`` for ``<row>``, as the Open XML SDK writes."""
    main = b'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    result = dict(parts)
    for name in _xml(parts):
        root = re.search(rb"<[A-Za-z_][^<>]*>", parts[name])
        if not root or main not in root.group(0) or b"xmlns:x=" in parts[name] or parts[name].count(main) > 1 \
                or b"xmlns=" in parts[name].replace(main, b"") or not name.startswith("xl/"):
            continue
        content = parts[name].replace(main, main.replace(b"xmlns=", b"xmlns:x="))
        result[name] = re.sub(rb"<(/?)([A-Za-z_][\w.-]*)(?=[\s/>])", rb"<\1x:\2", content)
    return result


SAME = [prefixes, shuffled_attributes, single_quotes, spaces_in_tags, end_tags, shuffled_relationships, absolute_targets, letter_case,
        other_encoding, shuffled_archive, comments_in_xml]


# ---------------------------------------------------------------------------
# Comparing models
# ---------------------------------------------------------------------------

def _canonical(value):
    """Values with the XML in them in one spelling (attributes in order,
    double quotes, no self-closing tags, the same prefixes)."""
    if isinstance(value, dict):
        return {key: _canonical(item) for key, item in value.items()}
    if isinstance(value, list):
        return [_canonical(item) for item in value]
    if isinstance(value, str) and value.lstrip("\ufeff \r\n\t").startswith("<"):
        try:
            return ElementTree.canonicalize(value.lstrip("\ufeff"), rewrite_prefixes=True)
        except ElementTree.ParseError:
            return value
    return value


def _canonical_model(model):
    """... and the files, whose names have a hash of their content, named by
    the content in one spelling."""
    model = dict(model, manifest={"warnings": [w for w in model["manifest"]["warnings"]
                                               if not w.startswith("Names of parts written")]})
    names = {}
    for store, files in model.items():
        if not isinstance(files, dict) or not files or not all(isinstance(c, bytes) for c in files.values()):
            continue
        renamed = {}
        for name, content in files.items():
            if name.endswith((".xml", ".vml", ".rels")):
                try:
                    content = ElementTree.canonicalize(xml_data=ElementTree.tostring(ElementTree.fromstring(content),
                                                                                     encoding="unicode"),
                                                       rewrite_prefixes=True).encode()
                except ElementTree.ParseError:
                    pass
            new = re.sub(r"_[0-9a-f]{16}(?=\.)", "_" + hashlib.sha256(content).hexdigest()[:16], name)
            names[name] = new
            renamed[new] = content
        model[store] = renamed

    def rename(value):
        if isinstance(value, dict):
            return {key: rename(item) for key, item in value.items()}
        if isinstance(value, list):
            return [rename(item) for item in value]
        return names.get(value, value) if isinstance(value, str) else value
    return _canonical({key: rename(value) for key, value in model.items()})


def differences(a, b, where="") -> list[str]:
    """Where two models differ, the spelling of XML aside."""
    if not where:
        a, b = _canonical_model(a), _canonical_model(b)
    if a == b:
        return []
    if isinstance(a, dict) and isinstance(b, dict):
        return [line for key in sorted(set(a) | set(b), key=str)
                for line in differences(a.get(key), b.get(key), f"{where}/{key}")]
    if isinstance(a, list) and isinstance(b, list) and len(a) == len(b):
        return [line for i, pair in enumerate(zip(a, b)) for line in differences(*pair, f"{where}[{i}]")]
    return [f"{where}: {str(a)[:150]!r} -> {str(b)[:150]!r}"]
