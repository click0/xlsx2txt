"""Pivot tables: their definitions and caches are kept as indented XML files.

The parts are read from the file and written as they are, not through
openpyxl's model of them: it lost what it does not know (conditional formats of
a pivot table, all filters but the last, relationships to external data) and
could not open workbooks with others.

Layout in the model::

    sheet["pivotTables"] = [{"table": "pivotTable1.xml", "cache": "pivotCache1"}]
    model["pivots"] = {
        "pivotTable1.xml": "<pivotTableDefinition ...>",
        "pivotCache1.xml": "<pivotCacheDefinition ...>",
        "pivotCache1_records.xml": "<pivotCacheRecords ...>",   # optional
    }
    model["workbook"]["pivotCaches"] = [{"cacheId": 3, "cache": "pivotCache2"}]  # without a pivot table
"""

import re
import xml.etree.ElementTree as ET
from typing import Any

from openpyxl.packaging.relationship import Relationship, RelationshipList, get_rels_path

from xlsx2txt.styles import renumber_dxfs

_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_REL_ID = f"{{{_REL}}}id"

_NAMESPACES = {
    "": _MAIN,
    "r": _REL,
    "mc": _MC,
    "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
    "x15": "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main",
    "xm": "http://schemas.microsoft.com/office/excel/2006/main",
    "xr": "http://schemas.microsoft.com/office/spreadsheetml/2014/revision",
}
for _prefix, _uri in _NAMESPACES.items():
    ET.register_namespace(_prefix, _uri)


def _ignorable(content: bytes) -> tuple[str, ...]:
    """The namespaces a part says a reader may ignore (``mc:Ignorable="xr"``:
    ids of revisions)."""
    root = re.search(rb"<(?![?!])[^>]*>", content)
    tag = root.group(0).decode("utf-8", errors="replace") if root else ""
    found = re.search(r"""\bIgnorable=["']([^"']*)["']""", tag)
    if not found:
        return ()
    uris = dict(re.findall(r"""\bxmlns:([\w.-]+)=["']([^"']*)["']""", tag))
    return tuple(f"{{{uris[prefix]}}}" for prefix in found.group(1).split() if prefix in uris)


def _drop_ignorable(element: ET.Element, namespaces: tuple[str, ...]) -> None:
    for name in [name for name in element.attrib if name.startswith(namespaces)]:
        del element.attrib[name]
    for child in list(element):
        if child.tag == f"{{{_MAIN}}}extLst":  # says itself what a reader has to know
            continue
        if child.tag.startswith(namespaces):
            element.remove(child)
        else:
            _drop_ignorable(child, namespaces)


def pretty_part(content: bytes) -> str:
    """A pivot part as indented XML (one element per line), without its own
    ``<extLst>`` (kept apart, see :func:`xlsx2txt.package.read_pivots`) and
    what readers may ignore."""
    tree = ET.fromstring(content)
    namespaces = _ignorable(content)
    if namespaces:
        _drop_ignorable(tree, namespaces)
    tree.attrib.pop(f"{{{_MC}}}Ignorable", None)
    for ext in tree.findall(f"{{{_MAIN}}}extLst"):
        tree.remove(ext)
    if tree.tag == f"{{{_MAIN}}}pivotCacheDefinition":
        tree.attrib.pop(_REL_ID, None)  # its records: set on import
    ET.indent(tree, space="  ")
    return ET.tostring(tree, encoding="unicode") + "\n"


def export_pivots(found: dict[str, list[dict[str, Any]]], loose: list[dict[str, Any]]) -> dict[str, Any]:
    """The pivot tables of all sheets, and the caches without one (see
    :func:`xlsx2txt.package.read_pivots`).

    Returns ``{"sheets": {title: [entry, ...]}, "caches": [entry, ...],
    "files": {name: xml}}``.
    Caches shared by several pivot tables are stored once.
    """
    files: dict[str, str] = {}
    sheets: dict[str, list[dict[str, Any]]] = {}
    known: dict[str, str] = {}  # the caches by part
    # ... and those a file has twice (openpyxl writes copies) by content.
    cache_names: dict[tuple, str] = {}
    table_count = 0

    def add_cache(cache: dict[str, Any]) -> dict[str, Any]:
        if cache["part"] not in known:
            definition = pretty_part(cache["content"])
            records = pretty_part(cache["records"]) if cache["records"] is not None else None
            key = (definition, records, repr(cache["rels"]), cache["id"])
            if key not in cache_names:
                name = cache_names[key] = f"pivotCache{len(cache_names) + 1}"
                files[f"{name}.xml"] = definition
                if records is not None:
                    files[f"{name}_records.xml"] = records
            known[cache["part"]] = cache_names[key]
        entry = {"cache": known[cache["part"]]}
        if cache["rels"]:
            entry["cacheRels"] = cache["rels"]
        if cache.get("extLst"):
            entry["cacheExtLst"] = cache["extLst"]
        return entry

    for title, tables in found.items():
        for table in tables:
            table_count += 1
            entry: dict[str, Any] = {"table": f"pivotTable{table_count}.xml"}
            files[entry["table"]] = pretty_part(table["content"])
            entry.update(add_cache(table["cache"]))
            if table.get("extLst"):
                entry["extLst"] = table["extLst"]
            sheets.setdefault(title, []).append(entry)
    caches = [{"cacheId": int(cache["id"]), **add_cache(cache)} for cache in loose if cache["id"].isdecimal()]
    return {"sheets": sheets, "caches": caches, "files": files}


class _Part:
    """A part openpyxl writes with the workbook in place of its own pivot
    objects: ``_id`` (its number) is set by openpyxl."""

    folder = "pivotCache"
    kind = ""
    _id = 1
    ext: str | None = None  # its <extLst>, written as stored

    def __init__(self, tree: ET.Element):
        self.tree = tree

    @property
    def rel_type(self) -> str:
        return f"{_REL}/{self.kind}"

    @property
    def mime_type(self) -> str:
        return f"application/vnd.openxmlformats-officedocument.spreadsheetml.{self.kind}+xml"

    @property
    def path(self) -> str:
        return f"/xl/{self.folder}/{self.kind}{self._id}.xml"

    def _write_part(self, archive, manifest, rels: RelationshipList) -> None:
        if len(rels):
            archive.writestr(get_rels_path(self.path)[1:], ET.tostring(rels.to_tree()))
        xml = ET.tostring(self.tree, encoding="UTF-8", xml_declaration=True)
        if self.ext and self.tree.find(f"{{{_MAIN}}}extLst") is None:
            end = xml.rindex(b"</")
            xml = xml[:end] + self.ext.encode("utf-8") + xml[end:]
        archive.writestr(self.path[1:], xml)
        manifest.append(self)


class PivotRecords(_Part):
    kind = "pivotCacheRecords"


class PivotCache(_Part):
    kind = "pivotCacheDefinition"
    cacheId = 0
    records: PivotRecords | None = None
    links: dict[str, dict[str, Any]] = {}

    def write(self, archive, manifest) -> None:
        rels = RelationshipList()
        for rel_id, link in sorted(self.links.items()):
            rels.append(Relationship(Id=rel_id, Type=link["type"], Target=link["target"],
                                     TargetMode="External" if link.get("external") else None))
        self.tree.attrib.pop(_REL_ID, None)
        if self.records is not None:
            self.records._id = self._id
            number = 1
            while f"rId{number}" in self.links:
                number += 1
            rels.append(Relationship(Id=f"rId{number}", Type=self.records.rel_type, Target=self.records.path))
            self.tree.set(_REL_ID, f"rId{number}")
            self.records._write_part(archive, manifest, RelationshipList())
        self._write_part(archive, manifest, rels)


class PivotTable(_Part):
    folder = "pivotTables"
    kind = "pivotTable"
    cache: PivotCache

    @property
    def cacheId(self) -> int:  # openpyxl registers the cache in the workbook with it
        return int(self.tree.get("cacheId"))

    def _write(self, archive, manifest) -> None:
        rels = RelationshipList()
        rels.append(Relationship(Type=self.cache.rel_type, Target=self.cache.path))
        if self.cache.path[1:] not in archive.namelist():
            self.cache.write(archive, manifest)
        self._write_part(archive, manifest, rels)


class PivotBuilder:
    """Recreates pivot tables on import, sharing caches between tables."""

    def __init__(self, files: dict[str, str]):
        self._files = files
        self._caches: dict[str, PivotCache] = {}

    def _read(self, name: str, root: str, dxf_ids: dict[str, int] | None = None) -> ET.Element:
        if name not in self._files:
            raise ValueError(f"missing pivot file data/pivots/{name}")
        try:
            tree = ET.fromstring(renumber_dxfs(self._files[name], dxf_ids or {}))
        except ET.ParseError as error:
            raise ValueError(f"data/pivots/{name}: not valid XML: {error}") from None
        if tree.tag != f"{{{_MAIN}}}{root}":
            raise ValueError(f"data/pivots/{name}: <{root}> expected, not <{tree.tag.rsplit('}', 1)[-1]}>")
        for element in tree.iter():  # the indentation
            if len(element) and not (element.text or "").strip():
                element.text = None
            if not (element.tail or "").strip():
                element.tail = None
        return tree

    def cache(self, entry: dict[str, Any]) -> PivotCache:
        """The cache of an entry of a sheet or of the workbook."""
        name = entry["cache"]
        if name not in self._caches:
            cache = PivotCache(self._read(f"{name}.xml", "pivotCacheDefinition"))
            if f"{name}_records.xml" in self._files:
                cache.records = PivotRecords(self._read(f"{name}_records.xml", "pivotCacheRecords"))
            self._caches[name] = cache
        cache = self._caches[name]
        cache.links = entry.get("cacheRels") or cache.links
        cache.ext = entry.get("cacheExtLst") or cache.ext
        return cache

    def loose_cache(self, entry: dict[str, Any]) -> PivotCache:
        """A cache of the workbook without a pivot table (openpyxl_fixes writes it)."""
        cache = self.cache(entry)
        cache.cacheId = int(entry["cacheId"])
        return cache

    def table(self, entry: dict[str, Any], dxf_ids: dict[str, int] | None = None) -> PivotTable:
        """``dxf_ids``: ``{exported id: new id}`` of the formats the table uses."""
        pivot = PivotTable(self._read(entry["table"], "pivotTableDefinition", dxf_ids))
        if not re.fullmatch(r"\d+", pivot.tree.get("cacheId", "")):
            raise ValueError(f"data/pivots/{entry['table']}: cacheId is missing or not a number")
        pivot.ext = entry.get("extLst")
        if not entry.get("cache"):
            raise ValueError(f"the pivot table {entry['table']} has no cache")
        pivot.cache = self.cache(entry)
        return pivot


def describe(xml: str) -> str | None:
    """'name at D1:E4' for summaries."""
    name = re.search(r'<pivotTableDefinition[^>]*\bname="([^"]*)"', xml)
    ref = re.search(r'<location[^>]*\bref="([^"]*)"', xml)
    if not name:
        return None
    return name.group(1) + (f" at {ref.group(1)}" if ref else "")
