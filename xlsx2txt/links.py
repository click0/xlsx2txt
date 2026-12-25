"""Links to other workbooks, DDE servers and OLE objects (``xl/externalLinks``).

Formulas refer to them by number (``[1]Sheet1!A1``), so their order counts.
Each is kept as stored, not through openpyxl's model: it knows links to
workbooks only (a DDE link made the file unreadable), and took the first
relationship for the address, which can be the other address Excel 365 keeps
(``alternateUrls``)::

    model["workbook"]["externalLinks"] = [
        {"target": "other.xlsx", "targetMode": "External", "type": "...", "xml": "<externalLink ...>",
         "rels": {"rId2": {"type": "...", "target": "https://...", "external": True}}},   # optional
        {"xml": "<externalLink ...><ddeLink .../></externalLink>"},
    ]
"""

import re
import zipfile
from typing import Any
from xml.etree import ElementTree

from openpyxl.packaging.relationship import Relationship, RelationshipList, get_rels_path

_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
EXTERNAL_LINK_REL = f"{_REL}/externalLink"
_PATH_REL = f"{_REL}/externalLinkPath"
_DECLARATION = re.compile(r"^\ufeff?\s*<\?xml[^>]*\?>\s*")


def _main_id(tree: ElementTree.Element) -> str | None:
    """The relationship of the linked file (``<externalBook r:id>``, ``<oleLink r:id>``)."""
    return next((child.get(f"{{{_REL}}}id") for child in tree if child.get(f"{{{_REL}}}id")), None)


def read_external_links(path) -> list[dict[str, Any]]:
    """The links of a workbook, in the order formulas count them."""
    from xlsx2txt.package import _rels_of

    result = []
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        rels = {rel["id"]: rel for rel in _rels_of(archive, names, "xl/_rels/workbook.xml.rels", "xl/workbook.xml")
                if rel["type"] == EXTERNAL_LINK_REL}
        if not rels:
            return []
        for reference in ElementTree.fromstring(archive.read("xl/workbook.xml")).iter():
            if not reference.tag.endswith("}externalReference"):
                continue
            part = rels.get(reference.get(f"{{{_REL}}}id"), {}).get("part")
            if part not in names:
                raise ValueError(f"the workbook has no part {part or reference.attrib} for its external link "
                                 f"[{len(result) + 1}]")
            content = archive.read(part)
            main = _main_id(ElementTree.fromstring(content))
            links = {rel["id"]: rel for rel in _rels_of(archive, names, get_rels_path(part), part) if rel["id"]}
            entry: dict[str, Any] = {}
            if main in links:
                link = links.pop(main)
                entry = {"target": link["target"]}
                if link.get("external"):
                    entry["targetMode"] = "External"
                entry["type"] = link["type"]
            entry["xml"] = _DECLARATION.sub("", content.decode("utf-8"))
            if links:
                entry["rels"] = {rel_id: {key: rel[key] for key in ("type", "target", "external") if key in rel}
                                 for rel_id, rel in sorted(links.items())}
            result.append(entry)
    return result


class StoredLink:
    """A link openpyxl writes with the workbook in place of its ExternalLink."""

    mime_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"
    _rel_type = "externalLink"
    _id = 1

    def __init__(self, data: dict[str, Any]):
        try:
            tree = ElementTree.fromstring(data["xml"])
        except ElementTree.ParseError as error:
            raise ValueError(f"not valid XML: {error}") from None
        if tree.tag.rsplit("}", 1)[-1] != "externalLink":
            raise ValueError(f"<externalLink> expected, not <{tree.tag.rsplit('}', 1)[-1]}>")
        self.xml = data["xml"]
        self.rels = RelationshipList()
        if "target" in data:
            self.rels.append(Relationship(Id=_main_id(tree) or "rId1", Type=data.get("type", _PATH_REL),
                                          Target=data["target"], TargetMode=data.get("targetMode", "External")))
        for rel_id, rel in (data.get("rels") or {}).items():
            self.rels.append(Relationship(Id=rel_id, Type=rel["type"], Target=rel["target"],
                                          TargetMode="External" if rel.get("external") else None))

    @property
    def path(self) -> str:
        return f"/xl/externalLinks/externalLink{self._id}.xml"

    def write(self, archive, manifest) -> None:
        archive.writestr(self.path[1:], '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + self.xml)
        if len(self.rels):
            archive.writestr(get_rels_path(self.path)[1:], ElementTree.tostring(self.rels.to_tree()))
        manifest.append(self)


def describe(link: dict[str, Any]) -> str:
    """What a link points at, for summaries."""
    if "target" in link:
        return link["target"]
    dde = re.search(r'<(?:\w+:)?ddeLink\b[^>]*\bddeService="([^"]*)"[^>]*\bddeTopic="([^"]*)"', link.get("xml", ""))
    return f"DDE {dde.group(1)}|{dde.group(2)}" if dde else "?"
