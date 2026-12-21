"""Filesystem-safe file names, and the names of sheets with their parts."""

import re
import zipfile
from xml.etree import ElementTree

from openpyxl.packaging.relationship import get_dependents
from openpyxl.xml.constants import REL_NS

_UNSAFE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_RESERVED = {"con", "prn", "aux", "nul"} | {f"com{i}" for i in range(1, 10)} | {f"lpt{i}" for i in range(1, 10)}


def safe_file_name(name: str, default: str = "sheet") -> str:
    """Replace characters that are invalid on common filesystems."""
    base = _UNSAFE.sub("_", name).strip(" .") or default
    stem = base.split(".", 1)[0]
    if stem.lower() in _RESERVED:
        base = f"_{base}"
    return base


def workbook_sheets(archive: zipfile.ZipFile) -> list[tuple[str, str, str]]:
    """``(name, part, relationship type)`` of the sheets the workbook lists.

    What openpyxl's ``WorkbookParser`` gives; but that reads the whole
    workbook each time, with its links to other workbooks, and this is
    needed a dozen times per export."""
    rels = {rel.Id: rel for rel in get_dependents(archive, "xl/_rels/workbook.xml.rels")}
    result = []
    for element in ElementTree.fromstring(archive.read("xl/workbook.xml")):
        if isinstance(element.tag, str) and element.tag.rsplit("}", 1)[-1] == "sheets":
            for sheet in element:
                rel_id = sheet.get(f"{{{REL_NS}}}id")
                if rel_id:  # (openpyxl leaves out the others too, with a warning)
                    rel = rels[rel_id]
                    result.append((sheet.get("name"), rel.target, rel.Type))
    return result
