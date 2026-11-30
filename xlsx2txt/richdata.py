"""Pictures in cells: which picture a cell shows, for summaries.

A picture placed in a cell is stored as an error value with value metadata
(``vm``, 1-based) in ``xl/metadata.xml``; it points at a rich value in
``xl/richData/rdrichvalue.xml`` whose structure (``_localImage``) holds the
picture's position in ``richValueRel.xml``, which lists the relationships to
the pictures. The parts themselves are kept as they are (see
:func:`xlsx2txt.package.extract_rich_data`).
"""

from typing import Any
from xml.etree import ElementTree


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _children(element, name: str) -> list:
    return [child for child in element if _local(child.tag) == name]


def cell_pictures(model: dict[str, Any]) -> dict[int, str]:
    """``{vm: picture file in data/media/}`` for values that are pictures."""
    files = model.get("richData") or {}
    entries = model.get("workbook", {}).get("richData") or []
    try:
        metadata = ElementTree.fromstring(model["metadata"]) if model.get("metadata") else None
        values = ElementTree.fromstring(files["rdrichvalue.xml"])
        structures = ElementTree.fromstring(files["rdrichvaluestructure.xml"])
        rels_xml = ElementTree.fromstring(files["richValueRel.xml"])
    except (KeyError, ElementTree.ParseError):
        return {}
    if metadata is None:
        return {}
    rel_entry = next((e for e in entries if e.get("file") == "richValueRel.xml"), {})
    rel_ids = [next((v for k, v in rel.attrib.items() if _local(k) == "id"), None) for rel in rels_xml]
    pictures = [(rel_entry.get("rels") or {}).get(rel_id) for rel_id in rel_ids]

    structure_keys = []
    for structure in _children(structures, "s"):
        keys = [k.get("n") for k in _children(structure, "k")]
        structure_keys.append((structure.get("t"), keys))

    rich_values = []
    for value in _children(values, "rv"):
        kind, keys = structure_keys[int(value.get("s", 0))] if int(value.get("s", 0)) < len(structure_keys) \
            else (None, [])
        rich_values.append((kind, dict(zip(keys, (v.text for v in _children(value, "v"))))))

    # futureMetadata XLRICHVALUE: block i -> rich value index.
    rich_blocks = []
    types = [t.get("name") for block in _children(metadata, "metadataTypes") for t in _children(block, "metadataType")]
    for future in _children(metadata, "futureMetadata"):
        if future.get("name") == "XLRICHVALUE":
            rich_blocks = [next((int(e.get("i")) for e in block.iter() if _local(e.tag) == "rvb"), None)
                           for block in _children(future, "bk")]
    result = {}
    for container in _children(metadata, "valueMetadata"):
        for vm, block in enumerate(_children(container, "bk"), start=1):
            rc = next(iter(_children(block, "rc")), None)
            if rc is None or not 0 < int(rc.get("t", 0)) <= len(types) \
                    or types[int(rc.get("t")) - 1] != "XLRICHVALUE":
                continue
            index = int(rc.get("v", 0))
            if index >= len(rich_blocks) or rich_blocks[index] is None or rich_blocks[index] >= len(rich_values):
                continue
            kind, fields = rich_values[rich_blocks[index]]
            position = fields.get("_rvRel:LocalImageIdentifier")
            if kind == "_localImage" and position is not None and int(position) < len(pictures) \
                    and pictures[int(position)]:
                result[vm] = pictures[int(position)]
    return result
