"""Semantic comparison of two xlsx2txt models."""

import hashlib
import html
import json
import re
from typing import Any
from xml.parsers import expat

from xlsx2txt import controls
from xlsx2txt.exporter import record_type
from xlsx2txt.shapes import DIAGRAM_KINDS, relationship_ids, without_part_names
from xlsx2txt.shapes import normalized as normalized_shapes
from xlsx2txt.package import ribbon_relationships
from xlsx2txt.xmlfrag import local_name

# Properties rewritten by Excel/openpyxl on every save.
VOLATILE_PROPERTIES = {"modified"}

_PART_KEYS = {
    "fonts": "font",
    "fills": "fill",
    "borders": "border",
    "alignments": "alignment",
    "protections": "protection",
}


def _style_parts(styles: dict[str, Any], entry: dict[str, Any], where: str) -> dict[str, Any]:
    """The font, fill, border... a cell or named style refers to."""
    result = {}
    for part, key in _PART_KEYS.items():
        try:
            result[key] = styles[part][entry[key]]
        except (IndexError, KeyError, TypeError):
            raise ValueError(f"{where}.{key}: invalid reference {entry.get(key)!r} (data/styles/{part}.json)") from None
    return result


def resolve_style(styles: dict[str, Any], index: int | None) -> dict[str, Any]:
    """Expand a cell style index into a full style description."""
    cell_styles = styles.get("cellStyles") or []
    if not cell_styles:
        return {}
    try:
        style = cell_styles[index or 0]
    except (IndexError, TypeError):
        raise ValueError(f"Invalid style index {index!r} (data/styles/cellStyles.json has {len(cell_styles)})") from None
    result = _style_parts(styles, style, f"cellStyles[{index or 0}]")
    result["numFmt"] = style.get("numFmt", "General")
    if style.get("numFmtId"):  # a built-in format of some languages
        result["numFmtId"] = style["numFmtId"]
    if style.get("style"):
        result["namedStyle"] = style["style"]
    if style.get("extLst"):  # e.g. a checkbox in the cell
        result["extLst"] = style["extLst"]
    for flag in ("quotePrefix", "pivotButton"):
        if style.get(flag):
            result[flag] = True
    return result


def _named_styles(styles: dict[str, Any]) -> dict[str, dict[str, Any]]:
    result = {}
    for entry in styles.get("namedStyles") or []:
        resolved = _style_parts(styles, entry, f"namedStyles {entry.get('name')!r}")
        resolved["numFmt"] = entry.get("numFmt", "General")
        for key in ("builtinId", "iLevel", "hidden", "customBuiltin", "excludes"):
            if key in entry:
                resolved[key] = entry[key]
        result[entry.get("name")] = resolved
    return result


def _fmt(value: Any) -> str:
    text = repr(value)
    return text if len(text) <= 60 else text[:57] + "..."


def _diff_values(path: str, a: Any, b: Any, out: list[str]) -> None:
    if a == b:
        return
    if isinstance(a, dict) and isinstance(b, dict):
        for key in list(a) + [k for k in b if k not in a]:
            if key not in b:
                out.append(f"{path}.{key}: removed (was {_fmt(a[key])})")
            elif key not in a:
                out.append(f"{path}.{key}: added {_fmt(b[key])}")
            else:
                _diff_values(f"{path}.{key}", a[key], b[key], out)
        return
    out.append(f"{path}: {_fmt(a)} -> {_fmt(b)}")


def _cell_view(record: dict[str, Any] | None, styles: dict[str, Any], ignore_cached: bool) -> dict[str, Any]:
    record = dict(record or {})
    if record == {"s": 0}:  # not the same as no cell: over the format of its row or column
        record["defaultFormat"] = True
    index = record.pop("s", 0)
    if ignore_cached and record.get("t") == "f":
        record.pop("v", None)
        record.pop("vt", None)
    record["style"] = resolve_style(styles, index)
    if "t" not in record and (kind := record_type(record)):  # written by hand without it
        record["t"] = kind
    if record.get("t") == "f" and record.get("fType") != "dataTable":
        formula = record["f"] if "f" in record else record.pop("v", None)  # {"v": "=A1"}
        if isinstance(formula, str):
            record["f"] = formula if formula.startswith("=") else "=" + formula
    return record


def _dims_view(dims: dict[str, Any], styles: dict[str, Any]) -> dict[str, Any]:
    result = {}
    default = resolve_style(styles, 0)
    for kind in ("columns", "rows"):
        entries = {}
        for key, data in dims.get(kind, {}).items():
            data = dict(data)
            # openpyxl cannot write a zero width: a hidden 0-width column comes
            # back with the default width 13. Both look the same in Excel.
            if kind == "columns" and data.get("hidden") and data.get("width") in (0, 13):
                data.pop("width")
            if "s" in data:
                data["style"] = resolve_style(styles, data.pop("s"))
                # The default format on a column is no format (on a row it
                # goes over those of the columns).
                if kind == "columns" and data["style"] == default:
                    del data["style"]
            entries[key] = data
        result[kind] = entries
    return result


def _diff_shapes(prefix: str, shapes_a: list, shapes_b: list, out: list[str]) -> None:
    xml_a = normalized_shapes(shapes_a)
    xml_b = normalized_shapes(shapes_b)
    names_a = [s.get("name") for s in shapes_a]
    names_b = [s.get("name") for s in shapes_b]
    # Pair shapes by name when names identify them, otherwise by position.
    if None not in names_a + names_b and len(set(names_a)) == len(names_a) and len(set(names_b)) == len(names_b):
        keys_a, keys_b = names_a, names_b
    else:
        keys_a, keys_b = list(range(len(shapes_a))), list(range(len(shapes_b)))
    index_b = {key: i for i, key in enumerate(keys_b)}
    for i, key in enumerate(keys_a):
        label = f"{prefix} shape {shapes_a[i].get('name', i + 1)!r}"
        if key not in index_b:
            out.append(f"{label}: removed")
            continue
        j = index_b[key]
        if xml_a[i] != xml_b[j]:
            same_text = shapes_a[i].get("text") == shapes_b[j].get("text")
            out.append(f"{label}: {'changed' if same_text else 'text changed'}")
    for j, key in enumerate(keys_b):
        if key not in keys_a:
            out.append(f"{prefix} shape {shapes_b[j].get('name', j + 1)!r}: added")


def _diff_threads(prefix: str, threads_a: list, threads_b: list, out: list[str]) -> None:
    by_id_a = {t.get("id"): t for t in threads_a}
    by_id_b = {t.get("id"): t for t in threads_b}
    for key in list(by_id_a) + [k for k in by_id_b if k not in by_id_a]:
        a, b = by_id_a.get(key), by_id_b.get(key)
        label = f"{prefix} comment at {(a or b).get('ref')} {key}"
        if b is None:
            out.append(f"{label}: removed")
        elif a is None:
            out.append(f"{label}: added {_fmt(b.get('text'))}")
        elif a.get("text") != b.get("text"):
            out.append(f"{label}: {_fmt(a.get('text'))} -> {_fmt(b.get('text'))}")
        elif a != b:
            _diff_values(label, {k: v for k, v in a.items() if k != "text"},
                         {k: v for k, v in b.items() if k != "text"}, out)


def _diff_extensions(prefix: str, exts_a: list, exts_b: list, out: list[str]) -> None:
    for i in range(max(len(exts_a), len(exts_b))):
        a = exts_a[i] if i < len(exts_a) else None
        b = exts_b[i] if i < len(exts_b) else None
        label = f"{prefix} extension {(a or b).get('type')!r}"
        if b is None:
            out.append(f"{label}: removed")
        elif a is None:
            out.append(f"{label}: added")
        elif _normalized_links(a) != _normalized_links(b):  # relationship ids change on import
            out.append(f"{label}: changed")


def _diff_elements(prefix: str, elements_a: list, elements_b: list, out: list[str]) -> None:
    by_name_a = {local_name(x): x for x in elements_a}
    by_name_b = {local_name(x): x for x in elements_b}
    for name in list(by_name_a) + [n for n in by_name_b if n not in by_name_a]:
        if name not in by_name_b:
            out.append(f"{prefix} <{name}>: removed")
        elif name not in by_name_a:
            out.append(f"{prefix} <{name}>: added")
        elif by_name_a[name] != by_name_b[name]:
            out.append(f"{prefix} <{name}>: changed")


_REL_ID_ATTR = re.compile(r'\br:id="([^"]*)"')
_CACHE_ROOT = re.compile(r"<pivotCacheDefinition\b[^>]*>")


def _without_records_id(xml: Any) -> Any:
    """A pivot cache without the id of its records: openpyxl sets it on
    import (exports before 0.9.7 have it)."""
    root = _CACHE_ROOT.match(xml) if isinstance(xml, str) else None
    if not root or ' r:id="' not in root.group(0):
        return xml
    start = re.sub(r' r:id="[^"]*"', "", root.group(0))
    rest = xml[root.end():]
    if "r:" not in rest:  # the namespace was declared for the id only
        start = re.sub(r' xmlns:r="[^"]*"', "", start)
    return start + rest


def _normalized_links(value: Any) -> Any:
    """Parts kept with an extension, a sheet element or the workbook,
    compared by content: their part names and relationship ids change on
    import."""
    if isinstance(value, list):
        items = [_normalized_links(v) for v in value]
        return sorted(items, key=lambda v: json.dumps(v, sort_keys=True))
    if not isinstance(value, dict):
        return value
    files = {k: v.get("file") or v.get("target") for k, v in (value.get("parts") or {}).items()}
    result = {}
    for key, item in value.items():
        if key == "part":
            continue
        if key in ("parts", "rels") and isinstance(item, dict):
            result[key] = sorted((_normalized_links(v) for v in item.values()),
                                 key=lambda v: json.dumps(v, sort_keys=True))
        elif key == "xml" and isinstance(item, str) and files:
            result[key] = _REL_ID_ATTR.sub(lambda m: f'r:id="{files.get(m.group(1), m.group(1))}"', item)
        else:
            result[key] = _normalized_links(item)
    return result


_DXF_REF = re.compile(r'\b(\w*[dD]xfId)="(\d+)"')


def _dxf_content(dxfs: dict[str, Any]):
    """A replacement for ``_DXF_REF`` matches: the format in place of its id."""
    def content(match: re.Match) -> str:
        dxf = json.loads(json.dumps(dxfs.get(match.group(2))))
        if dxf and "numFmt" in dxf:
            dxf["numFmt"].pop("id", None)
        return f"{match.group(1)}={json.dumps(dxf, sort_keys=True)!r}"
    return content


def _pivots_with_dxfs(model: dict[str, Any]) -> dict[str, str]:
    """The pivot files with the formats of the tables (``<format dxfId>``,
    stored in their sheet's ``dxfs``) in place of the ids."""
    owners = {entry.get("table"): sheet.get("dxfs") or {}
              for sheet in model.get("sheets", []) for entry in sheet.get("pivotTables", [])}
    return {name: _without_records_id(_DXF_REF.sub(_dxf_content(owners[name]), xml) if name in owners else xml)
            for name, xml in (model.get("pivots") or {}).items()}


def _without_part_names(charts: list[dict]) -> list[dict]:
    return [{**chart, "rels": without_part_names(chart["rels"])} if chart.get("rels") else chart for chart in charts]


def _with_dxfs(sheet: dict[str, Any]) -> dict[str, Any]:
    """Tables and the auto filter with their differential formats written in
    place of the ids, which change on import (equal formats are merged and
    custom number format ids renumbered)."""
    content = _dxf_content(sheet.get("dxfs") or {})

    result = {k: v for k, v in sheet.items() if k != "dxfs"}
    if "linkedElements" in result:
        result["linkedElements"] = _normalized_links(result["linkedElements"])
    if "charts" in result:
        result["charts"] = _without_part_names(result["charts"])
    if "tables" in result:
        result["tables"] = [_DXF_REF.sub(content, xml) for xml in result["tables"]]
    if isinstance(result.get("autoFilter"), dict):
        result["autoFilter"] = dict(result["autoFilter"], xml=_DXF_REF.sub(content, result["autoFilter"]["xml"]))
    return result


def _diff_sheet(name: str, a: dict[str, Any], b: dict[str, Any],
                styles_a: dict[str, Any], styles_b: dict[str, Any],
                ignore_cached: bool, out: list[str]) -> None:
    prefix = f"[{name}]"
    a, b = _with_dxfs(a), _with_dxfs(b)
    skip = {"cells", "dimensions", "name", "shapes", "extensions", "threadedComments", "xmlElements"}
    if ignore_cached:
        # Derived from the cells: empty cells with a default look are not exported.
        skip.add("usedRange")
    for key in list(a) + [k for k in b if k not in a]:
        if key in skip:
            continue
        _diff_values(f"{prefix} {key}", a.get(key), b.get(key), out)

    _diff_shapes(prefix, a.get("shapes", []), b.get("shapes", []), out)
    _diff_threads(prefix, a.get("threadedComments", []), b.get("threadedComments", []), out)
    _diff_extensions(prefix, a.get("extensions", []), b.get("extensions", []), out)
    _diff_elements(prefix, a.get("xmlElements", []), b.get("xmlElements", []), out)

    _diff_values(
        f"{prefix} dimensions",
        _dims_view(a.get("dimensions", {}), styles_a),
        _dims_view(b.get("dimensions", {}), styles_b),
        out,
    )

    cells_a = a.get("cells", {})
    cells_b = b.get("cells", {})
    default_a = _cell_view(None, styles_a, ignore_cached)
    default_b = _cell_view(None, styles_b, ignore_cached)
    for coord in list(cells_a) + [c for c in cells_b if c not in cells_a]:
        view_a = _cell_view(cells_a.get(coord), styles_a, ignore_cached)
        view_b = _cell_view(cells_b.get(coord), styles_b, ignore_cached)
        if view_a == view_b:
            continue
        if coord not in cells_a and view_a == default_a:
            out.append(f"{prefix} {coord}: added {_fmt(cells_b[coord].get('f', cells_b[coord].get('v')))}")
        elif coord not in cells_b and view_b == default_b:
            out.append(f"{prefix} {coord}: removed (was {_fmt(cells_a[coord].get('f', cells_a[coord].get('v')))})")
        else:
            _diff_values(f"{prefix} {coord}", view_a, view_b, out)


def _diff_files(folder: str, files_a: dict[str, Any], files_b: dict[str, Any], out: list[str]) -> None:
    for name in sorted(set(files_a) | set(files_b)):
        if files_a.get(name) != files_b.get(name):
            state = "added" if name not in files_a else "removed" if name not in files_b else "changed"
            out.append(f"{folder}/{name}: {state}")


def _without_shapes(workbook: dict[str, Any]) -> dict[str, list]:
    """Take the shapes of the chart sheets out of (a copy of) workbook.json."""
    chartsheets = workbook.get("chartsheets", [])
    if chartsheets:
        workbook["chartsheets"] = [
            {k: _without_part_names(v) if k == "charts" else v for k, v in sheet.items() if k != "shapes"}
            for sheet in chartsheets]
    return {sheet.get("name"): sheet.get("shapes", []) for sheet in chartsheets}


def diff_models(a: dict[str, Any], b: dict[str, Any], ignore_cached: bool = False) -> list[str]:
    """Return a human readable list of differences between two models."""
    out: list[str] = []

    wb_a = dict(a["workbook"])
    wb_b = dict(b["workbook"])
    _diff_elements("workbook", wb_a.pop("xmlElements", []), wb_b.pop("xmlElements", []), out)
    _diff_extensions("workbook", wb_a.pop("extensions", []), wb_b.pop("extensions", []), out)
    chart_shapes = [_without_shapes(wb) for wb in (wb_a, wb_b)]
    for name in sorted(set(chart_shapes[0]) & set(chart_shapes[1])):  # (a sheet added or removed is reported below)
        _diff_shapes(f"[{name}]", chart_shapes[0][name], chart_shapes[1][name], out)
    if ignore_cached and wb_b.get("calculation", {}).get("fullCalcOnLoad") \
            and "fullCalcOnLoad" not in wb_a.get("calculation", {}):
        # Restored files ask Excel to recalculate: formula results are not written.
        wb_b["calculation"] = {k: v for k, v in wb_b["calculation"].items() if k != "fullCalcOnLoad"}
        if not wb_b["calculation"]:
            del wb_b["calculation"]
    if ignore_cached:  # restored files name xlsx2txt when they have no results
        for wb in (wb_a, wb_b):
            kept = {k: v for k, v in (wb.pop("extendedProperties", None) or {}).items() if k != "application"}
            if kept:
                wb["extendedProperties"] = kept
    for wb in (wb_a, wb_b):
        if "parts" in wb:
            wb["parts"] = {owner: _normalized_links(entries) for owner, entries in wb["parts"].items()}
    props_a = {k: v for k, v in wb_a.pop("properties", {}).items() if k not in VOLATILE_PROPERTIES}
    props_b = {k: v for k, v in wb_b.pop("properties", {}).items() if k not in VOLATILE_PROPERTIES}
    _diff_values("workbook.properties", props_a, props_b, out)
    _diff_values("workbook", wb_a, wb_b, out)
    _diff_values("tableStyles", a["styles"].get("tableStyles") or {}, b["styles"].get("tableStyles") or {}, out)
    _diff_values("colors", a["styles"].get("colors") or {}, b["styles"].get("colors") or {}, out)
    _diff_values("dxfs", a["styles"].get("dxfs") or [], b["styles"].get("dxfs") or [], out)
    named_a = _named_styles(a["styles"])
    named_b = _named_styles(b["styles"])
    for name in list(named_a) + [n for n in named_b if n not in named_a]:
        if name not in named_b:
            out.append(f"style {name!r}: removed")
        elif name not in named_a:
            out.append(f"style {name!r}: added")
        else:
            _diff_values(f"style {name!r}", named_a[name], named_b[name], out)

    sheets_a = {s["name"]: s for s in a["sheets"]}
    sheets_b = {s["name"]: s for s in b["sheets"]}
    for name in sheets_a:
        if name not in sheets_b:
            out.append(f"[{name}] sheet removed")
    for name in sheets_b:
        if name not in sheets_a:
            out.append(f"[{name}] sheet added")
    for name in sheets_a:
        if name in sheets_b:
            _diff_sheet(name, sheets_a[name], sheets_b[name], a["styles"], b["styles"], ignore_cached, out)

    if (a.get("theme") or None) != (b.get("theme") or None):
        out.append("theme: changed")
    if (a.get("metadata") or None) != (b.get("metadata") or None):
        out.append("metadata.xml: changed")

    # Files kept as they are: folder (as in the messages) and model key.
    for folder, store in (("media", "media"), ("printer", "printerSettings"), ("charts", "chartParts"),
                          ("diagrams", "diagrams"), ("embeddings", "embeddings"), ("richData", "richData"),
                          ("parts", "parts"), ("extensions", "extensionParts")):
        _diff_files(folder, a.get(store) or {}, b.get(store) or {}, out)

    pivots_a, pivots_b = _pivots_with_dxfs(a), _pivots_with_dxfs(b)
    _diff_files("pivots", pivots_a, pivots_b, out)
    _diff_files("vba/modules", a.get("vbaSources") or {}, b.get("vbaSources") or {}, out)

    vba_a = a.get("vba") or {}
    vba_b = b.get("vba") or {}
    for name in sorted(set(vba_a) | set(vba_b)):
        if name == "_rels/.rels" and name in vba_a and name in vba_b:
            # The package's relationships, kept for the ribbon customisation
            # they link; openpyxl writes the others its own way.
            ribbons = [sorted((rel["type"], rel["target"].lstrip("/")) for rel in ribbon_relationships(rels))
                       for rels in (vba_a[name], vba_b[name])]
            if ribbons[0] != ribbons[1]:
                out.append(f"vba/{name}: changed")
            continue
        if vba_a.get(name) != vba_b.get(name):
            state = "added" if name not in vba_a else "removed" if name not in vba_b else "changed"
            out.append(f"vba/{name}: {state}")

    return out


# Files with parts kept as they are: folder and model key.
_KEPT_FILES = (("charts", "chartParts"), ("diagrams", "diagrams"), ("extensions", "extensionParts"), ("parts", "parts"),
               ("richData", "richData"))


def _broken_files(model: dict[str, Any]) -> list[str]:
    """Files of parts whose XML was broken by hand or by a merge. A file that
    is as it was exported (its name has the hash of its content) is left
    alone: Excel may have written it so."""
    result = []
    for folder, store in _KEPT_FILES:
        for name, content in sorted((model.get(store) or {}).items()):
            if not name.lower().endswith((".xml", ".vml")):
                continue
            content = content.encode("utf-8") if isinstance(content, str) else content
            if f"_{hashlib.sha256(content).hexdigest()[:16]}." in name:
                continue
            if name.lower().endswith(".vml"):  # has HTML in it, which is not XML
                if not content.rstrip().endswith(b"</xml>"):
                    result.append(f"data/{folder}/{name}: the file is cut off")
                continue
            try:
                expat.ParserCreate(namespace_separator=" ").Parse(content, True)
            except (expat.ExpatError, LookupError) as error:
                result.append(f"data/{folder}/{name}: not valid XML: {error}")
    return result


def _leads_nowhere(rel: Any, linked: bool) -> str | None:
    """Why a relationship is none: it has no type, or neither a file nor a
    target. ``linked``: a target needs no mark that it is external."""
    if not isinstance(rel, dict):
        return None if isinstance(rel, str) and rel else "it names nothing"  # ({id: file name})
    if not isinstance(rel.get("type"), str) or not rel["type"]:
        return "it has no type"
    if "file" in rel:
        return None
    target = rel.get("target")
    if not isinstance(target, str) or not target:
        return "it has neither a file nor a target"
    if not linked and not rel.get("external") and not target.startswith("#"):
        return f"its target {target!r} is neither external nor a place in the workbook (#Sheet1!A1)"
    return None


def _dangling(what: str, xml: Any, rels: dict | None, key: str = "rels", own: int = 0) -> list[str]:
    """Relationships the XML of something names that are not there, or lead
    nowhere: Excel repairs such a file. ``own``: how many of them are kept
    another way."""
    if isinstance(xml, bytes):
        xml = xml.decode("utf-8", errors="replace")
    if not isinstance(xml, str):
        return []
    rels = rels or {}
    named = sorted(set(relationship_ids(xml)))
    result = [f"{what}: {rel_id} of its {key}: {reason}" for rel_id in named
              if rel_id in rels and (reason := _leads_nowhere(rels[rel_id], linked=key == "parts"))]
    missing = [rel_id for rel_id in named if rel_id not in rels]
    if len(missing) > own:
        result.append(f"{what}: its XML refers to {', '.join(missing)}, which its {key} do not have")
    return result


def _dangling_chart(what: str, xml: Any, rels: dict | None, chart_parts: dict) -> list[str]:
    """:func:`_dangling` for a chart and the parts it uses, and those they use."""
    result = _dangling(what, xml, rels)
    for rel in (rels or {}).values():
        if isinstance(rel, dict) and rel.get("type") != "image" and rel.get("file") in chart_parts:
            result.extend(_dangling_chart(f"{what}: {rel['file']}", chart_parts[rel["file"]], rel.get("rels"), chart_parts))
    return result


def _missing_files(rels: dict[str, dict], media: dict, chart_parts: dict) -> list[str]:
    """The files a chart, or a part of it, refers to that are not there."""
    result = []
    for rel in rels.values():
        if rel.get("external"):
            continue
        folder, store = ("media", media) if rel.get("type") == "image" else ("charts", chart_parts)
        if rel.get("file") not in store:
            result.append(f"data/{folder}/{rel.get('file')}")
        result.extend(_missing_files(rel.get("rels") or {}, media, chart_parts))
    return result


def validate_model(model: dict[str, Any]) -> list[str]:
    """Check internal consistency of a model (style references, names...)."""
    errors = []
    sheets = list(model.get("sheets", [])) + list(model.get("workbook", {}).get("chartsheets", []))
    if not sheets:
        errors.append("the workbook has no sheets: Excel needs at least one")
    elif all(sheet.get("state", "visible") != "visible" for sheet in sheets):
        errors.append("every sheet is hidden: Excel needs at least one visible sheet")
    styles = model.get("styles", {})
    cell_styles = styles.get("cellStyles", [])
    named = {entry.get("name") for entry in styles.get("namedStyles") or []} | {"Normal"}
    for kind, entries in (("cellStyles", cell_styles), ("namedStyles", styles.get("namedStyles") or [])):
        for i, style in enumerate(entries):
            for part, key in _PART_KEYS.items():
                ref = style.get(key)
                if not isinstance(ref, int) or not 0 <= ref < len(styles.get(part, [])):
                    errors.append(f"{kind}[{i}].{key}: invalid reference {ref!r}")
    for i, style in enumerate(cell_styles):
        if style.get("style") and style["style"] not in named:
            errors.append(f"cellStyles[{i}].style: unknown named style {style['style']!r}")

    names = [s.get("name") for s in model.get("sheets", [])]
    chartsheet_names = [c.get("name") for c in model.get("workbook", {}).get("chartsheets", [])]
    all_names = names + chartsheet_names
    if len({n.lower() for n in all_names if n}) != len(all_names):
        errors.append("duplicate or empty sheet names (upper and lower case are the same)")
    for name in all_names:
        plain = re.sub(r"_x[0-9A-Fa-f]{4}_", " ", name or "")  # an escaped character
        if name and (len(plain.encode("utf-16-le")) > 2 * 31 or re.search(r"[\\/*?:\[\]]|^'|'$", name)):
            errors.append(f"[{name}] a sheet name has at most 31 characters, none of \\ / * ? : [ ], "
                          "and no apostrophe at an end")
    listed = model.get("workbook", {}).get("sheets")
    if listed is not None and listed != names:
        errors.append("workbook.sheets does not match the sheet index")
    for sheet in model.get("sheets", []):
        if sheet.get("type") not in (None, "macrosheet", "intlMacrosheet", "dialogsheet"):
            errors.append(f"[{sheet.get('name')}] unknown sheet type {sheet['type']!r}")

    errors.extend(_broken_files(model))
    part_files = model.get("parts") or {}

    def check_part(entry: dict, owner: str) -> None:
        if not entry.get("external") and entry.get("file") not in part_files:
            errors.append(f"{owner}: file not found: data/parts/{entry.get('file')}")
        elif str(entry.get("file")).endswith(".xml"):
            errors.extend(_dangling(f"{owner}: {entry['file']}", part_files[entry["file"]], entry.get("rels")))
        for child in (entry.get("rels") or {}).values():
            check_part(child, owner)
    tables = {html.unescape(name.group(1)) for sheet in model.get("sheets", []) for xml in sheet.get("tables", [])
              for name in re.finditer(r'<(?:\w+:)?table\b[^>]*?\sdisplayName="([^"]*)"', xml)}
    owners = {"package", "workbook", *(f"sheet:{name}" for name in all_names), *(f"table:{name}" for name in tables)}
    for owner, entries in (model.get("workbook", {}).get("parts") or {}).items():
        if owner not in owners:  # renamed or removed by hand
            errors.append(f"workbook.json: parts: there is no {owner.replace(':', ' ', 1)!r} "
                          "(rename the entry with it, or remove it)")
        for entry in entries:
            check_part(entry, f"parts of {owner}")

    for number, link in enumerate(model.get("workbook", {}).get("externalLinks") or [], start=1):
        errors.extend(_dangling(f"external link [{number}]", link.get("xml"), link.get("rels"),
                                own=1 if "target" in link else 0))
        if "target" in link:
            reason = _leads_nowhere({"type": "externalLinkPath", "external": link.get("targetMode", "External") == "External",
                                     **{key: link[key] for key in ("type", "target") if key in link}}, linked=False)
            if reason:
                errors.append(f"external link [{number}]: {reason}")
    for element in model.get("workbook", {}).get("extensions") or []:
        errors.extend(_dangling(f"workbook extension {element.get('type')!r}", element.get("xml"), element.get("parts"),
                                "parts"))
    rich_files = model.get("richData") or {}
    for entry in model.get("workbook", {}).get("richData") or []:
        if entry.get("file") not in rich_files:
            errors.append(f"rich data file not found: data/richData/{entry.get('file')}")
        errors.extend(_dangling(f"richData/{entry.get('file')}", rich_files.get(entry.get("file")), entry.get("rels")))
        for picture in (entry.get("rels") or {}).values():
            if picture not in (model.get("media") or {}):
                errors.append(f"picture of richData/{entry.get('file')} not found: data/media/{picture}")

    valid_types = {"s", "rs", "n", "b", "e", "d", "td", "f"}
    media = model.get("media") or {}
    pivots = model.get("pivots") or {}
    chart_parts = model.get("chartParts") or {}
    for rel in (model.get("workbook", {}).get("themeRels") or {}).values():
        if "file" in rel and rel["file"] not in media:
            errors.append(f"picture of the theme not found: data/media/{rel['file']}")
    for entry in model.get("workbook", {}).get("pivotCaches") or []:
        if f"{entry.get('cache')}.xml" not in pivots:
            errors.append(f"pivot file not found: data/pivots/{entry.get('cache')}.xml (workbook.pivotCaches)")
    for sheet in model.get("sheets", []) + model.get("workbook", {}).get("chartsheets", []):
        printer_file = sheet.get("printerSettings")
        if printer_file and printer_file not in (model.get("printerSettings") or {}):
            errors.append(f"[{sheet.get('name')}] printer settings not found: data/printer/{printer_file}")
        for entry in sheet.get("pivotTables", []):
            names = [entry.get("table")]
            if entry.get("cache"):
                names.append(f"{entry['cache']}.xml")
            for name in names:
                if name not in pivots:
                    errors.append(f"[{sheet.get('name')}] pivot file not found: data/pivots/{name}")
        person_ids = {p.get("id") for p in model.get("workbook", {}).get("persons") or []}
        for record in sheet.get("threadedComments", []):
            if record.get("personId") not in person_ids:
                errors.append(f"[{sheet.get('name')}] comment {record.get('id')}: unknown person "
                              f"{record.get('personId')!r} (workbook.persons)")
        for number, shape in enumerate(sheet.get("shapes", []), start=1):
            if not isinstance(shape.get("xml"), str) or not shape["xml"].startswith("<"):
                errors.append(f"[{sheet.get('name')}] shape {number}: no XML")
                continue
            errors.extend(_dangling(f"[{sheet.get('name')}] shape {number}", shape["xml"], shape.get("rels")))
            for rel in (shape.get("rels") or {}).values():
                if rel.get("type") in DIAGRAM_KINDS:
                    if rel.get("file") not in (model.get("diagrams") or {}):
                        errors.append(f"[{sheet.get('name')}] shape {number}: file not found: "
                                      f"data/diagrams/{rel.get('file')}")
                    for picture in (rel.get("rels") or {}).values():
                        if picture not in media:
                            errors.append(f"[{sheet.get('name')}] shape {number}: file not found: "
                                          f"data/media/{picture}")
                elif rel.get("type") == "chart":  # a chart openpyxl cannot read
                    errors.extend(f"[{sheet.get('name')}] shape {number}: file not found: {name}"
                                  for name in _missing_files({"": rel}, media, chart_parts))
                    errors.extend(_dangling_chart(f"[{sheet.get('name')}] shape {number}: its chart",
                                                  chart_parts.get(rel.get("file")), rel.get("rels"), chart_parts))
                elif "target" not in rel and rel.get("file") not in media:  # links have a target
                    errors.append(f"[{sheet.get('name')}] shape {number}: file not found: data/media/{rel.get('file')}")
        if sheet.get("background") and sheet["background"] not in media:
            errors.append(f"[{sheet.get('name')}] background picture not found: data/media/{sheet['background']}")
        for element in sheet.get("linkedElements", []) + sheet.get("extensions", []):
            errors.extend(_dangling(f"[{sheet.get('name')}] <{local_name(element.get('xml') or '')}>", element.get("xml"),
                                    element.get("parts"), "parts"))
        for key in ("formControls", "oleObjects", "vmlShapes"):
            for number, fragment in enumerate((sheet.get(key) or {}).get("vml") or [], start=1):
                if not isinstance(fragment, str) or not re.fullmatch(r"\s*<.*>\s*", fragment, re.S):
                    errors.append(f"[{sheet.get('name')}] {key}.vml: shape {number}: no XML")
        ole = sheet.get("oleObjects") or {}
        for rel_id in controls.rel_ids(ole.get("xml", "")):
            rel = (ole.get("rels") or {}).get(rel_id)
            folder, store = ("media", media) if rel and rel.get("type") == "image" else \
                ("embeddings", model.get("embeddings") or {})
            if rel is None:
                errors.append(f"[{sheet.get('name')}] embedded object: no file for {rel_id} (oleObjects.rels)")
            elif rel.get("external"):
                continue
            elif rel.get("file") not in store:
                errors.append(f"[{sheet.get('name')}] embedded object: file not found: data/{folder}/{rel.get('file')}")
        for picture in (ole.get("vmlRels") or {}).values():
            if picture not in media:
                errors.append(f"[{sheet.get('name')}] embedded object: picture not found: data/media/{picture}")
        form = sheet.get("formControls") or {}
        for rel in (form.get("rels") or {}).values():
            store, folder = (media, "media") if rel.get("type") == "image" else (model.get("embeddings") or {}, "embeddings")
            for name in [rel.get("file")] + list((rel.get("rels") or {}).values()):
                if name not in store:
                    errors.append(f"[{sheet.get('name')}] form control: file not found: data/{folder}/{name}")
        for picture in ((sheet.get("vmlShapes") or {}).get("vmlRels") or {}).values():
            if picture not in media:
                errors.append(f"[{sheet.get('name')}] legacy shape: picture not found: data/media/{picture}")
        for picture in (form.get("vmlRels") or {}).values():
            if picture not in media:
                errors.append(f"[{sheet.get('name')}] form control: picture not found: data/media/{picture}")
        for rel_id in controls.rel_ids(form.get("xml", "")):
            if rel_id not in (form.get("props") or {}) and rel_id not in (form.get("rels") or {}):
                errors.append(f"[{sheet.get('name')}] form control: no properties for {rel_id} (formControls.props)")
        pictures = sheet.get("headerFooterPictures")
        if pictures and not re.search(r"</(\w+:)?xml>\s*$", str(pictures.get("xml"))):
            errors.append(f"[{sheet.get('name')}] headerFooterPictures: no XML")
        for rel in (pictures or {}).get("rels", {}).values():
            if rel.get("file") not in media:
                errors.append(f"[{sheet.get('name')}] header/footer picture not found: data/media/{rel.get('file')}")
        for number, chart in enumerate(sheet.get("charts", []), start=1):
            errors.extend(f"[{sheet.get('name')}] chart {number}: file not found: {name}"
                          for name in _missing_files(chart.get("rels") or {}, media, chart_parts))
            errors.extend(_dangling_chart(f"[{sheet.get('name')}] chart {number}", chart.get("xml"), chart.get("rels"),
                                          chart_parts))
            errors.extend(_dangling(f"[{sheet.get('name')}] chart {number}: frame", chart.get("frame"),
                                    chart.get("frameRels"), "frameRels"))
            for rel in (chart.get("frameRels") or {}).values():
                if "file" in rel and rel["file"] not in media:
                    errors.append(f"[{sheet.get('name')}] chart {number}: file not found: data/media/{rel['file']}")
        for number, image in enumerate(sheet.get("images", []), start=1):
            errors.extend(_dangling(f"[{sheet.get('name')}] image {number}", image.get("pic"), image.get("rels")))
            if image.get("file") not in media:
                errors.append(f"[{sheet.get('name')}] image file not found: data/media/{image.get('file')}")
            for rel in (image.get("rels") or {}).values():
                if "file" in rel and rel["file"] not in media:
                    errors.append(f"[{sheet.get('name')}] picture file not found: data/media/{rel['file']}")
        for coord, record in sheet.get("cells", {}).items():
            where = f"[{sheet.get('name')}] {coord}"
            index = record.get("s", 0)
            if not isinstance(index, int) or not 0 <= index < max(len(cell_styles), 1):
                errors.append(f"{where}: invalid style index {index!r}")
            value_type = record_type(record)
            if value_type is not None and (not isinstance(value_type, str) or value_type not in valid_types):
                errors.append(f"{where}: unknown type {value_type!r}")
            if value_type == "f" and "f" not in record and "v" not in record and record.get("fType") != "dataTable":
                errors.append(f"{where}: formula cell without formula")
    return errors
