"""Reading and writing the xlsx2txt directory layout.

Layout::

    .gitattributes                 (so that Git keeps line ends as they are)
    manifest.json
    data/workbook.json
    data/sheets/_index.json
    data/sheets/<Sheet>.json
    data/styles/{fonts,fills,borders,alignments,protections,cellStyles}.json
    data/styles/namedStyles.json   (optional, named styles other than Normal)
    data/styles/tableStyles.json   (optional, default and custom table styles)
    data/styles/colors.json        (optional, the color palette and recent colors)
    data/styles/dxfs.json          (optional, differential formats nothing refers to)
    data/theme/theme1.xml          (optional)
    data/media/image_<hash>.<ext>  (optional, images)
    data/pivots/*.xml              (optional, pivot tables and their caches)
    data/charts/*                  (optional, chart styles, colors, themes, shapes, embedded data)
    data/richData/*.xml            (optional, pictures in cells and rich data types)
    data/embeddings/object_<hash>.<ext> (optional, embedded objects, OLE)
    data/diagrams/*.xml            (optional, SmartArt diagrams, content add-ins)
    data/extensions/*.xml          (optional, slicers, timelines and their caches)
    data/parts/*                   (optional, data connections, queries, Power Query, XML maps, data model)
    data/printer/printer_<hash>.bin (optional, printer driver settings)
    data/metadata.xml              (optional, cell metadata: dynamic arrays)
    vba/xl/vbaProject.bin          (optional, .xlsm only)
    vba/modules/*.bas|cls|frm      (optional, VBA source code, read-only)
    _verify/checksums.json
"""

import hashlib
import json
import re
import shutil
import unicodedata
from pathlib import Path
from typing import Any

from xlsx2txt.exporter import FORMAT_NAME, FORMAT_VERSION
from xlsx2txt.names import safe_file_name
from xlsx2txt.styles import STYLE_PARTS

MANIFEST = "manifest.json"
WORKBOOK = "data/workbook.json"
SHEETS_DIR = "data/sheets"
SHEETS_INDEX = "data/sheets/_index.json"
STYLES_DIR = "data/styles"
THEME = "data/theme/theme1.xml"
MEDIA_DIR = "data/media"
PIVOTS_DIR = "data/pivots"
CHARTS_DIR = "data/charts"
RICH_DATA_DIR = "data/richData"
EMBEDDINGS_DIR = "data/embeddings"
DIAGRAMS_DIR = "data/diagrams"
EXTENSIONS_DIR = "data/extensions"
PARTS_DIR = "data/parts"
PRINTER_DIR = "data/printer"
METADATA = "data/metadata.xml"
VBA_DIR = "vba"
VBA_SOURCES_DIR = "vba/modules"
CHECKSUMS = "_verify/checksums.json"

MANAGED = [MANIFEST, "data", VBA_DIR, "_verify"]

# Git on Windows converts line ends unless told not to, and the files would
# no longer be the ones exported (XML parts are kept byte for byte). Written
# once; a .gitattributes that is there is left alone.
GIT_ATTRIBUTES = ".gitattributes"
_GIT_ATTRIBUTES = b"""# Written by xlsx2txt: Git must not convert the line ends of these files.
/manifest.json -text
/data/** -text
/vba/** -text
/_verify/** -text
"""

_LINE_WIDTH = 100
# Objects with scalar values only (e.g. cells) stay on one line up to this size.
_RECORD_WIDTH = 400


class FormatError(Exception):
    """Raised when a directory is not a valid xlsx2txt export."""


# ---------------------------------------------------------------------------
# JSON formatting
# ---------------------------------------------------------------------------

def _is_leaf(obj: Any) -> bool:
    values = obj.values() if isinstance(obj, dict) else obj
    return all(not isinstance(v, (dict, list)) for v in values)


def _format(obj: Any, indent: int) -> str:
    compact = json.dumps(obj, ensure_ascii=False)
    if not isinstance(obj, (dict, list)) or not obj:
        return compact
    if indent + len(compact) <= _LINE_WIDTH:
        return compact
    if isinstance(obj, dict) and _is_leaf(obj) and len(compact) <= _RECORD_WIDTH:
        return compact
    pad = " " * (indent + 2)
    end_pad = " " * indent
    if isinstance(obj, dict):
        items = [
            f"{pad}{json.dumps(k, ensure_ascii=False)}: {_format(v, indent + 2)}"
            for k, v in obj.items()
        ]
        return "{\n" + ",\n".join(items) + "\n" + end_pad + "}"
    items = [f"{pad}{_format(v, indent + 2)}" for v in obj]
    return "[\n" + ",\n".join(items) + "\n" + end_pad + "]"


def dumps(obj: Any) -> str:
    """Serialize to JSON with one "record" per line for readable diffs.

    Objects holding only scalars (e.g. a single cell) and containers that
    fit in a line are written inline; larger containers are expanded.
    """
    return _format(obj, 0) + "\n"


# ---------------------------------------------------------------------------
# File names
# ---------------------------------------------------------------------------

def sheet_file_names(names: list[str]) -> list[str]:
    """Build unique, filesystem-safe file names for sheets: names that differ
    in letter case or in the Unicode form of an accent (one character, or a
    letter and a combining mark) are the same file on Windows or macOS."""
    def key(name: str) -> str:
        return unicodedata.normalize("NFC", name.lower())

    used = {"_index"}
    result = []
    for name in names:
        base = safe_file_name(name)
        candidate = base
        counter = 2
        while key(candidate) in used:
            candidate = f"{base}_{counter}"
            counter += 1
        used.add(key(candidate))
        result.append(f"{candidate}.json")
    return result


# ---------------------------------------------------------------------------
# Writing
# ---------------------------------------------------------------------------

def _is_export(out_dir: Path) -> bool:
    """Whether a directory holds an xlsx2txt export: other programs have a
    ``manifest.json`` (and a ``data`` folder) too. Looked up in the text, so
    that a manifest with merge conflicts still counts."""
    try:
        text = (out_dir / MANIFEST).read_text(encoding="utf-8", errors="replace")
    except OSError:
        return False
    return re.search(rf'"format"\s*:\s*"{FORMAT_NAME}"', text) is not None


def _prepare_dir(out_dir: Path, force: bool) -> None:
    """Make room for an export. Only the files of an earlier export are
    removed: with ``force``, those of another program are left in place
    (except the ones the export overwrites)."""
    if out_dir.exists():
        if not out_dir.is_dir():
            raise FileExistsError(f"Not a directory: {out_dir}")
        is_export = _is_export(out_dir)
        if any(out_dir.iterdir()) and not is_export and not force:
            raise FileExistsError(
                f"Directory is not empty and is not an xlsx2txt export: {out_dir} "
                "(use --force to write anyway)"
            )
        for name in MANAGED if is_export else []:
            target = out_dir / name
            if target.is_dir():
                shutil.rmtree(target)
            elif target.exists():
                target.unlink()
    out_dir.mkdir(parents=True, exist_ok=True)


def write_model(model: dict[str, Any], out_dir: str | Path, force: bool = False) -> list[str]:
    """Write a model to a directory. Returns the list of written files."""
    out_dir = Path(out_dir)
    files: dict[str, bytes] = {}

    def put_json(rel: str, obj: Any) -> None:
        files[rel] = dumps(obj).encode("utf-8")

    put_json(MANIFEST, model["manifest"])
    put_json(WORKBOOK, model["workbook"])

    file_names = sheet_file_names([s["name"] for s in model["sheets"]])
    put_json(SHEETS_INDEX, [
        {"name": sheet["name"], "file": file_name}
        for sheet, file_name in zip(model["sheets"], file_names)
    ])
    for sheet, file_name in zip(model["sheets"], file_names):
        put_json(f"{SHEETS_DIR}/{file_name}", sheet)

    styles = model["styles"]
    for part in STYLE_PARTS + ["cellStyles"]:
        put_json(f"{STYLES_DIR}/{part}.json", styles.get(part, []))
    if styles.get("namedStyles"):
        put_json(f"{STYLES_DIR}/namedStyles.json", styles["namedStyles"])
    if styles.get("tableStyles"):
        put_json(f"{STYLES_DIR}/tableStyles.json", styles["tableStyles"])
    if styles.get("colors"):
        put_json(f"{STYLES_DIR}/colors.json", styles["colors"])
    if styles.get("dxfs"):
        put_json(f"{STYLES_DIR}/dxfs.json", styles["dxfs"])

    if model.get("theme"):
        files[THEME] = model["theme"].encode("utf-8")

    if model.get("metadata"):
        files[METADATA] = model["metadata"].encode("utf-8")

    for name, content in sorted((model.get("media") or {}).items()):
        files[f"{MEDIA_DIR}/{name}"] = content

    for name, content in sorted((model.get("printerSettings") or {}).items()):
        files[f"{PRINTER_DIR}/{name}"] = content

    for name, content in sorted((model.get("parts") or {}).items()):
        files[f"{PARTS_DIR}/{name}"] = content

    for name, content in sorted((model.get("extensionParts") or {}).items()):
        files[f"{EXTENSIONS_DIR}/{name}"] = content

    for name, content in sorted((model.get("diagrams") or {}).items()):
        files[f"{DIAGRAMS_DIR}/{name}"] = content

    for name, content in sorted((model.get("embeddings") or {}).items()):
        files[f"{EMBEDDINGS_DIR}/{name}"] = content

    for name, xml in sorted((model.get("richData") or {}).items()):
        files[f"{RICH_DATA_DIR}/{name}"] = xml.encode("utf-8")

    for name, content in sorted((model.get("chartParts") or {}).items()):
        files[f"{CHARTS_DIR}/{name}"] = content

    for name, xml in sorted((model.get("pivots") or {}).items()):
        files[f"{PIVOTS_DIR}/{name}"] = xml.encode("utf-8")

    for name, content in sorted((model.get("vba") or {}).items()):
        files[f"{VBA_DIR}/{name}"] = content

    for name, code in sorted((model.get("vbaSources") or {}).items()):
        files[f"{VBA_SOURCES_DIR}/{name}"] = code.encode("utf-8")

    checksums = {rel: hashlib.sha256(content).hexdigest() for rel, content in sorted(files.items())}
    put_json(CHECKSUMS, {"algorithm": "sha256", "files": checksums})

    # Only touch the disk once everything has been serialized successfully.
    _prepare_dir(out_dir, force)
    for rel, content in files.items():
        target = out_dir / rel
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(content)
    if not (out_dir / GIT_ATTRIBUTES).exists():
        (out_dir / GIT_ATTRIBUTES).write_bytes(_GIT_ATTRIBUTES)
    return sorted(files)


# ---------------------------------------------------------------------------
# Reading
# ---------------------------------------------------------------------------

def _not_json(name: str) -> None:
    raise json.JSONDecodeError(f"{name} is not a JSON value", name, 0)


def _load_json(path: Path) -> Any:
    try:
        return json.loads(path.read_text(encoding="utf-8"), parse_constant=_not_json)
    except FileNotFoundError:
        raise FormatError(f"Missing file: {path}")
    except json.JSONDecodeError as exc:
        raise FormatError(f"Invalid JSON in {path}: {exc}")


# What the values of the JSON files are: the rest of xlsx2txt relies on it,
# and files edited by hand or badly merged may hold something else.
# "dict of dict" is a dict whose values are dicts, and so on.
_SHEET_SHAPE = {
    **dict.fromkeys(("charts", "conditionalFormatting", "dataValidations", "definedNames", "extensions", "images",
                     "linkedElements", "otherViews", "pivotTables", "shapes", "threadedComments"), "list of dict"),
    **dict.fromkeys(("mergedCells", "tables", "xmlElements"), "list of str"),
    **dict.fromkeys(("cells", "dxfs"), "dict of dict"),
    **dict.fromkeys(("dimensions", "formControls", "format", "headerFooterPictures", "oleObjects", "phoneticFont",
                     "print", "properties", "protection", "view", "vmlShapes", "dataValidationSettings",
                     "filterIds"), "dict"),
    **dict.fromkeys(("name", "background", "printerSettings", "state", "type", "usedRange"), "str"),
}
_WORKBOOK_SHAPE = {
    **dict.fromkeys(("chartsheets", "customProperties", "definedNames", "extensions", "externalLinks", "persons",
                     "pivotCaches", "richData", "views"), "list of dict"),
    **dict.fromkeys(("sheets", "xmlElements"), "list of str"),
    **dict.fromkeys(("calculation", "extendedProperties", "properties", "protection", "settings", "sheetIds", "themeRels"), "dict"),
    "parts": "dict of list",
    "activeSheet": "int",
}
_MANIFEST_SHAPE = {"source": "dict of str", "formatVersion": "int", "warnings": "list of str"}
_TYPES = {"dict": dict, "list": list, "str": str, "int": int}


def _check(value: Any, expected: str, where: str) -> None:
    kind, _, inner = expected.partition(" of ")
    if not isinstance(value, _TYPES[kind]) or (kind == "int" and isinstance(value, bool)):
        raise FormatError(f"{where}: expected {_NAMES[kind]}, found {json.dumps(value, ensure_ascii=False)[:60]}")
    if inner:
        for key, item in value.items() if kind == "dict" else enumerate(value):
            if not isinstance(item, _TYPES[inner]):
                _check(item, inner, f"{where}[{key}]" if kind == "list" else f"{where}.{key}")


_NAMES = {"dict": "an object", "list": "a list", "str": "a text", "int": "a whole number"}


def _check_shape(data: Any, shape: dict[str, str], where: str) -> None:
    _check(data, "dict", where)
    for key, expected in shape.items():
        if key in data:
            _check(data[key], expected, f"{where}: {key}")


def _check_sheet(sheet: Any, where: str) -> None:
    _check_shape(sheet, _SHEET_SHAPE, where)
    for kind in ("charts", "images", "shapes"):
        for number, entry in enumerate(sheet.get(kind, [])):
            if "layer" in entry:
                _check(entry["layer"], "int", f"{where}: {kind}[{number}].layer")
    dimensions = sheet.get("dimensions", {})
    for kind in ("columns", "rows"):
        if kind in dimensions:
            _check(dimensions[kind], "dict of dict", f"{where}: dimensions.{kind}")


def _complete(record: dict[str, Any]) -> None:
    """Give a cell record written by hand the type its value has."""
    from xlsx2txt.exporter import record_type
    kind = record_type(record)
    if kind == "f" and "f" not in record and "v" in record:  # {"v": "=A1"}
        record["f"] = record.pop("v")
    if kind is not None:
        record["t"] = kind


def read_model(in_dir: str | Path) -> dict[str, Any]:
    """Read a directory written by :func:`write_model`."""
    in_dir = Path(in_dir)
    if not (in_dir / MANIFEST).exists():
        raise FormatError(f"Not an xlsx2txt directory (no {MANIFEST}): {in_dir}")

    manifest = _load_json(in_dir / MANIFEST)
    _check_shape(manifest, _MANIFEST_SHAPE, MANIFEST)
    if manifest.get("format") != FORMAT_NAME:
        raise FormatError(f"Unknown format: {manifest.get('format')!r}")
    if manifest.get("formatVersion", 0) > FORMAT_VERSION:
        raise FormatError(
            f"Format version {manifest.get('formatVersion')} is newer than supported ({FORMAT_VERSION})"
        )

    workbook = _load_json(in_dir / WORKBOOK)
    _check_shape(workbook, _WORKBOOK_SHAPE, WORKBOOK)
    for number, chartsheet in enumerate(workbook.get("chartsheets", [])):
        _check_sheet(chartsheet, f"{WORKBOOK}: chartsheets[{number}]")
    index = _load_json(in_dir / SHEETS_INDEX)
    _check(index, "list of dict", SHEETS_INDEX)
    sheets = []
    for number, entry in enumerate(index):
        for key in ("name", "file"):
            _check(entry.get(key), "str", f"{SHEETS_INDEX}[{number}]: {key}")
        file_name = f"{SHEETS_DIR}/{entry['file']}"
        sheet = _load_json(in_dir / file_name)
        _check_sheet(sheet, file_name)
        if sheet.get("name") != entry["name"]:
            raise FormatError(
                f"Sheet name mismatch in {entry['file']}: {sheet.get('name')!r} != {entry['name']!r}"
            )
        for record in sheet.get("cells", {}).values():
            if "t" not in record:  # written by hand
                _complete(record)
        sheets.append(sheet)

    styles = {}
    for part in STYLE_PARTS + ["cellStyles"]:
        styles[part] = _load_json(in_dir / STYLES_DIR / f"{part}.json")
    for part in ("namedStyles", "tableStyles", "colors", "dxfs"):
        if (in_dir / STYLES_DIR / f"{part}.json").exists():
            styles[part] = _load_json(in_dir / STYLES_DIR / f"{part}.json")
    for part, entries in styles.items():
        _check(entries, "dict" if part in ("tableStyles", "colors") else "list of dict", f"{STYLES_DIR}/{part}.json")

    theme_path = in_dir / THEME
    # Bytes, not read_text(): keep the original line endings of the theme XML.
    theme = theme_path.read_bytes().decode("utf-8") if theme_path.exists() else None
    metadata_path = in_dir / METADATA
    metadata = metadata_path.read_bytes().decode("utf-8") if metadata_path.exists() else None

    vba = {}
    vba_sources = {}
    vba_dir = in_dir / VBA_DIR
    if vba_dir.is_dir():
        for path in sorted(vba_dir.rglob("*")):
            if not path.is_file():
                continue
            rel = path.relative_to(in_dir).as_posix()
            if rel.startswith(VBA_SOURCES_DIR + "/"):
                vba_sources[rel[len(VBA_SOURCES_DIR) + 1:]] = path.read_bytes().decode("utf-8")
            else:
                vba[path.relative_to(vba_dir).as_posix()] = path.read_bytes()

    printer = {}
    printer_dir = in_dir / PRINTER_DIR
    if printer_dir.is_dir():
        for path in sorted(printer_dir.iterdir()):
            if path.is_file():
                printer[path.name] = path.read_bytes()

    pivots = {}
    pivots_dir = in_dir / PIVOTS_DIR
    if pivots_dir.is_dir():
        for path in sorted(pivots_dir.iterdir()):
            if path.is_file():
                pivots[path.name] = path.read_bytes().decode("utf-8")

    part_files = {}
    parts_dir = in_dir / PARTS_DIR
    if parts_dir.is_dir():
        for path in sorted(parts_dir.iterdir()):
            if path.is_file():
                part_files[path.name] = path.read_bytes()

    extension_parts = {}
    extensions_dir = in_dir / EXTENSIONS_DIR
    if extensions_dir.is_dir():
        for path in sorted(extensions_dir.iterdir()):
            if path.is_file():
                extension_parts[path.name] = path.read_bytes()

    diagrams = {}
    diagrams_dir = in_dir / DIAGRAMS_DIR
    if diagrams_dir.is_dir():
        for path in sorted(diagrams_dir.iterdir()):
            if path.is_file():
                diagrams[path.name] = path.read_bytes()

    embeddings = {}
    embeddings_dir = in_dir / EMBEDDINGS_DIR
    if embeddings_dir.is_dir():
        for path in sorted(embeddings_dir.iterdir()):
            if path.is_file():
                embeddings[path.name] = path.read_bytes()

    rich_data = {}
    rich_dir = in_dir / RICH_DATA_DIR
    if rich_dir.is_dir():
        for path in sorted(rich_dir.iterdir()):
            if path.is_file():
                rich_data[path.name] = path.read_bytes().decode("utf-8")

    chart_parts = {}
    charts_dir = in_dir / CHARTS_DIR
    if charts_dir.is_dir():
        for path in sorted(charts_dir.iterdir()):
            if path.is_file():
                chart_parts[path.name] = path.read_bytes()

    media = {}
    media_dir = in_dir / MEDIA_DIR
    if media_dir.is_dir():
        for path in sorted(media_dir.iterdir()):
            if path.is_file():
                media[path.name] = path.read_bytes()

    return {
        "manifest": manifest,
        "workbook": workbook,
        "styles": styles,
        "sheets": sheets,
        "theme": theme,
        "vba": vba,
        "vbaSources": vba_sources,
        "media": media,
        "pivots": pivots,
        "printerSettings": printer,
        "chartParts": chart_parts,
        "richData": rich_data,
        "embeddings": embeddings,
        "diagrams": diagrams,
        "extensionParts": extension_parts,
        "parts": part_files,
        "metadata": metadata,
    }


def check_checksums(in_dir: str | Path) -> dict[str, list[str]]:
    """Compare files against ``_verify/checksums.json``.

    Returns a dict with ``modified``, ``missing`` and ``extra`` file lists,
    and ``lineEnds``: the modified files whose line ends only were converted.
    """
    in_dir = Path(in_dir)
    data = _load_json(in_dir / CHECKSUMS)
    expected: dict[str, str] = data.get("files", {})
    result: dict[str, list[str]] = {"modified": [], "missing": [], "extra": [], "lineEnds": []}

    for rel, digest in sorted(expected.items()):
        path = in_dir / rel
        if not path.exists():
            result["missing"].append(rel)
            continue
        content = path.read_bytes()
        if hashlib.sha256(content).hexdigest() != digest:
            result["modified"].append(rel)
            if hashlib.sha256(content.replace(b"\r\n", b"\n")).hexdigest() == digest:
                result["lineEnds"].append(rel)

    actual = set()
    for top in ("data", VBA_DIR):
        base = in_dir / top
        if base.is_dir():
            actual.update(p.relative_to(in_dir).as_posix() for p in base.rglob("*") if p.is_file())
    if (in_dir / MANIFEST).exists():
        actual.add(MANIFEST)
    result["extra"] = sorted(actual - set(expected))
    return result
