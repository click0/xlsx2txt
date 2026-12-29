"""What LibreOffice sees in a workbook.

The other tests read files with openpyxl or with xlsx2txt itself, and do not
see what both overlook. LibreOffice reads on its own: a workbook is converted
to OpenDocument XML (one file, .fods), which :func:`seen` turns into facts:
the look and content of every cell, rows and columns, names, rules, objects,
page styles. They are the same for the original and the restored file, but for
what LibreOffice counts itself (see :data:`IGNORED`).
"""

import hashlib
import os
import re
import shutil
import signal
import subprocess
from collections import defaultdict
from pathlib import Path
from xml.etree import ElementTree

PROGRAM = shutil.which("soffice") or shutil.which("libreoffice")
# Rows and columns looked at: those of the tests' workbooks, and not a million.
ROWS, COLUMNS = 300, 60

# Properties that say nothing: the defaults, which LibreOffice writes for a
# format a cell has of its own and leaves out for one it has not, and its
# guesses at fonts.
DEFAULTS = {
    ("wrap-option", "no-wrap"), ("cell-protect", "protected"), ("print-content", "true"), ("direction", "ltr"),
    ("rotation-angle", "0"), ("text-align-source", "fix"), ("text-align-source", "value-type"), ("margin-left", "0in"),
    ("margin-left", "0cm"), ("glyph-orientation-vertical", "0"), ("vertical-justify", "auto"), ("text-justify", "auto"),
    ("writing-mode", "page"), ("background-color", "transparent"), ("break-before", "auto"), ("vertical-align", "bottom"),
    ("font-size", "10pt"), ("use-window-font-color", "true"),
}
IGNORED = re.compile(r".*-(asian|complex)|font-(relief|charset|pitch|family|family-generic|style-name)|text-emphasize"
                     r"|text-underline-(width|color)")
GENERAL = "<number-style><number min-integer-digits=1>"
# Attributes LibreOffice numbers itself.
NUMBERS = {"id", "form-id", "control", "shape-id", "z-index", "base-cell-address", "date"}
GROUPS = {"table-column-group", "table-columns", "table-header-columns", "table-row-group", "table-rows",
          "table-header-rows"}


class Unreadable(Exception):
    """LibreOffice does not come to an end with a file."""


def convert(files: list[Path], folder: Path, profile: Path, timeout: float = 60) -> list[Path]:
    """``files`` as .fods in ``folder``; ``profile``: LibreOffice's settings,
    of its own for each process."""
    process = subprocess.Popen(
        [PROGRAM, f"-env:UserInstallation={profile.absolute().as_uri()}", "--headless", "--convert-to",
         "fods:OpenDocument Spreadsheet Flat XML", "--outdir", str(folder), *map(str, files)],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, start_new_session=True)
    try:
        process.wait(timeout)
    except subprocess.TimeoutExpired:
        os.killpg(process.pid, signal.SIGKILL)  # the program is a child of the one started
        process.wait()
        raise Unreadable(", ".join(file.name for file in files)) from None
    result = [folder / f"{file.stem}.fods" for file in files]
    missing = [file.name for file, converted in zip(files, result) if not converted.exists()]
    if missing:
        raise Unreadable(", ".join(missing))
    return result


# A file is read by several threads, and which one is done first shows: of the
# same file twice in one run, one in ten had another height of a row with line
# breaks, or lost the formats of a text (LibreOffice 26.2).
ATTEMPTS = 5


def differences(original: Path, restored: Path, folder: Path, profile: Path) -> list[str]:
    """What LibreOffice sees in one of two workbooks (of different names)
    only, every time it reads them: what is lost is missing each time.
    Raises :class:`Unreadable` when it cannot read the original."""
    found: dict[tuple, str] = {}
    for attempt in range(ATTEMPTS):
        try:
            converted = convert([original, restored], folder, profile)
        except Unreadable:
            convert([original], folder, profile)
            return [f"LibreOffice does not read {restored.name}"]
        now = _compared(original, restored, *map(seen, converted))
        found = {key: line for key, line in now.items() if attempt == 0 or key in found}
        if not found:
            break
    return list(found.values())


def _compared(original: Path, restored: Path, a: dict[tuple, str], b: dict[tuple, str]) -> dict[tuple, str]:
    result = {}
    for key in [*a, *(key for key in b if key not in a)]:
        x, y = (facts.get(key, "nothing").replace(name, "NAME") for facts, name in ((a, original.name), (b, restored.name)))
        if x != y:
            at = next((i for i, (c, d) in enumerate(zip(x, y)) if c != d), min(len(x), len(y)))
            at = max(at - 40, 0)
            result[key] = f"{' '.join(map(str, key))}: {x[at:at + 160]!r} -> {y[at:at + 160]!r}"
    return result


def _local(name: str) -> str:
    return name.rsplit("}", 1)[-1]


def _attributes(element) -> dict[str, str]:
    return {_local(name): value for name, value in element.attrib.items()}


class _Document:
    def __init__(self, path: Path):
        self.root = ElementTree.parse(path).getroot()
        self.styles = {}  # {(family, name): element}
        self.by_name = defaultdict(list)
        for box in self.root:
            if _local(box.tag) in ("automatic-styles", "styles", "master-styles"):
                for style in box:
                    found = _attributes(style)
                    if "name" in found:
                        self.styles[found.get("family") or _local(style.tag), found["name"]] = style
                        self.by_name[found["name"]].append(style)
        self.known = {}
        self.validations = {
            _attributes(rule)["name"]: re.sub(r" name=\S+", "", self.text(rule), count=1)
            for box in self.root.iter() if _local(box.tag) == "content-validations" for rule in box}

    def text(self, element, depth: int = 0) -> str:
        """An element as text, with styles by what they say, not by name."""
        tag = _local(element.tag)
        if tag == "binary-data":
            content = "".join((element.text or "").split())
            return f"<data {hashlib.sha256(content.encode()).hexdigest()[:12]}>"
        if tag == "date":
            return ""
        attributes = []
        for name, value in sorted(_attributes(element).items()):
            if name in NUMBERS or (name, value) in DEFAULTS or IGNORED.fullmatch(name):
                continue
            if name == "y" and tag == "annotation":  # goes with the heights of the rows above, see ATTEMPTS
                continue
            if name == "name" and tag.endswith("-style"):  # (N152, in the styles of a chart)
                continue
            if name == "apply-style-name":
                value = str(self.look("table-cell", value))
            elif name.endswith(("style-name", "layout-name")) and value in self.by_name and depth < 6:
                value = "{" + self.text(self.by_name[value][0], depth + 1) + "}"
            elif name in ("name", "display-name") and element is (self.by_name.get(value) or [None])[0]:
                continue
            attributes.append(f" {name}={re.sub(r'^UserList[0-9]+$', 'UserList', value)}")
        inner = "".join(self.text(child, depth) + (child.tail or "").strip("\n\t ") for child in element)
        return f"<{tag}{''.join(attributes)}>{(element.text or '').strip()}{inner}"

    def look(self, family: str, name: str | None) -> tuple:
        """The properties a style has in the end, with those it inherits."""
        if (family, name) in self.known:
            return self.known[family, name]
        style = self.styles.get((family, name))
        if style is None:
            return ()
        self.known[family, name] = ()
        found = _attributes(style)
        parent = found.get("parent-style-name") or ("Default" if family == "table-cell" and name != "Default" else None)
        result = dict(self.look(family, parent)) if parent else {}
        if found.get("data-style-name") in self.by_name:
            result["data"] = self.text(self.by_name[found["data-style-name"]][0])
        for child in style:
            if _local(child.tag) == "map":
                result["map"] = result.get("map", "") + self.text(child)
                continue
            for key, value in _attributes(child).items():
                for side in ("left", "right", "top", "bottom") if key == "border" else ():
                    result[f"border-{side}"] = value
                if key != "border":
                    # (Of fonts of one name with different families it calls the second Calibri1.)
                    result[key] = value.rstrip("0123456789") if key == "font-name" else value
        look = tuple(sorted(
            (key, value) for key, value in result.items()
            if (key, value) not in DEFAULTS and value not in ("none", "normal", "false", "font-color", GENERAL)
            and not IGNORED.fullmatch(key)))
        self.known[family, name] = look
        return look


def seen(path: Path) -> dict[tuple, str]:
    """``{(sheet, what, place): how it is}``."""
    document = _Document(path)
    result: dict[tuple, str] = {}
    body = next(box for box in document.root if _local(box.tag) == "body")[0]
    for box in body:
        kind = _local(box.tag)
        if kind == "table" and _attributes(box)["name"].startswith("'file:"):
            continue  # a sheet of another workbook, as last read
        if kind == "table":
            _sheet(document, box, result)
        elif kind not in ("content-validations", "calculation-settings"):
            for number, item in enumerate(box):
                result[kind, _attributes(item).get("name") or number] = document.text(item)
    for (family, name), style in document.styles.items():
        if family == "master-page" and name not in ("Default", "Report"):
            result["page", name] = document.text(style)
    return result


def _repeated(element, what: str) -> int:
    return int(_attributes(element).get(f"number-{what}-repeated", 1))


def _items(box, tag: str, groups: tuple = ()):
    """The columns or rows of a sheet with the groups they are in."""
    for child in box:
        if _local(child.tag) == tag:
            yield child, groups
        elif _local(child.tag) in GROUPS:
            yield from _items(child, tag, (*groups, (_local(child.tag), str(_attributes(child)))))


def _sheet(document: _Document, table, result: dict[tuple, str]) -> None:
    attributes = _attributes(table)
    sheet = attributes.pop("name")
    result[sheet, "sheet", ""] = str((document.look("table", attributes.pop("style-name", None)), sorted(attributes.items())))
    formats: list[str] = []  # of the columns, for cells without a format
    for column, groups in _items(table, "table-column"):
        attributes = _attributes(column)
        first, count = len(formats), min(_repeated(column, "columns"), COLUMNS)
        formats += [attributes.get("default-cell-style-name", "Default")] * count
        for number in range(first, min(first + count, COLUMNS)):
            result[sheet, "column", number + 1] = str((document.look("table-column", attributes.get("style-name")),
                                                       attributes.get("visibility"), groups))
    first = 0
    for row, groups in _items(table, "table-row"):
        attributes = _attributes(row)
        count = _repeated(row, "rows")
        rows = range(first, min(first + count, ROWS))
        first += count
        height = dict(document.look("table-row", attributes.get("style-name")))
        cells = _cells(document, row, formats) if rows else {}
        if height.get("use-optimal-row-height") == "true" and any("\n" in value for value in cells.values()):
            height.pop("row-height", None)  # (goes with the line breaks, see _cells)
        look = str((sorted(height.items()), attributes.get("visibility"), groups))
        for number in rows:
            if height.get("use-optimal-row-height") != "true" or attributes.get("visibility") or groups:
                result[sheet, "row", number + 1] = look  # (LibreOffice leaves out the last rows that say nothing)
            result.update(((sheet, what, f"{number + 1}:{column}"), value) for (what, column), value in cells.items())
    for box in table:
        if _local(box.tag) not in GROUPS | {"table-column", "table-row"}:
            for number, item in enumerate(box):
                result[sheet, _local(box.tag), _attributes(item).get("name") or number] = document.text(item)


_DURATION = re.compile(r"(?:PT(-?\d+)H0?(-?\d+)M|(?<=:))(\d+(?:\.\d+)?)S?$")


def _seconds(match: re.Match) -> str:
    """LibreOffice writes PT1H00M00S also as PT1H0-1M60.0000001S."""
    hours, minutes, seconds = match.groups()
    return f"{int(hours or 0) * 3600 + int(minutes or 0) * 60 + float(seconds):.3f}"


def _cells(document: _Document, row, formats: list[str]) -> dict[tuple, str]:
    result = {}
    first = 0
    default = document.look("table-cell", "Default")
    for cell in row:
        attributes = _attributes(cell)
        own = attributes.pop("style-name", None)
        count = int(attributes.pop("number-columns-repeated", 1))
        if "content-validation-name" in attributes:
            attributes["content-validation-name"] = document.validations.get(attributes["content-validation-name"])
        content = "".join(document.text(child) + (child.tail or "").strip("\n\t ") for child in cell)
        # With the same file, a line break is now the end of a paragraph, now one in it, and then the
        # paragraph's formats are lost: of such texts the letters count only.
        texts = [child for child in cell if _local(child.tag) == "p"]
        if len(texts) > 1 or any("\n" in text or "\t" in text for child in texts for text in child.itertext()) \
                or "<tab>" in content:
            content = "\n" + "".join("".join(text for child in cell for text in child.itertext()).split())
        for column in range(first, min(first + count, COLUMNS)):
            look = document.look("table-cell", own or (formats[column] if column < len(formats) else "Default"))
            if look != default:
                result["look", column + 1] = str(look)
            for name in attributes.keys() & {"time-value", "date-value"}:  # to the millisecond, as Excel shows it
                attributes[name] = _DURATION.sub(_seconds, attributes[name])
            if attributes.get("value") == "-0":  # Excel has one zero
                attributes["value"] = "0"
            if attributes or content:
                result["cell", column + 1] = f"{_local(cell.tag)} {sorted(attributes.items())} {content}"
        first += count
    return result
