"""Conversion of openpyxl style objects to/from JSON-friendly dicts."""

import json
import re
from typing import Any

from openpyxl.styles import Alignment, Border, Font, PatternFill, GradientFill, Protection, Side
from openpyxl.styles.colors import Color
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.fills import Stop

from xlsx2txt.openpyxl_fixes import ExtDifferentialStyle, ExtStyleArray, RawDifferentialStyle, RawExtensions

# ---------------------------------------------------------------------------
# Colors
# ---------------------------------------------------------------------------

_DEFAULT_RGB = "00000000"


def color_to_json(color: Color | None) -> Any:
    """Serialize a color.

    Plain RGB colors become a string ("FFFF0000"); theme, indexed and
    automatic colors (or any color with a tint) become a small dict.
    """
    if color is None:
        return None
    tint = color.tint or 0
    if color.type == "rgb":
        if not isinstance(color.rgb, str):
            return None
        if not tint:
            return color.rgb
        result = {"rgb": color.rgb}
    elif color.type == "theme":
        result = {"theme": color.theme}
    elif color.type == "indexed":
        result = {"indexed": color.indexed}
    elif color.type == "auto":
        result = {"auto": True}
    else:
        return None
    if tint:
        result["tint"] = tint
    return result


def color_from_json(data: Any) -> Color | None:
    """Deserialize a color produced by :func:`color_to_json`."""
    if data is None:
        return None
    if isinstance(data, str):
        return Color(rgb=data)
    return Color(**data)


def _is_default_color(color: Color | None) -> bool:
    return (
        color is None
        or (color.type == "rgb" and color.rgb == _DEFAULT_RGB and not color.tint)
    )


# ---------------------------------------------------------------------------
# Individual style parts
# ---------------------------------------------------------------------------

_FONT_ATTRS = [
    "name", "size", "bold", "italic", "underline", "strike", "vertAlign",
    "color", "family", "charset", "scheme", "outline", "shadow", "condense", "extend",
]


def font_to_json(font: Font) -> dict[str, Any]:
    result = {}
    for attr in _FONT_ATTRS:
        value = getattr(font, attr)
        if attr == "color":
            value = color_to_json(value)
        if value is None or value is False:
            continue
        result[attr] = value
    return result


def font_from_json(data: dict[str, Any]) -> Font:
    kwargs = dict(data)
    if "color" in kwargs:
        kwargs["color"] = color_from_json(kwargs["color"])
    return Font(**kwargs)


def _unwrap(obj):
    """Return the object behind an openpyxl StyleProxy."""
    return getattr(obj, "_StyleProxy__target", obj)


def fill_to_json(fill) -> dict[str, Any]:
    fill = _unwrap(fill)
    if isinstance(fill, GradientFill):
        result = {"gradient": fill.type or "linear"}
        for attr in ("degree", "left", "right", "top", "bottom"):
            value = getattr(fill, attr)
            if value:
                result[attr] = value
        result["stops"] = [
            {"position": stop.position, "color": color_to_json(stop.color)}
            for stop in fill.stop
        ]
        return result
    result = {"patternType": fill.patternType}
    if not _is_default_color(fill.fgColor):
        result["fgColor"] = color_to_json(fill.fgColor)
    if not _is_default_color(fill.bgColor):
        result["bgColor"] = color_to_json(fill.bgColor)
    return result


def fill_from_json(data: dict[str, Any]):
    if "gradient" in data:
        stops = [
            Stop(color=color_from_json(s["color"]), position=s["position"])
            for s in data.get("stops", [])
        ]
        return GradientFill(
            type=data["gradient"],
            degree=data.get("degree", 0),
            left=data.get("left", 0),
            right=data.get("right", 0),
            top=data.get("top", 0),
            bottom=data.get("bottom", 0),
            stop=stops,
        )
    kwargs = {"patternType": data.get("patternType")}
    if "fgColor" in data:
        kwargs["fgColor"] = color_from_json(data["fgColor"])
    if "bgColor" in data:
        kwargs["bgColor"] = color_from_json(data["bgColor"])
    return PatternFill(**kwargs)


# "start" and "end": left and right by the direction of the sheet.
_BORDER_SIDES = ["left", "right", "top", "bottom", "diagonal", "vertical", "horizontal", "start", "end"]


def border_to_json(border: Border) -> dict[str, Any]:
    result = {}
    for name in _BORDER_SIDES:
        side = getattr(border, name)
        if side is None or (side.style is None and side.color is None):
            continue
        side_data = {"style": side.style}
        if side.color is not None:
            side_data["color"] = color_to_json(side.color)
        result[name] = side_data
    if border.diagonalUp:
        result["diagonalUp"] = True
    if border.diagonalDown:
        result["diagonalDown"] = True
    if border.outline is False:
        result["outline"] = False
    return result


def border_from_json(data: dict[str, Any]) -> Border:
    kwargs = {}
    for name in _BORDER_SIDES:
        if name in data:
            side = data[name]
            kwargs[name] = Side(style=side.get("style"), color=color_from_json(side.get("color")))
    for flag in ("diagonalUp", "diagonalDown", "outline"):
        if flag in data:
            kwargs[flag] = data[flag]
    return Border(**kwargs)


_ALIGNMENT_ATTRS = [
    "horizontal", "vertical", "textRotation", "wrapText", "shrinkToFit",
    "indent", "relativeIndent", "justifyLastLine", "readingOrder",
]


def alignment_to_json(alignment: Alignment) -> dict[str, Any]:
    result = {}
    for attr in _ALIGNMENT_ATTRS:
        value = getattr(alignment, attr)
        if value is None or value is False or value == 0:
            continue
        result[attr] = value
    return result


def alignment_from_json(data: dict[str, Any]) -> Alignment:
    return Alignment(**data)


def protection_to_json(protection: Protection) -> dict[str, Any]:
    return {"locked": bool(protection.locked), "hidden": bool(protection.hidden)}


def protection_from_json(data: dict[str, Any]) -> Protection:
    return Protection(locked=data.get("locked", True), hidden=data.get("hidden", False))


# ---------------------------------------------------------------------------
# Differential styles (used by conditional formatting)
# ---------------------------------------------------------------------------

def dxf_to_json(dxf: DifferentialStyle | None) -> dict[str, Any] | None:
    if dxf is None:
        return None
    result = {}
    if dxf.font is not None:
        result["font"] = font_to_json(dxf.font)
    if dxf.fill is not None:
        result["fill"] = fill_to_json(dxf.fill)
    if dxf.border is not None:
        result["border"] = border_to_json(dxf.border)
    if dxf.alignment is not None:
        result["alignment"] = alignment_to_json(dxf.alignment)
    if dxf.numFmt is not None:
        result["numFmt"] = {"id": dxf.numFmt.numFmtId, "code": dxf.numFmt.formatCode}
    if dxf.protection is not None:
        result["protection"] = protection_to_json(dxf.protection)
    if isinstance(getattr(dxf, "extLst", None), RawExtensions):
        result["extLst"] = dxf.extLst.xml  # e.g. a checkbox (xl/featurePropertyBag)
    if isinstance(dxf, RawDifferentialStyle):  # switches off what openpyxl cannot write
        result["xml"] = dxf.xml
    return result


# Attributes that point at a differential format (styles.xml <dxfs>): table
# parts, auto filter colour filters and sort conditions.
DXF_REF = re.compile(r'\b(dxfId|headerRowDxfId|dataDxfId|totalsRowDxfId|headerRowBorderDxfId'
                     r'|tableBorderDxfId|totalsRowBorderDxfId)="(\d+)"')


def referenced_dxfs(xml: str, differential_styles) -> dict[str, Any]:
    """The differential formats an XML fragment refers to, by their id."""
    result = {}
    for _, dxf_id in DXF_REF.findall(xml):
        index = int(dxf_id)
        if dxf_id not in result and index < len(differential_styles.styles):
            result[dxf_id] = dxf_to_json(differential_styles[index]) or {}
    return result


def renumber_dxfs(xml: str, mapping: dict[str, int]) -> str:
    return DXF_REF.sub(lambda m: f'{m.group(1)}="{mapping.get(m.group(2), m.group(2))}"', xml)


def dxf_from_json(data: dict[str, Any] | None) -> DifferentialStyle | None:
    if data is None:
        return None
    from openpyxl.styles.numbers import NumberFormat

    kwargs = {}
    if "font" in data:
        kwargs["font"] = font_from_json(data["font"])
    if "fill" in data:
        kwargs["fill"] = fill_from_json(data["fill"])
    if "border" in data:
        kwargs["border"] = border_from_json(data["border"])
    if "alignment" in data:
        kwargs["alignment"] = alignment_from_json(data["alignment"])
    if "numFmt" in data:
        kwargs["numFmt"] = NumberFormat(numFmtId=data["numFmt"]["id"], formatCode=data["numFmt"]["code"])
    if "protection" in data:
        kwargs["protection"] = protection_from_json(data["protection"])
    if "xml" in data:  # written as stored
        dxf = RawDifferentialStyle(**kwargs)
        dxf.extLst = RawExtensions(data["extLst"]) if "extLst" in data else None
        dxf.xml = data["xml"]
        return dxf
    if "extLst" in data:
        dxf = ExtDifferentialStyle(**kwargs)
        dxf.extLst = RawExtensions(data["extLst"])
        return dxf
    return DifferentialStyle(**kwargs)


# ---------------------------------------------------------------------------
# The color palette (styles.xml <colors>): indexed colors ({"indexed": 10})
# mean the palette's colors, and the colors used last in the color pickers
# ---------------------------------------------------------------------------

_MRU_COLORS = re.compile(r"<(?:\w+:)?mruColors\b[^>]*>(.*?)</(?:\w+:)?mruColors>", re.S)


def colors_to_json(palette, styles_xml: str | None) -> dict[str, Any] | None:
    """``{"indexed": [ARGB, ...], "recent": [color, ...]}``: the workbook's
    own palette (``wb._colors``, when it is not openpyxl's) and the recent
    colors read from the styles part; None when neither is there."""
    from openpyxl.styles.colors import COLOR_INDEX
    from openpyxl.xml.functions import fromstring
    result: dict[str, Any] = {}
    palette = list(palette or [])
    if palette and palette != list(COLOR_INDEX[:len(palette)]):
        result["indexed"] = palette
    found = _MRU_COLORS.search(styles_xml or "")
    if found:
        inner = re.sub(r"<(/?)[\w.-]+:", r"<\1", found.group(1))  # the main namespace, under any prefix
        try:
            elements = list(fromstring(f"<mruColors>{inner}</mruColors>".encode("utf-8")))
        except Exception:
            elements = []
        recent = [color_to_json(Color.from_tree(element)) for element in elements]
        recent = [color for color in recent if color is not None]
        if recent:
            result["recent"] = recent
    return result or None


def colors_from_json(data: dict[str, Any] | None, wb) -> None:
    """Set the palette and keep the recent colors (``wb.recent_colors``,
    written by openpyxl_fixes)."""
    if not data:
        return
    if data.get("indexed"):
        wb._colors = list(data["indexed"])
    if data.get("recent"):
        wb.recent_colors = [color_from_json(color) for color in data["recent"]]


# ---------------------------------------------------------------------------
# Table styles (styles.xml <tableStyles>): the default table and pivot table
# styles and custom styles, whose elements refer to differential formats
# ---------------------------------------------------------------------------

# What openpyxl writes for a workbook without table styles of its own.
DEFAULT_TABLE_STYLES = {"defaultTableStyle": "TableStyleMedium9", "defaultPivotStyle": "PivotStyleLight16"}


def table_styles_to_json(table_styles, differential_styles) -> dict[str, Any] | None:
    """``{"defaultTableStyle", "defaultPivotStyle", "styles": [{"name",
    "pivot", "table", "elements": [{"type", "size", "dxf"}]}]}`` without
    what openpyxl writes anyway; None when nothing is left. (The exporter
    adds ``"extLst"``, the styles part's extensions: custom slicer and
    timeline styles.)"""
    if table_styles is None:
        return None
    result: dict[str, Any] = {}
    for key, default in DEFAULT_TABLE_STYLES.items():
        if getattr(table_styles, key) != default:
            result[key] = getattr(table_styles, key)
    custom = []
    for style in table_styles.tableStyle or []:
        entry: dict[str, Any] = {"name": style.name}
        for flag in ("pivot", "table"):
            if getattr(style, flag) is not None:
                entry[flag] = getattr(style, flag)
        elements = []
        for element in style.tableStyleElement or []:
            item: dict[str, Any] = {"type": element.type}
            if element.size is not None:
                item["size"] = element.size
            if element.dxfId is not None and element.dxfId < len(differential_styles.styles):
                item["dxf"] = dxf_to_json(differential_styles[element.dxfId]) or {}
            elements.append(item)
        entry["elements"] = elements
        custom.append(entry)
    if custom:
        result["styles"] = custom
    return result or None


def table_styles_from_json(data: dict[str, Any] | None, wb) -> None:
    """Set a workbook's table styles (the differential formats are added to it)."""
    if not data:
        return
    from openpyxl.styles.table import TableStyle, TableStyleElement, TableStyleList

    styles = []
    for entry in data.get("styles") or []:
        elements = [TableStyleElement(type=item["type"], size=item.get("size"),
                                      dxfId=wb._differential_styles.add(dxf_from_json(item["dxf"]))
                                      if "dxf" in item else None)
                    for item in entry.get("elements") or []]
        styles.append(TableStyle(name=entry["name"], pivot=entry.get("pivot"), table=entry.get("table"),
                                 count=len(elements), tableStyleElement=elements))
    wb._table_styles = TableStyleList(
        defaultTableStyle=data.get("defaultTableStyle", DEFAULT_TABLE_STYLES["defaultTableStyle"]),
        defaultPivotStyle=data.get("defaultPivotStyle", DEFAULT_TABLE_STYLES["defaultPivotStyle"]),
        tableStyle=styles)


# ---------------------------------------------------------------------------
# Style table
# ---------------------------------------------------------------------------

STYLE_PARTS = ["fonts", "fills", "borders", "alignments", "protections"]


class _Pool:
    """Ordered, de-duplicated list of JSON-serializable items."""

    def __init__(self):
        self.items: list[Any] = []
        self._index: dict[str, int] = {}

    def add(self, item: Any) -> int:
        key = json.dumps(item, sort_keys=True, ensure_ascii=False)
        if key not in self._index:
            self._index[key] = len(self.items)
            self.items.append(item)
        return self._index[key]


# Flags of a cell format: the text was typed after an apostrophe ('00123), the
# cell shows the button of a pivot table field.
CELL_FLAGS = ("quotePrefix", "pivotButton")


# Built-in number formats of Excel in Chinese, Japanese, Korean and Thai (most
# are dates): a file may refer to them by number only, as there is no code
# they have everywhere.
LOCAL_FORMATS = frozenset([*range(27, 37), *range(50, 82)])


def _number_format(code: str | None) -> str:
    """LibreOffice writes "GENERAL" as a format of its own."""
    return "General" if not code or code.lower() == "general" else code


class StyleTable:
    """Collects cell styles while exporting.

    Every distinct style is stored once; cells reference it by index.
    Index 0 is always the workbook default style.
    """

    def __init__(self):
        self._pools = {name: _Pool() for name in STYLE_PARTS}
        self._styles = _Pool()

        self._named: list[dict[str, Any]] = []
        # The default named style: "Normal", or its localized name ("Звичайний").
        self._default_name = "Normal"

    def _parts(self, obj) -> dict[str, Any]:
        parts = {
            "font": self._pools["fonts"].add(font_to_json(obj.font)),
            "fill": self._pools["fills"].add(fill_to_json(obj.fill)),
            "border": self._pools["borders"].add(border_to_json(obj.border)),
            "alignment": self._pools["alignments"].add(alignment_to_json(obj.alignment)),
            "protection": self._pools["protections"].add(protection_to_json(obj.protection)),
            "numFmt": _number_format(obj.number_format),
        }
        ext = getattr(getattr(obj, "_style", None), "extLst", None)
        if ext:  # the format's extensions, e.g. a checkbox in the cell
            parts["extLst"] = ext
        number = getattr(getattr(obj, "_style", None), "numFmtId", 0)
        if number in LOCAL_FORMATS and parts["numFmt"] == "General":
            parts["numFmtId"] = number
        for flag in CELL_FLAGS:  # text typed after an apostrophe; a pivot table field's button
            if getattr(obj, flag, None):
                parts[flag] = True
        return parts

    def add(self, obj) -> int:
        """Register the style of a cell (or row/column dimension)."""
        style = self._parts(obj)
        named = obj.parent.parent._named_styles  # (rows and columns have no ``style``)
        number = obj._style.xfId if obj._style is not None else 0
        name = named[number].name if 0 <= number < len(named) else None
        if isinstance(name, str) and name not in ("Normal", self._default_name):
            style["style"] = name  # the named style (cell style) the cell is based on
        return self._styles.add(style)

    def add_named(self, named_styles) -> None:
        """Register the workbook's named styles (Excel's cell styles gallery)."""
        from openpyxl import Workbook

        def look(style) -> list:
            return [font_to_json(style.font), fill_to_json(style.fill), border_to_json(style.border),
                    alignment_to_json(style.alignment), protection_to_json(style.protection),
                    style.number_format or "General"]

        for named in named_styles:
            if named.builtinId == 0:
                self._default_name = named.name
            # The default style is kept only when it differs from openpyxl's.
            if named.name == "Normal" and look(named) == look(Workbook()._named_styles["Normal"]):
                continue
            entry: dict[str, Any] = {"name": named.name}
            if named.builtinId is not None:
                entry["builtinId"] = named.builtinId
            if named.hidden:
                entry["hidden"] = True
            if getattr(named, "customBuiltin", None):  # a built-in style that was changed
                entry["customBuiltin"] = True
            if getattr(named, "iLevel", None) is not None:  # RowLevel_1, ColLevel_2...
                entry["iLevel"] = named.iLevel
            if getattr(named, "excludes", None):  # "Style includes" unticked
                entry["excludes"] = named.excludes
            entry.update(self._parts(named))
            self._named.append(entry)

    def to_json(self) -> dict[str, list[Any]]:
        result = {name: pool.items for name, pool in self._pools.items()}
        result["cellStyles"] = self._styles.items
        if self._named:
            result["namedStyles"] = self._named
        return result


class StyleApplier:
    """Applies exported styles to cells while importing."""

    def __init__(self, styles: dict[str, list[Any]]):
        self._styles = styles
        self._objects: dict[int, tuple] = {}
        self._arrays: dict[int, Any] = {}

    def _build(self, style: dict[str, Any]) -> tuple:
        return (
            font_from_json(self._styles["fonts"][style["font"]]),
            fill_from_json(self._styles["fills"][style["fill"]]),
            border_from_json(self._styles["borders"][style["border"]]),
            alignment_from_json(self._styles["alignments"][style["alignment"]]),
            protection_from_json(self._styles["protections"][style["protection"]]),
            style.get("numFmt", "General"),
        )

    def objects(self, index: int) -> tuple:
        if index not in self._objects:
            self._objects[index] = self._build(self._styles["cellStyles"][index])
        return self._objects[index]

    def register_named(self, wb) -> None:
        """Add the exported named styles to a workbook."""
        from openpyxl.styles import NamedStyle

        existing = set(wb.named_styles)
        for entry in self._styles.get("namedStyles") or []:
            if (entry.get("builtinId") == 0 or entry["name"] == "Normal") and "Normal" in existing:
                # The default style: its formatting, maybe a localized name.
                default = wb._named_styles["Normal"]
                (default.font, default.fill, default.border, default.alignment, default.protection,
                 default.number_format) = self._build(entry)
                default.name = entry["name"]
                default.builtinId = entry.get("builtinId")
                default.customBuiltin = entry.get("customBuiltin")
                default.iLevel = entry.get("iLevel")
                default.excludes = entry.get("excludes")
                existing = set(wb.named_styles)
                continue
            if entry["name"] in existing:
                continue
            font, fill, border, alignment, protection, num_fmt = self._build(entry)
            named = NamedStyle(
                name=entry["name"], font=font, fill=fill, border=border, alignment=alignment,
                protection=protection, number_format=num_fmt, builtinId=entry.get("builtinId"),
                hidden=entry.get("hidden", False),
            )
            named.customBuiltin = entry.get("customBuiltin")  # written by openpyxl_fixes, as is
            named.iLevel = entry.get("iLevel")
            named.excludes = entry.get("excludes")
            # wb.add_named_style() compares the name with all those before it: a
            # workbook with 22,000 styles took half a minute.
            existing.add(entry["name"])
            named._style.xfId = len(wb._named_styles)
            list.append(wb._named_styles, named)
            named.bind(wb)

    def apply(self, obj, index: int) -> None:
        from copy import copy

        if index in self._arrays:
            obj._style = copy(self._arrays[index])
            return
        font, fill, border, alignment, protection, num_fmt = self.objects(index)
        name = self._styles["cellStyles"][index].get("style")
        if name:  # first the named style, then the cell's own formatting
            obj._style = copy(obj.parent.parent._named_styles[name].as_tuple())
        obj.font = font
        obj.fill = fill
        obj.border = border
        obj.alignment = alignment
        obj.protection = protection
        obj.number_format = num_fmt
        if self._styles["cellStyles"][index].get("numFmtId") in LOCAL_FORMATS:
            obj._style.numFmtId = self._styles["cellStyles"][index]["numFmtId"]
        for flag in CELL_FLAGS:
            if self._styles["cellStyles"][index].get(flag):
                setattr(obj, flag, True)
        ext = self._styles["cellStyles"][index].get("extLst")
        if ext:
            obj._style = ExtStyleArray(obj._style, ext)
        self._arrays[index] = copy(obj._style)


# ---------------------------------------------------------------------------
# Rich text (several differently formatted runs inside one cell)
# ---------------------------------------------------------------------------

_INLINE_FONT_ATTRS = [
    "rFont", "sz", "b", "i", "u", "strike", "vertAlign", "color",
    "family", "charset", "scheme", "outline", "shadow", "condense", "extend",
]


def rich_text_to_json(value) -> list[Any]:
    """Plain runs become strings, formatted runs {"text": ..., "font": {...}}."""
    runs: list[Any] = []
    for run in value:
        if isinstance(run, str):
            runs.append(run)
            continue
        font = {}
        for attr in _INLINE_FONT_ATTRS:
            attr_value = getattr(run.font, attr, None)
            if attr == "color":
                attr_value = color_to_json(attr_value)
            if attr_value is None or attr_value is False:
                continue
            font[attr] = attr_value
        runs.append({"text": run.text, "font": font})
    return runs


def rich_text_from_json(runs: list[Any]):
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont

    parts = []
    for run in runs:
        if isinstance(run, str):
            parts.append(run)
            continue
        kwargs = dict(run.get("font", {}))
        if "color" in kwargs:
            kwargs["color"] = color_from_json(kwargs["color"])
        parts.append(TextBlock(InlineFont(**kwargs), run["text"]))
    return CellRichText(parts)
