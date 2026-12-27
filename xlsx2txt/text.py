"""Plain-text rendering of a model, one line per cell.

Used by ``xlsx2txt cat`` so that ``git diff`` can show changes inside
Excel files directly (see "Git integration" in the README).
"""

import html
import re
from typing import Any

from xlsx2txt import controls
from xlsx2txt.compare import resolve_style
from xlsx2txt.drawings import chart_title
from xlsx2txt.links import describe as describe_link
from xlsx2txt.pivots import describe as describe_pivot
from xlsx2txt.richdata import cell_pictures
from xlsx2txt.shapes import DIAGRAM_KINDS, is_picture, shape_cell
from xlsx2txt.threads import person_names
from xlsx2txt.xmlfrag import local_name


def _dialog_controls(vml: str) -> list[str]:
    """The controls of a dialog sheet's VML drawing, with their texts."""
    result = []
    for shape in re.findall(r"<v:shape\b.*?</v:shape>", vml, re.S):
        kind = re.search(r'ObjectType="([^"]*)"', shape)
        text = " ".join(html.unescape(t).strip() for t in re.findall(r"<font\b[^>]*>([^<]*)</font>", shape)
                        if t.strip())
        line = f"  {kind.group(1) if kind else 'shape'}"
        result.append(f"{line}: {text!r}" if text else line)
    return result


def _color(value: Any) -> str:
    if isinstance(value, str):
        return value
    if isinstance(value, dict):
        return ",".join(f"{k}={v}" for k, v in value.items())
    return str(value)


def describe_style(style: dict[str, Any], default: dict[str, Any]) -> str:
    """Short human readable description of the parts that differ from the default."""
    parts: list[str] = []
    font = style.get("font", {})
    if font != default.get("font"):
        bits = []
        if font.get("name") and font.get("name") != default.get("font", {}).get("name"):
            bits.append(font["name"])
        if font.get("size") and font.get("size") != default.get("font", {}).get("size"):
            bits.append(f"{font['size']:g}pt")
        for flag in ("bold", "italic", "strike"):
            if font.get(flag):
                bits.append(flag)
        if font.get("underline"):
            bits.append("underline")
        if "color" in font and font.get("color") != default.get("font", {}).get("color"):
            bits.append(f"color {_color(font['color'])}")
        if bits:
            parts.append("font " + " ".join(bits))
    fill = style.get("fill", {})
    if fill != default.get("fill"):
        if "gradient" in fill:
            parts.append("fill gradient")
        elif fill.get("patternType"):
            color = fill.get("fgColor")
            parts.append(f"fill {fill['patternType']}" + (f" {_color(color)}" if color else ""))
    border = style.get("border", {})
    if border != default.get("border"):
        sides = [f"{side}:{data.get('style')}" for side, data in border.items() if isinstance(data, dict)]
        if sides:
            parts.append("border " + " ".join(sides))
    alignment = style.get("alignment", {})
    if alignment != default.get("alignment"):
        parts.append("align " + " ".join(f"{k}={v}" for k, v in alignment.items()))
    if style.get("numFmt", "General") != default.get("numFmt", "General"):
        parts.append(f"format {style['numFmt']}")
    protection = style.get("protection", {})
    if protection != default.get("protection"):
        parts.append("protection " + " ".join(f"{k}={v}" for k, v in protection.items()))
    if style.get("extLst"):  # a cell control (xl/featurePropertyBag) or another extension
        parts.append("checkbox" if "xfComplement" in style["extLst"] else "extensions")
    if style.get("quotePrefix"):
        parts.append("quote prefix")
    if style.get("pivotButton"):
        parts.append("pivot button")
    return "; ".join(parts)


def _value(record: dict[str, Any], pictures: dict[int, str] | None = None) -> str:
    value_type = record.get("t")
    if "vm" in record and (pictures or {}).get(record["vm"]):
        return f"picture in cell: {pictures[record['vm']]}"
    if "vm" in record:
        return f"{record.get('v')} (rich value {record['vm']})"
    if value_type == "f":
        text = record.get("f") or f"<{record.get('fType', 'formula')}>"
        if record.get("fType") == "array" and "cm" in record:
            text = f"{text} (spills over {record.get('fRef')})"  # dynamic array
        elif record.get("fType") == "array":
            text = f"{{{text}}} over {record.get('fRef')}"
        if "v" in record:
            text += f"  -> {record['v']!r}"
        return text
    # The reading of Japanese text (furigana).
    runs = (record.get("phonetic") or {}).get("runs")
    reading = f" (phonetic: {' '.join(run.get('text', '') for run in runs)})" if runs else ""
    if value_type == "rs":
        text = "".join(run if isinstance(run, str) else run.get("text", "") for run in record["v"])
        return repr(text) + " (rich text)" + reading
    if value_type == "e":
        return str(record.get("v"))
    if "v" in record:
        return repr(record["v"]) + reading
    return ""


def _shape_lines(sheet: dict[str, Any], model: dict[str, Any], cells: bool = True) -> list[str]:
    """``cells``: the sheet has cells the shapes are at (a chart sheet has not)."""
    lines = []
    for shape in sheet.get("shapes", []):
        line = f"shape {shape.get('name', '')!r}"
        if cells:
            line += f" at {shape_cell(shape) or '?'}"
        if shape.get("text"):
            line += f": {shape['text']!r}"
        rels = (shape.get("rels") or {}).values()
        add_in = any(rel.get("type") == "webextension" for rel in rels)
        if add_in:
            line += "  [Office add-in]"
        elif any(rel.get("type") in DIAGRAM_KINDS for rel in rels):
            line += "  [SmartArt]"
        for rel in rels:
            if rel.get("type") == "chart":  # a chart openpyxl cannot read, kept with the shapes
                xml = (model.get("chartParts") or {}).get(rel.get("file"), b"").decode("utf-8", "replace")
                title = chart_title({"xml": xml}) if xml else None
                line += f"  [chart {title!r}]" if title else "  [chart]"
            elif rel.get("type") not in DIAGRAM_KINDS:
                # An add-in's picture for applications without it, or a picture kept as a shape.
                picture = "picture" if add_in or is_picture(shape.get("xml", "")) else "fill"
                line += f"  <link {rel['target']}>" if "target" in rel else f"  [{picture} {rel.get('file')}]"
        lines.append(line)
    return lines


def render_text(model: dict[str, Any], styles: bool = True) -> str:
    """Render a model as stable, diff-friendly text."""
    lines: list[str] = []
    style_table = model["styles"]
    default = resolve_style(style_table, 0)
    workbook = model["workbook"]
    pictures = cell_pictures(model)

    names = workbook.get("definedNames", [])
    for name in names:
        lines.append(f"name {name['name']} = {name['value']}")
    for index, link in enumerate(workbook.get("externalLinks", []), 1):
        lines.append(f"external link [{index}] -> {describe_link(link)}")
    for fragment in workbook.get("xmlElements", []):
        lines.append(f"workbook element <{local_name(fragment)}>")
    for style in (model["styles"].get("tableStyles") or {}).get("styles", []):
        parts = ", ".join(element["type"] for element in style.get("elements", []))
        lines.append(f"table style {style['name']}: {parts}")
    if lines:
        lines.append("")

    for sheet in model["sheets"]:
        header = f"=== {sheet['name']}"
        if sheet.get("type"):
            header += {"macrosheet": " (Excel 4.0 macro sheet)", "intlMacrosheet": " (Excel 4.0 international macro sheet)",
                       "dialogsheet": " (Excel 5 dialog sheet)"}.get(sheet["type"], f" ({sheet['type']})")
        if sheet.get("state"):
            header += f" [{sheet['state']}]"
        lines.append(header + " ===")
        for rng in sheet.get("mergedCells", []):
            lines.append(f"merged {rng}")
        if sheet.get("background"):
            lines.append(f"background picture: {sheet['background']}")
        for prog_id, file in controls.objects(sheet.get("oleObjects") or {}):
            lines.append(f"embedded object {prog_id}: {file}")
        for name in controls.names(sheet.get("formControls") or {}):
            lines.append(f"form control {html.unescape(name)!r}")
        for name in controls.loose_names(sheet.get("vmlShapes") or {}):
            lines.append(f"legacy {html.unescape(name)}")
        for rel in (sheet.get("headerFooterPictures") or {}).get("rels", {}).values():
            lines.append(f"header/footer picture: {rel.get('file')}")
        for image in sheet.get("images", []):
            anchor = image["anchor"]
            where = anchor.get("from", {}).get("cell", anchor.get("type"))
            lines.append(f"image at {where}: {image['file']}")
        for chart in sheet.get("charts", []):
            where = chart["anchor"].get("from", {}).get("cell", chart["anchor"].get("type"))
            title = chart_title(chart)
            lines.append(f"chart at {where}" + (f": {title}" if title else ""))
        lines.extend(_shape_lines(sheet, model))
        for fragment in sheet.get("xmlElements", []):
            lines.append(f"element <{local_name(fragment)}>")
        for ext in sheet.get("extensions", []):
            lines.append(f"extension: {ext.get('type')}")
        for entry in sheet.get("linkedElements", []):
            targets = sorted({rel["target"] for rel in (entry.get("parts") or {}).values() if "target" in rel})
            lines.append(f"element <{local_name(entry['xml'])}>" + "".join(f"  <link {t}>" for t in targets))
            if sheet.get("type") == "dialogsheet":  # the dialog: its frame and controls
                for rel in (entry.get("parts") or {}).values():
                    vml = (model.get("extensionParts") or {}).get(rel.get("file"), b"").decode("utf-8", "replace")
                    lines.extend(_dialog_controls(vml))
        names = person_names(workbook.get("persons") or [])
        for record in sheet.get("threadedComments", []):
            author = names.get(record.get("personId"), record.get("personId", "?"))
            kind = "  reply" if record.get("parentId") else f"thread at {record.get('ref')}"
            done = " [resolved]" if record.get("done") in ("1", "true") else ""
            lines.append(f"{kind}{done}: {author}: {record.get('text', '')!r}")
        for entry in sheet.get("pivotTables", []):
            description = describe_pivot((model.get("pivots") or {}).get(entry["table"], ""))
            lines.append(f"pivot table {description or entry['table']}")
        for coord, record in sheet.get("cells", {}).items():
            value = _value(record, pictures)
            line = f"{coord}: {value}" if value else f"{coord}:"
            if styles and record.get("s"):
                description = describe_style(resolve_style(style_table, record["s"]), default)
                if description:
                    line += f"  [{description}]"
            if "link" in record:
                line += f"  <link {record['link'].get('target') or record['link'].get('location')}>"
            if "comment" in record:
                line += f"  # {record['comment'].get('author', '')}: {record['comment'].get('text', '')!r}"
            lines.append(line)
        lines.append("")

    for chartsheet in workbook.get("chartsheets", []):
        lines.append(f"=== {chartsheet['name']} (chart sheet) ===")
        for chart in chartsheet.get("charts", []):
            title = chart_title(chart)
            lines.append("chart" + (f": {title}" if title else ""))
        lines.extend(_shape_lines(chartsheet, model, cells=False))
        lines.append("")

    for name in sorted(model.get("vbaSources") or {}):
        lines.append(f"=== VBA {name} ===")
        lines.extend(model["vbaSources"][name].rstrip("\n").split("\n"))
        lines.append("")

    return "\n".join(lines).rstrip("\n") + "\n"
