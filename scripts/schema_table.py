"""Make tests/spreadsheetml.json, what the fuzz tests know of the file format.

For every element of a spreadsheet part: its attributes with sample values and
its children. The tests build files from it (tests/schema_cases.py), so they
also have what openpyxl has no model for.

Usage: python scripts/schema_table.py DIRECTORY, a directory with sml.xsd and
shared-commonSimpleTypes.xsd of ECMA-376 Part 4 (Transitional), which
https://ecma-international.org/publications-and-standards/standards/ecma-376/
has. Needed only when the table is to have more parts.
"""

import json
import sys
from pathlib import Path
from xml.etree import ElementTree

XS = "{http://www.w3.org/2001/XMLSchema}"
ROOTS = {
    "worksheet": "CT_Worksheet", "workbook": "CT_Workbook", "styleSheet": "CT_Stylesheet", "table": "CT_Table",
    "chartsheet": "CT_Chartsheet", "comments": "CT_Comments", "externalLink": "CT_ExternalLink",
    "pivotTableDefinition": "CT_pivotTableDefinition", "pivotCacheDefinition": "CT_PivotCacheDefinition",
    "pivotCacheRecords": "CT_PivotCacheRecords",
}
# Samples by simple type, where the restrictions of the schema do not say enough.
SAMPLES = {
    "string": ["txt"], "ST_Xstring": ["txt"], "dateTime": ["2020-01-02T03:04:05"], "hexBinary": ["1A2B"],
    "base64Binary": ["1A2B"], "ST_Ref": ["A1:B2"], "ST_CellRef": ["B2"], "ST_Sqref": ["A1:B2"],
    "ST_Formula": ["A1+1"], "ST_UnsignedIntHex": ["FF00AA11"], "ST_UnsignedShortHex": ["1A2B"],
    "ST_Guid": ["{0B2C8A5B-6D5C-4F0E-9B0A-000000000001}"], "boolean": ["1", "0"],
    "double": ["1.5"], "float": ["1.5"], "decimal": ["1.5"],
    "ST_TextRotation": ["45"], "ST_PositiveUniversalMeasure": ["210mm"], "ST_CellSpans": ["1:3"],
}


_BY_NAME = {"tint": ["0.5"], "position": ["0.5"], "textRotation": ["45"], "paperHeight": ["297mm"], "paperWidth": ["210mm"]}


def local(name):
    return (name or "").split(":")[-1]


class Schema:
    def __init__(self, directory):
        self.types, self.groups, self.attribute_groups = {}, {}, {}
        for file in ("sml.xsd", "shared-commonSimpleTypes.xsd"):
            for element in ElementTree.parse(Path(directory) / file).getroot():
                name = element.get("name")
                if element.tag in (XS + "complexType", XS + "simpleType"):
                    self.types.setdefault(name, element)
                elif element.tag == XS + "group":
                    self.groups[name] = element
                elif element.tag == XS + "attributeGroup":
                    self.attribute_groups[name] = element

    def is_complex(self, name):
        return name in self.types and self.types[name].tag == XS + "complexType"

    def samples(self, name):
        if name in SAMPLES:
            return SAMPLES[name]
        if name not in self.types:
            return ["3"] if "nt" in name or "ort" in name or "yte" in name or "ong" in name else ["txt"]
        restriction = self.types[name].find(XS + "restriction")
        if restriction is None:
            union = self.types[name].find(XS + "union")
            members = (union.get("memberTypes") or "").split() if union is not None else []
            return self.samples(local(members[0])) if members else ["txt"]
        listed = [value.get("value") for value in restriction.findall(XS + "enumeration")]
        if listed:
            return listed
        values = self.samples(local(restriction.get("base")))
        for limit, outside in (("minInclusive", lambda v, x: v < x), ("maxInclusive", lambda v, x: v > x)):
            found = restriction.find(XS + limit)
            if found is not None:
                values = [found.get("value") if outside(float(v), float(found.get("value"))) else v for v in values]
        return values

    def attributes(self, element):
        """``{name: {"values", "default", "required"}}``; those of other namespaces (r:id) are left out."""
        result = {}
        for child in element:
            if child.tag == XS + "attribute" and child.get("name"):
                name = child.get("name")
                entry = {"values": _BY_NAME.get(name) or self.samples(local(child.get("type")))}
                if child.get("default") is not None:
                    entry["default"] = child.get("default")
                if child.get("use") == "required":
                    entry["required"] = True
                result[child.get("name")] = entry
            elif child.tag == XS + "attributeGroup":
                result.update(self.attributes(self.attribute_groups[local(child.get("ref"))]))
            elif child.tag in (XS + "complexContent", XS + "simpleContent", XS + "extension", XS + "restriction"):
                if self.is_complex(local(child.get("base"))):
                    result.update(self.attributes(self.types[local(child.get("base"))]))
                result.update(self.attributes(child))
        return result

    def children(self, element, optional=False, many=False):
        """``[[name, type or sample text, required, may repeat]]`` in order."""
        result = []
        for child in element:
            is_optional = optional or child.get("minOccurs") == "0"
            repeats = many or child.get("maxOccurs", "1") != "1"
            if child.tag == XS + "element" and child.get("name"):
                kind = local(child.get("type"))
                result.append([child.get("name"), kind if self.is_complex(kind) else "=" + self.samples(kind)[0],
                               not is_optional, repeats])
            elif child.tag == XS + "group":
                result += self.children(self.groups[local(child.get("ref"))], is_optional, repeats)
            elif child.tag == XS + "choice":
                result += self.children(child, True, repeats)
            elif child.tag in (XS + "sequence", XS + "all", XS + "complexContent", XS + "extension"):
                result += self.children(child, is_optional, repeats)
        return result

    def table(self):
        types, waiting = {}, list(ROOTS.values())
        while waiting:
            name = waiting.pop()
            if name in types or name == "CT_ExtensionList":
                continue
            element = self.types[name]
            entry = types[name] = {}
            attributes = self.attributes(element)
            children = [child for child in self.children(element) if child[1] != "CT_ExtensionList"]
            if attributes:
                entry["attributes"] = attributes
            if children:
                entry["children"] = children
            if element.find(XS + "simpleContent") is not None:
                base = element.find(f"{XS}simpleContent/{XS}extension")
                entry["text"] = self.samples(local(base.get("base")))[0]
            waiting += [child[1] for child in children if not child[1].startswith("=")]
        return {"roots": ROOTS, "types": dict(sorted(types.items()))}


if __name__ == "__main__":
    target = Path(__file__).resolve().parent.parent / "tests" / "spreadsheetml.json"
    table = Schema(sys.argv[1]).table()
    lines = ",\n".join(f"  {json.dumps(name)}: {json.dumps(entry)}" for name, entry in table["types"].items())
    target.write_text(f'{{"roots": {json.dumps(table["roots"])},\n "types": {{\n{lines}\n}}}}\n', encoding="utf-8")
    print(f"{target}: {len(table['types'])} types")
