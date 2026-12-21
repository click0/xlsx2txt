"""Make openpyxl read and write with the standard library's ElementTree.

openpyxl uses lxml when it is installed (and the environment variable
``OPENPYXL_LXML`` is not ``False``). xlsx2txt works on what ElementTree reads
and writes, and patches it: with lxml, parts of workbooks were lost and the
same file exported differently (``<x/>`` or ``<x />`` in the model) depending
on what is installed. The choice is made when openpyxl is first imported, so
xlsx2txt imports it without lxml (``load``); when openpyxl was already
imported with lxml, the XML functions its modules took from
``openpyxl.xml.functions`` are replaced with the ElementTree ones
(``use_elementtree``), as openpyxl would have chosen without lxml.
"""

import os
import sys
from functools import partial


def load() -> None:
    """Import openpyxl without lxml, or switch it to ElementTree if it was
    already imported with it."""
    if "openpyxl" not in sys.modules:
        setting = os.environ.get("OPENPYXL_LXML")
        os.environ["OPENPYXL_LXML"] = "False"
        try:
            import openpyxl  # noqa: F401
        finally:
            if setting is None:
                del os.environ["OPENPYXL_LXML"]
            else:
                os.environ["OPENPYXL_LXML"] = setting
    from openpyxl import xml

    if xml.LXML:
        use_elementtree()


def use_elementtree() -> None:
    """Switch an openpyxl imported with lxml to ElementTree."""
    import xml.etree.ElementTree as ElementTree

    import openpyxl
    from et_xmlfile import xmlfile
    from openpyxl import xml
    from openpyxl.cell import _writer as cell_writer
    from openpyxl.xml import functions

    fromstring = ElementTree.fromstring
    iterparse = ElementTree.iterparse
    if xml.DEFUSEDXML:
        from defusedxml.ElementTree import fromstring, iterparse
    replacements = {
        "Element": ElementTree.Element,
        "SubElement": ElementTree.SubElement,
        "fromstring": fromstring,
        "iterparse": iterparse,
        "tostring": partial(ElementTree.tostring, encoding="utf-8"),
        "QName": ElementTree.QName,
        "register_namespace": ElementTree.register_namespace,
        "xmlfile": xmlfile,
        "write_cell": cell_writer.etree_write_cell,
    }
    # The objects to replace: what openpyxl.xml.functions (and the cell
    # writer) hold now, wherever a module of openpyxl took them.
    current = {name: getattr(functions, name) for name in replacements if hasattr(functions, name)}
    current["write_cell"] = cell_writer.write_cell
    for name, value in list(sys.modules.items()):
        if value is None or not (name == "openpyxl" or name.startswith("openpyxl.")):
            continue
        for attribute, old in current.items():
            if getattr(value, attribute, None) is old and old is not replacements[attribute]:
                setattr(value, attribute, replacements[attribute])
    # The prefixes openpyxl gives ElementTree when it uses it.
    for prefix, uri in (
        (xml.constants.DCTERMS_PREFIX, xml.constants.DCTERMS_NS),
        ("dcmitype", "http://purl.org/dc/dcmitype/"),
        ("cp", xml.constants.COREPROPS_NS),
        ("c", xml.constants.CHART_NS),
        ("a", xml.constants.DRAWING_NS),
        ("s", xml.constants.SHEET_MAIN_NS),
        ("r", xml.constants.REL_NS),
        ("vt", xml.constants.VTYPES_NS),
        ("xdr", xml.constants.SHEET_DRAWING_NS),
        ("cdr", xml.constants.CHART_DRAWING_NS),
        ("xml", xml.constants.XML_NS),
        ("cust", xml.constants.CUSTPROPS_NS),
    ):
        try:
            ElementTree.register_namespace(prefix, uri)
        except ValueError:  # "xml" is reserved, and known already
            pass
    xml.LXML = openpyxl.LXML = cell_writer.LXML = functions.LXML = False
