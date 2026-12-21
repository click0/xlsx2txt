"""xlsx2txt - Bidirectional Excel converter for Git version control."""

__version__ = "0.9.9"
__author__ = "Vladyslav V. Prodan"

import os as _os
import sys as _sys

# openpyxl switches to lxml when it is installed; xlsx2txt works on what the
# standard library's ElementTree reads and writes (and patches it), so
# openpyxl is loaded without lxml. The choice is made when openpyxl is first
# imported: if it already was, with lxml, export and import refuse to run
# (openpyxl_fixes.check_openpyxl) instead of losing parts of the workbook.
if "openpyxl" not in _sys.modules:
    _lxml_setting = _os.environ.get("OPENPYXL_LXML")
    _os.environ["OPENPYXL_LXML"] = "False"
    try:
        import openpyxl  # noqa: F401
    finally:
        if _lxml_setting is None:
            del _os.environ["OPENPYXL_LXML"]
        else:
            _os.environ["OPENPYXL_LXML"] = _lxml_setting

from xlsx2txt import openpyxl_fixes  # noqa: F401,E402  (applied on import)
from xlsx2txt.reader import read_cell, read_cell_style, read_sheet
from xlsx2txt.models import Cell, CellStyle, Sheet
from xlsx2txt.exporter import export_model
from xlsx2txt.importer import build_workbook, import_model
from xlsx2txt.converter import export_xlsx, import_dir, load_model, verify_dir
from xlsx2txt.compare import diff_models

__all__ = [
    "read_cell", "read_cell_style", "read_sheet",
    "Cell", "CellStyle", "Sheet",
    "export_model", "build_workbook", "import_model",
    "export_xlsx", "import_dir", "load_model", "verify_dir", "diff_models",
    "__version__",
]
