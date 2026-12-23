"""xlsx2txt - Bidirectional Excel converter for Git version control."""

__version__ = "0.9.15"
__author__ = "Vladyslav V. Prodan"

# openpyxl must read and write with ElementTree, not lxml (see openpyxl_backend).
from xlsx2txt import openpyxl_backend as _openpyxl_backend

_openpyxl_backend.load()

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
