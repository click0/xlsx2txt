"""A pytest plugin (``python -m pytest -p tests.openpyxl_first``) that imports openpyxl
before xlsx2txt, as a program using both may: with lxml installed, openpyxl
then uses it, and xlsx2txt has to switch it to ElementTree
(xlsx2txt.openpyxl_backend)."""

import openpyxl  # noqa: F401
