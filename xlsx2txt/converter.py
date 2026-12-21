"""High level operations: export, import, verify, diff."""

import tempfile
from pathlib import Path
from typing import Any

from xlsx2txt.compare import diff_models, validate_model
from xlsx2txt.exporter import export_model
from xlsx2txt.importer import has_macros, import_model
from xlsx2txt.storage import FormatError, check_checksums, read_model, write_model

EXCEL_SUFFIXES = {".xlsx", ".xlsm", ".xltx", ".xltm"}

PathLike = str | Path


def export_xlsx(input_file: PathLike, output_dir: PathLike, force: bool = False,
                cached_values: bool = True) -> dict[str, Any]:
    """Export an Excel file to an xlsx2txt directory. Returns the model."""
    model = export_model(input_file, cached_values=cached_values)
    write_model(model, output_dir, force=force)
    return model


def import_dir(input_dir: PathLike, output_file: PathLike) -> Path:
    """Build an Excel file from an xlsx2txt directory."""
    model = read_model(input_dir)
    errors = validate_model(model)
    if errors:
        raise ValueError("Invalid xlsx2txt data:\n  " + "\n  ".join(errors))
    return import_model(model, output_file, results=_is_as_exported(input_dir))


def _is_as_exported(input_dir: PathLike) -> bool:
    """Whether the cells of an export are those it was written with: the last
    results of formulas are then still right."""
    try:
        checks = check_checksums(input_dir)
    except FormatError:  # no checksums
        return False
    changed = set(checks["modified"]) - set(checks["lineEnds"]) | set(checks["missing"]) | set(checks["extra"])
    return not any(name.startswith(("data/sheets/", "data/workbook.json")) for name in changed)


def load_model(path: PathLike, cached_values: bool = True) -> dict[str, Any]:
    """Load a model from an Excel file or an xlsx2txt directory."""
    path = Path(path)
    if path.is_dir():
        return read_model(path)
    return export_model(path, cached_values=cached_values)


def roundtrip_diff(model: dict[str, Any]) -> list[str]:
    """Import a model into a temporary workbook, re-export it and compare."""
    suffix = ".xlsm" if has_macros(model) or model["workbook"].get("macroEnabled") else ".xlsx"
    with tempfile.TemporaryDirectory() as tmp:
        target = Path(tmp) / f"roundtrip{suffix}"
        import_model(model, target, results=True)
        again = export_model(target, cached_values=False)
    return diff_models(model, again, ignore_cached=True)


def verify_dir(input_dir: PathLike, against: PathLike | None = None,
               roundtrip: bool = True) -> dict[str, Any]:
    """Verify an xlsx2txt directory.

    Checks file checksums, internal consistency, optionally that the data
    survives an import/export round-trip and that it matches an Excel file.
    """
    input_dir = Path(input_dir)
    model = read_model(input_dir)
    report: dict[str, Any] = {
        "checksums": check_checksums(input_dir),
        "errors": [],
        "roundtrip": [],
        "against": [],
    }
    report["errors"] = validate_model(model)
    if roundtrip and not report["errors"]:
        try:
            report["roundtrip"] = roundtrip_diff(model)
        except ValueError as error:  # a value that cannot be written to a workbook
            report["errors"].append(str(error))
    if against is not None:
        report["against"] = diff_models(model, export_model(against), ignore_cached=True)
    checks = report["checksums"]
    report["ok"] = not (
        checks["modified"] or checks["missing"] or report["errors"]
        or report["roundtrip"] or report["against"]
    )
    return report
