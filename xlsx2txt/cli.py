"""Command-line interface for xlsx2txt."""

import sys
import zipfile
from pathlib import Path

# Allow running as script: python cli.py or .\cli.py
if __name__ == "__main__" and __package__ is None:
    sys.path.insert(0, str(Path(__file__).parent.parent))

import click

from xlsx2txt import __version__
from xlsx2txt.converter import EXCEL_SUFFIXES, export_xlsx, import_dir, load_model, verify_dir
from xlsx2txt.compare import diff_models
from xlsx2txt.links import describe as describe_link
from xlsx2txt.storage import FormatError, read_model
from xlsx2txt.text import render_text

def _explain(error: Exception) -> str:
    """A message for any error: broken input makes openpyxl, zipfile and the
    XML parser raise a wide range of exceptions, some with little to say."""
    if isinstance(error, (FormatError, ValueError, OSError, zipfile.BadZipFile)):
        return str(error)
    return f"{type(error).__name__}: {error}"


def _fail(message: str) -> None:
    click.echo(f"Error: {message}", err=True)
    sys.exit(1)


@click.group()
@click.version_option(version=__version__, prog_name="xlsx2txt")
def main():
    """xlsx2txt - Bidirectional Excel converter for Git version control."""
    pass


@main.command()
@click.argument("input_file", type=click.Path(exists=True, dir_okay=False))
@click.argument("output_dir", type=click.Path(file_okay=False), required=False)
@click.option("--mode", type=click.Choice(["normal", "debug"]), default="normal",
              help="debug: print every written file and extra details.")
@click.option("--no-cached-values", is_flag=True,
              help="Do not store last calculated values of formula cells.")
@click.option("--force", is_flag=True, help="Write into a non-empty directory.")
def export(input_file, output_dir, mode, no_cached_values, force):
    """Export XLSX to text format.

    OUTPUT_DIR defaults to the input file name without extension.
    """
    source = Path(input_file)
    if source.suffix.lower() not in EXCEL_SUFFIXES:
        _fail(f"Unsupported file type: {source.suffix or '(none)'}")
    target = Path(output_dir) if output_dir else source.with_suffix("")
    try:
        model = export_xlsx(source, target, force=force, cached_values=not no_cached_values)
    except OSError as exc:
        _fail(str(exc))
    except Exception as exc:
        _fail(f"Cannot read {source}: {_explain(exc)}")

    manifest = model["manifest"]
    click.echo(
        f"Exported {source} -> {target} "
        f"({manifest['sheetCount']} sheet(s), {manifest['cellCount']} cell(s))"
    )
    for warning in manifest["warnings"]:
        click.echo(f"Warning: {warning}", err=True)
    if mode == "debug":
        for path in sorted(p for p in target.rglob("*") if p.is_file()):
            click.echo(f"  {path.relative_to(target).as_posix()}")


@main.command("import")
@click.argument("input_dir", type=click.Path(exists=True, file_okay=False))
@click.argument("output_file", type=click.Path(dir_okay=False), required=False)
@click.option("--force", is_flag=True, help="Overwrite OUTPUT_FILE if it exists.")
def import_cmd(input_dir, output_file, force):
    """Import text format to XLSX.

    OUTPUT_FILE defaults to the directory name plus the original extension.
    """
    source = Path(input_dir)
    try:
        if output_file:
            target = Path(output_file)
        else:
            manifest = read_model(source)["manifest"]
            extension = manifest.get("source", {}).get("type", "xlsx")
            if f".{extension}" not in EXCEL_SUFFIXES:
                _fail(f"Unknown file type in {source / 'manifest.json'}: {extension!r} (give OUTPUT_FILE)")
            target = source.resolve().with_name(f"{source.resolve().name}.{extension}")
        if target.exists() and not force:
            _fail(f"File exists: {target} (use --force to overwrite)")
        import_dir(source, target)
    except Exception as exc:
        _fail(_explain(exc))
    click.echo(f"Imported {source} -> {target}")


@main.command()
@click.argument("input_dir", type=click.Path(exists=True, file_okay=False))
@click.option("--against", type=click.Path(exists=True, dir_okay=False),
              help="Also compare the data with this Excel file.")
@click.option("--no-roundtrip", is_flag=True, help="Skip the import/export round-trip check.")
def verify(input_dir, against, no_roundtrip):
    """Verify text format integrity."""
    try:
        report = verify_dir(input_dir, against=against, roundtrip=not no_roundtrip)
    except Exception as exc:
        _fail(_explain(exc))

    checks = report["checksums"]
    for rel in checks["modified"]:
        click.echo(f"MODIFIED  {rel}" + (" (line ends only)" if rel in checks["lineEnds"] else ""))
    if checks["lineEnds"]:
        click.echo("Line ends were converted, as Git does on Windows: a .gitattributes with \"* -text\" in the "
                   "directory prevents it (export writes one); export again or check the files out again", err=True)
    for rel in checks["missing"]:
        click.echo(f"MISSING   {rel}")
    for rel in checks["extra"]:
        click.echo(f"EXTRA     {rel} (not referenced by checksums)")
    for error in report["errors"]:
        click.echo(f"ERROR     {error}")
    for line in report["roundtrip"]:
        click.echo(f"ROUNDTRIP {line}")
    for line in report["against"]:
        click.echo(f"MISMATCH  {line}")

    if report["ok"]:
        click.echo("OK")
    else:
        sys.exit(1)


@main.command()
@click.argument("path1", type=click.Path(exists=True))
@click.argument("path2", type=click.Path(exists=True))
@click.option("--ignore-cached", is_flag=True, help="Ignore cached values of formula cells.")
def diff(path1, path2, ignore_cached):
    """Compare two xlsx2txt directories or Excel files.

    Exit code is 0 when identical and 1 when differences were found.
    """
    try:
        changes = diff_models(load_model(path1), load_model(path2), ignore_cached=ignore_cached)
    except Exception as exc:
        _fail(_explain(exc))
    for line in changes:
        click.echo(line)
    if changes:
        sys.exit(1)
    click.echo("No differences")


@main.command()
@click.argument("input_path", type=click.Path(exists=True))
@click.option("--no-styles", is_flag=True, help="Do not describe cell formatting.")
@click.option("--no-cached-values", is_flag=True, help="Do not show last calculated formula results.")
def cat(input_path, no_styles, no_cached_values):
    """Print an Excel file or export as plain text, one line per cell.

    Suitable as a Git textconv driver, so that `git diff` shows changes
    inside .xlsx files (see README, "Git integration").
    """
    try:
        text = render_text(load_model(input_path, cached_values=not no_cached_values), styles=not no_styles)
    except Exception as exc:
        _fail(_explain(exc))
    click.echo(text, nl=False)


@main.command()
@click.argument("input_path", type=click.Path(exists=True))
def info(input_path):
    """Show information about file or directory."""
    try:
        lines = _describe(load_model(input_path))
    except Exception as exc:
        _fail(_explain(exc))
    click.echo("\n".join(lines))


def _describe(model: dict) -> list[str]:
    lines = []
    manifest = model["manifest"]
    workbook = model["workbook"]
    source = manifest.get("source", {})
    lines.append(f"Source:   {source.get('name', '?')} ({source.get('type', '?')})")
    lines.append(f"Format:   {manifest['format']} v{manifest.get('formatVersion', '?')} ({manifest.get('generator', '?')})")
    props = workbook.get("properties", {})
    labels = {"title": "Title", "creator": "Author", "lastModifiedBy": "Editor",
              "created": "Created", "modified": "Modified"}
    for key, label in labels.items():
        if props.get(key):
            lines.append(f"{label + ':':<9} {props[key]}")
    lines.append(f"Styles:   {len(model['styles'].get('cellStyles', []))}")
    lines.append(f"Names:    {len(workbook.get('definedNames', []))}")
    vba = "no"
    if model.get("vba"):
        modules = len(model.get("vbaSources") or {})
        vba = f"yes ({modules} module(s) in vba/modules)" if modules else "yes"
    lines.append(f"VBA:      {vba}")
    links = workbook.get("externalLinks", [])
    if links:
        lines.append(f"Links:    {', '.join(describe_link(link) for link in links)}")
    lines.append(f"Sheets:   {len(model['sheets'])}")
    for sheet in model["sheets"]:
        cells = sheet.get("cells", {})
        formulas = sum(1 for c in cells.values() if c.get("t") == "f")
        state = f" [{sheet['state']}]" if sheet.get("state") else ""
        lines.append(
            f"  - {sheet['name']}{state}: range {sheet.get('usedRange')}, "
            f"{len(cells)} cell(s), {formulas} formula(s), "
            f"{len(sheet.get('mergedCells', []))} merged range(s), "
            f"{len(sheet.get('images', []))} image(s), {len(sheet.get('charts', []))} chart(s), "
            f"{len(sheet.get('shapes', []))} shape(s), "
            f"{len(sheet.get('pivotTables', []))} pivot table(s)"
        )
    for chartsheet in workbook.get("chartsheets", []):
        lines.append(f"  - {chartsheet['name']} (chart sheet): {len(chartsheet.get('charts', []))} chart(s), "
                     f"{len(chartsheet.get('shapes', []))} shape(s)")
    for warning in manifest.get("warnings", []):
        lines.append(f"Warning: {warning}")

    return lines

if __name__ == "__main__":
    main()
