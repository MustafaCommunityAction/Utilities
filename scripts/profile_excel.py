"""Create a local Excel specification without exporting cell values."""

import argparse
from collections import Counter
from datetime import date, datetime, time, timedelta
import json
from pathlib import Path
import sys
import warnings
from zipfile import BadZipFile

from .profile_csv import classify


SUPPORTED_EXTENSIONS = {".xlsx", ".xlsm", ".xltx", ".xltm"}


class _ProfileError(ValueError):
    """Only fixed, source-independent messages may be raised with this type."""


def _column(position, header=None):
    return {
        "position": position,
        "name": header if header is not None else f"column_{position:03d}",
        "missing_count": 0,
        "nonmissing_count": 0,
        "observed_types": Counter(),
        "date_format_counts": Counter(),
        "min_length": None,
        "max_length": None,
        "surrounding_whitespace_count": 0,
        "leading_zero_integer_count": 0,
    }


def _observe(column, cell):
    raw = cell.value if cell is not None else None
    value = raw.strip() if isinstance(raw, str) else raw
    if isinstance(raw, str) and raw != value:
        column["surrounding_whitespace_count"] += 1
    if value is None or value == "":
        column["missing_count"] += 1
        return
    column["nonmissing_count"] += 1
    # Check Excel's cell type before inspecting a formula or error as text.
    if cell.data_type == "f":
        kind = "formula"
    elif cell.data_type == "e":
        kind = "error"
    elif isinstance(raw, bool):
        kind = "boolean"
    elif isinstance(raw, datetime):
        kind = "datetime"
    elif isinstance(raw, date):
        kind = "date"
    elif isinstance(raw, time):
        kind = "time"
    elif isinstance(raw, timedelta):
        kind = "duration"
    elif isinstance(raw, int):
        kind = "integer"
    elif isinstance(raw, float):
        kind = "number"
    elif isinstance(raw, str):
        kind, formats = classify(value)
        column["date_format_counts"].update(formats)
        size = len(raw)
        column["min_length"] = min(column["min_length"], size) if column["min_length"] is not None else size
        column["max_length"] = max(column["max_length"] or 0, size)
        digits = value.lstrip("+-")
        if kind == "integer" and len(digits) > 1 and digits.startswith("0"):
            column["leading_zero_integer_count"] += 1
    else:
        kind = "unknown"
    column["observed_types"][kind] += 1


def _finish(column):
    kinds = set(column["observed_types"])
    if not kinds:
        inferred = "unknown"
    elif kinds <= {"integer", "number"}:
        inferred = "number" if "number" in kinds else "integer"
    else:
        inferred = next(iter(kinds)) if len(kinds) == 1 else "mixed"
    column["inferred_type"] = inferred
    column["recommended_storage_type"] = (
        "string" if column["leading_zero_integer_count"] or inferred in
        {"mixed", "text", "unknown", "formula", "error"} else inferred
    )
    column["nullable_observed"] = column["missing_count"] > 0


def _profile_sheet(sheet, position, *, has_header, include_headers,
                   include_sheet_names, header_row):
    # Ignore potentially stale or inflated worksheet dimension metadata.
    sheet.reset_dimensions()
    columns = []
    rows = blank_rows = 0
    for row_number, cells in enumerate(sheet.iter_rows(min_row=header_row), header_row):
        cells = list(cells)
        while cells and cells[-1].value is None:
            cells.pop()
        if has_header and row_number == header_row:
            for index, cell in enumerate(cells, 1):
                # Even when headers are requested, never emit formula text.
                header = str(cell.value) if include_headers and cell.value is not None and cell.data_type != "f" else None
                columns.append(_column(index, header))
            continue
        if not any(cell.value is not None and
                   (not isinstance(cell.value, str) or cell.value.strip())
                   for cell in cells):
            blank_rows += 1
            continue
        # Later rows may extend beyond the header. Earlier records are missing
        # in those columns; keep counters consistent without retaining rows.
        while len(columns) < len(cells):
            column = _column(len(columns) + 1)
            column["missing_count"] = rows
            columns.append(column)
        rows += 1
        for index, column in enumerate(columns):
            _observe(column, cells[index] if index < len(cells) else None)
    for column in columns:
        _finish(column)
    return {
        "position": position,
        "name": sheet.title if include_sheet_names else f"sheet_{position:03d}",
        "row_count": rows,
        "column_count": len(columns),
        "skipped_blank_rows": blank_rows,
        "columns": columns,
    }


def profile_excel(source, *, has_header=True, include_headers=False,
                  include_sheet_names=False, sheet_positions=None, header_row=1):
    """Stream worksheets into aggregates. Never evaluate formulas or macros.

    Sheet positions are one-based worksheet indices. Chart sheets are excluded.
    Only explicitly requested headers and sheet names can contain source text.
    """
    from openpyxl import load_workbook

    source = Path(source)
    if source.suffix.lower() not in SUPPORTED_EXTENSIONS:
        raise _ProfileError("Unsupported workbook format. Use .xlsx, .xlsm, .xltx, or .xltm.")
    if header_row < 1:
        raise _ProfileError("Header row must be positive.")
    if not has_header and include_headers:
        raise _ProfileError("Header options conflict. Do not combine --no-header and --include-headers.")
    workbook = load_workbook(source, read_only=True, data_only=False, keep_links=False)
    try:
        positions = list(sheet_positions) if sheet_positions is not None else list(range(1, len(workbook.worksheets) + 1))
        if not positions or any(position < 1 or position > len(workbook.worksheets) for position in positions):
            raise _ProfileError("Invalid worksheet position. Select existing worksheets by one-based position.")
        sheets = [
            _profile_sheet(workbook.worksheets[position - 1], position,
                           has_header=has_header, include_headers=include_headers,
                           include_sheet_names=include_sheet_names, header_row=header_row)
            for position in dict.fromkeys(positions)
        ]
    finally:
        workbook.close()
    return {
        "specification_version": 1,
        "privacy": {
            "headers_included": has_header and include_headers,
            "sheet_names_included": include_sheet_names,
            "cell_values_included": False,
            "review_before_sharing": "Aggregates can still be sensitive. Review locally before sharing.",
        },
        "excel": {
            "has_header": has_header,
            "header_row": header_row,
            "formula_mode": "count expressions; never evaluate or export them",
            "missing_rule": "empty or whitespace-only; NA and NULL are literal text",
        },
        "sheet_count": len(sheets),
        "inference_notes": [
            "Full-sheet observations; not guaranteed constraints or business meanings.",
            "All worksheets, including hidden ones, are included unless positions are selected.",
            "Blank data rows are skipped; merged non-anchor cells are missing.",
            "Text types use stripped values; lengths count original text characters only.",
            "Formula and error cells have separate types; cached formula results are not used.",
            "Native Excel dates use decoded types; date format counts describe text dates only.",
            "Display formats are not analyzed; numeric display padding does not preserve leading zeros.",
            "Date formats may overlap; ambiguous day/month order needs human confirmation.",
            "No uniqueness, keys, relationships, categories, or requiredness inferred.",
        ],
        "sheets": sheets,
    }


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("--output", type=Path, help="New JSON file; existing files are never overwritten")
    parser.add_argument("--sheet", type=int, action="append", dest="sheet_positions", help="One-based worksheet position; repeat to select several")
    parser.add_argument("--header-row", type=int, default=1, help="First row to read (default: 1)")
    parser.add_argument("--no-header", action="store_true")
    parser.add_argument("--include-headers", action="store_true", help="Include original headers after reviewing them for PII")
    parser.add_argument("--include-sheet-names", action="store_true", help="Include worksheet names after reviewing them for PII")
    args = parser.parse_args(argv)
    try:
        if not args.input.is_file():
            raise _ProfileError("Input file was not found or is not a regular file. Check the input path.")
        if args.output and args.input.resolve() == args.output.resolve():
            raise _ProfileError("Input and output must differ.")
        if args.output and args.output.exists():
            raise _ProfileError("Output already exists. Choose a new output filename.")
        if args.output and not args.output.parent.is_dir():
            raise _ProfileError("Output directory does not exist. Create it first or choose an existing directory.")
        # Workbook warnings may also include source-controlled text.
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            spec = profile_excel(args.input, has_header=not args.no_header,
                                 include_headers=args.include_headers,
                                 include_sheet_names=args.include_sheet_names,
                                 sheet_positions=args.sheet_positions, header_row=args.header_row)
        result = json.dumps(spec, indent=2, ensure_ascii=True) + "\n"
        if args.output:
            with args.output.open("x", encoding="utf-8", newline="\n") as stream:
                stream.write(result)
        else:
            sys.stdout.write(result)
    except _ProfileError as error:
        print(f"Excel profiling failed. {error}", file=sys.stderr)
        return 1
    except ModuleNotFoundError:
        print("Excel profiling failed. A required dependency is missing. Run python -m pip install -r requirements.txt in this environment.", file=sys.stderr)
        return 1
    except PermissionError:
        print("Excel profiling failed. Access was denied. Check local file permissions and whether another application has locked the input or output.", file=sys.stderr)
        return 1
    except BadZipFile:
        print("Excel profiling failed. Input is not a readable Excel ZIP archive. It may be encrypted, damaged, or a different format with an Excel extension.", file=sys.stderr)
        return 1
    except Exception:
        # Parser/library errors can contain paths, XML, formulas, or cell text.
        print("Excel profiling failed. Check dependencies, workbook format, paths, output existence, and sheet/header options locally. No source details are printed.", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
