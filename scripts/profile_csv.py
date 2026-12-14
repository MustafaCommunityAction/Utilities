"""Create a local CSV specification without exporting cell values.

python -m scripts.profile_csv "C:\local\source.csv" --output "C:\local\csv_spec.json" --include-headers
"""

import argparse
from collections import Counter
import csv
from datetime import datetime
import json
from pathlib import Path
import re
import sys


INTEGER = re.compile(r"[+-]?[0-9]+\Z")
NUMBER = re.compile(r"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?\Z")
DATE_FORMATS = ((r"[0-9]{4}-[0-9]{2}-[0-9]{2}", "%Y-%m-%d"),
                (r"[0-9]{2}/[0-9]{2}/[0-9]{4}", "%m/%d/%Y"),
                (r"[0-9]{2}/[0-9]{2}/[0-9]{4}", "%d/%m/%Y"))


def classify(value):
    """Return only fixed labels; never return input text."""
    if value.casefold() in {"true", "false"}:
        return "boolean", []
    if INTEGER.fullmatch(value):
        return "integer", []
    if NUMBER.fullmatch(value):
        return "number", []
    formats = []
    for pattern, fmt in DATE_FORMATS:
        if re.fullmatch(pattern, value):
            try:
                datetime.strptime(value, fmt)
                formats.append(fmt)
            except ValueError:
                pass
    return ("date", formats) if formats else ("text", [])


def profile_csv(source, *, encoding="utf-8-sig", delimiter=",",
                has_header=True, include_headers=False):
    """Stream the entire CSV; retain aggregate counters, not rows or values.

    Empty/whitespace-only cells are missing. Other tokens (including NA/NULL)
    are ordinary strings. Types describe observations, not business rules.
    """
    if len(delimiter) != 1 or delimiter in "\r\n\0":
        raise ValueError("Delimiter must be one non-newline character.")
    columns = []
    rows = 0
    blank_records = 0
    with Path(source).open("r", encoding=encoding, newline="") as stream:
        reader = csv.reader(stream, delimiter=delimiter, strict=True)
        first = next(reader, None)
        if not first:
            raise ValueError("CSV is empty or starts with a blank record.")
        for index, header in enumerate(first, 1):
            column = {
                "position": index, "name": f"column_{index:03d}",
                "missing_count": 0, "nonmissing_count": 0,
                "observed_types": Counter(), "date_format_counts": Counter(),
                "min_length": None, "max_length": None,
                "surrounding_whitespace_count": 0,
                "leading_zero_integer_count": 0,
            }
            if has_header and include_headers:
                column["name"] = header
            columns.append(column)

        def consume(row):
            nonlocal rows, blank_records
            if not row:
                blank_records += 1
                return
            if len(row) != len(columns):
                raise ValueError("CSV record width differs from the first record.")
            rows += 1
            for column, raw in zip(columns, row):
                value = raw.strip()
                if raw != value:
                    column["surrounding_whitespace_count"] += 1
                if not value:
                    column["missing_count"] += 1
                    continue
                column["nonmissing_count"] += 1
                size = len(raw)
                column["min_length"] = min(column["min_length"], size) if column["min_length"] is not None else size
                column["max_length"] = max(column["max_length"] or 0, size)
                kind, formats = classify(value)
                column["observed_types"][kind] += 1
                column["date_format_counts"].update(formats)
                digits = value.lstrip("+-")
                if kind == "integer" and len(digits) > 1 and digits.startswith("0"):
                    column["leading_zero_integer_count"] += 1

        if not has_header:
            consume(first)
        for row in reader:
            consume(row)

    for column in columns:
        kinds = set(column["observed_types"])
        if not kinds:
            inferred = "unknown"
        elif kinds <= {"integer", "number"}:
            inferred = "number" if "number" in kinds else "integer"
        elif len(kinds) == 1:
            inferred = next(iter(kinds))
        else:
            inferred = "mixed"
        column["inferred_type"] = inferred
        column["recommended_storage_type"] = "string" if column["leading_zero_integer_count"] or inferred in {"mixed", "text", "unknown"} else inferred
        column["nullable_observed"] = column["missing_count"] > 0
    return {
        "specification_version": 1,
        "privacy": {
            "headers_included": has_header and include_headers,
            "cell_values_included": False,
            "review_before_sharing": "Aggregates can still be sensitive. Review locally before sharing.",
        },
        "csv": {"encoding": encoding, "delimiter": delimiter,
                "quotechar": '"', "doublequote": True, "has_header": has_header,
                "missing_rule": "empty or whitespace-only; NA and NULL are literal text"},
        "row_count": rows, "column_count": len(columns),
        "skipped_blank_records": blank_records,
        "inference_notes": [
            "Full-file observations; not guaranteed constraints or business meanings.",
            "Lengths count original characters in nonmissing cells; types use stripped text.",
            "Date formats may overlap; ambiguous day/month order needs human confirmation.",
            "No uniqueness, keys, relationships, categories, or requiredness inferred.",
        ],
        "columns": columns,
    }


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("--output", type=Path, help="New JSON file; existing files are never overwritten")
    parser.add_argument("--encoding", default="utf-8-sig")
    parser.add_argument("--delimiter", default=",")
    parser.add_argument("--no-header", action="store_true")
    parser.add_argument("--include-headers", action="store_true", help="Include original headers only after reviewing them for PII")
    args = parser.parse_args(argv)
    try:
        if args.no_header and args.include_headers:
            raise ValueError("Header options conflict.")
        if args.output and args.input.resolve() == args.output.resolve():
            raise ValueError("Input and output must differ.")
        if args.output and args.output.exists():
            raise ValueError("Output already exists.")
        spec = profile_csv(args.input, encoding=args.encoding, delimiter=args.delimiter,
                           has_header=not args.no_header, include_headers=args.include_headers)
        result = json.dumps(spec, indent=2, ensure_ascii=True) + "\n"
        if args.output:
            with args.output.open("x", encoding="utf-8", newline="\n") as stream:
                stream.write(result)
        else:
            sys.stdout.write(result)
    except (OSError, UnicodeError, csv.Error, ValueError, LookupError):
        # Exception messages can contain source paths or fragments of cell values.
        print("CSV profiling failed. Check paths, output existence, encoding, delimiter, and record structure locally. No source details are printed.", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
