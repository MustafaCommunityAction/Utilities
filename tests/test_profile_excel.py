"""All workbook fixtures are generated from synthetic data in pytest's temp dir."""

from datetime import datetime, time, timedelta
import json
import warnings
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook
import pytest

from scripts.profile_excel import main, profile_excel


def save(workbook, tmp_path, name="synthetic.xlsx"):
    path = tmp_path / name
    workbook.save(path)
    workbook.close()
    return path


def test_types_counts_and_default_privacy(tmp_path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "SYNTHETIC_PRIVATE_SHEET"
    sheet.append(["SYNTHETIC_HEADER"] * 10)
    sheet.append([" 0012 ", 2, True, datetime(2024, 1, 2, 12, 30),
                  time(12, 30), timedelta(hours=27), '=LEN("SYNTHETIC_FORMULA")',
                  "#DIV/0!", "SYNTHETIC_CELL", "01/02/2024"])
    sheet.append([None, 2.5, False, None, None, None, None, None, " NULL ", None])
    sheet.append(["   "])  # An entirely blank data row is excluded.
    workbook.create_sheet("SYNTHETIC_HIDDEN").sheet_state = "hidden"
    report = profile_excel(save(workbook, tmp_path))
    encoded = json.dumps(report)
    assert "SYNTHETIC_" not in encoded
    assert "#DIV/0!" not in encoded
    assert report["privacy"]["cell_values_included"] is False
    assert report["sheet_count"] == 2
    first, empty = report["sheets"]
    assert first["row_count"] == 2
    assert first["skipped_blank_rows"] == 1
    assert empty["row_count"] == empty["column_count"] == 0
    columns = first["columns"]
    assert [column["inferred_type"] for column in columns] == [
        "integer", "number", "boolean", "datetime", "time", "duration",
        "formula", "error", "text", "date",
    ]
    assert columns[0]["recommended_storage_type"] == "string"
    assert columns[0]["min_length"] == columns[0]["max_length"] == 6
    assert columns[0]["surrounding_whitespace_count"] == 1
    assert columns[1]["min_length"] is None
    assert columns[9]["date_format_counts"] == {"%m/%d/%Y": 1, "%d/%m/%Y": 1}
    for column in columns:
        assert column["missing_count"] + column["nonmissing_count"] == first["row_count"]
        assert sum(column["observed_types"].values()) == column["nonmissing_count"]


def test_sheet_selection_headers_and_start_row(tmp_path):
    workbook = Workbook()
    workbook.create_sheet("Selected")
    sheet = workbook.worksheets[1]
    sheet.append(["title"])
    sheet.append(["Identifier", '=LEN("DO_NOT_EMIT")'])
    sheet.append(["0042", 7])
    path = save(workbook, tmp_path)
    report = profile_excel(path, sheet_positions=[2, 2], header_row=2,
                           include_headers=True, include_sheet_names=True)
    assert report["sheet_count"] == 1
    selected = report["sheets"][0]
    assert selected["name"] == "Selected"
    assert selected["position"] == 2
    assert selected["row_count"] == 1
    assert [c["name"] for c in selected["columns"]] == ["Identifier", "column_002"]
    assert "DO_NOT_EMIT" not in json.dumps(report)
    no_header = profile_excel(path, sheet_positions=[2], header_row=3, has_header=False)
    assert no_header["sheets"][0]["row_count"] == 1
    assert no_header["sheets"][0]["columns"][0]["leading_zero_integer_count"] == 1


def test_ragged_rows_merged_cells_and_stale_dimensions(tmp_path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Header"])
    sheet.append([1])
    sheet.append([2, 3, 4])
    sheet.append([5, "merged"])
    sheet.merge_cells("B4:C4")
    path = save(workbook, tmp_path)
    # Simulate a producer that incorrectly claims only A1 is used.
    with ZipFile(path) as archive:
        entries = {name: archive.read(name) for name in archive.namelist()}
    entries["xl/worksheets/sheet1.xml"] = entries["xl/worksheets/sheet1.xml"].replace(
        b'<dimension ref="A1:C4"', b'<dimension ref="A1:A1"')
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        for name, content in entries.items():
            archive.writestr(name, content)
    result = profile_excel(path)["sheets"][0]
    assert result["column_count"] == 3
    assert result["row_count"] == 3
    assert [column["missing_count"] for column in result["columns"]] == [0, 1, 2]
    assert result["columns"][1]["inferred_type"] == "mixed"


@pytest.mark.parametrize("options", [
    {"header_row": 0}, {"sheet_positions": [0]}, {"sheet_positions": [2]},
    {"sheet_positions": []}, {"has_header": False, "include_headers": True},
])
def test_invalid_options(tmp_path, options):
    path = save(Workbook(), tmp_path)
    with pytest.raises(ValueError):
        profile_excel(path, **options)


def test_cli_output_and_no_overwrite(tmp_path, capsys):
    workbook = Workbook()
    workbook.active.append(["header"])
    workbook.active.append(["SYNTHETIC_SECRET"])
    path = save(workbook, tmp_path)
    output = tmp_path / "report.json"
    assert main([str(path), "--output", str(output)]) == 0
    original = output.read_text(encoding="utf-8")
    assert "SYNTHETIC_SECRET" not in original
    assert json.loads(original)["sheets"][0]["row_count"] == 1
    assert main([str(path), "--output", str(output)]) == 1
    assert output.read_text(encoding="utf-8") == original
    assert main([str(path), "--output", str(path)]) == 1
    assert main([str(path)]) == 0
    captured = capsys.readouterr()
    assert json.loads(captured.out)["sheet_count"] == 1
    assert str(path) not in captured.err


@pytest.mark.parametrize("suffix", [".xlsx", ".xls", ".xlsb"])
def test_cli_failure_does_not_expose_source(tmp_path, capsys, suffix):
    path = tmp_path / ("SYNTHETIC_PRIVATE_PATH" + suffix)
    path.write_text("SYNTHETIC_PRIVATE_CONTENT", encoding="utf-8")
    assert main([str(path)]) == 1
    captured = capsys.readouterr()
    assert captured.out == ""
    assert "SYNTHETIC_PRIVATE" not in captured.err
    assert "Traceback" not in captured.err


@pytest.mark.parametrize("suffix", [".xlsx", ".xlsm", ".xltx", ".xltm"])
def test_supported_formats(tmp_path, suffix):
    workbook = Workbook()
    workbook.template = suffix in {".xltx", ".xltm"}
    workbook.active.append(["Header"])
    workbook.active.append([42])
    path = save(workbook, tmp_path, "synthetic" + suffix)
    assert profile_excel(path)["sheets"][0]["row_count"] == 1


def test_cli_suppresses_source_bearing_library_warnings(tmp_path, capsys, monkeypatch):
    def warn(*args, **kwargs):
        warnings.warn("SYNTHETIC_PRIVATE_WARNING", UserWarning)
        return {"sheet_count": 0}

    monkeypatch.setattr("scripts.profile_excel.profile_excel", warn)
    path = save(Workbook(), tmp_path)
    assert main([str(path)]) == 0
    captured = capsys.readouterr()
    assert "SYNTHETIC_PRIVATE" not in captured.err
    assert json.loads(captured.out) == {"sheet_count": 0}


def test_cli_identifies_missing_input_and_output_directory(tmp_path, capsys):
    assert main([str(tmp_path / "SYNTHETIC_PRIVATE_MISSING.xlsx")]) == 1
    error = capsys.readouterr().err
    assert "Input file was not found" in error
    assert "SYNTHETIC_PRIVATE" not in error
    path = save(Workbook(), tmp_path)
    output = tmp_path / "SYNTHETIC_PRIVATE_DIRECTORY" / "report.json"
    assert main([str(path), "--output", str(output)]) == 1
    error = capsys.readouterr().err
    assert "Output directory does not exist" in error
    assert "SYNTHETIC_PRIVATE" not in error
    assert not output.parent.exists()
