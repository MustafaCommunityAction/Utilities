import json

import pytest

from profile_csv import profile_csv as legacy_profile_csv
from scripts.profile_csv import main, profile_csv


def test_csv_compatibility_and_counts(tmp_path):
    path = tmp_path / "synthetic.csv"
    path.write_text("PrivateHeader,Value\n0012,2\n,2.5\n\n", encoding="utf-8")
    report = profile_csv(path)
    assert legacy_profile_csv(path) == report
    assert "PrivateHeader" not in json.dumps(report)
    assert report["row_count"] == 2
    assert report["skipped_blank_records"] == 1
    assert report["columns"][0]["recommended_storage_type"] == "string"
    assert report["columns"][0]["missing_count"] == 1
    assert report["columns"][1]["inferred_type"] == "number"


def test_csv_options_and_safe_errors(tmp_path, capsys):
    path = tmp_path / "synthetic.csv"
    path.write_text("0012;true\n0024;false\n", encoding="utf-8")
    report = profile_csv(path, delimiter=";", has_header=False)
    assert report["row_count"] == 2
    assert report["columns"][1]["inferred_type"] == "boolean"
    path.write_text("header\nSYNTHETIC_SECRET,extra\n", encoding="utf-8")
    with pytest.raises(ValueError):
        profile_csv(path)
    assert main([str(path)]) == 1
    assert "SYNTHETIC_SECRET" not in capsys.readouterr().err
