import pandas as pd
import pytest

from buildsheet.csvwriter import (
    sanitize_token,
    site_token,
    site_abbrev_from_group,
    write_csv,
    ImportFile,
    write_import_files,
)


def test_sanitize_token_replaces_unsafe_and_strips_space():
    assert sanitize_token("A B/C") == "AB_C"
    assert sanitize_token("  ") == ""
    assert sanitize_token(None) == ""


def test_site_token_prefers_abbrev_then_name_then_unknown():
    assert site_token("Albuquerque", "ABQ") == "ABQ"
    assert site_token("Albuquerque", "") == "Albuquerque"
    assert site_token("", "") == "UnknownSite"
    # whitespace-only abbrev sanitises to empty -> falls back to name
    assert site_token("Albuquerque", "   ") == "Albuquerque"
    # unsafe chars are replaced (not emptied), so no fallback
    assert site_token("Albuquerque", "A/B") == "A_B"


def test_site_abbrev_from_group_first_non_empty():
    g = pd.DataFrame({"Site Abbrev.": ["", "nan", "PHX", "ABQ"]})
    assert site_abbrev_from_group(g) == "PHX"
    assert site_abbrev_from_group(pd.DataFrame({"x": [1]})) == ""


def test_write_csv_reindexes_and_returns_rowcount(tmp_path):
    df = pd.DataFrame([{"b": 2, "a": 1}, {"b": 4, "a": 3}])
    path = tmp_path / "out.csv"
    n = write_csv(df, path, ["a", "b"])
    assert n == 2
    assert path.read_text().splitlines()[0] == "a,b"


def test_write_import_files_creates_dir_and_files(tmp_path):
    files = [
        ImportFile("x-UserImport.csv", ["a"], pd.DataFrame({"a": [1]})),
        ImportFile("y-UserImport.csv", ["a"], pd.DataFrame({"a": [2, 3]})),
    ]
    out = tmp_path / "nested" / "out"
    write_import_files(files, out)
    assert (out / "x-UserImport.csv").exists()
    assert (out / "y-UserImport.csv").exists()
