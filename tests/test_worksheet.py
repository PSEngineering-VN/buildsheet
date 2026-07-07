import pandas as pd
import pytest

from buildsheet import worksheet


def test_resolve_sheet_name_exact_case_and_substring():
    names = ["Cover", "Station Review", "Notes"]
    assert worksheet.resolve_sheet_name(names, "Station Review") == "Station Review"
    assert worksheet.resolve_sheet_name(names, "station review") == "Station Review"
    assert worksheet.resolve_sheet_name(["My Station Review v2"], "Station Review") == (
        "My Station Review v2"
    )
    with pytest.raises(ValueError):
        worksheet.resolve_sheet_name(names, "Zoom")


def test_detect_and_clean_floating_header_and_empty_rows():
    # Row 0 is a sparse title; row 1 is the real (densest) header.
    raw = pd.DataFrame(
        [
            ["Discovery Workbook", None, None],
            ["First Name", "Last Name", "DID"],
            ["Ada", "Lovelace", "6305551000"],
            [None, None, None],  # fully empty -> dropped
            ["nan", "n/a", ""],  # marker-only -> dropped
            ["Alan", "Turing", "6305551001"],
        ]
    )
    out = worksheet.detect_and_clean(raw)
    assert list(out.columns) == ["First Name", "Last Name", "DID"]
    assert len(out) == 2
    assert out.iloc[0]["First Name"] == "Ada"
    assert out.iloc[1]["Last Name"] == "Turing"


def test_detect_and_clean_drops_blank_header_columns():
    # Header row (row 0) is the densest; the 4th column has no header and is dropped.
    raw = pd.DataFrame(
        [
            ["First Name", "Last Name", "DID", None],
            ["Ada", "Lovelace", None, None],
        ]
    )
    out = worksheet.detect_and_clean(raw)
    assert list(out.columns) == ["First Name", "Last Name", "DID"]
    assert len(out) == 1


def test_read_station_review_normalizes_and_filters(tmp_path):
    xlsx = tmp_path / "wb.xlsx"
    df = pd.DataFrame(
        [
            ["First Name", "Group/Site Name", "DID"],
            ["Ada", "Site A", "6305551000"],
            ["Grace", "nan", "6305551002"],  # marker site -> filtered out
        ]
    )
    with pd.ExcelWriter(xlsx) as xl:
        df.to_excel(xl, sheet_name="Station Review", header=False, index=False)

    out = worksheet.read_station_review(xlsx, ["First Name", "Group/Site Name", "DID"])
    assert list(out["Group/Site Name"]) == ["Site A"]
