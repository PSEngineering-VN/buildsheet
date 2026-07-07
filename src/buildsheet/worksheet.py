"""Reading and cleaning semi-structured vendor worksheets.

Discovery workbooks are hand-maintained spreadsheets: the real header row may
float below title/notes rows, merged cells leave ``Unnamed`` columns, and blank
or marker-only rows are common. This module concentrates the knowledge of how to
turn such a sheet into a tidy :class:`~pandas.DataFrame` so every exporter reads
its source the same way.

Cells are returned with their *original* values; only the empty-row detection
consults the normalised form. Callers normalise the specific columns they read
(see :func:`read_station_review`).
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd

from .text import clean_str_series, normalize_cell

STATION_REVIEW_SHEET = "Station Review"


def normalize_header_cell(x: object) -> str:
    """Collapse whitespace and strip a header cell down to a single line."""
    if pd.isna(x):
        return ""
    s = str(x).replace("\n", " ").replace("\r", " ").strip()
    return " ".join(s.split())


def detect_and_clean(raw: pd.DataFrame) -> pd.DataFrame:
    """Detect the header row in ``raw`` and return a cleaned frame.

    The header is taken to be the row with the most non-null cells within the
    first ten rows. ``Unnamed``/blank columns and rows that are empty once
    normalised (markers treated as blanks) are dropped. Cell values are left
    untouched.
    """
    header_row_idx, best = None, -1
    for i in range(min(10, len(raw))):
        c = raw.iloc[i].notna().sum()
        if c > best:
            best, header_row_idx = c, i
    headers = raw.iloc[header_row_idx].apply(normalize_header_cell).tolist()
    df = raw.iloc[header_row_idx + 1 :].reset_index(drop=True)
    df.columns = headers
    keep_cols = [c for c in df.columns if c and not c.startswith("Unnamed")]
    df = df.loc[:, keep_cols].dropna(how="all").reset_index(drop=True)
    if not df.empty:
        normalized = df.apply(lambda col: col.map(normalize_cell))
        empty_mask = normalized.apply(lambda row: (row == "").all(), axis=1)
        df = df.loc[~empty_mask].reset_index(drop=True)
    return df


def resolve_sheet_name(names: list[str], desired: str) -> str:
    """Resolve ``desired`` against ``names`` using case- and substring-matching."""
    if desired in names:
        return desired
    desired_lower = desired.lower()
    for name in names:
        if name.lower() == desired_lower:
            return name
    for name in names:
        if desired_lower in name.lower():
            return name
    raise ValueError(
        f"Worksheet named '{desired}' not found. Available sheets: {names}"
    )


def read_sheet(xlsx_path: Path, sheet_name: str) -> pd.DataFrame:
    """Read ``sheet_name`` from ``xlsx_path`` with header detection and cleaning."""
    raw = pd.read_excel(xlsx_path, sheet_name=sheet_name, header=None)
    return detect_and_clean(raw)


def read_station_review(xlsx_path: Path, normalize_cols: list[str]) -> pd.DataFrame:
    """Read the Station Review sheet for a CUCM exporter.

    ``normalize_cols`` are the columns the caller will read; each present column
    is normalised (markers -> blank). Rows without a Group/Site Name are dropped.
    """
    df = read_sheet(xlsx_path, STATION_REVIEW_SHEET)
    for col in normalize_cols:
        if col in df.columns:
            df[col] = clean_str_series(df[col])
    if "Group/Site Name" in df.columns:
        df = df[df["Group/Site Name"] != ""].reset_index(drop=True)
    return df
