from __future__ import annotations
from pathlib import Path
import sys
import pandas as pd

XLSX_DEFAULT = "data/input/Verinext - Discovery Workbook.xlsx"
SHEET_NAME = "Station Review"


def _normalize_header_cell(x: str) -> str:
    if pd.isna(x):
        return ""
    # Collapse whitespace/newlines, strip, and normalize known OCR-ish variants
    s = str(x).replace("\n", " ").replace("\r", " ").strip()
    s = " ".join(s.split())  # collapse multiple spaces
    # Optional: quick fixes
    s = s.replace("Phone Model", "Phone Model")  # no-op placeholder to show pattern
    return s


def load_station_review(xlsx_path: Path) -> pd.DataFrame:
    # Read raw (let pandas infer)
    xl = pd.ExcelFile(xlsx_path)
    if SHEET_NAME not in xl.sheet_names:
        raise ValueError(f"Sheet '{SHEET_NAME}' not found in {xlsx_path.name}")

    raw = pd.read_excel(xlsx_path, sheet_name=SHEET_NAME, header=None)
    # Find the first row that looks like headers (has many non-empty cells)
    header_row_idx = None
    best_non_null = -1
    for idx in range(min(10, len(raw))):  # scan first 10 rows for safety
        non_null = raw.iloc[idx].notna().sum()
        if non_null > best_non_null:
            best_non_null = non_null
            header_row_idx = idx

    if header_row_idx is None:
        raise ValueError("Could not identify a header row.")

    headers = raw.iloc[header_row_idx].apply(_normalize_header_cell).tolist()
    # Slice data after header row
    data = raw.iloc[header_row_idx + 1 :].reset_index(drop=True)
    data.columns = headers

    # Drop any fully empty columns that can result from merged cells
    data = data.loc[:, [c for c in data.columns if c and not c.startswith("Unnamed")]]
    # Also drop fully empty rows
    data = data.dropna(how="all").reset_index(drop=True)

    return data


def main():
    xlsx_path = (
        Path(sys.argv[1]).expanduser().resolve()
        if len(sys.argv) > 1
        else Path(XLSX_DEFAULT)
    )
    if not xlsx_path.exists():
        print(f"Error: file not found: {xlsx_path}")
        sys.exit(2)

    df = load_station_review(xlsx_path)

    print(f"Loaded {len(df)} row(s) from '{SHEET_NAME}'.")
    print("\nColumns:")
    for c in df.columns:
        print(f"  - {c}")

    # Show first few non-empty rows compactly
    print("\nFirst 5 rows (non-empty cells only):")
    head = df.head(5)
    for idx, row in head.iterrows():
        non_null = {
            k: v for k, v in row.items() if pd.notna(v) and str(v).strip() != ""
        }
        print(f"  Row {idx}: {non_null}")


if __name__ == "__main__":
    main()
