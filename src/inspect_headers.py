from pathlib import Path
import sys
import pandas as pd


def show_sheet_profile(xlsx_path: Path, sheet: str, header_row: int | None):
    # If header_row is None, let pandas infer (row 0); else use given row index
    read_kwargs = {}
    if header_row is not None:
        read_kwargs["header"] = header_row

    df = pd.read_excel(xlsx_path, sheet_name=sheet, **read_kwargs)
    print(f"\nWorkbook: {xlsx_path.name}")
    print(f"Sheet: {sheet}")
    print(f"Shape: {df.shape[0]} rows x {df.shape[1]} cols")

    print("\nDetected columns:")
    for c in df.columns:
        print(f"  - {c}")

    print("\nFirst 5 rows (non-empty values only):")
    # Show compact view of first rows with non-null cells
    head = df.head(5)
    for idx, row in head.iterrows():
        non_null = {
            k: v for k, v in row.items() if pd.notna(v) and str(v).strip() != ""
        }
        print(f"  Row {idx}: {non_null}")


def main():
    if len(sys.argv) < 3:
        print(
            "Usage: python src/inspect_headers.py <excel_path> <sheet_name> [header_row_index_or_none]"
        )
        print("Examples:")
        print('  python src/inspect_headers.py "data/input/YourBuildsheet.xlsx" "Data"')
        print(
            '  python src/inspect_headers.py "data/input/YourBuildsheet.xlsx" "Phones" 1'
        )
        print("Notes:")
        print("  - header_row_index is 0-based; use 'none' to let pandas infer.")
        sys.exit(1)

    xlsx_path = Path(sys.argv[1]).expanduser().resolve()
    sheet = sys.argv[2]
    header_arg = sys.argv[3] if len(sys.argv) > 3 else "none"
    header_row = None if header_arg.lower() == "none" else int(header_arg)

    if not xlsx_path.exists():
        print(f"Error: file not found: {xlsx_path}")
        sys.exit(2)

    try:
        show_sheet_profile(xlsx_path, sheet, header_row)
    except ValueError as e:
        print(f"Error opening sheet '{sheet}': {e}")
        sys.exit(3)


if __name__ == "__main__":
    main()
