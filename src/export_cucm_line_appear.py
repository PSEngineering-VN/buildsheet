"""Produce CUCM Line Appearance import files from Station Review data."""

from __future__ import annotations
from pathlib import Path
import re
import sys
import pandas as pd

# ---------- Config ----------
ROUTE_PARTITION_DEFAULT = "DN-PT"  # PARTITION column value
XLSX_DEFAULT = "data/input/Verinext - Discovery Workbook.xlsx"
SHEET_NAME = "Station Review"
OUTPUT_DIR = Path("data/output/cisco_call_manager")


EMPTY_MARKERS = {"", "nan", "none", "null", "na", "n/a"}


def normalize_cell(value: object) -> str:
    """Normalise a cell to a trimmed string while treating markers as empty."""
    if pd.isna(value):
        return ""
    text = str(value).strip()
    return "" if text.lower() in EMPTY_MARKERS else text


def clean_str_series(series: pd.Series) -> pd.Series:
    """Apply :func:`normalize_cell` to each entry within ``series``."""
    if series.empty:
        return series
    return series.map(normalize_cell)


def drop_effectively_empty_rows(df: pd.DataFrame) -> pd.DataFrame:
    """Drop rows that are empty once normalised."""
    if df.empty:
        return df
    normalized = df.applymap(normalize_cell)
    empty_mask = normalized.apply(lambda row: (row == "").all(), axis=1)
    return df.loc[~empty_mask].reset_index(drop=True)


# ---------- Helpers ----------
def normalize_header_cell(x: str) -> str:
    """Collapse whitespace and strip header strings."""
    if pd.isna(x):
        return ""
    s = str(x).replace("\n", " ").replace("\r", " ").strip()
    return " ".join(s.split())


def load_station_review(xlsx_path: Path) -> pd.DataFrame:
    """Load and clean the Station Review worksheet for line appearance exports."""
    raw = pd.read_excel(xlsx_path, sheet_name=SHEET_NAME, header=None)
    # pick header row as the one with most non-nulls in first 10 rows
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
    df = drop_effectively_empty_rows(df)

    # normalize string columns we reference
    for col in [
        "First Name",
        "Last Name",
        "AD Username",
        "Group/Site Name",
        "Phone Model",
        "Phone MAC Address",
        "DID",
    ]:
        if col in df.columns:
            df[col] = clean_str_series(df[col])
    if "Group/Site Name" in df.columns:
        df = df[df["Group/Site Name"] != ""].reset_index(drop=True)
    return df


def only_letters(s: str) -> str:
    """Return letters from ``s``."""
    return re.sub(r"[^A-Za-z]", "", s or "")


def first_n_letters(s: str, n: int) -> str:
    """Return the first ``n`` letters from ``s``."""
    return only_letters(s)[:n]


def digits_only(s: str) -> str:
    """Return the digits present within ``s``."""
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ""
    return re.sub(r"\D", "", str(s))


def device_name_for_row(phone_model: str, first: str, last: str, mac_input: str) -> str:
    """Compute the CUCM device name associated with a user."""
    model = (phone_model or "").strip().lower()
    if model == "softphone":
        name = ("CSF" + first_n_letters(first, 3) + only_letters(last)).upper()
        return name[:15]
    mac_hex = re.sub(r"[^A-Fa-f0-9]", "", mac_input or "").upper()[:12]
    return "SEP" + mac_hex


def build_row(rec: dict) -> dict:
    """Construct a CUCM line appearance row from a Station Review record."""
    first = str(rec.get("First Name", "")).strip()
    last = str(rec.get("Last Name", "")).strip()
    ad_user = str(rec.get("AD Username", "")).strip()
    phone_model = str(rec.get("Phone Model", "")).strip()
    mac_input = str(rec.get("Phone MAC Address", "")).strip()
    did = digits_only(rec.get("DID", ""))

    return {
        "USER ID": ad_user,
        "DEVICE": device_name_for_row(phone_model, first, last, mac_input),
        "DIRECTORY NUMBER": did,
        "PARTITION": ROUTE_PARTITION_DEFAULT,
    }


def export_line_appear(xlsx_path: Path):
    """Export per-site line appearance CSVs."""
    df = load_station_review(xlsx_path)
    if df.empty:
        print("No rows found in Station Review. Nothing to export.")
        return

    if "AD Username" in df.columns:
        df = df[df["AD Username"] != ""]
    if "DID" in df.columns:
        df = df[df["DID"] != ""]
    if {"Phone Model", "Phone MAC Address"}.issubset(df.columns):
        df = df[(df["Phone Model"] != "") | (df["Phone MAC Address"] != "")]
    df = df.reset_index(drop=True)
    if df.empty:
        print("No rows with required line appearance data. Nothing to export.")
        return

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    # One CSV per Site Name
    for site_name, group in df.groupby(df["Group/Site Name"]):
        out_rows = [build_row(rec) for rec in group.to_dict(orient="records")]
        out_df = pd.DataFrame(out_rows)
        cols = ["USER ID", "DEVICE", "DIRECTORY NUMBER", "PARTITION"]
        out_df = out_df.reindex(columns=cols)
        if out_df.empty:
            continue

        site_abbrev = ""
        if "Site Abbrev." in group.columns:
            abbrevs = clean_str_series(group["Site Abbrev."])
            non_empty = abbrevs[abbrevs != ""]
            if not non_empty.empty:
                site_abbrev = non_empty.iloc[0]

        site_token_source = site_abbrev or site_name
        site_token = re.sub(r"[\\/:*?\"<>|]", "_", site_token_source)
        site_token = re.sub(r"\s+", "", site_token)
        if not site_token:
            site_token = "UnknownSite"

        out_path = OUTPUT_DIR / f"{site_token}-LineAppearImport.csv"
        out_df.to_csv(out_path, index=False)
        print(f"Wrote {len(out_df)} rows -> {out_path}")


def main():
    """Allow direct execution of the line appearance exporter."""
    xlsx_path = (
        Path(sys.argv[1]).expanduser().resolve()
        if len(sys.argv) > 1
        else Path(XLSX_DEFAULT)
    )
    if not xlsx_path.exists():
        print(f"Error: file not found: {xlsx_path}")
        sys.exit(2)
    export_line_appear(xlsx_path)


if __name__ == "__main__":
    main()
