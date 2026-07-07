"""Generate Cisco CUCM user import CSVs from the Station Review worksheet."""

from __future__ import annotations
from pathlib import Path
import re
import sys
import pandas as pd

# ---------- Config (customer-tunable) ----------
ROUTE_PARTITION_DEFAULT = "DN-PT"  # used in "PRIMARY EXTENSION"
XLSX_DEFAULT = "data/input/Verinext - Discovery Workbook.xlsx"
SHEET_NAME = "Station Review"
OUTPUT_DIR = Path("data/output/cisco_call_manager")


EMPTY_MARKERS = {"", "nan", "none", "null", "na", "n/a"}


def normalize_cell(value: object) -> str:
    """Normalise a cell to a trimmed string, treating markers as empty."""
    if pd.isna(value):
        return ""
    text = str(value).strip()
    return "" if text.lower() in EMPTY_MARKERS else text


def clean_str_series(series: pd.Series) -> pd.Series:
    """Apply :func:`normalize_cell` to a pandas ``Series``."""
    if series.empty:
        return series
    return series.map(normalize_cell)


def drop_effectively_empty_rows(df: pd.DataFrame) -> pd.DataFrame:
    """Drop rows that become empty after normalisation."""
    if df.empty:
        return df
    normalized = df.applymap(normalize_cell)
    empty_mask = normalized.apply(lambda row: (row == "").all(), axis=1)
    return df.loc[~empty_mask].reset_index(drop=True)


# ---------- Helpers ----------
def normalize_header_cell(x: str) -> str:
    """Collapse whitespace and strip header text."""
    if pd.isna(x):
        return ""
    s = str(x).replace("\n", " ").replace("\r", " ").strip()
    return " ".join(s.split())


def load_station_review(xlsx_path: Path) -> pd.DataFrame:
    """Load and clean the Station Review worksheet for CUCM user exports."""
    raw = pd.read_excel(xlsx_path, sheet_name=SHEET_NAME, header=None)
    # choose header row as the one with most non-nulls in first 10 rows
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

    # normalize string columns we rely on
    for col in [
        "First Name",
        "Last Name",
        "AD Username",
        "Group/Site Name",
        "Site Abbrev.",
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
    """Return ``s`` stripped to alphabetic characters."""
    return re.sub(r"[^A-Za-z]", "", s or "")


def first_n_letters(s: str, n: int) -> str:
    """Return the first ``n`` letters from ``s``."""
    return only_letters(s)[:n]


def device_name_for_row(phone_model: str, first: str, last: str, mac_input: str) -> str:
    """Derive the CUCM device name that will be linked to the user."""
    model = (phone_model or "").strip().lower()
    if model == "softphone":
        # CSF + first3(first) + last ; max 15 chars; letters only in name parts
        name = ("CSF" + first_n_letters(first, 3) + only_letters(last)).upper()
        return name[:15]
    # Non-softphone: SEP + 12-hex MAC (delims stripped)
    mac_hex = re.sub(r"[^A-Fa-f0-9]", "", mac_input or "").upper()
    mac_hex = mac_hex[:12]  # ensure at most 12 hex chars
    return "SEP" + mac_hex  # SEP + 12 = 15 chars when full MAC provided


def primary_extension(did: str, route_partition: str) -> str:
    """Render the user's primary extension string for CUCM import."""
    did_digits = re.sub(r"\D", "", did or "")
    if not route_partition:
        route_partition = ROUTE_PARTITION_DEFAULT
    return f"{did_digits} in {route_partition}" if did_digits else ""


def build_user_row(rec: dict) -> dict:
    """Construct a CUCM user import row from a Station Review record."""
    first = str(rec.get("First Name", "")).strip()
    last = str(rec.get("Last Name", "")).strip()
    ad_user = str(rec.get("AD Username", "")).strip()
    site_name = str(rec.get("Group/Site Name", "")).strip()
    phone_model = str(rec.get("Phone Model", "")).strip()
    mac_input = str(rec.get("Phone MAC Address", "")).strip()
    did = str(rec.get("DID", "")).strip()

    controlled_device = device_name_for_row(phone_model, first, last, mac_input)
    prim_ext = primary_extension(did, ROUTE_PARTITION_DEFAULT)

    return {
        "USER ID": ad_user,
        "CONTROLLED DEVICE 1": controlled_device,
        "PRIMARY EXTENSION": prim_ext,
        "ACCESS CONTROL GROUP 1": "Standard CCM End Users",
        "ACCESS CONTROL GROUP 2": "Standard CTI Enabled",
    }


def export_users(xlsx_path: Path):
    """Export CUCM user import CSVs grouped by site."""
    df = load_station_review(xlsx_path)
    if df.empty:
        print("No rows found in Station Review. Nothing to export.")
        return

    if "AD Username" in df.columns:
        df = df[df["AD Username"] != ""].reset_index(drop=True)
    if df.empty:
        print("No rows with AD Username found. Nothing to export.")
        return

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    # One CSV per Site Name (Group/Site Name)
    grouping = df.groupby(df["Group/Site Name"])
    for site_name, group in grouping:
        out_rows = [build_user_row(rec) for rec in group.to_dict(orient="records")]
        out_df = pd.DataFrame(out_rows)

        # Keep the template column order
        cols = [
            "USER ID",
            "CONTROLLED DEVICE 1",
            "PRIMARY EXTENSION",
            "ACCESS CONTROL GROUP 1",
            "ACCESS CONTROL GROUP 2",
        ]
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

        out_name = f"{site_token}-UserImport.csv"
        out_path = OUTPUT_DIR / out_name
        out_df.to_csv(out_path, index=False)
        print(f"Wrote {len(out_df)} rows -> {out_path}")


def main():
    """Allow running the module standalone from the command line."""
    xlsx_path = (
        Path(sys.argv[1]).expanduser().resolve()
        if len(sys.argv) > 1
        else Path(XLSX_DEFAULT)
    )
    if not xlsx_path.exists():
        print(f"Error: file not found: {xlsx_path}")
        sys.exit(2)
    export_users(xlsx_path)


if __name__ == "__main__":
    main()
