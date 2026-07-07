"""Generate softphone-specific CUCM import CSVs from Station Review data."""

from __future__ import annotations
from pathlib import Path
import re
import sys
import pandas as pd

# ---- Configurable defaults (easy to change per customer) ----
ROUTE_PARTITION_DEFAULT = "DN-PT"  # Route Partition 1 (fallback)
LINE_CSS_DEFAULT = "National-CSS"  # Line CSS 1 (fallback if Dialing Permissions empty)
DEVICE_POOL_SUFFIX = "-DP"  # Site Abbrev. + suffix
CSS_SUFFIX = "Device-CSS"  # Site Abbrev. + suffix
EXT_LAST_N_DEFAULT = 4  # how many digits of the extension to show in DESCRIPTION

XLSX_DEFAULT = "data/input/Verinext - Discovery Workbook.xlsx"
SHEET_NAME = "Station Review"
OUTPUT_DIR = Path("data/output/cisco_call_manager")


EMPTY_MARKERS = {"", "nan", "none", "null", "na", "n/a"}


def normalize_cell(value: object) -> str:
    """Return a trimmed string for ``value`` or ``""`` when considered empty."""
    if pd.isna(value):
        return ""
    text = str(value).strip()
    return "" if text.lower() in EMPTY_MARKERS else text


def clean_str_series(series: pd.Series) -> pd.Series:
    """Apply :func:`normalize_cell` to each value in ``series``."""
    if series.empty:
        return series
    return series.map(normalize_cell)


def drop_effectively_empty_rows(df: pd.DataFrame) -> pd.DataFrame:
    """Strip rows that become empty once normalised."""
    if df.empty:
        return df
    normalized = df.applymap(normalize_cell)
    empty_mask = normalized.apply(lambda row: (row == "").all(), axis=1)
    return df.loc[~empty_mask].reset_index(drop=True)


# ---- Helpers ----
def normalize_header_cell(x: str) -> str:
    """Collapse whitespace and strip header values to a single line."""
    if pd.isna(x):
        return ""
    s = str(x).replace("\n", " ").replace("\r", " ").strip()
    return " ".join(s.split())


def load_station_review(xlsx_path: Path) -> pd.DataFrame:
    """Load and clean the Station Review worksheet used for softphones."""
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
    # drop unnamed/empty columns & all-empty rows
    keep_cols = [c for c in df.columns if c and not c.startswith("Unnamed")]
    df = df.loc[:, keep_cols].dropna(how="all").reset_index(drop=True)
    df = drop_effectively_empty_rows(df)

    for col in [
        "First Name",
        "Last Name",
        "AD Username",
        "Group/Site Name",
        "Site Abbrev.",
        "Phone Model",
        "Directory Number / Extension",
        "DID",
        "Outbound Caller ID",
        "Dialing Permissions",
        "External Phone Number Mask",
        "External Mask",
        "Voicemail (Y/N)",
    ]:
        if col in df.columns:
            df[col] = clean_str_series(df[col])
    if "Group/Site Name" in df.columns:
        df = df[df["Group/Site Name"] != ""].reset_index(drop=True)
    return df


def only_letters(s: str) -> str:
    """Return ``s`` with any non-letter characters stripped."""
    return re.sub(r"[^A-Za-z]", "", s or "")


def only_letters_digits(s: str) -> str:
    """Return ``s`` containing only alphanumeric characters."""
    return re.sub(r"[^A-Za-z0-9]", "", s or "")


def first_n_letters(s: str, n: int) -> str:
    """Return the first ``n`` letters in ``s``."""
    return only_letters(s)[:n]


def last_n_digits(s: str, n: int) -> str:
    """Return the last ``n`` digits from ``s``."""
    d = digits_only(s)
    return d[-n:] if len(d) >= n else d


def limit_len(s: str, n: int) -> str:
    """Trim ``s`` to ``n`` characters, handling ``None`` gracefully."""
    s = s or ""
    return s[:n]


def build_softphone_mac(first_name: str, last_name: str) -> str:
    """Construct the CUCM softphone MAC value for a user."""
    # "CSF" + first 3 letters of first name + last name, max 15 chars
    mac = ("CSF" + first_n_letters(first_name, 3) + only_letters(last_name)).upper()
    return mac[:15]


def digits_only(s: str) -> str:
    """Return the digits present in ``s`` or ``""`` when none exist."""
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ""
    return re.sub(r"\D", "", str(s))


def external_mask_from_outbound_caller_id(
    outbound_caller_id: str, did: str, directory_number: str, mask_val: str
) -> str:
    """Derive the external phone mask following the softphone ruleset."""
    explicit_mask = (mask_val or "").replace(" ", "")
    if explicit_mask:
        return explicit_mask

    dn_digits = digits_only(directory_number)
    if dn_digits.startswith("1") and len(dn_digits) > 1:
        dn_digits = dn_digits[1:]
    if dn_digits:
        return dn_digits[:-4] + "XXXX" if len(dn_digits) >= 4 else dn_digits

    oc = digits_only(outbound_caller_id)
    dd = digits_only(did)

    def mask_last4(d: str) -> str:
        if len(d) >= 4:
            return d[:-4] + "XXXX"
        return d

    if not oc:
        return mask_last4(dd)
    if dd and oc == dd:
        return mask_last4(oc)
    return oc


def line_css_from_permissions(perm: str, default_css: str) -> str:
    # Map Dialing Permissions -> CSS name
    val = (perm or "").strip().lower()
    mapping = {
        "internal": "Internal-CSS",
        "national": "National-CSS",
        "international": "International-CSS",
    }
    return mapping.get(val, default_css) if val else default_css


def build_row(record: dict) -> dict:
    """Create a CUCM softphone row from a Station Review record."""
    first = str(record.get("First Name", "")).strip()
    last = str(record.get("Last Name", "")).strip()
    site_name = str(record.get("Group/Site Name", "")).strip()
    site_abbrev = str(record.get("Site Abbrev.", "")).strip()
    # phone_model = str(record.get("Phone Model", "")).strip()  # not needed inside builder
    dn = str(record.get("Directory Number / Extension", "")).strip()
    did = str(record.get("DID", "")).strip()
    outbound_id = str(record.get("Outbound Caller ID", "")).strip()
    external_mask_val = (
        str(record.get("External Phone Number Mask", "")).strip()
        or str(record.get("External Mask", "")).strip()
    )
    ad_user = str(record.get("AD Username", "")).strip()
    dial_perm = str(record.get("Dialing Permissions", "")).strip()

    # Compute fields
    mac_addr = build_softphone_mac(first, last)

    display_name = limit_len(f"{first} {last}".strip(), 30)
    ext_last_n = last_n_digits(dn, EXT_LAST_N_DEFAULT)
    description = limit_len(
        f"{first} {last} - {site_name} - ext {ext_last_n}".strip(), 50
    )
    device_pool = (site_abbrev + DEVICE_POOL_SUFFIX) if site_abbrev else ""
    css_device = (site_abbrev + CSS_SUFFIX) if site_abbrev else ""

    dn_digits = digits_only(dn)
    dn_last4 = last_n_digits(dn_digits, 4)
    line_text_label = limit_len(
        f"{first} {last} - {dn_last4}" if dn_last4 else f"{first} {last}", 30
    )
    alerting_name = limit_len(display_name, 30)
    line_desc_tail = dn_digits or digits_only(did)
    line_description = (
        f"{first} {last} - {line_desc_tail}" if line_desc_tail else f"{first} {last}"
    )

    external_mask = external_mask_from_outbound_caller_id(
        outbound_id, did, dn_digits, external_mask_val
    )
    line_css = line_css_from_permissions(dial_perm, LINE_CSS_DEFAULT)

    return {
        "MAC ADDRESS": mac_addr,
        "DESCRIPTION": description,
        "DEVICE POOL": device_pool,
        "ROUTE PARTITION 1": ROUTE_PARTITION_DEFAULT,
        "LINE CSS 1": line_css,
        "CSS": css_device,
        "DIRECTORY NUMBER 1": dn,
        "USER ID 1": ad_user,
        "OWNER USER ID": ad_user,
        "DISPLAY 1": display_name,
        "ALERTING NAME 1": alerting_name,
        "LINE TEXT LABEL 1": line_text_label,
        "LINE DESCRIPTION 1": line_description,
        "EXTERNAL PHONE NUMBER MASK 1": external_mask,
        # (we ignore Line 2 columns for this first pass)
    }


def voicemail_partitions(group: pd.DataFrame) -> list[tuple[str, pd.DataFrame]]:
    """Split rows by voicemail flag, returning filename suffix tokens."""
    if "Voicemail (Y/N)" not in group.columns:
        return [("", group)]

    vm_series = clean_str_series(group["Voicemail (Y/N)"]).str.upper()
    yes_mask = vm_series == "Y"
    no_mask = vm_series == "N"

    parts: list[tuple[str, pd.DataFrame]] = []
    if yes_mask.any():
        parts.append(("", group.loc[yes_mask].copy()))
    if no_mask.any():
        parts.append(("NoVM", group.loc[no_mask].copy()))

    return parts or [("", group)]


def export_softphones(xlsx_path: Path):
    """Export one softphone CSV per site from the Station Review sheet."""
    df = load_station_review(xlsx_path)
    if df.empty:
        print("No rows found in Station Review. Nothing to export.")
        return

    # Filter to Softphone rows only
    soft = df[df["Phone Model"].str.lower() == "softphone"].copy()
    if soft.empty:
        print('No "Softphone" rows found. Nothing to export.')
        return

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    # Group by Site Name to produce one CSV per site
    for site_name, group in soft.groupby(soft["Group/Site Name"]):
        for suffix, vm_group in voicemail_partitions(group):
            out_rows = [
                build_row(rec) for rec in vm_group.to_dict(orient="records")
            ]
            out_df = pd.DataFrame(out_rows)

            # File name uses Site Abbrev. (no spaces) with hyphen, e.g. <SiteAbbrev>-SoftphoneDeviceImport.csv
            site_abbrev = ""
            if "Site Abbrev." in vm_group.columns:
                abbrevs = clean_str_series(vm_group["Site Abbrev."])
                non_empty = abbrevs[abbrevs != ""]
                if not non_empty.empty:
                    site_abbrev = non_empty.iloc[0]

            site_token_source = site_abbrev or site_name
            site_token = re.sub(r"[\\/:*?\"<>|]", "_", site_token_source)
            site_token = re.sub(r"\s+", "", site_token)
            if not site_token:
                site_token = "UnknownSite"

            phone_model = "Softphone"
            model_token = re.sub(r"[\\/:*?\"<>|]", "_", phone_model)
            model_token = re.sub(r"\s+", "", model_token)
            if not model_token:
                model_token = "Softphone"

            out_name = f"{site_token}-{model_token}{suffix}DeviceImport.csv"
            out_path = OUTPUT_DIR / out_name

            # Ensure column order matches the CUCM template
            cols = [
                "MAC ADDRESS",
                "DESCRIPTION",
                "DEVICE POOL",
                "ROUTE PARTITION 1",
                "LINE CSS 1",
                "CSS",
                "DIRECTORY NUMBER 1",
                "USER ID 1",
                "OWNER USER ID",
                "DISPLAY 1",
                "ALERTING NAME 1",
                "LINE TEXT LABEL 1",
                "LINE DESCRIPTION 1",
                "EXTERNAL PHONE NUMBER MASK 1",
            ]
            out_df = out_df.reindex(columns=cols)
            out_df.to_csv(out_path, index=False)
            print(f"Wrote {len(out_df)} rows -> {out_path}")


def main():
    """Allow the module to be executed directly for ad-hoc exports."""
    xlsx_path = (
        Path(sys.argv[1]).expanduser().resolve()
        if len(sys.argv) > 1
        else Path(XLSX_DEFAULT)
    )
    if not xlsx_path.exists():
        print(f"Error: file not found: {xlsx_path}")
        sys.exit(2)
    export_softphones(xlsx_path)


if __name__ == "__main__":
    main()
