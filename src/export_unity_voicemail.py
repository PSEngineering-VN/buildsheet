"""Export Cisco Unity voicemail CSVs with optional COS overrides."""

from __future__ import annotations
from pathlib import Path
import re
import sys
import pandas as pd

# ---------- Config ----------
COS_DISPLAY_NAME_DEFAULT = "Voice Mail User COS AMER"
XLSX_DEFAULT = "data/input/Verinext - Discovery Workbook.xlsx"
SHEET_NAME = "Station Review"
OUTPUT_DIR = Path(
    "data/output/cisco_call_manager"
)  # keep outputs together; change if you prefer


EMPTY_MARKERS = {"", "nan", "none", "null", "na", "n/a"}


def normalize_cell(value: object) -> str:
    """Normalise cell values, treating configured markers as empty."""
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
    """Load and sanitise the Station Review worksheet for Unity exports."""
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

    # normalize strings used later
    for col in [
        "First Name",
        "Last Name",
        "AD Username",
        "Group/Site Name",
        "Site Abbrev.",
        "DID",
        "Voicemail (Y/N)",
    ]:
        if col in df.columns:
            df[col] = clean_str_series(df[col])
    if "Group/Site Name" in df.columns:
        df = df[df["Group/Site Name"] != ""].reset_index(drop=True)
    return df


def only_letters(s: str) -> str:
    """Return letters from ``s``; drop everything else."""
    return re.sub(r"[^A-Za-z]", "", s or "")


def digits_only(s: str) -> str:
    """Return the digits from ``s`` (blank when none present)."""
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ""
    return re.sub(r"\D", "", str(s))


def wants_voicemail(val: str) -> bool:
    """Return ``True`` when the value indicates voicemail should be enabled."""
    v = (val or "").strip().lower()
    return v in {"y", "yes"}


def build_row(rec: dict, cos_display_name: str) -> dict:
    """Construct a Unity voicemail row from a Station Review record."""
    first = str(rec.get("First Name", "")).strip()
    last = str(rec.get("Last Name", "")).strip()
    ad_user = str(rec.get("AD Username", "")).strip()
    site_abbrev = str(rec.get("Site Abbrev.", "")).strip()
    did = digits_only(rec.get("DID", ""))

    display_name = f"{first} {last}".strip()

    # Alias rule: prefer AD Username; else SiteAbbrev + First + Last (letters only for names)
    if ad_user:
        alias = ad_user
    else:
        alias = f"{site_abbrev}{only_letters(first)}{only_letters(last)}"

    email_addr = ad_user or ""  # leave blank if AD Username blank
    mail_name = alias.split("@", 1)[0] if "@" in alias else alias

    return {
        "Alias": alias,
        "DisplayName": display_name,
        "EmailAddress": email_addr,
        "MailName": mail_name,
        "FirstName": first,
        "LastName": last,
        "CosDisplayName": cos_display_name,
        "Extension": did,
        "Extension_Alt1": "",
        "Extension_Alt1_Partition": "",
    }


def export_unity_voicemail(
    xlsx_path: Path, cos_display_name: str = COS_DISPLAY_NAME_DEFAULT
):
    """Export Unity voicemail CSVs grouped by site with optional COS override."""
    df = load_station_review(xlsx_path)
    if df.empty:
        print("No rows found in Station Review. Nothing to export.")
        return

    # Filter to users with Voicemail = Y / Yes
    mask_vm = df["Voicemail (Y/N)"].apply(wants_voicemail)
    vm_df = df[mask_vm].copy()
    if vm_df.empty:
        print("No rows with Voicemail=Y/Yes. Nothing to export.")
        return

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    # One CSV per Site Name
    for site_name, group in vm_df.groupby(vm_df["Group/Site Name"]):
        out_rows = [
            build_row(rec, cos_display_name) for rec in group.to_dict(orient="records")
        ]
        out_df = pd.DataFrame(out_rows)

        # Keep template column order
        cols = [
            "Alias",
            "DisplayName",
            "EmailAddress",
            "MailName",
            "FirstName",
            "LastName",
            "CosDisplayName",
            "Extension",
            "Extension_Alt1",
            "Extension_Alt1_Partition",
        ]
        out_df = out_df.reindex(columns=cols)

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

        out_path = OUTPUT_DIR / f"{site_token}-UnityVoicemailImport.csv"
        # --- Dedupe & normalize (Unity) ---
        # Normalize fields to avoid false duplicates from casing/spacing/formatting
        out_df["Alias"] = out_df["Alias"].astype(str).str.strip()
        out_df["MailName"] = out_df["MailName"].astype(str).str.strip()
        out_df["DisplayName"] = out_df["DisplayName"].astype(str).str.strip()
        out_df["EmailAddress"] = out_df["EmailAddress"].astype(str).str.strip()
        out_df["FirstName"] = out_df["FirstName"].astype(str).str.strip()
        out_df["LastName"] = out_df["LastName"].astype(str).str.strip()
        out_df["CosDisplayName"] = out_df["CosDisplayName"].astype(str).str.strip()
        out_df["Extension"] = (
            out_df["Extension"].astype(str).str.replace(r"\D", "", regex=True)
        )

        # Dedupe by Alias (MailName mirrors Alias)
        out_df.drop_duplicates(subset=["Alias"], keep="first", inplace=True)

        # Drop empty aliases (Unity requires an alias)
        out_df = out_df[out_df["Alias"] != ""]
        out_df.to_csv(out_path, index=False)
        print(f"Wrote {len(out_df)} rows -> {out_path}")

        # Secondary alias export for provisioning
        ldap_df = out_df[["Alias"]].copy()
        ldap_df.rename(columns={"Alias": "alias"}, inplace=True)
        ldap_df["LdapCcmUserId"] = ldap_df["alias"]
        ldap_path = OUTPUT_DIR / f"{site_token}-UnityVoicemailLDAP.csv"
        ldap_df.to_csv(ldap_path, index=False)
        print(f"Wrote {len(ldap_df)} rows -> {ldap_path}")


def main():
    """Enable running the Unity exporter via ``python src/export_unity_voicemail.py``."""
    xlsx_path = (
        Path(sys.argv[1]).expanduser().resolve()
        if len(sys.argv) > 1
        else Path(XLSX_DEFAULT)
    )
    cos = sys.argv[2] if len(sys.argv) > 2 else COS_DISPLAY_NAME_DEFAULT
    if not xlsx_path.exists():
        print(f"Error: file not found: {xlsx_path}")
        sys.exit(2)
    export_unity_voicemail(xlsx_path, cos)


if __name__ == "__main__":
    main()
