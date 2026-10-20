"""Export Cisco Unity voicemail CSVs with optional COS overrides."""

from __future__ import annotations
from pathlib import Path
import pandas as pd

from .text import digits_only, only_letters
from .worksheet import read_station_review
from .csvwriter import (
    site_token,
    site_abbrev_from_group,
    ImportFile,
    write_import_files,
)

# ---------- Config ----------
COS_DISPLAY_NAME_DEFAULT = "Voice Mail User COS AMER"
OUTPUT_DIR = Path(
    "data/output/cisco_call_manager"
)  # keep outputs together; change if you prefer


def load_station_review(xlsx_path: Path) -> pd.DataFrame:
    """Load and sanitise the Station Review worksheet for Unity exports."""
    return read_station_review(
        xlsx_path,
        [
            "First Name",
            "Last Name",
            "AD Username",
            "Group/Site Name",
            "Site Abbrev.",
            "DID",
            "Voicemail (Y/N)",
        ],
    )


def wants_voicemail(val: str) -> bool:
    """Return ``True`` when the value indicates voicemail should be enabled."""
    v = (val or "").strip().lower()
    return v not in {"n", "no"}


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


UNITY_COLUMNS = [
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
LDAP_COLUMNS = ["alias", "LdapCcmUserId"]
_STRIP_COLUMNS = [
    "Alias",
    "MailName",
    "DisplayName",
    "EmailAddress",
    "FirstName",
    "LastName",
    "CosDisplayName",
]


def plan_unity_voicemail(
    df: pd.DataFrame, cos_display_name: str = COS_DISPLAY_NAME_DEFAULT
) -> list[ImportFile]:
    """Build the Unity import + LDAP ImportFiles per site from a loaded frame."""
    files: list[ImportFile] = []
    if df.empty:
        return files
    vm_df = df[df["Voicemail (Y/N)"].apply(wants_voicemail)].copy()
    if vm_df.empty:
        return files

    for site_name, group in vm_df.groupby(vm_df["Group/Site Name"]):
        out_df = pd.DataFrame(
            [build_row(rec, cos_display_name) for rec in group.to_dict(orient="records")]
        ).reindex(columns=UNITY_COLUMNS)

        # Normalize fields to avoid false duplicates from casing/spacing/formatting
        for col in _STRIP_COLUMNS:
            out_df[col] = out_df[col].astype(str).str.strip()
        out_df["Extension"] = (
            out_df["Extension"].astype(str).str.replace(r"\D", "", regex=True)
        )

        # Unity requires a non-empty, unique alias; flag duplicates but keep every
        # row in the import file so they can be resolved there.
        dupe_mask = out_df.duplicated(subset=["Alias"], keep=False)
        for alias in out_df.loc[dupe_mask, "Alias"].unique():
            if alias:
                print(
                    f"WARNING: duplicate Unity alias '{alias}' in site '{site_name}' "
                    "- review and rename before import"
                )
        out_df = out_df[out_df["Alias"] != ""]

        token = site_token(site_name, site_abbrev_from_group(group))
        files.append(
            ImportFile(f"{token}-UnityVoicemailImport.csv", UNITY_COLUMNS, out_df)
        )

        # Secondary alias export for provisioning; LDAP accounts require an email
        ldap_df = out_df[out_df["EmailAddress"] != ""][["Alias"]].copy()
        ldap_df.rename(columns={"Alias": "alias"}, inplace=True)
        ldap_df["LdapCcmUserId"] = ldap_df["alias"]
        files.append(
            ImportFile(f"{token}-UnityVoicemailLDAP.csv", LDAP_COLUMNS, ldap_df)
        )
    return files


def export_unity_voicemail(
    xlsx_path: Path, cos_display_name: str = COS_DISPLAY_NAME_DEFAULT
):
    """Export Unity voicemail CSVs grouped by site with optional COS override."""
    files = plan_unity_voicemail(load_station_review(xlsx_path), cos_display_name)
    if not files:
        print("CUCM unity voicemail: nothing to export.")
        return
    write_import_files(files, OUTPUT_DIR)
