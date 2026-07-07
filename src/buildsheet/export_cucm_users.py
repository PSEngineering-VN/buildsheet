"""Generate Cisco CUCM user import CSVs from the Station Review worksheet."""

from __future__ import annotations
from pathlib import Path
import re
import pandas as pd

from .worksheet import read_station_review
from .device_id import controlled_device_name
from .csvwriter import (
    site_token,
    site_abbrev_from_group,
    ImportFile,
    write_import_files,
)

# ---------- Config (customer-tunable) ----------
ROUTE_PARTITION_DEFAULT = "DN-PT"  # used in "PRIMARY EXTENSION"
OUTPUT_DIR = Path("data/output/cisco_call_manager")


def load_station_review(xlsx_path: Path) -> pd.DataFrame:
    """Load and clean the Station Review worksheet for CUCM user exports."""
    return read_station_review(
        xlsx_path,
        [
            "First Name",
            "Last Name",
            "AD Username",
            "Group/Site Name",
            "Site Abbrev.",
            "Phone Model",
            "Phone MAC Address",
            "DID",
        ],
    )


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

    controlled_device = controlled_device_name(phone_model, first, last, mac_input)
    prim_ext = primary_extension(did, ROUTE_PARTITION_DEFAULT)

    return {
        "USER ID": ad_user,
        "CONTROLLED DEVICE 1": controlled_device,
        "PRIMARY EXTENSION": prim_ext,
        "ACCESS CONTROL GROUP 1": "Standard CCM End Users",
        "ACCESS CONTROL GROUP 2": "Standard CTI Enabled",
    }


USER_COLUMNS = [
    "USER ID",
    "CONTROLLED DEVICE 1",
    "PRIMARY EXTENSION",
    "ACCESS CONTROL GROUP 1",
    "ACCESS CONTROL GROUP 2",
]


def plan_users(df: pd.DataFrame) -> list[ImportFile]:
    """Build one user-import ImportFile per site from a loaded Station Review frame."""
    if "AD Username" in df.columns:
        df = df[df["AD Username"] != ""].reset_index(drop=True)

    files: list[ImportFile] = []
    for site_name, group in df.groupby(df["Group/Site Name"]):
        out_df = pd.DataFrame(
            [build_user_row(rec) for rec in group.to_dict(orient="records")]
        ).reindex(columns=USER_COLUMNS)
        if out_df.empty:
            continue
        token = site_token(site_name, site_abbrev_from_group(group))
        files.append(ImportFile(f"{token}-UserImport.csv", USER_COLUMNS, out_df))
    return files


def export_users(xlsx_path: Path):
    """Export CUCM user import CSVs grouped by site."""
    files = plan_users(load_station_review(xlsx_path))
    if not files:
        print("CUCM users: nothing to export.")
        return
    write_import_files(files, OUTPUT_DIR)
