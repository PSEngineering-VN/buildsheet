"""Produce CUCM Line Appearance import files from Station Review data."""

from __future__ import annotations
from pathlib import Path
import pandas as pd

from .text import digits_only
from .worksheet import read_station_review
from .device_id import controlled_device_name
from .csvwriter import (
    site_token,
    site_abbrev_from_group,
    ImportFile,
    write_import_files,
)

# ---------- Config ----------
ROUTE_PARTITION_DEFAULT = "DN-PT"  # PARTITION column value
OUTPUT_DIR = Path("data/output/cisco_call_manager")


def load_station_review(xlsx_path: Path) -> pd.DataFrame:
    """Load and clean the Station Review worksheet for line appearance exports."""
    return read_station_review(
        xlsx_path,
        [
            "First Name",
            "Last Name",
            "AD Username",
            "Group/Site Name",
            "Phone Model",
            "Phone MAC Address",
            "DID",
        ],
    )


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
        "DEVICE": controlled_device_name(phone_model, first, last, mac_input),
        "DIRECTORY NUMBER": did,
        "PARTITION": ROUTE_PARTITION_DEFAULT,
    }


LINE_APPEAR_COLUMNS = ["USER ID", "DEVICE", "DIRECTORY NUMBER", "PARTITION"]


def plan_line_appear(df: pd.DataFrame) -> list[ImportFile]:
    """Build one line-appearance ImportFile per site from a loaded Station Review frame."""
    if "AD Username" in df.columns:
        df = df[df["AD Username"] != ""]
    if "DID" in df.columns:
        df = df[df["DID"] != ""]
    if {"Phone Model", "Phone MAC Address"}.issubset(df.columns):
        df = df[(df["Phone Model"] != "") | (df["Phone MAC Address"] != "")]
    df = df.reset_index(drop=True)

    files: list[ImportFile] = []
    for site_name, group in df.groupby(df["Group/Site Name"]):
        out_df = pd.DataFrame(
            [build_row(rec) for rec in group.to_dict(orient="records")]
        ).reindex(columns=LINE_APPEAR_COLUMNS)
        if out_df.empty:
            continue
        token = site_token(site_name, site_abbrev_from_group(group))
        files.append(
            ImportFile(f"{token}-LineAppearImport.csv", LINE_APPEAR_COLUMNS, out_df)
        )
    return files


def export_line_appear(xlsx_path: Path):
    """Export per-site line appearance CSVs."""
    files = plan_line_appear(load_station_review(xlsx_path))
    if not files:
        print("CUCM line appearance: nothing to export.")
        return
    write_import_files(files, OUTPUT_DIR)
