"""Produce CUCM Line Appearance import files from Station Review data."""

from __future__ import annotations
from pathlib import Path
import pandas as pd

from .text import digits_only
from .worksheet import read_station_review
from .device_id import controlled_device_name
from .csvwriter import site_token, site_abbrev_from_group, write_csv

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

        token = site_token(site_name, site_abbrev_from_group(group))
        out_path = OUTPUT_DIR / f"{token}-LineAppearImport.csv"
        n = write_csv(out_df, out_path, cols)
        print(f"Wrote {n} rows -> {out_path}")
