"""Map a vendor/subset request to in-memory ImportFiles for the web app.

Reuses the existing pure ``plan_*``/``build_*`` functions from each exporter
module (no disk writes); the web app shows the resulting rows for review and
editing before the user downloads them.
"""

from __future__ import annotations

from pathlib import Path

from ..csvwriter import ImportFile
from ..export_cucm_devices import load_station_review as _load_devices, plan_devices
from ..export_cucm_softphone import (
    load_station_review as _load_softphones,
    plan_softphones,
)
from ..export_cucm_nonsoftphone import (
    load_station_review as _load_nonsoftphones,
    plan_non_softphones,
)
from ..export_cucm_users import load_station_review as _load_users, plan_users
from ..export_cucm_line_appear import (
    load_station_review as _load_line,
    plan_line_appear,
)
from ..export_unity_voicemail import (
    load_station_review as _load_unity,
    plan_unity_voicemail,
)
from .. import export_zoom as _zoom

CUCM_SUBSETS = {
    "devices": "CUCM Device Import (per site + phone model)",
    "softphones": "CUCM Softphone Device Import (per site)",
    "nonsoftphones": "CUCM Non-Softphone Device Import",
    "users": "CUCM User Import (per site)",
    "line": "CUCM Line Appearance Import (per site)",
    "unity": "Unity Voicemail Import (per site; dedup by Alias)",
}

ZOOM_SUBSETS = {
    "zoom_users": "Zoom: <Site Name> users.csv (list of user emails)",
    "zoom_devices": "Zoom: <Site Name> devices.csv",
    "zoom_update": "Zoom: <Site Name> update users.csv",
    "zoom_ca": "Zoom: <Site Name> update ca.csv (common area)",
    "zoom_user_phones": "Zoom: consolidated user phone import list",
    "zoom_common_area_phones": "Zoom: consolidated common area phone import list",
}

SUBSETS = {"cucm": CUCM_SUBSETS, "zoom": ZOOM_SUBSETS}


def _plan_cucm(subset: str, xlsx_path: Path, unity_cos: str | None) -> list[ImportFile]:
    if subset == "devices":
        return plan_devices(_load_devices(xlsx_path))
    if subset == "softphones":
        return plan_softphones(_load_softphones(xlsx_path))
    if subset == "nonsoftphones":
        return plan_non_softphones(_load_nonsoftphones(xlsx_path))
    if subset == "users":
        return plan_users(_load_users(xlsx_path))
    if subset == "line":
        return plan_line_appear(_load_line(xlsx_path))
    if subset == "unity":
        df = _load_unity(xlsx_path)
        return (
            plan_unity_voicemail(df, unity_cos)
            if unity_cos
            else plan_unity_voicemail(df)
        )
    raise ValueError(f"Unknown CUCM subset: {subset}")


def _plan_zoom(subset: str, xlsx_path: Path) -> list[ImportFile]:
    if subset == "zoom_users":
        df, sheet_used = _zoom._read_sheet(
            xlsx_path, _zoom.ZOOM_USERS_SHEET, required_columns=list(_zoom.COLS_USERS.values())
        )
        return _zoom.plan_zoom_users(df, sheet_used)
    if subset == "zoom_devices":
        df, sheet_used = _zoom._read_sheet(
            xlsx_path,
            _zoom.ZOOM_DEVICES_SHEET,
            required_columns=list(_zoom.COLS_DEVICES.values()),
        )
        return _zoom.plan_zoom_devices(df, sheet_used)
    if subset == "zoom_user_phones":
        work = _zoom._export_zoom_user_phones(xlsx_path)
        return _zoom._site_files(work, _zoom.USER_PHONE_COLUMNS, "ZoomUserPhones")
    if subset == "zoom_update":
        work = _zoom._export_zoom_update_users(xlsx_path)
        return _zoom._site_files(work, _zoom.UPDATE_USER_COLUMNS, "ZoomUpdateUsers")
    if subset in ("zoom_ca", "zoom_common_area_phones"):
        user_phone_df = _zoom._export_zoom_user_phones(xlsx_path)
        macs = (
            set(user_phone_df["Desk Phone 1's MAC Address"].tolist())
            if not user_phone_df.empty
            else set()
        )
        if subset == "zoom_ca":
            work = _zoom._export_zoom_update_common_area(xlsx_path, macs)
            return _zoom._site_files(work, _zoom.UPDATE_CA_COLUMNS, "ZoomUpdateCA")
        work = _zoom._export_zoom_common_area_phones(xlsx_path, macs)
        return _zoom._site_files(work, _zoom.COMMON_AREA_COLUMNS, "ZoomCommonAreaPhones")
    raise ValueError(f"Unknown Zoom subset: {subset}")


def plan(
    vendor: str, subset: str, xlsx_path: Path, unity_cos: str | None = None
) -> list[ImportFile]:
    """Return the ImportFiles for ``vendor``/``subset`` without writing to disk."""
    if vendor == "cucm":
        return _plan_cucm(subset, xlsx_path, unity_cos)
    if vendor == "zoom":
        return _plan_zoom(subset, xlsx_path)
    raise ValueError(f"Unknown vendor: {vendor}")
