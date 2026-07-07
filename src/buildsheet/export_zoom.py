"""Utilities for exporting Zoom-specific CSVs from the Verinext buildsheet.

This module centralises all Zoom-related exports, including:

* Site-scoped users lists
* Device inventories derived from the Phones worksheet
* Consolidated user phone import data
* Common-area phone import data with user-phone MAC deduplication

All exports share helper utilities for reading semi-structured worksheets,
normalising cell values, resolving sheet names, and building safe tokens for
file naming.  Update the configuration section at the top of the file if the
buildsheet layout changes or additional Zoom exports are required.
"""

from __future__ import annotations
from pathlib import Path
import re
import warnings
import pandas as pd

from .text import (
    normalize_cell as _normalize_cell,
    clean_str_series as _clean_series,
    digits_only as _digits_only,
    last_n_digits as _last_n_digits,
)
from .worksheet import detect_and_clean, resolve_sheet_name
from .csvwriter import (
    site_token as _build_site_token,
    ImportFile,
    write_import_files,
)


def _site_files(
    work: pd.DataFrame, columns: list[str], suffix: str
) -> list[ImportFile]:
    """Split a ``_SiteToken``-tagged work frame into one ImportFile per site.

    ``work`` carries a ``_SiteToken`` column; each site's rows become a
    ``<SiteToken>-<suffix>.csv`` payload in ``columns`` order.
    """
    files: list[ImportFile] = []
    if work.empty:
        return files
    for site_token_value, group in work.groupby("_SiteToken"):
        rows = group.drop(columns=["_SiteToken"]).reindex(columns=columns)
        if rows.empty:
            continue
        files.append(ImportFile(f"{site_token_value}-{suffix}.csv", columns, rows))
    return files

warnings.filterwarnings(
    "ignore",
    message="Data Validation extension is not supported and will be removed",
    category=UserWarning,
    module="openpyxl",
)

DEFAULT_XLSX = "data/input/Verinext - Zoom Buildsheet.xlsx"
OUT_DIR = Path("data/output/zoom")


# ============================================================================
# 1) CONFIGURE THESE TO MATCH YOUR ZOOM BUILDSHEET
# ============================================================================

# Name of the sheet in your Zoom buildsheet:
ZOOM_USERS_SHEET = "User"
ZOOM_DEVICES_SHEET = "Phones"

# Column names EXACTLY as they appear in your Zoom buildsheet:
COLS_COMMON = {
    "site_name": "Site",  # used for grouping/labels
    "site_abbrev": "Site Abbreviation",  # handy for filenames
}

# ---- users.csv (Email list) ----
COLS_USERS = {
    "email": "Email Address",  # users' email address column
    "site_name": "Site",  # override if user sheet uses a different column label
    "site_abbrev": "Site Abbreviation",
}

# ---- devices.csv ----
COLS_DEVICES = {
    "description": "Description",  # friendly label for the phone
    "site_abbrev": "Site Abbreviation",
    "site_code": "Site Code",
    "site_name": "Site",
    "phone_model": "Phone Model",
    "mac": "Phone MAC Address",
}

# ============================================================================
# 2) STOP EDITING BELOW (unless you want to tweak behavior)
# ============================================================================


def _prepare_dataframe(raw: pd.DataFrame) -> pd.DataFrame:
    """Return a cleaned dataframe with detected headers and empty rows removed.

    Cells are fully normalised to strings (Zoom's historical behaviour) after the
    shared reader detects the header row and drops empty rows.
    """
    df = detect_and_clean(raw)
    if df.empty:
        return df
    return df.apply(lambda col: col.map(_normalize_cell))


def _read_sheet(
    xlsx: Path, sheet_name: str, required_columns: list[str] | None = None
) -> tuple[pd.DataFrame, str]:
    """Load ``sheet_name`` from ``xlsx`` with header detection and cleaning.

    The function falls back to any sheet containing ``required_columns`` if the
    requested sheet name is not found.  Returns both the cleaned dataframe and
    the resolved sheet name so callers can surface helpful diagnostics.
    """
    xl = pd.ExcelFile(xlsx)
    resolved_name = None
    try:
        resolved_name = resolve_sheet_name(xl.sheet_names, sheet_name)
    except ValueError:
        if required_columns:
            for candidate in xl.sheet_names:
                raw_candidate = xl.parse(candidate, header=None)
                df_candidate = _prepare_dataframe(raw_candidate)
                if all(col in df_candidate.columns for col in required_columns):
                    resolved_name = candidate
                    break
        if resolved_name is None:
            raise
    raw = xl.parse(resolved_name, header=None)
    return _prepare_dataframe(raw), resolved_name


def _norm_mac(x: str) -> str:
    """Return an uppercase hex-only representation of a MAC address value."""
    return re.sub(r"[^A-Fa-f0-9]", "", str(x) if pd.notna(x) else "").upper()


def _split_phone_model(s: str) -> tuple[str, str]:
    """Split a phone model string into ``(manufacturer, model)`` pieces."""
    tokens = re.split(r"\s+", str(s or "").strip())
    manufacturer = tokens[0] if tokens else ""
    model = tokens[1].lower() if len(tokens) > 1 else ""
    return manufacturer, model


def _require_columns(
    df: pd.DataFrame, needed: dict[str, str], context: str, sheet_name: str | None
):
    """Validate that ``df`` contains each column specified in ``needed``.

    Raises ``RuntimeError`` with a descriptive message when any expected column
    is missing so that calling exports can fail fast with actionable feedback.
    """
    missing = [alias for alias, col in needed.items() if col not in df.columns]
    if missing:
        raise RuntimeError(
            f"{context}: missing columns in sheet '{sheet_name or 'unknown'}': "
            + ", ".join(f"{alias} -> '{needed[alias]}'" for alias in missing)
            + f".\nAvailable columns: {list(df.columns)}"
        )


# ----------------------------
# Zoom: users.csv (<Site Name> users.csv)
# ----------------------------
def plan_zoom_users(df: pd.DataFrame, sheet_used: str | None = None) -> list[ImportFile]:
    """Build per-site Zoom user email ImportFiles from a cleaned User sheet."""
    email_col = COLS_USERS["email"]
    site_col = COLS_USERS.get("site_name", COLS_COMMON["site_name"])
    site_abbrev_col = COLS_USERS.get("site_abbrev", COLS_COMMON.get("site_abbrev"))

    _require_columns(
        df, {"email": email_col, "site_name": site_col}, "Zoom users", sheet_used
    )

    df = df.copy()
    df[email_col] = _clean_series(df[email_col])
    df[site_col] = _clean_series(df[site_col])
    if site_abbrev_col and site_abbrev_col in df.columns:
        df[site_abbrev_col] = _clean_series(df[site_abbrev_col])
    df = df[(df[email_col] != "") & (df[site_col] != "")].reset_index(drop=True)
    if df.empty:
        return []

    if site_abbrev_col and site_abbrev_col in df.columns:
        site_tokens = df.apply(
            lambda row: _build_site_token(
                row.get(site_col, ""), row.get(site_abbrev_col, "")
            ),
            axis=1,
        )
    else:
        site_tokens = df[site_col].apply(lambda val: _build_site_token(val, None))

    df = df.assign(_SiteToken=site_tokens)
    df = df[df["_SiteToken"] != "UnknownSite"].reset_index(drop=True)
    if df.empty:
        return []

    files: list[ImportFile] = []
    for site_token_value, group in df.groupby(df["_SiteToken"]):
        emails = _clean_series(group[email_col]).str.lower()
        # basic email sanity
        emails = emails[emails.str.contains(r".+@.+\..+", regex=True, na=False)]

        out_df = pd.DataFrame({"Email": emails})
        out_df["Email"] = out_df["Email"].astype(str).str.strip().str.lower()
        out_df.drop_duplicates(subset=["Email"], keep="first", inplace=True)
        out_df = out_df[out_df["Email"] != ""]
        if out_df.empty:
            continue
        files.append(ImportFile(f"{site_token_value}-ZoomUsers.csv", ["Email"], out_df))
    return files


def _export_zoom_users(xlsx_path: Path):
    """Export per-site user email lists from the Zoom buildsheet."""
    email_col = COLS_USERS["email"]
    site_col = COLS_USERS.get("site_name", COLS_COMMON["site_name"])
    try:
        df, sheet_used = _read_sheet(
            xlsx_path, ZOOM_USERS_SHEET, required_columns=[email_col, site_col]
        )
    except ValueError as exc:
        print(f"Zoom users: {exc}. Skipping export.")
        return
    write_import_files(plan_zoom_users(df, sheet_used), OUT_DIR)


# ----------------------------
# Zoom: devices.csv (<Site Name> devices.csv)
# ----------------------------
DEVICE_COLUMNS = [
    "Display Name",
    "Description",
    "Mac Address",
    "Manufacturer",
    "Model",
    "Provision Template",
    "Site Code",
]


def plan_zoom_devices(df: pd.DataFrame, sheet_used: str | None = None) -> list[ImportFile]:
    """Build per-site device inventory ImportFiles from a cleaned Phones sheet."""
    _require_columns(df, COLS_DEVICES, "Zoom devices", sheet_used)

    df = df.copy()
    for col_name in COLS_DEVICES.values():
        df[col_name] = _clean_series(df[col_name])

    df = df[
        (df[COLS_DEVICES["description"]] != "")
        & (df[COLS_DEVICES["mac"]] != "")
        & (df[COLS_DEVICES["phone_model"]] != "")
        & (df[COLS_DEVICES["site_code"]] != "")
        & (df[COLS_DEVICES["site_name"]] != "")
    ].reset_index(drop=True)
    if df.empty:
        return []

    description = df[COLS_DEVICES["description"]]
    sitecd = df[COLS_DEVICES["site_code"]]
    mac = df[COLS_DEVICES["mac"]].apply(_norm_mac)

    manu_model = df[COLS_DEVICES["phone_model"]].apply(_split_phone_model)
    manufacturer = manu_model.apply(lambda t: t[0])
    model_lower = manu_model.apply(lambda t: t[1])

    site_tokens = df.apply(
        lambda row: _build_site_token(
            row.get(COLS_DEVICES["site_name"], ""),
            row.get(COLS_DEVICES["site_abbrev"], ""),
        ),
        axis=1,
    )

    work = pd.DataFrame(
        {
            "Display Name": description,
            "Description": description,
            "Mac Address": mac,
            "Manufacturer": manufacturer,
            "Model": model_lower,
            "Provision Template": "",
            "Site Code": sitecd,
            "_SiteToken": site_tokens,
        }
    )

    # Dedupe & drop invalids
    work["Mac Address"] = work["Mac Address"].astype(str).str.strip().str.upper()
    work.drop_duplicates(subset=["Mac Address"], keep="first", inplace=True)
    work = work[
        (work["Mac Address"] != "")
        & (work["Manufacturer"] != "")
        & (work["Model"] != "")
        & (work["Site Code"] != "")
        & (work["_SiteToken"] != "UnknownSite")
    ]
    work = work[work["Display Name"] != ""]

    return _site_files(work, DEVICE_COLUMNS, "ZoomDevices")


def _export_zoom_devices(xlsx_path: Path):
    """Export per-site device inventories from the `Phones` worksheet."""
    try:
        df, sheet_used = _read_sheet(
            xlsx_path, ZOOM_DEVICES_SHEET, required_columns=list(COLS_DEVICES.values())
        )
    except ValueError as exc:
        print(f"Zoom devices: {exc}. Skipping export.")
        return
    write_import_files(plan_zoom_devices(df, sheet_used), OUT_DIR)


def _user_phone_columns():
    """Column-name lookups shared by the user-phone read and build steps."""
    email_col = COLS_USERS["email"]
    site_col = COLS_USERS.get("site_name", COLS_COMMON["site_name"])
    site_abbrev_col = COLS_USERS.get("site_abbrev", COLS_COMMON.get("site_abbrev"))
    return email_col, site_col, site_abbrev_col


def build_user_phones(df: pd.DataFrame, sheet_used: str | None = None) -> pd.DataFrame:
    """Build the consolidated user-owned desk phone frame (with _SiteToken)."""
    email_col, site_col, site_abbrev_col = _user_phone_columns()
    first_col = "First Name"
    last_col = "Last Name"
    site_code_col = "Site Code"
    phone_col = "Phone Number"
    mac_col = "Phone MAC Address"
    phone_model_col = "Phone Model"

    df = df.copy()
    needed = {
        "email": email_col,
        "first": first_col,
        "last": last_col,
        "site_name": site_col,
        "site_code": site_code_col,
        "phone": phone_col,
        "mac": mac_col,
        "model": phone_model_col,
        "extension": "Extension",
    }
    if site_abbrev_col:
        needed["site_abbrev"] = site_abbrev_col
    _require_columns(df, needed, "Zoom user phones", sheet_used)

    for col in needed.values():
        if col in df.columns:
            df[col] = _clean_series(df[col])

    df = df[
        (df[needed["email"]] != "")
        & (df[needed["first"]] != "")
        & (df[needed["last"]] != "")
        & (df[needed["mac"]] != "")
    ].reset_index(drop=True)
    if df.empty:
        print("Zoom user phones: no rows with required data.")
        return pd.DataFrame(columns=USER_PHONE_COLUMNS + ["_SiteToken"])

    manu_model = df[needed["model"]].apply(_split_phone_model)
    manufacturer = manu_model.apply(lambda t: t[0])
    model_lower = manu_model.apply(lambda t: t[1])

    site_tokens = df.apply(
        lambda row: _build_site_token(
            row.get(site_col, ""),
            row.get(site_abbrev_col, "") if site_abbrev_col and site_abbrev_col in df.columns else "",
        ),
        axis=1,
    )
    site_tokens = site_tokens[site_tokens != "UnknownSite"]
    df = df.loc[site_tokens.index].reset_index(drop=True)
    site_tokens = site_tokens.reset_index(drop=True)

    if df.empty:
        print("Zoom user phones: no rows with usable site token.")
        return pd.DataFrame(columns=USER_PHONE_COLUMNS + ["_SiteToken"])

    work = pd.DataFrame(
        {
            "Email": df[needed["email"]].str.lower(),
            "First Name": df[needed["first"]],
            "Last Name": df[needed["last"]],
            "Package": DEFAULT_PACKAGE,
            "Site Code": df[needed["site_code"]],
            "Site Name": df[needed["site_name"]],
            "User Template": "",
            "Extension Number": df[needed["extension"]].apply(_last_n_digits),
            "Phone Number": df[needed["phone"]],
            "Outbound Caller ID": "",
            "Select Outbound Caller ID": "",
            "SMS": "",
            "Desk Phone 1's Brand": manufacturer,
            "Desk Phone 1's Model": model_lower,
            "Desk Phone 1's MAC Address": df[needed["mac"]].apply(_norm_mac),
            "_SiteToken": site_tokens,
        }
    )

    work = work[work["Desk Phone 1's MAC Address"] != ""]
    return work.reset_index(drop=True)


def _export_zoom_user_phones(xlsx_path: Path) -> pd.DataFrame:
    """Read the User sheet and build the user-phone frame (with _SiteToken)."""
    email_col, site_col, site_abbrev_col = _user_phone_columns()
    required = [
        email_col, "First Name", "Last Name", site_col, "Site Code",
        "Phone Number", "Phone MAC Address", "Phone Model",
    ]
    if site_abbrev_col:
        required.append(site_abbrev_col)
    try:
        df, sheet_used = _read_sheet(
            xlsx_path, ZOOM_USERS_SHEET, required_columns=required
        )
    except ValueError as exc:
        print(f"Zoom user phones: {exc}. Skipping export.")
        return pd.DataFrame(columns=USER_PHONE_COLUMNS + ["_SiteToken"])
    return build_user_phones(df, sheet_used)


def build_common_area_phones(
    df: pd.DataFrame, user_phone_macs: set[str], sheet_used: str | None = None
) -> pd.DataFrame:
    """Build the common-area phone frame (with _SiteToken), minus user-phone MACs."""
    _require_columns(df, COLS_DEVICES, "Zoom common area phones", sheet_used)

    df = df.copy()
    for col_name in COLS_DEVICES.values():
        df[col_name] = _clean_series(df[col_name])

    df = df[
        (df[COLS_DEVICES["description"]] != "")
        & (df[COLS_DEVICES["mac"]] != "")
        & (df[COLS_DEVICES["phone_model"]] != "")
        & (df[COLS_DEVICES["site_code"]] != "")
        & (df[COLS_DEVICES["site_name"]] != "")
    ].reset_index(drop=True)
    if df.empty:
        print("Zoom common area phones: no rows with required fields.")
        return pd.DataFrame(columns=COMMON_AREA_COLUMNS + ["_SiteToken"])

    manu_model = df[COLS_DEVICES["phone_model"]].apply(_split_phone_model)
    manufacturer = manu_model.apply(lambda t: t[0])
    model_lower = manu_model.apply(lambda t: t[1])
    macs = df[COLS_DEVICES["mac"]].apply(_norm_mac)
    site_tokens = df.apply(
        lambda row: _build_site_token(
            row.get(COLS_DEVICES["site_name"], ""),
            row.get(COLS_DEVICES["site_abbrev"], ""),
        ),
        axis=1,
    )

    df = df[site_tokens != "UnknownSite"].reset_index(drop=True)
    manufacturer = manufacturer.loc[df.index].reset_index(drop=True)
    model_lower = model_lower.loc[df.index].reset_index(drop=True)
    macs = macs.loc[df.index].reset_index(drop=True)
    site_tokens = site_tokens.loc[df.index].reset_index(drop=True)

    if df.empty:
        print("Zoom common area phones: no rows with usable site token.")
        return pd.DataFrame(columns=COMMON_AREA_COLUMNS + ["_SiteToken"])

    ext_series = df.get("Extension", pd.Series(["" for _ in range(len(df))]))
    if not isinstance(ext_series, pd.Series):
        ext_series = pd.Series(["" for _ in range(len(df))])
    ext_series = ext_series.apply(_last_n_digits)

    phone_series = df.get("Phone Number", pd.Series(["" for _ in range(len(df))]))
    if not isinstance(phone_series, pd.Series):
        phone_series = pd.Series(["" for _ in range(len(df))])

    work = pd.DataFrame(
        {
            "Display Name": df[COLS_DEVICES["description"]],
            "Package": DEFAULT_PACKAGE,
            "Site Name": df[COLS_DEVICES["site_name"]],
            "Site Code": df[COLS_DEVICES["site_code"]],
            "Common Area Template": "",
            "Language": DEFAULT_LANGUAGE,
            "Department": "",
            "Cost Center": "",
            "Extension Number": ext_series,
            "Phone Number": phone_series,
            "Outbound Caller ID": "",
            "Select Outbound Caller ID": DEFAULT_SELECT_OUTBOUND_CALLER_ID,
            "Desk Phone 1's Brand": manufacturer,
            "Desk Phone 1's Model": model_lower,
            "Desk Phone 1's MAC Address": macs,
            "_SiteToken": site_tokens,
        }
    )

    work = work[work["Desk Phone 1's MAC Address"] != ""]
    if user_phone_macs:
        work = work[~work["Desk Phone 1's MAC Address"].isin(user_phone_macs)]
    return work.reset_index(drop=True)


def _export_zoom_common_area_phones(
    xlsx_path: Path, user_phone_macs: set[str]
) -> pd.DataFrame:
    """Read the Phones sheet and build the common-area phone frame."""
    try:
        df, sheet_used = _read_sheet(
            xlsx_path, ZOOM_DEVICES_SHEET, required_columns=list(COLS_DEVICES.values())
        )
    except ValueError as exc:
        print(f"Zoom common area phones: {exc}. Skipping export.")
        return pd.DataFrame(columns=COMMON_AREA_COLUMNS + ["_SiteToken"])
    return build_common_area_phones(df, user_phone_macs, sheet_used)


def build_update_users(df: pd.DataFrame, sheet_used: str | None = None) -> pd.DataFrame:
    """Build the Zoom update-user frame (with _SiteToken)."""
    email_col = COLS_USERS["email"]
    site_col = COLS_USERS.get("site_name", COLS_COMMON["site_name"])
    site_abbrev_col = COLS_USERS.get("site_abbrev", COLS_COMMON.get("site_abbrev"))
    site_code_col = "Site Code"
    first_col = "First Name"
    last_col = "Last Name"
    extension_col = "Extension"
    phone_col = "Phone Number"
    outbound_col = "Outbound Caller Number"
    phone_model_col = "Phone Model"
    mac_col = "Phone MAC Address"
    activation_code_col = "Activation Code"
    intl_col = "International Dialing"
    voicemail_col = "Voicemail"

    _require_columns(
        df,
        {"email": email_col, "site_name": site_col, "site_code": site_code_col},
        "Zoom update users",
        sheet_used,
    )

    df = df.copy()
    columns_to_clean = {
        email_col,
        site_col,
        site_code_col,
        first_col,
        last_col,
        extension_col,
        phone_col,
        outbound_col,
        phone_model_col,
        mac_col,
        activation_code_col,
        intl_col,
        voicemail_col,
    }
    if site_abbrev_col:
        columns_to_clean.add(site_abbrev_col)
    for col_name in columns_to_clean:
        if col_name in df.columns:
            df[col_name] = _clean_series(df[col_name])

    df = df[
        (df[email_col] != "")
        & (df[site_col] != "")
        & (df[site_code_col] != "")
    ].reset_index(drop=True)
    if df.empty:
        print("Zoom update users: no rows with required data.")
        return pd.DataFrame(columns=UPDATE_USER_COLUMNS + ["_SiteToken"])

    def blank_series() -> pd.Series:
        return pd.Series([""] * len(df), dtype="object")

    def column(col_name: str) -> pd.Series:
        return df[col_name] if col_name in df.columns else blank_series()

    # Manufacturer/model parsing is reused by the creation/import exports.
    manu_model = column(phone_model_col).apply(_split_phone_model)
    manufacturer = manu_model.apply(lambda t: t[0])
    model_lower = manu_model.apply(lambda t: t[1])

    macs = column(mac_col).apply(_norm_mac)
    extension_numbers = column(extension_col).apply(_last_n_digits)
    phone_numbers = column(phone_col).apply(_digits_only)
    outbound_numbers = column(outbound_col).apply(_digits_only)
    site_codes = column(site_code_col).apply(_digits_only)
    site_names = column(site_col)
    activation_codes = column(activation_code_col)
    intl_series = column(intl_col)
    voicemail_series = column(voicemail_col)
    first_names = column(first_col)
    last_names = column(last_col)

    site_tokens = df.apply(
        lambda row: _build_site_token(
            row.get(site_col, ""),
            row.get(site_abbrev_col, "")
            if site_abbrev_col and site_abbrev_col in df.columns
            else "",
        ),
        axis=1,
    )
    valid_mask = site_tokens != "UnknownSite"
    df = df.loc[valid_mask].reset_index(drop=True)
    if df.empty:
        print("Zoom update users: no rows with usable site token.")
        return pd.DataFrame(columns=UPDATE_USER_COLUMNS + ["_SiteToken"])

    site_tokens = site_tokens.loc[valid_mask].reset_index(drop=True)
    manufacturer = manufacturer.loc[valid_mask].reset_index(drop=True)
    model_lower = model_lower.loc[valid_mask].reset_index(drop=True)
    macs = macs.loc[valid_mask].reset_index(drop=True)
    extension_numbers = extension_numbers.loc[valid_mask].reset_index(drop=True)
    phone_numbers = phone_numbers.loc[valid_mask].reset_index(drop=True)
    outbound_numbers = outbound_numbers.loc[valid_mask].reset_index(drop=True)
    site_codes = site_codes.loc[valid_mask].reset_index(drop=True)
    site_names = site_names.loc[valid_mask].reset_index(drop=True)
    activation_codes = activation_codes.loc[valid_mask].reset_index(drop=True)
    intl_series = intl_series.loc[valid_mask].reset_index(drop=True)
    voicemail_series = voicemail_series.loc[valid_mask].reset_index(drop=True)
    first_names = first_names.loc[valid_mask].reset_index(drop=True)
    last_names = last_names.loc[valid_mask].reset_index(drop=True)

    work = pd.DataFrame(
        {
            "Email": df[email_col].str.lower().reset_index(drop=True),
            "First Name": first_names,
            "Last Name": last_names,
            "Package": DEFAULT_PACKAGE,
            "Site Code": site_codes,
            "Site Name": site_names,
            "User Template": "",
            "Extension Number": extension_numbers,
            "Phone Number": phone_numbers,
            "Outbound Caller ID": outbound_numbers,
            "Select Outbound Caller ID": DEFAULT_SELECT_OUTBOUND_CALLER_ID,
            "SMS": "",
            "International Dialing": intl_series,
            "Voicemail": voicemail_series,
            "Desk Phone 1's Brand": manufacturer,
            "Desk Phone 1's Model": model_lower,
            "Desk Phone 1's MAC Address": macs,
            "Activation Code": activation_codes,
            "_SiteToken": site_tokens,
        }
    )

    work = work[work["Email"] != ""]
    work = work[work["Site Code"] != ""]
    work = work.drop_duplicates(subset=["Email", "Extension Number"], keep="first")
    return work.reset_index(drop=True)


def _export_zoom_update_users(xlsx_path: Path) -> pd.DataFrame:
    """Read the User sheet and build the update-user frame."""
    email_col = COLS_USERS["email"]
    site_col = COLS_USERS.get("site_name", COLS_COMMON["site_name"])
    try:
        df, sheet_used = _read_sheet(
            xlsx_path,
            ZOOM_USERS_SHEET,
            required_columns=[email_col, site_col, "Site Code"],
        )
    except ValueError as exc:
        print(f"Zoom update users: {exc}. Skipping export.")
        return pd.DataFrame(columns=UPDATE_USER_COLUMNS + ["_SiteToken"])
    return build_update_users(df, sheet_used)


def build_update_common_area(
    df: pd.DataFrame, user_phone_macs: set[str], sheet_used: str | None = None
) -> pd.DataFrame:
    """Build the Zoom update common-area frame (with _SiteToken)."""
    _require_columns(df, COLS_DEVICES, "Zoom update common area", sheet_used)

    df = df.copy()
    extension_col = "Extension"
    phone_number_col = "Phone Number"
    outbound_col = "Outbound Caller ID"
    activation_code_col = "Activation Code"
    intl_col = "International Dialing"

    columns_to_clean = set(COLS_DEVICES.values()) | {
        extension_col,
        phone_number_col,
        outbound_col,
        activation_code_col,
        intl_col,
    }
    for col_name in columns_to_clean:
        if col_name in df.columns:
            df[col_name] = _clean_series(df[col_name])

    df = df[
        (df[COLS_DEVICES["description"]] != "")
        & (df[COLS_DEVICES["site_code"]] != "")
        & (df[COLS_DEVICES["site_name"]] != "")
    ].reset_index(drop=True)
    if df.empty:
        print("Zoom update common area: no rows with required fields.")
        return pd.DataFrame(columns=UPDATE_CA_COLUMNS + ["_SiteToken"])

    manu_model = df[COLS_DEVICES["phone_model"]].apply(_split_phone_model)
    manufacturer = manu_model.apply(lambda t: t[0])
    model_lower = manu_model.apply(lambda t: t[1])
    macs = df[COLS_DEVICES["mac"]].apply(_norm_mac)
    site_tokens = df.apply(
        lambda row: _build_site_token(
            row.get(COLS_DEVICES["site_name"], ""),
            row.get(COLS_DEVICES["site_abbrev"], ""),
        ),
        axis=1,
    )

    valid_mask = site_tokens != "UnknownSite"
    df = df.loc[valid_mask].reset_index(drop=True)
    if df.empty:
        print("Zoom update common area: no rows with usable site token.")
        return pd.DataFrame(columns=UPDATE_CA_COLUMNS + ["_SiteToken"])
    site_tokens = site_tokens.loc[valid_mask].reset_index(drop=True)
    manufacturer = manufacturer.loc[valid_mask].reset_index(drop=True)
    model_lower = model_lower.loc[valid_mask].reset_index(drop=True)
    macs = macs.loc[valid_mask].reset_index(drop=True)

    def series_or_blank(col_name: str, transform=None) -> pd.Series:
        series = df[col_name] if col_name in df.columns else pd.Series([""] * len(df))
        if transform:
            return series.apply(transform)
        return series

    extension_numbers = series_or_blank(extension_col, _last_n_digits)
    phone_numbers = series_or_blank(phone_number_col, _digits_only)
    outbound_numbers = series_or_blank(outbound_col, _digits_only)
    activation_codes = series_or_blank(activation_code_col)
    intl_series = series_or_blank(intl_col)
    site_codes = df[COLS_DEVICES["site_code"]].apply(_digits_only)

    work = pd.DataFrame(
        {
            "Display Name": df[COLS_DEVICES["description"]],
            "Package": DEFAULT_PACKAGE,
            "Site Name": df[COLS_DEVICES["site_name"]],
            "Site Code": site_codes,
            "Common Area Template": "",
            "Language": DEFAULT_LANGUAGE,
            "Department": "",
            "Cost Center": "",
            "Extension Number": extension_numbers,
            "Phone Number": phone_numbers,
            "Outbound Caller ID": outbound_numbers,
            "Select Outbound Caller ID": DEFAULT_SELECT_OUTBOUND_CALLER_ID,
            "International Dialing": intl_series,
            "Desk Phone 1's Brand": manufacturer,
            "Desk Phone 1's Model": model_lower,
            "Desk Phone 1's MAC Address": macs,
            "Activation Code": activation_codes,
            "_SiteToken": site_tokens,
        }
    )

    work = work[work["Display Name"] != ""]
    work = work[work["Site Code"] != ""]
    work = work[work["Desk Phone 1's MAC Address"] != ""]
    if user_phone_macs:
        work = work[~work["Desk Phone 1's MAC Address"].isin(user_phone_macs)]
    work = work.drop_duplicates(subset=["Desk Phone 1's MAC Address"], keep="first")
    return work.reset_index(drop=True)


def _export_zoom_update_common_area(
    xlsx_path: Path, user_phone_macs: set[str]
) -> pd.DataFrame:
    """Read the Phones sheet and build the update common-area frame."""
    try:
        df, sheet_used = _read_sheet(
            xlsx_path, ZOOM_DEVICES_SHEET, required_columns=list(COLS_DEVICES.values())
        )
    except ValueError as exc:
        print(f"Zoom update common area: {exc}. Skipping export.")
        return pd.DataFrame(columns=UPDATE_CA_COLUMNS + ["_SiteToken"])
    return build_update_common_area(df, user_phone_macs, sheet_used)


# ----------------------------
# Public entry for runner
# ----------------------------
def run_zoom(xlsx_path: Path, subsets: list[str] | None):
    """Entry point for all Zoom exports driven by ``run_vendor_exports``."""
    """
    Zoom exports runner (explicit buildsheet + headers).

    Subsets:
      zoom_users   -> <Site Name> users.csv (1-col: Email)
      zoom_devices -> <Site Name> devices.csv
      zoom_update  -> <Site Name> update users.csv
      zoom_ca      -> <Site Name> update ca.csv
      zoom_all     -> run all of the above
    """
    chosen = set(s.lower() for s in (subsets or []))
    if not chosen or "zoom_all" in chosen:
        chosen = {
            "zoom_users",
            "zoom_devices",
            "zoom_update",
            "zoom_ca",
            "zoom_user_phones",
            "zoom_common_area_phones",
        }

    if "zoom_users" in chosen:
        print("\n=== Zoom: users.csv ===")
        _export_zoom_users(xlsx_path)

    if "zoom_devices" in chosen:
        print("\n=== Zoom: devices.csv ===")
        _export_zoom_devices(xlsx_path)

    user_phone_df: pd.DataFrame | None = None

    def _user_phone_macs() -> set[str]:
        """Return (and cache) the set of user-phone MACs used to dedupe CA phones."""
        nonlocal user_phone_df
        if user_phone_df is None:
            user_phone_df = _export_zoom_user_phones(xlsx_path)
        if user_phone_df is not None and not user_phone_df.empty:
            return set(user_phone_df["Desk Phone 1's MAC Address"].tolist())
        return set()

    if "zoom_user_phones" in chosen:
        print("\n=== Zoom: user phones ===")
        user_phone_df = _export_zoom_user_phones(xlsx_path)
        write_import_files(
            _site_files(user_phone_df, USER_PHONE_COLUMNS, "ZoomUserPhones"), OUT_DIR
        )

    if "zoom_update" in chosen:
        print("\n=== Zoom: update users.csv ===")
        write_import_files(
            _site_files(
                _export_zoom_update_users(xlsx_path),
                UPDATE_USER_COLUMNS,
                "ZoomUpdateUsers",
            ),
            OUT_DIR,
        )

    if "zoom_ca" in chosen:
        print("\n=== Zoom: update ca.csv ===")
        write_import_files(
            _site_files(
                _export_zoom_update_common_area(xlsx_path, _user_phone_macs()),
                UPDATE_CA_COLUMNS,
                "ZoomUpdateCA",
            ),
            OUT_DIR,
        )

    if "zoom_common_area_phones" in chosen:
        print("\n=== Zoom: common area phones ===")
        write_import_files(
            _site_files(
                _export_zoom_common_area_phones(xlsx_path, _user_phone_macs()),
                COMMON_AREA_COLUMNS,
                "ZoomCommonAreaPhones",
            ),
            OUT_DIR,
        )
USER_PHONE_COLUMNS = [
    "Email",
    "First Name",
    "Last Name",
    "Package",
    "Site Code",
    "Site Name",
    "User Template",
    "Extension Number",
    "Phone Number",
    "Outbound Caller ID",
    "Select Outbound Caller ID",
    "SMS",
    "Desk Phone 1's Brand",
    "Desk Phone 1's Model",
    "Desk Phone 1's MAC Address",
]

UPDATE_USER_COLUMNS = [
    "Email",
    "First Name",
    "Last Name",
    "Package",
    "Site Code",
    "Site Name",
    "User Template",
    "Extension Number",
    "Phone Number",
    "Outbound Caller ID",
    "Select Outbound Caller ID",
    "SMS",
    "International Dialing",
    "Voicemail",
    "Desk Phone 1's Brand",
    "Desk Phone 1's Model",
    "Desk Phone 1's MAC Address",
    "Activation Code",
]

COMMON_AREA_COLUMNS = [
    "Display Name",
    "Package",
    "Site Name",
    "Site Code",
    "Common Area Template",
    "Language",
    "Department",
    "Cost Center",
    "Extension Number",
    "Phone Number",
    "Outbound Caller ID",
    "Select Outbound Caller ID",
    "Desk Phone 1's Brand",
    "Desk Phone 1's Model",
    "Desk Phone 1's MAC Address",
]

UPDATE_CA_COLUMNS = [
    "Display Name",
    "Package",
    "Site Name",
    "Site Code",
    "Common Area Template",
    "Language",
    "Department",
    "Cost Center",
    "Extension Number",
    "Phone Number",
    "Outbound Caller ID",
    "Select Outbound Caller ID",
    "International Dialing",
    "Desk Phone 1's Brand",
    "Desk Phone 1's Model",
    "Desk Phone 1's MAC Address",
    "Activation Code",
]

DEFAULT_PACKAGE = "US/CA Unlimited"
DEFAULT_LANGUAGE = "en-US"
DEFAULT_SELECT_OUTBOUND_CALLER_ID = "off"
