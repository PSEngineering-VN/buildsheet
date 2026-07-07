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

warnings.filterwarnings(
    "ignore",
    message="Data Validation extension is not supported and will be removed",
    category=UserWarning,
    module="openpyxl",
)

DEFAULT_XLSX = "data/input/Verinext - Zoom Buildsheet.xlsx"
OUT_DIR = Path("data/output/zoom")


EMPTY_MARKERS = {"", "nan", "none", "null", "na", "n/a"}


def _normalize_cell(value: object) -> str:
    if pd.isna(value):
        return ""
    text = str(value).strip()
    return "" if text.lower() in EMPTY_MARKERS else text


def _clean_series(series: pd.Series) -> pd.Series:
    if series.empty:
        return series
    return series.map(_normalize_cell)


def _drop_effectively_empty_rows(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    normalized = df.apply(lambda col: col.map(_normalize_cell))
    empty_mask = normalized.apply(lambda row: (row == "").all(), axis=1)
    return normalized.loc[~empty_mask].reset_index(drop=True)


def _sanitize_token(value: str) -> str:
    token = re.sub(r"[\\/:*?\"<>|]", "_", value or "")
    token = re.sub(r"\s+", "", token)
    return token or "Unknown"


def _build_site_token(site_name: str, site_abbrev: str | None = None) -> str:
    """Return a filesystem-safe token for grouping output files by site.

    The token prefers the site abbreviation, falling back to the site name when
    necessary. Characters that are unsafe for filenames are replaced and all
    whitespace removed.  When neither value is usable the token defaults to
    ``"UnknownSite"`` so downstream deduplication can still run.
    """
    candidate = site_abbrev or site_name
    token = _sanitize_token(candidate)
    if token == "Unknown" and site_abbrev and site_name:
        token = _sanitize_token(site_name)
    if token == "Unknown":
        token = "UnknownSite"
    return token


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


def _normalize_header_cell(x: str) -> str:
    """Normalise a candidate header cell into a single trimmed line of text."""
    if pd.isna(x):
        return ""
    s = str(x).replace("\n", " ").replace("\r", " ").strip()
    return " ".join(s.split())


def _resolve_sheet_name(names: list[str], desired: str) -> str:
    """Resolve ``desired`` against ``names`` using case- and substring-matching."""
    if desired in names:
        return desired
    desired_lower = desired.lower()
    for name in names:
        if name.lower() == desired_lower:
            return name
    for name in names:
        if desired_lower in name.lower():
            return name
    raise ValueError(
        f"Worksheet named '{desired}' not found. Available sheets: {names}"
    )


def _prepare_dataframe(raw: pd.DataFrame) -> pd.DataFrame:
    """Return a cleaned dataframe with detected headers and empty rows removed."""
    header_row_idx, best = None, -1
    for i in range(min(10, len(raw))):
        c = raw.iloc[i].notna().sum()
        if c > best:
            best, header_row_idx = c, i
    headers = raw.iloc[header_row_idx].apply(_normalize_header_cell).tolist()
    df = raw.iloc[header_row_idx + 1 :].reset_index(drop=True)
    df.columns = headers
    keep_cols = [c for c in df.columns if c and not c.startswith("Unnamed")]
    df = df.loc[:, keep_cols].dropna(how="all").reset_index(drop=True)
    df = _drop_effectively_empty_rows(df)
    return df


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
        resolved_name = _resolve_sheet_name(xl.sheet_names, sheet_name)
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


def _digits_only(x: str) -> str:
    """Strip any non-digit characters from ``x`` and return the remaining digits."""
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return ""
    return re.sub(r"\D", "", str(x))


def _norm_mac(x: str) -> str:
    """Return an uppercase hex-only representation of a MAC address value."""
    return re.sub(r"[^A-Fa-f0-9]", "", str(x) if pd.notna(x) else "").upper()


def _split_phone_model(s: str) -> tuple[str, str]:
    """Split a phone model string into ``(manufacturer, model)`` pieces."""
    tokens = re.split(r"\s+", str(s or "").strip())
    manufacturer = tokens[0] if tokens else ""
    model = tokens[1].lower() if len(tokens) > 1 else ""
    return manufacturer, model


def _last_n_digits(value: str, n: int = 4) -> str:
    """Return the last ``n`` digits from ``value`` (or ``""`` when absent)."""
    digits = _digits_only(value)
    return digits[-n:] if digits else ""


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
def _export_zoom_users(xlsx_path: Path):
    """Export per-site user email lists from the Zoom buildsheet."""
    email_col = COLS_USERS["email"]
    site_col = COLS_USERS.get("site_name", COLS_COMMON["site_name"])
    required = [email_col, site_col]
    try:
        df, sheet_used = _read_sheet(
            xlsx_path, ZOOM_USERS_SHEET, required_columns=required
        )
    except ValueError as exc:
        print(f"Zoom users: {exc}. Skipping export.")
        return

    # Columns to use (fall back to COLS_COMMON if not provided in COLS_USERS)
    site_abbrev_col = COLS_USERS.get("site_abbrev", COLS_COMMON.get("site_abbrev"))

    _require_columns(
        df, {"email": email_col, "site_name": site_col}, "Zoom users", sheet_used
    )

    df[email_col] = _clean_series(df[email_col])
    df[site_col] = _clean_series(df[site_col])
    if site_abbrev_col and site_abbrev_col in df.columns:
        df[site_abbrev_col] = _clean_series(df[site_abbrev_col])
    df = df[(df[email_col] != "") & (df[site_col] != "")].reset_index(drop=True)
    if df.empty:
        print("Zoom users: no rows with email + site name found. Nothing to export.")
        return

    OUT_DIR.mkdir(parents=True, exist_ok=True)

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
        print("Zoom users: no rows with usable site token. Nothing to export.")
        return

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

        out_path = OUT_DIR / f"{site_token_value}-ZoomUsers.csv"
        out_df.to_csv(out_path, index=False)
        print(f"Zoom users: wrote {len(out_df)} rows -> {out_path}")


# ----------------------------
# Zoom: devices.csv (<Site Name> devices.csv)
# ----------------------------
def _export_zoom_devices(xlsx_path: Path):
    """Export per-site device inventories from the `Phones` worksheet."""
    required_cols = list(COLS_DEVICES.values())
    try:
        df, sheet_used = _read_sheet(
            xlsx_path,
            ZOOM_DEVICES_SHEET,
            required_columns=required_cols,
        )
    except ValueError as exc:
        print(f"Zoom devices: {exc}. Skipping export.")
        return

    _require_columns(df, COLS_DEVICES, "Zoom devices", sheet_used)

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
        print("Zoom devices: no rows with required fields. Nothing to export.")
        return

    OUT_DIR.mkdir(parents=True, exist_ok=True)

    description = df[COLS_DEVICES["description"]]
    siteab = df[COLS_DEVICES["site_abbrev"]]
    sitecd = df[COLS_DEVICES["site_code"]]
    sitenm = df[COLS_DEVICES["site_name"]]
    pmod = df[COLS_DEVICES["phone_model"]]
    mac = df[COLS_DEVICES["mac"]].apply(_norm_mac)

    def split_phone_model(s: str) -> tuple[str, str]:
        toks = re.split(r"\s+", s.strip())
        manu = toks[0] if toks else ""
        mdl = toks[1].lower() if len(toks) > 1 else ""
        return manu, mdl

    manu_model = pmod.apply(split_phone_model)
    manufacturer = manu_model.apply(lambda t: t[0])
    model_lower = manu_model.apply(lambda t: t[1])

    site_token = df.apply(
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
            "_SiteToken": site_token,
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

    if work.empty:
        print("Zoom devices: no valid device rows after cleanup. Nothing to export.")
        return

    # Emit one file per site
    for site_token_value, group in work.groupby(work["_SiteToken"]):
        out = group.drop(columns=["_SiteToken"])
        cols_order = [
            "Display Name",
            "Description",
            "Mac Address",
            "Manufacturer",
            "Model",
            "Provision Template",
            "Site Code",
        ]
        out = out.reindex(columns=cols_order)
        out_path = OUT_DIR / f"{site_token_value}-ZoomDevices.csv"
        out.to_csv(out_path, index=False)
        print(f"Zoom devices: wrote {len(out)} rows -> {out_path}")


def _export_zoom_user_phones(xlsx_path: Path) -> pd.DataFrame:
    """Build a consolidated dataframe describing user-owned desk phones."""
    email_col = COLS_USERS["email"]
    site_col = COLS_USERS.get("site_name", COLS_COMMON["site_name"])
    first_col = "First Name"
    last_col = "Last Name"
    site_code_col = "Site Code"
    phone_col = "Phone Number"
    mac_col = "Phone MAC Address"
    phone_model_col = "Phone Model"
    site_abbrev_col = COLS_USERS.get("site_abbrev", COLS_COMMON.get("site_abbrev"))
    required = [email_col, first_col, last_col, site_col, site_code_col, phone_col, mac_col, phone_model_col]
    if site_abbrev_col:
        required.append(site_abbrev_col)

    try:
        df, sheet_used = _read_sheet(xlsx_path, ZOOM_USERS_SHEET, required_columns=required)
    except ValueError as exc:
        print(f"Zoom user phones: {exc}. Skipping export.")
        return pd.DataFrame(columns=USER_PHONE_COLUMNS + ["_SiteToken"])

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


def _export_zoom_common_area_phones(xlsx_path: Path, user_phone_macs: set[str]) -> pd.DataFrame:
    """Build a dataframe of common-area phones, removing MACs in ``user_phone_macs``."""
    required_cols = list(COLS_DEVICES.values())
    try:
        df, sheet_used = _read_sheet(
            xlsx_path,
            ZOOM_DEVICES_SHEET,
            required_columns=required_cols,
        )
    except ValueError as exc:
        print(f"Zoom common area phones: {exc}. Skipping export.")
        return pd.DataFrame(columns=COMMON_AREA_COLUMNS + ["_SiteToken"])

    _require_columns(df, COLS_DEVICES, "Zoom common area phones", sheet_used)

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


def _export_zoom_update_users(xlsx_path: Path) -> pd.DataFrame:
    """Build a dataframe for Zoom's update user import template."""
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

    required = [email_col, site_col, site_code_col]
    try:
        df, sheet_used = _read_sheet(
            xlsx_path, ZOOM_USERS_SHEET, required_columns=required
        )
    except ValueError as exc:
        print(f"Zoom update users: {exc}. Skipping export.")
        return pd.DataFrame(columns=UPDATE_USER_COLUMNS + ["_SiteToken"])

    _require_columns(
        df,
        {"email": email_col, "site_name": site_col, "site_code": site_code_col},
        "Zoom update users",
        sheet_used,
    )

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


def _export_zoom_update_common_area(
    xlsx_path: Path, user_phone_macs: set[str]
) -> pd.DataFrame:
    """Build a dataframe for Zoom's update common-area import template."""
    required_cols = list(COLS_DEVICES.values())
    try:
        df, sheet_used = _read_sheet(
            xlsx_path,
            ZOOM_DEVICES_SHEET,
            required_columns=required_cols,
        )
    except ValueError as exc:
        print(f"Zoom update common area: {exc}. Skipping export.")
        return pd.DataFrame(columns=UPDATE_CA_COLUMNS + ["_SiteToken"])

    _require_columns(df, COLS_DEVICES, "Zoom update common area", sheet_used)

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

    if "zoom_user_phones" in chosen:
        print("\n=== Zoom: user phones ===")
        user_phone_df = _export_zoom_user_phones(xlsx_path)
        if not user_phone_df.empty:
            OUT_DIR.mkdir(parents=True, exist_ok=True)
            total_rows = 0
            for site_token_value, group in user_phone_df.groupby("_SiteToken"):
                out = group.drop(columns=["_SiteToken"])
                out = out.reindex(columns=USER_PHONE_COLUMNS)
                if out.empty:
                    continue
                out_path = OUT_DIR / f"{site_token_value}-ZoomUserPhones.csv"
                out.to_csv(out_path, index=False)
                rows = len(out)
                total_rows += rows
                print(f"Zoom user phones: wrote {rows} rows -> {out_path}")
            if total_rows == 0:
                print("Zoom user phones: no data written.")
        else:
            print("Zoom user phones: no data written.")

    if "zoom_update" in chosen:
        print("\n=== Zoom: update users.csv ===")
        update_users_df = _export_zoom_update_users(xlsx_path)
        if not update_users_df.empty:
            OUT_DIR.mkdir(parents=True, exist_ok=True)
            total_rows = 0
            for site_token_value, group in update_users_df.groupby("_SiteToken"):
                out = group.drop(columns=["_SiteToken"]).reindex(columns=UPDATE_USER_COLUMNS)
                if out.empty:
                    continue
                out_path = OUT_DIR / f"{site_token_value}-ZoomUpdateUsers.csv"
                out.to_csv(out_path, index=False)
                rows = len(out)
                total_rows += rows
                print(f"Zoom update users: wrote {rows} rows -> {out_path}")
            if total_rows == 0:
                print("Zoom update users: no data written.")
        else:
            print("Zoom update users: no data written.")

    if "zoom_ca" in chosen:
        print("\n=== Zoom: update ca.csv ===")
        if user_phone_df is None:
            user_phone_df = _export_zoom_user_phones(xlsx_path)
        user_macs = (
            set(user_phone_df["Desk Phone 1's MAC Address"].tolist())
            if user_phone_df is not None and not user_phone_df.empty
            else set()
        )
        update_ca_df = _export_zoom_update_common_area(xlsx_path, user_macs)
        if not update_ca_df.empty:
            OUT_DIR.mkdir(parents=True, exist_ok=True)
            total_rows = 0
            for site_token_value, group in update_ca_df.groupby("_SiteToken"):
                out = group.drop(columns=["_SiteToken"]).reindex(columns=UPDATE_CA_COLUMNS)
                if out.empty:
                    continue
                out_path = OUT_DIR / f"{site_token_value}-ZoomUpdateCA.csv"
                out.to_csv(out_path, index=False)
                rows = len(out)
                total_rows += rows
                print(f"Zoom update common area: wrote {rows} rows -> {out_path}")
            if total_rows == 0:
                print("Zoom update common area: no data written.")
        else:
            print("Zoom update common area: no data written.")

    if "zoom_common_area_phones" in chosen:
        print("\n=== Zoom: common area phones ===")
        if user_phone_df is None:
            user_phone_df = _export_zoom_user_phones(xlsx_path)
        user_macs = set(user_phone_df["Desk Phone 1's MAC Address"].tolist()) if user_phone_df is not None and not user_phone_df.empty else set()
        common_area_df = _export_zoom_common_area_phones(xlsx_path, user_macs)
        if not common_area_df.empty:
            OUT_DIR.mkdir(parents=True, exist_ok=True)
            total_rows = 0
            for site_token_value, group in common_area_df.groupby("_SiteToken"):
                out = group.drop(columns=["_SiteToken"])
                out = out.reindex(columns=COMMON_AREA_COLUMNS)
                if out.empty:
                    continue
                out_path = OUT_DIR / f"{site_token_value}-ZoomCommonAreaPhones.csv"
                out.to_csv(out_path, index=False)
                rows = len(out)
                total_rows += rows
                print(f"Zoom common area phones: wrote {rows} rows -> {out_path}")
            if total_rows == 0:
                print("Zoom common area phones: no data written.")
        else:
            print("Zoom common area phones: no data written.")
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
