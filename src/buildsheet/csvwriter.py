"""Per-site output: filename tokens and CSV emission.

Every exporter writes one CSV per site named ``<SiteToken>-<Suffix>.csv`` in a
fixed column order. This module owns that convention — the filesystem-safe site
token (preferring the site abbreviation, falling back to the site name) and the
reindex-then-write step — so the contract with the downstream import tools lives
in one place instead of being re-derived in every exporter.
"""

from __future__ import annotations

import re
from pathlib import Path

import pandas as pd

from .text import clean_str_series

_UNSAFE = r"[\\/:*?\"<>|]"


def sanitize_token(value: str) -> str:
    """Return a filesystem-safe token: unsafe chars -> ``_``, whitespace removed."""
    token = re.sub(_UNSAFE, "_", value or "")
    return re.sub(r"\s+", "", token)


def site_token(site_name: str, site_abbrev: str | None = None) -> str:
    """Token grouping outputs by site; prefers the abbreviation, falls back to the name."""
    candidate = site_abbrev or site_name
    token = sanitize_token(candidate)
    if not token and site_abbrev and site_name:
        token = sanitize_token(site_name)
    return token or "UnknownSite"


def site_abbrev_from_group(group: pd.DataFrame, column: str = "Site Abbrev.") -> str:
    """Return the first non-empty site abbreviation in ``group`` (or ``""``)."""
    if column in group.columns:
        abbrevs = clean_str_series(group[column])
        non_empty = abbrevs[abbrevs != ""]
        if not non_empty.empty:
            return non_empty.iloc[0]
    return ""


def write_csv(df: pd.DataFrame, path: Path, columns: list[str]) -> int:
    """Write ``df`` to ``path`` in ``columns`` order; return the number of rows."""
    df = df.reindex(columns=columns)
    df.to_csv(path, index=False)
    return len(df)
