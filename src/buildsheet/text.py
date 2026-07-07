"""Cell- and string-normalisation primitives shared across all exporters.

These are the small, pure building blocks used to turn messy spreadsheet cells
into the clean strings the vendor import templates expect. They intentionally
have no knowledge of any particular vendor, sheet, or column.
"""

from __future__ import annotations

import re

import pandas as pd

# Values that should be treated as "blank" once lower-cased and stripped.
EMPTY_MARKERS = {"", "nan", "none", "null", "na", "n/a"}


def normalize_cell(value: object) -> str:
    """Return a trimmed string for ``value`` or ``""`` for configured empties."""
    if pd.isna(value):
        return ""
    text = str(value).strip()
    return "" if text.lower() in EMPTY_MARKERS else text


def clean_str_series(series: pd.Series) -> pd.Series:
    """Apply :func:`normalize_cell` across a pandas ``Series``."""
    if series.empty:
        return series
    return series.map(normalize_cell)


def digits_only(s: object) -> str:
    """Return just the digits from ``s`` (or ``""`` when no digits present)."""
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ""
    return re.sub(r"\D", "", str(s))


def only_letters(s: str) -> str:
    """Return ``s`` with all non-letter characters removed."""
    return re.sub(r"[^A-Za-z]", "", s or "")


def first_n_letters(s: str, n: int) -> str:
    """Return the first ``n`` alphabetic characters from ``s``."""
    return only_letters(s)[:n]


def last_n_digits(s: object, n: int = 4) -> str:
    """Return the last ``n`` digits from ``s``."""
    d = digits_only(s)
    return d[-n:] if len(d) >= n else d


def limit_len(s: str, n: int) -> str:
    """Truncate ``s`` to ``n`` characters, guarding against ``None``."""
    s = s or ""
    return s[:n]
