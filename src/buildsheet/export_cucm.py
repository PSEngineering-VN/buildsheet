"""Unified CUCM export orchestrator.

This module re-exports the individual CUCM exporter functions and provides a
``run_cucm`` helper that mirrors :mod:`export_zoom.run_zoom`.  Existing scripts
(`export_cucm_devices.py`, etc.) remain available for direct invocation, but new
code can import from this module for a consolidated interface.
"""

from __future__ import annotations

from pathlib import Path
from typing import Callable, Iterable

from .export_cucm_devices import export_devices
from .export_cucm_softphone import export_softphones
from .export_cucm_nonsoftphone import export_non_softphones
from .export_cucm_users import export_users
from .export_cucm_line_appear import export_line_appear
from .export_unity_voicemail import export_unity_voicemail

CUCM_DEFAULT_XLSX = Path("data/input/Verinext - Discovery Workbook.xlsx")
OUTPUT_ROOT = Path("data/output/cisco_call_manager")

CUCM_SUBSETS = {
    "devices": "CUCM Device Import (per site + phone model)",
    "softphones": "CUCM Softphone Device Import (per site)",
    "nonsoftphones": "CUCM Non-Softphone Device Import",
    "users": "CUCM User Import (per site)",
    "line": "CUCM Line Appearance Import (per site)",
    "unity": "Unity Voicemail Import (per site; dedup by Alias)",
    "all": "Run all CUCM exports (devices, softphones, non-softphones, users, line, unity)",
}


def run_cucm(
    xlsx_path: Path,
    subsets: Iterable[str] | None = None,
    *,
    unity_cos: str | None = None,
) -> None:
    """Execute the requested CUCM export subsets."""
    chosen = {subset.lower() for subset in (subsets or [])} or {"all"}

    if "all" in chosen:
        chosen = {"devices", "softphones", "nonsoftphones", "users", "line", "unity"}

    def _run(label: str, func: Callable[[Path], None]) -> None:
        print(f"\n=== CUCM: {label} ===")
        func(xlsx_path)

    if "devices" in chosen:
        _run("Device Import", export_devices)

    if "softphones" in chosen:
        _run("Softphone Device Import", export_softphones)

    if "nonsoftphones" in chosen:
        _run("Non-softphone Device Import", export_non_softphones)

    if "users" in chosen:
        _run("User Import", export_users)

    if "line" in chosen:
        _run("Line Appearance Import", export_line_appear)

    if "unity" in chosen:
        print("\n=== CUCM: Unity Voicemail Import ===")
        if unity_cos:
            export_unity_voicemail(xlsx_path, unity_cos)
        else:
            export_unity_voicemail(xlsx_path)


__all__ = [
    "CUCM_DEFAULT_XLSX",
    "OUTPUT_ROOT",
    "CUCM_SUBSETS",
    "run_cucm",
    "export_devices",
    "export_softphones",
    "export_non_softphones",
    "export_users",
    "export_line_appear",
    "export_unity_voicemail",
]
