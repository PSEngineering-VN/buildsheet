"""CLI orchestration for exporting vendor-specific CSVs from buildsheets.

The command-line entry point allows running Cisco CUCM exports, Zoom exports,
or both, with vendor-specific subsets and sensible default spreadsheet paths.
Use ``python src/run_vendor_exports.py --help`` for end-user documentation.
"""

from __future__ import annotations
from pathlib import Path
import argparse
import sys

# CUCM exporters
from export_cucm import (
    CUCM_DEFAULT_XLSX,
    CUCM_SUBSETS,
    run_cucm as cucm_run,
)

# Zoom runner (handles its own subsets)
from export_zoom import run_zoom as zoom_run, DEFAULT_XLSX as ZOOM_DEFAULT_XLSX

SUBSETS = {
    **CUCM_SUBSETS,
    # Zoom subsets (handled inside export_zoom.py)
    "zoom_users": "Zoom: <Site Name> users.csv (list of user emails)",
    "zoom_devices": "Zoom: <Site Name> devices.csv",
    "zoom_update": "Zoom: <Site Name> update users.csv",
    "zoom_ca": "Zoom: <Site Name> update ca.csv (common area)",
    "zoom_user_phones": "Zoom: consolidated user phone import list",
    "zoom_common_area_phones": "Zoom: consolidated common area phone import list",
    "zoom_all": "Run all Zoom exports (users, devices, user phones, common area phones)",
}
def main():
    """Parse CLI arguments and dispatch to the requested vendor exports."""
    parser = argparse.ArgumentParser(
        prog="run_vendor_exports.py",
        description=(
            "Generate vendor-specific CSV outputs from your buildsheet.\n\n"
            "Examples:\n"
            "  python src/run_vendor_exports.py -v cucm                      # run all CUCM exports\n"
            "  python src/run_vendor_exports.py -v cucm -s devices users     # only Devices + Users\n"
            "  python src/run_vendor_exports.py -v cucm --xlsx path/to.xlsx  # use a different workbook\n"
            '  python src/run_vendor_exports.py -v cucm --cos "Voice Mail User COS EMEA"\n'
            "  python src/run_vendor_exports.py -v zoom -s zoom_devices      # run Zoom devices only\n"
            "  python src/run_vendor_exports.py -v zoom -s zoom_all          # run all Zoom exports\n"
        ),
        formatter_class=argparse.RawTextHelpFormatter,
    )

    parser.add_argument(
        "--vendor",
        "-v",
        choices=["cucm", "zoom"],
        required=True,
        help="Vendor to export.",
    )
    parser.add_argument(
        "--xlsx",
        "-x",
        default=None,
        help=(
            "Path to the Excel workbook. Defaults: "
            "CUCM -> data/input/Verinext - Discovery Workbook.xlsx, "
            "Zoom -> data/input/Verinext - Zoom Buildsheet.xlsx"
        ),
    )
    parser.add_argument(
        "--subset",
        "-s",
        nargs="+",
        choices=list(SUBSETS.keys()),
        help=(
            "Which export(s) to run. Choices:\n"
            "  devices  - {devices}\n"
            "  users    - {users}\n"
            "  line     - {line}\n"
            "  unity    - {unity}\n"
            "  all      - {all}\n"
            "  zoom_users   - {zoom_users}\n"
            "  zoom_devices - {zoom_devices}\n"
            "  zoom_update  - {zoom_update}\n"
            "  zoom_ca      - {zoom_ca}\n"
            "  zoom_all     - {zoom_all}\n"
            "If omitted, defaults to 'all' for CUCM or 'zoom_all' for Zoom."
        ).format(**SUBSETS),
    )
    parser.add_argument(
        "--cos",
        default=None,
        help="CUCM Unity Voicemail COS Display Name override (optional).",
    )
    parser.add_argument(
        "--list", action="store_true", help="List available subsets and exit."
    )

    args = parser.parse_args()

    if args.list:
        print("\nAvailable subsets:")
        for k, v in SUBSETS.items():
            print(f"  {k:<12} - {v}")
        sys.exit(0)

    if args.xlsx:
        xlsx_path = Path(args.xlsx).expanduser().resolve()
    elif args.vendor == "cucm":
        xlsx_path = Path(CUCM_DEFAULT_XLSX).resolve()
    else:  # args.vendor == "zoom"
        xlsx_path = Path(ZOOM_DEFAULT_XLSX).resolve()

    if not xlsx_path.exists():
        print(f"Error: file not found: {xlsx_path}")
        sys.exit(2)

    if args.vendor == "cucm":
        cucm_run(xlsx_path, args.subset, unity_cos=args.cos)
    elif args.vendor == "zoom":
        # Zoom module internally handles its own subset names
        zoom_run(xlsx_path, args.subset)
    else:
        print(f"Vendor not implemented: {args.vendor}")
        sys.exit(3)


if __name__ == "__main__":
    main()
