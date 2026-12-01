# buildsheet

Generate vendor-specific import CSVs (Cisco CUCM, Zoom) from discovery workbooks.

## Setup

```bash
cd ~/Development/projects/buildsheet
source .venv/bin/activate
```

(Dependencies are already installed in `.venv`; see `requirements.txt` / `pyproject.toml` if it needs recreating.)

## Running

```bash
python -m buildsheet -v cucm            # run all CUCM exports
python -m buildsheet -v zoom             # run all Zoom exports
python -m buildsheet -v cucm -s devices users   # only specific subsets
python -m buildsheet --list              # list all available subsets
```

Default input workbooks:
- CUCM -> `data/input/Verinext - Discovery Workbook.xlsx`
- Zoom -> `data/input/Verinext - Zoom Buildsheet.xlsx`

Override with `-x/--xlsx path/to.xlsx`. Use `--cos "COS Display Name"` to override the CUCM Unity Voicemail COS.

Outputs are written under `data/output/`.

## Tests

```bash
pytest
```
