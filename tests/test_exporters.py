"""In-memory tests for the pure exporter transforms (plan_*).

These exercise grouping, filename derivation, and row building without touching
Excel or the filesystem — the seam candidate 5 was about.
"""

import pandas as pd
import pytest

from buildsheet.export_cucm_users import plan_users, USER_COLUMNS
from buildsheet.export_cucm_devices import plan_devices, DEVICE_IMPORT_COLUMNS
from buildsheet.export_cucm_softphone import plan_softphones
from buildsheet.export_cucm_line_appear import plan_line_appear
from buildsheet.export_unity_voicemail import plan_unity_voicemail


def _row(**overrides):
    base = {
        "First Name": "Ada",
        "Last Name": "Lovelace",
        "AD Username": "alovelace",
        "Group/Site Name": "Site A",
        "Site Abbrev.": "SA",
        "Phone Model": "8841",
        "Phone MAC Address": "AA:BB:CC:DD:EE:FF",
        "Directory Number / Extension": "1000",
        "DID": "6305551000",
        "Outbound Caller ID": "",
        "Dialing Permissions": "",
        "External Phone Number Mask": "",
        "External Mask": "",
        "Voicemail (Y/N)": "Y",
    }
    base.update(overrides)
    return base


def _frame(rows):
    return pd.DataFrame(rows)


def test_plan_users_one_file_per_site():
    df = _frame([
        _row(),
        _row(**{"First Name": "Alan", "Last Name": "Turing",
                "AD Username": "aturing", "Group/Site Name": "Site B",
                "Site Abbrev.": "SB"}),
    ])
    files = plan_users(df)
    names = sorted(f.filename for f in files)
    assert names == ["SA-UserImport.csv", "SB-UserImport.csv"]
    fa = next(f for f in files if f.filename == "SA-UserImport.csv")
    assert fa.columns == USER_COLUMNS
    assert fa.rows.iloc[0]["USER ID"] == "alovelace"
    # physical phone -> SEP + 12-hex device name
    assert fa.rows.iloc[0]["CONTROLLED DEVICE 1"] == "SEPAABBCCDDEEFF"
    assert fa.rows.iloc[0]["PRIMARY EXTENSION"] == "6305551000 in DN-PT"


def test_plan_users_skips_blank_ad_username():
    df = _frame([_row(**{"AD Username": ""})])
    assert plan_users(df) == []


def test_plan_devices_groups_by_site_and_model_with_vm_partition():
    df = _frame([
        _row(),  # 8841, VM=Y
        _row(**{"Phone Model": "8841", "Voicemail (Y/N)": "N",
                "AD Username": "u2", "Directory Number / Extension": "1001"}),
        _row(**{"Phone Model": "Softphone", "AD Username": "u3"}),
    ])
    files = {f.filename for f in plan_devices(df)}
    # VM=Y and VM=N split the 8841 group; softphone is its own model
    assert "SA-8841DeviceImport.csv" in files
    assert "SA-8841NoVMDeviceImport.csv" in files
    assert "SA-SoftphoneDeviceImport.csv" in files
    any_file = next(iter(plan_devices(df)))
    assert any_file.columns == DEVICE_IMPORT_COLUMNS


def test_plan_devices_vm_partition_accepts_yes_no_spelling():
    df = _frame([
        _row(**{"Voicemail (Y/N)": "Yes"}),
        _row(**{"Voicemail (Y/N)": "No", "AD Username": "u2",
                "Directory Number / Extension": "1001"}),
    ])
    files = {f.filename: f for f in plan_devices(df)}
    assert "SA-8841DeviceImport.csv" in files
    assert "SA-8841NoVMDeviceImport.csv" in files
    assert len(files["SA-8841DeviceImport.csv"].rows) == 1
    assert len(files["SA-8841NoVMDeviceImport.csv"].rows) == 1


def test_plan_softphones_only_softphone_rows():
    df = _frame([
        _row(**{"Phone Model": "8841"}),
        _row(**{"Phone Model": "Softphone", "First Name": "Grace",
                "Last Name": "Hopper", "AD Username": "ghopper"}),
    ])
    files = plan_softphones(df)
    assert [f.filename for f in files] == ["SA-SoftphoneDeviceImport.csv"]
    # softphone device name is the CSF identity
    assert files[0].rows.iloc[0]["MAC ADDRESS"] == "CSFGRAHOPPER"


def test_plan_line_appear_requires_ad_did_and_device():
    df = _frame([
        _row(),
        _row(**{"AD Username": "", "First Name": "x"}),  # dropped (no AD user)
    ])
    files = plan_line_appear(df)
    assert [f.filename for f in files] == ["SA-LineAppearImport.csv"]
    assert len(files[0].rows) == 1


def test_plan_unity_voicemail_keeps_duplicates_and_emits_ldap():
    df = _frame([
        _row(),  # alovelace, VM=Y
        _row(),  # duplicate alias -> kept, flagged via warning
        _row(**{"AD Username": "", "First Name": "Site", "Last Name": "Phone"}),
        # no AD Username -> blank EmailAddress, excluded from LDAP only
        _row(**{"Voicemail (Y/N)": "N", "AD Username": "novm"}),  # excluded
    ])
    files = plan_unity_voicemail(df)
    names = sorted(f.filename for f in files)
    assert names == ["SA-UnityVoicemailImport.csv", "SA-UnityVoicemailLDAP.csv"]
    main = next(f for f in files if f.filename.endswith("Import.csv"))
    assert len(main.rows) == 3  # duplicate alias kept, not dropped
    ldap = next(f for f in files if f.filename.endswith("LDAP.csv"))
    assert list(ldap.rows.columns) == ["alias", "LdapCcmUserId"]
    assert list(ldap.rows["alias"]) == ["alovelace", "alovelace"]  # no-email row excluded


def test_plan_functions_handle_empty_frame():
    empty = pd.DataFrame(columns=["Group/Site Name", "Phone Model", "AD Username",
                                   "Voicemail (Y/N)"])
    assert plan_users(empty) == []
    assert plan_devices(empty) == []
    assert plan_softphones(empty) == []
    assert plan_unity_voicemail(empty) == []
