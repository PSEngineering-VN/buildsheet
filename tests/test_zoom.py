"""In-memory tests for the pure Zoom transforms (plan_*/build_*).

Each takes an already-read+cleaned sheet frame and returns payloads/frames, so
grouping, dedup, and MAC handling are exercised without Excel or the filesystem.
"""

import pandas as pd

from buildsheet import export_zoom as z


def test_site_files_splits_by_token_and_drops_token_column():
    work = pd.DataFrame({"A": ["1", "2", "3"], "_SiteToken": ["ABQ", "ABQ", "PHX"]})
    files = z._site_files(work, ["A"], "ZoomX")
    assert sorted(f.filename for f in files) == ["ABQ-ZoomX.csv", "PHX-ZoomX.csv"]
    abq = next(f for f in files if f.filename == "ABQ-ZoomX.csv")
    assert abq.columns == ["A"]
    assert list(abq.rows["A"]) == ["1", "2"]
    assert "_SiteToken" not in abq.rows.columns


def test_plan_zoom_users_dedupes_case_insensitively_and_validates_email():
    df = pd.DataFrame(
        {
            "Email Address": ["a@x.com", "A@X.com", "notanemail", "c@y.com"],
            "Site": ["Site A", "Site A", "Site A", "Site B"],
            "Site Abbreviation": ["SA", "SA", "SA", "SB"],
        }
    )
    files = z.plan_zoom_users(df)
    assert sorted(f.filename for f in files) == ["SA-ZoomUsers.csv", "SB-ZoomUsers.csv"]
    sa = next(f for f in files if f.filename == "SA-ZoomUsers.csv")
    assert sa.columns == ["Email"]
    # duplicate collapsed (case-insensitive), 'notanemail' dropped by the regex
    assert list(sa.rows["Email"]) == ["a@x.com"]


def test_plan_zoom_devices_parses_model_and_groups_by_site():
    df = pd.DataFrame(
        {
            "Description": ["Lobby", "Desk"],
            "Site Abbreviation": ["ABQ", "ABQ"],
            "Site Code": ["100", "100"],
            "Site": ["Albuquerque", "Albuquerque"],
            "Phone Model": ["Poly VVX450", "Cisco 8841"],
            "Phone MAC Address": ["aa:bb:cc:dd:ee:01", "aa:bb:cc:dd:ee:02"],
        }
    )
    files = z.plan_zoom_devices(df)
    assert [f.filename for f in files] == ["ABQ-ZoomDevices.csv"]
    rows = files[0].rows
    assert files[0].columns == z.DEVICE_COLUMNS
    assert set(rows["Manufacturer"]) == {"Poly", "Cisco"}
    assert set(rows["Mac Address"]) == {"AABBCCDDEE01", "AABBCCDDEE02"}


def _device_frame():
    return pd.DataFrame(
        {
            "Description": ["CA1", "CA2"],
            "Site Abbreviation": ["ABQ", "ABQ"],
            "Site Code": ["100", "100"],
            "Site": ["Albuquerque", "Albuquerque"],
            "Phone Model": ["Poly VVX450", "Poly VVX450"],
            "Phone MAC Address": ["AA:BB:CC:00:00:01", "AA:BB:CC:00:00:02"],
        }
    )


def test_build_common_area_phones_excludes_user_phone_macs():
    ca = z.build_common_area_phones(_device_frame(), {"AABBCC000001"})
    assert list(ca["Desk Phone 1's MAC Address"]) == ["AABBCC000002"]
    assert "_SiteToken" in ca.columns


def test_build_common_area_phones_no_exclusions_keeps_all():
    ca = z.build_common_area_phones(_device_frame(), set())
    assert sorted(ca["Desk Phone 1's MAC Address"]) == ["AABBCC000001", "AABBCC000002"]


def test_build_user_phones_builds_expected_columns():
    df = pd.DataFrame(
        {
            "Email Address": ["a@x.com"],
            "First Name": ["Ada"],
            "Last Name": ["Lovelace"],
            "Site": ["Albuquerque"],
            "Site Abbreviation": ["ABQ"],
            "Site Code": ["100"],
            "Phone Number": ["6305551000"],
            "Phone MAC Address": ["AA:BB:CC:00:00:09"],
            "Phone Model": ["Poly VVX450"],
            "Extension": ["1000"],
        }
    )
    work = z.build_user_phones(df)
    assert len(work) == 1
    assert work.iloc[0]["Desk Phone 1's MAC Address"] == "AABBCC000009"
    assert work.iloc[0]["Email"] == "a@x.com"
    assert set(z.USER_PHONE_COLUMNS).issubset(work.columns)
