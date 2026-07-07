from buildsheet.device_id import (
    softphone_id,
    controlled_device_name,
    mac_address_field,
)


def test_softphone_id_is_csf_first3_plus_last_uppercased_capped():
    assert softphone_id("Jonathan", "Smith") == "CSFJONSMITH"
    # capped at 15 characters
    assert softphone_id("Alexander", "Wolfeschlegelstein") == "CSFALEWOLFESCHL"
    assert len(softphone_id("Alexander", "Wolfeschlegelstein")) == 15


def test_controlled_device_name_softphone_vs_physical():
    assert controlled_device_name("Softphone", "Jon", "Smith", "") == "CSFJONSMITH"
    # physical phone -> SEP + 12 hex, delimiters stripped
    assert (
        controlled_device_name("8841", "Jon", "Smith", "AA:BB:CC:DD:EE:FF")
        == "SEPAABBCCDDEEFF"
    )
    assert len(controlled_device_name("8841", "J", "S", "AA:BB:CC:DD:EE:FF")) == 15


def test_controlled_device_name_caps_mac_at_12_hex():
    # even an over-long hex string yields SEP + only 12 hex chars
    name = controlled_device_name("8841", "J", "S", "AABBCCDDEEFF99")
    assert name == "SEPAABBCCDDEEFF"


def test_mac_address_field_softphone_vs_physical():
    assert mac_address_field("Softphone", "Jon", "Smith", "") == "CSFJONSMITH"
    # physical -> raw hex uppercased, capped at 15 (documented behaviour)
    assert mac_address_field("8841", "J", "S", "aa:bb:cc:dd:ee:ff") == "AABBCCDDEEFF"


def test_mac_field_and_device_name_length_caps_differ():
    """The MAC ADDRESS field allows 15 hex; the device NAME caps at SEP+12."""
    long_mac = "AABBCCDDEEFF112233"
    assert mac_address_field("8841", "J", "S", long_mac) == "AABBCCDDEEFF112"  # 15
    assert controlled_device_name("8841", "J", "S", long_mac) == "SEPAABBCCDDEEFF"  # SEP+12
