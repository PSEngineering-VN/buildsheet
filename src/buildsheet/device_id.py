"""Cisco device identity rules (the CSF/SEP naming convention).

Two related-but-distinct values are derived from a Station Review row:

* the device **name** used in the ``CONTROLLED DEVICE``/``DEVICE`` columns, and
* the value written to the device-import ``MAC ADDRESS`` column.

For softphones both are the same ``CSF`` identity. For physical phones the device
name is ``SEP`` + the 12-hex MAC, while the MAC ADDRESS column carries the raw hex
(capped at 15 characters — see the ``mac_address_field`` note). Keeping the rule in
one module makes those two lengths impossible to drift apart.
"""

from __future__ import annotations

import re

from .text import first_n_letters, only_letters


def _is_softphone(phone_model: str) -> bool:
    return (phone_model or "").strip().lower() == "softphone"


def softphone_id(first: str, last: str) -> str:
    """``CSF`` + first 3 letters of the first name + last name, upper, max 15."""
    return ("CSF" + first_n_letters(first, 3) + only_letters(last)).upper()[:15]


def controlled_device_name(
    phone_model: str, first: str, last: str, mac_input: str
) -> str:
    """Device name linked to a user: ``CSF…`` for softphones, else ``SEP`` + 12-hex MAC."""
    if _is_softphone(phone_model):
        return softphone_id(first, last)
    mac_hex = re.sub(r"[^A-Fa-f0-9]", "", mac_input or "").upper()[:12]
    return "SEP" + mac_hex


def mac_address_field(
    phone_model: str, first: str, last: str, mac_input: str
) -> str:
    """Value for the device-import ``MAC ADDRESS`` column.

    Softphones use the ``CSF`` identity; physical phones use the raw hex MAC.
    The hex is capped at 15 characters (a real MAC is 12 hex) to match the
    established import behaviour.
    """
    if _is_softphone(phone_model):
        return softphone_id(first, last)
    return re.sub(r"[^A-Fa-f0-9]", "", mac_input or "").upper()[:15]
