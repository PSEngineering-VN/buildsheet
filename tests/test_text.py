import numpy as np
import pandas as pd

from buildsheet.text import (
    normalize_cell,
    clean_str_series,
    digits_only,
    only_letters,
    first_n_letters,
    last_n_digits,
    limit_len,
)


def test_normalize_cell_treats_markers_as_blank():
    for marker in ["", "nan", "NA", "n/a", "None", "null"]:
        assert normalize_cell(marker) == ""
    assert normalize_cell(np.nan) == ""
    assert normalize_cell("  hi  ") == "hi"
    assert normalize_cell(1234) == "1234"


def test_clean_str_series_maps_each_value():
    s = pd.Series(["  a ", "nan", "b"])
    assert list(clean_str_series(s)) == ["a", "", "b"]


def test_digits_only():
    assert digits_only("+1 (630) 555-1212") == "16305551212"
    assert digits_only(None) == ""
    assert digits_only(np.nan) == ""
    assert digits_only("abc") == ""


def test_only_and_first_letters():
    assert only_letters("O'Brien-2") == "OBrien"
    assert first_n_letters("Jonathan", 3) == "Jon"
    assert first_n_letters("", 3) == ""


def test_last_n_digits_handles_short_and_empty():
    assert last_n_digits("6305551212", 4) == "1212"
    assert last_n_digits("12", 4) == "12"  # shorter than n -> all digits
    assert last_n_digits("", 4) == ""
    assert last_n_digits("x123", 4) == "123"


def test_limit_len_guards_none():
    assert limit_len("abcdef", 3) == "abc"
    assert limit_len(None, 3) == ""
