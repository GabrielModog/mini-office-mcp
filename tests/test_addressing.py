import pytest

from mini_office_mcp.core.addressing import column_index, column_letter, parse_cell, parse_range
from mini_office_mcp.core.errors import InvalidReferenceError
from mini_office_mcp.core.values import as_number, matches, to_json_value, values_equal


@pytest.mark.parametrize(("letters", "index"), [("A", 1), ("Z", 26), ("AA", 27), ("AZ", 52), ("XFD", 16384)])
def test_column_roundtrip(letters, index):
    assert column_index(letters) == index
    assert column_letter(index) == letters
    assert column_index(letters.lower()) == index


def test_parse_cell_and_range():
    assert parse_cell("$B$3").row == 3
    assert parse_cell("b3").column == 2
    rng = parse_range("C5:A1")
    assert rng.a1 == "A1:C5"
    assert parse_range("B2").a1 == "B2:B2"


@pytest.mark.parametrize("bad", ["", "3B", "A0", "XFE1", "A1:B2:C3"])
def test_invalid_refs(bad):
    with pytest.raises(InvalidReferenceError):
        parse_range(bad)


def test_values():
    assert to_json_value(5.0) == 5
    assert as_number("10,5") == 10.5
    assert as_number("abc") is None
    assert as_number(True) is None
    assert values_equal(5, "5.0")
    assert not values_equal("Apple", "apple")
    assert values_equal("Apple", "apple", case_sensitive=False)
    assert values_equal(None, "")
    assert matches("Banana split", "split", "contains")
    assert matches("ABC-123", r"\d{3}", "regex")
