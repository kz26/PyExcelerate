from unittest.mock import patch

import pytest

from ..Range import Range, COORD2COLUMN
from ..Workbook import Workbook


def test_column_maps_generation():
    # assert on some elements of the list of columns
    assert COORD2COLUMN[1] == "A"
    assert COORD2COLUMN[:6] == ["", "A", "B", "C", "D", "E"]
    assert COORD2COLUMN[-6:] == ["ZZU", "ZZV", "ZZW", "ZZX", "ZZY", "ZZZ"]
    # ensure the list is sorted (by comparing the left pad string ('A' -> '  A', 'BZ' -> ' BZ', ...)
    cols_padded = [col.rjust(3) for col in COORD2COLUMN]
    assert sorted(cols_padded) == cols_padded, cols_padded
    # ensure uniqueness of elements
    assert len(set(COORD2COLUMN)) == len(COORD2COLUMN)


def test__string_to_coordinate():
    stc = Range.string_to_coordinate
    assert stc("A1") == (1, 1)
    assert stc("A2") == (2, 1)
    assert stc("A3") == (3, 1)
    assert stc("Z1") == (1, 26)
    assert stc("B10") == (10, 2)
    assert stc("B24") == (24, 2)
    assert stc("B39") == (39, 2)
    assert stc("AA1") == (1, 27)
    assert stc("AB1") == (1, 28)
    assert stc("XFD") == 16384


def test__coordinate_to_string():
    cts = Range.coordinate_to_string
    assert cts((1, 1)) == "A1"
    assert cts((2, 1)) == "A2"
    assert cts((3, 1)) == "A3"
    assert cts((1, 26)) == "Z1"
    assert cts((1, 2)) == "B1"
    assert cts((10, 2)) == "B10"
    assert cts((24, 2)) == "B24"
    assert cts((39, 2)) == "B39"
    assert cts((1, 27)) == "AA1"
    assert cts((1, 28)) == "AB1"
    assert cts((1, float("inf"))) == "IV1"


def test_merge():
    wb = Workbook()
    ws = wb.new_sheet("Test")
    r1 = Range("A1", "A5", ws)
    r1.merge()
    r2 = Range("B1", "B5", ws)
    r2.merge()
    assert len(ws.merges) == 2


def test_merge_skips_overlap_checks_for_one_range_only():
    ws = Workbook().new_sheet("Test")
    first = ws.range("A1", "A5")
    second = ws.range("B1", "B5")
    first.merge()
    with patch.object(Range, "intersects") as intersects:
        second.merge(validate=False)
        intersects.assert_not_called()

    with pytest.raises(Exception, match="Invalid merge, intersects existing"):
        ws.range("B5", "C5").merge()
    assert ws.merges == [first, second]


def test_horizontal_intersection():
    wb = Workbook()
    ws = wb.new_sheet("Test")
    r1 = Range("A1", "A3", ws)
    r2 = Range("A2", "A4", ws)
    assert r1.intersects(r2) == True
    assert r1.intersection(r2) == Range("A2", "A3", ws)


def test_vertical_intersection():
    wb = Workbook()
    ws = wb.new_sheet("Test")
    r1 = Range("A1", "C1", ws)
    r2 = Range("B1", "D1", ws)
    assert r1.intersects(r2) == True
    assert r1.intersection(r2) == Range("B1", "C1", ws)


def test_rectangular_intersection():
    wb = Workbook()
    ws = wb.new_sheet("Test")
    r1 = Range("A1", "C3", ws)
    r2 = Range("B2", "D4", ws)
    assert r1.intersects(r2) == True
    assert r1.intersection(r2) == Range("B2", "C3", ws)


def test_no_intersection():
    wb = Workbook()
    ws = wb.new_sheet("Test")
    r1 = Range("A1", "B2", ws)
    r2 = Range("C3", "D4", ws)
    assert r1.intersects(r2) == False
    assert r1.intersection(r2) == None


def test_range_equal_to_none():
    wb = Workbook()
    ws = wb.new_sheet("Test")
    r1 = Range("A1", "C3", ws)
    r2 = Range("B2", "D4", ws)
    assert (r1.intersection(r2) == None) == False
    ws2 = wb.new_sheet("test2")
    r3 = Range("A1", "C3", ws2)
    assert r1.intersection(r3) == None


def test_range_equal_to_itself():
    wb = Workbook()
    ws = wb.new_sheet("Test")
    r1 = Range("A1", "C3", ws)
    assert (r1 != r1) == False


def test_invalid_row():
    with pytest.raises(IndexError):
        wb = Workbook()
        ws = wb.new_sheet("Test")
        Range((0, 1), (100, 1), ws)


def test_invalid_col():
    with pytest.raises(IndexError):
        wb = Workbook()
        ws = wb.new_sheet("Test")
        Range((1, 0), (100, 1), ws)


def test_coordinate():
    with pytest.raises(Exception):
        wb = Workbook()
        ws = wb.new_sheet("Test")
        r = Range("A1", "A1", ws)
        assert r.coordinate == "A1"
        r = Range("A1", "A2", ws)
        r.coordinate


"""
def test_get_xml_data():
	wb = Workbook()
	ws = wb.new_sheet("Test")
	ws[1][1].value = 1
	eq_(ws[1][1].value, 1) 
	ws[1][3].value = 3
	eq_(ws[1][3].value, 3)
	gxd = ws[1].get_xml_data()
	eq_(gxd.next(), ('A1', 1, 4))
	eq_(gxd.next(), ('C1', 3, 4))
"""
