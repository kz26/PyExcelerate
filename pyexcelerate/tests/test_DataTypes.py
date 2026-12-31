# -*- coding: utf-8 -*-

import warnings
from datetime import date, datetime, time
from decimal import Decimal
from io import BytesIO

import numpy
import openpyxl
import pytz

from ..DataTypes import DataTypes
from ..Workbook import Workbook
from .utils import get_output_path


def test_line_break_roundtrip():
    values = ["a\rb", "a\r\nb", "a\nb", "a&#13;b", '="a\r\nb"']
    workbook = Workbook()
    workbook.new_sheet("Text", data=[values])
    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    loaded = openpyxl.load_workbook(output)
    assert list(loaded["Text"].values) == [tuple(values)]


def test__get_type():
    assert DataTypes.get_type(15) == DataTypes.NUMBER
    assert DataTypes.get_type(15.0) == DataTypes.NUMBER
    assert DataTypes.get_type(Decimal("15.0")) == DataTypes.NUMBER
    assert DataTypes.get_type(float("inf")) == DataTypes.NUMBER
    assert DataTypes.get_type(float("nan")) == DataTypes.NUMBER
    assert DataTypes.get_type(numpy.inf) == DataTypes.NUMBER
    assert DataTypes.get_type(numpy.nan) == DataTypes.NUMBER
    assert DataTypes.get_type("test") == DataTypes.INLINE_STRING
    assert DataTypes.get_type(datetime.now()) == DataTypes.DATE
    assert DataTypes.get_type(True) == DataTypes.BOOLEAN
    assert DataTypes.get_type(None) == DataTypes.ERROR


def test_bulk_integer_xml_keeps_15_significant_digits():
    class CustomInt(int):
        def __str__(self):
            return "custom"

    values = [
        0,
        10**15 - 1,
        1 - 10**15,
        10**15,
        -(10**15),
        10**15 + 123,
        2**63 - 1,
        CustomInt(42),
    ]
    sheet = Workbook().new_sheet("Numbers", data=[values + [True, None, 1]])
    [(row, cells)] = sheet.get_xml_data()
    assert row == 1
    expected = [
        '<c r="%s1"><v>%.15g</v></c>' % (column, value)
        for column, value in zip("ABCDEFGH", values)
    ]
    assert cells == expected + [
        '<c r="I1" t="b"><v>1</v></c>',
        "",
        '<c r="K1"><v>1</v></c>',
    ]


def test_bulk_float_xml_keeps_precision_and_error_cells():
    values = [-0.0, 1.234567890123456, 1e-20, 1e200]
    sheet = Workbook().new_sheet(
        "Numbers", data=[values + [float("nan"), float("inf"), -float("inf")]]
    )
    [(row, cells)] = sheet.get_xml_data()
    assert row == 1
    assert cells[:4] == [
        '<c r="%s1"><v>%.15g</v></c>' % (column, value)
        for column, value in zip("ABCD", values)
    ]
    assert cells[4:] == [
        '<c r="E1" t="e"><v>#NUM!</v></c>',
        '<c r="F1" t="e"><v>#DIV/0!</v></c>',
        '<c r="G1" t="e"><v>#DIV/0!</v></c>',
    ]


def test_numpy():
    testData = numpy.ones((5, 5), dtype=int)
    wb = Workbook()
    ws = wb.new_sheet("Test 1", data=testData)
    ws[6][1].value = numpy.inf
    ws[6][2].value = numpy.nan
    ws[7][1].value = float("inf")
    ws[7][2].value = float("nan")
    assert ws[1][1].value == 1
    assert DataTypes.get_type(ws[1][1].value) == DataTypes.NUMBER
    wb.save(get_output_path("numpy-test.xlsx"))


def test_numpy_bool():
    # numpy.bool_ is not a bool subclass, so it used to be written as the
    # string "True"/"False" instead of a boolean cell
    assert DataTypes.get_type(numpy.bool_(True)) == DataTypes.BOOLEAN
    wb = Workbook()
    ws = wb.new_sheet("Test 1", data=numpy.array([[True, False]]))
    assert ws[1][1].value.__class__ is numpy.bool_
    data = list(ws.get_xml_data())
    assert data[0][1] == [
        '<c r="A1" t="b"><v>1</v></c>',
        '<c r="B1" t="b"><v>0</v></c>',
    ]
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    cells = openpyxl.load_workbook(output)["Test 1"]
    assert cells["A1"].value is True
    assert cells["B1"].value is False


def test_ampersand_escaping():
    testData = [["http://example.com/?one=1&two=2"]]
    wb = Workbook()
    ws = wb.new_sheet("Test 1", data=testData)
    data = list(ws.get_xml_data())
    assert "http://example.com/?one=1&amp;two=2" in data[0][1][0]


def test_to_excel_date():
    assert DataTypes.to_excel_date(datetime(1900, 1, 1, 0, 0, 0)) == 1.0
    assert DataTypes.to_excel_date(datetime(1900, 1, 1, 12, 0, 0)) == 1.5
    assert DataTypes.to_excel_date(datetime(1900, 1, 1, 12, 0, 0)) == 1.5
    assert DataTypes.to_excel_date(datetime(2013, 5, 10, 6, 0, 0)) == 41404.25
    with warnings.catch_warnings(record=True) as w:
        assert DataTypes.to_excel_date(datetime(2013, 5, 10, 6, 0, 0, tzinfo=pytz.utc)) == 41404.25
        assert len(w) == 1
    assert DataTypes.to_excel_date(date(1900, 1, 1)) == 1.0
    assert DataTypes.to_excel_date(date(2013, 5, 10)) == 41404.0
    assert DataTypes.to_excel_date(time(6, 0, 0)) == 0.25
    # check excel's improper handling of leap year
    assert DataTypes.to_excel_date(datetime(1900, 2, 28, 0, 0, 0)) == 59.0
    assert DataTypes.to_excel_date(datetime(1900, 3, 1, 0, 0, 0)) == 61.0


def test_to_excel_date_time_on_1900_02_28():
    # serial 60 is Excel's nonexistent 1900-02-29, so a time later on
    # 1900-02-28 must stay below 60
    assert DataTypes.to_excel_date(datetime(1900, 2, 28, 12, 0, 0)) == 59.5
    assert DataTypes.to_excel_date(datetime(1900, 2, 28, 23, 59, 59)) < 60
    assert DataTypes.to_excel_date(datetime(1900, 3, 1, 12, 0, 0)) == 61.5


def test_unicode_str():
    wb = Workbook()
    ws = wb.new_sheet("Unicode test")
    ws[1][1].value = u"ಠ_ಠ"
    ws[1][2].value = u"(╯°□°）╯︵ ┻━┻"
    ws[1][3].value = u"ᶘ ᵒᴥᵒᶅ"
    ws[1][4].value = u"الله أكبر"
    wb.save(get_output_path("unicode-test.xlsx"))


def test_invalid_chars():
    workbook = Workbook()
    worksheet = workbook.new_sheet(
        "Test1", data=[["String1", "String2", "String3", "Sample String5 \x1a Sample"]]
    )
    workbook.save(get_output_path("invalid-char-test.xlsx"))
