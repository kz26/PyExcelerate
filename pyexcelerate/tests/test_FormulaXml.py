# -*- coding: utf-8 -*-

from __future__ import unicode_literals

from io import BytesIO
from xml.etree import ElementTree
from zipfile import ZipFile

import openpyxl
import pytest

from ..Font import Font
from ..Style import Style
from ..Workbook import Workbook


FORMULAS = [
    '=IF(A2<2,"yes","no")',
    '="left"&"right"',
    '=HYPERLINK("https://example.com/?a=1&b=2","link")',
    '="&amp;"',
    '="<tag/>"',
    '="</f><v>123</v><f>"',
    '=IF(A2>2,"yes","no")',
    '="café"&"<茶>"',
    "=SUM(A2:B2)",
]
NAMESPACE = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


@pytest.mark.parametrize("styled", [False, True])
@pytest.mark.parametrize("formula", FORMULAS)
def test_formula_xml_roundtrip(formula, styled):
    workbook = Workbook()
    worksheet = workbook.new_sheet("Formulas", data=[[formula]])
    if styled:
        worksheet.cell("A1").style = Style(font=Font(bold=True))
    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    with ZipFile(output) as archive:
        tree = ElementTree.fromstring(archive.read("xl/worksheets/sheet1.xml"))
    cell = tree.find("s:sheetData/s:row/s:c", NAMESPACE)
    assert len(cell) == 1
    assert cell.find("s:f", NAMESPACE).text == formula[1:]
    output.seek(0)
    loaded = openpyxl.load_workbook(output, data_only=False)
    assert loaded["Formulas"]["A1"].value == formula
    assert loaded["Formulas"]["A1"].data_type == "f"
    assert loaded["Formulas"]["A1"].font.bold == styled


# same replacement as for text cells: U+FFFD instead of the character
@pytest.mark.parametrize("styled", [False, True])
@pytest.mark.parametrize(
    "formula,expected",
    [
        ('="a\x0bb"', '"a�b"'),
        ("=SUM(A1)\x00", "SUM(A1)�"),
        ('="\x1f"&"￾"', '"�"&"�"'),
    ],
)
def test_formula_illegal_xml_chars_are_replaced(formula, expected, styled):
    workbook = Workbook()
    worksheet = workbook.new_sheet("Formulas", data=[[formula]])
    if styled:
        worksheet.cell("A1").style = Style(font=Font(bold=True))
    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    with ZipFile(output) as archive:
        # a control character left in the XML makes the whole sheet unreadable
        tree = ElementTree.fromstring(archive.read("xl/worksheets/sheet1.xml"))
    element = tree.find("s:sheetData/s:row/s:c/s:f", NAMESPACE)
    assert element is not None
    assert element.text == expected
    output.seek(0)
    loaded = openpyxl.load_workbook(output, data_only=False)
    assert loaded["Formulas"]["A1"].value == "=" + expected
