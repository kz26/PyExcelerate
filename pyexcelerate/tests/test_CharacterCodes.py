# -*- coding: utf-8 -*-

from __future__ import unicode_literals

from io import BytesIO
from xml.etree import ElementTree
from zipfile import ZipFile

import pytest

from ..Workbook import Workbook


# Excel reads _xHHHH_ as a character code, and _x005F_ is the code of "_"
ESCAPED = [
    ("_x0041_", "_x005F_x0041_"),
    ("id_x00e9_2", "id_x005F_x00e9_2"),
    ("_x005F_", "_x005F_x005F_"),
    # the codes can share an underscore
    ("_x0041_x0042_", "_x005F_x0041_x005F_x0042_"),
    # not character codes
    ("_X0041_", "_X0041_"),
    ("_x041_", "_x041_"),
    ("_x00G1_", "_x00G1_"),
    ("max_x", "max_x"),
]
MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def save(name, value):
    workbook = Workbook()
    workbook.new_sheet(name, data=[[value]])
    output = BytesIO()
    workbook.save(output)
    return ZipFile(output)


def find(archive, path, tag):
    return next(ElementTree.fromstring(archive.read(path)).iter(MAIN + tag))


@pytest.mark.parametrize("text,expected", ESCAPED)
def test_character_code_in_text(text, expected):
    archive = save("Sheet", text)
    assert find(archive, "xl/worksheets/sheet1.xml", "t").text == expected


@pytest.mark.parametrize("text,expected", ESCAPED)
def test_character_code_in_formula(text, expected):
    archive = save("Sheet", '="%s"' % text)
    assert find(archive, "xl/worksheets/sheet1.xml", "f").text == '"%s"' % expected


@pytest.mark.parametrize("text,expected", ESCAPED)
def test_character_code_in_sheet_name(text, expected):
    archive = save(text, 1)
    assert find(archive, "xl/workbook.xml", "sheet").get("name") == expected
    assert "<vt:lpstr>%s</vt:lpstr>" % expected in archive.read(
        "docProps/app.xml"
    ).decode("utf-8")
