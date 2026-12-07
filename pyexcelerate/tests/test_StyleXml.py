# -*- coding: utf-8 -*-

from __future__ import unicode_literals

from io import BytesIO

import openpyxl
from nose.tools import eq_

from ..Font import Font
from ..Format import Format
from ..Style import Style
from ..Workbook import Workbook


def _save_and_load(workbook):
    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    return openpyxl.load_workbook(output)


def test_number_format_with_xml_characters():
    workbook = Workbook()
    ws = workbook.new_sheet("Sheet1", data=[[1.5, 2.5]])
    ws.set_cell_style(1, 1, Style(format=Format('0.00" kg"')))
    ws.set_cell_style(1, 2, Style(format=Format('[<1000]0;"R&D" 0')))

    sheet = _save_and_load(workbook)["Sheet1"]
    eq_(sheet["A1"].number_format, '0.00" kg"')
    eq_(sheet["B1"].number_format, '[<1000]0;"R&D" 0')


def test_font_family_with_xml_characters():
    workbook = Workbook()
    ws = workbook.new_sheet("Sheet1", data=[["text"]])
    ws.set_cell_style(1, 1, Style(font=Font(family='Q&A "Sans"')))

    sheet = _save_and_load(workbook)["Sheet1"]
    eq_(sheet["A1"].font.name, 'Q&A "Sans"')
