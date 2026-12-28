# -*- coding: utf-8 -*-

from io import BytesIO

import openpyxl
import pytest

from ..Alignment import Alignment
from ..Border import Border
from ..Borders import Borders
from ..Color import Color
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
    assert sheet["A1"].number_format == '0.00" kg"'
    assert sheet["B1"].number_format == '[<1000]0;"R&D" 0'


def test_font_family_with_xml_characters():
    workbook = Workbook()
    ws = workbook.new_sheet("Sheet1", data=[["text"]])
    ws.set_cell_style(1, 1, Style(font=Font(family='Q&A "Sans"')))

    sheet = _save_and_load(workbook)["Sheet1"]
    assert sheet["A1"].font.name == 'Q&A "Sans"'


def test_fractional_font_size():
    workbook = Workbook()
    ws = workbook.new_sheet("Sheet1", data=[["text", "text"]])
    ws.set_cell_style(1, 1, Style(font=Font(size=10.5)))
    ws.set_cell_style(1, 2, Style(font=Font(size=12)))

    sheet = _save_and_load(workbook)["Sheet1"]
    assert sheet["A1"].font.size == 10.5
    assert sheet["B1"].font.size == 12


def test_border_styles_that_differ_only_in_style():
    red = Color(255, 0, 0)
    workbook = Workbook()
    ws = workbook.new_sheet("Sheet1", data=[["text"] * 4])
    ws.set_cell_style(1, 1, Style(borders=Borders(top=Border(style="thick"))))
    ws.set_cell_style(1, 2, Style(borders=Borders(top=Border(style="dashed"))))
    ws.set_cell_style(1, 3, Style(borders=Borders(bottom=Border(red, "thick"))))
    ws.set_cell_style(1, 4, Style(borders=Borders(bottom=Border(red, "double"))))

    sheet = _save_and_load(workbook)["Sheet1"]
    assert sheet["A1"].border.top.style == "thick"
    assert sheet["B1"].border.top.style == "dashed"
    assert sheet["C1"].border.bottom.style == "thick"
    assert sheet["D1"].border.bottom.style == "double"


@pytest.mark.parametrize(
    "rotation, expected", [(-1, 91), (-45, 135), (-90, 180), (270, 180), (90, 90), (135, 135)]
)
def test_clockwise_text_rotation(rotation, expected):
    workbook = Workbook()
    ws = workbook.new_sheet("Sheet1", data=[["set", "constructed"]])
    ws[1][1].style.alignment.rotation = rotation
    ws.set_cell_style(1, 2, Style(alignment=Alignment(rotation=rotation)))

    sheet = _save_and_load(workbook)["Sheet1"]
    assert sheet["A1"].alignment.textRotation == expected
    assert sheet["B1"].alignment.textRotation == expected


def test_border_without_a_color_does_not_change_other_borders():
    black = Color(0, 0, 0)
    red = Color(255, 0, 0)
    workbook = Workbook()
    ws = workbook.new_sheet("Sheet1", data=[["text"] * 3])
    ws.set_cell_style(1, 1, Style(borders=Borders(top=Border(style="thick"))))
    ws.set_cell_style(1, 2, Style(borders=Borders(top=Border(black, "thick"))))
    ws.set_cell_style(1, 3, Style(borders=Borders(top=Border(red, "thick"))))

    sheet = _save_and_load(workbook)["Sheet1"]
    assert sheet["A1"].border.top.color.rgb == "FF000000"
    assert sheet["B1"].border.top.color.rgb == "FF000000"
    assert sheet["C1"].border.top.color.rgb == "FFFF0000"
