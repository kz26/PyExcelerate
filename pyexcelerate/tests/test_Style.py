# -*- coding: utf-8 -*-

import time
from datetime import datetime
from io import BytesIO
from typing import Any, cast

import openpyxl
import pytest

from ..DataTypes import DataTypes
from ..Alignment import Alignment
from ..Color import Color
from ..Fill import Fill
from ..Font import Font
from ..Format import Format
from ..Style import Style
from ..Workbook import Workbook
from .utils import get_output_path


def test_style():
    wb = Workbook()
    ws = wb.new_sheet("test")
    ws[1][1].value = 1
    ws[1][2].value = 1
    ws[1][3].value = 1
    ws[1][1].style.font.bold = True
    ws[1][2].style.font.italic = True
    ws[1][3].style.font.underline = True
    ws[1][1].style.font.strikethrough = True
    ws[1][1].style.font.color = Color(255, 0, 255)
    ws[1][1].style.fill.background = Color(0, 255, 0)
    ws[1][2].style.fill.background = Color(255, 255, 0)
    ws[2][1].value = "asdf"
    ws.range("A2", "B2").merge()
    assert ws[1][2].value == ws[1][1].value
    ws[2][2].value = "qwer"
    assert ws[1][2].value == ws[1][1].value
    ws[2][1].style.fill.background = Color(0, 255, 0)
    ws[1][1].style.alignment.vertical = "top"
    ws[1][1].style.alignment.horizontal = "right"
    ws[1][1].style.alignment.rotation = 90
    assert ws[1][1].style.alignment.rotation == 90
    ws[3][3].style.borders.top.color = Color(255, 0, 0)
    ws[3][3].style.borders.left.color = Color(0, 255, 0)
    ws[3][4].style.borders.right.style = "-."
    value = "Lorem ipsum dolor sit amet, consectetur adipiscing elit. Nulla lobortis fermentum metus id congue. Sed ultrices velit id sapien sodales bibendum. Mauris volutpat porta arcu non bibendum. Pellentesque adipiscing lacus quam, ac congue ipsum fringilla sed. Praesent dapibus dignissim elit vel dictum. Pellentesque commodo iaculis ipsum a rhoncus. Sed mattis neque eget justo dignissim scelerisque. Nam odio neque, mattis et libero id, posuere aliquam mi."
    ws[4][1].value = value
    ws[4][2].value = value
    ws[4][1].style.alignment.wrap_text = True
    wb.save(get_output_path("style-test.xlsx"))


def test_invalid_wrap_text():
    with pytest.raises(TypeError):
        a = Alignment()
        a.wrap_text = True
        assert a.wrap_text
        a.wrap_text = "some random nonsense"


def test_invalid_horizontal():
    with pytest.raises(ValueError):
        a = Alignment()
        a.horizontal = "left"
        assert a.horizontal == "left"
        a.horizontal = "nowhere"


def test_invalid_vertical():
    with pytest.raises(ValueError):
        a = Alignment()
        a.vertical = "bottom"
        assert a.vertical == "bottom"
        a.vertical = "somewhere"


def test_invalid_quote_prefix():
    with pytest.raises(TypeError):
        a = Style()
        a.quote_prefix = True
        assert a.quote_prefix
        a.quote_prefix = cast(Any, "some random nonsense")


@pytest.mark.parametrize(
    "name, component",
    [
        ("font", Font(bold=True)),
        ("fill", Fill(background=Color(255, 0, 0))),
        ("format", Format("0.00")),
        ("alignment", Alignment(horizontal="right")),
    ],
)
def test_style_component_types(name, component):
    style = Style()
    assert isinstance(getattr(style, name), type(component))
    setattr(style, name, component)
    assert getattr(style, name) is component


def test_style_compression():
    wb = Workbook()
    ws = wb.new_sheet("test")
    ws.range("A1", "C3").value = 1
    ws.range("A1", "C1").style.font.bold = True
    ws.range("A2", "C3").style.font.italic = True
    ws.range("A3", "C3").style.fill.background = Color(255, 0, 0)
    ws.range("C1", "C3").style.font.strikethrough = True
    wb.save(get_output_path("style-compression-test.xlsx"))


def test_style_reference():
    wb = Workbook()
    ws = wb.new_sheet("test")
    ws[1][1].value = 1
    font = Font(bold=True, italic=True, underline=True, strikethrough=True)
    ws[1][1].style.font = font
    wb.save(get_output_path("style-reference-test.xlsx"))


def test_date_value_with_shared_style():
    wb = Workbook()
    ws = wb.new_sheet("test")
    body = Style(font=Font(bold=True))
    ws.set_cell_style(1, 1, body)
    ws.set_cell_style(1, 2, body)
    ws.set_cell_value(1, 1, 1001)
    ws.set_cell_value(1, 2, datetime(2026, 11, 1))
    ws.set_cell_style(2, 1, Style(format=Format("dd/mm/yyyy")))
    ws.set_cell_value(2, 1, datetime(2026, 11, 1))
    filename = get_output_path("date-shared-style-test.xlsx")
    wb.save(filename)
    sheet = openpyxl.load_workbook(filename)["test"]
    assert sheet["A1"].number_format == "General"
    assert sheet["A1"].font.b is True
    assert sheet["B1"].number_format == "yyyy-mm-dd"
    assert sheet["B1"].font.b is True
    assert sheet["A2"].number_format == "dd/mm/yyyy"


@pytest.mark.parametrize("style_first", [True, False])
@pytest.mark.parametrize("method", ["set_row_style", "set_col_style"])
def test_date_value_in_styled_row_or_column(method, style_first):
    wb = Workbook()
    with_format = wb.new_sheet("format")
    without_format = wb.new_sheet("no format")
    alignment = Alignment(wrap_text=True)

    def set_styles():
        style = Style(size=20, alignment=alignment, format=Format("mm/dd/yy"))
        getattr(with_format, method)(1, style)
        getattr(without_format, method)(1, Style(alignment=alignment))

    if style_first:
        set_styles()
    for ws in (with_format, without_format):
        ws.set_cell_value(1, 1, datetime(2020, 7, 29))
        ws.set_cell_value(2, 2, datetime(2020, 7, 29))
    if not style_first:
        set_styles()

    output = BytesIO()
    wb.save(output)
    book = openpyxl.load_workbook(output)
    assert book["format"]["A1"].number_format == "mm/dd/yy"
    assert book["format"]["A1"].alignment.wrap_text
    assert book["no format"]["A1"].number_format == "yyyy-mm-dd"
    assert book["no format"]["A1"].alignment.wrap_text
    for sheet in book:
        assert sheet["B2"].number_format == "yyyy-mm-dd"
        assert not sheet["B2"].alignment.wrap_text


@pytest.mark.parametrize("data_type", [DataTypes.NUMBER, DataTypes.INLINE_STRING])
def test_date_value_in_column_with_data_type(data_type):
    wb = Workbook()
    ws = wb.new_sheet("test")
    ws.set_col_style(1, Style(data_type=data_type))
    ws.set_cell_value(1, 1, datetime(2020, 7, 29))

    output = BytesIO()
    wb.save(output)
    cell = openpyxl.load_workbook(output)["test"]["A1"]
    assert cell.value == datetime(2020, 7, 29)
    assert cell.number_format == "yyyy-mm-dd"


def test_change_style_of_date_value_in_styled_column():
    wb = Workbook()
    ws = wb.new_sheet("test")
    ws.set_col_style(1, Style(fill=Fill(background=Color(255, 0, 0))))
    ws.set_cell_value(1, 1, datetime(2020, 7, 29))
    ws.set_cell_value(2, 1, datetime(2020, 7, 29))
    ws[1][1].style.font.bold = True

    output = BytesIO()
    wb.save(output)
    sheet = openpyxl.load_workbook(output)["test"]
    assert sheet["A1"].number_format == sheet["A2"].number_format == "yyyy-mm-dd"
    assert [sheet["A1"].font.b, sheet["A2"].font.b] == [True, False]
    assert sheet["A2"].fill.fgColor.rgb == "FFFF0000"


def test_style_row():
    wb = Workbook()
    ws = wb.new_sheet("test")
    ws[1].style.fill.background = Color(255, 0, 0)
    ws[1][3].style.fill.background = Color(0, 255, 0)
    wb.save(get_output_path("style-row-test.xlsx"))


def test_style_row_col():
    wb = Workbook()
    ws = wb.new_sheet("test")
    ws[1][1].value = "asdf"
    ws[1][3].value = "asdf\nasdf\nasdf\nasdf"
    ws[3][1].value = "asdfasdfasdfasdfasdfasdfasdfasdf"
    assert Style() == ws.get_row_style(1)
    assert Style() == ws.get_col_style(1)
    ws.set_row_style(1, Style(size=-1))
    ws.set_row_style(2, Style(size=-1))
    ws.set_row_style(3, Style(size=-1))
    ws.set_row_style(4, Style(size=0))
    ws.set_row_style(5, Style(size=100, fill=Fill(background=Color(0, 255, 0, 0))))
    ws.set_col_style(1, Style(size=-1))
    ws.set_col_style(2, Style(size=-1))
    ws.set_col_style(3, Style(size=-1))
    ws.set_col_style(4, Style(size=0))
    ws.set_col_style(5, Style(size=100, fill=Fill(background=Color(255, 0, 0, 0))))
    wb.save(get_output_path("style-auto-row-col-test.xlsx"))


def test_and_or_xor():
    bolditalic = Font(bold=True, italic=True)
    italicunderline = Font(italic=True, underline=True)
    assert Font(italic=True) == bolditalic & italicunderline
    assert Font(bold=True, italic=True, underline=True) == bolditalic | italicunderline
    assert Font(bold=True, underline=True) == bolditalic ^ italicunderline

    fontstyle = Style(font=Font(bold=True))
    fillstyle = Style(fill=Fill(background=Color(255, 0, 0, 0)))
    assert Style() == fontstyle & fillstyle
    assert Style(font=Font(bold=True), fill=Fill(background=Color(255, 0, 0, 0))) == fontstyle | fillstyle
    assert Style(font=Font(bold=True), fill=Fill(background=Color(255, 0, 0, 0))) == fontstyle ^ fillstyle

    leftstyle = Style(alignment=Alignment("right", "top"))
    bottomstyle = Style(alignment=Alignment(vertical="top", rotation=15))
    assert Style(alignment=Alignment("right", "top", 15)) == leftstyle | bottomstyle
    assert Style(alignment=Alignment(vertical="top")) == leftstyle & bottomstyle
    assert Style(alignment=Alignment("right", rotation=15)) == leftstyle ^ bottomstyle


def test_str_():
    font = Font(bold=True, italic=True, underline=True, strikethrough=True)
    assert font.__repr__() == "<Font: Calibri, 11pt b i u s>"


def test_no_style_xml():
    data = [[1, 2, 3], [4, 5, 6], [7, 8, 9]]  # data is a 2D array
    filename = get_output_path("no_style.xlsx")
    sheetname = "test"
    wb = Workbook()
    wb.new_sheet(sheetname, data=data)
    wb.save(filename)
    wbr = openpyxl.reader.excel.load_workbook(filename=filename, read_only=True)
    mySheet = wbr[sheetname]


def test_dense_sparse_styles():
    testData = [["1x1", "1x2", "1x3"], ["2x1", "2x2", "2x3"], ["3x1", "3x2", "3x3"]]
    wb = Workbook()
    ws = wb.new_sheet("Test 1", data=testData)
    ws[2][2].style.font.bold = True
    ws[2][5] = "2x5"
    ws[2][7] = "2x7"
    ws[2][5].style.font.bold = True
    ws[5][2] = "5x2"
    ws[7][2] = "7x2"
    ws[5][2].style.font.bold = True
    ws[5][5] = "5x5"
    ws[5][5].style.font.bold = True
    ws[6][6] = "6x6"
    wb.save(get_output_path("dense-sparse-style-test.xlsx"))


def test_unicode_with_styles():
    wb = Workbook()
    ws = wb.new_sheet(u"ʇǝǝɥsǝpoɔıun")
    ws[1][1].value = u"Körperschaft des öffentlichen"
    ws.set_col_style(2, Style(size=0))
    wb.save(get_output_path("unicode-styles.xlsx"))


def test_style_data_type():
    wb = Workbook()
    ws = wb.new_sheet("test")
    ws[1][2].value = "no datatype"
    ws[1][3].value = "has datatype"
    ws[2][1].value = "no format"
    ws[3][1].value = "has format"
    ws[2][2].value = "=abcde"
    ws[2][3].value = "=abcde"
    ws[3][2].value = "=abcde"
    ws[3][3].value = "=abcde"
    ws[2][3].style.data_type = DataTypes.INLINE_STRING
    ws[3][3].style.data_type = DataTypes.INLINE_STRING
    ws[3][2].style.format = Format('@')
    ws[3][3].style.format = Format('@')
    wb.save(r"test.xlsx")
    

def test_style_boolean_data_type_overrides_number():
    wb = Workbook()
    ws = wb.new_sheet("flags", data=[[0, 1, 1]])
    ws.set_cell_style(1, 1, Style(data_type=DataTypes.BOOLEAN))
    ws.set_col_style(2, Style(data_type=DataTypes.BOOLEAN))

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    loaded = openpyxl.load_workbook(buffer)
    sheet = loaded["flags"]
    assert sheet["A1"].value is False
    assert sheet["B1"].value is True
    assert sheet["C1"].data_type == "n"


def test_style_quota_prefix():
    wb = Workbook()
    ws = wb.new_sheet("test")
    ws[1][1].value = "abcde"
    ws[1][1].style.quote_prefix = True
    ws[1][2].value = "'abcde"
    ws[1][2].style.quote_prefix = True
    wb.save(r"test.xlsx")


def _row_heights(wb):
    stream = BytesIO()
    wb.save(stream)
    ws = openpyxl.load_workbook(stream).active
    return {row: dim.height for row, dim in ws.row_dimensions.items()}


def test_auto_row_height_counts_lines_of_text():
    wb = Workbook()
    ws = wb.new_sheet("test")
    ws[1][1].value = "one line"
    ws[2][1].value = "line 1\nline 2\nline 3\nline 4"
    ws[3][1].value = 12345
    for row in (1, 2, 3):
        ws.set_row_style(row, Style(size=-1))
    heights = _row_heights(wb)
    # 4/3 of the 11pt default font size per line of text
    assert round(heights[1], 2) == round(11 * 4 / 3, 2)
    assert round(heights[2], 2) == round(4 * 11 * 4 / 3, 2)
    assert round(heights[3], 2) == round(11 * 4 / 3, 2)


def test_auto_row_height_uses_the_font_size_of_each_cell():
    wb = Workbook()
    ws = wb.new_sheet("test", data=[["small", "large"]])
    ws[1][2].style.font.size = 30
    ws.set_row_style(1, Style(size=-1))
    assert round(_row_heights(wb)[1], 2) == 40
