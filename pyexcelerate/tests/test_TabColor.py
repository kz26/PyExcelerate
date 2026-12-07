import openpyxl
import pytest

from ..Color import Color
from ..Workbook import Workbook
from .utils import get_output_path


def test_default_tab_color():
    wb = Workbook()
    ws = wb.new_sheet("Test")
    assert ws.tab_color == None


def test_tab_color_is_saved():
    wb = Workbook()
    ws = wb.new_sheet("colored")
    ws[1][1].value = 1
    ws.tab_color = Color(255, 0, 0)
    ws = wb.new_sheet("plain")
    ws[1][1].value = 2
    path = get_output_path("tab_color.xlsx")
    wb.save(path)

    loaded = openpyxl.load_workbook(path)
    assert loaded["colored"].sheet_properties.tabColor.rgb == "FFFF0000"
    assert loaded["plain"].sheet_properties.tabColor == None


def test_tab_color_can_be_cleared():
    wb = Workbook()
    ws = wb.new_sheet("Test")
    ws[1][1].value = 1
    ws.tab_color = Color(0, 128, 0)
    ws.tab_color = None
    path = get_output_path("tab_color_cleared.xlsx")
    wb.save(path)

    assert openpyxl.load_workbook(path)["Test"].sheet_properties.tabColor == None


def test_tab_color_requires_color():
    with pytest.raises(TypeError):
        wb = Workbook()
        ws = wb.new_sheet("Test")
        ws.tab_color = "FF0000"
