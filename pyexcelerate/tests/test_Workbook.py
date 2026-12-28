import os
import time
from datetime import datetime
from io import BytesIO
from zipfile import ZipFile

import openpyxl
import numpy
import pytest

from ..Color import Color
from ..Workbook import Workbook
from .utils import get_output_path


def test_get_xml_data():
    wb = Workbook()
    ws = wb.new_sheet("Test")
    ws[1][1].value = 1
    assert ws[1][1].value == 1
    ws[1][3].value = 3
    assert ws[1][3].value == 3


def test_save():
    ROWS = 65
    COLUMNS = 100
    wb = Workbook()
    testData = [[1] * COLUMNS] * ROWS
    try:
        stime = time.process_time()
    except AttributeError:
        stime = time.clock()
    ws = wb.new_sheet("Test 1", data=testData)
    wb.save(get_output_path("test.xlsx"))


def test_save_to_filehandle():
    ROWS = 65
    COLUMNS = 100
    wb = Workbook()
    testData = [[1] * COLUMNS] * ROWS
    ws = wb.new_sheet("Test 1", data=testData)
    with open(get_output_path("test.xlsx"), "wb") as output_fp:
        wb.save(output_fp)


def test_formulas():
    wb = Workbook()
    ws = wb.new_sheet("test")
    ws[1]["A"].value = 1
    ws[1][2].value = 2
    ws[1][3].value = "=SUM(A1,B1)"
    ws[1][4].value = datetime.now()
    ws[1][5].value = datetime(1900, 1, 1, 1, 0, 0)
    ws[1][6].value = True
    ws.set_cell_value(1, 7, '=HYPERLINK("http://www.google.com", "Link to google")')
    ws.set_cell_value(1, 8, "'=Escaped equals sign")
    wb.save(get_output_path("formula-test.xlsx"))


def test_merge():
    wb = Workbook()
    ws = wb.new_sheet("test")
    ws[1][1].value = "asdf"
    ws.range("A1", "B1").merge()
    assert ws[1][2].value == ws[1][1].value
    ws[1][2].value = "qwer"
    assert ws[1][2].value == ws[1][1].value
    wb.save(get_output_path("merge-test.xlsx"))


def test_cell():
    wb = Workbook()
    ws = wb.new_sheet("test")
    ws.cell("C3").value = "test"
    assert ws[3][3].value == "test"


def test_range():
    wb = Workbook()
    ws = wb.new_sheet("test")
    ws.range("B2", "D3").value = [[1, 2, 3], [4, 5, 6]]
    assert ws[2][2].value == 1
    assert ws[2][3].value == 2
    assert ws[2][4].value == 3
    assert ws[3][2].value == 4
    assert ws[3][3].value == 5
    assert ws[3][4].value == 6


def test_numpy_range():
    wb = Workbook()
    ws = wb.new_sheet("test")
    ws.range("A1", "GN13").value = numpy.zeros((13, 196))
    wb.save(get_output_path("numpy-range-test.xlsx"))


def test_none():
    testData = [[1, 2, None]]
    wb = Workbook()
    ws = wb.new_sheet("Test 1", data=testData)
    ws[1][1].style.font.bold = True
    wb.save(get_output_path("none-test.xlsx"))


def test_num_rows_num_cols():
    wb = Workbook()
    ws = wb.new_sheet("Test 1")
    assert ws.num_rows == 0
    assert ws.num_columns == 0
    ws.range("A1", "C1").value = [[1, 2, 3]]
    assert ws.num_rows == 1
    assert ws.num_columns == 3
    ws[10][10].value = 1
    assert ws.num_rows == 10
    assert ws.num_columns == 10


def test_dense_sparse():
    testData = [["1x1", "1x2", "1x3"], ["2x1", "2x2", "2x3"], ["3x1", "3x2", "3x3"]]
    wb = Workbook()
    ws = wb.new_sheet("Test 1", data=testData)
    assert ws.num_rows == 3
    assert ws.num_columns == 3
    ws[2][5].value = "2x5"
    assert ws.num_rows == 3
    assert ws.num_columns == 5
    ws[5][2].value = "5x2"
    assert ws.num_rows == 5
    assert ws.num_columns == 5
    ws[5][5].value = "5x5"
    assert ws.num_rows == 5
    assert ws.num_columns == 5
    wb.save(get_output_path("dense-sparse-test.xlsx"))


def test_dense_sparse_get_cell_value():
    testData = [["1x1", "1x2", "1x3"], ["2x1", "2x2", "2x3"], ["3x1", "3x2", "3x3"]]
    wb = Workbook()
    ws = wb.new_sheet("Test 1", data=testData)
    ws[2][5].value = "2x5"
    assert ws[1][1].value == "1x1"
    assert ws[2][5].value == "2x5"


def test_name_length():
    with pytest.raises(Exception):
        wb = Workbook()
        ws = wb.new_sheet("12345678901234567890123456789012")


def test_name_length_force():
    wb = Workbook()
    ws = wb.new_sheet("12345678901234567890123456789012", force_name=True)


@pytest.mark.parametrize("name", ["a:b", "a/b", "a\\b", "a?b", "a*b", "[1]"])
def test_name_invalid_characters(name):
    wb = Workbook()
    with pytest.raises(Exception, match="does not permit the characters"):
        wb.new_sheet(name)


def test_name_invalid_characters_force():
    wb = Workbook()
    ws = wb.new_sheet("a:b", force_name=True)
    assert ws.name == "a:b"


@pytest.mark.parametrize("name", ["Sales", "sales"])
def test_name_duplicate(name):
    wb = Workbook()
    wb.new_sheet("Sales")
    with pytest.raises(Exception, match="Duplicate worksheet names"):
        wb.new_sheet(name)


def test_name_no_duplicate():
    wb = Workbook()
    first = wb.new_sheet("Sales")
    second = wb.new_sheet("Sales Q2")
    assert first.name == "Sales"
    assert second.name == "Sales Q2"


def test_multi_save():
    excel_file = Workbook()
    excel_report = excel_file.new_sheet("Format Test")
    excel_report[1][1].value = "Format"
    excel_report[1][2].value = "Result"
    excel_file.save(get_output_path("test.xlsx"))
    excel_report[3][2].style.fill.background = Color(0, 176, 80)
    excel_file.save(get_output_path("test.xlsx"))


def test_number_precision():
    try:
        import openpyxl
    except ImportError:
        pytest.skip("openpyxl not installed")

    filename = get_output_path("precision.xlsx")
    sheetname = "Sheet1"

    nums = [
        1,
        1.2,
        1.23,
        1.234,
        1.2345,
        1.23456,
        1.234567,
        1.2345678,
        1.23456789,
        1.234567890,
        1.2345678901,
        1.23456789012,
        1.234567890123,
        1.2345678901234,
        1.23456789012345,
    ]

    write_workbook = Workbook()
    write_worksheet = write_workbook.new_sheet(sheetname)

    for index, value in enumerate(nums):
        write_worksheet[index + 1][1].value = value

    write_workbook.save(filename)

    read_workbook = openpyxl.load_workbook(filename)
    read_worksheet = read_workbook[sheetname]

    for row_num in range(len(nums)):
        expected = nums[row_num]
        got = read_worksheet.cell(row=row_num + 1, column=1).value
        assert got == expected

    if os.path.exists(filename):
        os.remove(filename)


# def test_column_select():
# 	wb = Workbook()
# 	ws = wb.new_sheet("Test")
# 	print(ws[1:3])
# 	ws[1:3][1].style.fill.background = Color(255, 0, 0)


def test_show_grid_lines():
    wb = Workbook()
    ws = wb.new_sheet("without_grid_lines")
    ws[1][1].value = "some data"
    ws.show_grid_lines = False
    ws = wb.new_sheet("with_grid_lines")
    ws[1][1].value = "some other data"
    ws.show_grid_lines = True
    ws = wb.new_sheet("default_with_grid_lines")
    ws[1][1].value = "even more data"
    wb.save(get_output_path("grid_lines.xlsx"))


def test_hidden_sheet():
    wb = Workbook()
    wb.new_sheet("Visible sheet", hidden=False)
    wb.new_sheet("Hidden sheet", hidden=True)
    wb.new_sheet("Another hidden sheet", hidden=True)
    wb.save(get_output_path("hidden_sheet.xlsx"))


def test_creator():
    for kwargs, expected in (
        ({}, "PyExcelerate"),
        ({"creator": 'R&D "Team"'}, 'R&D "Team"'),
    ):
        workbook = Workbook(**kwargs)
        workbook.new_sheet("Sheet1", data=[["a"]])
        output = BytesIO()
        workbook.save(output)

        properties = openpyxl.load_workbook(output).properties
        assert properties.creator == expected
        assert properties.lastModifiedBy == expected


def _save_and_load(wb):
    output = BytesIO()
    wb.save(output)
    return openpyxl.load_workbook(output)


def test_change_one_of_two_equal_styles_after_save():
    wb = Workbook()
    ws = wb.new_sheet("test", data=[["a", "b"]])
    ws[1][1].style.font.italic = True
    ws[1][2].style.font.italic = True
    _save_and_load(wb)

    ws[1][2].style.font.bold = True
    a, b = _save_and_load(wb)["test"][1]
    assert (a.font.italic, a.font.bold) == (True, False)
    assert (b.font.italic, b.font.bold) == (True, True)


def test_change_default_style_after_save():
    wb = Workbook()
    ws = wb.new_sheet("test", data=[["a"]])
    style = ws[1][1].style
    _save_and_load(wb)

    style.font.bold = True
    assert _save_and_load(wb)["test"]["A1"].font.bold


def test_reset_style_after_save():
    wb = Workbook()
    ws = wb.new_sheet("test", data=[["a", "b"]])
    ws[1][1].style.font.bold = True
    ws[1][2].style.font.italic = True
    _save_and_load(wb)

    ws[1][1].style.font = None
    a, b = _save_and_load(wb)["test"][1]
    assert (a.font.italic, a.font.bold) == (False, False)
    assert (b.font.italic, b.font.bold) == (True, False)


def test_save_twice_writes_the_same_styles():
    wb = Workbook()
    ws = wb.new_sheet("test", data=[["a", "b"]])
    ws[1][1].style.font.bold = True
    ws[1][2].style.font.bold = True
    styles = []
    for _ in range(2):
        output = BytesIO()
        wb.save(output)
        with ZipFile(output) as archive:
            styles.append(archive.read("xl/styles.xml"))
    assert styles[0] == styles[1]
