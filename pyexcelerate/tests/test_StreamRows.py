from io import BytesIO
from typing import Any, cast
from zipfile import ZipFile

import openpyxl
import pytest

from ..Font import Font
from ..Format import Format
from ..Style import Style
from ..Workbook import Workbook


def _save(wb):
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def test_stream_rows_matches_stored_rows_on_each_save():
    calls = 0

    def rows():
        nonlocal calls
        calls += 1
        row = [1, "Tea & coffee"]
        yield row
        row[:] = [2, "Café", "=A2+A3"]
        yield iter(row)

    header = ["Count", "Item", "Total"]
    wb = Workbook()
    ws = wb.new_sheet("Orders", data=[header])
    ws.stream_rows(rows, row_count=2, column_count=3)
    assert (ws.num_rows, ws.num_columns) == (3, 3)
    assert calls == 0

    stored = Workbook()
    other = stored.new_sheet(
        "Orders", data=[header, [1, "Tea & coffee", None], [2, "Café", "=A2+A3"]]
    )
    for sheet in (ws, other):
        sheet.set_row_style(1, Style(font=Font(bold=True)))
        sheet.set_col_style(1, Style(format=Format("0.00")))
        sheet.set_cell_style(2, 3, Style(font=Font(italic=True)))
        sheet.auto_filter = True
        sheet[1][1].value = "Quantity"

    with ZipFile(_save(stored)) as expected:
        for count in (1, 2):
            output = _save(wb)
            assert calls == count
            with ZipFile(output) as actual:
                for path in ("xl/worksheets/sheet1.xml", "xl/styles.xml"):
                    assert actual.read(path) == expected.read(path)
            loaded = openpyxl.load_workbook(output, read_only=True)
            assert loaded["Orders"].calculate_dimension() == "A1:C3"
            assert loaded["Orders"]["C3"].value == "=A2+A3"
            loaded.close()


@pytest.mark.parametrize("rows", [[], [[1], [2]], [[1, 2, 3]]])
def test_rejects_rows_outside_declared_shape(rows):
    wb = Workbook()
    sheet = wb.new_sheet("Orders")
    sheet.stream_rows(lambda: iter(rows), row_count=1, column_count=2)
    with pytest.raises(ValueError):
        _save(wb)


def test_propagates_row_source_errors():
    def rows():
        yield [1]
        raise RuntimeError("cursor closed")

    wb = Workbook()
    sheet = wb.new_sheet("Orders")
    sheet.stream_rows(rows, row_count=2, column_count=1)
    with pytest.raises(RuntimeError, match="cursor closed"):
        _save(wb)


def test_cell_error_does_not_save_an_empty_sheet():
    class BrokenCell:
        def __str__(self):
            raise RuntimeError("cell failed")

    wb = Workbook()
    wb.new_sheet("Orders", data=[[BrokenCell()]])
    with pytest.raises(RuntimeError, match="cell failed"):
        _save(wb)


def test_streamed_cells_are_not_editable():
    ws = Workbook().new_sheet("Orders", data=[["Header"]])
    ws.stream_rows(lambda: [[1]], 1, 1)
    with pytest.raises(ValueError):
        ws[2][1].value = 5
    with pytest.raises(ValueError):
        ws.get_cell_value(2, 1)
    with pytest.raises(ValueError):
        ws.stream_rows(lambda: [[2]], 1, 1)
    with pytest.raises(IndexError):
        ws.set_cell_style(2, 2, Style())


def test_stream_requires_a_factory():
    ws = Workbook().new_sheet("Orders")
    with pytest.raises(TypeError, match="function"):
        ws.stream_rows(cast(Any, iter([[1]])), 1, 1)


def test_empty_stream_keeps_header():
    wb = Workbook()
    ws = wb.new_sheet("Orders", data=[["Header"]])
    ws.stream_rows(lambda: iter(()), 0, 1)
    assert list(openpyxl.load_workbook(_save(wb))["Orders"].values) == [("Header",)]


@pytest.mark.parametrize("height, width", [(-1, 1), (1048576, 1), (1, 0), (1, 16385)])
def test_stream_must_fit_below_header(height, width):
    ws = Workbook().new_sheet("Orders", data=[["Header"]])
    with pytest.raises(ValueError):
        ws.stream_rows(lambda: [], height, width)


@pytest.mark.parametrize("axis", ["row", "col"])
def test_stream_requires_explicit_sizes(axis):
    wb = Workbook()
    ws = wb.new_sheet("Orders")
    ws.stream_rows(lambda: [[1]], 1, 1)
    if axis == "row":
        ws.set_row_style(1, Style(size=-1))
    else:
        ws.set_col_style(1, Style(size=-1))
    with pytest.raises(ValueError, match="explicit"):
        _save(wb)
