from io import BytesIO
from xml.etree import ElementTree
from zipfile import ZipFile

import openpyxl

from ..Workbook import Workbook

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def _save(wb):
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def _tags(output):
    xml = ZipFile(output).read("xl/worksheets/sheet1.xml")
    return ElementTree.fromstring(xml)


def test_dimension_is_written():
    wb = Workbook()
    wb.new_sheet("test", data=[["a", "b", "c", "d", "e"]] * 100)
    output = _save(wb)

    root = _tags(output)
    tags = [child.tag[len(NS) :] for child in root]
    # CT_Worksheet is a sequence: dimension comes before sheetViews
    assert tags.index("dimension") == tags.index("sheetViews") - 1, tags
    assert root.find(NS + "dimension").get("ref") == "A1:E100"

    # openpyxl's read-only mode sizes the sheet from <dimension>
    ws = openpyxl.load_workbook(output, read_only=True)["test"]
    assert (ws.max_row, ws.max_column) == (100, 5)
    assert ws.calculate_dimension() == "A1:E100"


def test_dimension_includes_sparse_cells():
    wb = Workbook()
    ws = wb.new_sheet("test", data=[[1, 2]])
    ws.set_cell_value(7, 4, "x")
    assert _tags(_save(wb)).find(NS + "dimension").get("ref") == "A1:D7"


def test_reading_a_missing_cell_does_not_extend_the_sheet():
    wb = Workbook()
    ws = wb.new_sheet("test", data=[[1, 2]])
    assert ws[7][4].value is None
    assert (ws.num_rows, ws.num_columns) == (1, 2)

    root = _tags(_save(wb))
    assert root.find(NS + "dimension").get("ref") == "A1:B1"
    assert [row.get("r") for row in root.iter(NS + "row")] == ["1"]


def test_dimension_of_empty_sheet():
    wb = Workbook()
    wb.new_sheet("test")
    assert _tags(_save(wb)).find(NS + "dimension").get("ref") == "A1"
