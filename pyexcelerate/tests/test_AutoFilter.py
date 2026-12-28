from io import BytesIO
from xml.etree import ElementTree
from zipfile import ZipFile

import openpyxl
import pytest

from ..Workbook import Workbook


def _save(wb):
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def test_auto_filter_comes_before_merge_cells():
    wb = Workbook()
    ws = wb.new_sheet("test", data=[["title", None], ["a", "b"], [1, 2]])
    ws.range("A1", "B1").merge()
    ws.auto_filter = True
    output = _save(wb)

    xml = ZipFile(output).read("xl/worksheets/sheet1.xml")
    tags = [child.tag.split("}")[1] for child in ElementTree.fromstring(xml)]
    # CT_Worksheet is a sequence: autoFilter must precede mergeCells
    assert tags.index("autoFilter") < tags.index("mergeCells"), tags

    loaded = openpyxl.load_workbook(output)["test"]
    assert loaded.auto_filter.ref == "A1:B3"
    assert [str(r) for r in loaded.merged_cells.ranges] == ["A1:B1"]


def test_worksheet_without_auto_filter_has_no_stray_text():
    wb = Workbook()
    wb.new_sheet("test", data=[["a"]])

    xml = ZipFile(_save(wb)).read("xl/worksheets/sheet1.xml")
    worksheet = ElementTree.fromstring(xml)
    # CT_Worksheet only has child elements, no text between them
    text = [worksheet.text] + [child.tail for child in worksheet]
    assert [t for t in text if t and t.strip()] == []


@pytest.mark.parametrize("data", [[], [[]]])
def test_auto_filter_skips_empty_sheet(data):
    wb = Workbook()
    ws = wb.new_sheet("test", data=data)
    ws.auto_filter = True
    output = _save(wb)

    xml = ZipFile(output).read("xl/worksheets/sheet1.xml")
    assert b"<autoFilter" not in xml
    assert b"None" not in xml
    assert openpyxl.load_workbook(output)["test"].auto_filter.ref is None
