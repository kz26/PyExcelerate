from ..Panes import Panes
from ..Workbook import Workbook

import pytest
from pyexcelerate.Utility import to_unicode


def test_panes_boolean():
    assert not Panes()
    assert Panes(x=1)
    assert Panes(y=1)


def test_panes_output():
    assert (
        to_unicode('<pane state="frozen" topLeftCell="A2" ySplit="1"/>')
        == Panes(y=1).get_xml()
    )
    assert (
        to_unicode('<pane topLeftCell="B1" xSplit="1"/>')
        == Panes(x=1, freeze=False).get_xml()
    )
    assert (
        to_unicode('<pane state="frozen" topLeftCell="C3" xSplit="2" ySplit="2"/>')
        == Panes(x=2, y=2).get_xml()
    )


def test_worksheet_property():
    wb = Workbook()
    ws = wb.new_sheet("Test 1")
    ws.panes = Panes(x=1, y=2)
    assert ws.panes == Panes(x=1, y=2)

    with pytest.raises(TypeError):
        ws.panes = "banana"
