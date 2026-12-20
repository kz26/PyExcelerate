from io import BytesIO

import openpyxl
import pytest

from ..Format import Format
from ..Style import Style
from ..Workbook import Workbook


def test_nan_as_blank_applies_only_to_one_save():
    workbook = Workbook()
    sheet = workbook.new_sheet(
        "s", data=[[0, float("nan"), 2.5, float("inf"), "#NUM!", "=1+1"]]
    )
    sheet.set_cell_style(1, 2, Style(format=Format("0.00")))
    for options, expected in [({"nan_as_blank": True}, None), ({}, "#NUM!")]:
        output = BytesIO()
        workbook.save(output, **options)
        saved = openpyxl.load_workbook(output)["s"]
        assert [cell.value for cell in saved[1]] == [
            0,
            expected,
            2.5,
            "#DIV/0!",
            "#NUM!",
            "=1+1",
        ]
        assert saved["B1"].number_format == "0.00"
        assert saved["D1"].data_type == "e"
        assert saved["E1"].data_type == "s"
        assert saved["F1"].data_type == "f"


def test_nan_as_blank_with_missing_pandas_values():
    pandas = pytest.importorskip("pandas")
    frame = pandas.DataFrame(
        {"amount": [1.5, None], "date": [pandas.Timestamp("2024-01-01"), pandas.NaT]}
    )
    workbook = Workbook()
    workbook.new_sheet("s", data=frame.values.tolist())
    output = BytesIO()
    workbook.save(output, nan_as_blank=True)
    saved = openpyxl.load_workbook(output)["s"]
    assert saved["A1"].value == 1.5
    assert saved["A2"].value is None
    assert saved["B2"].value is None
