# -*- coding: utf-8 -*-

from __future__ import unicode_literals

from io import BytesIO

import openpyxl
import pytest

from ..Workbook import Workbook


def test_missing_pandas_date_keeps_the_file_readable():
    pandas = pytest.importorskip("pandas")
    workbook = Workbook()
    workbook.new_sheet("s", data=[[pandas.Timestamp("2024-01-01")], [pandas.NaT]])
    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    cell = openpyxl.load_workbook(output)["s"]["A2"]
    assert cell.data_type == "e"  # an error cell, not the text "#NUM!"
    assert cell.value == "#NUM!"
