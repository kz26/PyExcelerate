# -*- coding: utf-8 -*-

from __future__ import unicode_literals

from io import BytesIO

import openpyxl
from nose import SkipTest
from nose.tools import eq_

from ..Workbook import Workbook


def test_missing_pandas_date_keeps_the_file_readable():
    try:
        import pandas
    except ImportError:
        raise SkipTest("pandas is not installed")
    workbook = Workbook()
    workbook.new_sheet("s", data=[[pandas.Timestamp("2024-01-01")], [pandas.NaT]])
    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    cell = openpyxl.load_workbook(output)["s"]["A2"]
    eq_(cell.data_type, "e")  # an error cell, not the text "#NUM!"
    eq_(cell.value, "#NUM!")
