from .benchmark import (
    run_pyexcelerate_value_fastest,
    run_xlsxwriter_value,
    run_openpyxl,
)
import pytest


@pytest.mark.skip(reason="Skipping speed test")
def test_vs_xlsxwriter():
    ours = run_pyexcelerate_value_fastest()
    theirs = run_xlsxwriter_value()
    assert (
        ours / theirs <= 0.67
    ), "PyExcelerate is too slow! Better Excelerate it some more!"
