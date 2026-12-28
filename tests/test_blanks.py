"""Blank is not zero, and blanks are asymmetric — PLAN §1.7."""

from __future__ import annotations

import xlrd

from sijia_merge.core.merger import merge
from sijia_merge.core.reader import load

from conftest import PAIRS, path

BLANK = (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK)


def test_cashflow_blank_distribution(tmp_path):
    parent, sub = load(path(PAIRS["cf"][0])), load(path(PAIRS["cf"][1]))
    result = merge(parent, sub, str(tmp_path / "cf.xls"))
    assert (result.cells_summed, result.blank_as_zero) == (12, 6)
    assert result.both_blank > 0


def test_blank_side_is_treated_as_zero(tmp_path):
    parent, sub = load(path(PAIRS["cf"][0])), load(path(PAIRS["cf"][1]))
    result = merge(parent, sub, str(tmp_path / "cf.xls"))
    schema = parent.schemas[0]
    psheet, ssheet = parent.sheet(0), sub.sheet(0)
    out = xlrd.open_workbook(result.out_path, formatting_info=True).sheet_by_index(0)

    asymmetric = 0
    for row in range(schema.data_row_start, schema.data_row_end):
        for col in schema.value_cols:
            pnum = psheet.cell_type(row, col) == xlrd.XL_CELL_NUMBER
            snum = ssheet.cell_type(row, col) == xlrd.XL_CELL_NUMBER
            if pnum and ssheet.cell_type(row, col) in BLANK:
                assert out.cell_value(row, col) == psheet.cell_value(row, col), (row, col)
                asymmetric += 1
            elif snum and psheet.cell_type(row, col) in BLANK:
                assert out.cell_value(row, col) == ssheet.cell_value(row, col), (row, col)
                asymmetric += 1
    assert asymmetric == 6
