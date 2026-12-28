"""formatting_info changes reported dimensions — PLAN §1.9.

Opening the two sides of a merge differently yields a false dim_mismatch, which is a
BLOCKING error, so the app would refuse every legitimate pair.
"""

from __future__ import annotations

import xlrd

from sijia_merge.core.reader import load

from conftest import EXPECTED


def test_dims_differ_without_formatting_info(pair):
    key, parent_path, _ = pair
    with_fmt = xlrd.open_workbook(parent_path, formatting_info=True).sheet_by_index(0)
    without = xlrd.open_workbook(parent_path).sheet_by_index(0)
    assert (with_fmt.nrows, with_fmt.ncols) == EXPECTED[key]["dims"]
    if key in ("bs", "cf"):
        assert without.ncols == with_fmt.ncols - 1, "trailing styled column should vanish"
    else:
        assert without.ncols == with_fmt.ncols, "利润表 masks the bug — dims agree either way"


def test_loader_always_uses_formatting_info(pair):
    key, parent_path, sub_path = pair
    parent, sub = load(parent_path), load(sub_path)
    assert (parent.schemas[0].nrows, parent.schemas[0].ncols) == EXPECTED[key]["dims"]
    assert (sub.schemas[0].nrows, sub.schemas[0].ncols) == EXPECTED[key]["dims"]
