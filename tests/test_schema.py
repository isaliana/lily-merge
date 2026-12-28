"""Column detection — the 行次 trap is the important one (PLAN §1.3)."""

from __future__ import annotations

import xlrd

from sijia_merge.core.models import ColKind
from sijia_merge.core.reader import load
from sijia_merge.core.schema import canonical_period, norm

from conftest import EXPECTED


def test_columns_classified(pair):
    key, parent_path, _ = pair
    schema = load(parent_path).schemas[0]
    expected = EXPECTED[key]
    assert schema.sheet_name == expected["sheet"]
    assert schema.header_row == 3
    assert schema.value_cols == expected["value_cols"]
    assert schema.item_cols == expected["item_cols"]
    assert schema.line_no_cols == expected["line_cols"]
    assert schema.confident


def test_line_number_column_never_a_value_column(pair):
    """利润表/现金流量表 store 行次 as a NUMBER; it must still never be summed."""
    key, parent_path, _ = pair
    book = load(parent_path)
    schema, sheet = book.schemas[0], book.sheet(0)
    for col in schema.line_no_cols:
        assert schema.col_kinds[col] is ColKind.LINE_NO
        assert col not in schema.value_cols
    if key in ("is", "cf"):
        # Section-header rows (一、经营活动…) carry no 行次, so find the first row that does.
        col = schema.line_no_cols[0]
        types = {
            sheet.cell_type(row, col)
            for row in range(schema.data_row_start, schema.data_row_end)
            if sheet.cell_type(row, col) not in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK)
        }
        assert types == {xlrd.XL_CELL_NUMBER}, "fixture should store 行次 as a number"


def test_data_range_excludes_footer(pair):
    key, parent_path, _ = pair
    book = load(parent_path)
    schema, sheet = book.schemas[0], book.sheet(0)
    assert schema.data_row_start == 4
    assert schema.data_row_end == (29 if key == "cf" else 36)
    for row in range(schema.data_row_end, schema.nrows):
        text = norm(sheet.cell_value(row, 0))
        assert "负责人" in text or "制表人" in text or text == ""


def test_norm_folds_indent_characters():
    assert norm("　其中：原材料") == norm("  其中:原材料")
    assert norm("  短期借款") == "短期借款"


def test_canonical_period():
    assert canonical_period("2026-06-30") == "2026-06-30"
    assert canonical_period("2026-06") == "2026-06"
    assert canonical_period("2026年6月") == "2026-06"
    assert canonical_period("2026/6/5") == "2026-06-05"
    assert canonical_period("2026-13") is None
    assert canonical_period("会小企01表") is None
