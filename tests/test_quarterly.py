"""季报 (quarter-end) files differ from the monthly exports in four ways.

Period reads "2026年2季度" (not a date), the sheet is "Sheet1" (no report identity),
the value header is 本季金额, and the sheet is 37 rows rather than 38.
"""

from __future__ import annotations

import xlrd

from sijia_merge.core.merger import default_output_name, merge
from sijia_merge.core.reader import load
from sijia_merge.core.schema import canonical_period, is_generic_sheet_name
from sijia_merge.core.validate import errors, validate, warnings


def test_quarter_periods_parse():
    assert canonical_period("2026年2季度") == "2026-Q2"
    assert canonical_period("2026年第2季度") == "2026-Q2"
    assert canonical_period("2026年第二季度") == "2026-Q2"
    assert canonical_period("2026年四季度") == "2026-Q4"
    assert canonical_period("2026Q2") == "2026-Q2"
    assert canonical_period("2026-Q3") == "2026-Q3"
    assert canonical_period("2026年5季度") is None


def test_generic_sheet_names():
    assert is_generic_sheet_name("Sheet1")
    assert is_generic_sheet_name("工作表1")
    assert not is_generic_sheet_name("资产负债表")


def test_report_label_falls_back_to_title(quarterly_pair):
    """The sheet is literally "Sheet1"; identity must come from the title cell."""
    parent = load(quarterly_pair[0])
    assert parent.schemas[0].sheet_name == "Sheet1"
    assert parent.report_type == "利润表季报"
    assert default_output_name(parent) == "利润表季报_合并_2026-Q2.xls"


def test_quarterly_columns_are_confident(quarterly_pair):
    """本季金额 must be a known value header, not an inferred one."""
    schema = load(quarterly_pair[0]).schemas[0]
    assert schema.headers[2] == "本季金额"
    assert schema.value_cols == [2, 3]
    assert schema.line_no_cols == [1]
    assert schema.confident, "本季金额 should be recognised, not guessed"


def test_quarterly_dimensions(quarterly_pair):
    schema = load(quarterly_pair[0]).schemas[0]
    assert (schema.nrows, schema.ncols) == (37, 4)
    assert schema.header_row == 3
    assert schema.data_row_end < schema.nrows       # footer excluded


def test_matching_quarters_validate_clean(quarterly_pair):
    parent, sub = load(quarterly_pair[0]), load(quarterly_pair[1])
    assert parent.period == sub.period == "2026-Q2"
    issues = validate(parent, sub)
    assert not errors(issues), [i.code for i in errors(issues)]
    assert not warnings(issues), [i.code for i in warnings(issues)]


def test_different_quarters_are_blocked(quarterly_pair, tmp_path):
    """The gate must catch Q1-vs-Q2 exactly as it catches June-vs-July."""
    from xlutils.copy import copy as xl_copy
    from sijia_merge.core.merger import write_keep_style

    parent, sub = load(quarterly_pair[0]), load(quarterly_pair[1])
    doctored = str(tmp_path / "q1.xls")
    book = xl_copy(sub.book)
    write_keep_style(book.get_sheet(0), *sub.metas[0].period_cell, "2026年1季度")
    book.save(doctored)

    other = load(doctored)
    assert other.period == "2026-Q1"
    issues = validate(parent, other)
    assert "period_mismatch" in {i.code for i in errors(issues)}


def test_unreadable_period_warns_instead_of_silently_skipping(quarterly_pair, tmp_path):
    """A period we cannot parse must NOT disable the gate without saying so."""
    from xlutils.copy import copy as xl_copy
    from sijia_merge.core.merger import write_keep_style

    parent, sub = load(quarterly_pair[0]), load(quarterly_pair[1])
    doctored = str(tmp_path / "nonsense.xls")
    book = xl_copy(sub.book)
    write_keep_style(book.get_sheet(0), *sub.metas[0].period_cell, "第二季")
    book.save(doctored)

    other = load(doctored)
    assert other.period is None
    issues = validate(parent, other)
    assert "period_unknown" in {i.code for i in warnings(issues)}


def test_quarterly_merge(quarterly_pair, tmp_path):
    parent, sub = load(quarterly_pair[0]), load(quarterly_pair[1])
    result = merge(parent, sub, str(tmp_path / "q.xls"))
    assert result.cells_summed == 64
    out = xlrd.open_workbook(result.out_path, formatting_info=True).sheet_by_index(0)
    psheet, ssheet = parent.sheet(0), sub.sheet(0)
    assert abs(out.cell_value(4, 2) - (psheet.cell_value(4, 2) + ssheet.cell_value(4, 2))) < 0.005
    assert [out.cell_value(r, 1) for r in range(4, 9)] == [1.0, 2.0, 3.0, 4.0, 5.0]
