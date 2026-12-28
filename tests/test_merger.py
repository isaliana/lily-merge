"""The merge itself: arithmetic, formatting fidelity, and accounting identities."""

from __future__ import annotations

import xlrd

from sijia_merge.core.merger import add, merge
from sijia_merge.core.models import MergeOptions
from sijia_merge.core.reader import load

from conftest import EXPECTED


def _merge(pair, tmp_path, options=None):
    key, parent_path, sub_path = pair
    parent, sub = load(parent_path), load(sub_path)
    out = str(tmp_path / f"{key}.xls")
    return key, parent, sub, merge(parent, sub, out, options or MergeOptions())


def test_cell_counts_match_measurements(pair, tmp_path):
    key, _, _, result = _merge(pair, tmp_path)
    assert result.cells_summed == EXPECTED[key]["summed"]
    assert result.blank_as_zero == EXPECTED[key]["blank_as_zero"]


def test_values_are_the_sum(pair, tmp_path):
    key, parent, sub, result = _merge(pair, tmp_path)
    schema = parent.schemas[0]
    psheet, ssheet = parent.sheet(0), sub.sheet(0)
    out = xlrd.open_workbook(result.out_path, formatting_info=True).sheet_by_index(0)
    checked = 0
    for row in range(schema.data_row_start, schema.data_row_end):
        for col in schema.value_cols:
            if psheet.cell_type(row, col) == xlrd.XL_CELL_NUMBER == ssheet.cell_type(row, col):
                expected = add(psheet.cell_value(row, col), ssheet.cell_value(row, col))
                assert abs(out.cell_value(row, col) - expected) < 1e-9, (row, col)
                checked += 1
    assert checked == EXPECTED[key]["summed"]


def test_line_number_column_untouched(pair, tmp_path):
    key, parent, _, result = _merge(pair, tmp_path)
    schema, psheet = parent.schemas[0], parent.sheet(0)
    out = xlrd.open_workbook(result.out_path, formatting_info=True).sheet_by_index(0)
    for col in schema.line_no_cols:
        for row in range(schema.data_row_start, schema.data_row_end):
            assert out.cell_value(row, col) == psheet.cell_value(row, col), (row, col)


def test_both_blank_cells_stay_blank(pair, tmp_path):
    key, parent, sub, result = _merge(pair, tmp_path)
    schema = parent.schemas[0]
    psheet, ssheet = parent.sheet(0), sub.sheet(0)
    blank = (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK)
    out = xlrd.open_workbook(result.out_path, formatting_info=True).sheet_by_index(0)
    for row in range(schema.data_row_start, schema.data_row_end):
        for col in schema.value_cols:
            if psheet.cell_type(row, col) in blank and ssheet.cell_type(row, col) in blank:
                assert out.cell_type(row, col) in blank, (row, col)


def test_structural_formatting_preserved(pair, tmp_path):
    key, parent, _, result = _merge(pair, tmp_path)
    src = xlrd.open_workbook(parent.path, formatting_info=True)
    dst = xlrd.open_workbook(result.out_path, formatting_info=True)
    a, b = src.sheet_by_index(0), dst.sheet_by_index(0)
    assert (a.nrows, a.ncols) == (b.nrows, b.ncols)
    assert sorted(a.merged_cells) == sorted(b.merged_cells)
    for col in a.colinfo_map:
        assert a.computed_column_width(col) == b.computed_column_width(col), col
    for row in range(a.nrows):
        left = a.rowinfo_map[row].height if row in a.rowinfo_map else None
        right = b.rowinfo_map[row].height if row in b.rowinfo_map else None
        assert left == right, row


def test_cell_styles_differ_only_on_contentless_cells(pair, tmp_path):
    """xlutils.copy drops the XF on some blank cells (PLAN §1.12).

    Those cells hold no content and sit inside merged ranges or past the used range, so
    nothing visible changes. This test pins the blast radius: if a style difference ever
    appears on a cell that actually has content, it fails.
    """
    key, parent, _, result = _merge(pair, tmp_path)
    src = xlrd.open_workbook(parent.path, formatting_info=True)
    dst = xlrd.open_workbook(result.out_path, formatting_info=True)
    a, b = src.sheet_by_index(0), dst.sheet_by_index(0)
    for row in range(a.nrows):
        for col in range(a.ncols):
            xa, xb = src.xf_list[a.cell_xf_index(row, col)], dst.xf_list[b.cell_xf_index(row, col)]
            fa, fb = src.font_list[xa.font_index], dst.font_list[xb.font_index]
            same = (
                (fa.name, fa.bold, fa.height) == (fb.name, fb.bold, fb.height)
                and src.format_map[xa.format_key].format_str
                == dst.format_map[xb.format_key].format_str
                and (xa.border.left_line_style, xa.border.bottom_line_style)
                == (xb.border.left_line_style, xb.border.bottom_line_style)
                and (xa.alignment.hor_align, xa.alignment.vert_align)
                == (xb.alignment.hor_align, xb.alignment.vert_align)
            )
            if not same:
                assert a.cell_type(row, col) in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK), (
                    f"style changed on a cell WITH content at r{row}c{col}"
                )


def test_balance_sheet_still_balances(tmp_path, request):
    from conftest import PAIRS, path
    parent, sub = load(path(PAIRS["bs"][0])), load(path(PAIRS["bs"][1]))
    result = merge(parent, sub, str(tmp_path / "bs.xls"))
    failures = [i for i in result.issues if i.code == "balance_failed"]
    oks = [i for i in result.issues if i.code == "balance_ok"]
    assert not failures and len(oks) == 2       # 期末 and 年初


def test_cashflow_reconciles(tmp_path):
    from conftest import PAIRS, path
    parent, sub = load(path(PAIRS["cf"][0])), load(path(PAIRS["cf"][1]))
    result = merge(parent, sub, str(tmp_path / "cf.xls"))
    failures = [i for i in result.issues if i.code == "cashflow_failed"]
    oks = [i for i in result.issues if i.code == "cashflow_ok"]
    assert not failures and len(oks) == 2       # 本年累计金额 and 本月金额


def test_entity_defaults_to_parent_plus_merged_suffix(pair, tmp_path):
    key, parent, _, result = _merge(pair, tmp_path)
    out = xlrd.open_workbook(result.out_path).sheet_by_index(0)
    row, col = parent.metas[0].entity_cell
    assert out.cell_value(row, col) == f"核算单位：{parent.metas[0].entity}（合并）"


def test_tax_id_inherits_parent_when_untouched(pair, tmp_path):
    key, parent, _, result = _merge(pair, tmp_path)
    out = xlrd.open_workbook(result.out_path).sheet_by_index(0)
    row, col = parent.metas[0].tax_id_cell
    assert parent.metas[0].tax_id in out.cell_value(row, col)


def test_atomic_save_leaves_no_file_on_failure(pair, tmp_path):
    key, parent, sub, _ = _merge(pair, tmp_path)
    target = tmp_path / "boom.xls"
    import unittest.mock as mock
    with mock.patch("xlwt.Workbook.Workbook.save", side_effect=RuntimeError("disk full")):
        try:
            merge(parent, sub, str(target))
        except RuntimeError:
            pass
    assert not target.exists()
    assert not list(tmp_path.glob("*.tmp"))
