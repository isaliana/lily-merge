"""The 恒远 exports: a second layout, and a subsidiary delivered as .xlsx.

Differences from the earlier files:
  header on row 2 (no 纳税人识别号 line) · 编制单位 instead of 核算单位 · no tax ID
  period baked into the sheet name (资产负债表2026年6期) · half-width parens in
  负债和所有者(或股东)权益 · one file is genuinely .xlsx
"""

from __future__ import annotations

import os

import pytest

from sijia_merge.core.merger import default_output_name, merge
from sijia_merge.core.reader import detect_kind, load
from sijia_merge.core.schema import is_item_header, report_label, strip_parens
from sijia_merge.core.sheets import NUMBER
from sijia_merge.core.validate import errors, validate, warnings

from conftest import NEWFMT, XLSX_SUB, path


def test_header_row_is_two(newfmt_pair):
    _, parent_path, _ = newfmt_pair
    schema = load(parent_path).schemas[0]
    assert schema.header_row == 2, "no 纳税人识别号 line, so the header sits one row higher"
    assert schema.data_row_start == 3
    assert schema.confident


def test_entity_read_from_编制单位(newfmt_pair):
    _, parent_path, sub_path = newfmt_pair
    assert load(parent_path).entity == "示例恒远投资有限公司"
    assert load(sub_path).entity == "示例恒远投资有限公司北山县矿业分公司"


def test_no_tax_id_is_tolerated(newfmt_pair):
    _, parent_path, _ = newfmt_pair
    meta = load(parent_path).metas[0]
    assert meta.tax_id is None
    assert meta.tax_id_cell is None


def test_report_label_drops_the_period_baked_into_the_sheet_name():
    assert report_label("资产负债表2026年6期", None) == "资产负债表"
    assert report_label("利润表2026年第2季度", None) == "利润表"
    assert report_label("现金流量表2026年2季度", None) == "现金流量表"
    assert report_label("资产负债表", None) == "资产负债表"
    assert report_label("Sheet1", "利润表季报") == "利润表季报"


def test_parenthetical_variants_of_the_equity_header():
    assert strip_parens("负债和所有者(或股东)权益") == "负债和所有者权益"
    assert strip_parens("负债和所有者权益（或股东权益）") == "负债和所有者权益"
    assert is_item_header("负债和所有者(或股东)权益")
    assert is_item_header("负债和所有者权益（或股东权益）")


def test_balance_sheet_still_finds_two_panels():
    parent = load(path(NEWFMT["bs"][0]))
    schema = parent.schemas[0]
    assert schema.item_cols == [0, 4]
    assert schema.value_cols == [2, 3, 6, 7]
    assert schema.line_no_cols == [1, 5]


def test_new_format_pairs_validate_clean(newfmt_pair):
    _, parent_path, sub_path = newfmt_pair
    issues = validate(load(parent_path), load(sub_path))
    assert not errors(issues), [i.code for i in errors(issues)]
    assert not warnings(issues), [i.code for i in warnings(issues)]


def test_new_format_merges(newfmt_pair, tmp_path):
    key, parent_path, sub_path = newfmt_pair
    parent, sub = load(parent_path), load(sub_path)
    result = merge(parent, sub, str(tmp_path / f"{key}{parent.extension}"))
    assert result.cells_summed > 0
    psheet, ssheet = parent.sheet(0), sub.sheet(0)
    out = load(result.out_path).sheet(0)
    schema = parent.schemas[0]
    for row in range(schema.data_row_start, schema.data_row_end):
        for col in schema.value_cols:
            if psheet.cell_type(row, col) == NUMBER == ssheet.cell_type(row, col):
                expected = round(psheet.cell_value(row, col) + ssheet.cell_value(row, col), 2)
                assert abs(out.cell_value(row, col) - expected) < 0.005, (row, col)


# ------------------------------------------------------------------ .xlsx

def test_format_is_detected_from_content():
    assert detect_kind(path(XLSX_SUB)) == "xlsx"
    assert detect_kind(path(NEWFMT["cf"][0])) == "xls"


def test_mixed_formats_merge(tmp_path):
    """Parent .xls + subsidiary .xlsx — exactly what Lily sent."""
    parent, sub = load(path(NEWFMT["cf"][0])), load(path(XLSX_SUB))
    assert (parent.kind, sub.kind) == ("xls", "xlsx")
    result = merge(parent, sub, str(tmp_path / "mixed.xls"))
    assert result.cells_summed == 24
    out = load(result.out_path).sheet(0)
    assert abs(out.cell_value(7, 3) - (71760.28 + 6600)) < 0.005


def test_output_extension_follows_the_parent(tmp_path):
    xls_parent = load(path(NEWFMT["cf"][0]))
    xlsx_parent = load(path(XLSX_SUB))
    assert default_output_name(xls_parent).endswith(".xls")
    assert default_output_name(xlsx_parent).endswith(".xlsx")


def test_xlsx_parent_writes_xlsx(tmp_path):
    parent, sub = load(path(XLSX_SUB)), load(path(NEWFMT["cf"][0]))
    target = str(tmp_path / "out.xlsx")
    result = merge(parent, sub, target)
    assert os.path.exists(target)
    assert result.cells_summed == 24
    reopened = load(target)
    assert reopened.kind == "xlsx"


# ------------------------------------------ the reported formatting bug

def _unformatted_cells(parent, out_path):
    """Cells the parent left blank that now hold a number with no number format."""
    import xlrd
    book = xlrd.open_workbook(out_path, formatting_info=True)
    sheet = book.sheet_by_index(0)
    psheet, schema = parent.sheet(0), parent.schemas[0]
    bad = []
    for row in range(schema.data_row_start, schema.data_row_end):
        for col in schema.value_cols:
            if psheet.cell_type(row, col) != NUMBER and sheet.cell_type(row, col) == NUMBER:
                fmt = book.format_map[book.xf_list[sheet.cell_xf_index(row, col)].format_key]
                if fmt.format_str == "General":
                    bad.append((row, col, sheet.cell_value(row, col)))
    return bad


def test_blank_parent_cells_still_get_a_number_format(tmp_path):
    """Lily's report: figures landing in cells the parent left blank rendered unformatted.

    A BLANK cell carries no number format, so writing the subsidiary's figure into it showed
    551574 instead of 551,574.00. The value is borrowed from the nearest populated numeric
    cell in the same column.
    """
    parent, sub = load(path(NEWFMT["bs"][0])), load(path(NEWFMT["bs"][1]))
    result = merge(parent, sub, str(tmp_path / "bs.xls"))
    assert result.blank_as_zero > 0, "fixture should exercise the blank-parent path"
    assert _unformatted_cells(parent, result.out_path) == []


def test_xlsx_blank_parent_cells_get_a_number_format(tmp_path):
    import openpyxl
    parent, sub = load(path(XLSX_SUB)), load(path(NEWFMT["cf"][0]))
    target = str(tmp_path / "out.xlsx")
    merge(parent, sub, target)
    ws = openpyxl.load_workbook(target)[parent.sheet(0).name]
    psheet, schema = parent.sheet(0), parent.schemas[0]
    unformatted = [
        (row, col)
        for row in range(schema.data_row_start, schema.data_row_end)
        for col in schema.value_cols
        if psheet.cell_type(row, col) != NUMBER
        and isinstance(ws.cell(row + 1, col + 1).value, (int, float))
        and ws.cell(row + 1, col + 1).number_format == "General"
    ]
    assert unformatted == []
