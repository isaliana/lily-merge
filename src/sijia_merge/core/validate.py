"""Pre-merge checks and accounting identities."""

from __future__ import annotations

import os
from decimal import Decimal

import xlrd

from .models import Issue, SheetSchema
from .reader import LoadedBook
from .schema import norm

TOLERANCE = 0.005
MAX_DECIMALS = 2
MAX_REPORTED_ROWS = 20


# --------------------------------------------------------------------------- helpers

def _decimals(value: float) -> int:
    return max(0, -Decimal(repr(value)).as_tuple().exponent)


def _find_row(sheet: xlrd.sheet.Sheet, col: int, needle: str, start: int, end: int) -> int | None:
    for row in range(start, min(end, sheet.nrows)):
        if col < sheet.ncols and needle in norm(sheet.cell_value(row, col)):
            return row
    return None


def panels(schema: SheetSchema) -> list[tuple[int, list[int]]]:
    """Split a sheet into (item_col, value_cols) panels — 资产负债表 has two side by side."""
    items = schema.item_cols
    values = schema.value_cols
    if not items:
        return []
    if len(items) == 1:
        return [(items[0], values)]
    result = []
    for index, item_col in enumerate(items):
        upper = items[index + 1] if index + 1 < len(items) else 10**6
        result.append((item_col, [c for c in values if item_col < c < upper]))
    return result


def identity_issues(
    sheet: xlrd.sheet.Sheet, schema: SheetSchema, label: str
) -> list[Issue]:
    """资产总计 == 负债和所有者权益总计, and 现金净增加额 + 期初 == 期末."""
    issues: list[Issue] = []
    start, end = schema.data_row_start, schema.data_row_end
    sheet_panels = panels(schema)

    if "资产负债" in schema.report_label and len(sheet_panels) == 2:
        (left_col, left_vals), (right_col, right_vals) = sheet_panels
        asset_row = _find_row(sheet, left_col, "资产总计", start, end)
        equity_row = _find_row(sheet, right_col, "总计", start, end)
        if asset_row is not None and equity_row is not None:
            for lcol, rcol in zip(left_vals, right_vals):
                left = sheet.cell_value(asset_row, lcol)
                right = sheet.cell_value(equity_row, rcol)
                if not isinstance(left, (int, float)) or not isinstance(right, (int, float)):
                    continue
                code = "balance_ok" if abs(left - right) <= TOLERANCE else "balance_failed"
                issues.append(
                    Issue(
                        "info" if code == "balance_ok" else "warning",
                        code,
                        {"label": label, "column": schema.headers.get(lcol, str(lcol)),
                         "assets": left, "equity": right},
                    )
                )

    if "现金流量" in schema.report_label and sheet_panels:
        item_col, value_cols = sheet_panels[0]
        net = _find_row(sheet, item_col, "现金净增加额", start, end)
        opening = _find_row(sheet, item_col, "期初现金余额", start, end)
        closing = _find_row(sheet, item_col, "期末现金余额", start, end)
        if None not in (net, opening, closing):
            for col in value_cols:
                values = [sheet.cell_value(r, col) for r in (net, opening, closing)]
                if not all(isinstance(v, (int, float)) for v in values):
                    continue
                lhs, rhs = values[0] + values[1], values[2]
                code = "cashflow_ok" if abs(lhs - rhs) <= TOLERANCE else "cashflow_failed"
                issues.append(
                    Issue(
                        "info" if code == "cashflow_ok" else "warning",
                        code,
                        {"label": label, "column": schema.headers.get(col, str(col)),
                         "computed": lhs, "reported": rhs},
                    )
                )
    return issues


# --------------------------------------------------------------------------- validation

def validate(parent: LoadedBook, sub: LoadedBook, ignore_period: bool = False) -> list[Issue]:
    issues: list[Issue] = []

    if os.path.abspath(parent.path) == os.path.abspath(sub.path):
        issues.append(Issue("warning", "same_path", {"name": parent.name}))

    if len(parent.schemas) != len(sub.schemas):
        issues.append(
            Issue("error", "sheet_count_mismatch",
                  {"parent": len(parent.schemas), "sub": len(sub.schemas)})
        )
        return issues

    for index, (pschema, sschema) in enumerate(zip(parent.schemas, sub.schemas)):
        psheet, ssheet = parent.sheet(index), sub.sheet(index)

        if pschema.sheet_name != sschema.sheet_name:
            issues.append(Issue("warning", "sheet_name_mismatch",
                                {"parent": pschema.sheet_name, "sub": sschema.sheet_name}))

        if (pschema.nrows, pschema.ncols) != (sschema.nrows, sschema.ncols):
            issues.append(Issue("error", "dim_mismatch", {
                "sheet": pschema.sheet_name,
                "parent": f"{pschema.nrows}x{pschema.ncols}",
                "sub": f"{sschema.nrows}x{sschema.ncols}"}))
            continue

        if pschema.header_row != sschema.header_row:
            issues.append(Issue("error", "header_row_mismatch", {
                "sheet": pschema.sheet_name,
                "parent": pschema.header_row, "sub": sschema.header_row}))
            continue

        if pschema.value_cols != sschema.value_cols:
            issues.append(Issue("error", "value_cols_mismatch", {
                "sheet": pschema.sheet_name,
                "parent": str(pschema.value_cols), "sub": str(sschema.value_cols)}))
            continue

        # Item labels, row for row.
        mismatched = []
        for item_col in pschema.item_cols:
            for row in range(pschema.data_row_start, pschema.data_row_end):
                left = norm(psheet.cell_value(row, item_col))
                right = norm(ssheet.cell_value(row, item_col))
                if left != right:
                    mismatched.append({"row": row + 1, "parent": left, "sub": right})
        if mismatched:
            issues.append(Issue("error", "item_mismatch", {
                "sheet": pschema.sheet_name,
                "count": len(mismatched),
                "rows": mismatched[:MAX_REPORTED_ROWS]}))
            continue

        # Cell-level scan: type conflicts and precision.
        summable = conflicts = 0
        for row in range(pschema.data_row_start, pschema.data_row_end):
            for col in pschema.value_cols:
                ptype, stype = psheet.cell_type(row, col), ssheet.cell_type(row, col)
                pnum, snum = ptype == xlrd.XL_CELL_NUMBER, stype == xlrd.XL_CELL_NUMBER
                blank = (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK)
                if pnum or snum:
                    summable += 1
                    for sheet_, type_, is_num in ((psheet, ptype, pnum), (ssheet, stype, snum)):
                        if is_num and _decimals(sheet_.cell_value(row, col)) > MAX_DECIMALS:
                            issues.append(Issue("warning", "precision_loss", {
                                "sheet": pschema.sheet_name, "row": row + 1,
                                "value": sheet_.cell_value(row, col)}))
                if (not pnum and ptype not in blank and snum) or \
                   (not snum and stype not in blank and pnum):
                    conflicts += 1
        if conflicts:
            issues.append(Issue("warning", "type_conflict",
                                {"sheet": pschema.sheet_name, "count": conflicts}))
        issues.append(Issue("info", "cells_to_sum",
                            {"sheet": pschema.sheet_name, "count": summable}))

        for book, sheet, schema, label in (
            (parent, psheet, pschema, "母公司"), (sub, ssheet, sschema, "子公司")
        ):
            issues.extend(i for i in identity_issues(sheet, schema, label) if i.level != "info")

    # Period gate — hard error unless explicitly bypassed for development.
    pperiod, speriod = parent.period, sub.period
    if not pperiod or not speriod:
        # An unreadable period must NOT silently disable the gate: that would let a Q1 file
        # merge into a Q2 file unnoticed, the exact mistake the gate exists to catch.
        issues.append(Issue("warning", "period_unknown", {
            "name": parent.name if not pperiod else sub.name}))
    elif pperiod != speriod:
        issues.append(Issue(
            "info" if ignore_period else "error",
            "period_mismatch_ignored" if ignore_period else "period_mismatch",
            {"parent": pperiod, "sub": speriod}))

    if parent.entity and sub.entity and parent.entity == sub.entity:
        issues.append(Issue("warning", "entity_same", {"entity": parent.entity}))

    return issues


def errors(issues: list[Issue]) -> list[Issue]:
    return [i for i in issues if i.level == "error"]


def warnings(issues: list[Issue]) -> list[Issue]:
    return [i for i in issues if i.level == "warning"]
