"""The merge itself: clone the parent workbook, overwrite value cells with sums.

Two write backends, chosen by the parent's format, because the output always follows the
parent — it is the style donor.

xls:  xlutils.copy + xlwt. xlwt's Worksheet.write() resets the cell's XF index, destroying
      the formatting we cloned (and raising AttributeError if no style is supplied), so every
      write goes through write_keep_style. See PLAN §1.2.
xlsx: openpyxl, which preserves styles natively on load/save.

Both share one rule that is easy to miss: a cell that is BLANK in the parent usually carries
no number format, so writing the subsidiary's figure into it renders as a bare 551574
instead of 551,574.00. Each backend therefore borrows the format from the nearest populated
numeric cell in the same column. See PLAN §1.18.
"""

from __future__ import annotations

import os
import shutil
import tempfile

import xlwt
from xlutils.copy import copy as xl_copy

from .models import MergeOptions, MergeResult
from .reader import LoadedBook
from .sheets import BLANKS, NUMBER
from .validate import identity_issues


# --------------------------------------------------------------------------- shared

def add(left: float, right: float, decimals: int = 2) -> float:
    """Sum two currency values. Hardcoded 2 dp: no input exceeds it (PLAN §1.10)."""
    return round(left + right, decimals)


def _plan(parent: LoadedBook, sub: LoadedBook, index: int, options: MergeOptions):
    """Yield (row, col, kind, value, needs_format) for one sheet. Shared by both backends.

    `kind` is the statistic ("sum" / "fill" / "blank"); `needs_format` is separate, and true
    only when the parent cell was blank — those carry no number format and must borrow one.
    Conflating the two silently reclassified every parent-numeric/subsidiary-blank cell as a
    sum, which is a different number in the summary Lily reads.
    """
    schema = parent.schemas[index]
    psheet, ssheet = parent.sheet(index), sub.sheet(index)
    for row in range(schema.data_row_start, schema.data_row_end):
        for col in schema.value_cols:
            ptype, stype = psheet.cell_type(row, col), ssheet.cell_type(row, col)
            pnum, snum = ptype == NUMBER, stype == NUMBER
            if pnum and snum:
                yield (row, col, "sum",
                       add(psheet.cell_value(row, col), ssheet.cell_value(row, col),
                           options.decimals),
                       False)
            elif pnum != snum:
                other_blank = (stype in BLANKS) if pnum else (ptype in BLANKS)
                if not other_blank:
                    continue                    # text vs number: validate() warned
                value = psheet.cell_value(row, col) if pnum else ssheet.cell_value(row, col)
                yield row, col, "fill", round(value, options.decimals), not pnum
            else:
                yield row, col, "blank", None, False


def _resolved_meta(parent: LoadedBook, index: int, options: MergeOptions):
    meta = parent.metas[index]
    entity = options.entity_name
    if entity is None and meta.entity:
        entity = f"{meta.entity}（合并）"
    return meta, entity


def default_output_name(parent: LoadedBook, period: str | None = None) -> str:
    report = parent.report_type or "合并报表"
    stamp = period or parent.period or ""
    suffix = parent.extension
    return f"{report}_合并_{stamp}{suffix}" if stamp else f"{report}_合并{suffix}"


# --------------------------------------------------------------------------- xls backend

def _xf_index(sheet: xlwt.Worksheet, row: int, col: int) -> int | None:
    cell = sheet.row(row)._Row__cells.get(col)  # noqa: SLF001 - xlwt has no public accessor
    return cell.xf_idx if cell is not None else None


def write_keep_style(sheet: xlwt.Worksheet, row: int, col: int, value: object) -> None:
    """Write a value while preserving the cell's existing formatting."""
    xf_index = _xf_index(sheet, row, col)
    sheet.write(row, col, value)
    if xf_index is not None:
        sheet.row(row)._Row__cells[col].xf_idx = xf_index  # noqa: SLF001


def blank_keep_style(sheet: xlwt.Worksheet, row: int, col: int) -> None:
    """Emit a BIFF BLANK record (xlrd ctype 6) while preserving formatting."""
    xf_index = _xf_index(sheet, row, col)
    sheet.row(row).set_cell_blank(col)
    if xf_index is not None:
        sheet.row(row)._Row__cells[col].xf_idx = xf_index  # noqa: SLF001


def copy_column_widths(out_sheet: xlwt.Worksheet, src_sheet) -> None:
    """Carry over every COLINFO width, including trailing columns holding no cells.

    xlutils.copy only reproduces widths for columns it materialises cells for, so a
    trailing styled column (利润表 col 4) silently falls back to the default width.
    """
    raw = getattr(src_sheet, "raw", src_sheet)
    for col, info in getattr(raw, "colinfo_map", {}).items():
        out_sheet.col(col).width = info.width


def _xls_format_donors(out_sheet, psheet, schema) -> dict[int, list[tuple[int, int]]]:
    """Per value column, the (row, xf_idx) of every cell the parent populated with a number."""
    donors: dict[int, list[tuple[int, int]]] = {}
    for col in schema.value_cols:
        rows = []
        for row in range(schema.data_row_start, schema.data_row_end):
            if psheet.cell_type(row, col) == NUMBER:
                xf = _xf_index(out_sheet, row, col)
                if xf is not None:
                    rows.append((row, xf))
        donors[col] = rows
    return donors


def _nearest_donor(donors: dict[int, list[tuple[int, int]]], col: int, row: int) -> int | None:
    candidates = donors.get(col) or []
    if not candidates:
        return None
    return min(candidates, key=lambda pair: abs(pair[0] - row))[1]


def _merge_xls(parent, sub, out_path, options, result) -> None:
    out_book = xl_copy(parent.book)
    for index, schema in enumerate(parent.schemas):
        psheet = parent.sheet(index)
        out_sheet = out_book.get_sheet(index)
        copy_column_widths(out_sheet, psheet)
        donors = _xls_format_donors(out_sheet, psheet, schema)
        summed = 0

        for row, col, kind, value, needs_format in _plan(parent, sub, index, options):
            if kind == "blank":
                result.both_blank += 1
                continue
            write_keep_style(out_sheet, row, col, value)
            if kind == "sum":
                summed += 1
                result.cells_summed += 1
            else:
                result.blank_as_zero += 1
            if needs_format:
                donor = _nearest_donor(donors, col, row)
                if donor is not None:
                    out_sheet.row(row)._Row__cells[col].xf_idx = donor  # noqa: SLF001

        result.per_sheet[schema.sheet_name] = summed
        meta, entity = _resolved_meta(parent, index, options)
        if meta.entity_cell is not None and entity is not None:
            write_keep_style(out_sheet, *meta.entity_cell, f"{meta.entity_prefix}{entity}")
        if meta.tax_id_cell is not None and options.tax_id is not None:
            write_keep_style(out_sheet, *meta.tax_id_cell, f"{meta.tax_id_prefix}{options.tax_id}")
        if meta.period_cell is not None and options.period is not None:
            write_keep_style(out_sheet, *meta.period_cell, options.period)

    _atomic_save(lambda path: out_book.save(path), out_path, ".xls")


# -------------------------------------------------------------------------- xlsx backend

def _merge_xlsx(parent, sub, out_path, options, result) -> None:
    from copy import copy as _copy

    import openpyxl

    # Reload for writing: the cached read copy was opened data_only, which would drop
    # any formulas on save.
    out_book = openpyxl.load_workbook(parent.path)
    for index, schema in enumerate(parent.schemas):
        psheet = parent.sheet(index)
        ws = out_book[out_book.sheetnames[index]]
        summed = 0

        donor_rows = {
            col: [row for row in range(schema.data_row_start, schema.data_row_end)
                  if psheet.cell_type(row, col) == NUMBER]
            for col in schema.value_cols
        }

        for row, col, kind, value, needs_format in _plan(parent, sub, index, options):
            if kind == "blank":
                result.both_blank += 1
                continue
            cell = ws.cell(row + 1, col + 1)
            cell.value = value
            if kind == "sum":
                summed += 1
                result.cells_summed += 1
            else:
                result.blank_as_zero += 1
            if needs_format:
                rows = donor_rows.get(col) or []
                if rows:
                    nearest = min(rows, key=lambda r: abs(r - row))
                    cell._style = _copy(ws.cell(nearest + 1, col + 1)._style)  # noqa: SLF001

        result.per_sheet[schema.sheet_name] = summed
        meta, entity = _resolved_meta(parent, index, options)
        if meta.entity_cell is not None and entity is not None:
            r, c = meta.entity_cell
            ws.cell(r + 1, c + 1).value = f"{meta.entity_prefix}{entity}"
        if meta.tax_id_cell is not None and options.tax_id is not None:
            r, c = meta.tax_id_cell
            ws.cell(r + 1, c + 1).value = f"{meta.tax_id_prefix}{options.tax_id}"
        if meta.period_cell is not None and options.period is not None:
            r, c = meta.period_cell
            ws.cell(r + 1, c + 1).value = options.period

    _atomic_save(lambda path: out_book.save(path), out_path, ".xlsx")


# --------------------------------------------------------------------------- entry

def merge(
    parent: LoadedBook,
    sub: LoadedBook,
    out_path: str,
    options: MergeOptions | None = None,
) -> MergeResult:
    options = options or MergeOptions()
    result = MergeResult(out_path=out_path)

    if parent.kind == "xlsx":
        _merge_xlsx(parent, sub, out_path, options, result)
    else:
        _merge_xls(parent, sub, out_path, options, result)

    from .reader import load as _load
    verify = _load(out_path)
    for index, schema in enumerate(parent.schemas):
        result.issues.extend(identity_issues(verify.sheet(index), schema, "合并后"))
    return result


def _atomic_save(save, out_path: str, suffix: str) -> None:
    """Write to a temp file beside the target, then replace — never a half-written report."""
    directory = os.path.dirname(os.path.abspath(out_path)) or "."
    os.makedirs(directory, exist_ok=True)
    handle, temp_path = tempfile.mkstemp(suffix=suffix, dir=directory)
    os.close(handle)
    try:
        save(temp_path)
        os.replace(temp_path, out_path)
    except BaseException:
        if os.path.exists(temp_path):
            os.unlink(temp_path)
        raise
