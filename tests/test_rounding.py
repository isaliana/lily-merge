"""2 dp is hardcoded, so the assumption behind it is pinned here — PLAN §1.10."""

from __future__ import annotations

import glob
import os
from decimal import Decimal

import xlrd

from sijia_merge.core.merger import add
from sijia_merge.core.validate import _decimals

from conftest import INPUT_DIR


def test_add_is_two_decimals():
    assert add(0.1, 0.2) == 0.3
    assert add(971.59, 0.0) == 971.59
    assert add(13.6, 0.0) == 13.6
    assert add(115599.11, 301487.71) == 417086.82


def _all_numeric_cells():
    from sijia_merge.core.reader import load
    from sijia_merge.core.sheets import NUMBER
    for path in sorted(glob.glob(os.path.join(INPUT_DIR, "*.xls*"))):
        sheet = load(path).sheet(0)
        for row in range(sheet.nrows):
            for col in range(sheet.ncols):
                if sheet.cell_type(row, col) == NUMBER:
                    yield os.path.basename(path), row, col, sheet.cell_value(row, col)


def test_no_input_value_exceeds_two_decimals():
    """If a future sample carries more precision, this fails loudly rather than truncating."""
    offenders = [c for c in _all_numeric_cells() if _decimals(c[3]) > 2]
    assert not offenders, offenders


def test_total_numeric_cell_count_is_stable():
    assert sum(1 for _ in _all_numeric_cells()) == 855, (
        "sample set changed — re-check the 2 dp assumption"
    )


def test_precision_loss_warning_fires_on_three_decimals(tmp_path):
    from xlutils.copy import copy as xl_copy
    from sijia_merge.core.merger import write_keep_style
    from sijia_merge.core.reader import load
    from sijia_merge.core.validate import validate
    from conftest import PAIRS, path as sample

    parent = load(sample(PAIRS["is"][0]))
    doctored = str(tmp_path / "three_dp.xls")
    book = xl_copy(parent.book)
    schema = parent.schemas[0]
    write_keep_style(book.get_sheet(0), schema.data_row_start, schema.value_cols[0], 1.234)
    book.save(doctored)

    issues = validate(parent, load(doctored), ignore_period=True)
    assert "precision_loss" in {i.code for i in issues}
