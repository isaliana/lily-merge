from __future__ import annotations

import os
import shutil

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")  # GUI tests run headless

import pytest
import xlrd
from xlutils.copy import copy as xl_copy

from sijia_merge.core.merger import write_keep_style
from sijia_merge.core.reader import load

INPUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "input")

# The 恒远 exports: newer layout (header on row 2, 编制单位, no tax ID, period baked
# into the sheet name) and a subsidiary delivered as .xlsx.
NEWFMT = {
    "bs": ("示例恒远投资有限公司-202606至202606资产负债表-20260824102905.xls",
           "示例恒远投资有限公司北山县矿业分公司-202606至202606资产负债表-20260824102056.xls"),
    "is": ("示例恒远投资有限公司-202602至202602利润表季报-20260824103023.xls",
           "示例恒远投资有限公司北山县矿业分公司-202602至202602利润表季报-20260824102631.xls"),
    "cf": ("示例恒远投资有限公司-202602至202602标准现金流量表季报-20260824103121.xls",
           "示例恒远投资有限公司北山县矿业分公司-202602至202602标准现金流量表季报-20260824102749.xlsx"),
}
XLSX_SUB = NEWFMT["cf"][1]

QUARTERLY = (
    "利润表季报_202606_示例市东湖区青松新型碳纤维制品厂.xls",
    "利润表季报_202606_示例启明机械设备有限公司.xls",
)

PAIRS = {
    "bs": ("资产负债表_202606_1.xls", "资产负债表_202607_2.xls"),
    "is": ("利润表_202606_1.xls", "利润表_202607_2.xls"),
    "cf": ("现金流量表月报_202607_1.xls", "现金流量表月报_202608_2.xls"),
}

# Measured on the real files — PLAN §1.7 / §11.
EXPECTED = {
    "bs": {"sheet": "资产负债表", "summed": 106, "blank_as_zero": 0,
           "value_cols": [2, 3, 6, 7], "item_cols": [0, 4], "line_cols": [1, 5], "dims": (38, 9)},
    "is": {"sheet": "利润表", "summed": 64, "blank_as_zero": 0,
           "value_cols": [2, 3], "item_cols": [0], "line_cols": [1], "dims": (38, 4)},
    "cf": {"sheet": "现金流量表", "summed": 12, "blank_as_zero": 6,
           "value_cols": [2, 3], "item_cols": [0], "line_cols": [1], "dims": (31, 5)},
}


def path(name: str) -> str:
    return os.path.join(INPUT_DIR, name)


@pytest.fixture(params=sorted(PAIRS))
def pair(request):
    key = request.param
    parent_name, sub_name = PAIRS[key]
    return key, path(parent_name), path(sub_name)


@pytest.fixture
def aligned_pair(tmp_path, pair):
    """A period-aligned copy of a pair, so happy-path validation isn't blocked by §1.5."""
    key, parent_path, sub_path = pair
    parent = load(parent_path)
    sub = load(sub_path)
    meta = sub.metas[0]
    out = str(tmp_path / f"aligned_{key}.xls")
    book = xl_copy(sub.book)
    if meta.period_cell is not None:
        write_keep_style(book.get_sheet(0), *meta.period_cell, parent.period)
    book.save(out)
    return key, parent_path, out


@pytest.fixture
def copy_of(tmp_path):
    def _copy(name: str) -> str:
        destination = str(tmp_path / os.path.basename(name))
        shutil.copy(path(name), destination)
        return destination
    return _copy


@pytest.fixture(scope="session")
def qapp():
    pytest.importorskip("PySide6")
    from PySide6.QtWidgets import QApplication

    app = QApplication.instance() or QApplication([])
    yield app


@pytest.fixture
def aligned_bs(tmp_path):
    """The 资产负债表 pair with the subsidiary's period patched to match the parent."""
    parent = load(path(PAIRS["bs"][0]))
    sub = load(path(PAIRS["bs"][1]))
    out = str(tmp_path / "aligned_bs_sub.xls")
    book = xl_copy(sub.book)
    write_keep_style(book.get_sheet(0), *sub.metas[0].period_cell, parent.period)
    book.save(out)
    return path(PAIRS["bs"][0]), out


@pytest.fixture
def quarterly_pair():
    """季报 files: period is "2026年2季度", sheet is Sheet1, header is 本季金额."""
    return path(QUARTERLY[0]), path(QUARTERLY[1])


@pytest.fixture(params=sorted(NEWFMT))
def newfmt_pair(request):
    key = request.param
    parent_name, sub_name = NEWFMT[key]
    return key, path(parent_name), path(sub_name)
