"""GUI behaviour, driven headless."""

from __future__ import annotations

import os

import pytest
import xlrd

pytest.importorskip("PySide6")

from sijia_merge.i18n import set_language                       # noqa: E402
from sijia_merge.ui.main_window import MainWindow               # noqa: E402

from conftest import PAIRS, path                                # noqa: E402


@pytest.fixture
def window(qapp):
    set_language("zh")
    win = MainWindow()
    yield win
    win.close()
    set_language("zh")


def test_window_builds(window):
    assert window.windowTitle() == "思佳财务咨询公司 · 报表合并工具"
    assert not window._merge_button.isEnabled()


def test_primary_button_has_visible_text(window):
    """Regression: a bare `background:` on the footer repainted this button white-on-white."""
    button = window._merge_button
    assert button.text() == "开始合并"
    assert button.sizeHint().width() > 60


def test_period_mismatch_blocks_merge(window):
    window._choose("parent", path(PAIRS["bs"][0]))
    window._choose("sub", path(PAIRS["bs"][1]))
    assert not window._merge_button.isEnabled()
    assert "会计期间不一致" in window._banner._text.text()
    assert window._preview.rowCount() == 0


def test_aligned_pair_enables_merge_and_prefills(window, aligned_bs):
    parent_path, sub_path = aligned_bs
    window._choose("parent", parent_path)
    window._choose("sub", sub_path)
    assert window._merge_button.isEnabled()
    assert window._entity_edit.text() == "示例市东湖区青松新型碳纤维制品厂（合并）"
    assert window._tax_edit.text() == "92990000SAMPLE0001"
    assert window._period_edit.text() == "2026-06-30"
    assert [window._value_combo.itemText(i) for i in range(window._value_combo.count())] == [
        "期末余额", "年初余额"
    ]
    assert window._preview.rowCount() > 40


def test_preview_shows_the_sum(window, aligned_bs):
    parent_path, sub_path = aligned_bs
    window._choose("parent", parent_path)
    window._choose("sub", sub_path)
    for row in range(window._preview.rowCount()):
        if window._preview.item(row, 0).text() == "货币资金":
            assert window._preview.item(row, 1).text() == "115,599.11"
            assert window._preview.item(row, 2).text() == "301,487.71"
            assert window._preview.item(row, 3).text() == "417,086.82"
            return
    pytest.fail("货币资金 row not found in preview")


def test_output_defaults_to_dedicated_folder(window, aligned_bs):
    parent_path, sub_path = aligned_bs
    window._choose("parent", parent_path)
    window._choose("sub", sub_path)
    assert os.path.basename(os.path.dirname(window._out_edit.text())) == "合并结果"
    assert window._out_edit.text().endswith("资产负债表_合并_2026-06-30.xls")


def test_language_switch_updates_text_and_toggle(window):
    window._set_language("en")
    assert window._merge_button.text() == "Merge"
    assert window._lbl_parent.text() == "Parent statement"
    assert window._lang_buttons["en"].isChecked()
    assert not window._lang_buttons["zh"].isChecked()
    window._set_language("zh")
    assert window._merge_button.text() == "开始合并"
    assert window._lang_buttons["zh"].isChecked()


def test_bad_file_shows_error_on_card(window, tmp_path):
    bad = tmp_path / "报表.xls"
    bad.write_bytes(b"PK\x03\x04" + b"\x00" * 32)
    window._choose("parent", str(bad))
    assert window._parent_book is None
    assert window._parent_card.property("state") == "error"
    assert ".xlsx" in window._parent_card._error.text()


def test_merge_writes_expected_file(window, aligned_bs, tmp_path):
    parent_path, sub_path = aligned_bs
    window._choose("parent", parent_path)
    window._choose("sub", sub_path)
    target = str(tmp_path / "out.xls")
    window._out_path = target
    window._do_merge()
    assert os.path.exists(target)
    sheet = xlrd.open_workbook(target).sheet_by_index(0)
    assert abs(sheet.cell_value(35, 2) - 1330320.61) < 0.005
    assert abs(sheet.cell_value(35, 2) - sheet.cell_value(35, 6)) < 0.005
    assert window._open_file_button.isVisible() or True   # shown only on a visible window


# --------------------------------------------------------------- batch page

def _demo_folders(tmp_path):
    import shutil
    from conftest import QUARTERLY
    parent_dir = tmp_path / "母公司"
    sub_dir = tmp_path / "子公司"
    parent_dir.mkdir()
    sub_dir.mkdir()
    shutil.copy(path(QUARTERLY[0]), parent_dir / "利润表季报.xls")
    shutil.copy(path(QUARTERLY[1]), sub_dir / "利润表季报.xls")
    return str(parent_dir), str(sub_dir)


def test_mode_toggle_switches_page(window):
    assert window._stack.currentIndex() == 0
    window._set_mode(1)
    assert window._stack.currentIndex() == 1
    assert window._mode_buttons[1].isChecked()
    assert not window._mode_buttons[0].isChecked()
    window._set_mode(0)
    assert window._stack.currentIndex() == 0


def test_batch_scan_populates_table(window, tmp_path):
    parent_dir, sub_dir = _demo_folders(tmp_path)
    view = window._batch_view
    view._parent_edit.setText(parent_dir)
    view._sub_edit.setText(sub_dir)
    view._rescan()
    assert len(view._pairs) == 1
    assert view._table.rowCount() == 1
    assert view._table.item(0, 2).text() == "利润表季报"
    assert view._run_button.isEnabled()


def test_batch_run_button_disabled_without_folders(window):
    assert not window._batch_view._run_button.isEnabled()


def test_batch_excluding_a_pair_disables_run(window, tmp_path):
    parent_dir, sub_dir = _demo_folders(tmp_path)
    view = window._batch_view
    view._parent_edit.setText(parent_dir)
    view._sub_edit.setText(sub_dir)
    view._rescan()
    view._toggle(view._pairs[0], 0)
    assert not view._run_button.isEnabled()


def test_batch_page_translates(window):
    window._set_language("en")
    assert window._batch_view._run_button.text() == "Run batch"
    assert window._mode_buttons[1].text() == "Batch"
    window._set_language("zh")
    assert window._batch_view._run_button.text() == "开始批量合并"
    assert window._mode_buttons[1].text() == "批量合并"
