"""Batch execution: warnings never interrupt, errors never cascade."""

from __future__ import annotations

import os
import shutil

import xlrd

from sijia_merge.core.batch import MANIFEST_NAME, run_batch, timestamp
from sijia_merge.core.pairing import output_dir_for, pair_two_folders

from conftest import PAIRS, QUARTERLY, path


def _folders(tmp_path, aligned=True):
    parent_dir = tmp_path / "母公司"
    sub_dir = tmp_path / "子公司"
    parent_dir.mkdir()
    sub_dir.mkdir()
    shutil.copy(path(QUARTERLY[0]), parent_dir / "利润表季报.xls")
    shutil.copy(path(QUARTERLY[1]), sub_dir / "利润表季报.xls")
    if not aligned:
        shutil.copy(path(PAIRS["bs"][0]), parent_dir / "资产负债表.xls")
        shutil.copy(path(PAIRS["bs"][1]), sub_dir / "资产负债表.xls")
    return str(parent_dir), str(sub_dir)


def test_batch_merges_and_writes_manifest(tmp_path):
    parent_dir, sub_dir = _folders(tmp_path)
    pairs = pair_two_folders(parent_dir, sub_dir)
    out = output_dir_for(str(tmp_path), timestamp())
    result = run_batch(pairs, out)

    assert (result.succeeded, result.failed) == (1, 0)
    assert os.path.exists(os.path.join(out, "利润表季报_合并_2026-Q2.xls"))
    manifest = os.path.join(out, MANIFEST_NAME)
    assert os.path.exists(manifest)
    text = open(manifest, encoding="utf-8-sig").read()
    assert "思佳财务咨询公司" in text and "利润表季报" in text


def test_period_mismatch_fails_only_that_pair(tmp_path):
    """The 资产负债表 pair is a month apart; the 季报 pair still merges."""
    parent_dir, sub_dir = _folders(tmp_path, aligned=False)
    pairs = pair_two_folders(parent_dir, sub_dir)
    result = run_batch(pairs, output_dir_for(str(tmp_path), timestamp()))

    assert result.succeeded == 1
    assert result.failed == 1
    bad = next(p for p in pairs if p.report_type == "资产负债表")
    assert bad.status == "failed"
    assert "period_mismatch" in {i.code for i in bad.issues}
    good = next(p for p in pairs if p.report_type == "利润表季报")
    assert good.status == "ok"


def test_unreadable_file_does_not_stop_the_run(tmp_path):
    parent_dir, sub_dir = _folders(tmp_path)
    (tmp_path / "母公司" / "坏文件.xls").write_bytes(b"PK\x03\x04" + b"\x00" * 32)
    pairs = pair_two_folders(parent_dir, sub_dir)
    result = run_batch(pairs, output_dir_for(str(tmp_path), timestamp()))
    assert result.succeeded == 1


def test_excluded_pairs_are_skipped(tmp_path):
    parent_dir, sub_dir = _folders(tmp_path)
    pairs = pair_two_folders(parent_dir, sub_dir)
    pairs[0].include = False
    result = run_batch(pairs, output_dir_for(str(tmp_path), timestamp()))
    assert result.succeeded == 0 and result.skipped == 1


def test_cancel_skips_the_rest(tmp_path):
    parent_dir, sub_dir = _folders(tmp_path, aligned=False)
    pairs = pair_two_folders(parent_dir, sub_dir)
    result = run_batch(pairs, output_dir_for(str(tmp_path), timestamp()),
                       should_cancel=lambda: True)
    assert result.skipped == len(pairs)
    assert result.total_written == 0


def test_merged_values_are_correct(tmp_path):
    parent_dir, sub_dir = _folders(tmp_path)
    pairs = pair_two_folders(parent_dir, sub_dir)
    out = output_dir_for(str(tmp_path), timestamp())
    run_batch(pairs, out)
    sheet = xlrd.open_workbook(
        os.path.join(out, "利润表季报_合并_2026-Q2.xls")
    ).sheet_by_index(0)
    assert abs(sheet.cell_value(4, 2) - (143228.79 + 123215.65)) < 0.005
    assert [sheet.cell_value(r, 1) for r in range(4, 9)] == [1.0, 2.0, 3.0, 4.0, 5.0]
