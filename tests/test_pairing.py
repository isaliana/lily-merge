"""Auto-pairing. Filenames are unreliable; report type read from inside the file is not."""

from __future__ import annotations

import os
import shutil

from sijia_merge.core.pairing import (
    discover,
    pair_single_folder,
    pair_two_folders,
    period_divergence,
)

from conftest import INPUT_DIR, PAIRS, QUARTERLY, path

DEMO = os.path.join(os.path.dirname(INPUT_DIR), "demo")


def _two_folders(tmp_path):
    parent_dir = tmp_path / "母公司"
    sub_dir = tmp_path / "子公司"
    parent_dir.mkdir()
    sub_dir.mkdir()
    for out_name, (parent_name, sub_name) in {
        "资产负债表.xls": PAIRS["bs"], "利润表.xls": PAIRS["is"], "现金流量表.xls": PAIRS["cf"]
    }.items():
        shutil.copy(path(parent_name), parent_dir / out_name)
        shutil.copy(path(sub_name), sub_dir / out_name)
    return str(parent_dir), str(sub_dir)


def test_discover_skips_lock_and_hidden_files(tmp_path):
    (tmp_path / "报表.xls").write_bytes(b"\xd0\xcf\x11\xe0" + b"\x00" * 16)
    (tmp_path / "~$报表.xls").write_bytes(b"x")
    (tmp_path / ".DS_Store").write_bytes(b"x")
    (tmp_path / "notes.txt").write_text("x")
    found = [os.path.basename(p) for p in discover(str(tmp_path))]
    assert found == ["报表.xls"]


def test_two_folders_pair_by_report_type(tmp_path):
    parent_dir, sub_dir = _two_folders(tmp_path)
    pairs = pair_two_folders(parent_dir, sub_dir)
    assert len(pairs) == 3
    assert all(p.confidence == 1.0 and p.complete for p in pairs)
    assert {p.report_type for p in pairs} == {"资产负债表", "利润表", "现金流量表"}


def test_missing_counterpart_is_flagged_and_excluded(tmp_path):
    parent_dir, sub_dir = _two_folders(tmp_path)
    os.remove(os.path.join(sub_dir, "利润表.xls"))
    pairs = pair_two_folders(parent_dir, sub_dir)
    orphan = next(p for p in pairs if p.report_type == "利润表")
    assert not orphan.include and orphan.status == "failed"
    assert "pair_no_subsidiary" in {i.code for i in orphan.issues}
    assert sum(1 for p in pairs if p.include) == 2       # the others still run


def test_unreadable_file_does_not_break_the_scan(tmp_path):
    parent_dir, sub_dir = _two_folders(tmp_path)
    (tmp_path / "母公司" / "坏文件.xls").write_bytes(b"PK\x03\x04" + b"\x00" * 32)
    pairs = pair_two_folders(parent_dir, sub_dir)
    assert sum(1 for p in pairs if p.include) == 3
    assert any(p.status == "failed" for p in pairs)


def test_single_folder_pairs_despite_differing_periods_in_filenames(tmp_path):
    """利润表_202606_1.xls + 利润表_202607_2.xls — the stems differ, the report type does not."""
    for key in ("bs", "is", "cf"):
        for name in PAIRS[key]:
            shutil.copy(path(name), tmp_path / os.path.basename(name))
    pairs = {p.report_type: p for p in pair_single_folder(str(tmp_path))}
    for report in ("资产负债表", "利润表", "现金流量表"):
        assert pairs[report].complete, report
        assert pairs[report].confidence == 1.0, report


def test_single_folder_content_fallback_for_untokened_names(tmp_path):
    """季报 files are named by company, with no _1/_2 marker."""
    for name in QUARTERLY:
        shutil.copy(path(name), tmp_path / os.path.basename(name))
    pair = {p.report_type: p for p in pair_single_folder(str(tmp_path))}["利润表季报"]
    assert pair.complete
    assert pair.confidence == 0.7
    assert "pair_by_content" in {i.code for i in pair.issues}


def test_period_divergence_detected(tmp_path):
    parent_dir, sub_dir = _two_folders(tmp_path)
    pairs = pair_two_folders(parent_dir, sub_dir)
    issue = period_divergence(pairs)
    assert issue is not None and issue.code == "batch_period_divergence"


def test_no_divergence_when_periods_agree(tmp_path):
    parent_dir = tmp_path / "母公司"
    sub_dir = tmp_path / "子公司"
    parent_dir.mkdir()
    sub_dir.mkdir()
    shutil.copy(path(QUARTERLY[0]), parent_dir / "利润表季报.xls")
    shutil.copy(path(QUARTERLY[1]), sub_dir / "利润表季报.xls")
    assert period_divergence(pair_two_folders(str(parent_dir), str(sub_dir))) is None
