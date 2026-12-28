from __future__ import annotations

from sijia_merge.core.reader import load
from sijia_merge.core.validate import errors, validate, warnings

from conftest import path


def codes(issues):
    return {i.code for i in issues}


def test_period_mismatch_is_a_hard_error(pair):
    """Every sample pair is deliberately one month apart — PLAN §1.5."""
    _, parent_path, sub_path = pair
    issues = validate(load(parent_path), load(sub_path))
    assert "period_mismatch" in codes(errors(issues))


def test_ignore_period_downgrades_to_info(pair):
    _, parent_path, sub_path = pair
    issues = validate(load(parent_path), load(sub_path), ignore_period=True)
    assert not errors(issues), [i.code for i in errors(issues)]
    assert "period_mismatch_ignored" in codes(issues)


def test_aligned_pair_has_no_errors(aligned_pair):
    _, parent_path, sub_path = aligned_pair
    issues = validate(load(parent_path), load(sub_path))
    assert not errors(issues), [i.code for i in errors(issues)]


def test_no_item_mismatch_on_real_pairs(pair):
    _, parent_path, sub_path = pair
    issues = validate(load(parent_path), load(sub_path), ignore_period=True)
    assert "item_mismatch" not in codes(issues)


def test_same_file_twice_warns():
    book = load(path("利润表_202606_1.xls"))
    issues = validate(book, load(path("利润表_202606_1.xls")))
    assert "same_path" in codes(issues) or "entity_same" in codes(warnings(issues))


def test_dim_mismatch_detected():
    issues = validate(load(path("资产负债表_202606_1.xls")), load(path("利润表_202606_1.xls")))
    assert "dim_mismatch" in codes(errors(issues))


def test_no_precision_loss_on_real_data(pair):
    _, parent_path, sub_path = pair
    issues = validate(load(parent_path), load(sub_path), ignore_period=True)
    assert "precision_loss" not in codes(issues)
