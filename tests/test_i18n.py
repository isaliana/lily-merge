from __future__ import annotations

import re

import pytest

from sijia_merge.i18n import LANGUAGES, describe, set_language, tr
from sijia_merge.i18n.strings import STRINGS
from sijia_merge.core.models import Issue


@pytest.fixture(autouse=True)
def _reset_language():
    yield
    set_language("zh")


def test_every_key_has_every_language():
    missing = {k: [l for l in LANGUAGES if not v.get(l)] for k, v in STRINGS.items()}
    assert not {k: v for k, v in missing.items() if v}


def test_placeholders_match_across_languages():
    pattern = re.compile(r"\{(\w+)\}")
    for key, entry in STRINGS.items():
        sets = {lang: set(pattern.findall(text)) for lang, text in entry.items()}
        assert len(set(map(frozenset, sets.values()))) == 1, f"{key}: {sets}"


def test_default_is_chinese():
    from sijia_merge.i18n import get_language
    assert get_language() == "zh"


def test_switching_language():
    set_language("en")
    assert "Accounting periods differ" in tr("period_mismatch", parent="a", sub="b")
    set_language("zh")
    assert "会计期间不一致" in tr("period_mismatch", parent="a", sub="b")


def test_describe_issue():
    issue = Issue("error", "period_mismatch", {"parent": "2026-06", "sub": "2026-07"})
    assert "2026-06" in describe(issue) and "2026-07" in describe(issue)


def test_unknown_key_does_not_crash():
    assert tr("no_such_key_at_all") == "no_such_key_at_all"
