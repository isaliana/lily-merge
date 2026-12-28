"""Tiny translation layer. Default language is Chinese."""

from __future__ import annotations

from ..core.models import Issue
from .strings import STRINGS

DEFAULT_LANG = "zh"
LANGUAGES = ("zh", "en")

_lang = DEFAULT_LANG


def set_language(lang: str) -> None:
    global _lang
    if lang not in LANGUAGES:
        raise ValueError(f"unsupported language: {lang}")
    _lang = lang


def get_language() -> str:
    return _lang


def tr(key: str, **params: object) -> str:
    entry = STRINGS.get(key)
    if entry is None:
        return key if not params else f"{key} {params}"
    text = entry.get(_lang) or entry.get(DEFAULT_LANG, key)
    try:
        return text.format(**params)
    except (KeyError, IndexError):
        return text


def describe(issue: Issue) -> str:
    return tr(issue.code, **issue.params)
