"""Auto-pair 母公司 and 子公司 files for a batch run.

Pairing keys off the report type read from INSIDE each file, never the filename. Lily's
exports are named inconsistently — 现金流量表月报_202607_1.xls carries a 月报 suffix, and the
季报 files are named after the company with no _1/_2 marker at all — so any filename-based
scheme breaks on real data. Report type comes from the sheet name, or the title cell when the
sheet is a generic "Sheet1".
"""

from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from difflib import SequenceMatcher

from .models import Issue
from .reader import LoadError, LoadedBook, load

OUTPUT_DIR_PREFIX = "合并结果"
PARENT_TOKENS = {"1", "母", "母公司", "parent", "p", "a"}
SUB_TOKENS = {"2", "子", "子公司", "sub", "subsidiary", "s", "b"}
_TOKEN_RE = re.compile(r"[_\-\s（(]*(" + "|".join(sorted(PARENT_TOKENS | SUB_TOKENS, key=len, reverse=True)) + r")[)）\s]*$")


@dataclass
class Pair:
    report_type: str = ""
    parent: LoadedBook | None = None
    sub: LoadedBook | None = None
    parent_path: str | None = None
    sub_path: str | None = None
    period: str | None = None
    confidence: float = 0.0
    issues: list[Issue] = field(default_factory=list)
    include: bool = True
    status: str = "pending"          # pending | ok | warning | failed | skipped
    message: str = ""

    @property
    def complete(self) -> bool:
        return self.parent is not None and self.sub is not None


def discover(directory: str) -> list[str]:
    """Every Excel file in a folder, skipping Excel lock files and our own output folders."""
    if not directory or not os.path.isdir(directory):
        return []
    found = []
    for name in sorted(os.listdir(directory)):
        if name.startswith((".", "~$")):
            continue
        full = os.path.join(directory, name)
        if os.path.isdir(full):
            continue
        if name.lower().endswith((".xls", ".xlsx")):
            found.append(full)
    return found


def _load_all(paths: list[str]) -> tuple[list[LoadedBook], list[Pair]]:
    books, broken = [], []
    for path in paths:
        try:
            books.append(load(path))
        except LoadError as exc:
            broken.append(
                Pair(
                    report_type=os.path.basename(path),
                    parent_path=path,
                    include=False,
                    status="failed",
                    issues=[Issue("error", exc.code, dict(exc.params))],
                )
            )
    return books, broken


def _similarity(left: str, right: str) -> float:
    return SequenceMatcher(None, os.path.basename(left), os.path.basename(right)).ratio()


def _strip_side_token(stem: str) -> tuple[str, str | None]:
    """'资产负债表_202606_1' -> ('资产负债表_202606', '1')"""
    match = _TOKEN_RE.search(stem)
    if not match:
        return stem, None
    return stem[: match.start()].rstrip("_- （("), match.group(1).lower()


def match_by_report_type(
    parent_books: list[LoadedBook], sub_books: list[LoadedBook]
) -> list[Pair]:
    """Pair two known sides on the report type read from inside each file."""
    pairs: list[Pair] = []
    by_type_sub: dict[str, list[LoadedBook]] = {}
    for book in sub_books:
        by_type_sub.setdefault(book.report_type, []).append(book)

    used: set[str] = set()
    for book in parent_books:
        candidates = [b for b in by_type_sub.get(book.report_type, []) if b.path not in used]
        pair = Pair(report_type=book.report_type, parent=book, parent_path=book.path,
                    period=book.period)
        if len(candidates) == 1:
            match, pair.confidence = candidates[0], 1.0
        elif len(candidates) > 1:
            match = max(candidates, key=lambda b: _similarity(book.path, b.path))
            pair.confidence = 0.8
            pair.issues.append(Issue("warning", "pair_ambiguous",
                                     {"report": book.report_type, "count": len(candidates)}))
        else:
            match = None
        if match is not None:
            used.add(match.path)
            pair.sub, pair.sub_path = match, match.path
        else:
            pair.include = False
            pair.status = "failed"
            pair.issues.append(Issue("error", "pair_no_subsidiary", {"report": book.report_type}))
        pairs.append(pair)

    for book in sub_books:
        if book.path not in used and all(p.sub_path != book.path for p in pairs):
            pairs.append(Pair(report_type=book.report_type, sub=book, sub_path=book.path,
                              period=book.period, include=False, status="failed",
                              issues=[Issue("error", "pair_no_parent",
                                            {"report": book.report_type})]))
    return pairs


def pair_two_folders(parent_dir: str, sub_dir: str) -> list[Pair]:
    """Lily's workflow: one folder per company, one file per report type in each."""
    parent_books, broken = _load_all(discover(parent_dir))
    sub_books, broken_subs = _load_all(discover(sub_dir))
    return broken + broken_subs + match_by_report_type(parent_books, sub_books)


def pair_single_folder(directory: str) -> list[Pair]:
    """One folder, sides distinguished by a filename token (_1/_2, 母/子).

    The two sides are split by token first and then matched on report type — NOT on the
    filename stem. Lily's filenames embed the period (利润表_202606_1 vs 利润表_202607_2), so
    the stems of a legitimate pair routinely differ.
    """
    books, pairs = _load_all(discover(directory))

    parent_books: list[LoadedBook] = []
    sub_books: list[LoadedBook] = []
    untokened: list[LoadedBook] = []
    for book in books:
        stem = os.path.splitext(os.path.basename(book.path))[0]
        _, token = _strip_side_token(stem)
        if token in PARENT_TOKENS:
            parent_books.append(book)
        elif token in SUB_TOKENS:
            sub_books.append(book)
        else:
            untokened.append(book)

    if parent_books or sub_books:
        pairs.extend(match_by_report_type(parent_books, sub_books))

    # No side token: fall back to matching on (report type, period).
    by_key: dict[tuple[str, str | None], list[LoadedBook]] = {}
    for book in untokened:
        by_key.setdefault((book.report_type, book.period), []).append(book)
    for (report_type, period), group in by_key.items():
        if len(group) == 2:
            pairs.append(Pair(report_type=report_type, parent=group[0], sub=group[1],
                              parent_path=group[0].path, sub_path=group[1].path,
                              period=period, confidence=0.7,
                              issues=[Issue("warning", "pair_by_content", {"report": report_type})]))
        else:
            for book in group:
                pairs.append(Pair(report_type=report_type, parent=book, parent_path=book.path,
                                  period=book.period, include=False, status="failed",
                                  issues=[Issue("error", "pair_unmatched",
                                                {"name": os.path.basename(book.path)})]))
    return pairs


def period_divergence(pairs: list[Pair]) -> Issue | None:
    """Reports in one run normally share a period; flag it if they don't."""
    periods = {p.period for p in pairs if p.include and p.period}
    if len(periods) > 1:
        return Issue("warning", "batch_period_divergence",
                     {"periods": "、".join(sorted(periods))})
    return None


def output_dir_for(root: str, stamp: str) -> str:
    return os.path.join(root, f"{OUTPUT_DIR_PREFIX}_{stamp}")
