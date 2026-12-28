"""Run a whole folder of pairs.

Two rules shape this: a warning never interrupts a run (no modal dialogs mid-batch — they
are recorded per pair and shown in the summary), and an error never cascades (one unreadable
file must not cost Lily the other eleven merges).
"""

from __future__ import annotations

import datetime as _dt
import os
from dataclasses import dataclass, field
from typing import Callable

from .merger import default_output_name, merge
from .models import Issue, MergeOptions
from .pairing import Pair, period_divergence
from .validate import errors, validate, warnings

MANIFEST_NAME = "合并汇总.txt"


@dataclass
class BatchResult:
    out_dir: str
    succeeded: int = 0
    warned: int = 0
    failed: int = 0
    skipped: int = 0
    manifest_path: str | None = None
    issues: list[Issue] = field(default_factory=list)

    @property
    def total_written(self) -> int:
        return self.succeeded + self.warned


def timestamp() -> str:
    return _dt.datetime.now().strftime("%Y%m%d-%H%M")


def run_batch(
    pairs: list[Pair],
    out_dir: str,
    entity_suffix: str = "（合并）",
    on_progress: Callable[[int, Pair], None] | None = None,
    should_cancel: Callable[[], bool] | None = None,
) -> BatchResult:
    result = BatchResult(out_dir=out_dir)
    divergence = period_divergence(pairs)
    if divergence is not None:
        result.issues.append(divergence)

    os.makedirs(out_dir, exist_ok=True)

    for index, pair in enumerate(pairs):
        if should_cancel is not None and should_cancel():
            for remaining in pairs[index:]:
                if remaining.status == "pending":
                    remaining.status = "skipped"
                    result.skipped += 1
            break

        if not pair.include or not pair.complete:
            if pair.status == "pending":
                pair.status = "skipped"
                result.skipped += 1
            elif pair.status == "failed":
                result.failed += 1
            if on_progress:
                on_progress(index, pair)
            continue

        try:
            issues = validate(pair.parent, pair.sub)
            blocking = errors(issues)
            if blocking:
                pair.status = "failed"
                pair.issues.extend(blocking)
                result.failed += 1
            else:
                options = MergeOptions(
                    entity_name=(f"{pair.parent.entity}{entity_suffix}"
                                 if pair.parent.entity else None),
                    tax_id=pair.parent.metas[0].tax_id,
                )
                out_path = os.path.join(out_dir, default_output_name(pair.parent))
                merge_result = merge(pair.parent, pair.sub, out_path, options)
                soft = warnings(issues) + [i for i in merge_result.issues if i.level != "info"]
                pair.issues.extend(soft)
                pair.message = os.path.basename(out_path)
                if soft:
                    pair.status = "warning"
                    result.warned += 1
                else:
                    pair.status = "ok"
                    result.succeeded += 1
        except Exception as exc:  # noqa: BLE001 - one bad file must not kill the batch
            pair.status = "failed"
            pair.issues.append(Issue("error", "merge_crashed", {"detail": str(exc)}))
            result.failed += 1

        if on_progress:
            on_progress(index, pair)

    result.manifest_path = _write_manifest(pairs, result)
    return result


def _write_manifest(pairs: list[Pair], result: BatchResult) -> str | None:
    from ..i18n import describe, tr

    path = os.path.join(result.out_dir, MANIFEST_NAME)
    lines = [
        tr("app.company"),
        tr("batch.manifest_title"),
        _dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "",
        tr("batch.summary", ok=result.succeeded, warned=result.warned, failed=result.failed),
        "",
    ]
    for pair in pairs:
        glyph = {"ok": "✓", "warning": "⚠", "failed": "✕", "skipped": "–"}.get(pair.status, "?")
        lines.append(f"{glyph} {pair.report_type}")
        lines.append(f"    母公司: {os.path.basename(pair.parent_path or '—')}")
        lines.append(f"    子公司: {os.path.basename(pair.sub_path or '—')}")
        if pair.message:
            lines.append(f"    输出:   {pair.message}")
        for issue in pair.issues:
            lines.append(f"    {'✕' if issue.is_error else '⚠'} {describe(issue)}")
        lines.append("")
    for issue in result.issues:
        lines.append(f"⚠ {describe(issue)}")

    try:
        with open(path, "w", encoding="utf-8-sig") as handle:   # BOM so Windows 记事本 reads it
            handle.write("\n".join(lines))
    except OSError:
        return None
    return path
