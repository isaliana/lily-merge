"""Command-line entry point — development and scripting. Lily uses the GUI."""

from __future__ import annotations

import argparse
import os
import sys

from .core.merger import default_output_name, merge
from .core.models import MergeOptions
from .core.reader import LoadError, load
from .core.validate import errors, validate, warnings
from .i18n import describe, set_language, tr


def use_utf8_output() -> None:
    """Make stdout/stderr able to carry Chinese on Windows.

    A Windows console defaults to a legacy code page (cp1252 on the CI runners, 936 on a
    Chinese machine), and Python follows it — so printing 已生成 raises UnicodeEncodeError
    and the CLI dies before it can report anything. A frozen --windowed build is worse:
    there is no console at all and the streams can be None, where print() raises
    AttributeError.
    """
    for name in ("stdout", "stderr"):
        stream = getattr(sys, name, None)
        if stream is None:                       # windowed build: nothing attached
            setattr(sys, name, open(os.devnull, "w", encoding="utf-8"))
            continue
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is not None:
            try:
                reconfigure(encoding="utf-8", errors="replace")
            except (ValueError, OSError):        # already detached or not reconfigurable
                pass


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="sijia-merge",
        description="思佳财务咨询公司 · 报表合并工具 / Sijia Statement Merger",
    )
    parser.add_argument("--parent", "-p", required=True, help="母公司报表 .xls")
    parser.add_argument("--sub", "-s", required=True, help="子公司报表 .xls")
    parser.add_argument("--out", "-o", help="输出文件路径（默认自动命名）")
    parser.add_argument("--entity", help="合并后的核算单位（默认：母公司名称（合并））")
    parser.add_argument("--tax-id", help="合并后的纳税人识别号（默认沿用母公司）")
    parser.add_argument("--lang", choices=("zh", "en"), default="zh")
    parser.add_argument(
        "--ignore-period",
        action="store_true",
        help="开发用：忽略会计期间不一致（GUI 永远不会提供此选项）",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    use_utf8_output()
    args = build_parser().parse_args(argv)
    set_language(args.lang)

    try:
        parent = load(args.parent)
        sub = load(args.sub)
    except LoadError as exc:
        print(tr(exc.code, **exc.params), file=sys.stderr)
        return 2

    issues = validate(parent, sub, ignore_period=args.ignore_period)

    blocking = errors(issues)
    if blocking:
        print(tr("cli.blocked"), file=sys.stderr)
        for issue in blocking:
            print(f"  ✕ {describe(issue)}", file=sys.stderr)
            for row in issue.params.get("rows", []):
                print(f"      第 {row['row']} 行: {row['parent']!r} / {row['sub']!r}", file=sys.stderr)
        return 1

    for issue in warnings(issues):
        print(f"  ⚠ {describe(issue)}", file=sys.stderr)

    out_path = args.out or os.path.join(
        os.path.dirname(os.path.abspath(args.parent)), default_output_name(parent)
    )
    options = MergeOptions(
        entity_name=args.entity,
        tax_id=args.tax_id if args.tax_id is not None else parent.metas[0].tax_id,
        ignore_period=args.ignore_period,
    )
    result = merge(parent, sub, out_path, options)

    for issue in result.issues:
        if issue.level != "info":
            print(f"  ⚠ {describe(issue)}", file=sys.stderr)
    print(tr("cli.merged", path=result.out_path))
    print(tr("cli.summary", summed=result.cells_summed,
             blank=result.blank_as_zero, empty=result.both_blank))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
