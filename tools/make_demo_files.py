"""Generate period-aligned demo files for manual testing.

Every pair in input/ is deliberately one month apart (PLAN §1.5), so the hard period gate
refuses all of them — correct behaviour, but it means you can never reach the merge screen
by hand. This writes a demo/ tree with the subsidiary's period patched to match the parent,
laid out as 母公司/ and 子公司/ folders — the structure Lily actually uses.

    python tools/make_demo_files.py
"""

from __future__ import annotations

import os
import shutil
import sys

# Windows consoles default to a legacy code page; printing Chinese would raise
# UnicodeEncodeError before this script finished its job.
for _stream in (sys.stdout, sys.stderr):
    if _stream is not None and hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except (ValueError, OSError):
            pass

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "src"))

from xlutils.copy import copy as xl_copy                       # noqa: E402

from sijia_merge.core.merger import write_keep_style           # noqa: E402
from sijia_merge.core.reader import load                       # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
INPUT = os.path.join(ROOT, "input")
DEMO = os.path.join(ROOT, "demo")

# (output name, parent source, subsidiary source, patch the subsidiary's period?)
PAIRS = [
    ("资产负债表.xls", "资产负债表_202606_1.xls", "资产负债表_202607_2.xls", True),
    ("利润表.xls", "利润表_202606_1.xls", "利润表_202607_2.xls", True),
    ("现金流量表.xls", "现金流量表月报_202607_1.xls", "现金流量表月报_202608_2.xls", True),
    # 季报: both files are already 2026年2季度, so nothing needs patching.
    ("利润表季报.xls",
     "利润表季报_202606_示例市东湖区青松新型碳纤维制品厂.xls",
     "利润表季报_202606_示例启明机械设备有限公司.xls", False),
]


# The 恒远 exports use the newer layout and are already period-aligned, so they are
# copied verbatim into their own folder pair. One subsidiary is genuinely .xlsx.
NEW_FORMAT = [
    ("资产负债表.xls",
     "示例恒远投资有限公司-202606至202606资产负债表-20260824102905.xls",
     "示例恒远投资有限公司北山县矿业分公司-202606至202606资产负债表-20260824102056.xls"),
    ("利润表季报.xls",
     "示例恒远投资有限公司-202602至202602利润表季报-20260824103023.xls",
     "示例恒远投资有限公司北山县矿业分公司-202602至202602利润表季报-20260824102631.xls"),
    ("现金流量表季报.xls",
     "示例恒远投资有限公司-202602至202602标准现金流量表季报-20260824103121.xls",
     "示例恒远投资有限公司北山县矿业分公司-202602至202602标准现金流量表季报-20260824102749.xlsx"),
]


def _write_new_format() -> None:
    parent_dir = os.path.join(DEMO, "新格式-母公司")
    sub_dir = os.path.join(DEMO, "新格式-子公司")
    for directory in (parent_dir, sub_dir):
        os.makedirs(directory, exist_ok=True)
    print("\n新格式 (恒远):")
    for out_name, parent_name, sub_name in NEW_FORMAT:
        shutil.copy(os.path.join(INPUT, parent_name), os.path.join(parent_dir, out_name))
        # keep the real extension — the subsidiary cash flow is genuinely .xlsx
        sub_ext = os.path.splitext(sub_name)[1]
        sub_out = os.path.splitext(out_name)[0] + sub_ext
        shutil.copy(os.path.join(INPUT, sub_name), os.path.join(sub_dir, sub_out))
        print(f"  {out_name:<18} 子公司 {sub_out}")


def main() -> int:
    parent_dir = os.path.join(DEMO, "母公司")
    sub_dir = os.path.join(DEMO, "子公司")
    for directory in (parent_dir, sub_dir):
        os.makedirs(directory, exist_ok=True)

    for out_name, parent_name, sub_name, patch in PAIRS:
        parent = load(os.path.join(INPUT, parent_name))
        sub = load(os.path.join(INPUT, sub_name))

        shutil.copy(parent.path, os.path.join(parent_dir, out_name))

        if patch:
            meta = sub.metas[0]
            if meta.period_cell is None:
                raise SystemExit(f"no period cell found in {sub_name}")
            book = xl_copy(sub.book)
            write_keep_style(book.get_sheet(0), *meta.period_cell, parent.period)
            book.save(os.path.join(sub_dir, out_name))
            note = f"{sub.period} -> {parent.period}"
        else:
            shutil.copy(sub.path, os.path.join(sub_dir, out_name))
            note = f"{sub.period} (already aligned)"

        print(f"  {out_name:<16} 母公司 {parent.period:<11} 子公司 {note}")

    _write_new_format()
    print(f"\nWrote {DEMO}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
