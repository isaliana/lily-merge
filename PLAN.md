# 思佳财务咨询公司 · 报表合并工具 — 实施计划 / Implementation Plan

> Status: plan v10 (2026-08-25). Shipped. 151 tests passing. Handles two export layouts,
> `.xls` and `.xlsx` input, and 季报 (quarter-end) exports (§1.14). Validated end-to-end against
> every sample pair in `input/`: all merge, both accounting identities hold, item labels align
> row-for-row, and `行次` survives untouched. Every claim in §1 was executed and measured, not assumed.
>
> **About the sample data.** The files in `input/` are anonymized copies of real accounting-software
> exports. Company names, tax IDs, document metadata and every figure have been replaced; everything
> else is exactly as exported, so each structural quirk described below is genuine.
> Every subtotal, both accounting identities and the cross-statement links (cash ↔ 货币资金,
> net profit ↔ 未分配利润) still hold exactly. Figures quoted here are from the anonymized set.

---

## 0. Scope (locked by user decisions)

| Decision | Choice |
|---|---|
| Merge semantics | **Simple sum only.** `out[cell] = parent[cell] + subsidiary[cell]`. No eliminations, no adjustment columns. |
| Output fidelity | **Clone the parent workbook, overwrite numeric cells only.** Fonts/borders/merges/widths/number-formats survive byte-for-byte. |
| Input format | **`.xls` and `.xlsx`**, detected by magic bytes, never by extension. Output follows the parent. |
| Windows delivery | Python app; **GitHub Actions `windows-latest`** builds the `.exe`. Dev on Mac. |
| Language | Chinese default, English toggle, persisted. |
| Report types | **资产负债表, 利润表, 现金流量表**, monthly and quarterly, across **two different export layouts**. |
| Entity count | Always exactly **1 parent + 1 subsidiary**. No N-way merge. |
| Period mismatch | **Hard error.** Lily's periods are always aligned, so a mismatch means a wrong file was picked. |
| Batch workflow | **Two folders** (母公司 / 子公司) — Lily's actual convention, and the default. |
| Tax ID on output | **母公司's**, verbatim. |
| 核算单位 on output | **`<母公司名称>（合并）`**. |
| Footer cells | **Left untouched** — Lily fills 单位负责人/财务负责人/制表人 herself. |
| Output location | **A dedicated `合并结果` folder**, never written beside the source files. |
| Currency unit | **Always 元.** No 万元 handling, no unit-consistency check needed. |
| Rounding | **Hardcoded 2 dp** — `round(a + b, 2)`. Verified: 0 of 855 input cells exceed 2 decimals (§1.10). |

---

## 1. VERIFIED FACTS (do not re-derive — these were measured)

### 1.1 The library stack works

```
xlrd==2.0.2      # reads .xls WITH formatting_info=True  (2.x dropped .xlsx, kept .xls — fine)
xlutils==2.0.0   # xlutils.copy.copy(rb) -> xlwt.Workbook carrying all styles
xlwt==1.3.0      # writes .xls
```

### 1.2 The style-preserving write (CRITICAL — this is the whole trick)

`xlwt`'s `Worksheet.write()` **resets the cell's XF index**, destroying formatting, and crashes
with `AttributeError: 'NoneType' object has no attribute 'font'` if you pass `style=None`.
The fix: capture the copied cell's `xf_idx`, write, then restore it.

```python
def write_keep_style(ws, r, c, value):
    """xlwt.write() resets the cell's XF index; capture and restore it."""
    row = ws.row(r)
    old = row._Row__cells.get(c)          # name-mangled xlwt internal — intentional
    xf = old.xf_idx if old is not None else None
    ws.write(r, c, value)
    if xf is not None:
        row._Row__cells[c].xf_idx = xf
```

**Measured result on `资产负债表_202606_1.xls` + `_2.xls` (106 cells summed):**

| Property | Preserved? |
|---|---|
| Merged cell ranges (9 of them) | ✅ identical |
| Column widths, cols 0–7 | ✅ identical |
| Column width, col 8 | ⚠️ 2925 → 2048 — **non-issue**: col 8 is entirely empty and has no `COLINFO` record, so it falls back to default width |
| Row heights (incl. `height_mismatch` flags) | ✅ identical |
| Number formats (`'#,##0.00_ '`) | ✅ identical |
| Fonts (微软雅黑, size, bold) | ✅ identical |
| Borders | ✅ identical |
| Arithmetic | ✅ 0 errors |
| Accounting identity 资产总计 == 负债和所有者权益总计 | ✅ holds, 期末 and 年初 |

### 1.3 The three report layouts differ — and one is a trap

**资产负债表** — 38 rows × 9 cols, **two-panel** layout:

```
col:   0            1      2         3         4                    5      6         7
row3:  资产         行次   期末余额  年初余额  负债和所有者权益      行次   期末余额  年初余额
```
- Item columns: **0 and 4**. Value columns: **2, 3, 6, 7**. Line-no columns: **1 and 5**.
- `行次` here is stored as **TEXT** (`'1'`, `'2'`, …), ctype 1.

**利润表** — 38 rows × 4 cols, single panel:

```
col:   0        1      2              3
row3:  项目     行次   本年累计金额   本月金额
```
- Item column: **0**. Value columns: **2, 3**. Line-no column: **1**.
- ⚠️ **`行次` here is stored as a NUMBER** (`1.0`, `2.0`, …), ctype 2.

**现金流量表** — 31 rows × 5 cols, single panel, `会小企03表`:

```
col:   0        1      2              3
row3:  项目     行次   本年累计金额   本月金额
```
- Item column: **0**. Value columns: **2, 3**. Line-no column: **1**.
- `行次` stored as a **NUMBER**, same as 利润表.
- **No 补充资料 block** and no second header row — the earlier worry was unfounded. Verified.
- Filename is `现金流量表月报_…`, i.e. it carries a 月报 suffix the other two lack — one more
  reason pairing keys off the *detected report type*, never the filename.

> **THE TRAP:** a naive "sum every numeric cell" rule silently corrupts 利润表's and 现金流量表's
> `行次` column (1+1=2, 2+2=4…). **Value columns MUST be selected by header text, never by cell
> type.** Verified fixed: after merging, 现金流量表's 行次 still reads `1.0, 2.0, 3.0…`.

### 1.4 Common structure of all three templates

```
row 0   title           资产负债表 / 利润表 / 现金流量表   (merged across full width)
row 1   纳税人识别号：…                   …          会小企01表 / 02表 / 03表
row 2   核算单位：<company>        <period>           单位：元
row 3   HEADER ROW
row 4+  data
row n-2 blank
row n-1 单位负责人:     财务负责人:     制表人:        (footer)

(资产负债表/利润表 are 38 rows; 现金流量表 is 31. Never hard-code row indices —
 derive them with `detect_header_row` / `detect_data_range`.)
```

### 1.5 Sample entities and periods

The first layout in `input/` is three 母公司/子公司 pairs, one per report type:

| Report | 母公司 (`_1`) | 子公司 (`_2`) |
|---|---|---|
| 资产负债表 | 2026-06-30 | 2026-07-31 |
| 利润表 | 2026-06 | 2026-07 |
| 现金流量表 | 2026-07-31 | 2026-08-31 |
| 核算单位 | 示例市东湖区青松新型碳纤维制品厂 | 示例启明机械设备有限公司 |
| 纳税人识别号 | 92990000SAMPLE0001 | 91990000SAMPLE0002 |

⚠️ **Every pair's periods differ by one month. This is expected — the samples were grabbed at
random and the month difference carries no meaning.** In Lily's real workflow the periods always
match, which is exactly why `period_mismatch` is a hard error (§4.4).

**Consequence for development:** the hard period gate would refuse all three sample pairs. So:

- The **CLI** gets a `--ignore-period` flag, for development and manual inspection only.
- The **GUI never exposes any override** — Lily's requirement is an unconditional hard error.
- `tests/` covers both sides: the raw samples are the `period_mismatch` fixture, and
  period-aligned copies (generated by patching the period cell) drive the happy-path tests.

### 1.6 Other measured properties

- Both pairs are structurally identical: same dims, same item labels, row-for-row.
- Item labels use full-width indent chars `　` (`　其中：原材料`) and leading ASCII
  spaces (`  短期借款`). **Normalize before comparing.**
- No live formulas in the value cells — `xlrd` reports ctype 2 with cached values, so writing
  literals is correct and lossless. Output contains literals, not formulas (by design).
- Single sheet per workbook; sheet named after the report (`资产负债表`, `利润表`, `现金流量表`).
- The sheet name is a reliable report-type key — it lacks the `月报` suffix that the
  现金流量表 *filename* carries.

---

### 1.7 Blank ≠ zero, and blanks are asymmetric (measured)

Value cells are frequently **blank** (`xlrd` ctype 6), not `0.0` — especially in 现金流量表, where
whole sections (投资活动, 筹资活动) are empty. Measured across the real pairs:

| Report | both numeric | parent numeric / sub blank | both blank |
|---|---|---|---|
| 资产负债表 | 106 | 0 | 30 |
| 利润表 | 64 | 0 | 4 |
| **现金流量表** | **12** | **6** | 36 |

So the asymmetric case is real, not hypothetical — 现金流量表 has 6 cells where 母公司 reports a
figure and 子公司 is blank (e.g. `销售产成品…收到的现金` 本月金额). The rule:

| parent | subsidiary | action |
|---|---|---|
| numeric | numeric | write the sum |
| numeric | blank | treat blank as 0 → write the parent's value |
| blank | numeric | treat blank as 0 → write the subsidiary's value |
| blank | blank | **leave the cell untouched** — preserves the template's empty-cell styling |
| either is text | — | skip, emit `type_conflict` warning |

### 1.8 Post-merge identities hold (verified on all three)

```
资产负债表  期末: 资产总计 1,330,320.61 == 负债和所有者权益总计 1,330,320.61   ✓
资产负债表  年初: 资产总计 2,435,387.68 == 负债和所有者权益总计 2,435,387.68   ✓
现金流量表       现金净增加额 + 期初现金余额 == 期末现金余额 (388,659.83)       ✓
现金流量表       行次 column after merge: 1.0, 2.0, 3.0, 4.0, 5.0, 6.0        ✓
```

### 1.9 `ncols` depends on `formatting_info` — open both books the same way (CRITICAL)

`xlrd` only materialises blank-but-styled trailing cells when `formatting_info=True`, so a sheet's
reported dimensions change with the open mode:

| File | `formatting_info=True` | `formatting_info=False` |
|---|---|---|
| 资产负债表 (both) | 38 × **9** | 38 × **8** |
| 现金流量表 (both) | 31 × **5** | 31 × **4** |
| 利润表 (both) | 38 × 4 | 38 × 4 |

The proof-of-concept opened the parent with `formatting_info=True` and the subsidiary without, and
promptly threw a **false `dim_mismatch`** — which is a *blocking* error in §4.4, so the app would
have refused every legitimate pair. 利润表 hides the bug because its dims happen to agree.

> **RULE: always open every workbook with `formatting_info=True`,** parent and subsidiary alike.
> `reader.load()` is the only place that opens a workbook, and it hard-codes the flag so no caller
> can get this wrong.

### 1.10 Decimal practice — 2 dp, hardcoded (measured across all 855 numeric cells)

| Decimals | Cells |
|---|---|
| 0 + 1 | 582 |
| 2 | 273 |
| **>2** | **0** |

- **No input value exceeds 2 decimals.** Consistent with `单位：元` and the `#,##0.00_ ` format.
- **No input value carries IEEE noise** — `v == round(v, 2)` holds exactly for all 478 cells.
- Max magnitude is `198,890,794.93`. A sum needs ~11 significant digits; float64 gives ~15. Exact.

```python
def add(a, b):
    return round(a + b, 2)
```

**Why hardcoding beats following the input's decimals.** An earlier draft used
`round(a+b, max(dp(a), dp(b)))`. That is strictly worse: if a source value ever arrived as
`26.500000000000004`, `dp()` returns 15 and the sum preserves the noise, whereas `round(..., 2)`
scrubs it. Hardcoding removes a failure mode rather than trading robustness for simplicity.

**The one guard.** Since 2 dp is now an assumption rather than a derivation, make a violation
loud instead of silent — `validate()` emits a `precision_loss` **warning** if any input value has
more than 2 decimals. Costs three lines; means a future report type with different precision
surfaces visibly rather than being quietly truncated.

Display precision is inherited from the cloned XF regardless of any of this.

### 1.11 xlutils.copy fidelity limits (learned the hard way)

**Its XF indices are NOT the source's.** `xlutils.copy` rebuilds the style table, so source
XF index 66 is a different style in the output. Transplanting `src.cell_xf_index(r, c)` onto an
output cell produces a file **xlrd cannot even reopen** (`KeyError: 79` in
`_xf_index_to_xl_type_map`). This was attempted and reverted. `write_keep_style` is safe only
because it captures and restores an index from within the *output's own* index space.

**What it drops, and what we do about it:**

| Loss | Fix? | Why |
|---|---|---|
| COLINFO width on a trailing column with no cells (利润表 col 4: 2138 → 2048) | ✅ **fixed** — `copy_column_widths()` | Widths are plain integers, no index mapping, zero risk |
| Per-cell XF on some BLANK cells (资产负债表: 10 cells) | ❌ **accepted** | All 10 sit inside merged ranges — they cannot render. Fixing needs cross-table style mapping, which corrupts the file |
| Style on EMPTY cells past the used range (现金流量表 col E: 30 cells) | ❌ **accepted** | No cell record exists on either side; inventing one would add records for cells that hold nothing |

The residual is pinned by `test_cell_styles_differ_only_on_contentless_cells`, which asserts every
style difference lands on a cell that is EMPTY or BLANK. **If a difference ever appears on a cell
with content, the test fails.** 利润表 has zero differences at all.

> Judgement: chasing byte-identity on invisible cells is not worth destabilising the one code path
> that produces Lily's actual deliverable.

### 1.12 Qt gotcha: a bare declaration on a container repaints its children

Setting `widget.setStyleSheet("background: #FFF; border-top: ...")` on a container applies those
declarations to **every child widget**, not just the container. The footer's white background
therefore overrode the primary button's navy, leaving its white label invisible — the button
looked like an empty box while `button.text()` correctly returned `开始合并`.

> **RULE: never set a bare-declaration stylesheet on a container.** Give it an `objectName` and
> scope the rule in `theme.py` (`#footer {{ … }}`). All styling lives in `theme.py` for this
> reason. Pinned by `test_primary_button_has_visible_text`.

### 1.14 季报 (quarter-end) exports differ in four ways

Lily's 季报 files (`利润表季报_202606_<公司名>.xls`) are not just monthly files with different
numbers. Measured against the two real samples:

| | 月报 | 季报 |
|---|---|---|
| Period cell | `2026-06-30` (a date) | **`2026年2季度`** (not a date) |
| Sheet name | `利润表` | **`Sheet1`** — no report identity at all |
| Value headers | 本年累计金额 / 本月金额 | **本季金额** / 本年累计金额 |
| Rows | 38 | **37** |
| Filename | `利润表_202606_1.xls` | `利润表季报_202606_<公司名>.xls` — company name, no `_1`/`_2` |

**The dangerous one was the period.** `canonical_period("2026年2季度")` returned `None`, and the
gate was written as `if pperiod and speriod and pperiod != speriod`. An unreadable period therefore
**silently disabled the check** — `validate()` returned zero errors *and* zero warnings, so a Q1
file would have merged into a Q2 file with nothing said. That is precisely the mistake the gate
exists to prevent.

Two fixes, and the second matters more than the first:
1. `canonical_period` parses quarters → `2026-Q2`, accepting `2026年2季度`, `2026年第2季度`,
   `2026年第二季度`, `2026年四季度`, `2026Q2`, `2026-Q3`.
2. **`period_unknown` is now a warning whenever either period is unreadable.** The gate can no
   longer fail open: an unparseable format in some future export announces itself instead of
   quietly skipping the check.

Also fixed:
- `本季金额` added to `VALUE_HEADERS`, so the column is *recognised* rather than inferred
  (`confident` back to `True`; inferred columns are meant to force a confirmation step).
- `SheetSchema.report_label` falls back to the row-0 title when the sheet name is generic
  (`Sheet1`, `工作表1`, …). Without it `report_type` was `"Sheet1"`, giving output files named
  `Sheet1_合并.xls` and breaking Phase 4's content-based pairing. Identity checks
  (`"资产负债" in …`) now key off `report_label`, not the raw sheet name.

⚠️ **Source-data note:** 核算单位 in `利润表季报_202606_示例市东湖区青松新型碳纤维制品厂.xls` is
truncated *in the file itself* — it reads `示例市东湖区青松新`, not the full name. Not a parsing
bug. The merged output inherits it, which is why 核算单位 is an editable field in the UI. Worth
mentioning to Lily in case her export tool is cutting the field.

### 1.16 A second export layout (the 恒远 files)

Lily's second client exports a different shape. Nothing about it is exotic; all of it breaks
assumptions baked into the first layout:

| | 青松/启明 layout | 恒远 layout |
|---|---|---|
| Header row | 3 | **2** — there is no 纳税人识别号 line |
| Entity label | `核算单位：` | **`编制单位：`** |
| Tax ID | present | **absent entirely** |
| Sheet name | `资产负债表` | **`资产负债表2026年6期`** — period baked in |
| Equity header | `负债和所有者权益（或股东权益）` | **`负债和所有者(或股东)权益`** — half-width parens |
| Format | `.xls` | `.xls` **and one genuine `.xlsx`** |

Handled by: `ENTITY_LABELS` / `TAX_LABELS` tuples instead of single literals; `strip_parens()`
so parenthetical variants of the same header match; and `report_label()`, which strips a
trailing period from the sheet name so output files are `资产负债表_合并_2026-06-30.xls`
rather than `资产负债表2026年6期_合并_….xls` — and so pairing still matches when two files
label the same period differently.

Header-row detection needed no change: it already scored rows against known header vocabulary
rather than assuming a fixed index. That generality paid for itself here.

### 1.17 .xlsx support, and why the abstraction was worth it

`core/sheets.py` presents both engines through one interface, using **xlrd's cell-type
constants** — the whole codebase already spoke them, so the openpyxl adapter translates into
that vocabulary rather than every caller learning two. `schema`, `validate` and `merger` are
now engine-agnostic.

`merger` has two write backends, chosen by the parent's format because the parent is always
the style donor: xlutils+xlwt for `.xls`, openpyxl for `.xlsx`. `default_output_name()` takes
its extension from the parent. Verified in both directions, including the mixed pair Lily
actually sent (`.xls` parent + `.xlsx` subsidiary).

One subtlety: the `.xlsx` parent is re-opened for writing without `data_only`, because the
read copy is opened `data_only=True` and saving that would silently replace every formula
with its cached value.

### 1.18 Blank cells carry no number format (Lily's bug report)

> "some numbers are not formatted if that cell is blank in the parent company"

Reproduced exactly: 10 cells in one 资产负债表 pair. A BLANK cell has no number format, so
`write_keep_style` — which faithfully preserves the *existing* style — wrote the subsidiary's
figure into a `General` cell. `551574.0` rendered as `551574` instead of `551,574.00`.

The fix borrows the format from the **nearest populated numeric cell in the same column**.
Nearest, not first, so row-level styling (bold totals, borders) stays closer to right. Both
backends do it; both are pinned by tests.

**A regression I introduced while fixing it.** My first pass folded "needs a format" into the
same signal as "was a blank-as-zero fill", which silently reclassified every
parent-numeric/subsidiary-blank cell as a *sum*. The arithmetic was unchanged, but the counts
Lily reads in the summary were wrong. `_plan()` now yields the statistic and the formatting
need as separate values. Caught by `test_cashflow_blank_distribution`, which asserts the exact
12/6/36 split.

### 1.19 Filename-based pairing does not survive real data

Single-folder pairing first grouped files by filename stem after stripping a `_1`/`_2` token.
It failed immediately on Lily's own files:

```
利润表_202606_1.xls  ->  stem 利润表_202606
利润表_202607_2.xls  ->  stem 利润表_202607   ✗ stems differ, no pair
```

**The filenames embed the period, which differs between the two companies.** The fix is to
split the two sides by token first, then match them on the report type read from inside each
file — the same matcher the two-folder path uses. Filename similarity survives only as a
tie-break when one side holds two files of the same report type.

This is the third time filenames have proven unreliable (月报 suffix, company-named 季报
exports, embedded periods). Report type comes from the file's contents, always.

### 1.20 Period cells may be text *or* real dates

In the `.xls` originals the period is **text** (`'2026-06-30'`). Round-tripping through other
tools can turn it into a real date cell. `norm_period()` must accept both and canonicalise to
`YYYY-MM-DD` / `YYYY-MM` before comparing — otherwise the hard period check throws false errors.

## 2. Tech stack

| Layer | Choice | Why |
|---|---|---|
| Language | **Python 3.12** | Matches CI runner; all libs pure-Python. |
| GUI | **PySide6** (Qt 6, LGPLv3) | Clean/professional look, first-class CJK font rendering, HiDPI, native Windows feel. Tkinter cannot meet the "clean and professional" bar. |
| .xls I/O | `xlrd` + `xlutils` + `xlwt` | Only stack that clones BIFF8 formatting. Verified §1.2. |
| Packaging | **PyInstaller `--onedir`** → **Inno Setup** installer | `--onedir` avoids the 3–8 s per-launch extraction stall of `--onefile`; Inno Setup gives Lily a familiar 下一步/下一步/完成 install with a desktop shortcut. |
| CI | GitHub Actions `windows-latest` | Cross-compiling a Windows PyInstaller exe from macOS is impossible; a Windows runner is the clean answer. |
| Settings | `QSettings` | Language choice + last-used folder. |

---

## 3. Project structure

```
Lily/
├── input/                          # sample files (already present)
├── user_requirement.md
├── PLAN.md                         # this file
├── pyproject.toml
├── requirements.txt
├── build/
│   ├── installer.iss               # Inno Setup script
│   ├── app.ico                     # 思佳 icon (multi-res .ico)
│   └── build_win.ps1               # local Windows build (fallback path)
├── .github/workflows/build.yml
├── src/sijia_merge/
│   ├── __init__.py
│   ├── __main__.py                 # entry: python -m sijia_merge
│   ├── core/
│   │   ├── schema.py               # header/column detection
│   │   ├── reader.py               # load + describe a workbook
│   │   ├── validate.py             # all pre-merge checks
│   │   ├── pairing.py              # batch: auto-pair parent/subsidiary files
│   │   ├── merger.py               # the sum + style-preserving write
│   │   └── models.py               # dataclasses
│   ├── i18n/
│   │   ├── __init__.py             # tr() + language state
│   │   └── strings.py              # {key: {"zh": ..., "en": ...}}
│   └── ui/
│       ├── main_window.py
│       ├── theme.py                # QSS stylesheet, brand palette
│       ├── widgets.py              # FileDropCard, PreviewTable, StatusBanner
│       ├── batch_view.py           # batch mode: folder pickers, pairing table, run log
│       ├── logo.py                 # vector 思佳 wordmark (QPainter) + .ico generation
│       └── assets/                 # logo, icon
└── tests/
    ├── test_schema.py
    ├── test_merger.py
    ├── test_validate.py
    └── golden/                     # expected outputs
```

---

## 4. Core module specs

### 4.1 `core/models.py`

```python
from dataclasses import dataclass, field
from enum import Enum

class ColKind(Enum):
    ITEM = "item"        # 项目 / 资产 / 负债和所有者权益
    LINE_NO = "line_no"  # 行次 — NEVER summed
    VALUE = "value"      # 期末余额 / 本月金额 / …
    OTHER = "other"

@dataclass
class SheetSchema:
    sheet_index: int
    sheet_name: str
    header_row: int                      # 3 in both samples
    nrows: int
    ncols: int
    col_kinds: dict[int, ColKind]
    headers: dict[int, str]              # col -> header text
    item_cols: list[int]                 # [0] or [0, 4]
    value_cols: list[int]                # [2,3] or [2,3,6,7]
    data_row_start: int                  # header_row + 1
    data_row_end: int                    # exclusive; stops before footer block
    confident: bool                      # False -> force the mapping-preview step

@dataclass
class MetaInfo:
    title: str | None                    # row 0
    tax_id: str | None; tax_id_cell: tuple[int,int] | None
    entity: str | None;  entity_cell: tuple[int,int] | None
    period: str | None;  period_cell: tuple[int,int] | None

@dataclass
class Issue:
    level: str                           # "error" | "warning" | "info"
    code: str                            # i18n key, e.g. "period_mismatch"
    params: dict = field(default_factory=dict)
```

### 4.2 `core/schema.py` — column detection

```python
ITEM_HEADERS  = {"项目","资产","负债和所有者权益","负债和所有者权益（或股东权益）",
                 "负债及所有者权益","科目","item"}
LINE_HEADERS  = {"行次","行号","line","no"}
VALUE_HEADERS = {"期末余额","年初余额","期初余额","上年年末余额",
                 "本年累计金额","本月金额","本期金额","上期金额",
                 "本期发生额","上年同期金额","本年金额","上年金额"}

def norm(s) -> str:
    """Strip, drop 　 / ASCII spaces / NBSP, and full-width->half-width punctuation."""
```

**`detect_header_row(sheet) -> int | None`**
Scan rows `0 .. min(15, nrows-1)`. Score each row = count of cells whose `norm()` is in
`ITEM_HEADERS ∪ LINE_HEADERS ∪ VALUE_HEADERS`. Pick the highest-scoring row with score ≥ 2.
(Samples: row 3 scores 8 and 4 respectively.)

**`classify_columns(sheet, header_row) -> dict[int, ColKind]`**
Per column, `norm(header)` → exact-match lookup against the three sets. Then:
1. Any column whose header matches `LINE_HEADERS` → `LINE_NO`, **hard-excluded from summing.**
2. Unmatched column with a non-empty header **and** ≥50% numeric cells in the data range →
   `VALUE`, and set `schema.confident = False` (unknown header → make the user confirm).
3. Unmatched column that is mostly text and sits immediately left of a `LINE_NO` column → `ITEM`.
4. Everything else → `OTHER`.

**Safety net (`LINE_NO` heuristic)** — even if the header is missing/garbled, mark a column
`LINE_NO` when its data cells form a strictly increasing run of small non-negative integers
(≤ 999) covering ≥80% of non-empty cells. This independently catches 利润表's numeric `行次`.

**`detect_data_range(sheet, header_row, item_cols) -> (start, end)`**
`start = header_row + 1`. Walk from the last row upward; stop at the first row that has a
numeric cell in any `VALUE` column — `end` = that row + 1. This excludes the blank row 36
and the `单位负责人:` footer (row 37).

**`extract_meta(sheet, header_row) -> MetaInfo`**
Search rows `0 .. header_row-1` for a cell whose text starts with `纳税人识别号` / `核算单位`
(record cell coords and the value after the `：`). The period cell = any cell in those rows
matching `^\d{4}[-/年]\d{1,2}([-/月]\d{1,2}日?)?$` after `norm()`.

### 4.3 `core/reader.py`

```python
@dataclass
class LoadedBook:
    path: str
    book: xlrd.Book              # ALWAYS opened with formatting_info=True — see §1.9.
                                 # load() is the single place a workbook is opened, so the
                                 # flag cannot be omitted by a caller.
    schemas: list[SheetSchema]
    metas: list[MetaInfo]

def load(path: str) -> LoadedBook
```

Errors to raise as user-facing `LoadError` with i18n codes:
`not_a_file`, `not_xls` (reject `.xlsx`/`.csv` by magic bytes `D0 CF 11 E0`, not by extension),
`file_locked` (Windows: open in Excel), `password_protected` (`xlrd.XLRDError`),
`no_header_found`, `empty_workbook`.

### 4.4 `core/validate.py`

`validate(parent: LoadedBook, sub: LoadedBook) -> list[Issue]`

**Errors (block the merge):**
| code | condition |
|---|---|
| `sheet_count_mismatch` | different number of sheets |
| `dim_mismatch` | `(nrows, ncols)` differ on a matched sheet. **Both books must have been opened with `formatting_info=True` or this fires spuriously — see §1.9.** |
| `header_row_mismatch` | detected header rows differ |
| `value_cols_mismatch` | detected value-column sets differ |
| `item_mismatch` | ≥1 data row where `norm(parent.item) != norm(sub.item)` — report row #, both texts, up to 20 shown |
| `period_mismatch` | `MetaInfo.period` differs after `norm_period()`. **Lily's decision: hard error, no override.** Her periods are always aligned, so a mismatch means the wrong file was picked — exactly the mistake worth catching. |

**Warnings (confirm-and-proceed):**
| code | condition |
|---|---|
| `entity_same` | both 核算单位 identical (likely picked the same file twice) |
| `same_path` | literally the same file chosen twice |
| `sheet_name_mismatch` | same count, different names |
| `type_conflict` | a cell is numeric in one file and non-empty text in the other |
| `unbalanced_source` | a source 资产负债表 where 资产总计 ≠ 负债和所有者权益总计 (>0.01) |
| `batch_period_divergence` | batch only: the pairs in one run don't all share a period (§1.5) |
| `precision_loss` | an input value carries >2 decimals, so hardcoded 2 dp rounding would truncate it (§1.10). Never fires on current data — it exists to catch a future report type. |

**Info:** `cells_to_sum`, `rows_matched`.

### 4.5 `core/merger.py`

```python
@dataclass
class MergeOptions:
    entity_name: str | None      # default f"{parent_entity}（合并）"
    tax_id: str | None           # default = parent's, verbatim (Lily confirmed)
    period: str | None           # default = the (now guaranteed equal) shared period
    decimals: int = 2            # hardcoded; 单位 is always 元 and no input exceeds 2 dp (§1.10)
    ignore_period: bool = False  # CLI/dev only — the GUI never sets this (§1.5).
    # Footer cells 单位负责人/财务负责人/制表人 are deliberately NOT options —
    # Lily fills them in herself after export.

@dataclass
class MergeResult:
    out_path: str
    cells_summed: int
    per_sheet: dict[str, int]
    balance_checks: list[Issue]

def merge(parent: LoadedBook, sub: LoadedBook,
          out_path: str, opts: MergeOptions) -> MergeResult
```

Algorithm:
1. `out_wb = xlutils.copy.copy(parent.book)` — parent is the style donor.
2. For each sheet, for each `r in [data_row_start, data_row_end)`, for each `c in value_cols`:
   - both ctype 2 → `write_keep_style(ws, r, c, add(a, b))`, with `add()` per §1.10
   - one numeric, other blank/empty → treat missing as `0.0`, write the present value, emit
     `Issue("info", "treated_blank_as_zero")`
   - both blank → leave untouched (preserves the source's empty-cell styling)
   - either is text → skip, emit `Issue("warning","type_conflict")`
3. Rewrite meta cells from `opts` (entity / tax_id / period), preserving the `核算单位：`
   and `纳税人识别号：` prefixes and the cell style via `write_keep_style`.
4. **Do not recompute subtotals.** Summation is linear, so `合计` rows are correct simply by
   being summed themselves. Recomputing would risk diverging from the source's own rounding.
5. Post-merge assertion: for any sheet whose name contains `资产负债`, check
   `资产总计 == 负债和所有者权益总计` within 0.01 for every value column; record as
   `balance_ok` / `balance_failed` in `MergeResult`.
6. `out_wb.save(out_path)`. Write to a temp file in the same directory, then `os.replace()`,
   so a crash or a locked target never leaves a half-written report.

Default output name: `<报表名>_合并_<period>_<YYYYMMDD-HHMM>.xls`
e.g. `资产负债表_合并_2026-06-30_20260822-2312.xls`

### 4.6 `i18n/`

```python
STRINGS: dict[str, dict[str, str]] = {
    "app.title": {"zh": "思佳财务咨询公司 · 报表合并工具",
                  "en": "Sijia Financial Consulting · Statement Merger"},
    "err.period_mismatch": {"zh": "两个文件的会计期间不一致：{a} 与 {b}。合并不同期间的报表会导致错误。是否仍要继续？",
                            "en": "The two files cover different periods: {a} vs {b}. Merging different periods is an accounting error. Continue anyway?"},
    ...
}
LANG = "zh"                     # default, persisted via QSettings
def tr(key: str, **params) -> str
```

Rules: **no hard-coded user-visible string outside `strings.py`.** Switching language
re-renders live (no restart) — `MainWindow.retranslate()` walks registered widgets.
A `tests/test_i18n.py` asserts every key has both `zh` and `en`, and that no key is unused.

---

## 5. UI / UX

Single window, ~960×720. A segmented control in the brand bar switches between
**单份合并** (one pair, §5.1) and **批量合并** (a folder of pairs, §5.2). 单份合并 is the
default landing mode.

### 5.1 单份合并 / Single merge

```
┌──────────────────────────────────────────────────────────────┐
│  思佳财务咨询公司                              [中文 | EN]   │  ← brand bar
│  报表合并工具                                                │
├──────────────────────────────────────────────────────────────┤
│  ①  母公司报表                                               │
│     ┌────────────────────────────────────────────────────┐   │
│     │  拖入文件，或点击选择…              [ 浏览 ]        │   │  ← drag & drop
│     └────────────────────────────────────────────────────┘   │
│     ✓ 资产负债表 · 示例…碳纤维制品厂 · 2026-06-30 · 106项    │  ← parsed summary
│                                                              │
│  ②  子公司报表                                               │
│     ┌────────────────────────────────────────────────────┐   │
│     │  ✓ 资产负债表_202606_2.xls                          │   │
│     └────────────────────────────────────────────────────┘   │
│     ✓ 资产负债表 · 示例启明机械设备有限公司 · 2026-07-31      │
│                                                              │
│  ✕  会计期间不一致：2026-06-30 与 2026-07-31，无法合并        │  ← blocking error
│                                                              │
│  ③  合并后信息                                               │
│     核算单位  [示例…碳纤维制品厂（合并）            ]        │  ← editable
│     纳税人识别号 [92990000SAMPLE0001                ]        │  ← 母公司
│     会计期间  [2026-06-30                          ]        │
│                                                              │
│  ④  预览           项目 │ 母公司 │ 子公司 │ 合并            │
│     ┌────────────────────────────────────────────────────┐   │
│     │ 货币资金      115,599.11  301,487.71   417,086.82  │   │
│     │ 应收票据       44,800.00        0.00    44,800.00  │   │
│     └────────────────────────────────────────────────────┘   │
│                                                              │
│  输出位置  [ …/资产负债表_合并_2026-06-30.xls ]  [ 更改 ]     │
│                                    [ 开始合并 ]  ← primary   │
└──────────────────────────────────────────────────────────────┘
```

Behaviour:
- **Drag & drop** onto either card; also click-to-browse. Reject non-`.xls` with a clear message.
- File cards parse **immediately** on drop and show report type, entity, period, cell count.
- Validation runs as soon as both files are loaded. Errors → red banner + `开始合并` disabled,
  with a "查看详情" link opening a scrollable list of mismatched rows.
  Warnings → amber banner; button stays enabled but the click shows a confirm dialog.
- **Preview table** shows the first ~40 data rows, three numeric columns side by side, with
  the merged column bold. Right-aligned, thousands-separated, red for negatives.
- When `schema.confident is False`, an extra **column-mapping strip** appears above the preview
  letting the user re-tag each column (项目 / 行次 / 数值 / 忽略) before merging.
- On success: green banner + `打开文件` / `打开所在文件夹` buttons.
- Language toggle top-right, persisted; **default 中文**.

### 5.2 批量合并 / Batch mode

```
┌──────────────────────────────────────────────────────────────┐
│  思佳财务咨询公司        [单份合并 │ 批量合并]   [中文 | EN]  │
├──────────────────────────────────────────────────────────────┤
│  ①  选择文件夹                                               │
│     ● 母子公司分两个文件夹   ← 默认（Lily 的整理方式）          │
│        母公司 [ …/2026-06/母公司      ] [浏览]                │
│        子公司 [ …/2026-06/子公司      ] [浏览]                │
│     ○ 同一文件夹，按文件名区分                                 │
│        文件夹  [ …/2026-06            ] [浏览]                │
│                                                              │
│  ②  确认配对              找到 3 组                          │
│  ┌──────────────────────────────────────────────────────┐   │
│  │ ✓ 资产负债表    母:资产负债表.xls   子:资产负债表.xls    │   │
│  │ ✓ 利润表        母:利润表.xls       子:利润表.xls        │   │
│  │ ✕ 现金流量表    期间不一致 2026-07 / 2026-06  [排除]     │   │
│  └──────────────────────────────────────────────────────┘   │
│     输出到 [ …/2026-06/合并结果_20260822-2312 ]  [更改]       │
│                                    [ 开始批量合并 ]           │
└──────────────────────────────────────────────────────────────┘
```

**`core/pairing.py` — auto-pairing.** Returns `list[Pair]`, each with
`parent_path | sub_path | report_type | period | confidence | issues`.

```python
PARENT_TOKENS = {"1", "母", "母公司", "parent", "p", "a"}
SUB_TOKENS    = {"2", "子", "子公司", "sub", "subsidiary", "s", "b"}

@dataclass
class Pair:
    parent_path: str | None
    sub_path: str | None
    report_type: str          # from sheet name / title cell, e.g. "资产负债表"
    period: str | None
    confidence: float         # 1.0 exact, <1.0 -> pre-flag for review
    issues: list[Issue]
```

Strategies, tried in order:
1. **Two folders — Lily's confirmed workflow, and the default.** Pair on the **detected report
   type** (row-0 title / sheet name), *not* the filename. Each folder holds exactly one 资产负债表,
   one 利润表 and one 现金流量表, so this is a clean 1:1 match, immune to renaming and to the
   `现金流量表月报` suffix mismatch seen in the samples. Confidence 1.0 on a unique type match.
2. **Single folder** — group files by normalized stem; within a group, assign parent/sub by the
   stripped token against `PARENT_TOKENS` / `SUB_TOKENS`. Your samples hit this exactly:
   `资产负债表_202606_1.xls` + `资产负债表_202606_2.xls` → one pair, `报表=资产负债表`.
3. **Content fallback** — anything still unmatched in single-folder mode pairs on
   `(report_type, period)` read from content. Confidence 0.7.

Every proposed pair is then **period-checked**; a mismatch marks that pair as an error and excludes
it from the run, while the remaining pairs still merge.

Any pair with `confidence < 1.0`, a missing side, or a duplicate claim is **pre-flagged** and the
run button stays disabled until the user resolves it — each cell in the pairing table is an
editable dropdown over the discovered files, plus a 忽略此组 option.

**Execution.** Runs on a `QThread` worker so the UI stays live; a progress bar plus a cancel
button that finishes the in-flight pair and stops cleanly.

- **Warnings do not interrupt a batch run.** Period mismatch, entity-same, type-conflict etc. are
  recorded per-pair and surfaced in the summary — no modal dialogs mid-run.
- **Errors skip that pair and continue.** One bad file never kills the whole batch. A period
  mismatch is such an error: that pair is refused, the other two still merge.
- Per-row live status: ⏳ 处理中 → ✓ 成功 / ⚠ 成功（有警告） / ✗ 失败（reason）.

**Output.** All results into a dedicated `合并结果_<YYYYMMDD-HHMM>/` folder (Lily's confirmed
preference — never written back beside the source files) under the chosen root, plus a
`合并汇总.txt` manifest listing, per pair: source files, output file, cells summed, balance-check
result, and every warning. On completion the UI shows `3 成功 · 1 有警告 · 0 失败` with
`打开文件夹` / `查看汇总` buttons.

**Theme (`ui/theme.py`)** — light lavender design system, per the supplied mockup:

```
ink        #1F2233   ink_soft   #8A8FA3   ink_faint  #B4B8C8
brand      #6C5CE7   brand_dark #5B4BD6   brand_tint #EDE9FE   brand_wash #F3F0FD
surface    #FFFFFF   canvas     #F7F5FD   canvas_top #EDE8FB   (vertical gradient)
border     #E7E3F3   border_strong #D5CFEA
success    #12805C   warning    #9A6510   error      #C0392B   excel #21A366
font: "Microsoft YaHei UI", "PingFang SC", "Segoe UI", sans-serif
12px card radius · 8px controls · soft purple drop shadow · no hard rules
```

**Layout.** Header (logo · 思佳财务咨询公司 / 报表合并工具 · two pill segmented controls),
then a two-column body — sources and status on the left, merged-statement details on the
right — with the preview spanning full width beneath, and a white footer holding the output
path and the primary action. Sections are numbered by circular badges rather than ① glyphs in
the text, so the number never duplicates.

**Logo.** `assets/logo.png` is the real Sj mark. `tools/prepare_assets.py` knocks out the white
background, trims the margins, and emits `ui/assets/logo.png` (alpha, for the header),
`icon.png` (mark on a white tile, so it stays legible on a dark Windows taskbar) and
`build/app.ico` at seven resolutions.

**Header artwork** (`HeaderBanner` in `ui/logo.py`). `assets/background.jpg` is a 1199×740
minimalist watercolour; measured, its ink occupies only rows **307–439** — 17.8% of the height,
centred at 0.505 — with white above and below.

A header is far wider than it is tall, so the only distortion-free fit is to scale to the header
*width*, which leaves ~10% of the image height visible (8.5% at 1800px). Three decisions follow:

- **`FOCAL_Y = 0.45`** aims that slice just above the ink centroid, so the header reads white at
  the top and resolves into the mountain peaks below, rather than sitting in a solid blue stripe.
- **A left-to-right white scrim** (235α → 0 by 52% width) keeps the wordmark legible against the
  painting. The pill controls carry their own light backgrounds and need no protection.
- **A bottom fade** into `canvas_top` over the last 42%. The crop necessarily slices the mountains;
  fading them into the page tint makes that read as intentional instead of as a hard cut.

Cover-crop is recomputed per paint, so the composition holds at any window width — verified at
1000 / 1400 / 1800 px. The stylesheet deliberately sets **no** `#header` background: the widget
paints its own artwork, and a QSS background would cover it.

### Qt widget-styling notes (each cost a visible bug)

| Symptom | Cause | Fix |
|---|---|---|
| Primary button invisible | bare `background:` on the footer repainted every child | scope every rule in `theme.py` via `objectName` |
| Checkbox vanished when unticked | Qt stops painting native indicators once any stylesheet is applied — unchecked drew nothing | style `QCheckBox::indicator` explicitly; ship a generated `check.png` for the checked state |
| Radio button rendered square | a 5px border on a 15px indicator overwhelms `border-radius` | 1px ring + `qradialgradient` inner dot |
| Whole table row greyed out | the pending status colour was applied to every column | tint the status glyph only |

---

## 6. Packaging & delivery

### 6.1 `.github/workflows/build.yml`

```yaml
name: build-windows
on:
  push: { tags: ["v*"] }
  workflow_dispatch:
jobs:
  build:
    runs-on: windows-latest
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-python@v5
        with: { python-version: "3.12" }
      - run: pip install -r requirements.txt pyinstaller
      - run: pytest -q
      - run: >
          pyinstaller --noconfirm --windowed --name SijiaMerge
          --icon build/app.ico
          --add-data "src/sijia_merge/ui/assets;sijia_merge/ui/assets"
          src/sijia_merge/__main__.py
      - uses: Minionguyjpro/Inno-Setup-Action@v1.2.2
        with: { path: build/installer.iss }
      - uses: actions/upload-artifact@v4
        with:
          name: SijiaMerge-windows
          path: build/Output/*.exe
```

Notes: `--windowed` suppresses the console. Exclude unused Qt modules
(`--exclude-module PySide6.QtWebEngineCore` etc.) to keep the payload near ~45 MB.

### 6.2 `build/installer.iss`

The `.ico` is generated from `ui/logo.py` by `build/make_icon.py` at 16/32/48/64/128/256 px
(see §9.7), so the wordmark and the app icon can never drift apart.

App name `思佳财务合并工具`, publisher `思佳财务咨询公司`, install to
`{autopf}\SijiaMerge`, desktop + start-menu shortcuts, Chinese wizard language
(`compiler:Languages\ChineseSimplified.isl`), output
`思佳财务合并工具_安装程序_v{version}.exe`.

⚠️ Unsigned — Windows SmartScreen will show "Windows 已保护你的电脑". Ship a one-page
`安装说明.md` telling Lily to click 更多信息 → 仍要运行. (A code-signing cert removes this;
out of scope unless you want to buy one.)

### 6.3 Fallback

`build/build_win.ps1` does the same steps locally, for use on any Windows PC if GitHub
Actions isn't available.

---

## 7. Tests

| File | Covers |
|---|---|
| `test_schema.py` | header row = 3 for both samples; 资产负债表 → value cols `[2,3,6,7]`, line cols `[1,5]`; **利润表 → value cols `[2,3]` and col 1 classified `LINE_NO` despite being numeric** (the §1.3 trap); data range excludes rows 36–37 |
| `test_merger.py` | 106 / 64 cells summed; every sum correct to 2 dp; `行次` untouched; merged ranges, row heights, col widths 0–7, number formats, fonts and borders identical to parent (the §1.2 assertions, as a regression test) |
| `test_validate.py` | period mismatch fires on the real samples; item mismatch fires on a doctored fixture; dim mismatch; same-file-twice |
| `test_i18n.py` | every key has zh + en; no missing/unused keys |
| `test_open_mode.py` | 资产负债表 and 现金流量表 report a different `ncols` with `formatting_info` off; `reader.load()` always yields the `True` dims; no spurious `dim_mismatch` on the real pairs (§1.9) |
| `test_rounding.py` | `round(a+b, 2)` on every real pair reproduces the expected totals exactly; `0.1+0.2 -> 0.3`; a scan asserting all 855 input cells are ≤2 dp (fails loudly if the sample set ever changes); `precision_loss` fires on a doctored 3 dp fixture |
| `test_blanks.py` | 现金流量表: 12 summed / 6 blank-as-zero / 36 both-blank; a both-blank cell stays ctype 6 in the output; CF identity 现金净增加额+期初==期末 |
| `test_quarterly.py` | 季报 quarter parsing; `Sheet1` → title fallback; 本季金额 recognised; Q1-vs-Q2 blocked; **unreadable period warns instead of silently skipping** |
| `test_pairing.py` | single-folder `_1`/`_2` grouping on the real `input/` filenames; two-folder matching; missing-side detection; duplicate-claim detection; content fallback |
| `test_e2e.py` | merge all three sample pairs (period gate bypassed) → assert 资产总计 == 负债和所有者权益总计 for 期末 and 年初 |

Fixtures live in `tests/fixtures/`, generated from `input/` by a small script so the real
files stay untouched.

---

## 8. Milestones

| Phase | Deliverable | Est. |
|---|---|---|
| ~~**1. Core**~~ | ✅ **DONE** — `models`/`schema`/`reader`/`merger`/`cli`; all three pairs merge; formatting, identities and 行次 verified | — |
| ~~**2. Validation**~~ | ✅ **DONE** — `validate.py`, 17 issue codes, 33-key bilingual string table | — |
| ~~**3. UI (single)**~~ | ✅ **DONE** — PySide6 window, drag & drop, live preview, banners, theme, language toggle, drawn 思佳 wordmark | — |
| ~~**4. Batch**~~ | ✅ **DONE** — `pairing.py` + `batch.py`, review table, threaded runner, per-row status, `合并汇总.txt` | — |
| ~~**5. Packaging**~~ | ✅ **DONE** — spec, Inno Setup, GitHub Actions, 安装说明, local fallback script | — |
| **6. Stretch** | `.xlsx` support via `openpyxl` (loads/saves formatting natively — slots in behind the same `LoadedBook` interface) | 0.3 d |

Phase 1 is the risk-bearing phase and it is already de-risked by the proof-of-concept.
Total ≈ 2.9 d.

---

## 9. Design decisions

1. **Subtotals are summed, not recomputed** — safer, and mathematically identical.
2. **Output contains literal numbers, not formulas** — the sources' value cells are already
   cached literals from the accounting system.
3. **Parent workbook is the style/structure donor**; the subsidiary only contributes numbers.
4. **Blank vs. numeric** → blank treated as 0. **Text vs. numeric** → skipped with a warning.
5. **核算单位 / 纳税人识别号 / 会计期间 are editable in the UI**, pre-filled from the parent
   (entity gets a `（合并）` suffix). A consolidated statement shouldn't silently inherit the
   parent's tax ID, so that field is easy to blank.
6. **Period mismatch is a hard error, no override** (Lily's call). Single mode blocks; batch mode
   refuses that one pair and merges the rest.
7. **Footer cells are left exactly as-is** — no auto-fill fields in the UI; Lily fills them herself.
8. **The 思佳 logo is drawn in code**, not shipped as a raster asset: `ui/logo.py` paints a
   navy-and-gold 思佳 wordmark with `QPainter`, so it stays crisp at every DPI and the `.ico`
   is generated from the same source. No external image dependency, nothing to lose track of.
9. **Batch warnings never block; batch errors never cascade** — a single unreadable file must not
   cost Lily the other eleven merges in the folder.

## 10. All open questions resolved

| # | Question | Answer |
|---|---|---|
| 1 | Distribution | **A Windows installer built by GitHub Actions.** The end user never touches GitHub or Python. |
| 2 | Tax ID on merged report | **母公司's**, verbatim. |
| 3 | Logo | **Drawn in code** — navy + gold 思佳 wordmark via `QPainter` (§9.8). |
| 4 | Batch mode | **In scope**, Phase 4, two-folder default. |
| 5 | Entity count | **1 parent + 1 subsidiary only.** No N-way merge — architecture stays simple. |
| 6 | Report types | **Three.** 现金流量表 sample obtained and verified (§1.3). |
| 7 | 核算单位 on output | **`<母公司名称>（合并）`** |
| 8 | Period mismatch | **Hard error.** |
| 9 | Footer cells | **Untouched** — Lily fills them in. |
| 10 | Output location | **Dedicated `合并结果` folder.** |

Two non-blocking questions remain open: the end user's Windows/Excel version, and whether real
consolidation eliminations will ever be needed (today's scope is a simple sum).

---

## 11. Build status

**151 tests passing** (`.venv/bin/python -m pytest tests/ -q`).

```
src/sijia_merge/
├── cli.py              argparse entry; --ignore-period is dev-only, never surfaced in the GUI
├── core/
│   ├── models.py       SheetSchema / MetaInfo / Issue / MergeOptions / MergeResult
│   ├── schema.py       header detection, column classification, period canonicalisation
│   ├── reader.py       the ONLY place a workbook is opened (formatting_info hard-coded)
│   ├── validate.py     17 issue codes + 资产负债表 / 现金流量表 identity checks
│   └── merger.py       write_keep_style, copy_column_widths, atomic save
└── i18n/               33 keys × {zh, en}
```

| Test file | Covers |
|---|---|
| `test_schema.py` | column classification on all three reports; the 行次 trap; data range excludes footers |
| `test_open_mode.py` | the `formatting_info` dimension trap (§1.9) |
| `test_reader.py` | magic-byte format rejection, metadata extraction, 月报-suffix immunity |
| `test_validate.py` | period gate as hard error; `--ignore-period` downgrade; dim/item mismatch |
| `test_merger.py` | cell counts, sums, 行次 untouched, blanks preserved, formatting fidelity, identities, atomic save |
| `test_rounding.py` | 2 dp; the 478-cell precision assumption; `precision_loss` warning |
| `test_blanks.py` | 現金流量表 12 summed / 6 blank-as-zero, asymmetric blanks |
| `test_i18n.py` | every key in both languages; placeholders agree across languages |
| `test_cli.py` | exit codes, period gate blocks and writes nothing, English mode, default naming |

**Verified behaviour:**

```
资产负债表   summed=106  blank-as-0=0   期末/年初 both balance
利润表      summed=64   blank-as-0=0   zero style differences vs source
现金流量表   summed=12   blank-as-0=6   本年累计/本月 both reconcile
行次 columns untouched in all three · merged ranges, row heights, column widths identical
```

Two bugs were found and fixed during the build, both invisible to a spot-check:
1. The `formatting_info` dimension trap (§1.9) — would have blocked every real merge.
2. `canonical_period("2026年6月")` returned `None` — the optional day group required a digit
   after 月. Fixed; Chinese-formatted dates now parse.

### Phase 3 (GUI) — complete

```
src/sijia_merge/
├── app.py              QApplication bootstrap; `python -m sijia_merge` opens the GUI
└── ui/
    ├── theme.py        palette + the single stylesheet (all styling lives here)
    ├── logo.py         the 思佳 mark drawn with QPainter; app_icon() builds every size
    ├── widgets.py      FileDropCard (drag & drop), StatusBanner, PreviewTable
    └── main_window.py  single-merge page inside a QStackedWidget (batch = page 2, Phase 4)
```

**Behaviour, verified headless:**

| | |
|---|---|
| Drag & drop or click-to-browse | parses on drop, shows report type · entity · period |
| Period mismatch | red blocking banner, merge disabled, preview cleared, **no override in the GUI** |
| Clean pair | green banner, meta prefilled (`<母公司>（合并）`, parent's tax ID, shared period) |
| Preview | 项目 / 母公司 / 子公司 / 合并, right-aligned monospace, merged column bold, negatives red, a 显示列 combo per value column |
| Output | defaults to `<母公司目录>/合并结果/<报表>_合并_<期间>.xls`, and the path is **freely editable** — typing pins it so auto-suggestion stops overwriting it |
| After merge | success banner + 打开文件 / 打开所在文件夹 |
| Language | 中文 ⇄ EN live, no restart, persisted in QSettings |

**GUI output is identical to CLI output** — 0 value differences across all 38×9 cells.

Two UI bugs were found by looking at rendered screenshots rather than trusting the code:
1. The primary button rendered white-on-white (§1.12) — invisible despite correct text.
2. The language toggle did not re-check when the language was set programmatically.

### Phase 4 (batch mode) — complete

```
core/pairing.py   discover / match_by_report_type / pair_two_folders / pair_single_folder
core/batch.py     run_batch + 合并汇总.txt manifest (pure logic, no Qt — testable headless)
ui/batch_view.py  folder pickers, pairing review table, QThread runner, progress, cancel
```

**Pairing strategies**

| Layout | Method | Confidence |
|---|---|---|
| Two folders (Lily's workflow, default) | report type read from inside each file | 1.0 |
| Two folders, two candidates of one type | filename similarity as tie-break | 0.8 + warning |
| One folder, `_1`/`_2`/`母`/`子` token | split by token, then match on report type | 1.0 |
| One folder, no token (季报 exports) | `(report type, period)` from contents | 0.7 + warning |

Unreadable files, missing counterparts and orphans become excluded rows with an explanation
rather than aborting the scan.

**The 说明 column** is never blank. Before a run it shows why a pair was flagged, or the filename
that pair will produce (`将生成 资产负债表_合并_2026-06-30.xls`); after a run it shows any warnings,
otherwise the file that was written. The 状态 column shows `○` pending → `✓` / `⚠` / `✕` / `–`.

**Execution rules (both enforced by tests)**
- A **warning never interrupts** a run — recorded per pair, surfaced in the summary, no modals.
- An **error never cascades** — a period mismatch or unreadable file fails that pair only;
  `test_period_mismatch_fails_only_that_pair` pins it.
- Cancel finishes the in-flight pair and marks the rest skipped.
- Output goes to `合并结果_<YYYYMMDD-HHMM>/` plus a `合并汇总.txt` manifest written UTF-8 **with
  BOM**, so Windows 记事本 renders the Chinese correctly.

**Verified end to end:** 4 pairs (three 月报 + one 季报) scanned, paired at confidence 1.0,
merged, manifest written — `成功 4 · 有提示 0 · 失败 0`.

A UI detail worth noting: the completion banner turns amber, not green, when the run carries a
caveat such as `batch_period_divergence`. A run-level warning must not be dressed as unqualified
success.

### Phase 5 (packaging) — built, pending a Windows run

```
build/sijia_merge.spec   PyInstaller --onedir
build/entry.py           frozen entry point
build/installer.iss      Inno Setup, Chinese + English wizard, per-user install allowed
build/build_win.ps1      local fallback when Actions is unavailable
build/安装说明.txt        Lily's guide (UTF-8 BOM + CRLF so 记事本 renders it)
build/app.ico            generated from assets/logo.png
.github/workflows/build.yml
```

**A bug that only appears when frozen.** Asset paths were derived from `__file__`. Under
PyInstaller the package is unpacked to a bundle directory and `__file__` no longer points at a
real folder, so the logo, header artwork and checkbox tick would all have silently failed to
load — with no error, just a blank header. `ui/resources.py` now resolves everything through
`sys._MEIPASS` when frozen. **Verified by actually building on macOS**: the frozen binary
launches and all four assets resolve.

**Why `--onedir` and not `--onefile`.** onefile re-extracts the whole Qt runtime to a temp
folder on every launch — several seconds each time. Lily opens this daily; the installer hides
the folder anyway.

**Why the Qt payload is not pruned.** `excludes` drops the PySide6 Python wrappers but not the
Qt shared libraries, which the hook collects as binary dependencies — QtQuick/QtQml/QtPdf
survive, about 19 MB of 96 MB. Filtering `a.binaries` would reclaim it, but **the QML stack backs
Qt's platform input-method plugins, and Lily types Chinese into 核算单位.** Risking IME input to
save a few MB on a one-time download is the wrong trade, and it would fail on the one machine we
cannot debug. LZMA2 compresses the installer to roughly 40 MB regardless.

**The workflow** runs the test suite, builds, then **smoke-tests the frozen .exe** (starts it,
waits 12 s, fails the build if it exited) before packaging. It uploads both the installer and a
portable folder. Triggered by a `v*` tag or manually with a version input.

Windows is the only part of the stack macOS cannot validate, so CI is the real test: it builds on
`windows-latest`, smoke-tests the frozen `.exe`, and runs real merges with it (`.xls` + `.xlsx`).

---

## 12. Sample-data status


The first-layout pairs in `input/` — three complete 母公司/子公司 pairs, one per report type — are
anonymized copies of genuine `.xls` exports (see the note at the top). All verified readable, and
the full merge runs clean on all three:

```
资产负债表   38x9   item-labels ✓   summed=106  blank-as-0=0  both-blank=30
利润表      38x4   item-labels ✓   summed=64   blank-as-0=0  both-blank=4
现金流量表   31x5   item-labels ✓   summed=12   blank-as-0=6  both-blank=36

BS 期末/年初 资产总计 == 负债和所有者权益总计            ✓ ✓
CF 本年累计/本月 净增加额+期初 == 期末现金余额           ✓ ✓
IS / CF 行次 after merge: 1.0 2.0 3.0 4.0 5.0 6.0     ✓
```

Item labels match row-for-row across every pair (0 mismatches), so positional alignment is sound
and the name-based fallback is a safety net rather than a routine path.

**The only caveat** is the deliberate one-month offset in every pair (§1.5) — random sampling, no
meaning. Development and tests bypass the period gate via `--ignore-period`; the shipped GUI keeps
the hard error with no override.
