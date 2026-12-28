# 报表合并工具 · Statement Merger

A desktop app that merges a parent company's and a subsidiary's financial statements into one
combined statement. It reads the Excel exports of Chinese small-business accounting software
and keeps the original formatting intact. Built for 思佳财务咨询公司.

**简介：** 将母公司与子公司的资产负债表、利润表、现金流量表逐项相加，生成合并报表。
支持单份合并与批量合并，自动检查会计期间、项目是否一致，输出文件完整保留原表格式。
界面默认中文，可切换英文；提供 Windows 安装程序，无需安装 Python。

![Main window: a parent and a subsidiary balance sheet loaded, checks passed, preview of the merged figures](docs/screenshot.png)

## What it does

- **Merges the three statements of 小企业会计准则** (资产负债表, 利润表 and 现金流量表),
  monthly or quarterly (季报), in either of the two export layouts seen so far.
- **Keeps the parent file's formatting.** The output is a copy of the parent workbook with only
  the figures overwritten. Fonts, borders, merged cells, column widths and number formats are
  unchanged. A `.xls` parent produces a `.xls` file and a `.xlsx` parent produces a `.xlsx`
  file. The format is detected from the file's contents, not its extension.
- **Checks the files before merging.** A period mismatch, misaligned line items or different
  layouts block the merge. Picking the same file twice, text in a numeric cell or an unbalanced
  source statement raise a warning. After merging it confirms 资产总计 = 负债和所有者权益总计
  and 现金净增加额 + 期初 = 期末.
- **Batch mode.** Point it at a 母公司 folder and a 子公司 folder. It pairs files by the report
  type read from inside each file, merges every pair into a `合并结果_<timestamp>/` folder and
  writes a `合并汇总.txt` summary. One bad pair never stops the others.
- **Never sums the 行次 column.** Value columns are chosen by their header text, so line
  numbers stay as they are.
- **Bilingual interface.** Chinese by default, English on demand, switched live.

The merge is a straight cell-by-cell sum of exactly one parent and one subsidiary. It does not
make consolidation eliminations (内部往来抵销 or 长期股权投资抵销).

## Installing (Windows)

The Windows installer is built by GitHub Actions. To get one, run the **build-windows** workflow
from the Actions tab, or push a `v*` tag. Then download the `SijiaMerge-installer` artifact. A
portable folder is also uploaded, as `SijiaMerge-portable`.

The installer is not code-signed. On first launch Windows SmartScreen shows "Windows 已保护你的电脑";
click 更多信息 → 仍要运行. [`build/安装说明.txt`](build/安装说明.txt) is the end-user guide in
Chinese.

## Development

Requires Python 3.11 or later. Development happens on macOS or Linux, and the Windows build
runs in CI.

```bash
python3 -m venv .venv
.venv/bin/pip install -e ".[gui,dev]"

./run.sh                     # the GUI  (same as: .venv/bin/python -m sijia_merge)
./run_cli.sh -p demo/母公司/资产负债表.xls -s demo/子公司/资产负债表.xls   # the CLI
.venv/bin/pytest -q          # 151 tests, GUI tests run headless
```

CLI options: `--out` sets the output path, `--entity` and `--tax-id` override the merged
statement's header, and `--lang en` switches the language. The development-only
`--ignore-period` flag is never exposed in the GUI. Exit code 0 means the merge was written.

To build locally on a Windows machine, run [`build/build_win.ps1`](build/build_win.ps1). It runs
the tests and PyInstaller (`--onedir`), then prints the Inno Setup command that packages the
installer.

## Sample data

- `input/`: sample exports that the tests run against. They cover both layouts, monthly and
  quarterly files, and a `.xlsx` subsidiary.
- `demo/`: period-aligned pairs for trying the app by hand, generated from `input/` by
  `python tools/make_demo_files.py`.

The samples are **anonymized copies of real exports**. Company names, tax IDs, document metadata
and every figure have been replaced with fictitious ones. Every subtotal and accounting identity
still holds, and the files are otherwise exactly as the accounting software wrote them. Real
client statements must never be committed: keep them in `private/`, which git ignores.

## Project layout

```
src/sijia_merge/
  core/       reading, column detection, validation, pairing, the merge itself
  ui/         PySide6 interface; all styling lives in ui/theme.py
  i18n/       every user-visible string, in Chinese and English
  cli.py      command-line entry point
tests/        pytest suite, run against input/
tools/        demo-file and brand-asset generators
build/        PyInstaller spec, Inno Setup script, Windows build script
```

[`PLAN.md`](PLAN.md) holds the design notes. It records every assumption about the export
format, why it holds, and the bugs found along the way.

## License

[MIT](LICENSE). The 思佳财务咨询公司 name and Sj logo are the firm's branding and are used here
with its permission.
