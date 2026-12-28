"""Header / column detection.

The whole correctness of the merge rests on picking value columns by HEADER TEXT and never
by cell type: 资产负债表 stores 行次 as text while 利润表 and 现金流量表 store it as a
number, so "sum every numeric cell" silently corrupts the line-number column. See PLAN §1.3.
"""

from __future__ import annotations

import re

import xlrd

from .models import ColKind, MetaInfo, SheetSchema

# --------------------------------------------------------------------------- vocabulary

ITEM_HEADERS = {
    "项目", "资产", "负债和所有者权益", "负债及所有者权益", "负债和股东权益",
    "科目", "item",
}
# 核算单位 (老格式) / 编制单位 (新格式) both name the reporting entity.
ENTITY_LABELS = ("核算单位", "编制单位", "单位名称", "公司名称")
TAX_LABELS = ("纳税人识别号", "纳税人识别代码", "统一社会信用代码")
LINE_HEADERS = {"行次", "行号", "line", "lineno", "no"}
VALUE_HEADERS = {
    # 资产负债表
    "期末余额", "年初余额", "期初余额", "上年年末余额", "年末余额",
    # 利润表 / 现金流量表
    "本年累计金额", "本月金额", "本期金额", "上期金额", "本期发生额",
    "上年同期金额", "本年金额", "上年金额", "本年累计数", "本月数", "金额",
    # 季报 (利润表季报 etc.)
    "本季金额", "本季度金额", "本季数", "本季累计金额", "季初余额", "季末余额",
}

_SPACE_RE = re.compile(r"[\s　\xa0]+")
_PARENS_RE = re.compile(r"[(（][^)）]*[)）]")
_FULLWIDTH = str.maketrans("（）：，、．０１２３４５６７８９", "():,,.0123456789")
_PERIOD_RE = re.compile(r"^(\d{4})[-/年](\d{1,2})[-/月]?(?:(\d{1,2})日?)?$")
# 季报 periods are not dates: "2026年2季度", "2026年第二季度", "2026-Q2", "2026Q2"
_QUARTER_RE = re.compile(r"^(\d{4})[-/年]?第?([1-4一二三四])季度?$|^(\d{4})[-/]?Q([1-4])$", re.I)
_CN_DIGITS = {"一": 1, "二": 2, "三": 3, "四": 4}

# Sheets exported as Sheet1 carry no report identity; fall back to the title cell.
GENERIC_SHEET_NAMES = {"sheet1", "sheet", "工作表1", "工作表", "table1", "表1"}
# Newer exports bake the period into the sheet name: 资产负债表2026年6期,
# 利润表2026年第2季度. Strip it so output filenames stay clean and pairing still
# matches when two files label the same period slightly differently.
_PERIOD_IN_NAME_RE = re.compile(r"\d{4}\s*年?.*$")

MAX_HEADER_SCAN_ROWS = 15


def norm(value: object) -> str:
    """Normalise a cell for comparison: drop all whitespace incl. 　, fold full-width forms."""
    if value is None:
        return ""
    text = str(value).strip()
    text = _SPACE_RE.sub("", text)
    return text.translate(_FULLWIDTH)


# --------------------------------------------------------------------------- period

def strip_parens(text: str) -> str:
    """'负债和所有者(或股东)权益' -> '负债和所有者权益'.

    The same column is headed 负债和所有者权益（或股东权益） in one export and
    负债和所有者(或股东)权益 in another; only the parenthetical differs.
    """
    return _PARENS_RE.sub("", text)


def is_item_header(text: str) -> bool:
    return text in ITEM_HEADERS or strip_parens(text) in ITEM_HEADERS


def is_generic_sheet_name(name: str) -> bool:
    return norm(name).lower() in GENERIC_SHEET_NAMES


def report_label(sheet_name: str, title: str | None) -> str:
    trimmed = _PERIOD_IN_NAME_RE.sub("", norm(sheet_name)).strip()
    if trimmed and len(trimmed) >= 2 and not is_generic_sheet_name(trimmed):
        return trimmed
    if title:
        return _PERIOD_IN_NAME_RE.sub("", norm(title)).strip() or norm(title)
    return sheet_name


def canonical_period(text: str) -> str | None:
    """Canonicalise a period cell.

    '2026-06-30' -> 'YYYY-MM-DD', '2026年6月' -> 'YYYY-MM',
    '2026年2季度' / '2026年第二季度' / '2026Q2' -> 'YYYY-Qn'. None if unrecognised.
    """
    flat = norm(text)

    quarter = _QUARTER_RE.match(flat)
    if quarter:
        year = quarter.group(1) or quarter.group(3)
        raw = quarter.group(2) or quarter.group(4)
        number = _CN_DIGITS.get(raw, None) if raw in _CN_DIGITS else int(raw)
        return f"{year}-Q{number}"

    match = _PERIOD_RE.match(flat)
    if not match:
        return None
    year, month, day = match.group(1), int(match.group(2)), match.group(3)
    if not 1 <= month <= 12:
        return None
    if day is None:
        return f"{year}-{month:02d}"
    if not 1 <= int(day) <= 31:
        return None
    return f"{year}-{month:02d}-{int(day):02d}"


def cell_period(sheet, row: int, col: int) -> str | None:
    """Read a period from a cell that may hold text OR a real date (PLAN §1.11)."""
    ctype = sheet.cell_type(row, col)
    if ctype == xlrd.XL_CELL_DATE:
        moment = sheet.cell_datetime(row, col)
        return moment.strftime("%Y-%m-%d") if moment else None
    if ctype in (xlrd.XL_CELL_TEXT, xlrd.XL_CELL_NUMBER):
        return canonical_period(str(sheet.cell_value(row, col)))
    return None


# --------------------------------------------------------------------------- detection

def detect_header_row(sheet) -> int | None:
    """The row with the most cells matching known header vocabulary (min 2)."""
    best_row, best_score = None, 0
    known = ITEM_HEADERS | LINE_HEADERS | VALUE_HEADERS
    for row in range(min(MAX_HEADER_SCAN_ROWS, sheet.nrows)):
        score = sum(1 for col in range(sheet.ncols) if norm(sheet.cell_value(row, col)) in known)
        if score > best_score:
            best_row, best_score = row, score
    return best_row if best_score >= 2 else None


def _numeric_ratio(sheet, col: int, start: int, end: int) -> float:
    cells = [sheet.cell_type(r, col) for r in range(start, min(end, sheet.nrows))]
    filled = [t for t in cells if t not in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK)]
    if not filled:
        return 0.0
    return sum(1 for t in filled if t == xlrd.XL_CELL_NUMBER) / len(filled)


def _looks_like_line_numbers(sheet, col: int, start: int, end: int) -> bool:
    """Safety net for a 行次 column whose header is missing or garbled (PLAN §4.2)."""
    values: list[float] = []
    for row in range(start, min(end, sheet.nrows)):
        if sheet.cell_type(row, col) == xlrd.XL_CELL_NUMBER:
            values.append(sheet.cell_value(row, col))
        elif sheet.cell_type(row, col) == xlrd.XL_CELL_TEXT:
            text = norm(sheet.cell_value(row, col))
            if text.isdigit():
                values.append(float(text))
    if len(values) < 3:
        return False
    integral = [v for v in values if v == int(v) and 0 <= v <= 999]
    if len(integral) / len(values) < 0.8:
        return False
    return all(b > a for a, b in zip(integral, integral[1:]))


def classify_columns(
    sheet, header_row: int, data_start: int, data_end: int
) -> tuple[dict[int, ColKind], dict[int, str], bool]:
    kinds: dict[int, ColKind] = {}
    headers: dict[int, str] = {}
    confident = True

    for col in range(sheet.ncols):
        text = norm(sheet.cell_value(header_row, col))
        headers[col] = text
        if text in LINE_HEADERS:
            kinds[col] = ColKind.LINE_NO
        elif text in VALUE_HEADERS:
            kinds[col] = ColKind.VALUE
        elif is_item_header(text):
            kinds[col] = ColKind.ITEM
        else:
            kinds[col] = ColKind.OTHER

    # Unknown-header columns: infer, and drop confidence so the UI asks for confirmation.
    for col in range(sheet.ncols):
        if kinds[col] is not ColKind.OTHER or not headers[col]:
            continue
        if _looks_like_line_numbers(sheet, col, data_start, data_end):
            kinds[col] = ColKind.LINE_NO
        elif _numeric_ratio(sheet, col, data_start, data_end) >= 0.5:
            kinds[col] = ColKind.VALUE
            confident = False
        else:
            kinds[col] = ColKind.ITEM
            confident = False

    # An unlabelled column immediately left of a 行次 column is the item column.
    for col, kind in list(kinds.items()):
        if kind is ColKind.LINE_NO and col > 0 and kinds.get(col - 1) is ColKind.OTHER:
            kinds[col - 1] = ColKind.ITEM

    return kinds, headers, confident


def detect_data_range(
    sheet, header_row: int, value_cols: list[int]
) -> tuple[int, int]:
    """Data starts under the header and ends after the last row holding a value (excludes footer)."""
    start = header_row + 1
    end = start
    for row in range(sheet.nrows - 1, start - 1, -1):
        if any(
            col < sheet.ncols and sheet.cell_type(row, col) == xlrd.XL_CELL_NUMBER
            for col in value_cols
        ):
            end = row + 1
            break
    return start, end


def extract_meta(sheet, header_row: int) -> MetaInfo:
    meta = MetaInfo()
    if sheet.nrows:
        meta.title = str(sheet.cell_value(0, 0)).strip() or None

    for row in range(header_row):
        for col in range(sheet.ncols):
            raw = sheet.cell_value(row, col)
            text = str(raw).strip() if raw is not None else ""
            flat = norm(text)
            if flat.startswith(TAX_LABELS) and meta.tax_id_cell is None:
                prefix, _, rest = text.partition("：")
                if not _:
                    prefix, _, rest = text.partition(":")
                meta.tax_id_prefix = f"{prefix}：" if _ else ""
                meta.tax_id = rest.strip() or None
                meta.tax_id_cell = (row, col)
            elif flat.startswith(ENTITY_LABELS) and meta.entity_cell is None:
                prefix, _, rest = text.partition("：")
                if not _:
                    prefix, _, rest = text.partition(":")
                meta.entity_prefix = f"{prefix}：" if _ else ""
                meta.entity = rest.strip() or None
                meta.entity_cell = (row, col)
            elif meta.period_cell is None:
                period = cell_period(sheet, row, col)
                if period:
                    meta.period = period
                    meta.period_cell = (row, col)
    return meta


def build_schema(sheet, index: int) -> tuple[SheetSchema, MetaInfo]:
    header_row = detect_header_row(sheet)
    if header_row is None:
        raise ValueError("no_header_found")

    # Two passes: a provisional range lets the heuristics look at real data, then we
    # recompute the range now that the value columns are actually known.
    kinds, headers, confident = classify_columns(sheet, header_row, header_row + 1, sheet.nrows)
    value_cols = [c for c, k in kinds.items() if k is ColKind.VALUE]
    start, end = detect_data_range(sheet, header_row, value_cols)
    kinds, headers, confident = classify_columns(sheet, header_row, start, end)
    value_cols = [c for c, k in kinds.items() if k is ColKind.VALUE]
    start, end = detect_data_range(sheet, header_row, value_cols)

    meta = extract_meta(sheet, header_row)
    label = report_label(sheet.name, meta.title)

    schema = SheetSchema(
        sheet_index=index,
        sheet_name=sheet.name,
        report_label=label,
        header_row=header_row,
        nrows=sheet.nrows,
        ncols=sheet.ncols,
        col_kinds=kinds,
        headers=headers,
        data_row_start=start,
        data_row_end=end,
        confident=confident,
    )
    return schema, meta
