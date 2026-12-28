"""Data structures shared across the core."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from typing import Any


class ColKind(Enum):
    ITEM = "item"        # 项目 / 资产 / 负债和所有者权益
    LINE_NO = "line_no"  # 行次 — NEVER summed (see PLAN §1.3)
    VALUE = "value"      # 期末余额 / 本月金额 / …
    OTHER = "other"


@dataclass
class SheetSchema:
    sheet_index: int
    sheet_name: str
    header_row: int
    nrows: int
    ncols: int
    col_kinds: dict[int, ColKind]
    headers: dict[int, str]
    data_row_start: int
    data_row_end: int          # exclusive
    confident: bool = True
    report_label: str = ""     # sheet name, or the title cell when the sheet is "Sheet1"

    @property
    def item_cols(self) -> list[int]:
        return [c for c, k in sorted(self.col_kinds.items()) if k is ColKind.ITEM]

    @property
    def value_cols(self) -> list[int]:
        return [c for c, k in sorted(self.col_kinds.items()) if k is ColKind.VALUE]

    @property
    def line_no_cols(self) -> list[int]:
        return [c for c, k in sorted(self.col_kinds.items()) if k is ColKind.LINE_NO]


@dataclass
class MetaInfo:
    """The 纳税人识别号 / 核算单位 / period block above the header row."""

    title: str | None = None
    tax_id: str | None = None
    tax_id_cell: tuple[int, int] | None = None
    tax_id_prefix: str = ""
    entity: str | None = None
    entity_cell: tuple[int, int] | None = None
    entity_prefix: str = ""
    period: str | None = None            # canonical: YYYY-MM-DD or YYYY-MM
    period_cell: tuple[int, int] | None = None


@dataclass
class Issue:
    level: str                            # "error" | "warning" | "info"
    code: str                             # i18n key
    params: dict[str, Any] = field(default_factory=dict)

    @property
    def is_error(self) -> bool:
        return self.level == "error"


@dataclass
class MergeOptions:
    entity_name: str | None = None        # default f"{parent_entity}（合并）"
    tax_id: str | None = None             # default = parent's, verbatim
    period: str | None = None             # default = the shared period
    decimals: int = 2                     # hardcoded 2 dp — PLAN §1.10
    ignore_period: bool = False           # CLI/dev only; the GUI never sets this


@dataclass
class MergeResult:
    out_path: str
    cells_summed: int = 0
    blank_as_zero: int = 0
    both_blank: int = 0
    per_sheet: dict[str, int] = field(default_factory=dict)
    issues: list[Issue] = field(default_factory=list)
