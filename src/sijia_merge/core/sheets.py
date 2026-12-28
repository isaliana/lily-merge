"""A single sheet interface over both .xls and .xlsx.

Cell-type constants are xlrd's, deliberately: the whole codebase already speaks them, so
the .xlsx adapter translates into that vocabulary rather than every caller learning two.
"""

from __future__ import annotations

import datetime
from typing import Any

import xlrd

EMPTY = xlrd.XL_CELL_EMPTY          # 0 — no cell record at all
TEXT = xlrd.XL_CELL_TEXT            # 1
NUMBER = xlrd.XL_CELL_NUMBER        # 2
DATE = xlrd.XL_CELL_DATE            # 3
BOOLEAN = xlrd.XL_CELL_BOOLEAN      # 4
ERROR = xlrd.XL_CELL_ERROR          # 5
BLANK = xlrd.XL_CELL_BLANK          # 6 — empty, but carrying a style
BLANKS = (EMPTY, BLANK)


class XlsSheet:
    """xlrd sheet. Must have been opened with formatting_info=True (see PLAN §1.9)."""

    kind = "xls"

    def __init__(self, sheet: xlrd.sheet.Sheet, datemode: int) -> None:
        self._sheet = sheet
        self._datemode = datemode

    @property
    def name(self) -> str:
        return self._sheet.name

    @property
    def nrows(self) -> int:
        return self._sheet.nrows

    @property
    def ncols(self) -> int:
        return self._sheet.ncols

    def cell_type(self, row: int, col: int) -> int:
        if row >= self.nrows or col >= self.ncols:
            return EMPTY
        return self._sheet.cell_type(row, col)

    def cell_value(self, row: int, col: int) -> Any:
        if row >= self.nrows or col >= self.ncols:
            return ""
        return self._sheet.cell_value(row, col)

    def cell_datetime(self, row: int, col: int) -> datetime.datetime | None:
        if self.cell_type(row, col) != DATE:
            return None
        parts = xlrd.xldate_as_tuple(self._sheet.cell_value(row, col), self._datemode)
        year, month, day, hour, minute, second = parts
        if not year:
            return None
        return datetime.datetime(year, month, day or 1, hour, minute, second)

    @property
    def raw(self) -> xlrd.sheet.Sheet:
        return self._sheet


class XlsxSheet:
    """openpyxl worksheet, presented with xlrd's cell-type vocabulary."""

    kind = "xlsx"

    def __init__(self, worksheet) -> None:
        self._ws = worksheet
        self._nrows = worksheet.max_row or 0
        self._ncols = worksheet.max_column or 0

    @property
    def name(self) -> str:
        return self._ws.title

    @property
    def nrows(self) -> int:
        return self._nrows

    @property
    def ncols(self) -> int:
        return self._ncols

    def _value(self, row: int, col: int) -> Any:
        if row >= self._nrows or col >= self._ncols:
            return None
        return self._ws.cell(row + 1, col + 1).value      # openpyxl is 1-indexed

    def cell_type(self, row: int, col: int) -> int:
        value = self._value(row, col)
        if value is None:
            return BLANK
        if isinstance(value, bool):
            return BOOLEAN
        if isinstance(value, (int, float)):
            return NUMBER
        if isinstance(value, (datetime.datetime, datetime.date)):
            return DATE
        return TEXT

    def cell_value(self, row: int, col: int) -> Any:
        value = self._value(row, col)
        if value is None:
            return ""
        if isinstance(value, (datetime.datetime, datetime.date)):
            return value
        return value

    def cell_datetime(self, row: int, col: int) -> datetime.datetime | None:
        value = self._value(row, col)
        if isinstance(value, datetime.datetime):
            return value
        if isinstance(value, datetime.date):
            return datetime.datetime(value.year, value.month, value.day)
        return None

    @property
    def raw(self):
        return self._ws
