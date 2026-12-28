"""Workbook loading, for both .xls and .xlsx.

This is the ONLY place a workbook is opened, and for .xls it hard-codes formatting_info=True.
That is not a stylistic choice: xlrd only materialises blank-but-styled trailing cells when
the flag is set, so 资产负债表 reports 9 columns with it and 8 without. Opening the two sides
of a merge differently produces a false dim_mismatch, which is a blocking error — the app
would refuse every legitimate pair. See PLAN §1.9.

Format is decided by magic bytes, never by the file extension: Lily's exports have arrived
with a .xls extension on a real .xlsx before.
"""

from __future__ import annotations

import os
from dataclasses import dataclass, field

import xlrd

from .models import MetaInfo, SheetSchema
from .schema import build_schema
from .sheets import XlsSheet, XlsxSheet

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
ZIP_MAGIC = b"PK\x03\x04"


class LoadError(Exception):
    """A user-facing load failure. `code` is an i18n key."""

    def __init__(self, code: str, **params: object) -> None:
        super().__init__(code)
        self.code = code
        self.params = params


@dataclass
class LoadedBook:
    path: str
    kind: str                                  # "xls" | "xlsx"
    book: object                               # xlrd.Book or openpyxl.Workbook
    sheets: list[object] = field(default_factory=list)
    schemas: list[SheetSchema] = field(default_factory=list)
    metas: list[MetaInfo] = field(default_factory=list)

    @property
    def name(self) -> str:
        return os.path.basename(self.path)

    @property
    def report_type(self) -> str:
        """The report key: sheet name, or the title cell when the sheet is a generic "Sheet1".

        Never the filename — 现金流量表月报_*.xls carries a 月报 suffix, and the 季报 exports
        are named after the company.
        """
        return self.schemas[0].report_label if self.schemas else ""

    @property
    def period(self) -> str | None:
        return self.metas[0].period if self.metas else None

    @property
    def entity(self) -> str | None:
        return self.metas[0].entity if self.metas else None

    def sheet(self, index: int = 0):
        return self.sheets[index]

    @property
    def extension(self) -> str:
        return ".xlsx" if self.kind == "xlsx" else ".xls"


def detect_kind(path: str) -> str:
    """xls / xlsx by content, not by extension."""
    with open(path, "rb") as handle:
        head = handle.read(8)
    if head.startswith(OLE_MAGIC):
        return "xls"
    if head.startswith(ZIP_MAGIC):
        return "xlsx"
    raise LoadError("not_excel", name=os.path.basename(path))


def _open_xls(path: str) -> tuple[object, list]:
    try:
        book = xlrd.open_workbook(path, formatting_info=True)
    except xlrd.XLRDError as exc:
        message = str(exc).lower()
        if "password" in message or "encrypt" in message:
            raise LoadError("password_protected", name=os.path.basename(path)) from exc
        raise LoadError("unreadable", name=os.path.basename(path), detail=str(exc)) from exc
    sheets = [XlsSheet(book.sheet_by_index(i), book.datemode) for i in range(book.nsheets)]
    return book, sheets


def _open_xlsx(path: str) -> tuple[object, list]:
    try:
        import openpyxl
    except ImportError as exc:                      # pragma: no cover - packaging guard
        raise LoadError("xlsx_unsupported", name=os.path.basename(path)) from exc
    try:
        book = openpyxl.load_workbook(path, data_only=True)
    except Exception as exc:                        # noqa: BLE001 - surfaced to the user
        message = str(exc).lower()
        if "password" in message or "encrypt" in message:
            raise LoadError("password_protected", name=os.path.basename(path)) from exc
        raise LoadError("unreadable", name=os.path.basename(path), detail=str(exc)) from exc
    sheets = [XlsxSheet(book[name]) for name in book.sheetnames]
    return book, sheets


def load(path: str) -> LoadedBook:
    if not os.path.exists(path):
        raise LoadError("file_missing", path=path)
    if not os.path.isfile(path):
        raise LoadError("not_a_file", path=path)

    kind = detect_kind(path)
    try:
        book, sheets = _open_xls(path) if kind == "xls" else _open_xlsx(path)
    except PermissionError as exc:
        raise LoadError("file_locked", name=os.path.basename(path)) from exc

    if not sheets:
        raise LoadError("empty_workbook", name=os.path.basename(path))

    loaded = LoadedBook(path=path, kind=kind, book=book, sheets=sheets)
    for index, sheet in enumerate(sheets):
        try:
            schema, meta = build_schema(sheet, index)
        except ValueError as exc:
            raise LoadError(
                "no_header_found", name=os.path.basename(path), sheet=sheet.name
            ) from exc
        loaded.schemas.append(schema)
        loaded.metas.append(meta)
    return loaded
