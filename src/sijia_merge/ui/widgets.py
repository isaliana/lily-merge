"""Reusable pieces of the main window."""

from __future__ import annotations

import os

import xlrd
from PySide6.QtCore import QRectF, Qt, Signal
from PySide6.QtGui import QBrush, QColor, QFont, QPainter, QPainterPath, QPen
from PySide6.QtWidgets import (
    QFileDialog,
    QGraphicsDropShadowEffect,
    QHeaderView,
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QSizePolicy,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from ..core.merger import add
from ..core.reader import LoadedBook
from ..i18n import tr
from .theme import PALETTE

BLANK = (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK)
MAX_PREVIEW_ROWS = 250


def _restyle(widget: QWidget) -> None:
    """Qt does not re-evaluate property selectors on its own."""
    widget.style().unpolish(widget)
    widget.style().polish(widget)


class Card(QFrame):
    """A white rounded panel."""

    def __init__(self, parent: QWidget | None = None, shadow: bool = True) -> None:
        super().__init__(parent)
        self.setObjectName("card")
        if shadow:
            effect = QGraphicsDropShadowEffect(self)
            effect.setBlurRadius(18)
            effect.setXOffset(0)
            effect.setYOffset(3)
            effect.setColor(QColor(108, 92, 231, 26))
            self.setGraphicsEffect(effect)


class StepHeader(QWidget):
    """A numbered badge next to a section title."""

    def __init__(self, number: int, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        badge = QLabel(str(number), objectName="stepBadge")
        badge.setFixedSize(22, 22)
        badge.setAlignment(Qt.AlignCenter)
        self._title = QLabel(objectName="stepTitle")
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(9)
        layout.addWidget(badge)
        layout.addWidget(self._title)
        layout.addStretch(1)

    def setText(self, text: str) -> None:  # noqa: N802 - mirrors QLabel
        self._title.setText(text)

    def text(self) -> str:
        return self._title.text()


class FileGlyph(QWidget):
    """A small spreadsheet mark, so a loaded file reads as a file at a glance."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setFixedSize(26, 30)

    def paintEvent(self, event) -> None:  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        body = QRectF(0.5, 0.5, 25, 29)
        path = QPainterPath()
        path.addRoundedRect(body, 4, 4)
        painter.fillPath(path, QBrush(QColor(PALETTE["excel"])))
        painter.setPen(QPen(QColor(255, 255, 255, 235), 1.4))
        for row in range(3):
            y = 10.5 + row * 6
            painter.drawLine(QRectF(6, y, 14, 0).topLeft(), QRectF(6, y, 14, 0).topRight())
        painter.drawLine(QRectF(13, 8, 0, 16).topLeft(), QRectF(13, 8, 0, 16).bottomLeft())
        painter.end()


class FileDropCard(QFrame):
    """Drag a .xls in, or click to browse."""

    pathChosen = Signal(str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("dropCard")
        self.setProperty("state", "empty")
        self.setAcceptDrops(True)
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumHeight(72)

        self._prompt = QLabel(objectName="dropPrompt")
        self._name = QLabel(objectName="dropName")
        self._detail = QLabel(objectName="dropDetail")
        self._error = QLabel(objectName="dropError")
        self._error.setWordWrap(True)
        self._browse = QPushButton()
        self._browse.setCursor(Qt.PointingHandCursor)
        self._browse.clicked.connect(self._open_dialog)

        self._glyph = FileGlyph()
        self._glyph.setVisible(False)

        text_column = QVBoxLayout()
        text_column.setSpacing(3)
        for label in (self._prompt, self._name, self._detail, self._error):
            text_column.addWidget(label)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(16, 14, 14, 14)
        layout.setSpacing(12)
        layout.addWidget(self._glyph, 0, Qt.AlignVCenter)
        layout.addLayout(text_column, 1)
        layout.addWidget(self._browse, 0, Qt.AlignVCenter)

        self._path: str | None = None
        self.retranslate()
        self._show_empty()

    # --- state ---------------------------------------------------------
    def _show_empty(self) -> None:
        self._glyph.setVisible(False)
        self._prompt.setVisible(True)
        for label in (self._name, self._detail, self._error):
            label.setVisible(False)
        self.setProperty("state", "empty")
        _restyle(self)

    def set_loaded(self, book: LoadedBook) -> None:
        self._path = book.path
        self._glyph.setVisible(True)
        self._prompt.setVisible(False)
        self._error.setVisible(False)
        self._name.setText(book.name)
        self._name.setVisible(True)
        parts = [book.report_type or "—", book.entity or "—", book.period or "—"]
        self._detail.setText("  ·  ".join(p for p in parts if p))
        self._detail.setVisible(True)
        self.setProperty("state", "loaded")
        _restyle(self)

    def set_error(self, message: str, path: str | None = None) -> None:
        self._path = None
        self._glyph.setVisible(False)
        self._prompt.setVisible(False)
        self._detail.setVisible(False)
        self._name.setVisible(bool(path))
        if path:
            self._name.setText(os.path.basename(path))
        self._error.setText(message)
        self._error.setVisible(True)
        self.setProperty("state", "error")
        _restyle(self)

    def clear(self) -> None:
        self._path = None
        self._show_empty()

    @property
    def path(self) -> str | None:
        return self._path

    # --- interaction ---------------------------------------------------
    def retranslate(self) -> None:
        self._prompt.setText(tr("ui.drop_prompt"))
        self._browse.setText(tr("ui.browse"))

    def _open_dialog(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self, tr("ui.choose_file"), os.path.expanduser("~"), tr("ui.xls_filter")
        )
        if chosen:
            self.pathChosen.emit(chosen)

    def mousePressEvent(self, event) -> None:  # noqa: N802
        if event.button() == Qt.LeftButton:
            self._open_dialog()
        super().mousePressEvent(event)

    def dragEnterEvent(self, event) -> None:  # noqa: N802
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            self.setProperty("state", "hover")
            _restyle(self)

    def dragLeaveEvent(self, event) -> None:  # noqa: N802
        self.setProperty("state", "loaded" if self._path else "empty")
        _restyle(self)

    def dropEvent(self, event) -> None:  # noqa: N802
        urls = event.mimeData().urls()
        if urls:
            self.pathChosen.emit(urls[0].toLocalFile())
            event.acceptProposedAction()


class StatusBanner(QFrame):
    """A single coloured line for errors, warnings or success."""

    detailsRequested = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("banner")
        self._icon = QLabel()
        self._text = QLabel(objectName="bannerText")
        self._text.setWordWrap(True)
        self._details = QPushButton()
        self._details.setFlat(True)
        self._details.setCursor(Qt.PointingHandCursor)
        self._details.clicked.connect(self.detailsRequested)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(14, 10, 14, 10)
        layout.setSpacing(8)
        layout.addWidget(self._icon, 0, Qt.AlignTop)
        layout.addWidget(self._text, 1)
        layout.addWidget(self._details, 0, Qt.AlignTop)
        self.hide()

    def show_message(self, tone: str, text: str, details: bool = False) -> None:
        glyph = {"error": "✕", "warning": "⚠", "success": "✓"}.get(tone, "•")
        self._icon.setText(glyph)
        self._icon.setStyleSheet(
            f"color: {PALETTE.get(tone, PALETTE['ink'])}; font-size: 13px; font-weight: 700;"
        )
        self._text.setText(text)
        for widget in (self, self._text):
            widget.setProperty("tone", tone)
            _restyle(widget)
        self._details.setText(tr("ui.details"))
        self._details.setVisible(details)
        self.show()

    def retranslate(self) -> None:
        self._details.setText(tr("ui.details"))


class PreviewTable(QTableWidget):
    """项目 | 母公司 | 子公司 | 合并, for one chosen value column."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(0, 4, parent)
        self.verticalHeader().setVisible(False)
        self.setEditTriggers(QTableWidget.NoEditTriggers)
        self.setSelectionMode(QTableWidget.NoSelection)
        self.setAlternatingRowColors(False)
        self.setShowGrid(False)
        self.setMinimumHeight(260)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.retranslate()

    def retranslate(self) -> None:
        self.setHorizontalHeaderLabels(
            [tr("ui.col_item"), tr("ui.col_parent"), tr("ui.col_sub"), tr("ui.col_merged")]
        )

    def clear_rows(self) -> None:
        self.setRowCount(0)

    @staticmethod
    def _fmt(value) -> str:
        if value is None:
            return ""
        return f"{value:,.2f}"

    def populate(self, parent: LoadedBook, sub: LoadedBook, value_index: int, panels) -> None:
        psheet, ssheet = parent.sheet(0), sub.sheet(0)
        schema = parent.schemas[0]
        self.clear_rows()

        mono = QFont()
        mono.setFamilies(["Consolas", "Menlo", "DejaVu Sans Mono", "monospace"])

        row_index = 0
        for item_col, value_cols in panels:
            if value_index >= len(value_cols):
                continue
            col = value_cols[value_index]
            for row in range(schema.data_row_start, schema.data_row_end):
                label = str(psheet.cell_value(row, item_col)).strip()
                if not label:
                    continue
                if row_index >= MAX_PREVIEW_ROWS:
                    break
                pnum = psheet.cell_type(row, col) == xlrd.XL_CELL_NUMBER
                snum = ssheet.cell_type(row, col) == xlrd.XL_CELL_NUMBER
                pval = psheet.cell_value(row, col) if pnum else None
                sval = ssheet.cell_value(row, col) if snum else None
                if pnum and snum:
                    merged = add(pval, sval)
                elif pnum or snum:
                    merged = pval if pnum else sval
                else:
                    merged = None

                self.insertRow(row_index)
                item = QTableWidgetItem(label)
                self.setItem(row_index, 0, item)
                for offset, value in enumerate((pval, sval, merged), start=1):
                    cell = QTableWidgetItem(self._fmt(value))
                    cell.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    cell.setFont(mono)
                    if value is not None and value < 0:
                        cell.setForeground(QColor(PALETTE["error"]))
                    if offset == 3:
                        bold = QFont(mono)
                        bold.setBold(True)
                        cell.setFont(bold)
                    self.setItem(row_index, offset, cell)
                row_index += 1

        header = self.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.Stretch)
        for column in (1, 2, 3):
            header.setSectionResizeMode(column, QHeaderView.Fixed)
            self.setColumnWidth(column, 150)
        self.verticalHeader().setDefaultSectionSize(30)
