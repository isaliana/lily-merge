"""Batch page: pick two folders, confirm the pairings, run them all."""

from __future__ import annotations

import os
import subprocess
import sys

from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QButtonGroup,
    QCheckBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QProgressBar,
    QPushButton,
    QRadioButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from ..core.batch import BatchResult, run_batch, timestamp
from ..core.pairing import Pair, output_dir_for, pair_single_folder, pair_two_folders
from ..i18n import describe, tr
from .theme import PALETTE
from .widgets import Card, StatusBanner, StepHeader

STATUS_GLYPH = {"pending": "○", "ok": "✓", "warning": "⚠", "failed": "✕", "skipped": "–"}
STATUS_COLOR = {"pending": "ink_faint", "ok": "success", "warning": "warning",
                "failed": "error", "skipped": "ink_soft"}


class BatchWorker(QThread):
    advanced = Signal(int)
    completed = Signal(object)

    def __init__(self, pairs: list[Pair], out_dir: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._pairs = pairs
        self._out_dir = out_dir
        self._cancelled = False

    def cancel(self) -> None:
        self._cancelled = True

    def run(self) -> None:
        result = run_batch(
            self._pairs,
            self._out_dir,
            on_progress=lambda index, _pair: self.advanced.emit(index),
            should_cancel=lambda: self._cancelled,
        )
        self.completed.emit(result)


class BatchView(QWidget):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("canvas")
        self._pairs: list[Pair] = []
        self._worker: BatchWorker | None = None
        self._result: BatchResult | None = None
        self._build()
        self.retranslate()

    # ------------------------------------------------------------------ build
    def _build(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(28, 18, 28, 0)
        layout.setSpacing(10)

        self._lbl_folders = StepHeader(1)
        layout.addWidget(self._lbl_folders)

        self._layout_group = QButtonGroup(self)
        self._radio_two = QRadioButton()
        self._radio_one = QRadioButton()
        self._radio_two.setChecked(True)
        for button in (self._radio_two, self._radio_one):
            self._layout_group.addButton(button)
            button.toggled.connect(self._on_layout_changed)

        folder_card = Card()
        card_layout = QVBoxLayout(folder_card)
        card_layout.setContentsMargins(18, 14, 18, 16)
        card_layout.setSpacing(8)
        card_layout.addWidget(self._radio_two)
        self._parent_row, self._lbl_parent_dir, self._parent_edit = self._folder_row()
        self._sub_row, self._lbl_sub_dir, self._sub_edit = self._folder_row()
        card_layout.addWidget(self._parent_row)
        card_layout.addWidget(self._sub_row)
        card_layout.addWidget(self._radio_one)
        self._single_row, self._lbl_single_dir, self._single_edit = self._folder_row()
        card_layout.addWidget(self._single_row)
        self._single_row.setVisible(False)
        layout.addWidget(folder_card)

        self._lbl_pairs = StepHeader(2)
        head = QHBoxLayout()
        head.addWidget(self._lbl_pairs)
        head.addStretch(1)
        self._found = QLabel(objectName="hint")
        head.addWidget(self._found)
        layout.addLayout(head)

        self._table = QTableWidget(0, 7)
        self._table.verticalHeader().setVisible(False)
        self._table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self._table.setSelectionMode(QAbstractItemView.NoSelection)
        self._table.setMinimumHeight(220)
        layout.addWidget(self._table, 1)

        self._banner = StatusBanner()
        layout.addWidget(self._banner)

        footer = QFrame(objectName="footer")
        footer_layout = QHBoxLayout(footer)
        footer_layout.setContentsMargins(28, 14, 28, 14)
        footer_layout.setSpacing(10)
        self._lbl_output = QLabel(objectName="hint")
        self._out_edit = QLineEdit(objectName="pathEdit")
        self._change_button = QPushButton()
        self._change_button.clicked.connect(self._pick_output)
        self._progress = QProgressBar()
        self._progress.setVisible(False)
        self._progress.setMaximumWidth(180)
        self._open_button = QPushButton()
        self._open_button.clicked.connect(lambda: self._reveal(self._result.out_dir))
        self._manifest_button = QPushButton()
        self._manifest_button.clicked.connect(
            lambda: self._reveal(self._result.manifest_path)
        )
        for button in (self._open_button, self._manifest_button):
            button.hide()
        self._run_button = QPushButton(objectName="primary")
        self._run_button.setEnabled(False)
        self._run_button.clicked.connect(self._run)

        footer_layout.addWidget(self._lbl_output)
        footer_layout.addWidget(self._out_edit, 1)
        footer_layout.addWidget(self._change_button)
        footer_layout.addWidget(self._progress)
        footer_layout.addWidget(self._open_button)
        footer_layout.addWidget(self._manifest_button)
        footer_layout.addWidget(self._run_button)
        layout.addSpacing(4)
        layout.addWidget(footer)

    def _folder_row(self) -> tuple[QWidget, QLabel, QLineEdit]:
        row = QWidget()
        row_layout = QHBoxLayout(row)
        row_layout.setContentsMargins(24, 0, 0, 0)
        row_layout.setSpacing(8)
        label = QLabel()
        label.setMinimumWidth(110)
        edit = QLineEdit()
        edit.setReadOnly(True)
        button = QPushButton(tr("ui.browse"))
        button.clicked.connect(lambda: self._pick_folder(edit))
        row_layout.addWidget(label)
        row_layout.addWidget(edit, 1)
        row_layout.addWidget(button)
        row._browse = button                       # kept for retranslate
        return row, label, edit

    # ------------------------------------------------------------- behaviour
    def _on_layout_changed(self) -> None:
        two = self._radio_two.isChecked()
        self._parent_row.setVisible(two)
        self._sub_row.setVisible(two)
        self._single_row.setVisible(not two)
        self._rescan()

    def _pick_folder(self, edit: QLineEdit) -> None:
        chosen = QFileDialog.getExistingDirectory(self, tr("ui.choose_file"),
                                                  edit.text() or os.path.expanduser("~"))
        if chosen:
            edit.setText(chosen)
            self._rescan()

    def _pick_output(self) -> None:
        chosen = QFileDialog.getExistingDirectory(self, tr("batch.output_root"),
                                                  self._out_edit.text() or os.path.expanduser("~"))
        if chosen:
            self._out_edit.setText(chosen)

    def _rescan(self) -> None:
        self._open_button.hide()
        self._manifest_button.hide()
        if self._radio_two.isChecked():
            parent_dir, sub_dir = self._parent_edit.text(), self._sub_edit.text()
            if not parent_dir or not sub_dir:
                self._set_pairs([])
                return
            self._set_pairs(pair_two_folders(parent_dir, sub_dir))
            root = parent_dir
        else:
            directory = self._single_edit.text()
            if not directory:
                self._set_pairs([])
                return
            self._set_pairs(pair_single_folder(directory))
            root = directory
        if self._pairs and not self._out_edit.text():
            self._out_edit.setText(output_dir_for(root, timestamp()))

    def _set_pairs(self, pairs: list[Pair]) -> None:
        self._pairs = pairs
        self._table.setRowCount(0)
        for pair in pairs:
            self._append_row(pair)
        ready = sum(1 for p in pairs if p.include and p.complete)
        self._run_button.setEnabled(ready > 0)
        if not pairs:
            self._found.setText("")
            self._banner.hide()
            return
        self._found.setText(tr("batch.found", total=len(pairs), ok=ready))
        problems = [p for p in pairs if p.status == "failed"]
        if problems:
            self._banner.show_message("warning", describe(problems[0].issues[0]))
        else:
            self._banner.hide()

    def _append_row(self, pair: Pair) -> None:
        row = self._table.rowCount()
        self._table.insertRow(row)

        box = QCheckBox()
        box.setChecked(pair.include and pair.complete)
        box.setEnabled(pair.complete)
        box.stateChanged.connect(lambda state, p=pair: self._toggle(p, state))
        holder = QWidget()
        holder_layout = QHBoxLayout(holder)
        holder_layout.setContentsMargins(0, 0, 0, 0)
        holder_layout.setAlignment(Qt.AlignCenter)
        holder_layout.addWidget(box)
        self._table.setCellWidget(row, 0, holder)

        note = self._note_for(pair)
        values = [
            STATUS_GLYPH.get(pair.status, ""),
            pair.report_type,
            os.path.basename(pair.parent_path) if pair.parent_path else "—",
            os.path.basename(pair.sub_path) if pair.sub_path else "—",
            pair.period or "—",
            note,
        ]
        for offset, text in enumerate(values, start=1):
            item = QTableWidgetItem(text)
            if offset == 1:                       # tint the status glyph only —
                item.setTextAlignment(Qt.AlignCenter)
                self._tint(item, pair.status)     # not the whole row
            elif offset == 6 and pair.issues:
                self._tint(item, "failed" if any(i.is_error for i in pair.issues) else "warning")
            elif not pair.complete:
                item.setForeground(QColor(PALETTE["ink_soft"]))
            self._table.setItem(row, offset, item)

        header = self._table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.Fixed)
        self._table.setColumnWidth(0, 52)
        header.setSectionResizeMode(1, QHeaderView.Fixed)
        self._table.setColumnWidth(1, 52)
        for column in (2, 5):
            header.setSectionResizeMode(column, QHeaderView.ResizeToContents)
        for column in (3, 4, 6):
            header.setSectionResizeMode(column, QHeaderView.Stretch)

    @staticmethod
    def _tint(item: QTableWidgetItem, status: str) -> None:
        if status in STATUS_COLOR:
            item.setForeground(QColor(PALETTE[STATUS_COLOR[status]]))

    @staticmethod
    def _note_for(pair: Pair) -> str:
        """What the 说明 column says.

        Before a run: why a pair was flagged, or the filename it will produce — so the
        column tells Lily what is about to happen rather than sitting empty.
        After a run: any warnings, otherwise the file that was written.
        """
        if pair.issues:
            return "  ".join(describe(i) for i in pair.issues)
        if pair.message:
            return pair.message
        if pair.complete:
            from ..core.merger import default_output_name
            return tr("batch.will_write", name=default_output_name(pair.parent))
        return ""

    def _toggle(self, pair: Pair, state: int) -> None:
        pair.include = bool(state)
        ready = sum(1 for p in self._pairs if p.include and p.complete)
        self._run_button.setEnabled(ready > 0 and self._worker is None)
        self._found.setText(tr("batch.found", total=len(self._pairs), ok=ready))

    # ------------------------------------------------------------------- run
    def _run(self) -> None:
        if self._worker is not None:
            self._worker.cancel()
            return
        out_dir = self._out_edit.text()
        if not out_dir:
            return
        total = len(self._pairs)
        self._progress.setRange(0, total)
        self._progress.setValue(0)
        self._progress.setVisible(True)
        self._run_button.setText(tr("batch.cancel"))
        self._open_button.hide()
        self._manifest_button.hide()

        self._worker = BatchWorker(self._pairs, out_dir, self)
        self._worker.advanced.connect(self._on_advance)
        self._worker.completed.connect(self._on_complete)
        self._worker.start()

    def _on_advance(self, index: int) -> None:
        self._progress.setValue(index + 1)
        self._banner.show_message(
            "warning", tr("batch.running", done=index + 1, total=len(self._pairs))
        )
        self._refresh_statuses()

    def _refresh_statuses(self) -> None:
        for row, pair in enumerate(self._pairs):
            item = self._table.item(row, 1)
            if item is not None:
                item.setText(STATUS_GLYPH.get(pair.status, ""))
                self._tint(item, pair.status)
            note = self._table.item(row, 6)
            if note is not None:
                note.setText(self._note_for(pair))

    def _on_complete(self, result: BatchResult) -> None:
        self._result = result
        self._worker = None
        self._progress.setVisible(False)
        self._run_button.setText(tr("batch.run"))
        self._refresh_statuses()
        # A run-level caveat (e.g. period divergence) must not be dressed as clean success.
        has_caveat = bool(result.warned or result.issues)
        tone = "error" if result.failed else ("warning" if has_caveat else "success")
        message = tr("batch.done", ok=result.succeeded, warned=result.warned,
                     failed=result.failed)
        for issue in result.issues:
            message += "  " + describe(issue)
        self._banner.show_message(tone, message)
        self._open_button.show()
        self._manifest_button.setVisible(bool(result.manifest_path))

    def _reveal(self, target: str | None) -> None:
        if not target or not os.path.exists(target):
            return
        if sys.platform == "darwin":
            subprocess.Popen(["open", target])
        elif os.name == "nt":
            os.startfile(target)  # noqa: S606
        else:
            subprocess.Popen(["xdg-open", target])

    # ---------------------------------------------------------- translation
    def retranslate(self) -> None:
        self._lbl_folders.setText(tr("batch.section_folders"))
        self._lbl_pairs.setText(tr("batch.section_pairs"))
        self._radio_two.setText(tr("batch.layout_two"))
        self._radio_one.setText(tr("batch.layout_one"))
        self._lbl_parent_dir.setText(tr("batch.parent_folder"))
        self._lbl_sub_dir.setText(tr("batch.sub_folder"))
        self._lbl_single_dir.setText(tr("batch.folder"))
        for row in (self._parent_row, self._sub_row, self._single_row):
            row._browse.setText(tr("ui.browse"))
        self._lbl_output.setText(tr("batch.output_root"))
        self._change_button.setText(tr("ui.change"))
        self._run_button.setText(tr("batch.run"))
        self._open_button.setText(tr("batch.open_folder"))
        self._manifest_button.setText(tr("batch.view_manifest"))
        self._table.setHorizontalHeaderLabels([
            tr("batch.col_include"), tr("batch.col_status"), tr("batch.col_report"),
            tr("batch.col_parent"), tr("batch.col_sub"), tr("batch.col_period"),
            tr("batch.col_note"),
        ])
        self._banner.retranslate()
        if self._pairs:
            self._set_pairs(self._pairs)
