"""The single-merge window. Batch mode (Phase 4) slots in as a second page of _stack."""

from __future__ import annotations

import os
import subprocess
import sys

from PySide6.QtCore import QSettings, Qt
from PySide6.QtWidgets import (
    QButtonGroup,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QSizePolicy,
    QStackedWidget,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from ..core.merger import default_output_name, merge
from ..core.models import MergeOptions
from ..core.reader import LoadError, LoadedBook, load
from ..core.validate import errors, panels, validate, warnings
from ..i18n import LANGUAGES, describe, get_language, set_language, tr
from .batch_view import BatchView
from .logo import HeaderBanner, LogoMark, app_icon
from .theme import stylesheet
from .widgets import Card, FileDropCard, PreviewTable, StatusBanner, StepHeader

OUTPUT_DIR_NAME = "合并结果"


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self._settings = QSettings("SijiaFinancial", "SijiaMerge")
        set_language(self._settings.value("language", "zh"))

        self._parent_book: LoadedBook | None = None
        self._sub_book: LoadedBook | None = None
        self._issues: list = []
        self._out_path: str | None = None
        self._last_output: str | None = None

        self.setWindowIcon(app_icon())
        self.setStyleSheet(stylesheet())
        self.resize(1120, 820)
        self.setMinimumSize(1000, 700)
        self._build()
        self.retranslate()

    # ------------------------------------------------------------------ build
    def _build(self) -> None:
        root = QWidget(objectName="canvas")
        root_layout = QVBoxLayout(root)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)
        root_layout.addWidget(self._build_brand_bar())

        self._stack = QStackedWidget()
        self._stack.addWidget(self._build_single_page())
        self._batch_view = BatchView()
        self._stack.addWidget(self._batch_view)
        root_layout.addWidget(self._stack, 1)
        self.setCentralWidget(root)

    def _build_brand_bar(self) -> QWidget:
        header = HeaderBanner()
        header.setFixedHeight(94)
        layout = QHBoxLayout(header)
        layout.setContentsMargins(28, 14, 28, 12)
        layout.setSpacing(14)
        layout.addWidget(LogoMark(38), 0, Qt.AlignVCenter)

        titles = QVBoxLayout()
        titles.setSpacing(1)
        self._company = QLabel(objectName="brandCompany")
        self._subtitle = QLabel(objectName="brandTitle")
        titles.addWidget(self._company)
        titles.addWidget(self._subtitle)
        layout.addLayout(titles)
        layout.addStretch(1)

        self._mode_group, self._mode_buttons, mode_track = self._pill_group(
            [(0, "batch.mode_single"), (1, "batch.mode_batch")],
            lambda index: self._set_mode(index), checked=0,
        )
        layout.addWidget(mode_track, 0, Qt.AlignVCenter)
        layout.addSpacing(10)

        self._lang_group, self._lang_buttons, lang_track = self._pill_group(
            [("zh", "lang.zh"), ("en", "lang.en")],
            lambda code: self._set_language(code), checked=get_language(),
        )
        layout.addWidget(lang_track, 0, Qt.AlignVCenter)
        return header

    def _pill_group(self, entries, on_click, checked):
        """A segmented pill control: one white capsule sliding inside a tinted track."""
        group = QButtonGroup(self)
        group.setExclusive(True)
        buttons: dict = {}
        track = QFrame(objectName="pillTrack")
        track_layout = QHBoxLayout(track)
        track_layout.setContentsMargins(3, 3, 3, 3)
        track_layout.setSpacing(2)
        for key, i18n_key in entries:
            button = QToolButton(objectName="pillButton")
            button.setCheckable(True)
            button.setCursor(Qt.PointingHandCursor)
            button.setChecked(key == checked)
            button.setProperty("i18n_key", i18n_key)
            button.clicked.connect(lambda _c, k=key: on_click(k))
            group.addButton(button)
            buttons[key] = button
            track_layout.addWidget(button)
        return group, buttons, track

    def _step(self, number: int, attr: str) -> StepHeader:
        header = StepHeader(number)
        setattr(self, attr, header)
        return header

    def _build_single_page(self) -> QWidget:
        page = QWidget(objectName="page")
        outer = QVBoxLayout(page)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # No outer QScrollArea: the preview table scrolls internally, so the page has a
        # single scroll region instead of two nested ones clipping each other.
        body = QWidget(objectName="page")
        layout = QVBoxLayout(body)
        layout.setContentsMargins(28, 18, 28, 18)
        layout.setSpacing(16)

        # ---- top: sources on the left, merged details on the right ----
        columns = QHBoxLayout()
        columns.setSpacing(18)

        left = QVBoxLayout()
        left.setSpacing(10)
        left.addWidget(self._step(1, "_lbl_parent"))
        self._parent_card = FileDropCard()
        self._parent_card.pathChosen.connect(lambda p: self._choose("parent", p))
        left.addWidget(self._parent_card)
        left.addSpacing(2)
        left.addWidget(self._step(2, "_lbl_sub"))
        self._sub_card = FileDropCard()
        self._sub_card.pathChosen.connect(lambda p: self._choose("sub", p))
        left.addWidget(self._sub_card)
        self._banner = StatusBanner()
        self._banner.detailsRequested.connect(self._show_details)
        left.addWidget(self._banner)
        left.addStretch(1)
        columns.addLayout(left, 3)

        right = QVBoxLayout()
        right.setSpacing(10)
        right.addWidget(self._step(3, "_lbl_meta"))
        meta_card = Card()
        meta_layout = QVBoxLayout(meta_card)
        meta_layout.setContentsMargins(18, 16, 18, 18)
        meta_layout.setSpacing(10)
        self._entity_edit = QLineEdit()
        self._tax_edit = QLineEdit()
        self._period_edit = QLineEdit()
        self._period_edit.setReadOnly(True)
        self._lbl_entity = QLabel(objectName="fieldLabel")
        self._lbl_tax = QLabel(objectName="fieldLabel")
        self._lbl_period = QLabel(objectName="fieldLabel")
        for label, edit in ((self._lbl_entity, self._entity_edit),
                            (self._lbl_tax, self._tax_edit),
                            (self._lbl_period, self._period_edit)):
            meta_layout.addWidget(label)
            meta_layout.addWidget(edit)
        meta_layout.addStretch(1)
        right.addWidget(meta_card)
        right.addStretch(1)
        columns.addLayout(right, 2)
        layout.addLayout(columns)

        # ---- preview spans the full width ----
        preview_head = QHBoxLayout()
        preview_head.addWidget(self._step(4, "_lbl_preview"))
        preview_head.addStretch(1)
        self._lbl_value_col = QLabel(objectName="hint")
        preview_head.addWidget(self._lbl_value_col)
        self._value_combo = QComboBox()
        self._value_combo.currentIndexChanged.connect(self._refresh_preview)
        preview_head.addWidget(self._value_combo)
        layout.addLayout(preview_head)

        self._preview = PreviewTable()
        layout.addWidget(self._preview, 1)
        outer.addWidget(body, 1)

        # ---- footer ----
        footer = QFrame(objectName="footer")
        footer_layout = QHBoxLayout(footer)
        footer_layout.setContentsMargins(28, 14, 28, 14)
        footer_layout.setSpacing(10)
        self._lbl_output = QLabel(objectName="hint")
        self._out_edit = QLineEdit(objectName="pathEdit")
        self._out_edit.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self._out_edit.textEdited.connect(self._on_output_edited)
        self._change_button = QPushButton()
        self._change_button.clicked.connect(self._pick_output)
        self._merge_button = QPushButton(objectName="primary")
        self._merge_button.setEnabled(False)
        self._merge_button.clicked.connect(self._do_merge)
        self._open_file_button = QPushButton()
        self._open_file_button.clicked.connect(lambda: self._reveal(False))
        self._open_folder_button = QPushButton()
        self._open_folder_button.clicked.connect(lambda: self._reveal(True))
        for button in (self._open_file_button, self._open_folder_button):
            button.hide()

        footer_layout.addWidget(self._lbl_output)
        footer_layout.addWidget(self._out_edit, 1)
        footer_layout.addWidget(self._change_button)
        footer_layout.addWidget(self._open_file_button)
        footer_layout.addWidget(self._open_folder_button)
        footer_layout.addWidget(self._merge_button)
        outer.addWidget(footer)
        return page

    def _on_output_edited(self, text: str) -> None:
        """Typing a path by hand pins it; auto-suggestion stops overwriting it."""
        self._out_path = text
        self._out_edit.setProperty("auto", False)

    # ----------------------------------------------------------------- mode
    def _set_mode(self, index: int) -> None:
        self._stack.setCurrentIndex(index)
        for key, button in self._mode_buttons.items():
            button.setChecked(key == index)

    # ------------------------------------------------------------- language
    def _set_language(self, code: str) -> None:
        if code not in LANGUAGES or code == get_language():
            return
        set_language(code)
        self._settings.setValue("language", code)
        self.retranslate()

    def retranslate(self) -> None:
        current = get_language()
        for code, button in self._lang_buttons.items():
            button.setChecked(code == current)   # keep the toggle honest when set in code
        for button in list(self._lang_buttons.values()) + list(self._mode_buttons.values()):
            button.setText(tr(button.property("i18n_key")))
        self.setWindowTitle(tr("ui.window_title"))
        self._company.setText(tr("app.company"))
        self._subtitle.setText(tr("app.title"))
        self._lbl_parent.setText(tr("ui.section_parent"))
        self._lbl_sub.setText(tr("ui.section_sub"))
        self._lbl_meta.setText(tr("ui.section_meta"))
        self._lbl_preview.setText(tr("ui.section_preview"))
        self._lbl_entity.setText(tr("ui.entity"))
        self._lbl_tax.setText(tr("ui.tax_id"))
        self._lbl_period.setText(tr("ui.period"))
        self._lbl_value_col.setText(tr("ui.value_column"))
        self._lbl_output.setText(tr("ui.output"))
        self._change_button.setText(tr("ui.change"))
        self._merge_button.setText(tr("ui.merge"))
        self._open_file_button.setText(tr("ui.open_file"))
        self._open_folder_button.setText(tr("ui.open_folder"))
        for card in (self._parent_card, self._sub_card):
            card.retranslate()
        self._banner.retranslate()
        self._preview.retranslate()
        self._batch_view.retranslate()
        for book, card in ((self._parent_book, self._parent_card), (self._sub_book, self._sub_card)):
            if book is not None:
                card.set_loaded(book)
        self._revalidate()

    # ------------------------------------------------------------- loading
    def _choose(self, side: str, path: str) -> None:
        card = self._parent_card if side == "parent" else self._sub_card
        try:
            book = load(path)
        except LoadError as exc:
            if side == "parent":
                self._parent_book = None
            else:
                self._sub_book = None
            card.set_error(tr(exc.code, **exc.params), path)
            self._revalidate()
            return
        if side == "parent":
            self._parent_book = book
        else:
            self._sub_book = book
        card.set_loaded(book)
        self._revalidate()

    # ---------------------------------------------------------- validation
    def _revalidate(self) -> None:
        self._hide_result_buttons()
        if self._parent_book is None or self._sub_book is None:
            self._issues = []
            self._merge_button.setEnabled(False)
            self._preview.clear_rows()
            self._value_combo.clear()
            if self._parent_book is None and self._sub_book is None:
                self._banner.hide()
            else:
                self._banner.show_message("warning", tr("ui.pick_both"))
            return

        self._issues = validate(self._parent_book, self._sub_book)
        blocking = errors(self._issues)
        soft = warnings(self._issues)

        if blocking:
            self._merge_button.setEnabled(False)
            self._banner.show_message(
                "error", tr("ui.blocked", first=describe(blocking[0])), details=len(blocking) > 0
            )
            self._preview.clear_rows()
            self._value_combo.clear()
            return

        self._merge_button.setEnabled(True)
        if soft:
            self._banner.show_message(
                "warning", tr("ui.has_warnings", count=len(soft)), details=True
            )
        else:
            self._banner.show_message("success", tr("ui.ready"))

        self._fill_meta()
        self._fill_value_columns()
        self._refresh_preview()
        self._suggest_output()

    def _fill_meta(self) -> None:
        meta = self._parent_book.metas[0]
        if not self._entity_edit.text() or self._entity_edit.property("auto"):
            self._entity_edit.setText(f"{meta.entity}（合并）" if meta.entity else "")
            self._entity_edit.setProperty("auto", True)
        if not self._tax_edit.text() or self._tax_edit.property("auto"):
            self._tax_edit.setText(meta.tax_id or "")
            self._tax_edit.setProperty("auto", True)
        self._period_edit.setText(self._parent_book.period or "")

    def _fill_value_columns(self) -> None:
        schema = self._parent_book.schemas[0]
        sheet_panels = panels(schema)
        self._value_combo.blockSignals(True)
        self._value_combo.clear()
        if sheet_panels:
            for index, col in enumerate(sheet_panels[0][1]):
                self._value_combo.addItem(schema.headers.get(col) or str(col), index)
        self._value_combo.blockSignals(False)

    def _refresh_preview(self) -> None:
        if self._parent_book is None or self._sub_book is None:
            return
        if self._value_combo.count() == 0:
            return
        index = max(0, self._value_combo.currentIndex())
        self._preview.populate(
            self._parent_book, self._sub_book, index, panels(self._parent_book.schemas[0])
        )

    def _show_details(self) -> None:
        lines = [f"✕  {describe(i)}" for i in errors(self._issues)]
        for issue in errors(self._issues):
            for row in issue.params.get("rows", []):
                lines.append(f"      第 {row['row']} 行: {row['parent']!r} / {row['sub']!r}")
        lines += [f"⚠  {describe(i)}" for i in warnings(self._issues)]
        box = QMessageBox(self)
        box.setWindowTitle(tr("ui.detail_title"))
        box.setText("\n".join(lines) or "—")
        box.setIcon(QMessageBox.Information)
        box.exec()

    # -------------------------------------------------------------- output
    def _suggest_output(self) -> None:
        if self._out_path and self._out_edit.property("auto") is False:
            return
        directory = os.path.join(os.path.dirname(os.path.abspath(self._parent_book.path)),
                                 OUTPUT_DIR_NAME)
        self._out_path = os.path.join(directory, default_output_name(self._parent_book))
        self._out_edit.setText(self._out_path)
        self._out_edit.setProperty("auto", True)

    def _pick_output(self) -> None:
        suffix = self._parent_book.extension if self._parent_book else ".xls"
        chosen, _ = QFileDialog.getSaveFileName(
            self, tr("ui.save_as"), self._out_path or "", tr("ui.xls_filter")
        )
        if chosen:
            # The output format always follows the parent — it is the style donor.
            self._out_path = chosen if chosen.endswith(suffix) else chosen + suffix
            self._out_edit.setText(self._out_path)
            self._out_edit.setProperty("auto", False)

    def _hide_result_buttons(self) -> None:
        self._open_file_button.hide()
        self._open_folder_button.hide()

    def _reveal(self, folder: bool) -> None:
        if not self._last_output:
            return
        target = os.path.dirname(self._last_output) if folder else self._last_output
        if sys.platform == "darwin":
            subprocess.Popen(["open", target])
        elif os.name == "nt":
            os.startfile(target)  # noqa: S606
        else:
            subprocess.Popen(["xdg-open", target])

    # --------------------------------------------------------------- merge
    def _do_merge(self) -> None:
        soft = warnings(self._issues)
        if soft:
            body = "\n".join(f"⚠  {describe(i)}" for i in soft)
            answer = QMessageBox.question(
                self, tr("ui.confirm_title"), tr("ui.confirm_warnings", body=body),
                QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes,
            )
            if answer != QMessageBox.Yes:
                return

        options = MergeOptions(
            entity_name=self._entity_edit.text().strip() or None,
            tax_id=self._tax_edit.text().strip(),
        )
        try:
            result = merge(self._parent_book, self._sub_book, self._out_path, options)
        except Exception as exc:  # noqa: BLE001 - surfaced to the user
            QMessageBox.critical(self, tr("ui.error_title"), tr("ui.merge_failed", detail=str(exc)))
            return

        self._last_output = result.out_path
        failures = [i for i in result.issues if i.level != "info"]
        tone = "warning" if failures else "success"
        message = tr("ui.merged_ok", name=os.path.basename(result.out_path),
                     summed=result.cells_summed)
        if failures:
            message += "  " + describe(failures[0])
        self._banner.show_message(tone, message)
        self._open_file_button.show()
        self._open_folder_button.show()
