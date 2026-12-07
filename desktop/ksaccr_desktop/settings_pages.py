"""The Settings pages of the window: Run Settings and Application, and the two still planned (#950).

The pages edit a ``Settings`` object of ``ksaccr_app.app_settings`` in place and call ``on_change`` after every
change; the window saves them. No page holds a colour (the style sheet does) and no page runs anything.
"""
from __future__ import annotations

from pathlib import Path
from typing import Callable

from ksaccr_app import app_settings as cfg
from PySide6.QtCore import QDate
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDateEdit,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from .states import StateView

DAY_NAMES = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
MACRO_LABELS = {cfg.MACRO_TRUST_CENTER: "Follow Excel's Trust Center (recommended)",
                cfg.MACRO_SESSION_LOW: "Allow the macros in this Excel session only"}
MACRO_NOTES = {
    cfg.MACRO_TRUST_CENTER: "The macros run only if Excel trusts the engine workbook: put it in a trusted location "
                            "of Excel, or ask your administrator. The application changes no security setting.",
    cfg.MACRO_SESSION_LOW: "Warning: the macros of the engine workbook run without a prompt in the Excel the "
                           "application starts, for that session only. Excel's Trust Center is not changed. "
                           "Use it only for a workbook you trust.",
}
PLANNED = {"Supervisory Parameters": "The regulatory parameters, the supervisory-factor table and the WHAT-IF mode.",
           "FX Rates": "The FX table, its source and its price date."}


def _label(text: str, name: str = "") -> QLabel:
    widget = QLabel(text)
    if name:
        widget.setObjectName(name)
    widget.setWordWrap(True)
    return widget


def _combo(values: tuple[str, ...], current: str, accessible: str) -> QComboBox:
    box = QComboBox()
    box.addItems(values)
    box.setCurrentText(current)
    box.setAccessibleName(accessible)
    return box


def _scrolled(widget: QWidget) -> QScrollArea:
    area = QScrollArea()
    area.setWidgetResizable(True)
    area.setWidget(widget)
    return area


class RunSettingsPage(QWidget):
    """Reporting date, currency, regime, conventions, calendar and weekend: what a user chooses for a run."""

    def __init__(self, settings: cfg.Settings, on_change: Callable[[], None],
                 currencies: tuple[str, ...] | None = None) -> None:
        super().__init__()
        self.settings = settings
        self.on_change = on_change
        run = settings.run
        form = QFormLayout()
        self.date = QDateEdit(QDate.fromString(run.as_of, "yyyy-MM-dd"))
        self.date.setCalendarPopup(True)
        self.date.setDisplayFormat("yyyy-MM-dd")
        self.date.setAccessibleName("Reporting date")
        self.currency = _combo(currencies or cfg.currency_choices(), run.reporting_ccy, "Reporting currency")
        self.regime = _combo(cfg.REGIMES, run.regime, "Default regime")
        self.daycount = _combo(cfg.DAYCOUNTS, run.daycount, "Day-count numerator")
        self.year = _combo(cfg.YEAR_CONVENTIONS, run.year_convention, "Days of the year")
        self.calendar = _combo(cfg.CALENDARS, run.calendar, "Bank holidays")
        for name, widget in (("Reporting date", self.date), ("Reporting currency", self.currency),
                             ("Default regime", self.regime), ("Day-count numerator", self.daycount),
                             ("Days of the year", self.year), ("Bank holidays", self.calendar)):
            form.addRow(_label(name, "formlabel"), widget)
        self.days: list[QCheckBox] = []
        weekend = QHBoxLayout()
        for index, name in enumerate(DAY_NAMES):
            box = QCheckBox(name[:3])
            box.setAccessibleName(f"Weekend: {name}")
            box.setChecked(bool(run.weekend_mask & (1 << index)))
            box.toggled.connect(lambda checked, i=index: self._weekend_changed(i, checked))
            weekend.addWidget(box)
            self.days.append(box)
        weekend.addStretch(1)
        form.addRow(_label("Weekend", "formlabel"), weekend)
        self.note = _label("", "note")
        self.date.dateChanged.connect(lambda _d: self._changed())
        for box in (self.currency, self.regime, self.daycount, self.year, self.calendar):
            box.currentTextChanged.connect(lambda _t: self._changed())
        body = QWidget()
        column = QVBoxLayout(body)
        column.addWidget(_label("Run Settings", "title"))
        column.addWidget(_label("What you choose for a run. They are applied to the engine workbook at each run.",
                                "subtitle"))
        column.addLayout(form)
        column.addWidget(self.note)
        column.addWidget(_label("The table of closing days and its calendar are planned (#950); until then the "
                                "workbook's own table applies.", "note"))
        column.addStretch(1)
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(_scrolled(body))

    def _weekend_changed(self, index: int, checked: bool) -> None:
        mask = sum(1 << i for i, box in enumerate(self.days) if box.isChecked())
        if mask in (0, 127):
            # A weekend of no day, or of every day, would leave the run without a meaning: the box is put back.
            box = self.days[index]
            box.blockSignals(True)
            box.setChecked(not checked)
            box.blockSignals(False)
            self.note.setText("Keep at least one weekend day and at least one open day.")
            return
        self.note.setText("")
        self._changed()

    def _changed(self) -> None:
        run = self.settings.run
        run.as_of = self.date.date().toString("yyyy-MM-dd")
        run.reporting_ccy = self.currency.currentText()
        run.regime = self.regime.currentText()
        run.daycount = self.daycount.currentText()
        run.year_convention = self.year.currentText()
        run.calendar = self.calendar.currentText()
        run.weekend_mask = sum(1 << i for i, box in enumerate(self.days) if box.isChecked())
        self.on_change()

    def refresh(self) -> None:
        """Show the settings again, after a reset."""
        run = self.settings.run
        widgets = (self.date, self.currency, self.regime, self.daycount, self.year, self.calendar, *self.days)
        for widget in widgets:
            widget.blockSignals(True)
        self.date.setDate(QDate.fromString(run.as_of, "yyyy-MM-dd"))
        for box, value in ((self.currency, run.reporting_ccy), (self.regime, run.regime),
                           (self.daycount, run.daycount), (self.year, run.year_convention),
                           (self.calendar, run.calendar)):
            box.setCurrentText(value)
        for index, box in enumerate(self.days):
            box.setChecked(bool(run.weekend_mask & (1 << index)))
        for widget in widgets:
            widget.blockSignals(False)
        self.note.setText("")


class ApplicationPage(QWidget):
    """The engine workbook, the macro trust mode, the folders, the theme and the amount units."""

    def __init__(self, settings: cfg.Settings, on_change: Callable[[], None], notes: list[str],
                 on_reset: Callable[[], None]) -> None:
        super().__init__()
        self.settings = settings
        self.on_change = on_change
        self.on_reset = on_reset
        app = settings.application
        form = QFormLayout()
        self.workbook = QLineEdit(app.workbook)
        self.workbook.setAccessibleName("Engine workbook")
        self.workbook.setPlaceholderText("The K-SACCR engine workbook (.xlsm)")
        self.workbook_status = _label("", "note")
        form.addRow(_label("Engine workbook", "formlabel"), self._with_browse(self.workbook, self._browse_workbook))
        form.addRow("", self.workbook_status)
        self.macro = QComboBox()
        for mode in cfg.MACRO_MODES:
            self.macro.addItem(MACRO_LABELS[mode], mode)
        self.macro.setCurrentIndex(self.macro.findData(app.macro_security))
        self.macro.setAccessibleName("Macro trust mode")
        self.macro_note = _label("")
        form.addRow(_label("Macros", "formlabel"), self.macro)
        form.addRow("", self.macro_note)
        self.data_folder = QLineEdit(app.data_folder)
        self.data_folder.setAccessibleName("Data folder")
        self.data_folder.setPlaceholderText(str(cfg.default_data_dir()))
        form.addRow(_label("Data folder", "formlabel"), self._with_browse(self.data_folder, self._browse_data))
        self.theme = _combo(cfg.THEMES, app.theme, "Theme")
        self.units = _combo(cfg.AMOUNT_UNITS, app.amount_units, "Amount units")
        form.addRow(_label("Theme", "formlabel"), self.theme)
        form.addRow(_label("Amount units", "formlabel"), self.units)
        self.notes = _label("\n".join(notes), "warn")
        self.notes.setVisible(bool(notes))
        reset = QPushButton("Reset all settings to template")
        reset.clicked.connect(self._reset)
        for edit in (self.workbook, self.data_folder):
            edit.editingFinished.connect(self._changed)
        self.macro.currentIndexChanged.connect(lambda _i: self._changed())
        for box in (self.theme, self.units):
            box.currentTextChanged.connect(lambda _t: self._changed())
        body = QWidget()
        column = QVBoxLayout(body)
        column.addWidget(_label("Application", "title"))
        column.addWidget(_label("The engine and the preferences of this application. They are saved for you, "
                                "outside the repository.", "subtitle"))
        column.addWidget(self.notes)
        column.addLayout(form)
        row = QHBoxLayout()
        row.addWidget(reset)
        row.addStretch(1)
        column.addLayout(row)
        column.addStretch(1)
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(_scrolled(body))
        self._show_state()

    @staticmethod
    def _with_browse(edit: QLineEdit, action: Callable[[], None]) -> QWidget:
        holder = QWidget()
        row = QHBoxLayout(holder)
        row.setContentsMargins(0, 0, 0, 0)
        button = QPushButton("Browse")
        button.setAccessibleName("Browse for " + edit.accessibleName().lower())
        button.clicked.connect(action)
        row.addWidget(edit, 1)
        row.addWidget(button)
        return holder

    def _browse_workbook(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Choose the engine workbook", self.workbook.text(),
                                              "Macro-enabled workbook (*.xlsm)")
        if path:
            self.workbook.setText(str(Path(path)))
            self._changed()

    def _browse_data(self) -> None:
        path = QFileDialog.getExistingDirectory(self, "Choose the data folder", self.data_folder.text())
        if path:
            self.data_folder.setText(str(Path(path)))
            self._changed()

    def _show_state(self) -> None:
        problem = cfg.check_workbook(self.settings.application.workbook)
        self.workbook_status.setText(problem or "The engine workbook was found.")
        mode = self.settings.application.macro_security
        self.macro_note.setText(MACRO_NOTES[mode])
        self.macro_note.setObjectName("warn" if mode == cfg.MACRO_SESSION_LOW else "note")
        self.macro_note.style().unpolish(self.macro_note)
        self.macro_note.style().polish(self.macro_note)

    def _changed(self) -> None:
        app = self.settings.application
        app.workbook = self.workbook.text().strip()
        app.macro_security = str(self.macro.currentData())
        app.data_folder = self.data_folder.text().strip()
        app.theme = self.theme.currentText()
        app.amount_units = self.units.currentText()
        self._show_state()
        self.on_change()

    def _reset(self) -> None:
        answer = QMessageBox.question(self, "Reset all settings",
                                      "Reset every setting to the template's value? The engine workbook and the "
                                      "folders you chose are cleared.")
        if answer == QMessageBox.StandardButton.Yes:
            self.on_reset()

    def refresh(self) -> None:
        """Show the settings again, after a reset."""
        app = self.settings.application
        widgets = (self.workbook, self.data_folder, self.macro, self.theme, self.units)
        for widget in widgets:
            widget.blockSignals(True)
        self.workbook.setText(app.workbook)
        self.data_folder.setText(app.data_folder)
        self.macro.setCurrentIndex(self.macro.findData(app.macro_security))
        self.theme.setCurrentText(app.theme)
        self.units.setCurrentText(app.amount_units)
        for widget in widgets:
            widget.blockSignals(False)
        self._show_state()


class SettingsPage(QTabWidget):
    """Run Settings, Supervisory Parameters, FX Rates and Application as tabs; the unbuilt ones say so."""

    def __init__(self, settings: cfg.Settings, notes: list[str], save: Callable[[], None]) -> None:
        super().__init__()
        self.settings = settings
        self.save = save
        self.run_page = RunSettingsPage(settings, save)
        self.application_page = ApplicationPage(settings, save, notes, self._reset)
        self.addTab(self.run_page, "Run Settings")
        for name, text in PLANNED.items():
            view = StateView()
            view.show_empty(f"{name} is planned", f"{text} The page exists in the desktop preview "
                            "(desktop/preview) and is not moved here yet; it comes with #950.")
            self.addTab(view, name)
        self.addTab(self.application_page, "Application")

    def _reset(self) -> None:
        defaults = cfg.Settings()
        self.settings.application.__dict__.update(defaults.application.__dict__)
        self.settings.run.__dict__.update(defaults.run.__dict__)
        self.run_page.refresh()
        self.application_page.refresh()
        self.save()
