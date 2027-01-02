"""The Settings pages of the window: Run Settings with its table of closing days, Supervisory Parameters, FX Rates
and Application (#950).

The pages edit a ``Settings`` object of ``ksaccr_app.app_settings`` in place and call ``on_change`` after every
change; the window saves them. No page holds a colour (the style sheet does, from the token set of the theme, so the
pages follow Light and Dark) and no page runs anything. A table the user never edited, the closing days or the FX
rates, is shown as the template has it and leaves the engine workbook's own table in place at a run.
"""
from __future__ import annotations

from pathlib import Path
from typing import Any, Callable

from ksaccr_app import app_settings as cfg
from ksaccr_app import settings_clipboard as clip
from PySide6.QtCore import QDate, QEvent, QObject, Qt
from PySide6.QtGui import QGuiApplication, QKeyEvent, QKeySequence
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCalendarWidget,
    QCheckBox,
    QComboBox,
    QDateEdit,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

LIMIT_LABELS = ("early warning", "breach", "escalation")
# The width of every field of Run Settings, so that the form does not run across the page (decision of 2026-12-20).
FIELD_WIDTH = 220
# The width of the labels of Run Settings, so that each stays on one line (decision of 2026-12-20).
LABEL_WIDTH = 190
# A date field shows a whole yyyy-MM-dd date beside its arrow, and its calendar every day (decision of 2026-12-20).
DATE_FIELD_WIDTH = 150
CALENDAR_SIZE = (320, 230)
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
# The Bank holidays choices that read the table of closing days (#884); the others keep it but ignore it.
READS_TABLE = ("TABLE", "TARGET+TABLE", "WEEKENDS+TABLE")
FACTOR_COLUMNS = (("Key", "key"), ("Class", "asset_class"), ("Category", "category"), ("Factor", "factor"),
                  ("Correlation", "correlation"), ("Option vol", "option_volatility"),
                  ("Commodity set", "commodity_hedging_set"), ("Regimes", "regimes"), ("Reference", "reference"))


def _label(text: str, name: str = "") -> QLabel:
    widget = QLabel(text)
    if name:
        widget.setObjectName(name)
    widget.setWordWrap(True)
    return widget


def _date_edit(text: str, accessible: str) -> QDateEdit:
    """A yyyy-MM-dd date field with a calendar, wide enough for the whole date, whose calendar shows each day and
    no week numbers."""
    field = QDateEdit(QDate.fromString(text, "yyyy-MM-dd"))
    field.setCalendarPopup(True)
    field.setDisplayFormat("yyyy-MM-dd")
    field.setAccessibleName(accessible)
    field.setMinimumWidth(max(DATE_FIELD_WIDTH, field.fontMetrics().horizontalAdvance("0000-00-00") + 56))
    calendar = field.calendarWidget()
    calendar.setVerticalHeaderFormat(QCalendarWidget.VerticalHeaderFormat.NoVerticalHeader)
    calendar.setMinimumSize(*CALENDAR_SIZE)
    return field


def _form_label(text: str) -> QLabel:
    """A label of the Run Settings form, at the width that keeps it on one line."""
    widget = _label(text, "formlabel")
    widget.setMinimumWidth(LABEL_WIDTH)
    return widget


def _combo(values: tuple[str, ...], current: str, accessible: str) -> QComboBox:
    box = QComboBox()
    box.addItems(values)
    box.setCurrentText(current)
    box.setAccessibleName(accessible)
    return box


def shown(value: Any) -> str:
    """A template value as the pages show it: TRUE or FALSE, a number without a trailing .0, blank for none."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _table(headers: tuple[str, ...], accessible: str) -> QTableWidget:
    view = QTableWidget(0, len(headers))
    view.setHorizontalHeaderLabels(list(headers))
    view.setAccessibleName(accessible)
    view.verticalHeader().setVisible(False)
    view.setAlternatingRowColors(True)
    view.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
    view.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
    view.setTabKeyNavigation(False)    # Tab leaves the table for the next control; the arrows move inside it
    header = view.horizontalHeader()
    header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)    # the user drags the column widths
    header.setStretchLastSection(True)
    return view


FIT_LIMIT = 480     # pixels: the widest a column starts, so a long description does not push the others away
FIT_FLOOR = 72      # pixels: the narrowest a column starts, so an edited value has room


def _fit(view: QTableWidget) -> None:
    """Start each column at the width of its contents, once; afterwards the widths are the user's.

    Every column can be dragged wider or narrower (Interactive); the last one also takes the free width,
    so the table stays full. The first fill with rows sets the starting widths, between FIT_FLOOR and
    FIT_LIMIT; later refreshes leave the widths the user chose.
    """
    if view.property("fitted") or view.rowCount() == 0:
        return
    view.resizeColumnsToContents()
    for index in range(view.columnCount()):
        view.setColumnWidth(index, max(FIT_FLOOR, min(view.columnWidth(index), FIT_LIMIT)))
    view.setProperty("fitted", True)


def _item(text: str, editable: bool = False) -> QTableWidgetItem:
    item = QTableWidgetItem(text)
    flags = Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled
    item.setFlags(flags | Qt.ItemFlag.ItemIsEditable if editable else flags)
    return item


def _clipboard(views: tuple[QTableWidget, ...], copy_text: Callable[[], str],
               paste_text: Callable[[str], None]) -> tuple[QPushButton, QPushButton]:
    """Copy and Paste buttons for a table, and Ctrl+C and Ctrl+V on it (#1003): the table goes to the clipboard as
    Excel copies a range, and a paste from Excel goes through the page's checks. The keys act on the table itself,
    not on a cell being edited, which keeps its own copy and paste."""
    copy = QPushButton("Copy")
    copy.setToolTip("Copy the table, with its header, to paste it into Excel.")
    paste = QPushButton("Paste")
    paste.setToolTip("Paste rows copied from Excel. Each value is checked as a typed one; a paste with a value "
                     "that is refused changes nothing.")

    def do_copy() -> None:
        clipboard = QGuiApplication.clipboard()
        if clipboard is not None:
            clipboard.setText(copy_text())

    def do_paste() -> None:
        clipboard = QGuiApplication.clipboard()
        paste_text(clipboard.text() if clipboard is not None else "")

    copy.clicked.connect(do_copy)
    paste.clicked.connect(do_paste)
    for view in views:
        _TableKeys(view, do_copy, do_paste)
    return copy, paste


class _TableKeys(QObject):
    """Ctrl+C and Ctrl+V on a table (#1003). A filter, not a QShortcut: the view takes Ctrl+C itself to copy the
    current cell, before any shortcut of its own. A cell being edited has its own editor and keeps its keys."""

    def __init__(self, view: QTableWidget, copy: Callable[[], None], paste: Callable[[], None]) -> None:
        super().__init__(view)
        self.copy = copy
        self.paste = paste
        view.installEventFilter(self)

    def eventFilter(self, watched: QObject, event: QEvent) -> bool:
        if event.type() in (QEvent.Type.KeyPress, QEvent.Type.ShortcutOverride) and isinstance(event, QKeyEvent):
            for keys, action in ((QKeySequence.StandardKey.Copy, self.copy),
                                 (QKeySequence.StandardKey.Paste, self.paste)):
                if event.matches(keys):
                    event.accept()
                    if event.type() == QEvent.Type.KeyPress:
                        action()
                    return True
        return False


def _restyle(widget: QWidget, name: str) -> None:
    widget.setObjectName(name)
    widget.style().unpolish(widget)
    widget.style().polish(widget)


def _scrolled(widget: QWidget) -> QScrollArea:
    area = QScrollArea()
    area.setWidgetResizable(True)
    area.setWidget(widget)
    return area


class RunSettingsPage(QWidget):
    """Reporting date, currency, regime, conventions, calendar, weekend and limit levels: what a user chooses for a
    run."""

    def __init__(self, settings: cfg.Settings, on_change: Callable[[], None],
                 currencies: tuple[str, ...] | None = None) -> None:
        super().__init__()
        self.settings = settings
        self.on_change = on_change
        run = settings.run
        form = QFormLayout()
        form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.FieldsStayAtSizeHint)
        self.date = _date_edit(run.as_of, "Reporting date")
        self.currency = _combo(currencies or cfg.currency_choices(), run.reporting_ccy, "Reporting currency")
        self.regime = _combo(cfg.REGIMES, run.regime, "Default regime")
        self.daycount = _combo(cfg.DAYCOUNTS, run.daycount, "Day-count numerator")
        self.year = _combo(cfg.YEAR_CONVENTIONS, run.year_convention, "Days of the year")
        self.calendar = _combo(cfg.CALENDARS, run.calendar, "Bank holidays")
        for name, widget in (("Reporting date", self.date), ("Reporting currency", self.currency),
                             ("Default regime", self.regime), ("Day-count numerator", self.daycount),
                             ("Days of the year", self.year), ("Bank holidays", self.calendar)):
            widget.setFixedWidth(FIELD_WIDTH)
            form.addRow(_form_label(name), widget)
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
        form.addRow(_form_label("Weekend"), weekend)
        # The levels of the internal limits (#837): utilisation in percent, as the Limits page shows it (#1014).
        self.limits: list[QDoubleSpinBox] = []
        for name, label in zip(cfg.LIMIT_NAMES, LIMIT_LABELS):
            spin = QDoubleSpinBox()
            spin.setRange(0.0, 1000.0)
            spin.setDecimals(1)
            spin.setSingleStep(5.0)
            spin.setSuffix(" %")
            spin.setValue(getattr(run, name) * 100)
            spin.setAccessibleName(f"Limit level: {label}")
            spin.setFixedWidth(FIELD_WIDTH)
            spin.valueChanged.connect(lambda _v: self._limits_changed())
            form.addRow(_form_label(f"Limit: {label}"), spin)
            self.limits.append(spin)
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
        column.addWidget(self._closing_days())
        column.addStretch(1)
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(_scrolled(body))
        self._show_days()

    def _closing_days(self) -> QWidget:
        """The table of closing days: sorted, without repeats, added with a calendar, at most the workbook's 100."""
        box = QWidget()
        column = QVBoxLayout(box)
        column.setContentsMargins(0, 12, 0, 0)
        column.addWidget(_label("Table of closing days", "section"))
        self.days_state = _label("", "note")
        self.days_unused = _label("", "warn")
        self.days_table = _table(("Date", "Description"), "Table of closing days")
        self.days_table.setMinimumHeight(180)
        self.day_date = _date_edit(self.settings.run.as_of, "Closing day to add")
        self.day_text = QLineEdit()
        self.day_text.setAccessibleName("Description of the closing day")
        self.day_text.setPlaceholderText("Description (optional)")
        self.day_note = _label("", "note")
        add = QPushButton("Add closing day")
        add.setObjectName("primary")
        remove = QPushButton("Remove")
        remove.setAccessibleName("Remove the selected closing days")
        remove_all = QPushButton("Remove all")
        reset = QPushButton("Reset to template")
        reset.setToolTip("Replace the closing days with those of the workbook template.")
        copy_days, paste_days = _clipboard((self.days_table,), self.copy_days, self.paste_days)
        add.clicked.connect(self.add_day)
        self.day_text.returnPressed.connect(self.add_day)
        remove.clicked.connect(self.remove_days)
        remove_all.clicked.connect(lambda: self._set_days([]))
        reset.clicked.connect(lambda: self._set_days(cfg.template_holidays()))
        adder = QHBoxLayout()
        adder.addWidget(self.day_date)
        adder.addWidget(self.day_text, 1)
        adder.addWidget(add)
        buttons = QHBoxLayout()
        for button in (remove, remove_all):
            buttons.addWidget(button)
        buttons.addStretch(1)
        for button in (copy_days, paste_days, reset):
            buttons.addWidget(button)
        for widget in (self.days_state, self.days_unused):
            column.addWidget(widget)
        column.addLayout(adder)
        column.addWidget(self.day_note)
        column.addWidget(self.days_table)
        column.addLayout(buttons)
        return box

    def copy_days(self) -> str:
        """The closing days shown, as Excel copies a range."""
        return clip.days_tsv(self.shown_days())

    def paste_days(self, text: str) -> None:
        """Add the closing days pasted from Excel; a refused paste changes nothing and says why."""
        try:
            days, message = clip.paste_days(self.shown_days(), text)
        except clip.PasteError as error:
            self.day_note.setText(str(error))
            return
        self._set_days(days)
        self.day_note.setText(message)

    def shown_days(self) -> list[cfg.ClosingDay]:
        """The closing days on the page: the user's table, or the template's while it was never edited."""
        return list(self.settings.holidays) if self.settings.holidays is not None else cfg.template_holidays()

    def add_day(self) -> None:
        day = self.day_date.date().toString("yyyy-MM-dd")
        days = self.shown_days()
        if any(existing.date == day for existing in days):
            self.day_note.setText(f"{day} is already in the table.")
            return
        if len(days) >= cfg.HOLIDAY_LIMIT:
            self.day_note.setText(f"The table holds at most {cfg.HOLIDAY_LIMIT} closing days, as the workbook does.")
            return
        self._set_days(days + [cfg.ClosingDay(day, self.day_text.text().strip())])
        self.day_text.clear()
        self.day_note.setText(f"{day} added.")

    def remove_days(self) -> None:
        rows = {index.row() for index in self.days_table.selectionModel().selectedRows()}
        if not rows:
            self.day_note.setText("Select the closing days to remove.")
            return
        self._set_days([day for row, day in enumerate(self.shown_days()) if row not in rows])
        self.day_note.setText("")

    def _set_days(self, days: list[cfg.ClosingDay]) -> None:
        self.settings.holidays = sorted(days, key=lambda day: day.date)
        self._show_days()
        self.on_change()

    def _show_days(self) -> None:
        days = self.shown_days()
        self.days_table.setRowCount(len(days))
        for row, day in enumerate(days):
            self.days_table.setItem(row, 0, _item(day.date))
            self.days_table.setItem(row, 1, _item(day.description))
        _fit(self.days_table)
        if self.settings.holidays is None:
            self.days_state.setText("The engine workbook keeps its own table of closing days until you change "
                                    "this one; the template's table is shown.")
        else:
            self.days_state.setText(f"{len(days)} closing day(s), written to the engine workbook at each run.")
        calendar = self.settings.run.calendar
        self.days_unused.setText(f"Not used: with Bank holidays {calendar} the table is ignored. It is kept, and "
                                 "counts again with TABLE, TARGET+TABLE or WEEKENDS+TABLE.")
        self.days_unused.setVisible(calendar not in READS_TABLE)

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

    def _limits_changed(self) -> None:
        levels = tuple(round(spin.value() / 100, 6) for spin in self.limits)
        problem = cfg.limit_problem(levels)
        if problem:
            # The workbook would write no limit status (PRM-LIMITS): the last valid levels are kept until fixed.
            self.note.setText(problem + " The last valid levels are kept until then.")
            return
        self.note.setText("")
        for name, level in zip(cfg.LIMIT_NAMES, levels):
            setattr(self.settings.run, name, level)
        self.on_change()

    def _changed(self) -> None:
        run = self.settings.run
        run.as_of = self.date.date().toString("yyyy-MM-dd")
        run.reporting_ccy = self.currency.currentText()
        run.regime = self.regime.currentText()
        run.daycount = self.daycount.currentText()
        run.year_convention = self.year.currentText()
        run.calendar = self.calendar.currentText()
        run.weekend_mask = sum(1 << i for i, box in enumerate(self.days) if box.isChecked())
        self._show_days()
        self.on_change()

    def refresh(self) -> None:
        """Show the settings again, after a reset."""
        run = self.settings.run
        widgets = (self.date, self.currency, self.regime, self.daycount, self.year, self.calendar, *self.days,
                   *self.limits)
        for widget in widgets:
            widget.blockSignals(True)
        self.date.setDate(QDate.fromString(run.as_of, "yyyy-MM-dd"))
        for box, value in ((self.currency, run.reporting_ccy), (self.regime, run.regime),
                           (self.daycount, run.daycount), (self.year, run.year_convention),
                           (self.calendar, run.calendar)):
            box.setCurrentText(value)
        for index, box in enumerate(self.days):
            box.setChecked(bool(run.weekend_mask & (1 << index)))
        for name, spin in zip(cfg.LIMIT_NAMES, self.limits):
            spin.setValue(getattr(run, name) * 100)
        for widget in widgets:
            widget.blockSignals(False)
        self.note.setText("")
        self.day_note.setText("")
        self._show_days()


class SupervisoryParametersPage(QWidget):
    """The regulatory parameters and the supervisory-factor table with their references. Read-only until Edit;
    a parameter or a factor value off its regulatory value makes a run WHAT-IF, as in the workbook, until Restore
    regulatory values (#1003). Of a factor row, the factor, the correlation and the option volatility can be
    edited, each where the regulatory row has a value."""

    def __init__(self, settings: cfg.Settings, on_change: Callable[[], None]) -> None:
        super().__init__()
        self.settings = settings
        self.on_change = on_change
        self.regulatory = cfg.template_parameters()
        self._filling = False
        self.edit = QPushButton("Edit")
        self.edit.setCheckable(True)
        self.edit.setAccessibleName("Edit the supervisory parameters")
        restore = QPushButton("Restore regulatory values")
        self.pasted = _label("", "note")
        self.state = _label("", "ok")
        self.state.setWordWrap(False)
        self.state.setAccessibleName("Parameter set")
        self.whatif = _label("", "warn")
        self.error = _label("", "error")
        self.params = _table(("Code", "Description", "Value", "Reference"), "Supervisory parameters")
        self.factors = _table(tuple(name for name, _key in FACTOR_COLUMNS), "Supervisory factors")
        self.factor_rows = cfg.template_factors()
        factors = self.factor_rows
        tabs = QTabWidget()
        tabs.addTab(self.params, f"Parameters ({len(self.regulatory)})")
        holder = QWidget()
        inner = QVBoxLayout(holder)
        inner.addWidget(self.factors, 1)
        inner.addWidget(_label("Edit makes the factor, the correlation and the option volatility editable where the "
                               "regulatory row has a value: the factor and the correlation from 0 to 1, the option "
                               "volatility from 0 to 5, as the engine workbook accepts them. Each run sends the "
                               "table shown.", "note"))
        tabs.addTab(holder, f"Supervisory factors ({len(factors)})")
        self.tabs = tabs
        copy, paste = _clipboard((self.params, self.factors), self.copy_table, self.paste_table)
        bar = QHBoxLayout()
        bar.addWidget(self.edit)
        bar.addWidget(restore)
        bar.addWidget(copy)
        bar.addWidget(paste)
        bar.addStretch(1)
        bar.addWidget(_label("Parameter set:", "formlabel"))
        bar.addWidget(self.state)
        column = QVBoxLayout(self)
        column.addWidget(_label("Supervisory Parameters", "title"))
        column.addWidget(_label("The regulatory parameters of CRE52 and the CRR and the supervisory-factor table, as "
                                "the template holds them. Read-only: Edit makes the parameter and factor values "
                                "editable, and a value other than the regulatory one makes a run WHAT-IF, as in the "
                                "workbook, except for the convention IRBucketOffset. Each run sends the values shown.",
                                "subtitle"))
        column.addLayout(bar)
        column.addWidget(self.whatif)
        column.addWidget(self.error)
        column.addWidget(self.pasted)
        column.addWidget(tabs, 1)
        self.edit.toggled.connect(self._editable)
        restore.clicked.connect(self.restore)
        self.params.itemChanged.connect(self._value_changed)
        self.factors.itemChanged.connect(self._factor_changed)
        self.refresh()

    def _editable(self, on: bool) -> None:
        self.edit.setText("Editing" if on else "Edit")
        triggers = (QAbstractItemView.EditTrigger.DoubleClicked | QAbstractItemView.EditTrigger.EditKeyPressed
                    | QAbstractItemView.EditTrigger.AnyKeyPressed)
        for view in (self.params, self.factors):
            view.setEditTriggers(triggers if on else QAbstractItemView.EditTrigger.NoEditTriggers)
        self.refresh()

    def value_of(self, code: str) -> Any:
        """The value a run uses: the user's override, or the regulatory value."""
        regulatory = next(row["value"] for row in self.regulatory if row["code"] == code)
        return self.settings.parameters.get(code, regulatory)

    def set_value(self, code: str, text: str) -> str:
        """Take a typed value: an empty text when accepted, else why not, in words."""
        regulatory = next(row["value"] for row in self.regulatory if row["code"] == code)
        try:
            value = cfg.parameter_value(text, regulatory)
        except ValueError as error:
            return f"{code}: {text!r} {error}; the value is unchanged."
        if cfg.same_value(value, regulatory):
            self.settings.parameters.pop(code, None)
        else:
            self.settings.parameters[code] = value
        self.on_change()
        return ""

    def copy_table(self) -> str:
        """The table of the tab shown, parameters or factors, as Excel copies a range."""
        if self.tabs.currentIndex() == 1:
            return clip.factors_tsv(self.settings)
        return clip.parameters_tsv(self.settings)

    def paste_table(self, text: str) -> None:
        """Take the values pasted from Excel into the table of the tab shown. As typing, it needs Edit; a refused
        paste changes nothing and says why."""
        message = ""
        if not self.edit.isChecked():
            self.error.setText("Press Edit before pasting values, as before typing them; nothing is pasted.")
        else:
            try:
                if self.tabs.currentIndex() == 1:
                    message = clip.paste_factors(self.settings, text)
                else:
                    message = clip.paste_parameters(self.settings, text)
            except clip.PasteError as error:
                self.error.setText(str(error))
            else:
                self.error.setText("")
                self.on_change()
        self.refresh(keep_error=True)
        self.pasted.setText(message)
        self.pasted.setVisible(bool(message))

    def factor_of(self, key: str, name: str) -> Any:
        """The factor value a run uses: the user's, or the regulatory one (None where the row has none)."""
        regulatory = next(row.get(name) for row in self.factor_rows if row["key"] == key)
        return self.settings.factors.get(key, {}).get(name, regulatory)

    def set_factor(self, key: str, name: str, text: str) -> str:
        """Take a typed factor value: an empty text when accepted, else why not, in words."""
        regulatory = next(row.get(name) for row in self.factor_rows if row["key"] == key)
        label = cfg.FACTOR_NAMES[name]
        if regulatory is None:
            return f"{key}: the row has no {label}; the value is unchanged."
        try:
            value = cfg.factor_value(text, name)
        except ValueError as error:
            return f"{key} {label}: {text!r} {error}; the value is unchanged."
        values = self.settings.factors.setdefault(key, {})
        if cfg.same_value(value, regulatory):
            values.pop(name, None)
        else:
            values[name] = value
        if not values:
            self.settings.factors.pop(key, None)
        self.on_change()
        return ""

    def _factor_changed(self, item: QTableWidgetItem) -> None:
        if self._filling:
            return
        name = FACTOR_COLUMNS[item.column()][1]
        cell = self.factors.item(item.row(), 0)
        if cell is None or name not in cfg.FACTOR_NAMES:
            return
        self.error.setText(self.set_factor(cell.text(), name, item.text()))
        self.error.setVisible(bool(self.error.text()))
        self.refresh(keep_error=True)

    def _value_changed(self, item: QTableWidgetItem) -> None:
        if self._filling or item.column() != 2:
            return
        cell = self.params.item(item.row(), 0)
        if cell is None:
            return
        self.error.setText(self.set_value(cell.text(), item.text()))
        self.error.setVisible(bool(self.error.text()))
        self.refresh(keep_error=True)

    def restore(self) -> None:
        self.settings.parameters.clear()
        self.settings.factors.clear()
        self.on_change()
        self.refresh()

    def refresh(self, keep_error: bool = False) -> None:
        """Show the values, the parameter set and the values off the regulatory set."""
        self._filling = True
        editing = self.edit.isChecked()
        self.params.setRowCount(len(self.regulatory))
        for row, entry in enumerate(self.regulatory):
            code = entry["code"]
            self.params.setItem(row, 0, _item(code))
            self.params.setItem(row, 1, _item(str(entry.get("description") or "")))
            self.params.setItem(row, 2, _item(shown(self.value_of(code)), editable=editing))
            self.params.setItem(row, 3, _item(str(entry.get("reference") or "")))
        _fit(self.params)
        self.factors.setRowCount(len(self.factor_rows))
        for row, entry in enumerate(self.factor_rows):
            for col, (_name, key) in enumerate(FACTOR_COLUMNS):
                if key in cfg.FACTOR_NAMES:
                    value = self.factor_of(str(entry["key"]), key)
                    self.factors.setItem(row, col, _item(shown(value), editable=editing and value is not None))
                else:
                    self.factors.setItem(row, col, _item(shown(entry.get(key))))
        _fit(self.factors)
        self._filling = False
        state = cfg.parameter_state(self.settings)
        self.state.setText(state)
        _restyle(self.state, "warn" if state == cfg.WHAT_IF else "ok")
        changed = [f"{code} {shown(value)} (regulatory {shown(self._regulatory(code))})"
                   for code, value in cfg.deviations(self.settings).items()]
        changed += [f"{key} {cfg.FACTOR_NAMES[name]} {shown(value)} (regulatory {shown(regulatory)})"
                    for key, name, value, regulatory in cfg.factor_deviations(self.settings)]
        conventions = [f"{code} {shown(value)} (regulatory {shown(self._regulatory(code))})"
                       for code, value in self.settings.parameters.items() if code in cfg.CONVENTIONS]
        lines = []
        if changed:
            lines.append(f"WHAT-IF: {len(changed)} value(s) differ from the regulatory set: {'; '.join(changed)}. "
                         "A run with them is WHAT-IF, never REGULATORY; Restore regulatory values undoes them.")
        if conventions:
            lines.append(f"Convention changed: {'; '.join(conventions)}. The engine uses it, but as a convention it "
                         "does not make the run WHAT-IF; Restore regulatory values undoes it.")
        self.whatif.setText("\n".join(lines))
        _restyle(self.whatif, "warn" if changed else "note")
        self.whatif.setVisible(bool(lines))
        if not keep_error:
            self.error.setText("")
        self.error.setVisible(bool(self.error.text()))
        self.pasted.setText("")
        self.pasted.setVisible(False)

    def _regulatory(self, code: str) -> Any:
        return next(row["value"] for row in self.regulatory if row["code"] == code)


class FxRatesPage(QWidget):
    """The FX table: units of each currency per one unit of the reporting currency, quoted as the market does.
    Until a rate is changed the template's rates are shown and the engine workbook keeps its own table. A currency
    beyond the template's can be added with its rate, and the source and price date of the rates named (#1003)."""

    def __init__(self, settings: cfg.Settings, on_change: Callable[[], None]) -> None:
        super().__init__()
        self.settings = settings
        self.on_change = on_change
        self.template = cfg.template_fx()
        params = cfg.template_params()
        self.template_base = next((str(row.get("value")) for row in params.get("run_settings", [])
                                   if isinstance(row, dict) and row.get("code") == "ReportingCcy"), "EUR")
        self.template_source = str(params.get("fx_source") or "")
        self.template_date = str(params.get("fx_price_date") or "")
        self._filling = False
        self.subtitle = _label("", "subtitle")
        self.state = _label("", "note")
        self.error = _label("", "error")
        self.table = _table(("Currency pair", "Description", "Rate"), "FX rates")
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked
                                   | QAbstractItemView.EditTrigger.EditKeyPressed
                                   | QAbstractItemView.EditTrigger.AnyKeyPressed)
        self.count = _label("", "note")
        self.pasted = _label("", "note")
        reset = QPushButton("Reset to template")
        reset.setToolTip("Use the engine workbook's own FX table again; the template's rates are shown.")
        reset.clicked.connect(self.reset)
        self.source = QComboBox()
        self.source.setEditable(True)
        self.source.addItems(list(cfg.FX_SOURCES))
        self.source.setAccessibleName("Source of the rates")
        self.source.setMinimumContentsLength(18)
        self.source.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.price_date = QLineEdit()
        self.price_date.setPlaceholderText("yyyy-mm-dd")
        self.price_date.setAccessibleName("Price date of the rates")
        self.new_code = QLineEdit()
        self.new_code.setMaxLength(3)
        self.new_code.setPlaceholderText("Code")
        self.new_code.setAccessibleName("Code of the currency to add")
        self.new_description = QLineEdit()
        self.new_description.setPlaceholderText("Description")
        self.new_description.setAccessibleName("Description of the currency to add")
        self.new_rate = QLineEdit()
        self.new_rate.setPlaceholderText("Rate")
        self.new_rate.setAccessibleName("Rate of the currency to add")
        self.count.setWordWrap(False)
        add = QPushButton("Add currency")
        remove = QPushButton("Remove currency")
        copy, paste = _clipboard((self.table,), self.copy_table, self.paste_table)
        remove.setToolTip("Remove the selected currency; only a currency you added can be removed.")
        bar = QHBoxLayout()
        bar.addWidget(self.count)
        bar.addStretch(1)
        bar.addWidget(_label("Source:", "formlabel"))
        bar.addWidget(self.source)
        bar.addWidget(_label("Price date:", "formlabel"))
        bar.addWidget(self.price_date)
        bar.addWidget(copy)
        bar.addWidget(paste)
        bar.addWidget(reset)
        adding = QHBoxLayout()
        adding.addWidget(self.new_code)
        adding.addWidget(self.new_description, 1)
        adding.addWidget(self.new_rate)
        adding.addWidget(add)
        adding.addWidget(remove)
        column = QVBoxLayout(self)
        column.addWidget(_label("FX Rates", "title"))
        column.addWidget(self.subtitle)
        column.addWidget(self.state)
        column.addWidget(self.error)
        column.addWidget(self.pasted)
        column.addLayout(bar)
        column.addWidget(self.table, 1)
        column.addLayout(adding)
        self.table.itemChanged.connect(self._rate_changed)
        typed = self.source.lineEdit()
        if typed is not None:
            typed.editingFinished.connect(lambda: self._show(self.set_source(self.source.currentText())))
        self.source.activated.connect(lambda _index: self._show(self.set_source(self.source.currentText())))
        self.price_date.editingFinished.connect(lambda: self._show(self.set_price_date(self.price_date.text())))
        add.clicked.connect(self._add_clicked)
        remove.clicked.connect(self._remove_clicked)
        self.refresh()

    def codes(self) -> list[str]:
        """The currencies of the table: the template's, then the ones the user added."""
        added = list(self.settings.fx.added) if self.settings.fx is not None else []
        return [str(row["code"]) for row in self.template] + added

    def rates(self) -> dict[str, float]:
        """The rates on the page, per one unit of the run's reporting currency: the user's table, or the template's,
        rebased when they were quoted against another currency."""
        currency = self.settings.run.reporting_ccy
        if self.settings.fx is not None:
            base_rates = self.settings.fx.rates
        else:
            base_rates = {str(row["code"]): float(row["units_per_reporting_ccy"]) for row in self.template
                          if isinstance(row.get("units_per_reporting_ccy"), (int, float))}
        divisor = base_rates.get(currency)
        if not divisor:
            return {}
        return {code: 1.0 if code == currency else rate / divisor for code, rate in base_rates.items()}

    def _own(self) -> cfg.FxSettings:
        """The user's FX table, made from the rates shown the first time the user changes anything."""
        if self.settings.fx is None:
            self.settings.fx = cfg.FxSettings(self.settings.run.reporting_ccy, self.rates())
        return self.settings.fx

    @staticmethod
    def _rate(code: str, text: str) -> float | str:
        """A typed rate, or why it is not one, in words."""
        try:
            rate = float(text.strip().replace(",", "."))
        except ValueError:
            return f"{code}: {text!r} is not a number; the rate is unchanged."
        if not rate > 0 or rate == float("inf"):
            return f"{code}: the rate must be a number greater than zero; the rate is unchanged."
        return rate

    def set_rate(self, code: str, text: str) -> str:
        """Take a typed rate: an empty text when accepted, else why not, in words."""
        rate = self._rate(code, text)
        if isinstance(rate, str):
            return rate
        rates = self.rates()
        rates[code] = rate
        fx = self._own()
        fx.base, fx.rates = self.settings.run.reporting_ccy, rates
        self.on_change()
        return ""

    def _rows(self) -> list[tuple[str, str, float | None]]:
        """The table's rows: currency, description and rate per one unit of the reporting currency."""
        added = self.settings.fx.added if self.settings.fx is not None else {}
        rows = [(str(entry["code"]), str(entry.get("description") or "")) for entry in self.template]
        rows += [(code, description or "(added)") for code, description in added.items()]
        rates = self.rates()
        return [(code, description, rates.get(code)) for code, description in rows]

    def copy_table(self) -> str:
        """The FX table shown, as Excel copies a range."""
        return clip.fx_tsv(self.settings.run.reporting_ccy, self._rows())

    def paste_table(self, text: str) -> None:
        """Take the rates pasted from Excel; a refused paste changes nothing and says why."""
        currency = self.settings.run.reporting_ccy
        known = {code: rate for code, _description, rate in self._rows() if rate is not None}
        try:
            rates, message = clip.paste_fx(currency, known, text)
        except clip.PasteError as error:
            self._show(str(error))
            return
        fx = self._own()
        fx.base, fx.rates = currency, rates
        self.on_change()
        self.refresh()
        self.pasted.setText(message)
        self.pasted.setVisible(True)

    def add_currency(self, code: str, description: str, text: str) -> str:
        """Add a currency beyond the template's with its rate: an empty text when added, else why not."""
        code = code.strip().upper()
        problem = cfg.currency_problem(code, self.codes())
        if problem:
            return problem + " Nothing is added."
        if len(self.codes()) >= cfg.FX_LIMIT:
            return f"The engine reads at most {cfg.FX_LIMIT} currencies; {code} is not added."
        rate = self._rate(code, text)
        if isinstance(rate, str):
            return rate.replace("the rate is unchanged", "nothing is added")
        rates = self.rates()
        rates[code] = rate
        fx = self._own()
        fx.base, fx.rates = self.settings.run.reporting_ccy, rates
        fx.added[code] = description.strip()
        self.on_change()
        return ""

    def remove_currency(self, code: str) -> str:
        """Remove a currency the user added: an empty text when removed, else why not."""
        fx = self.settings.fx
        if fx is None or code not in fx.added:
            return f"{code} is a currency of the template; only a currency you added can be removed."
        del fx.added[code]
        fx.rates.pop(code, None)
        self.on_change()
        return ""

    def set_source(self, text: str) -> str:
        """Name the source of the rates; the rates themselves do not change."""
        text = text.strip()
        if not text:
            return "The source cannot be empty; it is unchanged."
        if self.settings.fx is None and text == self.template_source:
            return ""    # leaving the field as the template shows it changes nothing
        created = self.settings.fx is None
        fx = self._own()
        if fx.source != text or created:    # a table made now is saved, even when it already holds this source
            fx.source = text
            self.on_change()
        return ""

    def set_price_date(self, text: str) -> str:
        """Give the price date of the rates, yyyy-mm-dd, or none."""
        text = text.strip()
        if text and not cfg.is_iso_date(text):
            return f"The price date {text!r} is not a date yyyy-mm-dd; it is unchanged."
        if self.settings.fx is None and text == self.template_date:
            return ""
        created = self.settings.fx is None
        fx = self._own()
        if fx.price_date != text or created:
            fx.price_date = text
            self.on_change()
        return ""

    def _show(self, error: str) -> None:
        self.error.setText(error)
        self.refresh(keep_error=True)

    def _add_clicked(self) -> None:
        error = self.add_currency(self.new_code.text(), self.new_description.text(), self.new_rate.text())
        if not error:
            for field in (self.new_code, self.new_description, self.new_rate):
                field.clear()
        self._show(error)

    def _remove_clicked(self) -> None:
        cell = self.table.item(self.table.currentRow(), 0) if self.table.currentRow() >= 0 else None
        if cell is None:
            self._show("Select the currency to remove.")
            return
        self._show(self.remove_currency(str(cell.data(Qt.ItemDataRole.UserRole))))

    def _rate_changed(self, item: QTableWidgetItem) -> None:
        if self._filling or item.column() != 2:
            return
        cell = self.table.item(item.row(), 0)
        if cell is None:
            return
        self._show(self.set_rate(str(cell.data(Qt.ItemDataRole.UserRole)), item.text()))

    def reset(self) -> None:
        self.settings.fx = None
        self.on_change()
        self.refresh()

    def refresh(self, keep_error: bool = False) -> None:
        currency = self.settings.run.reporting_ccy
        rates = self.rates()
        fx = self.settings.fx
        self.subtitle.setText(f"Units of each currency per 1 {currency}, quoted as the market does: the rate of the "
                              f"pair {currency}/XYZ is the number of XYZ for 1 {currency}. The reporting currency is 1.")
        if fx is None:
            self.state.setText(f"The template's rates ({self.template_source} of {self.template_date}) are shown; "
                               "the engine workbook keeps its own FX table until you change a rate here.")
        else:
            named = fx.source + (f" of {fx.price_date}" if fx.price_date else "")
            self.state.setText(f"Your rates ({named}), written to the engine workbook at each run, where they count "
                               f"as Manual rates; the source and price date you give here go with the run's record. "
                               f"They were quoted per 1 {fx.base}; a run in another reporting currency rebases them.")
        self._filling = True
        added = fx.added if fx is not None else {}
        rows = [(code, description) for code, description, _rate in self._rows()]
        self.table.setRowCount(len(rows))
        for row, (code, description) in enumerate(rows):
            pair = _item(f"{currency}/{code}")
            pair.setData(Qt.ItemDataRole.UserRole, code)
            self.table.setItem(row, 0, pair)
            self.table.setItem(row, 1, _item(description))
            rate = rates.get(code)
            self.table.setItem(row, 2, _item("" if rate is None else f"{rate:.10g}", editable=code != currency))
        header = self.table.horizontalHeaderItem(2)
        if header is not None:
            header.setText(f"Units per 1 {currency}")
        _fit(self.table)
        for widget in (self.source, self.price_date):
            widget.blockSignals(True)
        self.source.setCurrentText(fx.source if fx is not None else self.template_source)
        self.price_date.setText(fx.price_date if fx is not None else self.template_date)
        for widget in (self.source, self.price_date):
            widget.blockSignals(False)
        self._filling = False
        extra = f", {len(added)} added" if added else ""
        self.count.setText(f"{len(rows)} currencies{extra}; the engine reads at most {cfg.FX_LIMIT}")
        if not keep_error:
            self.error.setText("")
        self.error.setVisible(bool(self.error.text()))
        self.pasted.setText("")
        self.pasted.setVisible(False)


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
    """Run Settings, Supervisory Parameters, FX Rates and Application as tabs."""

    def __init__(self, settings: cfg.Settings, notes: list[str], save: Callable[[], None]) -> None:
        super().__init__()
        self.settings = settings
        self.save = save
        self.run_page = RunSettingsPage(settings, self._run_changed)
        self.parameters_page = SupervisoryParametersPage(settings, save)
        self.fx_page = FxRatesPage(settings, save)
        self.application_page = ApplicationPage(settings, save, notes, self._reset)
        self.addTab(self.run_page, "Run Settings")
        self.addTab(self.parameters_page, "Supervisory Parameters")
        self.addTab(self.fx_page, "FX Rates")
        self.addTab(self.application_page, "Application")

    def _run_changed(self) -> None:
        # A new reporting currency changes the quotes of the FX Rates page.
        self.fx_page.refresh()
        self.save()

    def _reset(self) -> None:
        defaults = cfg.Settings()
        self.settings.application.__dict__.update(defaults.application.__dict__)
        self.settings.run.__dict__.update(defaults.run.__dict__)
        self.settings.holidays = None
        self.settings.parameters.clear()
        self.settings.factors.clear()
        self.settings.fx = None
        self.run_page.refresh()
        self.parameters_page.refresh()
        self.fx_page.refresh()
        self.application_page.refresh()
        self.save()
