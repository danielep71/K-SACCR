"""The input screens of the window: Counterparties, Netting Sets and Trades (#697).

Each page lists the records of one file of the CSV contract, filters them, and adds, edits or deletes one through a
form the contract describes: its fields, their order, their allowed values and which are required. A record is
checked by ``ksaccr_app.portfolio`` (the contract's own checks) before it is stored; a refused record stays in its
form with each finding's code and message. No page holds a rule of its own and none calculates.
"""
from __future__ import annotations

from pathlib import Path
from typing import Any, Callable, Mapping

from ksaccr_app import portfolio as pf
from PySide6.QtCore import QSortFilterProxyModel, Qt
from PySide6.QtGui import QStandardItem, QStandardItemModel
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QCompleter,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from .widgets import label

# The columns a list shows first: the key and what tells one record from another. The rest follow.
LEAD = {"Counterparties": ("counterparty_id", "counterparty_name", "report_category", "country"),
        "NettingSets": ("netting_set_id", "counterparty_id", "counterparty", "margined", "clearing_role"),
        "Trades": ("trade_id", "netting_set_id", "asset_class", "risk_factor", "direction", "notional_amount",
                   "notional_currency", "market_value_amount", "maturity_date")}
# A field that names a record of another file offers its keys as the user types.
REFERS = {("Trades", "netting_set_id"): "NettingSets", ("NettingSets", "counterparty_id"): "Counterparties"}
FREE_TEXT = ("text",)


def ordered_columns(kind: str, contract: Mapping[str, Any]) -> list[dict[str, Any]]:
    columns = pf.columns(kind, contract)
    lead = [c for name in LEAD[kind] for c in columns if c["name"] == name]
    return lead + [c for c in columns if c not in lead]


def problems_text(problems: list[pf.Problem], contract: Mapping[str, Any]) -> str:
    return "\n".join(("Warning: " if p.severity == pf.WARNING else "") + p.text(contract) for p in problems)


class RecordDialog(QDialog):
    """The form of one record: a field per column of the contract, required ones marked, Save checks first."""

    def __init__(self, parent: QWidget | None, book: pf.Portfolio, kind: str, index: int | None) -> None:
        super().__init__(parent)
        self.book, self.kind, self.index = book, kind, index
        self.contract = book.contract
        self.problems: list[pf.Problem] = []
        row = book.rows[kind][index] if index is not None else book.blank_record(kind)
        key = book.key_of(kind, row)
        self.setWindowTitle(f"{pf.TITLES[kind]}: {key}" if index is not None else f"New record of {pf.TITLES[kind]}")
        self.fields: dict[str, QLineEdit | QComboBox] = {}
        form = QFormLayout()
        for column in ordered_columns(kind, self.contract):
            widget = self._field(column, row.get(column["name"], ""))
            self.fields[column["name"]] = widget
            caption = column["sheet_header"] + (" *" if column["required"] else "")
            name_label = QLabel(caption)
            name_label.setBuddy(widget)
            name_label.setObjectName("formlabel")
            form.addRow(name_label, widget)
        self.findings = label("", "error", wrap=True)
        self.findings.setVisible(False)
        self.findings.setTextInteractionFlags(Qt.TextSelectableByMouse)
        body = QWidget()
        body.setLayout(form)
        area = QScrollArea()
        area.setWidgetResizable(True)
        area.setWidget(body)
        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._save_clicked)
        buttons.rejected.connect(self.reject)
        outer = QVBoxLayout(self)
        outer.addWidget(label("Fields marked * are required. A blank field takes the value its hint names.",
                              "note", wrap=True))
        outer.addWidget(self.findings)
        outer.addWidget(area, 1)
        outer.addWidget(buttons)
        self.resize(640, 680)

    def _field(self, column: Mapping[str, Any], value: str) -> QLineEdit | QComboBox:
        hint = str(column.get("description", ""))
        blank = column.get("blank")
        allowed = column.get("allowed") or (self.contract["types"]["flag"]["allowed"]
                                            if column["type"] == "flag" else None)
        widget: QLineEdit | QComboBox
        if allowed:
            widget = QComboBox()
            widget.addItem(f"(blank: {blank})" if blank else "(blank)", "")
            for item in allowed:
                widget.addItem(str(item), str(item))
            found = widget.findData(value)
            if found < 0 and value:
                widget.addItem(value, value)    # a value the contract does not allow is shown, then refused
                found = widget.count() - 1
            widget.setCurrentIndex(max(found, 0))
        else:
            widget = QLineEdit(value)
            placeholder = f"blank: {blank}" if blank else (f"e.g. {column['example']}" if column.get("example") else "")
            widget.setPlaceholderText(placeholder)
            refers = REFERS.get((self.kind, column["name"]))
            if refers:
                keys = [self.book.key_of(refers, r) for r in self.book.rows[refers]]
                completer = QCompleter(keys, widget)
                completer.setCaseSensitivity(Qt.CaseInsensitive)
                widget.setCompleter(completer)
        widget.setAccessibleName(str(column["sheet_header"]))
        widget.setToolTip(f"{column['sheet_header']} ({column['name']}, {column['type']}). {hint}".strip())
        return widget

    def value(self, name: str) -> str:
        widget = self.fields[name]
        if isinstance(widget, QComboBox):
            return str(widget.currentData() or "")
        return widget.text()

    def set_value(self, name: str, text: str) -> None:
        widget = self.fields[name]
        if isinstance(widget, QComboBox):
            found = widget.findData(text)
            if found < 0:
                widget.addItem(text, text)
                found = widget.count() - 1
            widget.setCurrentIndex(found)
        else:
            widget.setText(text)

    def record(self) -> dict[str, str]:
        """The form's record. Spaces around a field are dropped, except in free text, where they are kept."""
        result: dict[str, str] = {}
        for column in pf.columns(self.kind, self.contract):
            text = self.value(column["name"])
            result[column["name"]] = text if column["type"] in FREE_TEXT else text.strip()
        return result

    def save(self) -> bool:
        """Store the record if the contract accepts it; otherwise show why, mark the fields, and stay open."""
        self.problems = self.book.put(self.kind, self.record(), self.index)
        errors = [p for p in self.problems if p.severity == pf.ERROR]
        for name, widget in self.fields.items():
            widget.setProperty("invalid", any(p.column == name for p in errors))
            widget.style().unpolish(widget)
            widget.style().polish(widget)
        if errors:
            self.findings.setText("Not saved. " + problems_text(errors, self.contract))
            self.findings.setVisible(True)
            first = next((self.fields[p.column] for p in errors if p.column in self.fields), None)
            if first is not None:
                first.setFocus()
            return False
        return True

    def _save_clicked(self) -> None:
        if self.save():
            self.accept()


class InputPage(QWidget):
    """The records of one input file: a filtered list, and New, Edit, Delete through the contract's checks."""

    def __init__(self, kind: str, book: Callable[[], pf.Portfolio | None], on_change: Callable[[], bool],
                 actions: Mapping[str, Callable[[], None]], state: Callable[[], tuple[str, bool]]) -> None:
        super().__init__()
        self.kind = kind
        self.book = book
        self.on_change = on_change
        self.state = state
        self.model = QStandardItemModel(0, 0)
        self.proxy = QSortFilterProxyModel()
        self.proxy.setSourceModel(self.model)
        self.proxy.setFilterCaseSensitivity(Qt.CaseInsensitive)
        self.proxy.setFilterKeyColumn(-1)
        self.filter = QLineEdit()
        self.filter.setPlaceholderText("Filter: any text of a record")
        self.filter.setAccessibleName(f"Filter the {pf.TITLES[kind].lower()}")
        self.filter.textChanged.connect(self._filter_changed)
        self.table = QTableView()
        self.table.setModel(self.proxy)
        self.table.setSortingEnabled(True)
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.verticalHeader().setVisible(False)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.table.setAccessibleName(f"{pf.TITLES[kind]} of the portfolio")
        self.table.doubleClicked.connect(lambda _index: self.edit_selected())
        self.table.activated.connect(lambda _index: self.edit_selected())
        self.new_button = QPushButton("New")
        self.new_button.setObjectName("primary")
        self.new_button.setAccessibleName(f"Add a record to {pf.TITLES[kind]}")
        self.new_button.clicked.connect(self.new_record)
        self.edit_button = QPushButton("Edit")
        self.edit_button.setAccessibleName("Edit the selected record (Enter)")
        self.edit_button.clicked.connect(self.edit_selected)
        self.delete_button = QPushButton("Delete")
        self.delete_button.setAccessibleName("Delete the selected record")
        self.delete_button.clicked.connect(lambda: self.delete_selected())
        top = QHBoxLayout()
        top.addWidget(self.filter, 1)
        for button in (self.new_button, self.edit_button, self.delete_button):
            top.addWidget(button)
        bottom = QHBoxLayout()
        for text, action in actions.items():
            button = QPushButton(text)
            button.clicked.connect(action)
            bottom.addWidget(button)
        bottom.addStretch(1)
        self.count = label("", "note")
        bottom.addWidget(self.count)
        self.status = label("", "note", wrap=True)
        self.status.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.banner = label("", "warn", wrap=True)
        self.banner.setVisible(False)
        column = QVBoxLayout(self)
        column.setContentsMargins(0, 0, 0, 0)
        column.addWidget(self.banner)
        column.addLayout(top)
        column.addWidget(self.table, 1)
        column.addWidget(self.status)
        column.addLayout(bottom)
        self.refresh()

    def refresh(self) -> None:
        """Show the records of the portfolio again, after any change."""
        book = self.book()
        note, enabled = self.state()
        self.banner.setText(note)
        self.banner.setVisible(bool(note))
        for widget in (self.new_button, self.edit_button, self.delete_button):
            widget.setEnabled(enabled and book is not None)
        self.model.clear()
        if book is None:
            self.count.setText("")
            return
        columns = ordered_columns(self.kind, book.contract)
        self.model.setHorizontalHeaderLabels([c["sheet_header"] for c in columns])
        for row in book.rows[self.kind]:
            items = []
            for column in columns:
                item = QStandardItem(row.get(column["name"], ""))
                item.setEditable(False)
                if column["type"] in ("number", "integer"):
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                items.append(item)
            self.model.appendRow(items)
        self.table.resizeColumnsToContents()
        self._count()

    def _filter_changed(self, text: str) -> None:
        self.proxy.setFilterFixedString(text)
        self._count()

    def _count(self) -> None:
        book = self.book()
        total = len(book.rows[self.kind]) if book is not None else 0
        shown = self.proxy.rowCount()
        self.count.setText(pf.counted(total, "record") if shown == total
                           else f"{shown} of {pf.counted(total, 'record')} shown")

    def selected_index(self) -> int | None:
        rows = self.table.selectionModel().selectedRows()
        return self.proxy.mapToSource(rows[0]).row() if rows else None

    def select_key(self, key: str) -> None:
        book = self.book()
        index = book.find(self.kind, key) if book is not None else None
        if index is None:
            return
        source = self.model.index(index, 0)
        self.table.selectRow(self.proxy.mapFromSource(source).row())

    def dialog(self, index: int | None) -> RecordDialog | None:
        book = self.book()
        if book is None or not self.new_button.isEnabled():
            return None
        return RecordDialog(self, book, self.kind, index)

    def _stored(self, dialog: RecordDialog) -> None:
        warnings = [p for p in dialog.problems if p.severity == pf.WARNING]
        key = dialog.book.key_of(self.kind, dialog.record())
        if not self.on_change():
            return    # the window told why the change was not saved, and undid it
        self.select_key(key)
        self.status.setText(f"Saved {key}." + ("\n" + problems_text(warnings, dialog.contract) if warnings else ""))

    def new_record(self) -> None:
        dialog = self.dialog(None)
        if dialog is not None and dialog.exec() == QDialog.Accepted:
            self._stored(dialog)

    def edit_selected(self) -> None:
        index = self.selected_index()
        if index is None:
            self.status.setText("Select a record first.")
            return
        dialog = self.dialog(index)
        if dialog is not None and dialog.exec() == QDialog.Accepted:
            self._stored(dialog)

    def delete_selected(self, confirm: bool = True) -> bool:
        book = self.book()
        index = self.selected_index()
        if book is None or index is None or not self.delete_button.isEnabled():
            self.status.setText("Select a record first.")
            return False
        key = book.key_of(self.kind, book.rows[self.kind][index])
        if confirm and QMessageBox.question(self, "Delete", f"Delete {key} from {pf.TITLES[self.kind]}?") \
                != QMessageBox.StandardButton.Yes:
            return False
        why = book.delete(self.kind, index)
        if why:
            self.status.setText(why)
            return False
        if not self.on_change():
            return False
        self.status.setText(f"Deleted {key}.")
        return True


def choose_folder(parent: QWidget, title: str, start: str) -> Path | None:
    path = QFileDialog.getExistingDirectory(parent, title, start)
    return Path(path) if path else None
