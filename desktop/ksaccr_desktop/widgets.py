"""Small widgets the pages share: labels, cards, amounts and the tables of the engine's rows (#695, #698).

Every figure is the engine's own; the amount units change only how a figure is written, never the value.
"""
from __future__ import annotations

from typing import Any, Mapping, Sequence

from ksaccr_app.dashboard import Dashboard, Figures
from PySide6.QtCore import Qt
from PySide6.QtGui import QStandardItem, QStandardItemModel
from PySide6.QtWidgets import (
    QAbstractItemView,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QTableView,
    QVBoxLayout,
    QWidget,
)

UNIT_DIVISORS = {"Units": 1.0, "Thousands": 1_000.0, "Millions": 1_000_000.0}


def amount(value: float | None, units: str = "Units") -> str:
    """A figure for display in the chosen units; the engine's value and the exports stay unscaled."""
    return "n/a" if value is None else f"{value / UNIT_DIVISORS.get(units, 1.0):,.2f}"


def card(*widgets: QWidget) -> QFrame:
    frame = QFrame()
    frame.setObjectName("card")
    layout = QVBoxLayout(frame)
    layout.setContentsMargins(16, 14, 16, 14)
    for widget in widgets:
        layout.addWidget(widget)
    return frame


def label(text: str, name: str = "", wrap: bool = False) -> QLabel:
    widget = QLabel(text)
    if name:
        widget.setObjectName(name)
    widget.setWordWrap(wrap)
    return widget


def figures_cards(title: str, figures: Figures, units: str = "Units") -> QFrame:
    row = QWidget()
    layout = QHBoxLayout(row)
    layout.setContentsMargins(0, 0, 0, 0)
    for name, value in (("RC", figures.rc), ("PFE", figures.pfe), ("EAD", figures.ead)):
        column = QVBoxLayout()
        column.addWidget(label(name, "kpilabel"))
        column.addWidget(label(amount(value, units), "kpi"))
        layout.addLayout(column)
    return card(label(title, "formlabel"), row)


def netting_set_table(board: Dashboard, units: str = "Units") -> QTableView:
    suffix = "" if units == "Units" else f" ({units.lower()})"
    headers = ["Netting set", "Counterparty", "Regime", "Status", "RC" + suffix, "PFE" + suffix, "EAD" + suffix]
    model = QStandardItemModel(0, len(headers))
    model.setHorizontalHeaderLabels(headers)
    for line in board.top(len(board.netting_sets)):
        values = [line.netting_set_id, line.counterparty, line.regime, line.status,
                  amount(line.figures.rc, units), amount(line.figures.pfe, units),
                  amount(line.figures.ead, units)]
        items = [QStandardItem(text) for text in values]
        for item in items[4:]:
            item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
        for item in items:
            item.setEditable(False)
        model.appendRow(items)
    view = QTableView()
    view.setModel(model)
    view.setAlternatingRowColors(True)
    view.setSelectionBehavior(QAbstractItemView.SelectRows)
    view.verticalHeader().setVisible(False)
    view.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
    view.setSelectionMode(QAbstractItemView.SingleSelection)
    view.setAccessibleName("Netting sets of the last run")
    return view


def addon_table(board: Dashboard, units: str = "Units") -> QTableView:
    """The add-on of each asset class summed over the netting sets of one regime, CRR first; regimes never added."""
    suffix = "" if units == "Units" else f" ({units.lower()})"
    rows = [{"Regime": row["Regime"], "Asset class": row["Asset class"],
             "Add-on (sum)" + suffix: amount(row["Add-on (sum)"], units)} for row in board.addon_rows()]
    view = rows_table(rows, "Add-on by asset class and regime", ("Regime", "Asset class", "Add-on (sum)" + suffix))
    model = view.model()
    for index in range(model.rowCount()):
        model.item(index, 2).setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
    return view


def cell_text(value: Any) -> str:
    """A value of an engine table as text, without rounding: the figure is the engine's, digit for digit."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)):
        return f"{value:,}"
    return str(value)


def rows_table(rows: Sequence[Mapping[str, Any]], accessible: str, columns: Sequence[str] | None = None) -> QTableView:
    """A read-only table of an engine table's rows, with the columns the engine supplied, in its order."""
    names = list(columns) if columns is not None else []
    if columns is None:
        for row in rows:
            for key in row:
                if key not in names:
                    names.append(key)
    model = QStandardItemModel(0, len(names))
    model.setHorizontalHeaderLabels(names)
    for row in rows:
        items = []
        for name in names:
            value = row.get(name)
            item = QStandardItem(cell_text(value))
            item.setEditable(False)
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            items.append(item)
        model.appendRow(items)
    view = QTableView()
    view.setModel(model)
    view.setAlternatingRowColors(True)
    view.setSelectionBehavior(QAbstractItemView.SelectRows)
    view.setSelectionMode(QAbstractItemView.SingleSelection)
    view.verticalHeader().setVisible(False)
    view.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
    view.horizontalHeader().setStretchLastSection(True)
    view.setAccessibleName(accessible)
    return view


def pairs_table(pairs: Sequence[tuple[str, Any]], accessible: str) -> QTableView:
    """Names and values, one per line: the record of a run."""
    view = rows_table([{"Item": name, "Value": cell_text(value)} for name, value in pairs], accessible,
                      ("Item", "Value"))
    view.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
    return view
