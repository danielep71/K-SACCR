"""The History page (#1014): the recorded runs, as the workbook's RunHistory and ResultsHistory hold them.

It lists the recorded runs of the portfolio file, the netting sets recorded with the one selected, and offers to
record the run shown and to write or read the two files of the CSV contract (version 7) for the workbook. The
records come from the engine workbook (``ksaccr_app.history``); nothing here calculates.
"""
from __future__ import annotations

from typing import Any, Callable, Mapping

from ksaccr_app import history as hs
from PySide6.QtWidgets import QHBoxLayout, QPushButton, QTableView, QVBoxLayout, QWidget

from .widgets import label, rows_table

RUN_COLUMNS = ("reference_date", "regime", "ead", "rc", "pfe", "netting_sets", "trade_legs", "input_fingerprint",
               "recorded_at")


class HistoryPage(QWidget):
    """The recorded runs and their detail, and the actions on them; the window does the work."""

    def __init__(self, actions: Mapping[str, Callable[[], Any]]) -> None:
        super().__init__()
        self.history: dict[str, hs.Rows] = {kind: [] for kind in hs.KINDS}
        self.runs: QTableView | None = None
        self.detail: QTableView | None = None
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        bar = QHBoxLayout()
        self.buttons: dict[str, QPushButton] = {}
        for name, action in actions.items():
            button = QPushButton(name)
            button.setAccessibleName(name)
            button.clicked.connect(lambda _=False, act=action: act())
            bar.addWidget(button)
            self.buttons[name] = button
        bar.addStretch(1)
        layout.addLayout(bar)
        self.state = label("", "note", wrap=True)
        layout.addWidget(self.state)
        self.body = QVBoxLayout()
        layout.addLayout(self.body, 1)

    def show_history(self, history: Mapping[str, hs.Rows], state: str, can_record: bool) -> None:
        """The recorded runs, the latest first, with what the page can do now said in words."""
        self.history = {kind: list(history.get(kind, [])) for kind in hs.KINDS}
        self.state.setText(state)
        if "Record the run shown" in self.buttons:
            self.buttons["Record the run shown"].setEnabled(can_record)
        while self.body.count():
            item = self.body.takeAt(0)
            if item is not None and item.widget() is not None:
                item.widget().deleteLater()
        runs = list(reversed(self.history["RunHistory"]))
        if not runs:
            self.runs = self.detail = None
            self.body.addWidget(label("No run is recorded yet: run (F5), then record the run shown, or import the "
                                      "files of a workbook.", "note", wrap=True))
            return
        self.body.addWidget(label("Recorded runs", "formlabel"))
        self.runs = rows_table(runs, "Recorded runs", RUN_COLUMNS)
        self.body.addWidget(self.runs, 1)
        self.body.addWidget(label("Netting sets recorded with the selected run", "formlabel"))
        self.detail = rows_table([], "Netting sets of the recorded run")
        self.body.addWidget(self.detail, 1)
        self.runs.selectionModel().currentRowChanged.connect(lambda current, _: self.select(current.row()))
        self.runs.selectRow(0)
        self.select(0)

    def select(self, row: int) -> None:
        """Show the netting sets recorded with a run of the list."""
        runs = list(reversed(self.history["RunHistory"]))
        if self.runs is None or not 0 <= row < len(runs):
            return
        chosen = runs[row]
        rows = hs.detail_of(self.history, chosen["reference_date"], chosen["regime"])
        table = rows_table(rows, "Netting sets of the recorded run")
        if self.detail is not None:
            index = self.body.indexOf(self.detail)
            self.body.removeWidget(self.detail)
            self.detail.deleteLater()
            self.body.insertWidget(index, table, 1)
        self.detail = table
