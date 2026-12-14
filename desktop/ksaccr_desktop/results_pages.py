"""The Results and Reports pages of the window (#698).

Results shows a run as the engine supplied it: the netting sets, the breakdown of the one selected (hedging sets,
buckets and trades), the checks, and the record of the run (engine and version, settings, the parameter set the run
used, input files and their SHA-256, times). Reports writes the run out as JSON and as an HTML report, and opens a saved run again. Nothing
here calculates: every figure is the engine's own, read through ``ksaccr_app.dashboard``.
"""
from __future__ import annotations

from pathlib import Path
from typing import Any, Callable

from ksaccr_app.dashboard import Dashboard, build_dashboard, trace_netting_set
from ksaccr_app.run_export import export_json, export_report, load_run, request_tables
from ksaccr_app.run_service import STATE_DONE, RunRecord
from ksaccr_engine.contract import RunResult
from PySide6.QtWidgets import (
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QPushButton,
    QTableView,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from .widgets import label, netting_set_table, pairs_table, rows_table

BREAKDOWN = (("hedging_sets", "Hedging sets"), ("buckets", "Buckets"), ("trades", "Trades"))
PARAMETER_COLUMNS = ("Code", "Value", "Description", "Reference")
OpenedRun = Callable[[RunRecord, "RunResult | None", Path], None]


def record_pairs(record: RunRecord) -> list[tuple[str, Any]]:
    """The record of a run as names and values, in the order a reviewer reads them."""
    engine = record.engine
    pairs: list[tuple[str, Any]] = [
        ("Run", record.run_id), ("State", record.state),
        ("Engine", engine.engine if engine else record.engine_name),
        ("Engine version", engine.version if engine else ""), ("Host", engine.host if engine else ""),
        ("Started", record.started.isoformat(timespec="seconds")),
        ("Finished", record.finished.isoformat(timespec="seconds") if record.finished else ""),
        ("Duration (s)", "" if record.duration_s is None else f"{record.duration_s:.1f}"),
        ("Inputs fingerprint", record.fingerprint or "none"), ("Evidence", record.evidence or "none")]
    if record.state != STATE_DONE:
        pairs += [("Error code", record.error_code), ("Error", record.error_message),
                  ("Detail", record.error_detail)]
    pairs += [(f"Setting: {name}", value) for name, value in sorted(record.settings.items())]
    pairs += [(f"Parameter override: {name}", value) for name, value in sorted(record.parameter_overrides.items())]
    pairs += request_tables(record)
    pairs += [(f"Engine result: {name}", value) for name, value in sorted(record.summary.items())]
    return pairs


def inputs_rows(record: RunRecord) -> list[dict[str, Any]]:
    return [{"Kind": item.kind, "File": item.name, "Bytes": item.size, "SHA-256": item.sha256}
            for item in record.inputs]


class ResultsPage(QWidget):
    """The breakdown of one run: netting sets and their drill-down, checks, and the record of the run."""

    def __init__(self) -> None:
        super().__init__()
        self.record: RunRecord | None = None
        self.result: RunResult | None = None
        self.board: Dashboard | None = None
        self.netting_sets: QTableView | None = None
        self.breakdown: dict[str, QTableView] = {}
        self._layout = QVBoxLayout(self)
        self._layout.setContentsMargins(0, 0, 0, 0)
        self.heading = label("", "formlabel", wrap=True)
        self.notes = label("", "warn", wrap=True)
        self.notes.setVisible(False)
        self.tabs = QTabWidget()
        self.tabs.setAccessibleName("Parts of the run")
        self._layout.addWidget(self.heading)
        self._layout.addWidget(self.notes)
        self._layout.addWidget(self.tabs, 1)

    def show_run(self, record: RunRecord, result: RunResult | None, units: str = "Units",
                 notes: tuple[str, ...] = ()) -> None:
        """Show a run; ``result`` is ``None`` for a run that did not finish, whose record still shows."""
        self.record, self.result = record, result
        self.board = None
        self.netting_sets = None
        self.breakdown = {}
        self._clear(self.tabs)
        engine = record.engine
        version = f"{engine.engine} {engine.version}" if engine else record.engine_name
        self.heading.setText(f"Run {record.run_id}: {record.state}, engine {version}, started "
                             f"{record.started.isoformat(timespec='seconds')}")
        self.notes.setText("\n".join(notes))
        self.notes.setVisible(bool(notes))
        if result is not None:
            self.board = build_dashboard(result, record.settings, record.fingerprint)
            tab, table = self._netting_sets_tab(self.board, units)
            self.tabs.addTab(tab, "Netting sets")
            if self.board.netting_sets:
                table.selectRow(0)    # the largest exposure first, so the breakdown is never blank
            self.tabs.addTab(self._checks_tab(self.board), "Checks")
        self.tabs.addTab(self._record_tab(record, self.board), "Run record")

    def _netting_sets_tab(self, board: Dashboard, units: str) -> tuple[QWidget, QTableView]:
        page = QWidget()
        column = QVBoxLayout(page)
        if board.missing_columns:
            column.addWidget(label("Missing from the engine's result: " + ", ".join(board.missing_columns),
                                   "warn", wrap=True))
        self.netting_sets = netting_set_table(board, units)
        self.netting_sets.selectionModel().selectionChanged.connect(lambda *_: self._selection_changed())
        column.addWidget(self.netting_sets, 2)
        self.breakdown_hint = label("Select a netting set to see its hedging sets, buckets and trades, as the "
                                    "engine supplied them.", "note", wrap=True)
        column.addWidget(self.breakdown_hint)
        self.breakdown_tabs = QTabWidget()
        self.breakdown_tabs.setAccessibleName("Breakdown of the selected netting set")
        column.addWidget(self.breakdown_tabs, 3)
        return page, self.netting_sets

    def _selection_changed(self) -> None:
        if self.netting_sets is None or self.board is None:
            return
        rows = self.netting_sets.selectionModel().selectedRows()
        if rows:
            self.select_netting_set(self.board.top(len(self.board.netting_sets))[rows[0].row()].netting_set_id)

    def select_netting_set(self, netting_set_id: str) -> None:
        """Fill the breakdown with the lines of one netting set, in each table of the engine."""
        if self.result is None:
            return
        trace = trace_netting_set(self.result, netting_set_id)
        self._clear(self.breakdown_tabs)
        self.breakdown = {}
        for name, title in BREAKDOWN:
            rows = getattr(trace, name)
            view = rows_table(rows, f"{title} of netting set {netting_set_id}")
            self.breakdown[name] = view
            self.breakdown_tabs.addTab(view, f"{title} ({len(rows)})")
        self.breakdown_hint.setText(f"Netting set {netting_set_id}: its lines in each table of the engine. "
                                    "A table the engine did not supply shows no line.")

    @staticmethod
    def _clear(tabs: QTabWidget) -> None:
        """Remove the pages of a run shown before, and free them: a tab widget's clear() keeps them alive."""
        while tabs.count():
            page = tabs.widget(0)
            tabs.removeTab(0)
            if page is not None:
                page.deleteLater()

    @staticmethod
    def _checks_tab(board: Dashboard) -> QWidget:
        page = QWidget()
        column = QVBoxLayout(page)
        counts = ", ".join(f"{name} {count}" for name, count in board.diagnostics.counts.items())
        column.addWidget(label(f"Checks of the engine: {counts}." if counts else "No checks.", "note", wrap=True))
        if board.diagnostics.lines:
            column.addWidget(rows_table(board.diagnostics.lines, "Checks of the run"), 1)
        else:
            column.addWidget(label("The engine reported no check line.", "note"))
            column.addStretch(1)
        return page

    @staticmethod
    def _record_tab(record: RunRecord, board: Dashboard | None) -> QWidget:
        page = QWidget()
        column = QVBoxLayout(page)
        column.addWidget(pairs_table(record_pairs(record), "Record of the run"), 2)
        if board is not None:
            column.addWidget(label("Parameters the run used, as the engine read them back", "formlabel"))
            if board.parameters:
                parameters = rows_table(board.parameters, "Parameters of the run", PARAMETER_COLUMNS)
                for index in range(len(PARAMETER_COLUMNS) - 1):
                    parameters.horizontalHeader().setSectionResizeMode(index, QHeaderView.ResizeToContents)
                column.addWidget(parameters, 2)
            else:
                column.addWidget(label("The engine did not supply the parameter set of the run.", "note"))
        column.addWidget(label("Input files as the run read them", "formlabel"))
        if record.inputs:
            column.addWidget(rows_table(inputs_rows(record), "Input files of the run"), 1)
        else:
            column.addWidget(label("No input file: the demonstration engine reads none.", "note"))
        return page


class ReportsPage(QWidget):
    """Save the run shown as JSON or as an HTML report, or open a saved run again."""

    def __init__(self, default_folder: Callable[[], Path], on_open: OpenedRun) -> None:
        super().__init__()
        self.default_folder = default_folder
        self.on_open = on_open
        self.record: RunRecord | None = None
        self.result: RunResult | None = None
        column = QVBoxLayout(self)
        column.setContentsMargins(0, 0, 0, 0)
        column.addWidget(label("Write the run out, or open a saved one. The files carry the record of the run "
                               "next to the engine's tables; nothing is recalculated.", "subtitle", wrap=True))
        self.current = label("No run yet: run one on the Calculation page (F5), or open a saved run.", "note",
                             wrap=True)
        column.addWidget(self.current)
        row = QHBoxLayout()
        self.save_json_button = QPushButton("Save run as JSON")
        self.save_json_button.setAccessibleName("Save the run as a machine-readable JSON file")
        self.save_json_button.clicked.connect(self._ask_json)
        self.save_report_button = QPushButton("Save report as HTML")
        self.save_report_button.setAccessibleName("Save the run as a human-readable HTML report")
        self.save_report_button.clicked.connect(self._ask_report)
        self.open_button = QPushButton("Open a saved run")
        self.open_button.setAccessibleName("Open a run saved as JSON")
        self.open_button.clicked.connect(self._ask_open)
        for button in (self.save_json_button, self.save_report_button, self.open_button):
            row.addWidget(button)
        row.addStretch(1)
        column.addLayout(row)
        self.outcome = label("", "note", wrap=True)
        column.addWidget(self.outcome)
        column.addStretch(1)
        self._enable()

    def show_run(self, record: RunRecord, result: RunResult | None, source: str = "") -> None:
        self.record, self.result = record, result
        origin = f" (opened from {source})" if source else ""
        self.current.setText(f"Run {record.run_id}, {record.state}{origin}."
                             + ("" if result is not None else " It has no result tables: the files hold "
                                                                  "its record and why it did not finish."))
        self.outcome.setText("")
        self._enable()

    def _enable(self) -> None:
        for button in (self.save_json_button, self.save_report_button):
            button.setEnabled(self.record is not None)

    def _suggested(self, suffix: str) -> str:
        name = self.record.run_id if self.record is not None else "run"
        return str(self.default_folder() / f"{name}{suffix}")

    def _ask_json(self) -> None:
        path, _ = QFileDialog.getSaveFileName(self, "Save run as JSON", self._suggested(".json"),
                                              "K-SACCR run (*.json)")
        if path:
            self.save_json(Path(path))

    def _ask_report(self) -> None:
        path, _ = QFileDialog.getSaveFileName(self, "Save report as HTML", self._suggested(".html"),
                                              "HTML report (*.html)")
        if path:
            self.save_report(Path(path))

    def _ask_open(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Open a saved run", str(self.default_folder()),
                                              "K-SACCR run (*.json)")
        if path:
            self.open_file(Path(path))

    def _tell(self, text: str, ok: bool) -> None:
        self.outcome.setText(text if ok else "Error: " + text)
        self.outcome.setObjectName("note" if ok else "error")
        self.outcome.style().unpolish(self.outcome)
        self.outcome.style().polish(self.outcome)

    def save_json(self, path: Path) -> bool:
        if self.record is None:
            return False
        try:
            export_json(self.record, self.result, path)
        except OSError as error:
            self._tell(f"the JSON file could not be written ({error.strerror or error}): {path}", False)
            return False
        self._tell(f"Saved the run as JSON: {path}", True)
        return True

    def save_report(self, path: Path) -> bool:
        if self.record is None:
            return False
        try:
            export_report(self.record, self.result, path)
        except OSError as error:
            self._tell(f"the report could not be written ({error.strerror or error}): {path}", False)
            return False
        self._tell(f"Saved the report: {path}", True)
        return True

    def open_file(self, path: Path) -> bool:
        try:
            record, result = load_run(path)
        except (OSError, ValueError) as error:
            reason = error.strerror if isinstance(error, OSError) and error.strerror else str(error)
            self._tell(f"the run could not be opened ({reason}): {path}", False)
            return False
        self.on_open(record, result, path)
        self._tell(f"Opened the run {record.run_id} from {path}", True)
        return True
