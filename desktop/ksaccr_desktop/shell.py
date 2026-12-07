"""The window of the desktop application: sidebar, pages, run and dashboard on the demonstration engine (#695).

Qt widgets only; every figure shown is the engine's own, read through ``ksaccr_app.dashboard``. No screen
imports Excel: the engine is handed to ``MainWindow`` by whoever starts the application.
"""
from __future__ import annotations

from pathlib import Path
from typing import Any

from ksaccr_app import app_settings as cfg
from ksaccr_app.dashboard import Dashboard, Figures, build_dashboard
from ksaccr_app.engines import EngineFactory, build_excel_engine, build_request
from ksaccr_app.run_service import (
    STATE_CANCELLED,
    STATE_DONE,
    RunEvent,
    RunHandle,
    RunRecord,
    RunService,
)
from ksaccr_engine.contract import Engine, RunRequest, RunResult
from PySide6.QtCore import QObject, Qt, Signal
from PySide6.QtGui import QKeySequence, QShortcut, QStandardItem, QStandardItemModel
from PySide6.QtWidgets import (
    QAbstractItemView,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QProgressBar,
    QPushButton,
    QStackedWidget,
    QStatusBar,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from .settings_pages import SettingsPage
from .states import StateView
from .tokens import LIGHT, Tokens

# (section, what it depends on, where it is built when not yet). A planned page is shown as planned.
SECTIONS = (
    ("Dashboard", "Reads the engine's result", None),
    ("Counterparties", "Planned", "#697"),
    ("Trades", "Planned", "#697"),
    ("Netting Sets", "Planned", "#697"),
    ("Calculation", "Needs the engine", None),
    ("Results", "Planned", "#698"),
    ("Reports", "Planned", "#698"),
    ("Settings", "Independent", None),
)
WIDE_PX, NARROW_PX, COMPACT_BELOW = 220, 160, 900


UNIT_DIVISORS = {"Units": 1.0, "Thousands": 1_000.0, "Millions": 1_000_000.0}


def amount(value: float | None, units: str = "Units") -> str:
    """A figure for display in the chosen units; the engine's value and the exports stay unscaled."""
    return "n/a" if value is None else f"{value / UNIT_DIVISORS.get(units, 1.0):,.2f}"


class RunRelay(QObject):
    """Brings the run service's events from its worker thread to the window's thread."""

    event = Signal(object)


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
    view.setAccessibleName("Netting sets of the last run")
    return view


class MainWindow(QMainWindow):
    """Sidebar, pages and status bar. ``demo`` says whether the figures are invented (they are, in demo mode)."""

    def __init__(self, engine: Engine | None, *, demo: bool, tokens: Tokens = LIGHT,
                 settings: cfg.Settings | None = None, settings_file: Path | None = None,
                 notes: list[str] | None = None, engine_factory: EngineFactory = build_excel_engine) -> None:
        super().__init__()
        self.engine = engine
        self.demo = demo
        self.tokens = tokens
        self.settings = settings or cfg.Settings()
        self.settings_file = settings_file
        self.notes = list(notes or [])
        self.engine_factory = engine_factory
        self.service = RunService(engine) if engine is not None else None
        self.handle: RunHandle | None = None
        self.board: Dashboard | None = None
        self.relay = RunRelay()
        self.relay.event.connect(self._on_event)
        self.setWindowTitle("K-SACCR Desktop" + (" - demo mode" if demo else ""))
        self.resize(1280, 800)
        self.setMinimumSize(640, 480)
        self.sidebar_mode = "wide"
        self.sidebar_hidden = False

        root = QWidget()
        outer = QHBoxLayout(root)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)
        self.sidebar = QWidget()
        self.sidebar.setObjectName("sidebar")
        self.sidebar.setAttribute(Qt.WA_StyledBackground, True)    # a plain widget paints no style-sheet background
        column = QVBoxLayout(self.sidebar)
        column.setContentsMargins(0, 0, 0, 0)
        column.setSpacing(0)
        self.brand_sub = label("SA-CCR exposure desktop\n" + ("demo mode, invented figures" if demo else ""),
                               "brandsub")
        column.addWidget(label("K-SACCR", "brand"))
        column.addWidget(self.brand_sub)
        self.nav = QListWidget()
        self.nav.setObjectName("nav")
        self.nav.setFrameShape(QFrame.NoFrame)
        self.nav.setAccessibleName("Sections")
        for name, _, _ in SECTIONS:
            self.nav.addItem(QListWidgetItem(name))
        column.addWidget(self.nav, 1)

        self.stack = QStackedWidget()
        self.views: dict[str, StateView] = {}
        for name, depends, ticket in SECTIONS:
            self.views[name] = StateView()
            self.stack.addWidget(self._page(name, depends, ticket, self.views[name]))
        self.nav.currentRowChanged.connect(self.stack.setCurrentIndex)
        outer.addWidget(self.sidebar)
        outer.addWidget(self.stack, 1)
        self.setCentralWidget(root)
        self.setStatusBar(QStatusBar())
        self._build_calculation()
        self._reset_pages()
        self.nav.setCurrentRow(0)
        self.nav.setFocus()
        for number in range(len(SECTIONS)):
            QShortcut(QKeySequence(f"Ctrl+{number + 1}"), self, activated=lambda n=number: self.show_page(n))
        QShortcut(QKeySequence("Ctrl+B"), self, activated=self.toggle_sidebar)
        QShortcut(QKeySequence("F5"), self, activated=self.start_run)
        self._status("No run yet")
        self._apply_sidebar()

    # -- pages -------------------------------------------------------------------------------------
    def _page(self, name: str, depends: str, ticket: str | None, view: StateView) -> QWidget:
        page = QWidget()
        page.setObjectName("page")
        layout = QVBoxLayout(page)
        layout.setContentsMargins(24, 18, 24, 18)
        top = QHBoxLayout()
        menu = QPushButton("Menu")
        menu.setAccessibleName("Show or hide the sections (Ctrl+B)")
        menu.clicked.connect(self.toggle_sidebar)
        top.addWidget(label(name, "title"))
        badge = label(depends + (f" ({ticket})" if ticket else ""), "planned" if ticket else "badge")
        top.addWidget(badge)
        top.addStretch(1)
        top.addWidget(menu)
        layout.addLayout(top)
        layout.addWidget(view, 1)
        return page

    def _reset_pages(self) -> None:
        for name, _, ticket in SECTIONS:
            view = self.views[name]
            if ticket:
                view.show_empty(f"{name} is planned", f"This screen is not built yet; it comes with {ticket}.")
        run = "Start a run on the Calculation page (F5)."
        if not self.demo:
            run = "Choose the engine workbook in Settings, Application, and the input folder on Calculation. " + run
        self.views["Dashboard"].show_empty("No run yet", run)
        self.views["Calculation"].show_content()
        self.settings_page = SettingsPage(self.settings, self.notes, self.save_settings)
        self.views["Settings"].set_content(self.settings_page)

    def _build_calculation(self) -> None:
        body = QWidget()
        layout = QVBoxLayout(body)
        layout.setContentsMargins(0, 0, 0, 0)
        buttons = QHBoxLayout()
        self.run_button = QPushButton("Run")
        self.run_button.setObjectName("primary")
        self.run_button.setAccessibleName("Start a run (F5)")
        self.run_button.clicked.connect(self.start_run)
        self.cancel_button = QPushButton("Cancel")
        self.cancel_button.setEnabled(False)
        self.cancel_button.clicked.connect(self.cancel_run)
        buttons.addWidget(self.run_button)
        buttons.addWidget(self.cancel_button)
        buttons.addStretch(1)
        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.progress.setValue(0)
        self.run_state = label("No run yet", "note")
        self.steps = QListWidget()
        self.steps.setObjectName("log")
        self.steps.setAccessibleName("Steps of the run")
        self.problem = label("", "error", wrap=True)
        self.problem.setVisible(False)
        if self.demo:
            layout.addWidget(label("Demo mode: the figures are invented and are not an SA-CCR calculation.",
                                   "warn", wrap=True))
        if not self.demo:
            layout.addLayout(self._input_row())
        layout.addLayout(buttons)
        for widget in (self.run_state, self.progress, self.problem):
            layout.addWidget(widget)
        layout.addWidget(self.steps, 1)
        self.views["Calculation"].set_content(body)

    def _input_row(self) -> QHBoxLayout:
        """The folder of the input CSV files, until the input screens (#697) give the portfolio a home."""
        row = QHBoxLayout()
        self.input_folder = QLineEdit(self.settings.application.input_folder)
        self.input_folder.setAccessibleName("Input folder")
        self.input_folder.setPlaceholderText("Folder with netting-sets.csv, trades.csv and counterparties.csv")
        browse = QPushButton("Browse")
        browse.setAccessibleName("Browse for the input folder")
        browse.clicked.connect(self._browse_inputs)
        self.input_folder.editingFinished.connect(self._inputs_changed)
        row.addWidget(label("Input folder", "formlabel"))
        row.addWidget(self.input_folder, 1)
        row.addWidget(browse)
        return row

    def _browse_inputs(self) -> None:
        path = QFileDialog.getExistingDirectory(self, "Choose the input folder", self.input_folder.text())
        if path:
            self.input_folder.setText(str(Path(path)))
            self._inputs_changed()

    def _inputs_changed(self) -> None:
        self.settings.application.input_folder = self.input_folder.text().strip()
        self.save_settings()

    def save_settings(self) -> None:
        """Save the settings at every change; a failure is told, never raised."""
        shown = getattr(self, "_shown", None)
        if shown is not None and shown[2] != self.settings.application.amount_units:
            self.show_result(shown[0], shown[1])    # the figures are shown again in the new units
        folder = getattr(self, "input_folder", None)
        if folder is not None and folder.text() != self.settings.application.input_folder:
            folder.setText(self.settings.application.input_folder)    # after a reset of the settings
        if self.settings_file is None:
            return
        try:
            cfg.save_settings(self.settings_file, self.settings)
        except OSError as error:
            self._status(f"settings could not be saved: {error.strerror or error}")

    # -- navigation ----------------------------------------------------------------------------------
    def show_page(self, index: int) -> None:
        self.nav.setCurrentRow(index)

    def toggle_sidebar(self) -> None:
        self.sidebar_hidden = not self.sidebar_hidden
        self._apply_sidebar()

    def resizeEvent(self, event: Any) -> None:
        super().resizeEvent(event)
        self._apply_sidebar()

    def _apply_sidebar(self) -> None:
        self.sidebar_mode = "narrow" if self.width() < COMPACT_BELOW else "wide"
        self.sidebar.setFixedWidth(NARROW_PX if self.sidebar_mode == "narrow" else WIDE_PX)
        self.brand_sub.setVisible(self.sidebar_mode == "wide")
        self.sidebar.setVisible(not self.sidebar_hidden)

    def _status(self, text: str) -> None:
        engine = self.engine.name if self.engine is not None else "none"
        mode = "Demo mode  |  no workbook opened" if self.demo else "Live"
        self.statusBar().showMessage(f"{mode}  |  engine: {engine}  |  {text}")

    # -- run ---------------------------------------------------------------------------------------
    def start_run(self) -> None:
        if self.handle is not None and self.handle.state == "RUNNING":
            return
        self.steps.clear()
        self.problem.setVisible(False)
        if self.demo:
            request: RunRequest | None = RunRequest(run_id="demo-run", inputs={},
                                                    settings=cfg.request_settings(self.settings.run))
            why = ""
        else:
            request, why = self._prepare_live_run()
        if request is None or self.service is None:
            self.run_state.setText("Cannot start")
            self.problem.setText("Error: " + why)
            self.problem.setVisible(True)
            self._status("cannot start")
            return
        self.progress.setValue(0)
        self.run_button.setEnabled(False)
        self.cancel_button.setEnabled(True)
        self.run_state.setText("Running")
        self._status("running")
        self.handle = self.service.start(request, timeout_s=600.0, on_event=self.relay.event.emit)

    def _prepare_live_run(self) -> tuple[RunRequest | None, str]:
        """The engine and the request of the settings, or the reason in words why there are none."""
        engine, why = self.engine_factory(self.settings)
        if engine is None:
            return None, why
        request, why = build_request(self.settings)
        if request is None:
            return None, why
        self.engine = engine
        self.service = RunService(engine)
        return request, ""

    def cancel_run(self) -> None:
        if self.handle is not None:
            self.cancel_button.setEnabled(False)
            self.run_state.setText("Cancelling")
            self.handle.cancel()

    def _on_event(self, event: RunEvent) -> None:
        if event.progress is not None:
            step = event.progress
            self.progress.setMaximum(step.total)
            self.progress.setValue(step.step)
            self.steps.addItem(f"{step.step}/{step.total}  {step.message}")
        elif event.record is not None:
            self._finished(event.record)

    def _finished(self, record: RunRecord) -> None:
        self.run_button.setEnabled(True)
        self.cancel_button.setEnabled(False)
        handle = self.handle
        if record.state == STATE_DONE and handle is not None and handle.result is not None:
            self.run_state.setText(f"Done in {record.duration_s:.1f} s")
            self.show_result(handle.result, record)
            self._status(f"run {record.run_id} done")
        elif record.state == STATE_CANCELLED:
            self.run_state.setText("Cancelled")
            self._status("run cancelled")
        else:
            self.run_state.setText("Failed")
            self.problem.setText(f"Error: {record.error_code}: {record.error_message}"
                                 + (f"\n{record.error_detail}" if record.error_detail else ""))
            self.problem.setVisible(True)
            self.views["Dashboard"].show_error(record.error_message or record.error_code, record.error_detail)
            self._status("run failed")

    def show_result(self, result: RunResult, record: RunRecord) -> None:
        """Fill the Dashboard from a result."""
        board = build_dashboard(result, record.settings, record.fingerprint)
        self.board = board
        units = self.settings.application.amount_units
        self._shown = (result, record, units)
        body = QWidget()
        layout = QVBoxLayout(body)
        layout.setContentsMargins(0, 0, 0, 0)
        if self.demo:
            layout.addWidget(label("Demo mode: the figures are invented and are not an SA-CCR calculation.",
                                   "warn", wrap=True))
        for total in board.totals:
            title = total.label if units == "Units" else f"{total.label} ({units.lower()})"
            layout.addWidget(figures_cards(title, total.figures, units))
        if board.missing_columns:
            layout.addWidget(label("Missing from the engine's result: " + ", ".join(board.missing_columns),
                                   "warn", wrap=True))
        layout.addWidget(netting_set_table(board, units), 1)
        counts = ", ".join(f"{k} {v}" for k, v in board.diagnostics.counts.items())
        p = board.provenance
        layout.addWidget(label(f"Checks: {counts}.  Engine {p.engine} {p.engine_version} ({p.host}); "
                               f"run {p.run_id}; inputs {p.inputs_fingerprint or 'none'}.", "note", wrap=True))
        self.views["Dashboard"].set_content(body)

    def closeEvent(self, event: Any) -> None:
        if self.handle is not None and self.handle.state == "RUNNING":
            self.handle.cancel()
            self.handle.wait(10)
        super().closeEvent(event)
