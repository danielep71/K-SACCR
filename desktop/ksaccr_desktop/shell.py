"""The window of the desktop application: sidebar, pages, run and dashboard on the demonstration engine (#695).

Qt widgets only; every figure shown is the engine's own, read through ``ksaccr_app.dashboard``. No screen
imports Excel: the engine is handed to ``MainWindow`` by whoever starts the application.
"""
from __future__ import annotations

import dataclasses
import sqlite3
from pathlib import Path
from typing import Any

from ksaccr_app import app_settings as cfg
from ksaccr_app import history as hs
from ksaccr_app import portfolio as pf
from ksaccr_app import portfolio_store as ps
from ksaccr_app import views_display as vd
from ksaccr_app.dashboard import Dashboard, build_dashboard
from ksaccr_app.engines import (
    EngineFactory,
    build_excel_engine,
    build_request,
    data_dir,
    portfolio_dir,
    portfolio_path,
    run_inputs_dir,
)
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
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QStackedWidget,
    QStatusBar,
    QVBoxLayout,
    QWidget,
)

from .demo import DEMO_NAME
from .history_page import HistoryPage
from .input_pages import InputPage, choose_folder, problems_text
from .results_pages import ReportsPage, ResultsPage
from .settings_pages import SettingsPage
from .states import StateView
from .theme import apply_theme
from .tokens import LIGHT, THEMES, Tokens
from .widgets import addon_table, figures_cards, label, netting_set_table, rows_table
from .workbook_pages import PartsPage, ReportViewsPage

# (section, what it depends on, where it is built when not yet). A planned page is shown as planned.
SECTIONS = (
    ("Dashboard", "Reads the engine's result", None),
    ("Counterparties", "Edits the portfolio", None),
    ("Trades", "Edits the portfolio", None),
    ("Netting Sets", "Edits the portfolio", None),
    ("Calculation", "Needs the engine", None),
    ("Results", "Reads the engine's result", None),
    ("Report views", "Reads the engine workbook", None),
    ("History", "Keeps the recorded runs", None),
    ("Limits", "Reads the engine workbook", None),
    ("Reconciliation", "Reads the engine workbook", None),
    ("COREP", "Reads the engine workbook", None),
    ("Basel vs CRR", "Reads the engine workbook", None),
    ("Reports", "Writes the run out", None),
    ("Settings", "Independent", None),
)
# The pages of the parts of the engine workbook (#1014), filled from a run's result like Results.
WORKBOOK_PAGES = ("Report views", "Limits", "Reconciliation", "COREP", "Basel vs CRR")
SHORTCUT_PAGES = 9          # Ctrl+1 to Ctrl+9 reach the first nine sections
# The input pages and the file of the contract each edits.
INPUT_PAGES = {"Counterparties": "Counterparties", "Netting Sets": "NettingSets", "Trades": "Trades"}
# The synthetic portfolio of demo mode, never written: the engine's own live-check fixtures (#696).
DEMO_PORTFOLIO = Path(__file__).resolve().parents[1] / "ksaccr_engine" / "live_fixtures"
WIDE_PX, NARROW_PX, COMPACT_BELOW = 220, 160, 900


class RunRelay(QObject):
    """Brings the run service's events from its worker thread to the window's thread."""

    event = Signal(object)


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
        self.run_portfolio: Path | None = None    # the portfolio file the running live run was started on
        self.board: Dashboard | None = None
        self.portfolio: pf.Portfolio | None = None
        self.portfolio_problems: list[pf.Problem] = []
        self.portfolio_file: Path | None = None      # the portfolio file read and written, None in demo mode
        self.store: ps.PortfolioStore | None = None  # the open portfolio file
        self.portfolio_note = ""                     # what opening the file did: a migration, a CSV folder read
        self.unkept: dict[str, str] = {}             # runs the portfolio file refused to keep, and why
        self.input_pages: dict[str, InputPage] = {}
        self.history: dict[str, hs.Rows] = {kind: [] for kind in hs.KINDS}   # the recorded runs (#1014)
        self.history_note = ""                       # why the recorded runs of the file could not be read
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
        for number in range(min(len(SECTIONS), SHORTCUT_PAGES)):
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
            run = "Choose the engine workbook in Settings, Application, and enter the portfolio. " + run
        self.views["Dashboard"].show_empty("No run yet", run)
        self.views["Results"].show_empty("No run yet", "The breakdown of a run shows here after a run (F5), or "
                                         "open a saved run on the Reports page.")
        self.results_page = ResultsPage()
        for name in WORKBOOK_PAGES:
            self.views[name].show_empty("No run yet", "What the engine workbook wrote shows here after a run (F5), "
                                        "or open a saved run on the Reports page.")
        exports = lambda: data_dir(self.settings) / "exports"  # noqa: E731
        self.workbook_pages: dict[str, Any] = {
            "Report views": ReportViewsPage(),
            "Limits": PartsPage((("Limits", vd.LIMIT_KEYS),), "Limits"),
            "Reconciliation": PartsPage(vd.RECONCILIATION_TABS, "Reconciliation"),
            "COREP": PartsPage(vd.COREP_TABS, "COREP C 34 templates", exportable=True, folder=exports),
            "Basel vs CRR": PartsPage((("Basel and EU CRR", vd.BASEL_KEYS),), "Basel vs CRR"),
        }
        self.reports_page = ReportsPage(lambda: data_dir(self.settings) / "exports", self.show_opened)
        self.views["Reports"].set_content(self.reports_page)
        self.views["Calculation"].show_content()
        self.load_portfolio()
        actions = {"Import a folder": self._ask_import, "Export to a folder": self._ask_export,
                   "Check the portfolio": self.check_portfolio}
        for name, kind in INPUT_PAGES.items():
            self.input_pages[kind] = InputPage(kind, lambda: self.portfolio, self.portfolio_changed, actions,
                                               self._portfolio_state)
            self.views[name].set_content(self.input_pages[kind])
        self.history_page = HistoryPage({"Record the run shown": self.record_shown_run,
                                         "Export to a folder": self._ask_export_history,
                                         "Import from a folder": self._ask_import_history})
        self.views["History"].set_content(self.history_page)
        self._refresh_history()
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
        """The portfolio's SQLite file, which the input pages edit and a run reads (#865)."""
        row = QHBoxLayout()
        self.input_file = QLineEdit(self.settings.application.portfolio_file)
        self.input_file.setAccessibleName("Portfolio file")
        self.input_file.setPlaceholderText(f"default: {data_dir(self.settings) / 'portfolio.sqlite'}")
        browse = QPushButton("Browse")
        browse.setAccessibleName("Choose or create the portfolio file")
        browse.clicked.connect(self._browse_portfolio)
        backup = QPushButton("Back up")
        backup.setAccessibleName("Save a copy of the portfolio file")
        backup.clicked.connect(self._ask_backup)
        self.input_file.editingFinished.connect(self._portfolio_file_changed)
        row.addWidget(label("Portfolio file", "formlabel"))
        row.addWidget(self.input_file, 1)
        row.addWidget(browse)
        row.addWidget(backup)
        return row

    def _browse_portfolio(self) -> None:
        path, _ = QFileDialog.getSaveFileName(self, "Choose or create the portfolio file",
                                              self.input_file.text() or str(portfolio_path(self.settings)),
                                              "K-SACCR portfolio (*.sqlite);;All files (*)",
                                              options=QFileDialog.Option.DontConfirmOverwrite)
        if path:
            self.input_file.setText(str(Path(path)))
            self._portfolio_file_changed()

    def _portfolio_file_changed(self) -> None:
        if self.input_file.text().strip() == self.settings.application.portfolio_file:
            return
        self.settings.application.portfolio_file = self.input_file.text().strip()
        self.save_settings()

    def _ask_backup(self) -> None:
        if self.store is None:
            return
        stem = self.store.path.stem
        path, _ = QFileDialog.getSaveFileName(self, "Save a copy of the portfolio file",
                                              str(self.store.path.with_name(f"{stem}-copy.sqlite")),
                                              "K-SACCR portfolio (*.sqlite)")
        if path:
            self.backup_portfolio(Path(path))

    def backup_portfolio(self, target: Path) -> bool:
        """A consistent copy of the open portfolio file, runs included; the outcome on the input pages."""
        if self.store is None:
            return False
        if target.resolve() == self.store.path.resolve():
            text, ok = "Error: the copy cannot replace the portfolio file itself.", False
        else:
            try:
                self.store.backup(target)
            except (OSError, sqlite3.Error) as error:
                text, ok = f"Error: the portfolio file could not be copied ({error}): {target}", False
            else:
                text, ok = f"Copied the portfolio file to {target}.", True
        for page in self.input_pages.values():
            page.status.setText(text)
        self._status(text)
        return ok

    # -- portfolio -----------------------------------------------------------------------------------
    def _close_store(self) -> None:
        if self.store is not None:
            self.store.close()
            self.store = None

    def load_portfolio(self) -> None:
        """Read the portfolio: the demo's synthetic one in demo mode, else the portfolio file (#865).

        The file is created when it does not exist. A new file first receives the portfolio of the CSV folder
        that held it before #865, when that folder has one; the folder is read once and left as it was. A file
        of an earlier schema version is copied aside and migrated; a file the application cannot use keeps the
        input pages closed and says why. The portfolio opens even while an economic trade lacks a leg, so that
        its entry can be finished here. The file read is the one every later save writes to, until the
        portfolio is read again.
        """
        self._close_store()
        self.portfolio_note = ""
        self.history = {kind: [] for kind in hs.KINDS}
        self.history_note = ""
        if self.demo:
            self.portfolio_file = None
            self.portfolio, self.portfolio_problems = pf.Portfolio.from_folder(DEMO_PORTFOLIO, strict=False)
            return
        path = portfolio_path(self.settings)
        self.portfolio_file = path
        fresh = not path.exists()
        try:
            self.store = ps.PortfolioStore.open(path)
        except ps.StoreError as error:
            self.portfolio = None
            self.portfolio_problems = [pf.Problem(error.code, "Portfolio", 0, "", "", error.message)]
            return
        if self.store.backup_path is not None:
            self.portfolio_note = (f"The portfolio file was brought to the current version; the earlier file is "
                                   f"kept as {self.store.backup_path}.")
        legacy = portfolio_dir(self.settings)
        if fresh and any((legacy / name).is_file() for name in pf.FILE_NAMES.values()):
            self.portfolio_note = self._read_legacy_folder(legacy, self.store)
        self.portfolio, self.portfolio_problems = pf.Portfolio.from_store(self.store)
        self._load_history()

    def _read_legacy_folder(self, folder: Path, store: ps.PortfolioStore) -> str:
        """Read the CSV folder of an earlier version into a new portfolio file; what happened, in words."""
        book, problems = pf.Portfolio.from_folder(folder, strict=False)
        why = ""
        if book is None:
            why = "\n" + problems_text(problems[:20], pf.load_contract())
        else:
            try:
                store.replace(book.rows)
            except (ps.StoreError, sqlite3.Error) as error:
                why = f" ({getattr(error, 'message', error)})"
                errors = [problem for problem in problems if problem.severity == pf.ERROR]
                if errors:
                    why += "\n" + problems_text(errors[:20], book.contract)
        if why:
            return (f"The CSV folder {folder} of an earlier version was not read into {store.path}{why}\n"
                    "Correct the files, then import the folder.")
        return f"The portfolio of the CSV folder {folder} was read into {store.path}; the folder is left as it was."

    def _follow_portfolio_file(self) -> None:
        """Read the portfolio again when its file has changed: chosen, reset, or moved with the data folder."""
        if not self.demo and portfolio_path(self.settings) != self.portfolio_file:
            self.load_portfolio()
            self._refresh_inputs()

    def _portfolio_state(self) -> tuple[str, bool]:
        """What the input pages say above their list, and whether they can change the portfolio."""
        note = f"\n{self.portfolio_note}" if self.portfolio_note else ""
        if self.portfolio is None:
            return (f"The portfolio file {self.portfolio_file} cannot be used: choose another portfolio file on "
                    "Calculation.\n" + problems_text(self.portfolio_problems[:20], pf.load_contract()) + note, False)
        if self.demo:
            return "Demo mode: a synthetic portfolio, kept in memory and never saved.", True
        open_rules = [p for p in self.portfolio_problems if p.severity == pf.ERROR]
        if open_rules:
            return (f"{len(open_rules)} findings between records, such as an economic trade still missing a leg: "
                    "finish the entry; Check the portfolio lists them." + note, True)
        return note.strip(), True

    def _refresh_inputs(self) -> None:
        for page in self.input_pages.values():
            page.refresh()
        self._refresh_history()    # the recorded runs are those of the portfolio file read

    def portfolio_changed(self) -> bool:
        """Save the portfolio after each change, except in demo mode, to the file it was read from.

        When the database refuses the change or the save fails, the change is undone by reading the file
        again, so that the screens show what a run would read; the failure is told on every input page and
        ``False`` is returned.
        """
        saved, reason = True, ""
        if self.portfolio is not None and self.store is not None and not self.demo:
            try:
                self.portfolio.save_to(self.store)
            except (ps.StoreError, sqlite3.Error) as error:
                saved = False
                reason = str(getattr(error, "message", error))
                self.load_portfolio()
                self._status(f"the portfolio could not be saved: {reason}")
        if saved:
            self.portfolio_problems = self.portfolio.relations() if self.portfolio is not None else []
        self._refresh_inputs()
        if not saved:
            for page in self.input_pages.values():
                page.status.setText(f"Error: the change was not saved ({reason}) and is undone: "
                                    f"{self.portfolio_file} keeps what it held.")
        return saved

    def import_folder(self, folder: Path, confirm: bool = True) -> bool:
        """Replace the portfolio with the files of a folder, when every file keeps the contract."""
        book, problems = pf.Portfolio.from_folder(folder)
        pages = self.input_pages.values()
        if book is None:
            text = f"Error: {folder} was not imported; nothing changed.\n" + problems_text(problems, pf.load_contract())
            for page in pages:
                page.status.setText(text)
            return False
        counts = ", ".join(f"{n} {pf.TITLES[k].lower()}" for k, n in book.counts().items())
        if confirm and QMessageBox.question(self, "Import", f"Replace the portfolio with {counts} from {folder}?") \
                != QMessageBox.StandardButton.Yes:
            return False
        if not self.demo:
            try:
                if self.store is None:
                    raise ps.StoreError(ps.STORE_UNREADABLE, f"the portfolio file {self.portfolio_file} is not open")
                self.store.replace(book.rows)
            except (ps.StoreError, sqlite3.Error) as error:
                text = f"Error: {folder} was not imported ({getattr(error, 'message', error)}); nothing changed."
                for page in pages:
                    page.status.setText(text)
                return False
        self.portfolio, self.portfolio_problems = book, problems
        self._refresh_inputs()
        text = f"Imported {counts} from {folder}." + ("\n" + problems_text(problems, book.contract) if problems else "")
        for page in pages:
            page.status.setText(text)
        return True

    def export_folder(self, folder: Path) -> bool:
        if self.portfolio is None:
            return False
        try:
            self.portfolio.write_folder(folder)
        except OSError as error:
            text = f"Error: the portfolio could not be exported ({error.strerror or error}): {folder}"
            ok = False
        else:
            text, ok = f"Exported the portfolio to {folder}.", True
        for page in self.input_pages.values():
            page.status.setText(text)
        return ok

    # -- the recorded runs (#1014) -------------------------------------------------------------------------------
    def _load_history(self) -> None:
        """The recorded runs the portfolio file keeps; a file that breaks the contract is said, not shown."""
        if self.store is None:
            return
        try:
            documents = self.store.history()
        except sqlite3.Error as error:
            self.history_note = f"The recorded runs could not be read ({error})."
            return
        self.history, problems = hs.load(documents, self.store.contract)
        if problems:
            self.history_note = "The recorded runs of the portfolio file break the CSV contract: " + "; ".join(
                p.message for p in problems[:3])

    def _records_shown(self) -> dict[str, list[dict[str, Any]]]:
        result = getattr(self, "_shown_result", None)
        if result is None:
            return {}
        return {table: list(result.tables.get(table, [])) for table in hs.TABLES.values()}

    def _refresh_history(self) -> None:
        page = getattr(self, "history_page", None)
        if page is None:
            return
        result = getattr(self, "_shown_result", None)
        records = self._records_shown()
        notes = [self.history_note] if self.history_note else []
        if self.demo:
            notes.append("Demo mode: the recorded runs live in this window only and are not kept.")
        line = str(result.summary.get("record", "")) if result is not None else ""
        if records.get("run_history"):
            dates = sorted({f"{r.get('reference_date')} {r.get('regime')}" for r in records["run_history"]})
            notes.append("The run shown can be recorded: " + ", ".join(dates) + ".")
        elif line.startswith("RESULT=REFUSED"):
            notes.append("The engine workbook would not record the run shown: "
                         + line.partition("reason=")[2] + ".")
        elif result is not None:
            notes.append("The run shown has no records to keep: the engine did not write them.")
        page.show_history(self.history, " ".join(notes), bool(records.get("run_history")))

    def _save_history(self, history: dict[str, hs.Rows]) -> str:
        """Keep the recorded runs in the portfolio file; the reason in words when it refuses them."""
        if not self.demo:
            if self.store is None:
                return f"the portfolio file {self.portfolio_file} is not open"
            try:
                self.store.set_history(hs.documents(history, self.store.contract))
            except (ps.StoreError, sqlite3.Error) as error:
                return str(getattr(error, "message", error))
        self.history, self.history_note = history, ""
        return ""

    def record_shown_run(self, confirm: bool = True) -> bool:
        """Record the run shown as the workbook's Record run does: its records replace those of the same
        reference date and regime, after asking when there are any."""
        records = self._records_shown()
        if not records.get("run_history"):
            return False
        replaced = hs.replaced_keys(self.history, records)
        if replaced and confirm and QMessageBox.question(
                self, "Record the run", "Replace the recorded run(s) " + ", ".join(replaced) + "?") \
                != QMessageBox.StandardButton.Yes:
            return False
        problem = self._save_history(hs.record(self.history, records))
        self._refresh_history()
        self._status(f"the run was not recorded: {problem}" if problem else "the run was recorded")
        return not problem

    def export_history(self, folder: Path) -> bool:
        """Write the recorded runs as the RunHistory and ResultsHistory files the workbook imports."""
        try:
            written = hs.write_folder(self.history, folder, pf.load_contract())
        except OSError as error:
            self._status(f"the recorded runs could not be exported ({error.strerror or error})")
            return False
        self._status(f"exported {len(written)} file(s) of the recorded runs to {folder}" if written
                     else "no run is recorded: nothing was exported")
        return bool(written)

    def import_history(self, folder: Path, confirm: bool = True) -> bool:
        """Replace the recorded runs with the RunHistory and ResultsHistory files of a folder, as the workbook's
        import does, when both keep the CSV contract."""
        found, problems = hs.read_folder(folder, pf.load_contract())
        if found is None:
            self.history_note = f"{folder} was not imported: " + "; ".join(p.message for p in problems[:3])
            self._refresh_history()
            return False
        runs = len(found["RunHistory"])
        if self.history["RunHistory"] and confirm and QMessageBox.question(
                self, "Import", f"Replace the recorded runs with the {runs} of {folder}?") \
                != QMessageBox.StandardButton.Yes:
            return False
        problem = self._save_history(found)
        if problem:
            self.history_note = f"{folder} was not imported ({problem}); nothing changed."
        self._refresh_history()
        return not problem

    def _ask_export_history(self) -> None:
        folder = choose_folder(self, "Export the recorded runs to a folder", str(data_dir(self.settings) / "exports"))
        if folder is not None:
            self.export_history(folder)

    def _ask_import_history(self) -> None:
        folder = choose_folder(self, "Import the recorded runs of a folder", str(data_dir(self.settings)))
        if folder is not None:
            self.import_history(folder)

    def check_portfolio(self) -> list[pf.Problem]:
        """Every finding of the portfolio, the rules between records included, shown on the input pages."""
        problems = self.portfolio.check() if self.portfolio is not None else self.portfolio_problems
        contract = self.portfolio.contract if self.portfolio is not None else pf.load_contract()
        text = ("The portfolio keeps the CSV contract." if not problems else
                f"{len(problems)} findings:\n" + problems_text(problems, contract))
        for page in self.input_pages.values():
            page.status.setText(text)
        return problems

    def _ask_import(self) -> None:
        folder = choose_folder(self, "Import a portfolio folder", str(data_dir(self.settings)))
        if folder is not None:
            self.import_folder(folder)

    def _ask_export(self) -> None:
        folder = choose_folder(self, "Export the portfolio to a folder", str(data_dir(self.settings) / "exports"))
        if folder is not None:
            self.export_folder(folder)

    def apply_theme(self, name: str) -> None:
        """Show the theme at once, in every window, without a restart (#944); an unknown name is Light."""
        tokens = THEMES.get(name, LIGHT)
        app = QApplication.instance()
        if isinstance(app, QApplication):
            apply_theme(app, tokens)
        self.tokens = tokens

    def save_settings(self) -> None:
        """Save the settings at every change; a failure is told, never raised."""
        if self.settings.application.theme != self.tokens.name:
            self.apply_theme(self.settings.application.theme)
        shown = getattr(self, "_shown", None)
        if shown is not None and shown[2] != self.settings.application.amount_units:
            self.show_result(shown[0], shown[1], shown[3])    # the figures are shown again in the new units
        field = getattr(self, "input_file", None)
        if field is not None and field.text() != self.settings.application.portfolio_file:
            field.setText(self.settings.application.portfolio_file)    # after a reset of the settings
        self._follow_portfolio_file()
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
        """The engine and the request of the settings, or the reason in words why there are none. The portfolio is
        written as the contract's CSV files for the run, which reads them."""
        self._follow_portfolio_file()
        engine, why = self.engine_factory(self.settings)
        if engine is None:
            return None, why
        if self.portfolio is None:
            return None, f"The portfolio file {self.portfolio_file} cannot be used; the input pages say why."
        if not self.portfolio.rows["Trades"]:
            return None, "The portfolio has no trades: enter or import them first."
        folder = run_inputs_dir(self.settings)
        try:
            inputs = self.portfolio.write_inputs(folder)
        except OSError as error:
            return None, f"The portfolio could not be written for the run ({error.strerror or error}): {folder}"
        request, why = build_request(self.settings, inputs)
        if request is None:
            return None, why
        if self.history["RunHistory"]:
            try:
                files = hs.write_folder(self.history, folder / "history", pf.load_contract())
            except OSError as error:
                return None, f"The recorded runs could not be written for the run ({error.strerror or error})."
            request = dataclasses.replace(request, history=files)
        self.run_portfolio = self.store.path if self.store is not None else None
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
        self._keep_run(record, handle.result if handle is not None else None)
        if record.state != STATE_DONE or handle is None or handle.result is None:
            self._show_record(record, None)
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

    def _keep_run(self, record: RunRecord, result: RunResult | None) -> None:
        """Keep a finished live run in the portfolio file it was started on, with the files it read and its
        parameters (#865), also when another portfolio file was chosen while it ran."""
        target, self.run_portfolio = self.run_portfolio, None
        if self.demo or target is None:
            return
        try:
            if self.store is not None and self.store.path == target:
                self.store.record_run(record, result)
            else:
                with ps.PortfolioStore.open(target) as store:
                    store.record_run(record, result)
        except (ps.StoreError, sqlite3.Error) as error:
            self.unkept[record.run_id] = str(getattr(error, "message", error))

    def _show_record(self, record: RunRecord, result: RunResult | None, source: str = "") -> None:
        """Results and Reports for a run, finished or not; the Dashboard is the finished run's alone."""
        if result is None:
            self._shown = None    # a run without result: changing the units must not bring back an earlier one
        notes = self._notes(record, source)
        self.results_page.show_run(record, result, self.settings.application.amount_units, tuple(notes))
        if self.views["Results"].mode != "content":
            self.views["Results"].set_content(self.results_page)
        self.reports_page.show_run(record, result, source)
        self._shown_result = result
        self._refresh_history()
        units = self.settings.application.amount_units
        for name, page in self.workbook_pages.items():
            page.show_run(result, units, tuple(notes))
            if self.views[name].mode != "content":
                self.views[name].set_content(page)

    def _notes(self, record: RunRecord, source: str) -> list[str]:
        """What a reader of the figures must know first: invented figures, or a run opened from a file."""
        engine = record.engine.engine if record.engine is not None else record.engine_name
        notes = []
        if self.demo or engine == DEMO_NAME:
            notes.append("Demo mode: the figures are invented and are not an SA-CCR calculation.")
        if source:
            notes.append(f"Opened from {source}: the run as it was saved, not a new calculation.")
        if record.run_id in self.unkept:
            notes.append(f"This run was not kept in the portfolio file: {self.unkept[record.run_id]}")
        return notes

    def show_opened(self, record: RunRecord, result: RunResult | None, path: Path) -> None:
        """Show a run opened from a saved file, as it was saved."""
        if result is not None:
            self.show_result(result, record, str(path))
        else:
            self._show_record(record, None, str(path))
            self.views["Dashboard"].show_error(f"The opened run ended {record.state}: "
                                               f"{record.error_message or record.error_code}", record.error_detail)
        self._status(f"run {record.run_id} opened from file")

    def show_result(self, result: RunResult, record: RunRecord, source: str = "") -> None:
        """Fill the Dashboard, Results and Reports from a result."""
        board = build_dashboard(result, record.settings, record.fingerprint)
        self.board = board
        units = self.settings.application.amount_units
        self._shown = (result, record, units, source)
        self._show_record(record, result, source)
        body = QWidget()
        layout = QVBoxLayout(body)
        layout.setContentsMargins(0, 0, 0, 0)
        for note in self._notes(record, source):
            layout.addWidget(label(note, "warn", wrap=True))
        for total in board.totals:
            title = total.label if units == "Units" else f"{total.label} ({units.lower()})"
            layout.addWidget(figures_cards(title, total.figures, units))
        if board.missing_columns:
            layout.addWidget(label("Missing from the engine's result: " + ", ".join(board.missing_columns),
                                   "warn", wrap=True))
        layout.addWidget(netting_set_table(board, units), 1)
        # The breakdowns the engine's columns allow: the add-on of each asset class, per regime, and the statuses.
        breakdowns = QHBoxLayout()
        add_ons = QVBoxLayout()
        add_ons.addWidget(label("Add-on by asset class, per regime (a sum of the engine's columns; CRR and BCBS "
                                "are never added together)", "formlabel", wrap=True))
        if board.addon_shares:
            add_ons.addWidget(addon_table(board, units))
        else:
            add_ons.addWidget(label("The engine supplied no add-on column.", "note", wrap=True))
        statuses = QVBoxLayout()
        statuses.addWidget(label("Netting sets by status", "formlabel"))
        statuses.addWidget(rows_table(board.status_rows(), "Netting sets by status", ("Status", "Netting sets")))
        breakdowns.addLayout(add_ons, 3)
        breakdowns.addLayout(statuses, 2)
        layout.addLayout(breakdowns, 1)
        counts = ", ".join(f"{k} {v}" for k, v in board.diagnostics.counts.items())
        p = board.provenance
        layout.addWidget(label(f"Checks: {counts}.  Engine {p.engine} {p.engine_version} ({p.host}); "
                               f"run {p.run_id}; inputs {p.inputs_fingerprint or 'none'}.", "note", wrap=True))
        self.views["Dashboard"].set_content(body)

    def closeEvent(self, event: Any) -> None:
        handle = self.handle
        if handle is not None and handle.state == "RUNNING":
            handle.cancel()
            handle.wait(10)
        if handle is not None and handle.state != "RUNNING" and self.run_portfolio is not None:
            # The run's end is told through the event loop, which no longer runs once the window closes:
            # keep the run here, before its portfolio file is closed.
            self._keep_run(handle.record, handle.result)
        self._close_store()
        super().closeEvent(event)
