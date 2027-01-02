"""The pages of the parts of the engine workbook (#1014): Report views, Limits, Reconciliation, COREP, Basel vs CRR.

Each page shows what the engine workbook wrote during the run, read back by the Excel adapter
(``ksaccr_engine.workbook_views``) and kept with the run: the views of the Reports sheet, the Limits sheet, the
reconciliation with the bank's figures, the COREP C 34 templates and the comparison of the two regimes. Nothing
here calculates; a part the engine did not supply is said to be missing, never filled in.
"""
from __future__ import annotations

import csv
from pathlib import Path
from typing import Any, Callable, Sequence

from ksaccr_app import views_display as vd
from ksaccr_engine import workbook_views as views
from ksaccr_engine.contract import RunResult
from PySide6.QtWidgets import (
    QComboBox,
    QFileDialog,
    QHBoxLayout,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from .widgets import cell_text, label, pairs_table, rows_table

Tabs = Sequence[tuple[str, Sequence[str]]]


def part_widget(part: views.Part, rows: list[dict[str, Any]] | None, units: str) -> QWidget:
    """One part: its title, then its lines, its pairs or its table; a sentence when the engine gave none."""
    box = QWidget()
    layout = QVBoxLayout(box)
    layout.setContentsMargins(0, 0, 0, 8)
    if part.kind != views.KIND_LINES:
        layout.addWidget(label(vd.part_title(part, units), "formlabel"))
    if rows is None:
        layout.addWidget(label(f"The engine workbook did not supply the part \"{part.title}\" (sheet "
                               f"{part.sheet}).", "note", wrap=True))
        return box
    if part.kind == views.KIND_LINES:
        for row in rows:
            layout.addWidget(label(str(row.get("Line", "")), "note", wrap=True))
        return box
    if part.kind == views.KIND_COREP:
        lines, rows = views.corep_parts(rows)
        for line in lines:
            layout.addWidget(label(line, "note", wrap=True))
    if not rows:
        layout.addWidget(label("Empty: the workbook wrote no row here.", "note"))
        return box
    if part.kind == views.KIND_PAIRS:
        layout.addWidget(pairs_table([(str(r.get("Item", "")), vd.cell(part, str(r.get("Item", "")), r.get("Value"),
                                                                         units)) for r in rows], part.title))
        return box
    layout.addWidget(rows_table(vd.text_rows(part, rows, units), part.title), 1)
    return box


class PartsPage(QTabWidget):
    """A page of tabs, each with parts of the workbook; filled from a run's result."""

    def __init__(self, tabs: Tabs, accessible: str, exportable: bool = False,
                 folder: Callable[[], Path] | None = None) -> None:
        super().__init__()
        self.tabs = tabs
        self.exportable = exportable
        self.folder = folder
        self.result: RunResult | None = None
        self.units = "Units"
        self.setAccessibleName(accessible)

    def show_run(self, result: RunResult | None, units: str = "Units", notes: Sequence[str] = ()) -> None:
        self.result, self.units = result, units
        while self.count():
            widget = self.widget(0)
            self.removeTab(0)
            widget.deleteLater()
        for name, keys in self.tabs:
            self.addTab(self._tab(keys, notes), name)

    def _tab(self, keys: Sequence[str], notes: Sequence[str]) -> QWidget:
        body = QWidget()
        layout = QVBoxLayout(body)
        for note in notes:
            layout.addWidget(label(note, "warn", wrap=True))
        if any(vd.has_amounts(views.PARTS_BY_KEY[key]) for key in keys) and vd.units_note(self.units):
            layout.addWidget(label(vd.units_note(self.units), "note", wrap=True))
        for key in keys:
            part = views.PARTS_BY_KEY[key]
            layout.addWidget(part_widget(part, vd.part_rows(self.result, key), self.units), 1)
            if self.exportable and vd.part_rows(self.result, key):
                button = QPushButton(f"Export {part.title} as CSV")
                button.setAccessibleName(f"Export {part.title} as a CSV file")
                button.clicked.connect(lambda _=False, k=key: self._ask_export(k))
                layout.addWidget(button)
        layout.addStretch(0)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setWidget(body)
        return scroll

    def _ask_export(self, key: str) -> None:
        start = str(self.folder()) if self.folder is not None else ""
        name, _ = QFileDialog.getSaveFileName(self, "Export as CSV", str(Path(start) / f"{key}.csv"), "CSV (*.csv)")
        if name:
            try:
                self.export_csv(key, Path(name))
            except OSError as error:
                QMessageBox.warning(self, "Export as CSV",
                                    f"The file could not be written ({error.strerror or error}): {name}")

    def export_csv(self, key: str, path: Path) -> Path:
        """Write a part as a CSV file: the workbook's values, unscaled and unrounded, under its headers."""
        rows = vd.part_rows(self.result, key) or []
        part = views.PARTS_BY_KEY[key]
        if part.kind == views.KIND_COREP:
            _, rows = views.corep_parts(rows)
        headers: list[str] = []
        for row in rows:
            headers += [h for h in row if h not in headers]
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("w", encoding="utf-8", newline="") as handle:
            writer = csv.writer(handle)
            writer.writerow(headers)
            for row in rows:
                writer.writerow(["" if views.blank(row.get(h)) else row.get(h) for h in headers])
        return path


class NettingSetView(QWidget):
    """The Netting set view: a netting set of the run chosen from a list, and its row of the Results sheet."""

    def __init__(self) -> None:
        super().__init__()
        self.result: RunResult | None = None
        self._layout = QVBoxLayout(self)
        self._layout.setContentsMargins(0, 0, 0, 0)
        row = QHBoxLayout()
        row.addWidget(label("Netting set", "formlabel"))
        self.choice = QComboBox()
        self.choice.setAccessibleName("Netting set")
        self.choice.currentTextChanged.connect(self._show)
        row.addWidget(self.choice, 1)
        self._layout.addLayout(row)
        self.body = QVBoxLayout()
        self._layout.addLayout(self.body, 1)

    def show_run(self, result: RunResult | None) -> None:
        self.result = result
        self.choice.blockSignals(True)
        self.choice.clear()
        self.choice.addItems(vd.netting_set_ids(result))
        self.choice.blockSignals(False)
        self._show(self.choice.currentText())

    def _show(self, netting_set_id: str) -> None:
        while self.body.count():
            item = self.body.takeAt(0)
            if item is not None and item.widget() is not None:
                item.widget().deleteLater()
        row = vd.netting_set_row(self.result, netting_set_id)
        if row is None:
            self.body.addWidget(label("Choose a netting set of the run." if self.result is not None
                                      else "No run yet.", "note", wrap=True))
            return
        self.body.addWidget(label("Its row of the Results sheet, as the engine wrote it: RC, PFE, EAD, the add-ons, "
                                  "the multiplier and the cap are the workbook's figures.", "note", wrap=True))
        self.body.addWidget(pairs_table([(k, cell_text(v)) for k, v in row.items()], "Netting set details"), 1)


class ReportViewsPage(QWidget):
    """The five views of the Reports sheet: Overview, Counterparty type, Top 10, Limits and Netting set."""

    def __init__(self) -> None:
        super().__init__()
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        self.views = PartsPage(vd.REPORT_TABS, "Report views")
        self.netting_set = NettingSetView()
        layout.addWidget(self.views)

    def show_run(self, result: RunResult | None, units: str = "Units", notes: Sequence[str] = ()) -> None:
        self.views.show_run(result, units, notes)
        self.netting_set = NettingSetView()
        self.netting_set.show_run(result)
        self.views.addTab(self.netting_set, "Netting set")
