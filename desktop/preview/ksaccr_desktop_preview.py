"""K-SACCR desktop preview: a mock-up of the desktop application (#694), not completed and not continued
after 1.3.7.

Demo data only. The trades are the five CRE99 worked examples of
tests/fixtures and the figures are the values CRE99 prints, from
tests/expected; the counterparties are invented. The Settings pages show the
parameters of the workbook template, from desktop/preview/demo_params.json,
which tools/preview_params.py writes (#871). Nothing is calculated, no
workbook is opened. Edits of the Settings pages are saved in the user's
preview_settings.json; the only other files written are those you export, the
screenshots and the log of start-up errors.

    python -m pip install PySide6
    python desktop/preview/ksaccr_desktop_preview.py

``--check`` imports PySide6 and looks for the demo data, then exits: 0 when
both are there, 2 when PySide6 cannot be imported, 3 when the data is missing.
The launcher
Start-Desktop-Preview.cmd runs it before it starts the preview (#861).
An error while the preview starts is written to K-SACCR_desktop_preview.log
in the temporary folder and shown in a message box when Qt can show one.
"""
import argparse
import json
import sys
import time
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import preview_support  # noqa: E402

ROOT = Path(__file__).resolve().parents[2]

if __name__ == "__main__" and "--check" in sys.argv[1:]:
    CODE, REASON = preview_support.check(ROOT)
    print(REASON)
    sys.exit(CODE)

try:
    from PySide6.QtCore import QDate, QRectF, QSortFilterProxyModel, QStandardPaths, Qt, QTimer
    from PySide6.QtGui import (
        QBrush,
        QColor,
        QFont,
        QFontMetrics,
        QKeySequence,
        QPainter,
        QShortcut,
        QStandardItem,
        QStandardItemModel,
    )
    from PySide6.QtWidgets import (
        QAbstractItemView,
        QApplication,
        QBoxLayout,
        QCalendarWidget,
        QCheckBox,
        QComboBox,
        QDateEdit,
        QFileDialog,
        QFormLayout,
        QFrame,
        QHBoxLayout,
        QHeaderView,
        QLabel,
        QLineEdit,
        QListWidget,
        QListWidgetItem,
        QMainWindow,
        QMessageBox,
        QProgressBar,
        QPushButton,
        QScrollArea,
        QSizePolicy,
        QStackedWidget,
        QStatusBar,
        QStyledItemDelegate,
        QTableView,
        QTabWidget,
        QTreeWidget,
        QTreeWidgetItem,
        QVBoxLayout,
        QWidget,
    )
except ImportError as missing:
    preview_support.log_error("PySide6 cannot be imported", missing)
    sys.exit(preview_support.EXIT_NO_PYSIDE6)


def startup_failed(context, error):
    """Log an error of the start-up and show it, since the preview runs without a console."""
    path = preview_support.log_error(context, error)
    try:
        app = QApplication.instance() or QApplication(sys.argv)
        QMessageBox.critical(None, "K-SACCR desktop preview",
                             f"The desktop preview could not start: {error}\n\nDetails are in {path}.")
        del app
    except Exception:  # noqa: BLE001 - the log already holds the error
        pass

TRADE_FIELDS = ("id", "asset_class", "sub_class", "risk_factor", "instrument", "direction", "option_type",
                "notional_amount", "market_value_amount", "maturity_date", "description")


def load_demo():
    """The five CRE99 examples: trades from the fixtures, figures as published."""
    data = {"netting_sets": [], "trades": [], "results": []}
    for n in range(1, 6):
        fixture = json.loads((ROOT / f"tests/fixtures/cre99-example-{n}.json").read_text(encoding="utf-8"))
        expected = json.loads((ROOT / f"tests/expected/cre99-example-{n}.bcbs.json").read_text(encoding="utf-8"))
        ns = fixture["netting_set"]
        data["netting_sets"].append({
            "id": ns["id"], "example": n, "margined": ns["margined"],
            "vm": ns["variation_margin_net_amount"], "ic": ns["independent_collateral_net_amount"],
            "th": ns["threshold_amount"], "mta": ns["minimum_transfer_amount"],
            "mpor": ns.get("remargin_period_business_days"), "description": fixture["description"]})
        for trade in fixture["trades"]:
            data["trades"].append({key: trade[key] for key in TRADE_FIELDS} | {"netting_set": ns["id"]})
        for output in expected["outputs"]:
            data["results"].append({
                "netting_set": ns["id"], "quantity": output["quantity"], "rule": output["rule"],
                "trade": output.get("trade"), "value": output["value"], "unit": output["unit"],
                "locator": output["reference"]["locator"]})
    return data


def load_params():
    """The parameters of the workbook template: run settings, regulatory parameters, factors, FX (#871)."""
    return json.loads((ROOT / preview_support.PARAMS_FILE).read_text(encoding="utf-8"))


try:
    DATA = load_demo()
    TEMPLATE = load_params()
    # The template's parameters with the user's saved settings in place; MainWindow sets it (#871).
    PARAMS = TEMPLATE
    WINDOWS = []
except Exception as error:  # noqa: BLE001 - reported to the user, then the preview stops
    startup_failed("The demo data could not be read", error)
    sys.exit(preview_support.EXIT_NO_DATA)

# ---------------------------------------------------------------------------
# Demo counterparties (synthetic) and helpers
# ---------------------------------------------------------------------------
COUNTERPARTIES = [
    {"id": "CP-001", "name": "Demo Bank A", "sector": "CI", "netting_sets": ["EX1", "EX4"]},
    {"id": "CP-002", "name": "Demo Insurer B", "sector": "OFC", "netting_sets": ["EX2"]},
    {"id": "CP-003", "name": "Demo Utility C", "sector": "NFC", "netting_sets": ["EX3"]},
    {"id": "CP-004", "name": "Demo Fund D", "sector": "OFC", "netting_sets": ["EX5"]},
]
SECTOR_NAMES = {"CB": "Central banks", "GG": "General governments", "CI": "Credit institutions",
                "OFC": "Other financial corporations", "NFC": "Non-financial corporations",
                "HH": "Households"}
QUANTITY_LABELS = {
    "replacement_cost": "Replacement cost (RC)", "aggregate_add_on": "Aggregate add-on",
    "add_on.interest_rate": "Add-on, interest rate", "multiplier": "PFE multiplier",
    "exposure_value": "Exposure at default (EAD)", "margin_period_of_risk": "Margin period of risk",
    "adjusted_notional": "Adjusted notional", "supervisory_delta": "Supervisory delta",
}
ORDER = ["replacement_cost", "add_on.interest_rate", "aggregate_add_on", "multiplier",
         "margin_period_of_risk", "adjusted_notional", "supervisory_delta", "exposure_value"]


def counterparty_of(ns_id):
    for cp in COUNTERPARTIES:
        if ns_id in cp["netting_sets"]:
            return cp
    return None


def ead_of(ns_id):
    for r in DATA["results"]:
        if r["netting_set"] == ns_id and r["quantity"] == "exposure_value":
            return r["value"]
    return None


def setting(code):
    """A run setting of the template's Params sheet, by its code."""
    return next(item for item in PARAMS["run_settings"] if item["code"] == code)


def fmt_param(value):
    """A parameter as the workbook shows it: TRUE/FALSE, a number without trailing zeros, or text. A number
    keeps the 15 significant digits a cell holds: six (:g) showed IDR 20315.34 as 20315.3, and a change on
    the page saved the shortened rate (#887)."""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        return f"{value:.15g}"
    return "" if value is None else str(value)


def same_param(text, value):
    """Whether a value typed on a page is the template's value: numbers compared as numbers."""
    if isinstance(value, bool):
        return text.strip().upper() == fmt_param(value)
    if isinstance(value, (int, float)):
        try:
            return float(text) == float(value)
        except ValueError:
            return False
    return text.strip() == fmt_param(value)


RUN_LABELS = {"AsOfDate": "Reporting date", "ReportingCcy": "Reporting currency", "Regime": "Default regime",
              "DaycountConvention": "Day-count numerator", "YearConvention": "Days of the year",
              "Calendar": "Bank holidays", "WeekendMask": "Weekend"}
# The note under a run setting where the page says more than the template's description (#877).
RUN_NOTES = {"Calendar": "Which closing days count: none, those of the table, of the calendar, or both (below)",
             "WeekendMask": "The days of the weekend of the calendars TARGET and WEEKENDS"}


def fmt_amount(value):
    return f"{value:,.0f}"


def fmt_value(r):
    if r["unit"] == "USD":
        return fmt_amount(r["value"])
    if r["quantity"] == "margin_period_of_risk":
        return f"{r['value']:g} business days"
    return f"{r['value']:g}"


# ---------------------------------------------------------------------------
# Theme
# ---------------------------------------------------------------------------
NAVY, BLUE, BG, CARD, BORDER, TEXT, MUTED = ("#0B2545", "#1F6FEB", "#F4F6FA", "#FFFFFF",
                                             "#DCE3EE", "#1B2430", "#5B6B82")
STYLE = f"""
QMainWindow, QWidget#page {{ background: {BG}; }}
QWidget {{ font-family: 'Segoe UI', 'Carlito', 'DejaVu Sans'; font-size: 10pt; color: {TEXT}; }}
QListWidget#nav {{ background: {NAVY}; border: none; padding-top: 8px; outline: 0; }}
QListWidget#nav::item {{ color: #C9D6EA; padding: 10px 18px; border-left: 3px solid transparent; }}
QListWidget#nav::item:selected {{ background: {BLUE}; color: white; border-left: 3px solid white; font-weight: 700; }}
QListWidget#nav::item:hover {{ background: #102E55; }}
QLabel#brand {{ background: {NAVY}; color: white; font-size: 15pt; font-weight: 600; padding: 18px 18px 6px 18px; }}
QLabel#brandsub {{ background: {NAVY}; color: #8FA6C8; font-size: 8.5pt; padding: 0 18px 12px 18px; }}
QLabel#title {{ font-size: 18pt; font-weight: 700; color: {NAVY}; }}
QLabel#section {{ background: {NAVY}; color: white; font-size: 10.5pt; font-weight: 700; padding: 7px 12px;
    border-radius: 4px; }}
QLabel#formlabel {{ color: {NAVY}; font-weight: 700; }}
QLabel#subtitle {{ color: {MUTED}; }}
QFrame#card {{ background: {CARD}; border: 1px solid {BORDER}; border-radius: 6px; }}
QLabel#kpi {{ font-size: 18pt; font-weight: 600; color: {NAVY}; }}
QLabel#kpilabel {{ color: {MUTED}; font-size: 9pt; }}
QLabel#badge {{ background: #E7F0FF; color: {BLUE}; border-radius: 9px; padding: 2px 10px; font-size: 8.5pt; }}
QLabel#warn {{ background: #FFF4E5; color: #8A5300; border: 1px solid #F3D19E; border-radius: 6px; padding: 8px 10px; }}
QTableView, QTreeWidget, QListWidget#log {{ background: {CARD}; border: 1px solid {BORDER}; border-radius: 6px;
    gridline-color: #EEF2F7; selection-background-color: #DCE9FF; selection-color: {TEXT};
    alternate-background-color: #F5F8FC; }}
QTableView::item {{ padding: 4px 10px; }}
QTableView QLineEdit, QTableView QDateEdit {{ min-height: 0; border-radius: 0; padding: 0 4px; }}
QCalendarWidget QTableView {{ border: none; border-radius: 0; gridline-color: transparent; }}
QCalendarWidget QTableView::item {{ padding: 0; }}
QCalendarWidget QWidget#qt_calendar_navigationbar {{ background: {NAVY}; }}
QCalendarWidget QToolButton {{ color: white; background: transparent; border: none; padding: 4px 8px;
    font-weight: 600; }}
QCalendarWidget QToolButton:hover {{ background: #13345F; border-radius: 4px; }}
QCalendarWidget QSpinBox {{ min-height: 0; padding: 0 4px; }}
QScrollArea#pagescroll {{ background: {BG}; border: none; }}
QHeaderView::section {{ background: {NAVY}; color: white; border: none; border-right: 1px solid #1C3A66;
    padding: 7px; font-weight: 700; }}
QPushButton {{ background: {CARD}; border: 1px solid {NAVY}; color: {NAVY}; border-radius: 14px; padding: 6px 16px;
    font-weight: 700; }}
QPushButton:hover {{ background: #EEF3FA; }}
QPushButton#primary {{ background: {NAVY}; color: white; }}
QPushButton#primary:hover {{ background: #13345F; }}
QPushButton#primary:disabled {{ background: #8FA0B8; color: white; border-color: #8FA0B8; }}
QLineEdit, QComboBox, QDateEdit, QSpinBox {{ background: {CARD}; border: 1px solid #9FB3D1; border-radius: 4px;
    padding: 1px 8px; }}
QProgressBar {{ background: #E6EBF2; border: none; border-radius: 4px; height: 8px; text-align: center; }}
QProgressBar::chunk {{ background: {BLUE}; border-radius: 4px; }}
QStatusBar {{ background: {CARD}; border-top: 1px solid {BORDER}; color: {MUTED}; }}
QListWidget#nav::item:disabled {{ color: #6F87AA; font-size: 8.5pt; font-weight: 600; padding: 16px 18px 4px 18px; }}
QLabel#note {{ color: {MUTED}; font-size: 8.5pt; }}
QLabel#whatif {{ background: #FDECEC; color: #9B1C1C; border: 1px solid #F5B5B5; border-radius: 6px;
    padding: 8px 10px; font-weight: 600; }}
QLabel#regulatory {{ background: #E8F5EC; color: #1E6B3A; border-radius: 9px; padding: 2px 10px; font-size: 8.5pt; }}
QPushButton:checked {{ background: #E7F0FF; border-color: {BLUE}; color: {BLUE}; font-weight: 700; }}
QPushButton:disabled {{ color: #9AA6B6; border-color: #B8C4D6; }}
QTabWidget::pane {{ border: none; }}
QTabBar::tab {{ background: transparent; padding: 7px 14px; color: {MUTED}; border-bottom: 2px solid transparent; }}
QTabBar::tab:selected {{ color: {TEXT}; border-bottom: 2px solid {BLUE}; font-weight: 600; }}
"""


# ---------------------------------------------------------------------------
# Widgets
# ---------------------------------------------------------------------------
def card(layout_cls=QVBoxLayout):
    frame = QFrame()
    frame.setObjectName("card")
    layout = layout_cls(frame)
    layout.setContentsMargins(16, 14, 16, 14)
    return frame, layout


def page(title, subtitle):
    widget = QWidget()
    widget.setObjectName("page")
    layout = QVBoxLayout(widget)
    layout.setContentsMargins(28, 22, 28, 22)
    layout.setSpacing(14)
    head = QLabel(title)
    head.setObjectName("title")
    sub = QLabel(subtitle)
    sub.setObjectName("subtitle")
    sub.setWordWrap(True)
    layout.addWidget(head)
    layout.addWidget(sub)
    return widget, layout


def ui_font(bold=False):
    """The font of the window, as the style sheet sets it, for sizes computed from text."""
    font = QFont(["Segoe UI", "Carlito", "DejaVu Sans"], 10)
    font.setBold(bold)
    return font


def input_style():
    """The minimum height of the inputs, from the font they show, so that no scaling clips their text."""
    height = QFontMetrics(ui_font()).height() + 12
    return f"QLineEdit, QComboBox, QDateEdit, QSpinBox {{ min-height: {height}px; }}\n"


def fit_column(view, column, samples, extra=0):
    """Size a short first column (a date, a code, a key) to its longest text and header, and fix it there:
    a narrow window then scrolls the table sideways instead of squeezing the column to "2...". ``extra``
    is room for an editor's own parts, such as the arrow of a date editor."""
    plain, bold = QFontMetrics(ui_font()), QFontMetrics(ui_font(bold=True))
    width = max(max(plain.horizontalAdvance(str(text)) for text in samples),
                bold.horizontalAdvance(view.model().headerData(column, Qt.Horizontal)))
    header = view.horizontalHeader()
    header.setSectionResizeMode(column, QHeaderView.Fixed)
    header.resizeSection(column, width + 2 * 10 + 12 + extra)


def date_column_extra():
    """The room a date editor needs in a cell beyond its text: the drop-down arrow, its frame and padding."""
    metrics = QFontMetrics(ui_font())
    return metrics.height() + 24


def style_calendar(calendar):
    """A date picker that shows every day and day name in full: short names, no week numbers, room enough."""
    calendar.setHorizontalHeaderFormat(QCalendarWidget.ShortDayNames)
    calendar.setVerticalHeaderFormat(QCalendarWidget.NoVerticalHeader)
    calendar.setGridVisible(False)
    metrics = QFontMetrics(calendar.font())
    cell = max(metrics.horizontalAdvance("Wed") + 14, metrics.height() + 12)
    calendar.setMinimumSize(cell * 7 + 16, cell * 7 + metrics.height() + 24)
    return calendar


def date_edit(text):
    """A date field in ISO form, with a calendar popup that shows every day in full."""
    field = QDateEdit(QDate.fromString(text, "yyyy-MM-dd"))
    field.setCalendarPopup(True)
    field.setDisplayFormat("yyyy-MM-dd")
    style_calendar(field.calendarWidget())
    return field


class DateDelegate(QStyledItemDelegate):
    """The editor of a date cell (yyyy-MM-dd text): a date field with a calendar popup over the whole cell.

    A day picked in the popup, or a date typed and confirmed with Enter or by leaving the cell, is
    committed; ``accept(row, text)`` may refuse it (it then keeps the old value), and ``committed()``
    runs after a commit, to sort the rows."""

    def __init__(self, parent, accept, committed):
        super().__init__(parent)
        self.accept = accept
        self.committed = committed

    def createEditor(self, parent, option, index):
        editor = date_edit(index.data() or QDate.currentDate().toString("yyyy-MM-dd"))
        editor.setParent(parent)
        editor.setFrame(False)
        # A day picked in the popup is the user's choice: commit it and close, once the popup is gone.
        editor.calendarWidget().clicked.connect(lambda _day, e=editor: QTimer.singleShot(0, lambda: self.finish(e)))
        return editor

    def finish(self, editor):
        try:
            self.commitData.emit(editor)
            self.closeEditor.emit(editor, QStyledItemDelegate.NoHint)
        except RuntimeError:  # the editor was already closed by Enter or a focus change
            pass

    def setEditorData(self, editor, index):
        day = QDate.fromString(index.data() or "", "yyyy-MM-dd")
        if day.isValid():
            editor.setDate(day)

    def setModelData(self, editor, model, index):
        text = editor.date().toString("yyyy-MM-dd")
        if text == index.data():
            return
        if not self.accept(index.row(), text):
            return
        model.setData(index, text)
        QTimer.singleShot(0, self.committed)

    def updateEditorGeometry(self, editor, option, index):
        editor.setGeometry(option.rect)

    def sizeHint(self, option, index):
        hint = super().sizeHint(option, index)
        hint.setHeight(max(hint.height(), QFontMetrics(ui_font()).height() + 14))
        return hint


def scrolled(widget):
    """A page inside a scroll area, so that a small window scrolls it instead of squeezing its rows."""
    area = QScrollArea()
    area.setObjectName("pagescroll")
    area.setWidgetResizable(True)
    area.setFrameShape(QFrame.NoFrame)
    area.setWidget(widget)
    return area


def with_note(field, note):
    """A field with a short muted note under it, for a row of a form."""
    box = QWidget()
    inner = QVBoxLayout(box)
    inner.setContentsMargins(0, 0, 0, 4)
    inner.setSpacing(2)
    inner.addWidget(field)
    if note:
        label = QLabel(note)
        label.setObjectName("note")
        label.setWordWrap(True)
        label.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Minimum)
        inner.addWidget(label)
    return box


def heading(text):
    """The title of a card: a navy bar with the text in white bold (#897)."""
    label = QLabel(text)
    label.setObjectName("section")
    return label


class Form(QFormLayout):
    """A form whose labels are bold navy (#897): the label Qt makes for a text is named for the style sheet."""

    def addRow(self, *args):
        super().addRow(*args)
        if len(args) == 2 and isinstance(args[0], str):
            label = self.labelForField(args[1])
            if label is not None:
                label.setObjectName("formlabel")


def primary(button):
    """The main action of a panel: filled navy (#897)."""
    button.setObjectName("primary")
    return button


def table(headers, rows, numeric=()):
    model = QStandardItemModel(0, len(headers))
    model.setHorizontalHeaderLabels(headers)
    for row in rows:
        items = []
        for col, value in enumerate(row):
            item = QStandardItem("" if value is None else str(value))
            item.setEditable(False)
            if col in numeric:
                item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            items.append(item)
        model.appendRow(items)
    view = QTableView()
    view.setModel(model)
    view.verticalHeader().setVisible(False)
    view.setSelectionBehavior(QAbstractItemView.SelectRows)
    view.setSelectionMode(QAbstractItemView.SingleSelection)
    view.setAlternatingRowColors(True)
    view.setShowGrid(False)
    view.setWordWrap(False)
    view.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
    header = view.horizontalHeader()
    header.setSectionResizeMode(QHeaderView.ResizeToContents)
    header.setStretchLastSection(True)
    view.setMinimumHeight(180)
    return view, model


class Responsive(QWidget):
    """Panels side by side, stacked one under the other when the widget is narrower than breakpoint (#877)."""

    def __init__(self, breakpoint=980):
        super().__init__()
        self.breakpoint = breakpoint
        self.box = QBoxLayout(QBoxLayout.LeftToRight, self)
        self.box.setContentsMargins(0, 0, 0, 0)
        self.box.setSpacing(14)

    def add(self, widget):
        self.box.addWidget(widget, 1)

    def resizeEvent(self, event):
        wide = event.size().width() >= self.breakpoint
        self.box.setDirection(QBoxLayout.LeftToRight if wide else QBoxLayout.TopToBottom)
        super().resizeEvent(event)


class NavList(QListWidget):
    """The left navigation: a click on a group heading collapses or expands its pages."""

    def __init__(self, on_heading):
        super().__init__()
        self.on_heading = on_heading
        self.setCursor(Qt.PointingHandCursor)

    def mousePressEvent(self, event):
        item = self.itemAt(event.position().toPoint())
        if item is not None and not item.flags() & Qt.ItemIsEnabled:
            self.on_heading(self.row(item))
            return
        super().mousePressEvent(event)


class BarChart(QWidget):
    """EAD per netting set, drawn with QPainter (no chart dependency)."""

    def __init__(self, values):
        super().__init__()
        self.values = values
        self.setMinimumHeight(200)

    def paintEvent(self, _event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        width, height = self.width(), self.height()
        top, label_w, right = 6, 70, 110
        bar_h = min((height - top) / max(len(self.values), 1), 44)
        peak = max(v for _, v in self.values) or 1
        for i, (label, value) in enumerate(self.values):
            y = top + i * bar_h
            painter.setPen(QColor(MUTED))
            painter.drawText(QRectF(0, y, label_w - 8, bar_h), Qt.AlignRight | Qt.AlignVCenter, label)
            length = (width - label_w - right) * value / peak
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor(BLUE))
            painter.drawRoundedRect(QRectF(label_w, y + bar_h * 0.22, max(length, 2), bar_h * 0.56), 4, 4)
            painter.setPen(QColor(TEXT))
            painter.drawText(QRectF(label_w + length + 8, y, right, bar_h), Qt.AlignLeft | Qt.AlignVCenter,
                             fmt_amount(value))


# ---------------------------------------------------------------------------
# Main window
# ---------------------------------------------------------------------------
# The left navigation: pages, and a heading (no builder) over the pages of a group. Settings holds the
# three parts of the workbook's Params sheet and the application's own settings (decision of 2026-11-30, #871).
NAV = [("Dashboard", "dashboard"), ("Counterparties", "counterparties"), ("Trades", "trades"),
       ("Netting Sets", "netting_sets"), ("Calculation", "calculation"), ("Results", "results"),
       ("Reports", "reports"), ("Settings", None), ("Run Settings", "run_settings"),
       ("Supervisory Parameters", "supervisory_parameters"), ("FX Rates", "fx_rates"),
       ("Application", "application")]
SECTIONS = [label for label, builder in NAV if builder]


class MainWindow(QMainWindow):
    def __init__(self, settings_file):
        super().__init__()
        global PARAMS
        # The user's settings of the Settings pages, saved at every change (#871); the template's values
        # apply to anything not saved, and an invalid entry is ignored with a note, never a crash.
        self.settings_file = settings_file
        self.settings, self.load_notes = preview_support.load_settings(settings_file, TEMPLATE)
        PARAMS = preview_support.apply_settings(TEMPLATE, self.settings)
        self.save_error = None
        self.save_pending = False
        self.note_labels = []
        self.setWindowTitle("K-SACCR Desktop - preview")
        self.resize(1280, 800)
        self.setMinimumSize(900, 600)
        self.last_run = None

        root = QWidget()
        outer = QHBoxLayout(root)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        side = QWidget()
        side.setFixedWidth(220)
        side.setStyleSheet(f"background: {NAVY};")
        side_layout = QVBoxLayout(side)
        side_layout.setContentsMargins(0, 0, 0, 0)
        side_layout.setSpacing(0)
        brand = QLabel("K-SACCR")
        brand.setObjectName("brand")
        brand_sub = QLabel("SA-CCR exposure desktop\npreview, demo data")
        brand_sub.setObjectName("brandsub")
        self.nav = NavList(self.toggle_group)
        self.nav.setObjectName("nav")
        self.page_rows = {}
        # Each group heading's row, its label and the rows of its pages; the collapsed headings (#871).
        self.groups = {}
        self.collapsed = set()
        heading_row = None
        for label, builder in NAV:
            item = QListWidgetItem(("    " if heading_row is not None else "") + label)
            if builder is None:
                item.setFlags(Qt.NoItemFlags)
                heading_row = self.nav.count()
                self.groups[heading_row] = (label.upper(), [])
            else:
                self.page_rows[len(self.page_rows)] = self.nav.count()
                if heading_row is not None:
                    self.groups[heading_row][1].append(self.nav.count())
            self.nav.addItem(item)
        for row in self.groups:
            self.mark_group(row)
        side_layout.addWidget(brand)
        side_layout.addWidget(brand_sub)
        side_layout.addWidget(self.nav, 1)

        self.stack = QStackedWidget()
        in_settings = False
        for _label, builder in NAV:
            if builder is None:
                in_settings = True
                continue
            built = getattr(self, builder)()
            self.stack.addWidget(scrolled(built) if in_settings else built)
        row_pages = {row: index for index, row in self.page_rows.items()}
        self.nav.currentRowChanged.connect(
            lambda row: self.stack.setCurrentIndex(row_pages[row]) if row in row_pages else None)
        self.nav.currentRowChanged.connect(lambda _row: [self.mark_group(heading) for heading in self.groups])
        self.nav.setCurrentRow(0)
        self.apply_overrides()
        self.show_notes()

        outer.addWidget(side)
        outer.addWidget(self.stack, 1)
        self.setCentralWidget(root)

        status = QStatusBar()
        status.showMessage("Demo mode  |  no workbook opened  |  engine: demo (published CRE99 values)  |  "
                           "regime: Basel  |  preview: not completed, not continued after 1.3.7")
        self.setStatusBar(status)
        for i in range(min(len(SECTIONS), 9)):
            QShortcut(QKeySequence(f"Ctrl+{i + 1}"), self, activated=lambda i=i: self.show_page(i))

    # -- the user's saved settings (#871) ------------------------------------------------------------
    def store(self, section, value):
        """Keep a page's values in the user's settings and save them, once the current event is over."""
        if value is None:
            self.settings.pop(section, None)
        else:
            self.settings[section] = value
        if not self.save_pending:
            self.save_pending = True
            QTimer.singleShot(0, self.save_settings)

    def store_item(self, section, key, value):
        values = dict(self.settings.get(section, {}))
        values[key] = value
        self.store(section, values)

    def weekend_field(self, value):
        """The weekend mask of Run Settings (#892): a checkbox per day, Monday to Sunday, checked for a day of
        the weekend, saved as the workbook's number (Monday 1 to Sunday 64; 96 = Saturday and Sunday). The last
        open day cannot be checked: a weekend of every day would leave no business day. The last day of the
        weekend cannot be unchecked either: 0 means the default, 96, so no box would show what is saved
        (Codex on #893)."""
        try:
            mask = int(float(value)) or preview_support.WEEKEND_DEFAULT
        except (TypeError, ValueError):
            mask = preview_support.WEEKEND_DEFAULT
        box = QWidget()
        row = QHBoxLayout(box)
        row.setContentsMargins(0, 0, 0, 0)
        self.weekend_boxes = []
        for name, bit in zip(preview_support.DAY_NAMES, preview_support.WEEKEND_BITS):
            check = QCheckBox(name[:3])
            check.setChecked(bool(mask & bit))
            check.setToolTip(f"{name}: {bit} in the weekend mask")
            check.toggled.connect(lambda *_: self.weekend_changed())
            self.weekend_boxes.append(check)
            row.addWidget(check)
        row.addStretch(1)
        self.weekend_box = box
        self.weekend_mask = mask
        self.weekend_lock()
        return box

    def weekend_lock(self):
        """Keep one open day and one day of the weekend: with six days checked the seventh cannot be checked,
        and with one day checked it cannot be unchecked."""
        checked = sum(check.isChecked() for check in self.weekend_boxes)
        for check in self.weekend_boxes:
            check.setEnabled(checked > 1 if check.isChecked() else checked < 6)

    def weekend_changed(self):
        self.weekend_mask = sum(bit for check, bit in zip(self.weekend_boxes, preview_support.WEEKEND_BITS)
                                if check.isChecked())
        self.weekend_lock()
        self.store_item("run_settings", "WeekendMask", str(self.weekend_mask))
        if hasattr(self, "refresh_calendar"):
            self.refresh_calendar()

    def store_calendar(self):
        """Save the workbook's code of Params Calendar that Bank holidays and the named calendar make (#884)."""
        self.store_item("run_settings", "Calendar", preview_support.calendar_code(
            self.bank_holidays.currentData(), self.calendar_choice.currentText()))

    def save_settings(self):
        self.save_pending = False
        try:
            preview_support.save_settings(self.settings_file, self.settings)
        except (OSError, ValueError) as error:
            self.save_error = f"The settings could not be saved to {self.settings_file}: {error}"
        else:
            self.save_error = None
        self.show_notes()

    def notes_label(self):
        """A note, on a settings page, of the saved settings that were ignored or could not be saved."""
        label = QLabel()
        label.setObjectName("warn")
        label.setWordWrap(True)
        label.setVisible(False)
        self.note_labels.append(label)
        return label

    def show_notes(self):
        notes = []
        if self.load_notes:
            shown = "; ".join(self.load_notes[:4]) + ("; ..." if len(self.load_notes) > 4 else "")
            notes.append(f"Some saved settings in {self.settings_file} were ignored and the template's values "
                         f"apply to them: {shown}.")
        if self.save_error:
            notes.append(self.save_error)
        for label in self.note_labels:
            label.setText("\n".join(notes))
            label.setVisible(bool(notes))

    def apply_overrides(self):
        """Show the saved values of the regulatory parameters and factors over the template's: a value off
        the regulatory set makes the run WHAT-IF on the Dashboard and Calculation pages, from the start."""
        saved = {section: json.loads(json.dumps(self.settings.get(section, {})))
                 for section in ("parameters", "supervisory_factors")}
        for (model, row, column), (section, key, name) in self.cell_keys.items():
            value = saved[section].get(key)
            if name is not None:
                value = (value or {}).get(name)
            if value is not None:
                model.item(row, column).setText(value)

    def reset_all_settings(self):
        """Forget every saved setting and show the template's values: the window is built again."""
        answer = QMessageBox.question(self, "Reset all settings", "Reset every setting of the Settings pages "
                                      "to the template's values? Your saved settings are deleted.",
                                      QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if answer != QMessageBox.Yes:
            return
        self.settings = {}
        self.save_settings()
        fresh = MainWindow(self.settings_file)
        fresh.setGeometry(self.geometry())
        fresh.show_page(SECTIONS.index("Application"))
        fresh.show()
        WINDOWS.append(fresh)
        self.close()

    def show_page(self, index):
        """Show a page by its position in SECTIONS, selecting its row; a collapsed group opens for it."""
        row = self.page_rows[index]
        for heading, (_label, rows) in self.groups.items():
            if row in rows and heading in self.collapsed:
                self.toggle_group(heading)
        self.nav.setCurrentRow(row)

    def toggle_group(self, heading):
        """Collapse or expand the pages under a group heading; the page shown stays shown."""
        if heading in self.collapsed:
            self.collapsed.discard(heading)
        else:
            self.collapsed.add(heading)
        for row in self.groups[heading][1]:
            self.nav.setRowHidden(row, heading in self.collapsed)
        for row in self.groups:
            self.mark_group(row)

    def mark_group(self, heading):
        """The heading's text: an arrow for its state, and a dot when it hides the page shown."""
        label, rows = self.groups[heading]
        collapsed = heading in self.collapsed
        hides_current = collapsed and self.nav.currentRow() in rows
        arrow = "\u25B8" if collapsed else "\u25BE"
        self.nav.item(heading).setText(f"{arrow}  {label}" + ("  \u25CF" if hides_current else ""))

    # -- pages -----------------------------------------------------------------
    def dashboard(self):
        widget, layout = page("Dashboard", "Demo portfolio: the five worked examples of CRE99, one netting "
                              "set each. Figures are the published values, in USD.")
        row = QHBoxLayout()
        total = sum(ead_of(n["id"]) for n in DATA["netting_sets"])
        for value, label in ((fmt_amount(total), "Total EAD (USD)"),
                             (str(len(DATA["netting_sets"])), "Netting sets"),
                             (str(len(DATA["trades"])), "Trades"),
                             ("0", "Validation errors")):
            frame, inner = card()
            number = QLabel(value)
            number.setObjectName("kpi")
            caption = QLabel(label)
            caption.setObjectName("kpilabel")
            inner.addWidget(number)
            inner.addWidget(caption)
            row.addWidget(frame)
        layout.addLayout(row)

        lower = QHBoxLayout()
        frame, inner = card()
        inner.addWidget(heading("EAD by netting set"))
        inner.addWidget(BarChart([(n["id"], ead_of(n["id"])) for n in DATA["netting_sets"]]), 1)
        lower.addWidget(frame, 3)

        frame, inner = card()
        inner.addWidget(heading("Latest run"))
        form = Form()
        self.dash_run = QLabel("not run yet: open Calculation")
        form.addRow("Run:", self.dash_run)
        form.addRow("Engine:", QLabel("demo (published values)"))
        form.addRow("Regime:", QLabel("Basel (CRE52)"))
        self.dash_params = QLabel("REGULATORY")
        form.addRow("Parameter set:", self.dash_params)
        form.addRow("Input snapshot:", QLabel("demo-cre99 (21 trades)"))
        inner.addLayout(form)
        inner.addStretch(1)
        lower.addWidget(frame, 2)
        layout.addLayout(lower, 1)
        return widget

    def counterparties(self):
        widget, layout = page("Counterparties", "Who each netting set faces. The sector is the FINREP "
                              "counterparty sector, for reporting only (#674).")
        rows = [(c["id"], c["name"], c["sector"], SECTOR_NAMES[c["sector"]], ", ".join(c["netting_sets"]))
                for c in COUNTERPARTIES]
        view, _ = table(["ID", "Name", "Sector", "Sector name", "Netting sets"], rows)
        buttons = QHBoxLayout()
        for text in ("New counterparty", "Edit", "Import CSV"):
            buttons.addWidget(QPushButton(text))
        buttons.addStretch(1)
        layout.addLayout(buttons)
        layout.addWidget(view, 1)
        return widget

    def trades(self):
        widget, layout = page("Trades", "Trade inputs, validated on entry against the CSV contract. "
                              "Select a trade to see its fields.")
        bar = QHBoxLayout()
        search = QLineEdit()
        search.setPlaceholderText("Search trades (ID, description, risk factor)")
        asset = QComboBox()
        asset.addItems(["All asset classes", "interest_rate", "credit", "commodity"])
        bar.addWidget(search, 3)
        bar.addWidget(asset, 1)
        bar.addWidget(primary(QPushButton("New trade")))
        bar.addWidget(QPushButton("Import CSV"))
        layout.addLayout(bar)

        rows = [(t["id"], t["netting_set"], t["asset_class"], t["instrument"], t["direction"],
                 fmt_amount(t["notional_amount"]), fmt_amount(t["market_value_amount"]), t["maturity_date"],
                 t["description"]) for t in DATA["trades"]]
        view, model = table(["Trade", "Netting set", "Asset class", "Instrument", "Direction", "Notional",
                             "MtM", "Maturity", "Description"], rows, numeric=(5, 6))
        proxy = QSortFilterProxyModel()
        proxy.setSourceModel(model)
        proxy.setFilterCaseSensitivity(Qt.CaseInsensitive)
        proxy.setFilterKeyColumn(-1)
        view.setModel(proxy)
        view.setSortingEnabled(True)
        view.sortByColumn(0, Qt.AscendingOrder)
        search.textChanged.connect(proxy.setFilterFixedString)
        asset.currentTextChanged.connect(
            lambda text: proxy.setFilterFixedString("" if text.startswith("All") else text))

        split = QHBoxLayout()
        split.addWidget(view, 3)
        frame, inner = card()
        inner.addWidget(heading("Trade details"))
        self.trade_form = Form()
        inner.addLayout(self.trade_form)
        state = QLabel("Validation: VALID, no diagnostics")
        state.setObjectName("badge")
        inner.addWidget(state)
        inner.addStretch(1)
        frame.setMinimumWidth(300)
        split.addWidget(frame, 1)
        layout.addLayout(split, 1)

        def show(current, _previous=None):
            while self.trade_form.rowCount():
                self.trade_form.removeRow(0)
            if not current.isValid():
                return
            trade_id = proxy.index(current.row(), 0).data()
            trade = next(t for t in DATA["trades"] if t["id"] == trade_id)
            for key in ("id", "netting_set", "asset_class", "sub_class", "risk_factor", "instrument",
                        "direction", "option_type", "notional_amount", "market_value_amount", "maturity_date"):
                value = trade.get(key)
                if isinstance(value, (int, float)):
                    value = fmt_amount(value)
                self.trade_form.addRow(key.replace("_", " ").capitalize() + ":",
                                       QLabel("-" if value in (None, "") else str(value)))

        view.selectionModel().currentRowChanged.connect(show)
        view.selectRow(0)
        return widget

    def netting_sets(self):
        widget, layout = page("Netting Sets", "Margining, collateral and clearing terms of each netting "
                              "set. Collateral after haircuts, in the reporting currency.")
        rows = []
        for n in DATA["netting_sets"]:
            cp = counterparty_of(n["id"])
            count = sum(1 for t in DATA["trades"] if t["netting_set"] == n["id"])
            rows.append((n["id"], cp["name"] if cp else "", "Yes" if n["margined"] else "No",
                         fmt_amount(n["vm"]), fmt_amount(n["ic"]), fmt_amount(n["th"]), fmt_amount(n["mta"]),
                         n["mpor"] or "", count, n["description"]))
        view, _ = table(["Netting set", "Counterparty", "Margined", "VM", "IC", "Threshold", "MTA",
                         "Remargin days", "Trades", "Description"], rows, numeric=(3, 4, 5, 6, 7, 8))
        layout.addWidget(view, 1)
        return widget

    def calculation(self):
        widget, layout = page("Calculation", "Validate the inputs and run SA-CCR with the selected engine. "
                              "The window stays responsive; a run can be cancelled.")
        frame, inner = card()
        form = Form()
        self.engine = QComboBox()
        self.engine.addItems(["Demo: published CRE99 values", "Excel/VBA engine: not connected in this preview",
                              "Python engine: not built"])
        regime = QComboBox()
        regime.addItems(["Basel (CRE52)", "CRR (Articles 274-280f)"])
        date = date_edit(setting("AsOfDate")["value"])
        params = QComboBox()
        params.addItems(["REGULATORY"])
        self.params_choice = params
        for field in (self.engine, regime, date, params):
            field.setMaximumWidth(460)
        form.addRow("Engine:", self.engine)
        form.addRow("Regime:", regime)
        form.addRow("Valuation date:", date)
        form.addRow("Parameter set:", params)
        inner.addLayout(form)
        buttons = QHBoxLayout()
        validate = QPushButton("Validate inputs")
        self.run_button = primary(QPushButton("Run SA-CCR"))
        self.cancel_button = QPushButton("Cancel")
        self.cancel_button.setEnabled(False)
        buttons.addWidget(validate)
        buttons.addWidget(self.run_button)
        buttons.addWidget(self.cancel_button)
        buttons.addStretch(1)
        inner.addLayout(buttons)
        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setTextVisible(False)
        inner.addWidget(self.progress)
        layout.addWidget(frame)

        self.log = QListWidget()
        self.log.setObjectName("log")
        layout.addWidget(QLabel("Run log"))
        layout.addWidget(self.log, 1)

        self.steps = []
        self.timer = QTimer(self)
        self.timer.timeout.connect(self.step)
        self.run_button.clicked.connect(self.start_run)
        self.cancel_button.clicked.connect(self.cancel_run)
        validate.clicked.connect(lambda: self.log.addItem(
            f"{datetime.now():%H:%M:%S}  Validation: 5 netting sets, 21 trades, 0 errors, 0 warnings"))
        self.engine.currentIndexChanged.connect(
            lambda i: self.run_button.setEnabled(i == 0))
        return widget

    def start_run(self):
        self.log.clear()
        self.steps = [
            (10, "Snapshot of the inputs taken: 5 netting sets, 21 trades"),
            (25, "Validation: 0 errors, 0 warnings"),
            (45, "Engine: demo, returning the published CRE99 values"),
            (70, "Netting sets EX1 to EX5 calculated"),
            (90, "Results bound to the input snapshot"),
            (100, "Run complete: total EAD " + fmt_amount(sum(ead_of(n['id']) for n in DATA['netting_sets'])) + " USD"),
        ]
        self.progress.setValue(0)
        self.run_button.setEnabled(False)
        self.cancel_button.setEnabled(True)
        self.timer.start(350)

    def step(self):
        if not self.steps:
            self.timer.stop()
            self.cancel_button.setEnabled(False)
            self.run_button.setEnabled(True)
            self.last_run = datetime.now()
            text = f"{self.last_run:%Y-%m-%d %H:%M:%S}, completed"
            self.dash_run.setText(text)
            self.results_meta.setText(f"Run {text}  |  engine: demo  |  regime: Basel  |  parameters: "
                                      f"{self.param_state.text()}  |  inputs: demo-cre99")
            return
        value, text = self.steps.pop(0)
        self.progress.setValue(value)
        self.log.addItem(f"{datetime.now():%H:%M:%S}  {text}")

    def cancel_run(self):
        self.timer.stop()
        self.steps = []
        self.log.addItem(f"{datetime.now():%H:%M:%S}  Run cancelled: no results written")
        self.cancel_button.setEnabled(False)
        self.run_button.setEnabled(True)

    def results(self):
        widget, layout = page("Results", "What the engine returned, by netting set, with the rule and the "
                              "source of each figure. Nothing is recomputed in the interface.")
        self.results_meta = QLabel("No run yet: the figures below are the demo engine's.")
        self.results_meta.setObjectName("badge")
        layout.addWidget(self.results_meta, 0, Qt.AlignLeft)
        tree = QTreeWidget()
        tree.setHeaderLabels(["Netting set / quantity", "Value", "Rule", "Source"])
        for n in DATA["netting_sets"]:
            cp = counterparty_of(n["id"])
            ead = next(r for r in DATA["results"]
                       if r["netting_set"] == n["id"] and r["quantity"] == "exposure_value")
            top = QTreeWidgetItem([f"{n['id']}  ({cp['name'] if cp else ''}): EAD", fmt_amount(ead["value"]),
                                   ead["rule"], ead["locator"]])
            font = top.font(0)
            font.setBold(True)
            for c in range(4):
                top.setFont(c, font)
            top.setTextAlignment(1, Qt.AlignRight | Qt.AlignVCenter)
            items = [r for r in DATA["results"]
                     if r["netting_set"] == n["id"] and r["quantity"] != "exposure_value"]
            items.sort(key=lambda r: ORDER.index(r["quantity"]))
            for r in items:
                label = QUANTITY_LABELS.get(r["quantity"], r["quantity"])
                if r["trade"]:
                    label += f", trade {r['trade']}"
                child = QTreeWidgetItem([label, fmt_value(r), r["rule"], r["locator"]])
                child.setTextAlignment(1, Qt.AlignRight | Qt.AlignVCenter)
                top.addChild(child)
            tree.addTopLevelItem(top)
        tree.expandAll()
        tree.header().setSectionResizeMode(QHeaderView.ResizeToContents)
        layout.addWidget(tree, 1)
        note = QLabel("Only the quantities CRE99 prints are shown; the preview calculates nothing "
                      "and is connected to no engine.")
        note.setObjectName("subtitle")
        note.setWordWrap(True)
        layout.addWidget(note)
        return widget

    def reports(self):
        widget, layout = page("Reports", "Exports keep the run's identity: input snapshot, engine and "
                              "version, parameter set and timestamp.")
        for title, text in (("Results (CSV)", "One row per netting set and quantity, machine-readable."),
                            ("Evidence (CSV)", "The evidence record of the run, as the workbook exports it."),
                            ("Run report (PDF)", "Dashboard, results and diagnostics for review.")):
            frame, inner = card(QHBoxLayout)
            label = QLabel(f"<b>{title}</b><br><span style='color:{MUTED}'>{text}</span>")
            inner.addWidget(label, 1)
            button = QPushButton("Export...")
            button.clicked.connect(lambda _=False, t=title: QMessageBox.information(
                self, "Preview", f"{t}: export is not part of this preview."))
            inner.addWidget(button)
            layout.addWidget(frame)
        layout.addStretch(1)
        return widget

    def run_settings(self):
        widget, layout = page("Run Settings", "What you choose for a run: the reporting date, the currency and "
                              "the regime of the results, and how days are counted. The values of the "
                              "template's Params sheet until you change them; your changes are saved for you.")
        layout.addWidget(self.notes_label())
        frame, inner = card()
        inner.addWidget(heading("Run"))
        form = Form()
        form.setVerticalSpacing(6)
        for item in PARAMS["run_settings"]:
            code, value = item["code"], item["value"]
            if code == "AsOfDate":
                field = date_edit(value)
                self.run_date = field
            elif code == "ReportingCcy":
                # The currency list of the workbook's Lists sheet (#875), shown with names, saved as codes.
                field = QComboBox()
                for currency in PARAMS["currencies"]:
                    field.addItem(f"{currency['code']} - {currency['name']}", currency["code"])
                field.setCurrentIndex(max(field.findData(value), 0))
                field.currentIndexChanged.connect(lambda index, f=field, c=code: self.store_item(
                    "run_settings", c, f.itemData(index)))
            elif code == "Calendar":
                # Bank holidays (#877, #884): neutral names on the page; with the named calendar beside the
                # table it makes the workbook's code, which is saved (store_calendar).
                try:
                    chosen, self.initial_calendar = preview_support.split_calendar_code(str(value))
                except ValueError:
                    chosen, self.initial_calendar = "TABLE", preview_support.CALENDARS[0]
                field = QComboBox()
                for choice in preview_support.BANK_HOLIDAYS:
                    field.addItem(choice, choice)
                field.setCurrentIndex(max(field.findData(chosen), 0))
                field.currentIndexChanged.connect(lambda *_: self.store_calendar())
                self.bank_holidays = field
            elif code == "WeekendMask":
                field = self.weekend_field(value)
            else:
                field = QComboBox()
                field.addItems(item.get("choices", [fmt_param(value)]))
                field.setCurrentText(fmt_param(value))
                field.currentTextChanged.connect(lambda text, c=code: self.store_item("run_settings", c, text))
            if code == "AsOfDate":
                field.dateChanged.connect(lambda day, c=code: self.store_item(
                    "run_settings", c, day.toString("yyyy-MM-dd")))
            if code != "WeekendMask":
                field.setMaximumWidth(260)
            field.setToolTip(f"{code}: {item['reference'] or item['description']}")
            box = with_note(field, RUN_NOTES.get(code, item["description"])) if code != "YearConvention" else \
                with_note(field, preview_support.year_convention_note(field.currentText(), item["description"]))
            if code == "YearConvention":
                # ACTUAL says which convention it is beside the field, as F26 of Params does (#885).
                note = box.findChild(QLabel)
                field.currentTextChanged.connect(lambda text, n=note, d=item["description"]: n.setText(
                    preview_support.year_convention_note(text, d)))
            form.addRow(RUN_LABELS[code] + ":", box)
        inner.addLayout(form)
        layout.addWidget(frame)

        panels = Responsive(breakpoint=980)
        frame, inner = card()
        inner.addWidget(heading("Table of closing days"))
        view, model = table(["Date", "Description"], [(day["date"], day["description"])
                                                      for day in PARAMS["holidays"]])
        for row in range(model.rowCount()):
            for column in (0, 1):
                model.item(row, column).setEditable(True)
        view.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed
                             | QAbstractItemView.AnyKeyPressed)
        view.verticalHeader().setDefaultSectionSize(QFontMetrics(ui_font()).height() + 16)
        fit_column(view, 0, ["2026-12-31"], extra=date_column_extra())

        def dates():
            return [model.item(row, 0).text() for row in range(model.rowCount())]

        def days():
            return [{"date": model.item(row, 0).text(), "description": model.item(row, 1).text()}
                    for row in range(model.rowCount())]

        def accept(row, text):
            refused = preview_support.duplicate_closing_day(dates(), row, text)
            if refused:
                QTimer.singleShot(0, lambda: QMessageBox.information(self, "Closing days", refused))
            return refused is None

        def sort_days():
            current = view.currentIndex()
            day = model.item(current.row(), 0).text() if current.isValid() else None
            model.sort(0)
            if day in dates():
                view.selectRow(dates().index(day))

        view.setItemDelegateForColumn(0, DateDelegate(view, accept, sort_days))
        empty = QLabel("No closing day: with Bank holidays TABLE every day counts; CALENDAR counts the days "
                       "the calendar on the right does not close.")
        empty.setObjectName("note")
        empty.setWordWrap(True)
        buttons = QHBoxLayout()
        add = primary(QPushButton("Add closing day"))
        remove = QPushButton("Remove")
        remove_all = QPushButton("Remove all")
        reset = QPushButton("Reset to template")
        reset.setToolTip("Replace the closing days with those of the workbook template.")
        import_csv = QPushButton("Import CSV...")
        import_csv.setToolTip("Read the closing days of a CSV file (date;description), to replace the table "
                              "or add to it.")
        export_csv = QPushButton("Export CSV...")
        export_csv.setToolTip("Write the table to a CSV file (date;description, UTF-8), which Excel opens.")
        for button in (add, remove, remove_all):
            buttons.addWidget(button)
        buttons.addStretch(1)
        files = QHBoxLayout()
        for button in (import_csv, export_csv):
            files.addWidget(button)
        files.addStretch(1)
        files.addWidget(reset)

        marked = QLabel()
        marked.setObjectName("note")
        marked.setWordWrap(True)
        table_unused = QLabel()
        table_unused.setObjectName("warn")
        table_unused.setWordWrap(True)

        def mark_table():
            # The table counts only with Bank holidays TABLE and CALENDAR+TABLE (#884); it is kept otherwise.
            chosen = self.bank_holidays.currentData()
            table_unused.setText(f"Not used: with Bank holidays {chosen} the table is ignored. It is kept, and "
                                 "counts again with TABLE or CALENDAR+TABLE.")
            table_unused.setVisible(chosen not in preview_support.READS_TABLE)
            empty.setVisible(model.rowCount() == 0 and chosen in preview_support.READS_TABLE)
            # With CALENDAR+TABLE, a day of the table that the calendar already closes is marked, not refused.
            both = chosen == "CALENDAR+TABLE"
            calendar = self.calendar_choice.currentText()
            count = 0
            model.blockSignals(True)
            for row in range(model.rowCount()):
                closed = both and preview_support.calendar_closes(model.item(row, 0).text(), calendar,
                                                                  self.weekend_mask)
                count += closed
                for column in (0, 1):
                    item = model.item(row, column)
                    item.setBackground(QBrush(QColor("#FFF4E5")) if closed else QBrush())
                    item.setToolTip(f"{calendar} or the weekend closes this day too: it counts once." if closed else "")
            model.blockSignals(False)
            view.viewport().update()
            marked.setText(f"{count} {'day' if count == 1 else 'days'} of the table also closed by the calendar "
                           "(marked): each counts once." if count else "")
            marked.setVisible(bool(count))

        def refresh():
            empty.setVisible(model.rowCount() == 0)
            remove.setEnabled(model.rowCount() > 0)
            remove_all.setEnabled(model.rowCount() > 0)
            mark_table()

        replacing = [False]

        def changed(*_args):
            if replacing[0]:
                return
            refresh()
            self.store("closing_days", days())

        def replace_days(new_days):
            # Every row at once (#882): the view sees each row, the settings are saved once at the end.
            # Blocking the model's signals instead left the view on the old rows after Copy to table.
            replacing[0] = True
            try:
                model.removeRows(0, model.rowCount())
                for day in new_days:
                    model.appendRow([QStandardItem(day["date"]), QStandardItem(day["description"])])
            finally:
                replacing[0] = False
            view.scrollToTop()
            changed()

        def add_day(edit=True):
            day = preview_support.next_closing_day(dates(), self.run_date.date().toString("yyyy-MM-dd"))
            if not accept(-1, day):
                return
            model.appendRow([QStandardItem(day), QStandardItem("New closing day")])
            model.sort(0)
            row = dates().index(day)
            view.selectRow(row)
            view.scrollTo(model.index(row, 0))
            if edit:
                view.edit(model.index(row, 1))

        def remove_day():
            rows = sorted({index.row() for index in view.selectionModel().selectedRows()}, reverse=True)
            for row in rows:
                model.removeRow(row)

        def confirm(question):
            return QMessageBox.question(self, "Closing days", question, QMessageBox.Yes | QMessageBox.No,
                                        QMessageBox.No) == QMessageBox.Yes

        def remove_every_day():
            if confirm(f"Remove all {model.rowCount()} closing days? They are removed from the saved list too."):
                model.removeRows(0, model.rowCount())

        def reset_days():
            # The template's own days: PARAMS holds the saved ones once the user has changed them (Codex on #879).
            template = preview_support.clean_closing_days(TEMPLATE["holidays"])
            if confirm(f"Replace the {model.rowCount()} closing days with the template's {len(template)}?"):
                replace_days(template)

        def csv_folder():
            return self.csv_folder or QStandardPaths.writableLocation(QStandardPaths.DocumentsLocation)

        def import_days():
            name, _ = QFileDialog.getOpenFileName(self, "Import closing days", csv_folder(),
                                                  "CSV files (*.csv);;All files (*)")
            if not name:
                return
            self.csv_folder = str(Path(name).parent)
            try:
                imported = preview_support.read_closing_days_csv(Path(name).read_bytes())
            except (OSError, ValueError) as error:
                QMessageBox.warning(self, "Import closing days",
                                    f"{Path(name).name} was not imported, nothing changed:\n\n{error}")
                return
            box = QMessageBox(QMessageBox.Question, "Import closing days",
                              f"{Path(name).name} holds {len(imported)} closing days. Replace the "
                              f"{model.rowCount()} days of the table, or add them to it? Added days already "
                              "in the table keep their own description.", parent=self)
            replace = box.addButton("Replace", QMessageBox.AcceptRole)
            add_to = box.addButton("Add to table", QMessageBox.AcceptRole)
            box.addButton(QMessageBox.Cancel)
            box.setDefaultButton(QMessageBox.Cancel)
            box.exec()
            if box.clickedButton() is replace:
                replace_days(imported)
            elif box.clickedButton() is add_to:
                replace_days(preview_support.merge_closing_days(days(), imported))

        def export_days():
            try:
                data = preview_support.closing_days_csv(days())
            except ValueError as error:
                QMessageBox.warning(self, "Export closing days", f"Nothing was written: {error}.")
                return
            suggested = str(Path(csv_folder()) / "closing_days.csv")
            name, _ = QFileDialog.getSaveFileName(self, "Export closing days", suggested,
                                                  "CSV files (*.csv);;All files (*)")
            if not name:
                return
            self.csv_folder = str(Path(name).parent)
            try:
                Path(name).write_bytes(data)
            except OSError as error:
                QMessageBox.warning(self, "Export closing days", f"{Path(name).name} was not written: {error}")

        model.itemChanged.connect(changed)
        model.rowsInserted.connect(changed)
        model.rowsRemoved.connect(changed)
        add.clicked.connect(lambda: add_day())
        remove.clicked.connect(remove_day)
        remove_all.clicked.connect(remove_every_day)
        reset.clicked.connect(reset_days)
        import_csv.clicked.connect(import_days)
        export_csv.clicked.connect(export_days)
        self.csv_folder = ""
        self.closing_view, self.closing_model, self.add_closing_day = view, model, add_day
        self.replace_closing_days = replace_days
        inner.addLayout(buttons)
        inner.addLayout(files)
        inner.addWidget(table_unused)
        inner.addWidget(empty)
        inner.addWidget(marked)
        inner.addWidget(view, 1)
        panels.add(frame)

        def copy_to_table():
            shown = self.calendar_days
            if not shown or not confirm(f"Copy the {len(shown)} closing days of {self.calendar_choice.currentText()} "
                                        "into the table? Days already in the table are kept once, with their "
                                        "own description."):
                return
            replace_days(preview_support.merge_closing_days(days(), shown))

        panels.add(self.calendar_panel(copy_to_table, mark_table))
        refresh()
        layout.addWidget(panels, 1)
        return widget

    def calendar_panel(self, copy_to_table, mark_table):
        """The Calendar panel of Run Settings (#877): a named calendar and its closing days from the
        reporting date for 50 years, read-only, by the rule of tools/business_calendar.py."""
        frame, inner = card()
        inner.addWidget(heading("Calendar"))
        bar = QHBoxLayout()
        bar.addWidget(QLabel("Calendar:"))
        self.calendar_choice = QComboBox()
        self.calendar_choice.addItems(list(preview_support.CALENDARS))
        self.calendar_choice.setCurrentText(getattr(self, "initial_calendar", preview_support.CALENDARS[0]))
        self.calendar_choice.setToolTip("The named calendar of Bank holidays CALENDAR and CALENDAR+TABLE: "
                                        "TARGET, the EUR payment system's holidays, or WEEKENDS, no holiday; both "
                                        "close on the days of the Weekend above.")
        bar.addWidget(self.calendar_choice)
        bar.addStretch(1)
        copy = primary(QPushButton("Copy to table"))
        copy.setToolTip("Add these closing days to the table on the left, to edit them there.")
        bar.addWidget(copy)
        inner.addLayout(bar)
        unused = QLabel()
        unused.setObjectName("warn")
        unused.setWordWrap(True)
        summary = QLabel()
        summary.setObjectName("note")
        summary.setWordWrap(True)
        view, model = table(["Date", "Description", "Weekday"], [])
        fit_column(view, 0, ["2026-12-31"])
        rule = QLabel()
        rule.setObjectName("note")
        rule.setWordWrap(True)
        inner.addWidget(unused)
        inner.addWidget(summary)
        inner.addWidget(view, 1)
        inner.addWidget(rule)

        def fill():
            start = self.run_date.date().toString("yyyy-MM-dd")
            calendar = self.calendar_choice.currentText()
            self.calendar_days = preview_support.calendar_days(start, calendar, weekend=self.weekend_mask)
            model.removeRows(0, model.rowCount())
            grey = QBrush(QColor("#9AA6B6"))
            for day in self.calendar_days:
                items = [QStandardItem(day[key]) for key in ("date", "description", "weekday")]
                for item in items:
                    item.setEditable(False)
                    if day["weekend"]:
                        item.setForeground(grey)
                model.appendRow(items)
            years = preview_support.CALENDAR_YEARS
            names = preview_support.weekend_names(self.weekend_mask)
            last = self.calendar_days[-1]["date"] if self.calendar_days else start
            if calendar == preview_support.WEEKENDS:
                # The days of the weekend, listed as TARGET's holidays are (decision of 2026-12-01).
                summary.setText(f"{len(self.calendar_days):,} closing days from {start} to {last} ({years} years): "
                                f"every {names.replace(', ', ' and ')}.")
                rule.setText(f"WEEKENDS closes on the days of the Weekend above ({names}) and no holiday, in "
                             "every year, with no first year. With Bank holidays CALENDAR+TABLE, enter the bank's "
                             "own holidays in the table.")
            else:
                weekend = sum(day["weekend"] for day in self.calendar_days)
                summary.setText(f"{len(self.calendar_days)} closing days from {start} to {last} "
                                f"({years} years), {weekend} of them on a weekend day ({names}).")
                rule.setText("The TARGET rule holds from 1999 (1 January, Good Friday, Easter Monday, 1 May, 25 "
                             "and 26 December); later years assume it does not change. A holiday on a day of the "
                             "weekend is grey: weekends are never counted, so it changes no count.")
            used()

        def used():
            chosen = self.bank_holidays.currentData()
            active = chosen in preview_support.READS_CALENDAR
            unused.setText(f"Not used: with Bank holidays {chosen} "
                           + ("every day counts." if chosen == preview_support.NO_HOLIDAYS
                              else "only the table of closing days counts."))
            unused.setVisible(not active)
            for widget in (self.calendar_choice, view, summary, rule):
                widget.setEnabled(active)
            copy.setEnabled(active and bool(self.calendar_days) and
                            self.calendar_choice.currentText() != preview_support.WEEKENDS)
            # The weekend counts only on a calendar of business days (#892).
            self.weekend_box.setEnabled(active)
            if active:
                self.weekend_lock()
            view.setStyleSheet("" if active else "QTableView { color: #9AA6B6; }")
            mark_table()

        def calendar_changed():
            fill()
            self.store_calendar()

        self.run_date.dateChanged.connect(lambda *_: fill())
        self.calendar_choice.currentIndexChanged.connect(lambda *_: calendar_changed())
        self.bank_holidays.currentIndexChanged.connect(lambda *_: used())
        copy.clicked.connect(copy_to_table)
        self.calendar_days = []
        self.calendar_view = view
        self.refresh_calendar = fill
        fill()
        return frame

    def supervisory_parameters(self):
        widget, layout = page("Supervisory Parameters", "The regulatory parameters of CRE52 and CRR and the "
                              "supervisory-factor table, as the template holds them. Read-only: Edit makes "
                              "them editable, and a value other than the regulatory one makes a run WHAT-IF, "
                              "as in the workbook.")
        bar = QHBoxLayout()
        self.edit_toggle = QPushButton("Edit")
        self.edit_toggle.setCheckable(True)
        restore = QPushButton("Restore regulatory values")
        self.param_state = QLabel("REGULATORY")
        self.param_state.setObjectName("regulatory")
        bar.addWidget(self.edit_toggle)
        bar.addWidget(restore)
        bar.addStretch(1)
        bar.addWidget(QLabel("Parameter set:"))
        bar.addWidget(self.param_state)
        layout.addLayout(bar)
        self.whatif = QLabel()
        self.whatif.setObjectName("whatif")
        self.whatif.setWordWrap(True)
        self.whatif.setVisible(False)
        layout.addWidget(self.whatif)

        # The regulatory values of each editable cell: (model, row, column) -> (label, template value).
        self.regulatory = {}
        # The place of each of those cells in the user's settings: (section, code or key, factor or None).
        self.cell_keys = {}
        rows = [(p["code"], p["description"], fmt_param(p["value"]), p["reference"]) for p in PARAMS["parameters"]]
        param_view, self.param_model = table(["Code", "Description", "Value", "Reference"], rows, numeric=(2,))
        for row, item in enumerate(PARAMS["parameters"]):
            self.regulatory[(self.param_model, row, 2)] = (item["code"], item["value"])
            self.cell_keys[(self.param_model, row, 2)] = ("parameters", item["code"], None)
        sf_columns = ("key", "asset_class", "category", "factor", "correlation", "option_volatility",
                      "commodity_hedging_set", "regimes", "reference")
        sf_rows = [tuple(fmt_param(entry[column]) for column in sf_columns) for entry in PARAMS["sf_table"]]
        sf_view, self.sf_model = table(["Key", "Class", "Category", "Factor", "Correlation", "Option vol",
                                        "Commodity set", "Regimes", "Reference"], sf_rows, numeric=(3, 4, 5))
        for row, entry in enumerate(PARAMS["sf_table"]):
            for column, name in ((3, "factor"), (4, "correlation"), (5, "option_volatility")):
                if entry[name] is not None:
                    self.regulatory[(self.sf_model, row, column)] = (f"{entry['key']} {name.replace('_', ' ')}",
                                                                     entry[name])
                    self.cell_keys[(self.sf_model, row, column)] = ("supervisory_factors", entry["key"], name)
        fit_column(param_view, 0, [p["code"] for p in PARAMS["parameters"]])
        fit_column(sf_view, 0, [entry["key"] for entry in PARAMS["sf_table"]])
        for view in (param_view, sf_view):
            view.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed
                                 | QAbstractItemView.AnyKeyPressed)
        tabs = QTabWidget()
        tabs.addTab(param_view, f"Parameters ({len(rows)})")
        tabs.addTab(sf_view, f"Supervisory factors ({len(sf_rows)})")
        layout.addWidget(tabs, 1)

        def set_editable(on):
            for model, row, column in self.regulatory:
                cell = model.item(row, column)
                cell.setEditable(on)
                cell.setBackground(QColor("#FFFBE6") if on else QColor(CARD))
            self.edit_toggle.setText("Editing" if on else "Edit")

        def restore_values():
            for (model, row, column), (_label, value) in self.regulatory.items():
                model.item(row, column).setText(fmt_param(value))

        self.edit_toggle.toggled.connect(set_editable)
        restore.clicked.connect(restore_values)
        self.param_model.itemChanged.connect(self.parameters_changed)
        self.sf_model.itemChanged.connect(self.parameters_changed)
        return widget

    def parameters_changed(self, _item=None):
        """Mark the run WHAT-IF when a value differs from the regulatory set, as the workbook does."""
        changed = []
        for (model, row, column), (label, value) in self.regulatory.items():
            text = model.item(row, column).text()
            if not same_param(text, value):
                changed.append(f"{label} {text or '(blank)'} (regulatory {fmt_param(value)})")
        whatif = bool(changed)
        shown = "; ".join(changed[:4]) + ("; ..." if len(changed) > 4 else "")
        self.whatif.setText(f"WHAT-IF: {len(changed)} value(s) differ from the regulatory set: {shown}. A run "
                            "with them is WHAT-IF, never REGULATORY; Restore regulatory values undoes them.")
        self.whatif.setVisible(whatif)
        state = "WHAT-IF" if whatif else "REGULATORY"
        self.param_state.setText(state)
        self.param_state.setObjectName("whatif" if whatif else "regulatory")
        self.param_state.style().unpolish(self.param_state)
        self.param_state.style().polish(self.param_state)
        self.dash_params.setText(state)
        self.params_choice.setItemText(0, state)
        # The values off the regulatory set are the user's overrides: saved, and cleared by Restore.
        overrides = {"parameters": {}, "supervisory_factors": {}}
        for (model, row, column), (section, key, name) in self.cell_keys.items():
            text = model.item(row, column).text().strip()
            if not same_param(text, self.regulatory[(model, row, column)][1]):
                if name is None:
                    overrides[section][key] = text
                else:
                    overrides[section].setdefault(key, {})[name] = text
        for section, values in overrides.items():
            if values != self.settings.get(section, {}):
                self.store(section, values or None)

    def fx_rates(self):
        reporting = setting("ReportingCcy")["value"]
        widget, layout = page("FX Rates", f"Units of each currency per 1 {reporting}, quoted as the market "
                              "does. The template's rates are per 1 EUR; the preview does not rebase them to "
                              "another reporting currency. The values of the template until you change them; "
                              "your changes are saved for you.")
        layout.addWidget(self.notes_label())
        frame, inner = card(QHBoxLayout)
        form = Form()
        source = QComboBox()
        source.addItems(list(preview_support.FX_SOURCES))
        source.setCurrentText(PARAMS["fx_source"] or "Closing price")
        price_date = date_edit(PARAMS["fx_price_date"] or setting("AsOfDate")["value"])
        for field in (source, price_date):
            field.setMaximumWidth(220)
        form.addRow("Source:", source)
        form.addRow("Price date:", price_date)
        inner.addLayout(form, 1)
        download = primary(QPushButton("Download ECB rates"))
        download.setEnabled(False)
        download.setToolTip("The preview makes no network call. In the workbook, Download prices on "
                            "Params fetches the rates of the source chosen beside it (#745).")
        inner.addWidget(download, 0, Qt.AlignTop)
        layout.addWidget(frame)

        # Each row is its currency pair (#887, 2026-12-01): the reporting currency over the code, as
        # column F of Params shows it, and the rate is the market quote of that pair. Typing EUR/XYZ or XYZ
        # gives the code XYZ; the rate column is named after the source of the rates.
        rows = [(preview_support.fx_pair(reporting, row["code"]), row["description"],
                 fmt_param(row["units_per_reporting_ccy"])) for row in PARAMS["fx_table"]]
        view, model = table(["Currency Pair", "Description", preview_support.fx_rate_header(source.currentText())],
                            rows, numeric=(2,))
        view.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed
                             | QAbstractItemView.AnyKeyPressed)
        fit_column(view, 0, ["Currency Pair", "WWW/WWW"])
        header = view.horizontalHeader()
        header.setStretchLastSection(False)
        header.setSectionResizeMode(1, QHeaderView.Stretch)
        header.setSectionResizeMode(2, QHeaderView.Fixed)
        view.setColumnWidth(2, QFontMetrics(ui_font()).horizontalAdvance("Units per 1 WWW") + 40)
        model.horizontalHeaderItem(2).setToolTip(f"Units of the currency per 1 {reporting}")
        for row, entry in enumerate(PARAMS["fx_table"]):
            model.item(row, 0).setEditable(entry["code"] != reporting)
            if entry["code"] != reporting:
                model.item(row, 2).setEditable(True)

        def add_currency():
            items = [QStandardItem(""), QStandardItem(""), QStandardItem("")]
            for item in items:
                item.setEditable(True)
            model.appendRow(items)

        def pair_follows_code(item):
            # The pair is shown in full whatever was typed: XYZ becomes EUR/XYZ.
            if item.column() == 0:
                shown = preview_support.fx_pair(reporting, preview_support.fx_code(item.text()))
                if item.text() != shown:
                    item.setText(shown)

        def rate_header(text):
            model.horizontalHeaderItem(2).setText(preview_support.fx_rate_header(text))

        buttons = QHBoxLayout()
        add = primary(QPushButton("Add currency"))
        add.clicked.connect(add_currency)
        buttons.addWidget(add)
        buttons.addStretch(1)
        count = QLabel(f"{len(rows)} currencies")
        count.setObjectName("note")
        buttons.addWidget(count)
        layout.addLayout(buttons)
        layout.addWidget(view, 1)

        def store_fx(*_args):
            rows = [[model.item(row, column) for column in range(3)] for row in range(model.rowCount())]
            rates = [{"code": preview_support.fx_code(pair.text()), "description": description.text(),
                      "units_per_reporting_ccy": units.text().strip()}
                     for pair, description, units in rows if pair is not None and preview_support.fx_code(pair.text())]
            count.setText(f"{model.rowCount()} currencies")
            self.store("fx", {"source": source.currentText(),
                              "price_date": price_date.date().toString("yyyy-MM-dd"), "rates": rates})

        # A new currency is saved once it has a code (an item change), not as an empty row.
        source.currentTextChanged.connect(rate_header)
        source.currentTextChanged.connect(store_fx)
        price_date.dateChanged.connect(store_fx)
        model.itemChanged.connect(pair_follows_code)
        model.itemChanged.connect(store_fx)
        model.rowsRemoved.connect(store_fx)
        return widget

    def application(self):
        widget, layout = page("Application", "Local settings of this installation. The preview keeps them but "
                              "applies none: the window does not change.")
        frame, inner = card()
        form = Form()
        saved = self.settings.get("application", {})
        theme = QComboBox()
        theme.addItems(list(preview_support.THEMES))
        theme.setCurrentText(saved.get("theme", "Light"))
        units = QComboBox()
        units.addItems(list(preview_support.AMOUNT_UNITS))
        units.setCurrentText(saved.get("units", "Units"))
        folder = QLineEdit(saved.get("data_folder", r"%USERPROFILE%\Documents\K-SACCR"))
        theme.currentTextChanged.connect(lambda text: self.store_item("application", "theme", text))
        units.currentTextChanged.connect(lambda text: self.store_item("application", "units", text))
        folder.editingFinished.connect(
            lambda: self.store_item("application", "data_folder", folder.text()) if folder.text().strip() else None)
        engine = QLineEdit("Excel/VBA engine: not connected in this preview")
        engine.setReadOnly(True)
        form.addRow("Theme:", theme)
        form.addRow("Amounts shown in:", units)
        form.addRow("Data folder:", folder)
        form.addRow("Engine workbook:", engine)
        inner.addLayout(form)
        layout.addWidget(frame)
        layout.insertWidget(2, self.notes_label())
        frame, inner = card()
        inner.addWidget(heading("Saved settings"))
        where = QLabel(f"The values of the Settings pages are saved for this user, outside the repository, at "
                       f"every change, and come back at the next start: {self.settings_file}. The template's "
                       "values apply to anything not saved.")
        where.setObjectName("note")
        where.setWordWrap(True)
        where.setTextInteractionFlags(Qt.TextSelectableByMouse)
        inner.addWidget(where)
        reset = QPushButton("Reset all settings to template")
        reset.clicked.connect(self.reset_all_settings)
        inner.addWidget(reset, 0, Qt.AlignLeft)
        layout.addWidget(frame)
        warn = QLabel("Preview: no data leaves this computer, and the figures are the published CRE99 values, "
                      "not a calculation.")
        warn.setObjectName("warn")
        warn.setWordWrap(True)
        layout.addWidget(warn)
        layout.addStretch(1)
        return widget


def main():
    parser = argparse.ArgumentParser(description="K-SACCR desktop preview (demo data only)")
    parser.add_argument("--screenshots", metavar="FOLDER", help="save one PNG per page and exit")
    parser.add_argument("--size", metavar="WxH", help="window size for --screenshots, such as 1100x700")
    parser.add_argument("--settings", metavar="FILE", help="the user's settings file (default: "
                        f"{preview_support.SETTINGS_NAME} in the user's K-SACCR application-data folder)")
    args = parser.parse_args()
    app = QApplication(sys.argv)
    app.setApplicationName("K-SACCR")
    app.setStyleSheet(STYLE + input_style())
    if args.settings:
        settings_file = Path(args.settings)
    elif args.screenshots:
        # The screenshots change settings: they use a fresh file of their own, never the user's.
        settings_file = Path(args.screenshots) / preview_support.SETTINGS_NAME
        settings_file.unlink(missing_ok=True)
    else:
        settings_file = Path(QStandardPaths.writableLocation(QStandardPaths.AppDataLocation)) / \
            preview_support.SETTINGS_NAME
    window = MainWindow(settings_file)
    if args.size:
        width, height = (int(part) for part in args.size.lower().split("x"))
        window.resize(width, height)
    window.show()
    if args.screenshots:
        folder = Path(args.screenshots)
        folder.mkdir(parents=True, exist_ok=True)

        def shoot():
            window.start_run()
            while window.timer.isActive() or window.steps:
                app.processEvents()
                time.sleep(0.05)
            app.processEvents()
            for i, name in enumerate(SECTIONS):
                window.show_page(i)
                app.processEvents()
                window.grab().save(str(folder / f"{i + 1:02d}-{name.lower().replace(' ', '-')}.png"))
            # The supervisory parameters in edit mode, with a value off the regulatory set (WHAT-IF).
            window.show_page(SECTIONS.index("Supervisory Parameters"))
            window.edit_toggle.setChecked(True)
            window.param_model.item(0, 2).setText("1.5")
            app.processEvents()
            window.grab().save(str(folder / f"{len(SECTIONS) + 1:02d}-supervisory-parameters-what-if.png"))
            # The Settings group collapsed while one of its pages is shown: the heading is marked.
            settings_heading = next(iter(window.groups))
            window.show_page(SECTIONS.index("Run Settings"))
            window.toggle_group(settings_heading)
            app.processEvents()
            window.grab().save(str(folder / f"{len(SECTIONS) + 2:02d}-settings-collapsed.png"))
            window.toggle_group(settings_heading)
            # The date picker of the reporting date, as its popup shows it.
            calendar = style_calendar(QCalendarWidget())
            calendar.setSelectedDate(window.run_date.date())
            calendar.resize(calendar.minimumSize())
            calendar.show()
            app.processEvents()
            calendar.grab().save(str(folder / f"{len(SECTIONS) + 3:02d}-date-picker.png"))
            calendar.close()
            # The closing days with four rows added, and the date editor of one of them open and changed
            # through the delegate, as a double-click and a day picked in the popup do.
            window.show_page(SECTIONS.index("Run Settings"))
            for _ in range(4):
                window.add_closing_day(edit=False)
            view, model = window.closing_view, window.closing_model
            scroll = window.stack.currentWidget()
            if isinstance(scroll, QScrollArea):
                scroll.verticalScrollBar().setValue(scroll.verticalScrollBar().maximum())
            index = model.index(1, 0)
            view.setCurrentIndex(index)
            view.edit(index)
            app.processEvents()
            editor = view.indexWidget(index) or view.findChild(QDateEdit)
            editor.setDate(QDate.fromString(model.item(3, 0).text(), "yyyy-MM-dd").addDays(7))
            app.processEvents()
            window.grab().save(str(folder / f"{len(SECTIONS) + 4:02d}-closing-days-editor.png"))
            view.itemDelegateForColumn(0).finish(editor)
            app.processEvents()
            app.processEvents()
            window.grab().save(str(folder / f"{len(SECTIONS) + 5:02d}-closing-days-sorted.png"))
            print("closing days:", [model.item(r, 0).text() for r in range(model.rowCount())])
            # Bank holidays CALENDAR+TABLE with a day of the table that TARGET closes too: it is marked (#877).
            window.bank_holidays.setCurrentIndex(window.bank_holidays.findData("CALENDAR+TABLE"))
            model.item(0, 0).setText("2026-12-25")
            model.sort(0)
            app.processEvents()
            window.grab().save(str(folder / f"{len(SECTIONS) + 6:02d}-calendar-and-table.png"))
            app.quit()

        QTimer.singleShot(300, shoot)
    sys.exit(app.exec())


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as error:  # noqa: BLE001 - reported to the user, then the preview stops
        startup_failed("The desktop preview stopped", error)
        sys.exit(1)
