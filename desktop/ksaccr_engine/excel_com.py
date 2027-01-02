"""The real Excel host of the Excel/VBA engine: COM through pywin32, on Windows only (#696).

This is the only module of the desktop application that touches COM; ``win_process`` makes the
Windows process calls. It is imported only when a run starts, so the rest of the application and its tests need neither
Windows nor pywin32. It follows docs/desktop/ARCHITECTURE.md section 4: its own Excel instance
(``DispatchEx``), invisible, never another workbook, and a process that is ended when it does not
exit. It cannot be run without Windows and Excel, so tools/test_desktop_engine.py tests the adapter
through a fake host; the real host is checked on a Windows host with Excel (docs/desktop/ENGINE.md).
"""
from __future__ import annotations

import importlib
import platform
from pathlib import Path
from typing import Any, Sequence

from .contract import Availability
from .excel_engine import MACRO_SESSION_LOW, HostError

MSO_AUTOMATION_SECURITY_LOW = 1      # macros on, for this Excel session only; the Trust Center is untouched
MSO_AUTOMATION_SECURITY_BY_UI = 2    # follow the Trust Center setting
AUTO_OPEN_MACRO = "M_Main.Auto_Open"

# HRESULTs of a server that is gone: RPC server unavailable, RPC call failed, disconnected object.
_SERVER_GONE = {-2147023174, -2147023170, -2147417848, -2147417836}


def _is_com_error(exc: BaseException) -> bool:
    return type(exc).__name__ == "com_error"


def _classify(exc: BaseException) -> HostError:
    text = str(exc)
    lowered = text.lower()
    hresult = getattr(exc, "hresult", None)
    if ("cannot run the macro" in lowered or "macros may be disabled" in lowered
            or "all macros may be" in lowered or "xlm" in lowered and "disabled" in lowered):
        return HostError("macros-disabled", text)
    if hresult in _SERVER_GONE:
        return HostError("killed", text)
    return HostError("other", text)


class ComExcelFactory:
    """Creates the dedicated Excel host, and says whether this machine can run one."""

    def availability(self) -> Availability:
        if platform.system() != "Windows":
            return Availability(False, "The Excel/VBA engine runs on Windows with Microsoft Excel installed.")
        try:
            importlib.import_module("win32com.client")
        except ImportError:
            return Availability(False, "The Python package pywin32 is not installed: in the checkout's folder "
                                       "run `.venv\\Scripts\\python.exe -m pip install pywin32`.")
        return Availability(True)

    def create(self) -> "ComExcelHost":
        return ComExcelHost()


class ComExcelHost:
    """One dedicated, invisible Excel instance and the one workbook it opens."""

    def __init__(self) -> None:
        self._app: Any = None
        self._book: Any = None
        self._pid: int | None = None
        self._com_initialised = False

    @property
    def pid(self) -> int | None:
        return self._pid

    def start(self, macro_security: str) -> None:
        # pywin32 has no type stubs: it is imported by name, so that the checks need not install it.
        pythoncom = importlib.import_module("pythoncom")
        client = importlib.import_module("win32com.client")
        win32process = importlib.import_module("win32process")
        pythoncom.CoInitialize()
        self._com_initialised = True
        try:
            # DispatchEx always starts a new Excel process, so the user's own Excel is never attached to.
            self._app = client.DispatchEx("Excel.Application")
            self._app.Visible = False
            self._app.DisplayAlerts = False
            self._app.AskToUpdateLinks = False
            self._app.AutomationSecurity = (MSO_AUTOMATION_SECURITY_LOW if macro_security == MACRO_SESSION_LOW
                                            else MSO_AUTOMATION_SECURITY_BY_UI)
            self._pid = win32process.GetWindowThreadProcessId(self._app.Hwnd)[1]
        except Exception as exc:
            raise _classify(exc) from exc

    def version_text(self) -> str:
        return f"Excel {self._app.Version} build {self._app.Build}" if self._app is not None else ""

    def open_workbook(self, path: Path) -> None:
        try:
            self._book = self._app.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=False)
        except Exception as exc:
            raise _classify(exc) from exc
        if self._book.ReadOnly:
            raise HostError("other", "The engine workbook opened read-only.")

    def run_auto_open(self) -> None:
        # The workbook's own Auto_Open, called as a VBA macro. Not Workbook.RunAutoMacros: that also looks
        # for Excel 4.0 (XLM) macros, which a default Trust Center setting blocks ("Excel 4.0 (XLM) macros
        # have been disabled"), and this workbook has none.
        self.run_macro(AUTO_OPEN_MACRO)

    def run_macro(self, name: str, *args: Any) -> str:
        qualified = f"'{self._book.Name}'!{name}"
        try:
            result = self._app.Run(qualified, *args)
        except Exception as exc:
            if _is_com_error(exc):
                raise _classify(exc) from exc
            raise
        return "" if result is None else str(result)

    def _range(self, name: str) -> Any:
        return self._book.Names(name).RefersToRange

    def has_name(self, name: str) -> bool:
        try:
            self._range(name)
        except Exception:
            return False
        return True

    def set_name_value(self, name: str, value: Any) -> None:
        try:
            self._range(name).Value2 = value
        except Exception as exc:
            raise _classify(exc) from exc

    def set_events(self, enabled: bool) -> None:
        try:
            self._app.EnableEvents = bool(enabled)
        except Exception as exc:
            raise _classify(exc) from exc

    def _area(self, name: str, row_offset: int, column_offset: int, rows: int, columns: int) -> Any:
        top = self._range(name).Cells(1, 1)
        sheet = top.Worksheet
        first_row, first_column = top.Row + row_offset, top.Column + column_offset
        return sheet.Range(sheet.Cells(first_row, first_column),
                           sheet.Cells(first_row + rows - 1, first_column + columns - 1))

    def read_block(self, name: str, row_offset: int, rows: int, columns: int) -> list[list[Any]]:
        try:
            values = self._area(name, row_offset, 0, rows, columns).Value2
        except Exception as exc:
            raise _classify(exc) from exc
        return _as_rows(values, rows, columns)

    def write_block(self, name: str, row_offset: int, column_offset: int, rows: Sequence[Sequence[Any]]) -> None:
        try:
            area = self._area(name, row_offset, column_offset, len(rows), len(rows[0]) if rows else 1)
            area.Value2 = tuple(tuple(row) for row in rows)
        except Exception as exc:
            raise _classify(exc) from exc

    def read_table(self, sheet: str, first_header: str) -> tuple[list[str], list[list[Any]]]:
        try:
            used = self._book.Worksheets(sheet).UsedRange
            values = _as_rows(used.Value2, used.Rows.Count, used.Columns.Count)
        except Exception as exc:
            raise _classify(exc) from exc
        for index, row in enumerate(values):
            if first_header in row:
                start = row.index(first_header)
                width = 0
                while start + width < len(row) and row[start + width] not in (None, ""):
                    width += 1
                headers = [str(h) for h in row[start:start + width]]
                body = [r[start:start + width] for r in values[index + 1:]]
                return headers, [r for r in body if any(cell not in (None, "") for cell in r)]
        return [], []

    def read_range(self, sheet: str, address: str) -> list[list[Any]]:
        try:
            area = self._book.Worksheets(sheet).Range(address)
            return _as_rows(area.Value2, area.Rows.Count, area.Columns.Count)
        except Exception as exc:
            raise _classify(exc) from exc

    def close(self) -> None:
        """Close the workbook without saving, quit Excel and release every COM reference."""
        app, book = self._app, self._book
        self._app = self._book = None
        try:
            if book is not None:
                book.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        del app, book
        import gc
        gc.collect()
        if self._com_initialised:
            importlib.import_module("pythoncom").CoUninitialize()
            self._com_initialised = False


def _as_rows(values: Any, rows: int, columns: int) -> list[list[Any]]:
    """Value2 gives a bare value for one cell and a tuple of tuples otherwise."""
    if not isinstance(values, tuple):
        return [[values]]
    return [list(row) if isinstance(row, tuple) else [row] for row in values][:rows]
