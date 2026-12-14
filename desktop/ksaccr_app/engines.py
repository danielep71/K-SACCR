"""Build the engine and the run request from the user's settings (#950).

Nothing here imports Excel at import time: the Excel/VBA adapter's Windows parts are loaded by name when an
engine is built, so the application starts on any machine and says why it cannot run, in words.
"""
from __future__ import annotations

import datetime as dt
import importlib
from pathlib import Path
from typing import Any, Callable

from ksaccr_engine.contract import Engine, FxRate, RunRequest
from ksaccr_engine.excel_engine import ExcelVBAEngine

from .app_settings import (
    Settings,
    check_workbook,
    default_data_dir,
    find_inputs,
    request_fx,
    request_holidays,
    request_overrides,
    request_settings,
)

EngineFactory = Callable[[Settings], "tuple[Engine | None, str]"]


def data_dir(settings: Settings) -> Path:
    """The folder of the runs and the evidence: the user's choice, or the default."""
    chosen = settings.application.data_folder
    return Path(chosen) if chosen else default_data_dir()


def portfolio_dir(settings: Settings) -> Path:
    """The folder of the portfolio's CSV files, which the input screens edit and a run reads (#697)."""
    chosen = settings.application.input_folder
    return Path(chosen) if chosen else data_dir(settings) / "portfolio"


def build_excel_engine(settings: Settings, factory: Any = None, tools: Any = None) -> tuple[Engine | None, str]:
    """The Excel/VBA engine for the chosen workbook, or ``None`` with the reason in words.

    ``factory`` and ``tools`` are the Windows parts; tests hand fakes, the application leaves them out.
    """
    problem = check_workbook(settings.application.workbook)
    if problem:
        return None, problem
    try:
        if factory is None:
            factory = importlib.import_module("ksaccr_engine.excel_com").ComExcelFactory()
        if tools is None:
            tools = importlib.import_module("ksaccr_engine.win_process").WinProcessTools()
    except Exception as error:    # pywin32 or ctypes' Windows API is missing: not Windows, or not installed
        return None, f"The Excel engine cannot start here ({type(error).__name__}: {error})."
    work = data_dir(settings)
    try:
        engine = ExcelVBAEngine(Path(settings.application.workbook), work, factory, tools,
                                macro_security=settings.application.macro_security, evidence_dir=work / "evidence")
        available = engine.check_available()
        if not available.available:
            return None, available.reason
        engine.clean_stale_processes()
    except OSError as error:    # the data folder is a file, or cannot be written
        return None, f"The data folder cannot be used ({error.strerror or error}): {work}"
    return engine, ""


def build_request(settings: Settings, run_id: str | None = None) -> tuple[RunRequest | None, str]:
    """The run request of the settings and the portfolio folder, or ``None`` with the reason in words: the run
    settings, every supervisory parameter as the Settings page shows it, and the FX rates and closing days when the
    user edited them (#950); a table never edited is left as the engine workbook has it."""
    inputs, problem = find_inputs(str(portfolio_dir(settings)))
    if problem:
        return None, problem
    identifier = run_id or dt.datetime.now().strftime("run-%Y%m%d-%H%M%S")
    rates = request_fx(settings)
    return RunRequest(run_id=identifier, inputs=inputs, settings=request_settings(settings.run),
                      parameter_overrides=request_overrides(settings),
                      fx_rates=None if rates is None else [FxRate(code, rate) for code, rate in rates],
                      holidays=request_holidays(settings)), ""
