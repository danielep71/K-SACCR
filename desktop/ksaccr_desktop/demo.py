"""A deterministic demonstration engine, so that the application runs without a workbook (#695).

``DemoEngine`` implements the engine contract and returns the same invented result on every run. The
figures are made up for the screens: they are not an SA-CCR calculation and prove nothing about the
workbook. Every screen that shows them says *Demo mode*. It needs no Excel, no file and no network.
"""
from __future__ import annotations

import datetime as dt
import time
from typing import Any, Callable

from ksaccr_engine.contract import (
    RUN_CANCELLED,
    STATUS_OK,
    STEPS,
    Availability,
    CancelToken,
    EngineError,
    EngineVersion,
    ProgressCallback,
    RunProgress,
    RunRequest,
    RunResult,
)

DEMO_NAME = "demo"
DEMO_VERSION = "demo-1"
DEMO_HOST = "no workbook"

_NETTING_SETS: tuple[tuple[str, str, str, str, float | None, float | None, float | None, str, dict[str, float]], ...] = (
    # id, counterparty, regime, margined, RC, PFE, EAD, status, add-ons by asset class
    ("NS-DEMO-1", "Demo Bank A", "CRR", "N", 1_200_000.0, 3_100_000.0, 6_020_000.0, "VALID",
     {"IR": 2_400_000.0, "FX": 700_000.0}),
    ("NS-DEMO-2", "Demo Corporate B", "CRR", "N", 0.0, 1_850_000.0, 2_590_000.0, "VALID",
     {"EQ": 1_500_000.0, "CO": 350_000.0}),
    ("NS-DEMO-3", "Demo Fund C", "CRR", "Y", 450_000.0, 920_000.0, 1_918_000.0, "VALID", {"CR": 920_000.0}),
    ("NS-DEMO-4", "Demo Insurer D", "CRR", "N", None, None, None, "INCOMPLETE", {}),
)


def _tables() -> dict[str, list[dict[str, Any]]]:
    rows = []
    for ident, name, regime, margined, rc, pfe, ead, status, addons in _NETTING_SETS:
        row: dict[str, Any] = {"NettingSetID": ident, "Counterparty": name, "Regime": regime,
                               "Margined": margined, "RC": rc, "PFE": pfe, "EAD": ead, "Status": status}
        for asset_class in ("IR", "FX", "CR", "EQ", "CO", "OT"):
            row[f"AddOn {asset_class}"] = addons.get(asset_class)
        rows.append(row)
    total = {"NettingSetID": "TOTAL CRR", "RC": 1_650_000.0, "PFE": 5_870_000.0, "EAD": 10_528_000.0}
    return {
        "netting_sets": rows,
        "totals": [total],
        "hedging_sets": [{"NettingSetID": "NS-DEMO-1", "Asset class": "IR", "Hedging set": "EUR"},
                         {"NettingSetID": "NS-DEMO-1", "Asset class": "FX", "Hedging set": "EUR/USD"}],
        "buckets": [{"NettingSetID": "NS-DEMO-1", "Asset class": "IR", "Hedging set": "EUR"}],
        "trades": [{"TradeID": "DEMO-T-1", "NettingSetID": "NS-DEMO-1", "Status": "OK"},
                   {"TradeID": "DEMO-T-2", "NettingSetID": "NS-DEMO-1", "Status": "OK"},
                   {"TradeID": "DEMO-T-3", "NettingSetID": "NS-DEMO-2", "Status": "OK"}],
        "checks": [{"Severity": "WARNING", "Sheet": "Trades", "Code": "DEMO-W1",
                    "Message": "Demo warning: netting set NS-DEMO-4 has no trades."}],
        "parameters": [{"Code": "AsOfDate", "Description": "Reporting (calculation) date", "Value": "2026-09-30",
                        "Reference": None},
                       {"Code": "ReportingCcy", "Description": "Reporting currency", "Value": "EUR", "Reference": None},
                       {"Code": "Alpha", "Description": "Alpha multiplier on (RC + PFE)", "Value": 1.4,
                        "Reference": "Demo"}],
    }


class DemoEngine:
    """The engine of the demonstration: same result every time, steps reported, cancel honoured."""

    name = DEMO_NAME

    def __init__(self, step_delay_s: float = 0.0, clock: Callable[[], dt.datetime] = dt.datetime.now) -> None:
        self._delay = step_delay_s
        self._clock = clock

    def version(self) -> EngineVersion:
        return EngineVersion(DEMO_NAME, DEMO_VERSION, DEMO_HOST)

    def check_available(self) -> Availability:
        return Availability(True)

    def run(self, request: RunRequest, *, timeout_s: float, cancel: CancelToken | None = None,
            progress: ProgressCallback | None = None) -> RunResult:
        started = self._clock()
        for number, message in enumerate(STEPS, start=1):
            if cancel is not None and cancel.cancelled:
                raise EngineError(RUN_CANCELLED, "The demonstration run was cancelled.")
            if progress is not None:
                progress(RunProgress(number, len(STEPS), message))
            if self._delay:
                time.sleep(self._delay)
        # A cancel during the last step still counts: the check above only runs at the start of a step.
        if cancel is not None and cancel.cancelled:
            raise EngineError(RUN_CANCELLED, "The demonstration run was cancelled.")
        return RunResult(
            run_id=request.run_id, engine=self.version(), status=STATUS_OK,
            summary={"RESULT": "OK", "errors": "0", "warnings": "1", "total_ead_crr": "10528000"},
            tables=_tables(), evidence=None, started=started, finished=self._clock())
