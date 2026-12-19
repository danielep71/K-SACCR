"""Write a run out: a machine-readable JSON file and a human-readable HTML report (#698).

Both carry the record of the run (engine and version, settings, input fingerprints, checks) next to the
engine's own tables, so that a figure can be traced back. Nothing is recalculated: every number is the
engine's. The report is one self-contained file, with no script and no external resource.
"""
from __future__ import annotations

import dataclasses
import datetime as dt
import html
import json
from pathlib import Path
from typing import Any, Sequence

from ksaccr_engine.contract import CONTRACT_VERSION, EngineVersion, RunResult

from .dashboard import build_dashboard
from .run_service import STATE_DONE, InputSnapshot, RunRecord

FORMAT = "ksaccr-run"
FORMAT_VERSION = 1
SHOWN_TABLES = (("netting_sets", "Netting sets"), ("totals", "Totals"), ("checks", "Checks"))
PARAMETER_COLUMNS = ("Code", "Value", "Description", "Reference")


def _plain(value: Any) -> Any:
    """JSON-ready: dates as ISO text, paths and the rest as text."""
    if isinstance(value, (dt.date, dt.datetime)):
        return value.isoformat()
    if isinstance(value, (int, float, str, bool)) or value is None:
        return value
    return str(value)


def record_dict(record: RunRecord) -> dict[str, Any]:
    """The record as plain data."""
    data = dataclasses.asdict(record)
    data["started"] = _plain(record.started)
    data["finished"] = _plain(record.finished)
    data["duration_s"] = record.duration_s
    data["checks"] = [{k: _plain(v) for k, v in row.items()} for row in record.checks]
    return data


def export_document(record: RunRecord, result: RunResult | None) -> dict[str, Any]:
    """The whole machine-readable document of a run; tables only when the run produced a result."""
    tables: dict[str, list[dict[str, Any]]] = {}
    if result is not None:
        tables = {name: [{k: _plain(v) for k, v in row.items()} for row in rows]
                  for name, rows in result.tables.items()}
    return {"format": FORMAT, "format_version": FORMAT_VERSION, "contract_version": CONTRACT_VERSION,
            "run": record_dict(record), "result_status": result.status if result is not None else "",
            "tables": tables}


def export_json(record: RunRecord, result: RunResult | None, path: Path) -> Path:
    """Write the machine-readable file; returns its path."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(export_document(record, result), indent=2, ensure_ascii=False) + "\n",
                    encoding="utf-8")
    return path


def load_json(path: Path) -> dict[str, Any]:
    """Read an exported run back; refuses a file that is not one, or of a newer format."""
    document: dict[str, Any] = json.loads(Path(path).read_text(encoding="utf-8"))
    if not isinstance(document, dict) or document.get("format") != FORMAT:
        raise ValueError("Not a K-SACCR run file.")
    if int(document.get("format_version", 0)) > FORMAT_VERSION:
        raise ValueError("The run file is of a newer format than this application knows.")
    return document


def _when(value: Any) -> dt.datetime | None:
    return dt.datetime.fromisoformat(value) if isinstance(value, str) and value else None


def _optional_rows(value: Any, what: str) -> list[dict[str, Any]] | None:
    """A table of the request as the file holds it: None (the workbook's own) stays None."""
    if value is None:
        return None
    if not isinstance(value, list) or not all(isinstance(row, dict) for row in value):
        raise TypeError(f"the {what} are not a list of rows")
    return [dict(row) for row in value]


def _optional_list(value: Any) -> list[str] | None:
    if value is None:
        return None
    if not isinstance(value, list):
        raise TypeError("the holidays are not a list")
    return [str(day) for day in value]


def request_tables(record: RunRecord) -> list[tuple[str, Any]]:
    """What the request said of the FX table, the holidays and the supervisory factors, in words, for a screen or a
    report."""
    fx = ("the workbook's own table" if record.fx_rates is None else
          ", ".join(f"{row.get('currency')} {row.get('rate')}" for row in record.fx_rates) or "an empty table")
    days = ("the workbook's own table" if record.holidays is None else
            ", ".join(record.holidays) or "an empty table")
    factors = ("the workbook's own table" if record.factors is None else
               "; ".join(_factor_text(row) for row in record.factors) or "no row")
    source = ("the workbook's own" if record.fx_rates is None else
              (record.fx_source or "not given") + (f" of {record.fx_price_date}" if record.fx_price_date else ""))
    return [("FX rates of the request", fx), ("Source of the request's FX rates", source),
            ("Holidays of the request", days), ("Supervisory factors of the request", factors)]


def _factor_text(row: dict[str, Any]) -> str:
    """One factor row in words: key, then factor, correlation and option volatility, a dash for a value left as
    the workbook has it."""
    values = ["-" if row.get(name) is None else str(row.get(name))
              for name in ("factor", "correlation", "option_volatility")]
    return f"{row.get('key')} {'/'.join(values)}"


def run_from_document(document: dict[str, Any]) -> tuple[RunRecord, RunResult | None]:
    """The record and the result of an exported run, as they were shown; the result only for a finished run.

    The tables come back as the file holds them: dates as ISO text, numbers as numbers. Nothing is recalculated.
    """
    try:
        run = document["run"]
        engine = run.get("engine")
        version = EngineVersion(**engine) if isinstance(engine, dict) else None
        started = _when(run["started"])
        if started is None:
            raise ValueError("the run has no start time")
        record = RunRecord(
            run_id=str(run["run_id"]), state=str(run["state"]), started=started,
            engine_name=str(run.get("engine_name", "")), settings=dict(run.get("settings") or {}),
            parameter_overrides=dict(run.get("parameter_overrides") or {}),
            inputs=[InputSnapshot(**item) for item in run.get("inputs") or []],
            fingerprint=str(run.get("fingerprint", "")), finished=_when(run.get("finished")), engine=version,
            fx_rates=_optional_rows(run.get("fx_rates"), "FX rates"), holidays=_optional_list(run.get("holidays")),
            factors=_optional_rows(run.get("factors"), "supervisory factors"),
            fx_source=str(run.get("fx_source", "")), fx_price_date=str(run.get("fx_price_date", "")),
            summary=dict(run.get("summary") or {}), checks=list(run.get("checks") or []),
            evidence=str(run.get("evidence", "")), error_code=str(run.get("error_code", "")),
            error_message=str(run.get("error_message", "")), error_detail=str(run.get("error_detail", "")))
        tables = document.get("tables") or {}
        if not isinstance(tables, dict):
            raise ValueError("the tables are not an object")
        rows_of = {str(name): [dict(row) for row in rows] for name, rows in tables.items()}
        if not all(isinstance(rows, list) and all(isinstance(row, dict) for row in rows)
                   for rows in tables.values()):
            raise ValueError("a table is not a list of rows")
    except (KeyError, TypeError, AttributeError) as error:
        raise ValueError(f"The run file is incomplete ({type(error).__name__}: {error}).") from error
    if record.state != STATE_DONE or version is None:
        return record, None
    status = str(document.get("result_status") or record.summary.get("RESULT", ""))
    result = RunResult(run_id=record.run_id, engine=version, status=status, summary=dict(record.summary),
                       tables=rows_of,
                       evidence=Path(record.evidence) if record.evidence else None, started=record.started,
                       finished=record.finished or record.started)
    return record, result


def load_run(path: Path) -> tuple[RunRecord, RunResult | None]:
    """Read an exported run back, to show it again; a file that is not one raises ``ValueError``."""
    try:
        document = load_json(path)
    except UnicodeDecodeError as error:
        raise ValueError("The run file is not UTF-8 text.") from error
    if not isinstance(document, dict):
        raise ValueError("Not a K-SACCR run file.")
    return run_from_document(document)


_CSS = """
body{font:14px/1.45 "Segoe UI",system-ui,sans-serif;margin:24px auto;max-width:1100px;padding:0 16px;
background:#fff;color:#1b1b1b}
h1{font-size:22px}h2{font-size:17px;margin-top:28px}
table{border-collapse:collapse;width:100%;margin:8px 0}
th,td{border:1px solid #bbb;padding:4px 8px;text-align:left;vertical-align:top}
th{background:#eee}td.n{text-align:right;font-variant-numeric:tabular-nums}
.state{font-weight:700}
@media (prefers-color-scheme:dark){body{background:#000;color:#eee}th{background:#222}th,td{border-color:#555}}
"""


def _cell(value: Any) -> str:
    text = "" if value is None else (f"{value:,.2f}" if isinstance(value, float) else str(value))
    numeric = isinstance(value, (int, float)) and not isinstance(value, bool)
    return f'<td class="n">{html.escape(text)}</td>' if numeric else f"<td>{html.escape(text)}</td>"


def _table(rows: Sequence[dict[str, Any]], columns: Sequence[str] | None = None) -> str:
    if not rows:
        return "<p>None.</p>"
    columns = list(columns) if columns is not None else list(dict.fromkeys(key for row in rows for key in row))
    head = "".join(f"<th>{html.escape(c)}</th>" for c in columns)
    body = "".join("<tr>" + "".join(_cell(row.get(c)) for c in columns) + "</tr>" for row in rows)
    return f"<table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table>"


def _pairs(pairs: Sequence[tuple[str, Any]]) -> str:
    body = "".join(f"<tr><th>{html.escape(k)}</th>{_cell(v)}</tr>" for k, v in pairs)
    return f"<table><tbody>{body}</tbody></table>"


def export_report(record: RunRecord, result: RunResult | None, path: Path) -> Path:
    """Write the human-readable HTML report; returns its path."""
    engine = record.engine
    run = [("Run", record.run_id), ("State", record.state),
           ("Engine", engine.engine if engine else record.engine_name),
           ("Engine version", engine.version if engine else ""), ("Host", engine.host if engine else ""),
           ("Started", _plain(record.started)), ("Finished", _plain(record.finished)),
           ("Duration (s)", None if record.duration_s is None else round(record.duration_s, 1)),
           ("Inputs fingerprint", record.fingerprint)]
    parts = [f"<!doctype html><html lang=\"en\"><head><meta charset=\"utf-8\"><title>K-SACCR run "
             f"{html.escape(record.run_id)}</title><style>{_CSS}</style></head><body>",
             f"<h1>K-SACCR run {html.escape(record.run_id)}</h1>", "<h2>Run</h2>", _pairs(run)]
    if record.state != STATE_DONE:
        parts += ["<h2>Why the run did not finish</h2>",
                  _pairs([("Code", record.error_code), ("Message", record.error_message),
                          ("Detail", record.error_detail)])]
    parts += ["<h2>Settings</h2>", _pairs(sorted(record.settings.items())) if record.settings else "<p>None.</p>"]
    if record.parameter_overrides:
        parts += ["<h2>Parameter overrides</h2>", _pairs(sorted(record.parameter_overrides.items()))]
    parts += ["<h2>FX rates, holidays and supervisory factors</h2>", _pairs(request_tables(record))]
    parts += ["<h2>Input files</h2>",
              _table([{"Kind": s.kind, "File": s.name, "Bytes": s.size, "SHA-256": s.sha256}
                      for s in record.inputs])]
    if record.summary:
        parts += ["<h2>Result line of the engine</h2>", _pairs(sorted(record.summary.items()))]
    if result is not None:
        board = build_dashboard(result, record.settings, record.fingerprint)
        parts += ["<h2>Parameters the run used</h2>",
                  _table([{k: _plain(v) for k, v in row.items()} for row in board.parameters], PARAMETER_COLUMNS)
                  if board.parameters else "<p>The engine did not supply the parameter set of the run.</p>"]
        for name, title in SHOWN_TABLES:
            parts += [f"<h2>{title}</h2>", _table([{k: _plain(v) for k, v in row.items()}
                                                    for row in result.tables.get(name, [])])]
        parts += ["<h2>Netting sets by status</h2>", _table(board.status_rows()),
                  "<h2>Add-on by asset class, per regime</h2>",
                  "<p>A sum of the engine's add-on columns over the netting sets of each regime; CRR and BCBS are "
                  "never added together.</p>", _table(board.addon_rows())]
    parts.append("<p>Every figure is the engine's own; this report recalculates nothing.</p></body></html>")
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(parts) + "\n", encoding="utf-8")
    return path
