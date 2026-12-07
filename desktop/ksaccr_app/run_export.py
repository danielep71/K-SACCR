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

from ksaccr_engine.contract import CONTRACT_VERSION, RunResult

from .run_service import STATE_DONE, RunRecord

FORMAT = "ksaccr-run"
FORMAT_VERSION = 1
SHOWN_TABLES = (("netting_sets", "Netting sets"), ("totals", "Totals"), ("checks", "Checks"))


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
            "run": record_dict(record), "tables": tables}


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
    if document.get("format") != FORMAT:
        raise ValueError("Not a K-SACCR run file.")
    if int(document.get("format_version", 0)) > FORMAT_VERSION:
        raise ValueError("The run file is of a newer format than this application knows.")
    return document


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


def _table(rows: Sequence[dict[str, Any]]) -> str:
    if not rows:
        return "<p>None.</p>"
    columns = list(dict.fromkeys(key for row in rows for key in row))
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
    parts += ["<h2>Input files</h2>",
              _table([{"Kind": s.kind, "File": s.name, "Bytes": s.size, "SHA-256": s.sha256}
                      for s in record.inputs])]
    if record.summary:
        parts += ["<h2>Result line of the engine</h2>", _pairs(sorted(record.summary.items()))]
    if result is not None:
        for name, title in SHOWN_TABLES:
            parts += [f"<h2>{title}</h2>", _table([{k: _plain(v) for k, v in row.items()}
                                                    for row in result.tables.get(name, [])])]
    parts.append("<p>Every figure is the engine's own; this report recalculates nothing.</p></body></html>")
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(parts) + "\n", encoding="utf-8")
    return path
