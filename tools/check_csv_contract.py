#!/usr/bin/env python3
"""Check the CSV input contract (docs/csv/contract.json) against the engine's
expected headers, the template's headers and validation lists, the generated
templates, the VBA constants of the template export and the CSV fixtures,
without running Excel."""
from __future__ import annotations

import csv
import json
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from datetime import date, timedelta
from pathlib import Path
from typing import Any

from _gatelib import parse_report_args, run_gate
from csv_contract import (
    DATABASE_RULES,
    DELIMITER,
    SEVERITIES,
    check_portfolio,
    check_staged,
    foreign_keys,
    key_columns,
    load_contract,
    readable,
    rule_columns,
    template_findings,
    template_text,
    validate,
    validate_records,
)
from import_spec import example_findings, specification_findings

CONFIG = "src/core/CORE_Config.bas"
SCHEMA = "src/core/CORE_CsvSchema.bas"  # Holds the expected sheet headers, generated from the contract (#756)
TEMPLATE = "src/workbook/SACCR_Template.xlsx"
FIXTURES = "tests/csv"
EXPECTED = "tests/csv/expected.json"
CASES = "tests/csv/cases.json"
PORTFOLIO = "tests/csv/portfolio.json"
STAGED = "tests/csv/staged.json"
DIAGNOSTICS = "docs/diagnostics.json"  # The registry every code a reference declares must be in (#864)
ENGINE_HEADERS = {"NettingSets": "NS_HEADERS", "Trades": "TR_HEADERS", "Counterparties": "CP_HEADERS",
                  "BankNettingSets": "BN_HEADERS", "BankTrades": "BT_HEADERS", "RunHistory": "RH_HEADERS",
                  "ResultsHistory": "HD_HEADERS"}
ENGINE_WIDTH = {"NettingSets": "NS_NCOLS", "Trades": "TR_NCOLS", "Counterparties": "CP_NCOLS",
                "BankNettingSets": "BN_NCOLS", "BankTrades": "BT_NCOLS", "RunHistory": "RH_NCOLS",
                "ResultsHistory": "HD_NCOLS"}
EXPORT_CONSTANTS = {"NettingSets": ("CSV_NS_FILE", "CSV_NS_HEADER"), "Trades": ("CSV_TR_FILE", "CSV_TR_HEADER"),
                    "Counterparties": ("CSV_CP_FILE", "CSV_CP_HEADER"),
                    "BankNettingSets": ("CSV_BN_FILE", "CSV_BN_HEADER"), "BankTrades": ("CSV_BT_FILE", "CSV_BT_HEADER"),
                    "RunHistory": ("CSV_RH_FILE", "CSV_RH_HEADER"),
                    "ResultsHistory": ("CSV_HD_FILE", "CSV_HD_HEADER")}
KEY_COLUMN = {"NettingSets": "NettingSetID", "Trades": "TradeID", "Counterparties": "CounterpartyID",
              "BankNettingSets": "NettingSetID", "BankTrades": "TradeID", "RunHistory": "Reference date",
              "ResultsHistory": "Reference date"}
# Columns of a sheet after the file's own: RunHistory says where each row came from (#832).
SHEET_ONLY = {"RunHistory": ["Source", "Source file"], "ResultsHistory": ["Source", "Source file"]}
# Sheets nobody types on, so their code columns have no drop-down (#832).
NO_LISTS = {"RunHistory", "ResultsHistory"}
# Staging sheet and its header anchor per file (#208); the header row starts with the CSV line column.
STAGING = {"NettingSets": ("Import_NettingSets", "ImportNettingSets_Header"),
           "Trades": ("Import_Trades", "ImportTrades_Header")}
STAGING_KEY = "CSV line"
TYPES = {"id", "text", "code", "flag", "currency", "lei", "country", "integer", "number", "date", "datetime"}
NAME = re.compile(r"^[a-z][a-z0-9]*(?:_[a-z0-9]+)*$")
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "rel": "http://schemas.openxmlformats.org/package/2006/relationships"}


def vba_string(root: Path, constant: str, module: str = CONFIG) -> str:
    """The value of a VBA string constant of a module, concatenated over continuation lines."""
    text = (root / module).read_text(encoding="cp1252")
    match = re.search(rf"Public Const {constant} As String = (.*?)\r?\n(?!\s*\")", text, re.S)
    if not match:
        raise ValueError(f"{module}: {constant} not found")
    return "".join(re.findall(r'"((?:[^"]|"")*)"', match.group(1))).replace('""', '"')


def vba_long(root: Path, constant: str) -> int:
    """The value of a VBA Long constant in CORE_Config."""
    text = (root / CONFIG).read_text(encoding="cp1252")
    match = re.search(rf"Public Const {constant}\s+As Long = (\d+)\b", text)
    if not match:
        raise ValueError(f"{CONFIG}: {constant} not found")
    return int(match.group(1))


def engine_headers(root: Path, constant: str) -> list[str]:
    """The headers of a "|"-separated VBA string constant of CORE_CsvSchema."""
    return vba_string(root, constant, SCHEMA).split("|")


def header_key(text: str) -> str:
    """A header as the engine compares it: case, spaces, tabs and line breaks ignored (HeaderKey)."""
    return re.sub(r"\s+", "", text).upper()


def column_index(reference: str) -> int:
    letters = re.match(r"[A-Z]+", reference)
    if not letters:
        raise ValueError(f"not a cell reference: {reference}")
    index = 0
    for letter in letters.group(0):
        index = index * 26 + ord(letter) - 64
    return index


class Workbook:
    """The header rows and list validations of the template's sheets."""

    def __init__(self, path: Path) -> None:
        self.package = zipfile.ZipFile(path)
        shared = ET.fromstring(self.package.read("xl/sharedStrings.xml"))
        self.strings = ["".join(t.text or "" for t in item.iter(f"{{{NS['m']}}}t"))
                        for item in shared.findall("m:si", NS)]

    def sheet(self, name: str) -> ET.Element:
        book = ET.fromstring(self.package.read("xl/workbook.xml"))
        rels = ET.fromstring(self.package.read("xl/_rels/workbook.xml.rels"))
        sheets = book.find("m:sheets", NS)
        for sheet in sheets if sheets is not None else []:
            if sheet.get("name") == name:
                target = next(r.get("Target") for r in rels if r.get("Id") == sheet.get(f"{{{NS['r']}}}id"))
                return ET.fromstring(self.package.read("xl/" + str(target).lstrip("/").removeprefix("xl/")))
        raise ValueError(f"{TEMPLATE}: sheet {name} not found")

    def cell_text(self, cell: ET.Element) -> str:
        value = cell.find("m:v", NS)
        if cell.get("t") == "s" and value is not None and value.text is not None:
            return self.strings[int(value.text)]
        inline = cell.find("m:is", NS)
        if inline is not None:
            return "".join(t.text or "" for t in inline.iter(f"{{{NS['m']}}}t"))
        return value.text or "" if value is not None else ""

    def header(self, sheet: ET.Element, key: str) -> tuple[int, list[str]]:
        """The header row's first column and texts, found by its key header."""
        _, first, texts = self.header_row(sheet, key)
        return first, texts

    def header_row(self, sheet: ET.Element, key: str) -> tuple[int, int, list[str]]:
        """The header row's number, first column and texts, found by its key header."""
        for row in sheet.iter(f"{{{NS['m']}}}row"):
            cells = self.row_cells(row)
            first = next((i for i, text in sorted(cells.items()) if text == key), None)
            if first is not None:
                last = max(i for i, text in cells.items() if text)
                return int(str(row.get("r"))), first, [cells.get(i, "") for i in range(first, last + 1)]
        raise ValueError(f"{TEMPLATE}: header {key} not found")

    def row_cells(self, row: ET.Element) -> dict[int, str]:
        return {column_index(str(c.get("r"))): self.cell_text(c) for c in row.findall("m:c", NS)}

    def row_texts(self, sheet: ET.Element, number: int, first: int, last: int) -> list[str]:
        """The texts of one row from column first to column last."""
        for row in sheet.iter(f"{{{NS['m']}}}row"):
            if int(str(row.get("r"))) == number:
                cells = self.row_cells(row)
                return [cells.get(i, "") for i in range(first, last + 1)]
        return [""] * (last - first + 1)

    def defined_name(self, name: str) -> str | None:
        book = ET.fromstring(self.package.read("xl/workbook.xml"))
        for item in book.iter(f"{{{NS['m']}}}definedName"):
            if item.get("name") == name and item.get("localSheetId") is None:
                return item.text
        return None

    @staticmethod
    def lists(sheet: ET.Element) -> dict[int, set[str]]:
        """Allowed values of each column's list validation."""
        found: dict[int, set[str]] = {}
        for rule in sheet.iter(f"{{{NS['m']}}}dataValidation"):
            formula = rule.find("m:formula1", NS)
            if rule.get("type") == "list" and formula is not None and formula.text:
                values = set(formula.text.strip('"').split(","))
                for reference in str(rule.get("sqref")).split():
                    found[column_index(reference)] = values
        return found


def version_findings(kind: str, spec: dict[str, Any], names: list[str]) -> list[str]:
    """A file's version and template name, and each earlier version still read (#674): earlier, with its
    own template, and a set of current columns that keeps every required one."""
    findings: list[str] = []
    if not isinstance(spec.get("version"), int) or spec["version"] < 1:
        findings.append(f"{kind}: version must be a whole number from 1")
    if not spec["template"].endswith(f"_v{spec.get('version')}.csv"):
        findings.append(f"{kind}: template {spec['template']!r} does not end in _v{spec.get('version')}.csv")
    for version in spec.get("earlier_versions", []):
        label = f"{kind} version {version['version']}"
        if not isinstance(version["version"], int) or not 1 <= version["version"] < spec.get("version", 0):
            findings.append(f"{label}: not an earlier version")
        if not version["template"].endswith(f"_v{version['version']}.csv"):
            findings.append(f"{label}: template {version['template']!r} does not end in _v{version['version']}.csv")
        if len(set(version["columns"])) != len(version["columns"]):
            findings.append(f"{label}: a column repeats")
        findings += [f"{label}: column {n!r} is not a current column" for n in version["columns"] if n not in names]
        findings += [f"{label}: required column {c['name']!r} is missing" for c in spec["columns"]
                     if c["required"] and c["name"] not in version["columns"]]
    return findings


def check_shape(contract: dict[str, Any]) -> list[str]:
    findings: list[str] = []
    if contract["format"]["delimiter"] != DELIMITER:
        findings.append(f"format: delimiter {contract['format']['delimiter']!r} is not the parser's {DELIMITER!r}")
    for kind, spec in contract["files"].items():
        names = [c["name"] for c in spec["columns"]]
        findings += [f"{kind}: column name {n!r} is not snake_case" for n in names if not NAME.match(n)]
        findings += [f"{kind}: column {n!r} repeats" for n in set(names) if names.count(n) > 1]
        for column in spec["columns"]:
            if column["type"] not in TYPES:
                findings.append(f"{kind}.{column['name']}: unknown type {column['type']!r}")
            if column["type"] == "code" and not column.get("allowed"):
                findings.append(f"{kind}.{column['name']}: a code column needs allowed values")
        findings += [f"{kind}: key {name!r} is not a column" for name in key_columns(spec) if name not in names]
        findings += version_findings(kind, spec, names)
        for rule in spec.get("row_rules", []):
            findings += [f"{kind}: row rule {rule['id']} names unknown column {n!r}"
                         for n in sorted(rule_columns(rule)) if n not in names]
    trade_names = {c["name"] for c in contract["files"]["Trades"]["columns"]}
    for section, label in (("portfolio_rules", "portfolio rule"), ("context_rules", "context rule")):
        ids = [rule["id"] for rule in contract[section]]
        findings += [f"{label} {i!r} repeats" for i in sorted(set(ids)) if ids.count(i) > 1]
        for rule in contract[section]:
            if rule["code"] not in contract["errors"]:
                findings.append(f"{label} {rule['id']}: code {rule['code']} is not in errors")
            findings += [f"{label} {rule['id']} names unknown column {n!r}"
                         for n in rule["columns"] if n not in trade_names]
    return findings


def check_references(root: Path, contract: dict[str, Any]) -> list[str]:
    """Each reference between files (#864): an id of its own, a column of its file, a file referred to whose
    key is one column, a known severity for each finding, codes that are active in the diagnostics registry,
    and an import rule, when it names one, that is a portfolio rule on the same column, and whether the
    desktop application's database enforces it (#865)."""
    findings: list[str] = []
    registry = json.loads((root / DIAGNOSTICS).read_text(encoding="utf-8"))["codes"]
    rules = {rule["id"]: rule for rule in contract["portfolio_rules"]}
    ids = [reference["id"] for _, reference in foreign_keys(contract)]
    findings += [f"reference {i!r} repeats" for i in sorted(set(ids)) if ids.count(i) > 1]
    for kind, reference in foreign_keys(contract):
        label = f"{kind} reference {reference['id']}"
        names = [c["name"] for c in contract["files"][kind]["columns"]]
        if reference["column"] not in names:
            findings.append(f"{label}: column {reference['column']!r} is not a column of {kind}")
        target = contract["files"].get(reference["references"])
        if target is None:
            findings.append(f"{label}: file {reference['references']!r} is not in the contract")
        elif not isinstance(target["key"], str):
            findings.append(f"{label}: {reference['references']} has a key of several columns")
        for finding in ("orphan", "unreferenced"):
            if reference[f"{finding}_severity"] not in SEVERITIES:
                findings.append(f"{label}: {finding} severity {reference[f'{finding}_severity']!r} is not one of "
                                f"{', '.join(SEVERITIES)}")
            code = reference[f"{finding}_code"]
            if registry.get(code, {}).get("status") != "active":
                findings.append(f"{label}: {finding} code {code} is not active in {DIAGNOSTICS}")
        if reference.get("database") not in DATABASE_RULES:
            findings.append(f"{label}: database {reference.get('database')!r} is not one of "
                            f"{', '.join(DATABASE_RULES)}")
        rule = reference.get("file_rule")
        if rule is not None and (rule not in rules or rules[rule]["columns"] != [reference["column"]]):
            findings.append(f"{label}: import rule {rule!r} is not a portfolio rule on {reference['column']!r}")
    return findings


def check_workbook(root: Path, contract: dict[str, Any]) -> list[str]:
    findings: list[str] = []
    workbook = Workbook(root / TEMPLATE)
    for kind, spec in contract["files"].items():
        headers = [header_key(c["sheet_header"]) for c in spec["columns"]]
        engine = [header_key(h) for h in engine_headers(root, ENGINE_HEADERS[kind])]
        read = [h for h in engine if h]
        if headers[:len(read)] != read or any(engine[len(read):]) or len(engine) != len(headers):
            findings.append(f"{kind}: sheet headers differ from {ENGINE_HEADERS[kind]} in {SCHEMA}")
        if vba_long(root, ENGINE_WIDTH[kind]) != len(headers):
            findings.append(f"{kind}: {ENGINE_WIDTH[kind]} in {CONFIG} is not the contract's {len(headers)} columns")
        sheet = workbook.sheet(spec["sheet"])
        first, template = workbook.header(sheet, KEY_COLUMN[kind])
        if [header_key(h) for h in template] != headers + [header_key(h) for h in SHEET_ONLY.get(kind, [])]:
            findings.append(f"{kind}: sheet headers differ from the {spec['sheet']} header row of {TEMPLATE}")
        if kind in STAGING:  # the bank files are loaded onto their sheet, with no staging sheet (#718)
            findings += check_staging(workbook, kind, spec)
        lists = workbook.lists(sheet)
        for offset, column in enumerate(spec["columns"] if kind not in NO_LISTS else []):
            if column["type"] in ("code", "flag"):
                allowed = set(column.get("allowed", contract["types"]["flag"]["allowed"]))
                if lists.get(first + offset) != allowed:
                    findings.append(f"{kind}.{column['name']}: allowed values {sorted(allowed)} differ from the "
                                    f"template's list {sorted(lists.get(first + offset, set()))}")
    return findings


def check_country_list(root: Path, contract: dict[str, Any]) -> list[str]:
    """The hidden Lists sheet holds the country list of the contract, row for row, and the Country column of
    Counterparties offers its alpha-2 codes (#863); the generated CSV_COUNTRY_CODES is checked by the
    generated-csv-modules gate, which regenerates it from the same file."""
    path = root / "docs" / "csv" / contract["types"]["country"]["codes"]
    with path.open(encoding="utf-8", newline="") as handle:
        expected = [[row["alpha_2"], row["alpha_3"], row["name"]] for row in csv.DictReader(handle, delimiter=";")]
    workbook = Workbook(root / TEMPLATE)
    sheet = workbook.sheet("Lists")
    number, first, header = workbook.header_row(sheet, "Alpha-2")
    found = [workbook.row_texts(sheet, number + 1 + index, first, first + 2) for index in range(len(expected) + 1)]
    findings: list[str] = []
    if header[:3] != ["Alpha-2", "Alpha-3", "Name"]:  # the currency table of #875 follows on the right
        findings.append(f"Lists: header {header} is not Alpha-2, Alpha-3, Name")
    if found[:-1] != expected or any(found[-1]):
        findings.append(f"Lists: the country list differs from {path.relative_to(root).as_posix()}")
    country = workbook.defined_name("Lists_Country")
    if country != f"Lists!$C${number + 1}:$C${number + len(expected)}":
        findings.append(f"Lists_Country is {country}, not the alpha-2 codes of the Lists sheet")
    # The Country column, from the header cell's name and the contract's column order (#873 moved it to K).
    header_cell = re.fullmatch(r"Counterparties!\$([A-Z]+)\$\d+", workbook.defined_name("Counterparties_Header") or "")
    names = [column["name"] for column in contract["files"]["Counterparties"]["columns"]]
    letter = column_letters(sum((ord(ch) - 64) * 26 ** i for i, ch in enumerate(reversed(header_cell.group(1))))
                            + names.index("country")) if header_cell else "?"
    validation = re.search(rf'<dataValidation [^>]*type="list"[^>]*sqref="{letter}\d+:{letter}\d+"[^>]*>\s*'
                           r'<formula1>([^<]*)</formula1>',
                           workbook.package.read(workbook_part(workbook, "Counterparties")).decode("utf-8"))
    if validation is None or validation.group(1) != "Lists_Country":
        findings.append("Counterparties: the Country column has no drop-down of Lists_Country")
    return findings


CURRENCIES = Path("docs/csv/currencies.csv")


def check_currency_list(root: Path) -> list[str]:
    """The hidden Lists sheet holds the currency list of docs/csv/currencies.csv, row for row, the euro first
    and the others by code, and the reporting currency of Params offers it as its drop-down (#875)."""
    with (root / CURRENCIES).open(encoding="utf-8", newline="") as handle:
        expected = [[row["code"], row["name"]] for row in csv.DictReader(handle, delimiter=";")]
    findings: list[str] = []
    codes = [code for code, _ in expected]
    if not codes or codes[0] != "EUR" or codes[1:] != sorted(codes[1:]) or len(set(codes)) != len(codes):
        findings.append(f"{CURRENCIES.as_posix()}: not EUR first and the other codes once each, in order")
    if any(re.fullmatch(r"[A-Z]{3}", code) is None or not name for code, name in expected):
        findings.append(f"{CURRENCIES.as_posix()}: a code is not three capital letters or a name is blank")
    workbook = Workbook(root / TEMPLATE)
    sheet = workbook.sheet("Lists")
    number, first, header = workbook.header_row(sheet, "Code")
    found = [workbook.row_texts(sheet, number + 1 + index, first, first + 1) for index in range(len(expected) + 1)]
    if header[:2] != ["Code", "Currency"] or any(header[2:]):
        findings.append(f"Lists: currency header {header} is not Code, Currency")
    if found[:-1] != expected or any(found[-1]):
        findings.append(f"Lists: the currency list differs from {CURRENCIES.as_posix()}")
    letters = column_letters(first)
    currency = workbook.defined_name("Lists_Currency")
    if currency != f"Lists!${letters}${number + 1}:${letters}${number + len(expected)}":
        findings.append(f"Lists_Currency is {currency}, not the codes of the currency list of the Lists sheet")
    validation = re.search(r'<dataValidation [^>]*type="list"[^>]*sqref="([A-Z]+\d+)"[^>]*>\s*<formula1>Lists_Currency'
                           r'</formula1>', workbook.package.read(workbook_part(workbook, "Params")).decode("utf-8"))
    if validation is None or f"Params!${validation.group(1)[0]}${validation.group(1)[1:]}" != \
            workbook.defined_name("ReportingCcy"):
        findings.append("Params: the reporting currency has no drop-down of Lists_Currency")
    return findings


def workbook_part(workbook: Workbook, name: str) -> str:
    """The part of the named sheet."""
    book = ET.fromstring(workbook.package.read("xl/workbook.xml"))
    rels = ET.fromstring(workbook.package.read("xl/_rels/workbook.xml.rels"))
    sheets = book.find("m:sheets", NS)
    for sheet in sheets if sheets is not None else []:
        if sheet.get("name") == name:
            target = next(r.get("Target") for r in rels if r.get("Id") == sheet.get(f"{{{NS['r']}}}id"))
            return "xl/" + str(target).lstrip("/").removeprefix("xl/")
    raise ValueError(f"{TEMPLATE}: sheet {name} not found")


def template_context(workbook: Workbook) -> dict[str, Any]:
    """The Params context of the template, as check_context takes it: the reporting date, the reporting
    currency, the regime, the currencies of the FX table and each supervisory-factor key with its regime,
    "" for both. The FX and factor tables are read from their header row down to the first blank key, as
    a run reads them."""
    params = workbook.sheet("Params")
    cells: dict[int, dict[int, str]] = {int(str(row.get("r"))): workbook.row_cells(row)
                                        for row in params.iter(f"{{{NS['m']}}}row")}

    def named(name: str) -> tuple[int, int]:
        reference = workbook.defined_name(name)
        if reference is None:
            raise ValueError(f"{TEMPLATE}: name {name} not found")
        corner = reference.split("!")[1].split(":")[0].replace("$", "")
        return int(re.sub("[A-Z]", "", corner)), column_index(corner)

    def value(name: str) -> str:
        row, column = named(name)
        return cells.get(row, {}).get(column, "")

    def table(name: str, offset: int) -> list[tuple[str, str]]:
        row, column = named(name)
        entries: list[tuple[str, str]] = []
        while cells.get(row + 1 + len(entries), {}).get(column, ""):
            line = cells[row + 1 + len(entries)]
            entries.append((line[column], line.get(column + offset, "")))
        return entries

    regimes = {"BOTH": ""}
    return {"as_of": (date(1899, 12, 30) + timedelta(days=int(float(value("AsOfDate"))))).isoformat(),
            "reporting_currency": value("ReportingCcy"), "regime": value("Regime"),
            "currencies": [key for key, _ in table("FX_Table", 0)],
            "factors": {key: regimes.get(regime, regime) for key, regime in table("SF_Table", 7)}}


def check_staging(workbook: Workbook, kind: str, spec: dict[str, Any]) -> list[str]:
    """The staging sheet: the CSV line column, then the sheet headers with the CSV names above them."""
    findings: list[str] = []
    name, anchor = STAGING[kind]
    sheet = workbook.sheet(name)
    number, first, texts = workbook.header_row(sheet, STAGING_KEY)
    headers = [header_key(c["sheet_header"]) for c in spec["columns"]]
    if [header_key(h) for h in texts[1:]] != headers:
        findings.append(f"{kind}: the {name} header row differs from the contract's sheet headers")
    names = workbook.row_texts(sheet, number - 1, first + 1, first + len(spec["columns"]))
    if names != [c["name"] for c in spec["columns"]]:
        findings.append(f"{kind}: the CSV names above the {name} header row differ from the contract's columns")
    expected = f"{name}!${column_letters(first)}${number}"
    if workbook.defined_name(anchor) != expected:
        findings.append(f"{kind}: {anchor} is {workbook.defined_name(anchor)!r}, not {expected}")
    return findings


def column_letters(index: int) -> str:
    letters = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def check_export(root: Path, contract: dict[str, Any]) -> list[str]:
    """The file name and header line that M_Main writes for each blank template."""
    findings: list[str] = []
    for kind, spec in contract["files"].items():
        file_constant, header_constant = EXPORT_CONSTANTS[kind]
        if vba_string(root, file_constant) != spec["template"]:
            findings.append(f"{kind}: {file_constant} in {CONFIG} differs from the template name {spec['template']}")
        if vba_string(root, header_constant) + "\n" != template_text(kind, contract):
            findings.append(f"{kind}: {header_constant} in {CONFIG} differs from the contract's header line")
    return findings


def check_fixtures(root: Path, contract: dict[str, Any]) -> tuple[list[str], int]:
    expected = json.loads((root / EXPECTED).read_text(encoding="utf-8"))["fixtures"]
    files = {p.relative_to(root / FIXTURES).as_posix() for p in (root / FIXTURES).glob("*/*.csv")}
    findings = [f"{FIXTURES}/{name}: no entry in {EXPECTED}" for name in sorted(files - set(expected))]
    findings += [f"{EXPECTED}: {name} does not exist" for name in sorted(set(expected) - files)]
    for name in sorted(files & set(expected)):
        entry = expected[name]
        rows, found = validate((root / FIXTURES / name).read_bytes(), entry["kind"], contract)
        actual = [[f.code, f.line, f.record, f.column] for f in found]
        if actual != entry["findings"] or len(rows) != entry["records"]:
            findings.append(f"{FIXTURES}/{name}: findings or record count differ from {EXPECTED}")
        if name.startswith("valid/") and found:
            findings.append(f"{FIXTURES}/{name}: a valid fixture has findings")
        if name.startswith("invalid/") and not found:
            findings.append(f"{FIXTURES}/{name}: an invalid fixture has no finding")
    return findings, len(files)


def case_bytes(case: dict[str, Any]) -> bytes:
    """The content of an inline case: its hex bytes, or its text as UTF-8."""
    return bytes.fromhex(case["hex"]) if "hex" in case else str(case["text"]).encode("utf-8")


def check_cases(root: Path, contract: dict[str, Any]) -> tuple[list[str], int]:
    cases = json.loads((root / CASES).read_text(encoding="utf-8"))["cases"]
    findings: list[str] = []
    names = [case["name"] for case in cases]
    findings += [f"{CASES}: case {name!r} repeats" for name in sorted(set(names)) if names.count(name) > 1]
    for case in cases:
        rows, found = validate(case_bytes(case), case["kind"], contract,
                               max_records=case.get("max_records"), max_bytes=case.get("max_bytes"))
        actual = [[f.code, f.line, f.record, f.column] for f in found]
        if actual != case["findings"] or len(rows) != case["records"]:
            findings.append(f"{CASES}: case {case['name']!r}: findings or record count differ")
    return findings, len(cases)


def check_portfolio_cases(root: Path, contract: dict[str, Any]) -> tuple[list[str], int]:
    """Each portfolio case (#209) gives exactly its findings between records."""
    cases = json.loads((root / PORTFOLIO).read_text(encoding="utf-8"))["cases"]
    names = [case["name"] for case in cases]
    findings = [f"{PORTFOLIO}: case {name!r} repeats" for name in sorted(set(names)) if names.count(name) > 1]
    for case in cases:
        rows, found = validate_records(str(case["text"]).encode("utf-8"), "Trades", contract, keep_records=True)
        if not readable(found):
            findings.append(f"{PORTFOLIO}: case {case['name']!r}: the Trades text is not readable")
            continue
        actual = [[f.code, f.line, f.record, f.column] for f in check_portfolio(rows, case["netting_sets"], contract)]
        if actual != case["findings"]:
            findings.append(f"{PORTFOLIO}: case {case['name']!r}: findings differ")
    return findings, len(cases)


def check_staged_cases(root: Path, contract: dict[str, Any]) -> tuple[list[str], int]:
    """Each staged case (#209) gives exactly its findings about the rows of a staging sheet."""
    cases = json.loads((root / STAGED).read_text(encoding="utf-8"))["cases"]
    names = [case["name"] for case in cases]
    findings = [f"{STAGED}: case {name!r} repeats" for name in sorted(set(names)) if names.count(name) > 1]
    for case in cases:
        columns = {column["name"] for column in contract["files"][case["kind"]]["columns"]}
        unknown = sorted({name for row in case["rows"] for name in row["values"]} - columns)
        if unknown:
            findings.append(f"{STAGED}: case {case['name']!r} names unknown column(s) {unknown}")
            continue
        rows = [(row["line"], row["values"]) for row in case["rows"]]
        actual = [[f.code, f.line, f.record, f.column]
                  for f in check_staged(case["kind"], rows, contract, max_records=case.get("max_records"))]
        if actual != case["findings"]:
            findings.append(f"{STAGED}: case {case['name']!r}: findings differ")
    return findings, len(cases)


def run_check(root: Path) -> dict[str, Any]:
    contract = load_contract(root)
    findings = check_shape(contract)
    findings += check_references(root, contract)
    findings += check_workbook(root, contract)
    findings += check_country_list(root, contract)
    findings += check_currency_list(root)
    findings += template_findings(root, contract)
    findings += specification_findings(root, contract)
    findings += example_findings(contract, template_context(Workbook(root / TEMPLATE)))
    findings += check_export(root, contract)
    fixture_findings, fixtures = check_fixtures(root, contract)
    findings += fixture_findings
    case_findings, cases = check_cases(root, contract)
    findings += case_findings
    portfolio_findings, portfolio_cases = check_portfolio_cases(root, contract)
    findings += portfolio_findings
    staged_findings, staged_cases = check_staged_cases(root, contract)
    findings += staged_findings
    columns = {kind: len(spec["columns"]) for kind, spec in contract["files"].items()}
    return {"schema_version": 1, "status": "fail" if findings else "pass", "columns": columns,
            "fixtures": fixtures, "cases": cases, "portfolio_cases": portfolio_cases, "staged_cases": staged_cases, "findings": findings}


def markdown_report(report: dict[str, Any]) -> str:
    columns = ", ".join(f"{kind} {count}" for kind, count in report["columns"].items())
    lines = [f"CSV contract: {report['status'].upper()} (columns: {columns}; {report['fixtures']} fixture(s), {report['cases']} case(s), {report['portfolio_cases']} portfolio case(s), {report['staged_cases']} staged case(s))"]
    lines.extend(report["findings"])
    return "\n".join(lines) + "\n"


def main() -> int:
    options = parse_report_args(sys.argv[1:], description=__doc__)
    return run_gate(options, build=lambda: run_check(options.root.resolve()),
                    markdown=markdown_report, errors=(OSError, ValueError, KeyError, zipfile.BadZipFile))


if __name__ == "__main__":
    raise SystemExit(main())
