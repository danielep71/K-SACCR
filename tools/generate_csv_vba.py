#!/usr/bin/env python3
"""Generate the VBA side of the CSV input contract from docs/csv/contract.json.

It writes src/core/CORE_CsvSchema.bas, the contract as the VBA reader
(CORE_CsvReader, #207) reads it; src/core/CORE_ImportSpec.bas, the import
specification page of tools/import_spec.py and the contract's example files,
for the workbook's export (#473); and tests/modules/TEST_CsvReader.bas, which
reads every fixture of tests/csv and every inline case of tests/csv/cases.json
and expects the findings the reference implementation pinned. ``--check``
fails when a committed module differs from what the JSON files generate.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

from csv_contract import (
    DELIMITER,
    FORMULA_START,
    check_context,
    check_portfolio,
    check_staged,
    country_codes,
    foreign_keys,
    key_columns,
    load_contract,
    readable,
    validate,
    validate_records,
)
from import_spec import example_text, render

SCHEMA = "src/core/CORE_CsvSchema.bas"
# The constant of the expected sheet headers of each file, which the engine compares with the header row (#35).
HEADER_CONSTANTS = {"NettingSets": "NS_HEADERS", "Trades": "TR_HEADERS", "Counterparties": "CP_HEADERS",
                    "BankNettingSets": "BN_HEADERS", "BankTrades": "BT_HEADERS", "RunHistory": "RH_HEADERS",
                    "ResultsHistory": "HD_HEADERS"}
UNREAD_COLUMNS = {"comment"}   # Columns the engine does not read: an empty entry in the expected headers
HEADER_PIECE = 80              # Characters of a header constant per continuation line
SPECIFICATION_MODULE = "src/core/CORE_ImportSpec.bas"
SPECIFICATION_FILE = "K-SACCR_Import_Specification_v{version}.html"
PIECE_LENGTH = 200     # Characters of the page per VBA statement
PIECES_PER_PART = 60   # Statements per procedure, well below VBA's procedure size limit
TESTS = "tests/modules/TEST_CsvReader.bas"
FIXTURES = "tests/csv"
EXPECTED = "tests/csv/expected.json"
CASES = "tests/csv/cases.json"
PORTFOLIO = "tests/csv/portfolio.json"
STAGED = "tests/csv/staged.json"
CONTEXT = "tests/csv/context.json"
REJECTED_FIXTURE = "invalid/trades-fields-and-rules.csv"
# What the reader implements for each type; a contract that asks for anything else needs reader code first.
TYPES = {"id": {"max_length", "forbidden"}, "text": {"max_length"}, "code": set(), "flag": {"allowed"},
         "currency": {"pattern"}, "lei": {"pattern", "check"}, "country": {"pattern", "codes"},
         "integer": set(), "number": set(), "date": {"min", "max"}, "datetime": {"format"}}
# The form CORE_CsvReader checks for a date and time (DateTimeProblem), #832.
DATETIME_FORMAT = "yyyy-mm-dd hh:mm:ss"
CURRENCY_PATTERN = "^[A-Z]{3}$"
# The forms CORE_CsvReader checks for an LEI (IsLeiForm, LeiChecksumOk) and a country (IsCountryCode), #831.
LEI_TYPE = {"pattern": "^[A-Z0-9]{18}[0-9]{2}$", "check": "ISO 7064 MOD 97-10"}
COUNTRY_PATTERN = "^[A-Z]{2}$"
# Country codes per VBA string literal of CSV_COUNTRY_CODES, so that a line stays near 100 columns.
COUNTRY_PIECE = 28
# Bytes per VBA string literal of hex, so that a line stays near 100 columns.
HEX_PER_LINE = 80


def vba_string(value: str) -> str:
    """A VBA string expression for value; characters outside printable ASCII become ChrW calls."""
    parts: list[str] = []
    literal = ""
    for char in value:
        if " " <= char <= "~":
            literal += '""' if char == '"' else char
            continue
        if literal:
            parts.append(f'"{literal}"')
            literal = ""
        parts.append(f"ChrW({ord(char)})" if ord(char) < 0x10000 else
                     f"ChrW({0xD800 + ((ord(char) - 0x10000) >> 10)}) & ChrW({0xDC00 + ((ord(char) - 0x10000) & 0x3FF)})")
    if literal or not parts:
        parts.append(f'"{literal}"')
    return " & ".join(parts)


def vba_number(value: float) -> str:
    """A locale-independent VBA numeric literal."""
    return repr(float(value)) if not float(value).is_integer() else str(int(value))


def vba_bool(value: bool) -> str:
    return "True" if value else "False"


def joined(values: list[str]) -> str:
    if any("|" in value for value in values):
        raise ValueError(f"a listed value contains '|': {values}")
    return "|".join(values)


def check_supported(contract: dict[str, Any]) -> None:
    """Refuse a contract the generated module and the reader cannot express."""
    if contract["format"]["delimiter"] != DELIMITER or FORMULA_START != ("=", "+", "-", "@", "\t", "\r"):
        raise ValueError("delimiter or formula characters differ from what CORE_CsvReader implements")
    if set(contract["types"]) != set(TYPES):
        raise ValueError(f"types {sorted(contract['types'])} differ from what CORE_CsvReader implements")
    for kind, keys in TYPES.items():
        if set(contract["types"][kind]) != keys:
            raise ValueError(f"type {kind}: settings {sorted(contract['types'][kind])} are not supported")
    if contract["types"]["currency"]["pattern"] != CURRENCY_PATTERN:
        raise ValueError("currency pattern differs from what CORE_CsvReader implements")
    if contract["types"]["lei"] != LEI_TYPE or contract["types"]["country"]["pattern"] != COUNTRY_PATTERN:
        raise ValueError("LEI or country form differs from what CORE_CsvReader implements")
    if contract["types"]["datetime"]["format"] != DATETIME_FORMAT:
        raise ValueError("datetime format differs from what CORE_CsvReader implements")
    for spec in contract["files"].values():
        for rule in spec.get("row_rules", []):
            if not ({"when", "required", "otherwise_blank"} == set(rule) - {"id"} or
                    set(rule) - {"id"} in ({"after"}, {"above"})):
                raise ValueError(f"row rule {rule['id']} has a form CORE_CsvReader does not implement")


SCHEMA_HEADER = '''Attribute VB_Name = "CORE_CsvSchema"
'==============================================================================
' MODULE: CORE_CsvSchema
'------------------------------------------------------------------------------
' GENERATED by tools/generate_csv_vba.py from docs/csv/contract.json. Do not
' edit: change the contract and regenerate. python tools/check.py fails when
' this file is out of date.
'
' PURPOSE
'   Hold the CSV input contract (#206) as the VBA reader CORE_CsvReader
'   (#207) reads it: the format and type limits and, for each file, its
'   columns, key, reserved keys, record limit and rules between fields.
'
' PUBLIC SURFACE
'   None outside this VBA project. CsvSpecOf fills a CsvSpec for each file
'   of the contract, with its columns (1 To ColumnCount, in contract
'   order) and rules (1 To RuleCount; erased when there is none); the CSV_
'   constants hold the format and type limits, and NS_HEADERS, TR_HEADERS,
'   CP_HEADERS, BN_HEADERS, BT_HEADERS, RH_HEADERS and HD_HEADERS the
'   sheet headers the engine expects (#756, #831, #832, #1011), and
'   CSV_COUNTRY_CODES the assigned country codes (#863). CsvReferenceOf fills a CsvReference
'   for each of the CSV_REFERENCE_COUNT references between the files
'   (#864), which the engine's summary on Checks reads.
'   Allowed values, reserved keys and column lists are separated by "|",
'   which no listed value contains.
'
' COMPATIBILITY
'   Excel VBA; no references beyond the defaults. Numbers are literals with
'   a "." decimal point, which VBA reads the same in every locale.
'==============================================================================

'------------------------------------------------------------------------------
' MODULE SETTINGS
'------------------------------------------------------------------------------
    Option Explicit
    Option Private Module

'------------------------------------------------------------------------------
' MODULE CONSTANTS
'------------------------------------------------------------------------------
'''

SCHEMA_TYPES = '''
'------------------------------------------------------------------------------
' TYPES
'------------------------------------------------------------------------------
    'One column of a file.
        Public Type CsvColumn
            ColumnName          As String     'CSV column name
            Kind                As String     'id, text, code, flag, currency, lei, country, integer, number, date or datetime
            Required            As Boolean    'A blank value is an error
            Allowed             As String     'Allowed values of a code or flag; "" otherwise
            HasMin              As Boolean    'MinValue applies
            MinValue            As Double     'Smallest allowed value
            HasMinExclusive     As Boolean    'MinExclusive applies
            MinExclusive        As Double     'Values must be above it
            HasMax              As Boolean    'MaxValue applies
            MaxValue            As Double     'Largest allowed value
        End Type

    'One rule between fields of a record. "when": the Required columns must
    'be filled when every WhenColumns field equals its WhenValues value, and
    'the OtherwiseBlank columns blank otherwise; "after": the Later date must
    'be after the Earlier one; "above": the Later number above the Earlier.
        Public Type CsvRule
            Id                  As String     'Rule identifier
            Kind                As String     'when, after or above
            WhenColumns         As String     'Condition columns
            WhenValues          As String     'Their values, in the same order
            Required            As String     'Columns required when the condition holds
            OtherwiseBlank      As String     'Columns that must be blank otherwise
            Later               As String     'Column that must be after or above
            Earlier             As String     'Column it is compared with
            Columns             As String     'Every column the rule reads
        End Type

    'One file of the contract; its columns and rules are separate arrays.
        Public Type CsvSpec
            Kind                As String     'Trades, NettingSets, Counterparties, a bank file, RunHistory or ResultsHistory
            Sheet               As String     'Sheet the file carries
            Key                 As String     'Key column, or "|"-joined key columns
            ReservedKeys        As String     'Keys a record may not use
            MaxRecords          As Long       'Records per file
            Version             As Long       'Version of the file: its column set
            EarlierColumns      As String     'Earlier versions' column sets still read: "|"-joined, space-separated
            ColumnCount         As Long       'Number of columns
            RuleCount           As Long       'Number of rules
        End Type

    'One reference between files (#864): a column of the Kind file holds
    'the key of the References file. An orphan is a value that is no key
    'of it; an unreferenced row is a row of it that no row names.
        Public Type CsvReference
            Id                  As String     'Reference identifier
            Kind                As String     'File whose column refers
            ColumnName          As String     'The referring column
            References          As String     'File referred to, by its key
            OrphanSeverity      As String     'ERROR, WARNING or INFO
            OrphanCode          As String     'Checks code of an orphan
            UnreferencedSeverity As String    'ERROR, WARNING or INFO
            UnreferencedCode    As String     'Checks code of a row no row names
            FileRule            As String     'Portfolio rule judging it on import; "" for none
        End Type


'
'------------------------------------------------------------------------------
'
'                                  CONTRACT
'
'------------------------------------------------------------------------------
'

Public Function CsvSpecOf( _
    ByVal Kind As String, _
    ByRef Spec As CsvSpec, _
    ByRef Columns() As CsvColumn, _
    ByRef Rules() As CsvRule) _
    As Boolean
        Select Case Kind
'''

SCHEMA_FOOTER = '''        End Select

End Function


Private Sub SetColumn( _
    ByRef Column As CsvColumn, _
    ByVal ColumnName As String, _
    ByVal Kind As String, _
    ByVal Required As Boolean, _
    ByVal Allowed As String, _
    ByVal HasMin As Boolean, _
    ByVal MinValue As Double, _
    ByVal HasMinExclusive As Boolean, _
    ByVal MinExclusive As Double, _
    ByVal HasMax As Boolean, _
    ByVal MaxValue As Double)
        Column.ColumnName = ColumnName
        Column.Kind = Kind
        Column.Required = Required
        Column.Allowed = Allowed
        Column.HasMin = HasMin
        Column.MinValue = MinValue
        Column.HasMinExclusive = HasMinExclusive
        Column.MinExclusive = MinExclusive
        Column.HasMax = HasMax
        Column.MaxValue = MaxValue

End Sub


Private Sub SetRule( _
    ByRef Rule As CsvRule, _
    ByVal Id As String, _
    ByVal Kind As String, _
    ByVal WhenColumns As String, _
    ByVal WhenValues As String, _
    ByVal Required As String, _
    ByVal OtherwiseBlank As String, _
    ByVal Later As String, _
    ByVal Earlier As String, _
    ByVal Columns As String)
        Rule.Id = Id
        Rule.Kind = Kind
        Rule.WhenColumns = WhenColumns
        Rule.WhenValues = WhenValues
        Rule.Required = Required
        Rule.OtherwiseBlank = OtherwiseBlank
        Rule.Later = Later
        Rule.Earlier = Earlier
        Rule.Columns = Columns

End Sub
'''

REFERENCE_HEADER = '''

Public Function CsvReferenceOf( _
    ByVal Index As Long, _
    ByRef Reference As CsvReference) _
    As Boolean
        Select Case Index
'''

REFERENCE_FOOTER = '''            Case Else
                CsvReferenceOf = False
        End Select

End Function
'''


def header_constant_lines(contract: dict[str, Any]) -> list[str]:
    """The expected sheet headers of each file, "|"-separated in column order, an unread column empty (#756)."""
    lines = ["    'Sheet headers of each file in column order, separated by \"|\"; an",
             "    'empty entry is a column the engine does not read. The engine compares",
             "    'them with the header row, ignoring case, spaces, tabs and line breaks,",
             "    'and stops the run when one differs: a column was inserted, deleted or",
             "    'moved (#35)."]
    for kind, constant in HEADER_CONSTANTS.items():
        headers = ["" if c["name"] in UNREAD_COLUMNS else c["sheet_header"] for c in contract["files"][kind]["columns"]]
        text = joined(headers)
        if not text.isascii() or '"' in text:
            raise ValueError(f"{kind}: a sheet header a VBA constant cannot hold: {text}")
        pieces, piece = [], ""
        for header in headers:
            entry = header + "|"
            if piece and len(piece) + len(entry) > HEADER_PIECE:
                pieces.append(piece)
                piece = ""
            piece += entry
        pieces.append(piece)
        pieces[-1] = pieces[-1][:-1]
        body = " & _\n            ".join(f'"{p}"' for p in pieces)
        lines.append(f"        Public Const {constant} As String = _\n            {body}")
    return lines


def country_constant_lines(file_name: str) -> list[str]:
    """The assigned ISO 3166-1 alpha-2 codes, "|"-delimited at both ends, that a country must be (#863)."""
    codes = sorted(country_codes(file_name))
    if not codes or any(not re.fullmatch(r"[A-Z]{2}", code) for code in codes):
        raise ValueError(f"{file_name}: not a list of alpha-2 codes")
    pieces = ["|" + "|".join(codes[start:start + COUNTRY_PIECE]) for start in range(0, len(codes), COUNTRY_PIECE)]
    pieces[-1] += "|"
    body = " & _\n            ".join(f'"{piece}"' for piece in pieces)
    return ["    'The assigned ISO 3166-1 alpha-2 codes, from docs/csv/" + file_name + ", each between two",
            "    '\"|\": a country of a file or of the Counterparties sheet must be one (#863).",
            f"        Public Const CSV_COUNTRY_CODES As String = _\n            {body}"]


def schema_module(contract: dict[str, Any]) -> str:
    check_supported(contract)
    types = contract["types"]
    constants = [
        ("CSV_CONTRACT_VERSION", "Long", str(contract["contract_version"]), "Contract version"),
        ("CSV_DELIMITER", "String", vba_string(contract["format"]["delimiter"]), "Field separator"),
        ("CSV_MAX_BYTES", "Long", str(contract["format"]["max_bytes"]), "Largest file, in bytes"),
        ("CSV_MAX_DIGITS", "Long", str(contract["format"]["max_significant_digits"]), "Significant digits of a number"),
        ("CSV_ID_MAX_LENGTH", "Long", str(types["id"]["max_length"]), "Characters of an identifier"),
        ("CSV_ID_FORBIDDEN", "String", vba_string(types["id"]["forbidden"]), "Characters an identifier may not hold"),
        ("CSV_TEXT_MAX_LENGTH", "Long", str(types["text"]["max_length"]), "Characters of a text"),
        ("CSV_FLAG_VALUES", "String", vba_string(joined(types["flag"]["allowed"])), "Allowed values of a flag"),
        ("CSV_DATE_MIN", "String", vba_string(types["date"]["min"]), "Earliest date, yyyy-mm-dd"),
        ("CSV_DATE_MAX", "String", vba_string(types["date"]["max"]), "Latest date, yyyy-mm-dd"),
        ("CSV_REFERENCE_COUNT", "Long", str(len(foreign_keys(contract))), "References between files (#864)"),
    ]
    width = max(len(name) for name, _, _, _ in constants)
    lines = [SCHEMA_HEADER.rstrip("\n")]
    for name, kind, value, comment in constants:
        lines.append(f"        Public Const {name.ljust(width)} As {kind} = {value}    '{comment}")
    lines += country_constant_lines(types["country"]["codes"])
    lines += header_constant_lines(contract)
    lines.append(SCHEMA_TYPES.rstrip("\n"))
    for kind, spec in contract["files"].items():
        columns, rules = spec["columns"], spec.get("row_rules", [])
        lines += [f'            Case "{kind}"',
                  f'                Spec.Kind = "{kind}"',
                  f'                Spec.Sheet = {vba_string(spec["sheet"])}',
                  f'                Spec.Key = {vba_string(joined(key_columns(spec)))}',
                  f'                Spec.ReservedKeys = {vba_string(joined(spec.get("reserved_keys", [])))}',
                  f'                Spec.MaxRecords = {spec["max_records"]}',
                  f'                Spec.Version = {spec["version"]}',
                  f'                Spec.EarlierColumns = '
                  f'{vba_string(" ".join(joined(v["columns"]) for v in spec.get("earlier_versions", [])))}',
                  f'                Spec.ColumnCount = {len(columns)}',
                  f'                ReDim Columns(1 To {len(columns)})']
        for index, column in enumerate(columns, start=1):
            allowed = column.get("allowed", types["flag"]["allowed"] if column["type"] == "flag" else [])
            bounds = []
            for key in ("min", "min_exclusive", "max"):
                bounds += [vba_bool(key in column), vba_number(column.get(key, 0))]
            arguments = [vba_string(column["name"]), vba_string(column["type"]), vba_bool(column["required"]),
                         vba_string(joined(allowed))] + bounds
            lines.append(f"                SetColumn Columns({index}), " + ", ".join(arguments))
        lines.append(f"                Spec.RuleCount = {len(rules)}")
        if rules:
            lines.append(f"                ReDim Rules(1 To {len(rules)})")
        else:
            lines.append("                Erase Rules")
        for index, rule in enumerate(rules, start=1):
            if "when" in rule:
                values = [rule["id"], "when", joined(list(rule["when"])), joined(list(rule["when"].values())),
                          joined(rule["required"]), joined(rule["otherwise_blank"]), "", ""]
                names = list(rule["when"]) + rule["required"] + rule["otherwise_blank"]
            else:
                key = "after" if "after" in rule else "above"
                values = [rule["id"], key, "", "", "", "", rule[key][0], rule[key][1]]
                names = list(rule[key])
            unique = list(dict.fromkeys(names))
            arguments = [vba_string(value) for value in values + [joined(unique)]]
            lines.append(f"                SetRule Rules({index}), " + ", ".join(arguments))
        lines.append("                CsvSpecOf = True")
    lines.append(SCHEMA_FOOTER.rstrip("\n"))
    lines.append(REFERENCE_HEADER.rstrip("\n"))
    for index, (kind, reference) in enumerate(foreign_keys(contract), start=1):
        lines.append(f"            Case {index}")
        values = [("Id", reference["id"]), ("Kind", kind), ("ColumnName", reference["column"]),
                  ("References", reference["references"]), ("OrphanSeverity", reference["orphan_severity"]),
                  ("OrphanCode", reference["orphan_code"]),
                  ("UnreferencedSeverity", reference["unreferenced_severity"]),
                  ("UnreferencedCode", reference["unreferenced_code"]),
                  ("FileRule", reference.get("file_rule", ""))]
        lines += [f"                Reference.{name} = {vba_string(value)}" for name, value in values]
        lines.append("                CsvReferenceOf = True")
    lines.append(REFERENCE_FOOTER.rstrip("\n"))
    return "\r\n".join(lines) + "\r\n"


TESTS_HEADER = """Attribute VB_Name = "TEST_CsvReader"
'==============================================================================
' MODULE: TEST_CsvReader
'------------------------------------------------------------------------------
' GENERATED by tools/generate_csv_vba.py from tests/csv. Do not edit:
' change the fixtures or tests/csv/cases.json, portfolio.json,
' staged.json or context.json and regenerate. python tools/check.py
' fails when this file is out of date.
'
' PURPOSE
'   Check that the VBA reader CORE_CsvReader (#207) reports exactly the
'   findings the reference implementation tools/csv_contract.py pinned in
'   tests/csv/expected.json and tests/csv/cases.json: every fixture as
'   written, with a byte-order mark and with CRLF line ends, and every
'   inline case; that CheckPortfolio reports exactly the findings between
'   Trades records pinned in tests/csv/portfolio.json, and
'   CheckStagedRecords those about the rows of a staging sheet pinned in
'   tests/csv/staged.json, and CheckContext those that depend on Params
'   pinned in tests/csv/context.json (#209); that an
'   accepted file keeps every value as written; that
'   a file is read from disk and refused when too large from its size;
'   that a missing file, a malformed path and an unknown kind raise
'   ERR_CSV_READ; and that M_Main.ReadCsv_Silent reports an accepted and a
'   rejected file.
'
' USAGE
'   Run TEST_CsvReader.RunCsvReaderTests from the Immediate window. It
'   writes one file to the TEMP folder (K-SACCR_csv_reader_test.csv) and
'   deletes it; it touches no sheet.
'
' COMPATIBILITY
'   The file contents are embedded as hex, so the suite needs no file of
'   the repository at run time. Lines are longer than the house style
'   allows because each holds one piece of data.
'==============================================================================

'------------------------------------------------------------------------------
' MODULE SETTINGS
'------------------------------------------------------------------------------
    Option Explicit
    Option Private Module

'------------------------------------------------------------------------------
' MODULE CONSTANTS
'------------------------------------------------------------------------------
"""

TESTS_RUNNER = """

'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINT
'
'------------------------------------------------------------------------------
'

Public Sub RunCsvReaderTests()
        If Not TEST_Kit.BeginSuite("TEST_CsvReader", EXPECTED_CASES, EXPECTED_CHECKS) Then Exit Sub
"""

TESTS_FOOTER = r"""        CaseUnknownKind
        CaseMissingFile
        CaseFileRoundTrip
        CaseFileTooLarge
        CaseMalformedPath
        CaseSilentEntry
        TEST_Kit.EndSuite

End Sub


'
'------------------------------------------------------------------------------
'
'                                   RUNNERS
'
'------------------------------------------------------------------------------
'

Private Sub RunFixture( _
    ByVal FixtureName As String, _
    ByVal Kind As String, _
    ByVal HexText As String, _
    ByVal Expected As String, _
    ByVal ExpectedRecords As Long, _
    ByVal ExpectedValues As String, _
    ByVal ExpectedReadable As Boolean, _
    ByVal ExpectedKept As Long)
    'A fixture as written, with a byte-order mark and with CRLF line ends:
    'the same findings each time, and the same values but for CRLF, which
    'also changes the line breaks inside quoted fields.
    Dim Bytes()     As Byte    'The fixture
    Dim ByteCount   As Long    'Its length
    Dim Changed()   As Byte    'A variant of it
    Dim ChangedCount As Long   'Its length
        ByteCount = HexToBytes(HexText, Bytes)
        RunRead "fixture." & FixtureName, Kind, Bytes, ByteCount, 0, 0, Expected, ExpectedRecords, ExpectedValues, _
                ExpectedReadable, ExpectedKept
        ChangedCount = WithBom(Bytes, ByteCount, Changed)
        RunRead "fixture." & FixtureName & ".bom", Kind, Changed, ChangedCount, 0, 0, Expected, ExpectedRecords, ExpectedValues, _
                ExpectedReadable, ExpectedKept
        ChangedCount = WithCrLf(Bytes, ByteCount, Changed)
        RunRead "fixture." & FixtureName & ".crlf", Kind, Changed, ChangedCount, 0, 0, Expected, ExpectedRecords, "", _
                ExpectedReadable, ExpectedKept

End Sub


Private Sub RunInline( _
    ByVal CaseName As String, _
    ByVal Kind As String, _
    ByVal HexText As String, _
    ByVal MaxRecords As Long, _
    ByVal MaxBytes As Long, _
    ByVal Expected As String, _
    ByVal ExpectedRecords As Long, _
    ByVal ExpectedValues As String, _
    ByVal ExpectedReadable As Boolean, _
    ByVal ExpectedKept As Long)
    Dim Bytes()     As Byte    'The case's content
    Dim ByteCount   As Long    'Its length
        ByteCount = HexToBytes(HexText, Bytes)
        RunRead "case." & CaseName, Kind, Bytes, ByteCount, MaxRecords, MaxBytes, Expected, ExpectedRecords, ExpectedValues, _
                ExpectedReadable, ExpectedKept

End Sub


Private Sub RunRead( _
    ByVal CaseName As String, _
    ByVal Kind As String, _
    ByRef Bytes() As Byte, _
    ByVal ByteCount As Long, _
    ByVal MaxRecords As Long, _
    ByVal MaxBytes As Long, _
    ByVal Expected As String, _
    ByVal ExpectedRecords As Long, _
    ByVal ExpectedValues As String, _
    ByVal ExpectedReadable As Boolean, _
    ByVal ExpectedKept As Long)
    'One read: its findings and record count, and its values when given;
    'then the same bytes read with KeepRecords, as staging reads them
    '(#208): whether the file is readable and how many records it keeps.
    Dim Result      As CsvReadResult    'What the reader found
    Dim Values()    As String           'The records
    Dim Lines()     As Long             'Their lines
    Dim Findings()  As CsvFinding       'The findings
    Dim Actual      As String           'The findings, one per line
        On Error GoTo Unexpected
        TEST_Kit.BeginCase CaseName
        ReadCsvBytes Bytes, ByteCount, Kind, Result, Values, Lines, Findings, MaxRecords, MaxBytes
        Actual = FindingsText(Result, Findings)
        TEST_Kit.Check Actual = Expected, "findings [" & Replace(Actual, vbLf, ", ") & "], expected [" & Replace(Expected, vbLf, ", ") & "]"
        TEST_Kit.Check Result.RecordCount = ExpectedRecords, Result.RecordCount & " records, expected " & ExpectedRecords
        If Len(ExpectedValues) > 0 Then
            TEST_Kit.Check ValuesText(Result, Values) = ExpectedValues, "values differ from the file"
        End If
        ReadCsvBytes Bytes, ByteCount, Kind, Result, Values, Lines, Findings, MaxRecords, MaxBytes, True
        TEST_Kit.Check Result.Readable = ExpectedReadable And Result.RecordCount = ExpectedKept, _
                       "kept records: readable " & Result.Readable & ", " & Result.RecordCount & " records, expected " & _
                       ExpectedReadable & ", " & ExpectedKept
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub RunPortfolio( _
    ByVal CaseName As String, _
    ByVal HexText As String, _
    ByVal NettingSets As String, _
    ByVal Expected As String)
    'A Trades file read with KeepRecords, as staging reads it, then its
    'records checked against each other and the netting sets in
    'NettingSets, separated by "|" (#209).
    Dim Bytes()         As Byte             'The Trades file
    Dim ByteCount       As Long             'Its length
    Dim Result          As CsvReadResult    'What the reader found
    Dim Values()        As String           'The records
    Dim Lines()         As Long             'Their lines
    Dim Findings()      As CsvFinding       'The reader's findings
    Dim Portfolio       As CsvReadResult    'What CheckPortfolio found
    Dim Between()       As CsvFinding       'Its findings
    Dim IDs()           As String           'The netting sets
    Dim Parts           As Variant          'NettingSets split
    Dim Actual          As String           'The findings, one per line
    Dim n               As Long             'Netting-set counter
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "portfolio." & CaseName
        ByteCount = HexToBytes(HexText, Bytes)
        ReadCsvBytes Bytes, ByteCount, "Trades", Result, Values, Lines, Findings, 0, 0, True
        Parts = Split(NettingSets, "|")
        ReDim IDs(1 To UBound(Parts) + 1)
        For n = 0 To UBound(Parts)
            IDs(n + 1) = CStr(Parts(n))
        Next n
        CheckPortfolio Values, Lines, Result.RecordCount, IDs, UBound(Parts) + 1, Portfolio, Between
        Actual = FindingsText(Portfolio, Between)
        TEST_Kit.Check Actual = Expected, "findings [" & Replace(Actual, vbLf, ", ") & "], expected [" & Replace(Expected, vbLf, ", ") & "]"
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub RunStaged( _
    ByVal CaseName As String, _
    ByVal Kind As String, _
    ByVal RowText As String, _
    ByVal LineText As String, _
    ByVal MaxRecords As Long, _
    ByVal Expected As String)
    'Rows as a staging sheet holds them: fields separated by ChrW(31) and
    'rows by ChrW(30) in RowText, their CSV lines separated by "|" in
    'LineText; then their findings (#209).
    Dim RowParts    As Variant          'The rows
    Dim Fields      As Variant          'The fields of one row
    Dim LineParts   As Variant          'The lines
    Dim Values()    As String           'The rows in contract order
    Dim Lines()     As Long             'Their lines
    Dim Result      As CsvReadResult    'What CheckStagedRecords found
    Dim Findings()  As CsvFinding       'Its findings
    Dim Actual      As String           'The findings, one per line
    Dim r           As Long             'Row counter
    Dim c           As Long             'Field counter
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "staged." & CaseName
        RowParts = Split(RowText, ChrW(30))
        LineParts = Split(LineText, "|")
        Fields = Split(RowParts(0), ChrW(31))
        ReDim Values(1 To UBound(RowParts) + 1, 1 To UBound(Fields) + 1)
        ReDim Lines(1 To UBound(RowParts) + 1)
        For r = 0 To UBound(RowParts)
            Fields = Split(RowParts(r), ChrW(31))
            For c = 0 To UBound(Fields)
                Values(r + 1, c + 1) = CStr(Fields(c))
            Next c
            Lines(r + 1) = CLng(LineParts(r))
        Next r
        CheckStagedRecords Kind, Values, Lines, UBound(RowParts) + 1, Result, Findings, MaxRecords
        Actual = FindingsText(Result, Findings)
        TEST_Kit.Check Actual = Expected, "findings [" & Replace(Actual, vbLf, ", ") & "], expected [" & Replace(Expected, vbLf, ", ") & "]"
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub RunContextCase( _
    ByVal CaseName As String, _
    ByVal HexText As String, _
    ByVal AsOfText As String, _
    ByVal ReportingCurrency As String, _
    ByVal Regime As String, _
    ByVal CurrencyText As String, _
    ByVal FactorText As String, _
    ByVal NettingSetText As String, _
    ByVal FactorOnly As Boolean, _
    ByVal Expected As String)
    'A Trades file read with KeepRecords, as staging reads it, then its
    'records checked against a Params context (#209): the reporting date
    'as yyyy-mm-dd, the reporting currency and regime, the FX currencies
    'separated by "|", and the factors and netting sets as key=regime
    'separated by "|", a blank regime meaning both or no override.
    Dim Bytes()         As Byte             'The Trades file
    Dim ByteCount       As Long             'Its length
    Dim Result          As CsvReadResult    'What the reader found
    Dim Values()        As String           'The records
    Dim Lines()         As Long             'Their lines
    Dim Findings()      As CsvFinding       'The reader's findings
    Dim Context         As RunContext       'The Params context
    Dim Keys()          As String           'A list split, or its keys
    Dim Regimes()       As String           'Its regimes
    Dim SetIDs()        As String           'The netting sets
    Dim SetRegimes()    As String           'Their regime overrides
    Dim SetCount        As Long             'How many there are
    Dim Checked         As CsvReadResult    'What CheckContext found
    Dim Between()       As CsvFinding       'Its findings
    Dim Actual          As String           'The findings, one per line
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "context." & CaseName
        ByteCount = HexToBytes(HexText, Bytes)
        ReadCsvBytes Bytes, ByteCount, "Trades", Result, Values, Lines, Findings, 0, 0, True
        Context.AsOf = DateSerial(CLng(Left$(AsOfText, 4)), CLng(Mid$(AsOfText, 6, 2)), CLng(Right$(AsOfText, 2)))
        Context.ReportingCcy = ReportingCurrency
        Context.Regime = Regime
        SplitPairs CurrencyText, Keys, Regimes, Context.CurrencyCount
        Context.Currencies = Keys
        SplitPairs FactorText, Keys, Regimes, Context.FactorCount
        Context.FactorKeys = Keys
        Context.FactorRegimes = Regimes
        SplitPairs NettingSetText, SetIDs, SetRegimes, SetCount
        CheckContext Values, Lines, Result.RecordCount, Context, SetIDs, SetRegimes, SetCount, FactorOnly, _
                     Checked, Between
        Actual = FindingsText(Checked, Between)
        TEST_Kit.Check Actual = Expected, "findings [" & Replace(Actual, vbLf, ", ") & "], expected [" & Replace(Expected, vbLf, ", ") & "]"
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub SplitPairs( _
    ByVal ListText As String, _
    ByRef Keys() As String, _
    ByRef Regimes() As String, _
    ByRef Count As Long)
    'Entries separated by "|", each a key or key=regime; Keys and Regimes
    'from 1 to Count, a regime blank when the entry has none.
    Dim Parts       As Variant    'The entries
    Dim Equals      As Long       'Position of "=" in an entry; 0 for none
    Dim n           As Long       'Entry counter
        Parts = Split(ListText, "|")
        Count = UBound(Parts) + 1
        ReDim Keys(1 To Count)
        ReDim Regimes(1 To Count)
        For n = 0 To UBound(Parts)
            Equals = InStr(Parts(n), "=")
            If Equals = 0 Then
                Keys(n + 1) = CStr(Parts(n))
            Else
                Keys(n + 1) = Left$(Parts(n), Equals - 1)
                Regimes(n + 1) = Mid$(Parts(n), Equals + 1)
            End If
        Next n

End Sub


'
'------------------------------------------------------------------------------
'
'                                 FILE CASES
'
'------------------------------------------------------------------------------
'

Private Sub CaseUnknownKind()
    'A kind the contract does not define raises ERR_CSV_READ.
    Dim Bytes()     As Byte             'One header byte
    Dim Result      As CsvReadResult    'Not filled
    Dim Values()    As String           'Not filled
    Dim Lines()     As Long             'Not filled
    Dim Findings()  As CsvFinding       'Not filled
    Dim ErrorNumber As Long             'Error raised
        TEST_Kit.BeginCase "reader.unknown-kind"
        ReDim Bytes(0 To 0)
        Bytes(0) = 65
        On Error Resume Next
        ReadCsvBytes Bytes, 1, "Other", Result, Values, Lines, Findings
        ErrorNumber = Err.Number
        On Error GoTo 0
        TEST_Kit.Check ErrorNumber = ERR_CSV_READ, "error " & ErrorNumber & ", expected ERR_CSV_READ"

End Sub


Private Sub CaseMissingFile()
    'A file that does not exist raises ERR_CSV_READ.
    Dim Result      As CsvReadResult    'Not filled
    Dim Values()    As String           'Not filled
    Dim Lines()     As Long             'Not filled
    Dim Findings()  As CsvFinding       'Not filled
    Dim ErrorNumber As Long             'Error raised
        TEST_Kit.BeginCase "reader.missing-file"
        On Error Resume Next
        ReadCsvFile TestFolder() & Application.PathSeparator & "K-SACCR_csv_reader_missing.csv", "Trades", Result, Values, Lines, Findings
        ErrorNumber = Err.Number
        On Error GoTo 0
        TEST_Kit.Check ErrorNumber = ERR_CSV_READ, "error " & ErrorNumber & ", expected ERR_CSV_READ"

End Sub


Private Sub CaseFileRoundTrip()
    'The valid Trades fixture written to a file is read back whole.
    Dim Bytes()     As Byte             'The fixture
    Dim ByteCount   As Long             'Its length
    Dim TargetFile  As String           'The test file
    Dim Result      As CsvReadResult    'What the reader found
    Dim Values()    As String           'The records
    Dim Lines()     As Long             'Their lines
    Dim Findings()  As CsvFinding       'The findings
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "reader.file-round-trip"
        TargetFile = TestFolder() & Application.PathSeparator & "K-SACCR_csv_reader_test.csv"
        ByteCount = HexToBytes(RoundTripHex(), Bytes)
        WriteTestFile TargetFile, Bytes, ByteCount
        ReadCsvFile TargetFile, "Trades", Result, Values, Lines, Findings
        TEST_Kit.Check Result.Accepted, "the file was not accepted: " & FindingsText(Result, Findings)
        TEST_Kit.Check ValuesText(Result, Values) = RoundTripValues(), "values differ from the file"
        TEST_Kit.Check Lines(Result.RecordCount) = ROUND_TRIP_LAST_LINE, "last record on line " & Lines(Result.RecordCount)
        RemoveTestFile TargetFile
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        RemoveTestFile TargetFile

End Sub


Private Sub CaseFileTooLarge()
    'A file larger than the limit is refused from its size alone.
    Dim Bytes()     As Byte             'The fixture
    Dim ByteCount   As Long             'Its length
    Dim TargetFile  As String           'The test file
    Dim Result      As CsvReadResult    'What the reader found
    Dim Values()    As String           'Not filled
    Dim Lines()     As Long             'Not filled
    Dim Findings()  As CsvFinding       'The findings
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "reader.file-too-large"
        TargetFile = TestFolder() & Application.PathSeparator & "K-SACCR_csv_reader_test.csv"
        ByteCount = HexToBytes(RoundTripHex(), Bytes)
        WriteTestFile TargetFile, Bytes, ByteCount
        ReadCsvFile TargetFile, "Trades", Result, Values, Lines, Findings, ByteCount - 1
        TEST_Kit.Check FindingsText(Result, Findings) = "CSV-TOO-LARGE|0|0|", "findings [" & FindingsText(Result, Findings) & "]"
        TEST_Kit.Check Not Result.Accepted And Result.RecordCount = 0, "a file too large was accepted"
        RemoveTestFile TargetFile
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        RemoveTestFile TargetFile

End Sub


Private Sub CaseMalformedPath()
    'A path the file system rejects raises ERR_CSV_READ, not its own error.
    Dim Result      As CsvReadResult    'Not filled
    Dim Values()    As String           'Not filled
    Dim Lines()     As Long             'Not filled
    Dim Findings()  As CsvFinding       'Not filled
    Dim ErrorNumber As Long             'Error raised
        TEST_Kit.BeginCase "reader.malformed-path"
        On Error Resume Next
        ReadCsvFile TestFolder() & Application.PathSeparator & "K-SACCR|<bad>?.csv", "Trades", Result, Values, Lines, Findings
        ErrorNumber = Err.Number
        On Error GoTo 0
        TEST_Kit.Check ErrorNumber = ERR_CSV_READ, "error " & ErrorNumber & ", expected ERR_CSV_READ"

End Sub


Private Sub CaseSilentEntry()
    'M_Main.ReadCsv_Silent on an accepted and on a rejected file.
    Dim Bytes()     As Byte             'A fixture
    Dim ByteCount   As Long             'Its length
    Dim TargetFile  As String           'The test file
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "main.read-csv-silent"
        TargetFile = TestFolder() & Application.PathSeparator & "K-SACCR_csv_reader_test.csv"
        ByteCount = HexToBytes(RoundTripHex(), Bytes)
        WriteTestFile TargetFile, Bytes, ByteCount
        TEST_Kit.Check M_Main.ReadCsv_Silent("Trades", TargetFile) = ROUND_TRIP_RESULT & "; file=" & TargetFile, _
                       "accepted file: " & M_Main.ReadCsv_Silent("Trades", TargetFile)
        ByteCount = HexToBytes(RejectedHex(), Bytes)
        WriteTestFile TargetFile, Bytes, ByteCount
        TEST_Kit.Check M_Main.ReadCsv_Silent("Trades", TargetFile) = REJECTED_RESULT & "; file=" & TargetFile, _
                       "rejected file: " & M_Main.ReadCsv_Silent("Trades", TargetFile)
        RemoveTestFile TargetFile
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        RemoveTestFile TargetFile

End Sub


'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Function HexToBytes( _
    ByVal HexText As String, _
    ByRef Bytes() As Byte) _
    As Long
    'The bytes of HexText, two hex digits each; returns their number.
    Dim i       As Long    'Byte counter
        HexToBytes = Len(HexText) \ 2
        If HexToBytes = 0 Then
            Erase Bytes
            Exit Function
        End If
        ReDim Bytes(0 To HexToBytes - 1)
        For i = 0 To HexToBytes - 1
            Bytes(i) = CByte("&H" & Mid$(HexText, 2 * i + 1, 2))
        Next i

End Function


Private Function WithBom( _
    ByRef Bytes() As Byte, _
    ByVal ByteCount As Long, _
    ByRef Result() As Byte) _
    As Long
    'Bytes behind a UTF-8 byte-order mark; returns the new length.
    Dim i       As Long    'Byte counter
        ReDim Result(0 To ByteCount + 2)
        Result(0) = &HEF
        Result(1) = &HBB
        Result(2) = &HBF
        For i = 0 To ByteCount - 1
            Result(i + 3) = Bytes(i)
        Next i
        WithBom = ByteCount + 3

End Function


Private Function WithCrLf( _
    ByRef Bytes() As Byte, _
    ByVal ByteCount As Long, _
    ByRef Result() As Byte) _
    As Long
    'Bytes with every line feed preceded by a carriage return; returns the
    'new length.
    Dim i       As Long    'Byte counter
    Dim n       As Long    'Bytes written
        If ByteCount = 0 Then
            Erase Result
            Exit Function
        End If
        ReDim Result(0 To 2 * ByteCount - 1)
        For i = 0 To ByteCount - 1
            If Bytes(i) = 10 Then
                Result(n) = 13
                n = n + 1
            End If
            Result(n) = Bytes(i)
            n = n + 1
        Next i
        WithCrLf = n

End Function


Private Function FindingsText( _
    ByRef Result As CsvReadResult, _
    ByRef Findings() As CsvFinding) _
    As String
    'Every finding as code|line|record|column, one per line.
    Dim f       As Long    'Finding counter
        For f = 1 To Result.FindingCount
            FindingsText = FindingsText & IIf(f > 1, vbLf, "") & FindingText(Findings(f))
        Next f

End Function


Private Function ValuesText( _
    ByRef Result As CsvReadResult, _
    ByRef Values() As String) _
    As String
    'Every value of an accepted file: fields separated by ChrW(31) and
    'records by ChrW(30), control characters no accepted value holds.
    Dim r       As Long    'Record counter
    Dim c       As Long    'Column counter
        For r = 1 To Result.RecordCount
            If r > 1 Then ValuesText = ValuesText & ChrW(30)
            For c = 1 To Result.ColumnCount
                If c > 1 Then ValuesText = ValuesText & ChrW(31)
                ValuesText = ValuesText & Values(r, c)
            Next c
        Next r

End Function


Private Function TestFolder() As String
    'The TEMP folder, or the workbook's folder when TEMP is not set.
        TestFolder = Environ$("TEMP")
        If Len(TestFolder) = 0 Then
            TestFolder = ThisWorkbook.Path
        End If

End Function


Private Sub WriteTestFile( _
    ByVal TargetFile As String, _
    ByRef Bytes() As Byte, _
    ByVal ByteCount As Long)
    'Write the bytes to TargetFile, replacing it.
    Dim FileNumber  As Integer    'File number
        RemoveTestFile TargetFile
        FileNumber = FreeFile
        Open TargetFile For Binary Access Write As #FileNumber
        If ByteCount > 0 Then
            Put #FileNumber, 1, Bytes
        End If
        Close #FileNumber

End Sub


Private Sub RemoveTestFile( _
    ByVal TargetFile As String)
    'Delete a test file when it exists.
        On Error Resume Next
        If Len(TargetFile) > 0 Then
            If Len(Dir$(TargetFile, vbHidden)) > 0 Then
                SetAttr TargetFile, vbNormal
                Kill TargetFile
            End If
        End If
        Err.Clear

End Sub

"""

def hex_lines(variable: str, data: bytes) -> list[str]:
    text = data.hex().upper()
    if not text:
        return [f'        {variable} = ""']
    chunks = [text[i:i + 2 * HEX_PER_LINE] for i in range(0, len(text), 2 * HEX_PER_LINE)]
    return [f'        {variable} = "{chunks[0]}"'] + [f'        {variable} = {variable} & "{chunk}"' for chunk in chunks[1:]]


def pieces(value: str, size: int = 120) -> list[str]:
    """VBA string expressions that concatenate to value, each short enough for one line."""
    return [vba_string(value[i:i + size]) for i in range(0, len(value), size)]


def expected_lines(findings: list[list[Any]]) -> list[str]:
    """Statements that build Expected: every finding as code|line|record|column, one per line."""
    lines = ['        Expected = ""']
    for index, (code, line, record, column) in enumerate(findings):
        separator = "Expected & vbLf & " if index else ""
        lines.append(f"        Expected = {separator}{vba_string(f'{code}|{line}|{record}|{column}')}")
    return lines


def values_lines(variable: str, rows: list[dict[str, str]]) -> list[str]:
    """Statements that build every value: fields separated by ChrW(31), records by ChrW(30)."""
    lines = [f'        {variable} = ""']
    for r, row in enumerate(rows):
        for c, value in enumerate(row.values()):
            separator = "ChrW(30)" if r and not c else "ChrW(31)" if c else ""
            parts = ([separator] if separator else []) + pieces(value)
            for part in parts:
                lines.append(f"        {variable} = {variable} & {part}")
    return lines


def context_procedures(root: Path, contract: dict[str, Any]) -> list[tuple[str, list[str]]]:
    """A procedure for each case of tests/csv/context.json, after checking that the reference implementation still
    reports its findings: (name, lines)."""
    context_cases = json.loads((root / CONTEXT).read_text(encoding="utf-8"))["cases"]
    procedures: list[tuple[str, list[str]]] = []
    for number, case in enumerate(context_cases, start=1):
        data = str(case["text"]).encode("utf-8")
        staged, found = validate_records(data, "Trades", contract, keep_records=True)
        within = check_context(staged, case["netting_sets"], case["context"], contract, case["factor_only"])
        if not readable(found) or [[f.code, f.line, f.record, f.column] for f in within] != case["findings"]:
            raise ValueError(f"{CONTEXT}: case {case['name']}: findings differ; fix the case first")
        context = case["context"]
        entries = list(context["currencies"]) + [f"{k}={v}" for k, v in context["factors"].items()] + \
            [f"{k}={v}" for k, v in case["netting_sets"].items()]
        if not context["currencies"] or not context["factors"] or not case["netting_sets"] or \
                any("|" in entry or entry.count("=") > 1 for entry in entries):
            raise ValueError(f"{CONTEXT}: case {case['name']}: currencies, factors and netting sets must be given, "
                             "without '|' or a second '='")
        procedure = f"Context{number:02d}"
        lines = [f"Private Sub {procedure}()", f"    'Context case {case['name']}.",
                 "    Dim HexText     As String    'The Trades file", "    Dim Expected    As String    'Its findings"]
        lines += hex_lines("HexText", data) + expected_lines(case["findings"])
        arguments = [vba_string(case["name"]), "HexText", vba_string(context["as_of"]),
                     vba_string(context["reporting_currency"]), vba_string(context["regime"]),
                     vba_string("|".join(context["currencies"])),
                     vba_string("|".join(f"{k}={v}" for k, v in context["factors"].items())),
                     vba_string("|".join(f"{k}={v}" for k, v in case["netting_sets"].items())),
                     vba_bool(case["factor_only"]), "Expected"]
        chunks = [", ".join(arguments[i:i + 4]) for i in range(0, len(arguments), 4)]
        lines += [("        RunContextCase " if i == 0 else "                       ") + chunk + (", _" if i < len(chunks) - 1 else "")
                  for i, chunk in enumerate(chunks)]
        lines.append("")
        lines.append("End Sub")
        procedures.append((procedure, lines))
    return procedures


def tests_module(root: Path, contract: dict[str, Any]) -> str:
    expected = json.loads((root / EXPECTED).read_text(encoding="utf-8"))["fixtures"]
    cases = json.loads((root / CASES).read_text(encoding="utf-8"))["cases"]
    procedures: list[list[str]] = []
    calls: list[str] = []
    case_count = check_count = 0
    for number, (name, entry) in enumerate(sorted(expected.items()), start=1):
        data = (root / FIXTURES / name).read_bytes()
        rows, found = validate(data, entry["kind"], contract)
        if [[f.code, f.line, f.record, f.column] for f in found] != entry["findings"]:
            raise ValueError(f"{name}: findings differ from {EXPECTED}; fix the fixtures first")
        kept, _ = validate(data, entry["kind"], contract, keep_records=True)
        procedure = f"Fixture{number:02d}"
        calls.append(f"        {procedure}")
        lines = [f"Private Sub {procedure}()", f"    'Fixture {name}.", "    Dim HexText     As String    'The file",
                 "    Dim Expected    As String    'Its findings", "    Dim Values      As String    'Its values"]
        lines += hex_lines("HexText", data) + expected_lines(entry["findings"]) + values_lines("Values", rows)
        lines.append(f'        RunFixture {vba_string(name)}, "{entry["kind"]}", HexText, Expected, {entry["records"]}, Values, '
                     f'{vba_bool(readable(found))}, {len(kept)}')
        lines.append("")
        lines.append("End Sub")
        procedures.append(lines)
        case_count += 3
        check_count += 3 * 3 + (2 if rows else 0)
    for number, case in enumerate(cases, start=1):
        data = case_bytes(case)
        rows, found = validate(data, case["kind"], contract, max_records=case.get("max_records"),
                               max_bytes=case.get("max_bytes"))
        if [[f.code, f.line, f.record, f.column] for f in found] != case["findings"]:
            raise ValueError(f"{CASES}: case {case['name']}: findings differ; fix the case first")
        kept, _ = validate(data, case["kind"], contract, max_records=case.get("max_records"),
                           max_bytes=case.get("max_bytes"), keep_records=True)
        procedure = f"Case{number:02d}"
        calls.append(f"        {procedure}")
        lines = [f"Private Sub {procedure}()", f"    'Case {case['name']}.", "    Dim HexText     As String    'The content",
                 "    Dim Expected    As String    'Its findings", "    Dim Values      As String    'Its values"]
        lines += hex_lines("HexText", data) + expected_lines(case["findings"]) + values_lines("Values", rows)
        lines.append(f'        RunInline {vba_string(case["name"])}, "{case["kind"]}", HexText, {case.get("max_records", 0)}, '
                     f'{case.get("max_bytes", 0)}, Expected, {case["records"]}, Values, '
                     f'{vba_bool(readable(found))}, {len(kept)}')
        lines.append("")
        lines.append("End Sub")
        procedures.append(lines)
        case_count += 1
        check_count += 3 + (1 if rows else 0)
    portfolio = json.loads((root / PORTFOLIO).read_text(encoding="utf-8"))["cases"]
    for number, case in enumerate(portfolio, start=1):
        data = str(case["text"]).encode("utf-8")
        staged, found = validate_records(data, "Trades", contract, keep_records=True)
        between = check_portfolio(staged, case["netting_sets"], contract)
        if not readable(found) or [[f.code, f.line, f.record, f.column] for f in between] != case["findings"]:
            raise ValueError(f"{PORTFOLIO}: case {case['name']}: findings differ; fix the case first")
        if any("|" in key for key in case["netting_sets"]) or not case["netting_sets"]:
            raise ValueError(f"{PORTFOLIO}: case {case['name']}: netting sets must be given, without '|'")
        procedure = f"Portfolio{number:02d}"
        calls.append(f"        {procedure}")
        lines = [f"Private Sub {procedure}()", f"    'Portfolio case {case['name']}.",
                 "    Dim HexText     As String    'The Trades file", "    Dim Expected    As String    'Its findings"]
        lines += hex_lines("HexText", data) + expected_lines(case["findings"])
        lines.append(f'        RunPortfolio {vba_string(case["name"])}, HexText, {vba_string("|".join(case["netting_sets"]))}, '
                     "Expected")
        lines.append("")
        lines.append("End Sub")
        procedures.append(lines)
        case_count += 1
        check_count += 1
    staged_cases = json.loads((root / STAGED).read_text(encoding="utf-8"))["cases"]
    for number, case in enumerate(staged_cases, start=1):
        names = [column["name"] for column in contract["files"][case["kind"]]["columns"]]
        staged_rows = [(row["line"], row["values"]) for row in case["rows"]]
        found = check_staged(case["kind"], staged_rows, contract, max_records=case.get("max_records"))
        if [[f.code, f.line, f.record, f.column] for f in found] != case["findings"]:
            raise ValueError(f"{STAGED}: case {case['name']}: findings differ; fix the case first")
        procedure = f"Staged{number:02d}"
        calls.append(f"        {procedure}")
        lines = [f"Private Sub {procedure}()", f"    'Staged case {case['name']}.",
                 "    Dim RowText     As String    'The rows", "    Dim Expected    As String    'Their findings"]
        lines += values_lines("RowText", [{name: given.get(name, "") for name in names} for _, given in staged_rows])
        lines += expected_lines(case["findings"])
        lines.append(f'        RunStaged {vba_string(case["name"])}, "{case["kind"]}", RowText, '
                     f'{vba_string("|".join(str(line) for line, _ in staged_rows))}, {case.get("max_records", 0)}, Expected')
        lines.append("")
        lines.append("End Sub")
        procedures.append(lines)
        case_count += 1
        check_count += 1
    for procedure, lines in context_procedures(root, contract):
        calls.append(f"        {procedure}")
        procedures.append(lines)
        case_count += 1
        check_count += 1
    # The file cases: unknown kind 1, missing file 1, round trip 3, too large 2, malformed path 1,
    # ReadCsv_Silent 2.
    case_count += 6
    check_count += 1 + 1 + 3 + 2 + 1 + 2
    rejected = (root / FIXTURES / REJECTED_FIXTURE).read_bytes()
    _, rejected_found = validate(rejected, "Trades", contract)
    if not rejected_found:
        raise ValueError(f"{REJECTED_FIXTURE} must be rejected for the ReadCsv_Silent case")
    first = rejected_found[0]
    trip = (root / FIXTURES / "valid/trades.csv").read_bytes()
    trip_rows, trip_found = validate(trip, "Trades", contract)
    if trip_found or not trip_rows:
        raise ValueError("valid/trades.csv must be accepted for the file round trip")
    _, records = parse_records(trip)
    out = [TESTS_HEADER.rstrip("\n"),
           f"        Private Const EXPECTED_CASES    As Long = {case_count}    'Cases in a complete run",
           f"        Private Const EXPECTED_CHECKS   As Long = {check_count}    'Checks in a complete run",
           f"        Private Const ROUND_TRIP_LAST_LINE As Long = {records[-1].line}    'Line of the last record of valid/trades.csv",
           f'        Private Const ROUND_TRIP_RESULT As String = "RESULT=ACCEPTED; records={len(trip_rows)}"    \'ReadCsv_Silent on it',
           f'        Private Const REJECTED_RESULT   As String = "RESULT=REJECTED; findings={len(rejected_found)}; '
           f'first={first.code}|{first.line}|{first.record}|{first.column}"    \'ReadCsv_Silent on {REJECTED_FIXTURE}',
           TESTS_RUNNER.rstrip("\n")]
    out += calls
    out.append(TESTS_FOOTER.rstrip("\n"))
    out += ["", "", "'", "'" + "-" * 78, "'", "'" + "FILES AND CASES".center(78).rstrip(), "'", "'" + "-" * 78, "'", ""]
    for lines in procedures:
        out += lines + ["", ""]
    out += ["Private Function RoundTripHex() As String", "    'valid/trades.csv, for the file cases.",
            "    Dim HexText As String    'The file"]
    out += hex_lines("HexText", trip)
    out += ["        RoundTripHex = HexText", "", "End Function", "", "",
            "Private Function RoundTripValues() As String", "    'The values of valid/trades.csv.",
            "    Dim Values As String    'The values"]
    out += values_lines("Values", trip_rows)
    out += ["        RoundTripValues = Values", "", "End Function", "", "",
            "Private Function RejectedHex() As String", f"    '{REJECTED_FIXTURE}, for ReadCsv_Silent.",
            "    Dim HexText As String    'The file"]
    out += hex_lines("HexText", rejected)
    out += ["        RejectedHex = HexText", "", "End Function"]
    return "\r\n".join(out) + "\r\n"


def parse_records(data: bytes) -> tuple[str, list[Any]]:
    from csv_contract import decode, parse
    text, _ = decode(data)
    records, _ = parse(text or "")
    return text or "", records


def case_bytes(case: dict[str, Any]) -> bytes:
    """The content of an inline case: its hex bytes, or its text as UTF-8."""
    return bytes.fromhex(case["hex"]) if "hex" in case else str(case["text"]).encode("utf-8")


SPECIFICATION_HEADER = '''Attribute VB_Name = "CORE_ImportSpec"
'==============================================================================
' MODULE: CORE_ImportSpec
'------------------------------------------------------------------------------
' GENERATED by tools/generate_csv_vba.py from docs/csv/contract.json. Do not
' edit: change the contract or tools/import_spec.py and regenerate. python
' tools/check.py fails when this file is out of date.
'
' PURPOSE
'   Hold the CSV import specification (#473) for the workbook's export: the
'   page docs/csv/K-SACCR_Import_Specification.html, character for
'   character, and the contract's example NettingSets and Trades files that
'   the page shows.
'
' PUBLIC SURFACE
'   None outside this VBA project. ImportSpecificationText returns the page,
'   lines ended by a line feed; ImportSpecExample returns the example file
'   of "NettingSets" or "Trades", "" for another kind. IMPORT_SPEC_FILE is
'   the file name the export offers and IMPORT_SPEC_BYTES the page's length
'   in UTF-8 bytes, which the tests compare with the page they encode.
'
' COMPATIBILITY
'   Excel VBA; no references beyond the defaults. Characters outside
'   printable ASCII are written as ChrW calls, so the module is the same in
'   every code page.
'==============================================================================

'------------------------------------------------------------------------------
' MODULE SETTINGS
'------------------------------------------------------------------------------
    Option Explicit
    Option Private Module

'------------------------------------------------------------------------------
' MODULE CONSTANTS
'------------------------------------------------------------------------------
'''


def text_pieces(text: str) -> list[str]:
    """VBA expressions that together are text: each line in pieces of at most PIECE_LENGTH characters, a line
    feed after each line."""
    pieces: list[str] = []
    for line in text.split("\n")[:-1] if text.endswith("\n") else text.split("\n"):
        chunks = [line[i:i + PIECE_LENGTH] for i in range(0, len(line), PIECE_LENGTH)] or [""]
        pieces += [vba_string(chunk) for chunk in chunks[:-1]]
        pieces.append((vba_string(chunks[-1]) + " & vbLf") if chunks[-1] else "vbLf")
    return pieces


def specification_module(contract: dict[str, Any]) -> str:
    """CORE_ImportSpec: the specification page and the example files, built piece by piece in procedures of
    PIECES_PER_PART statements each."""
    page = render(contract)
    pieces = text_pieces(page)
    parts = [pieces[i:i + PIECES_PER_PART] for i in range(0, len(pieces), PIECES_PER_PART)]
    lines = [SPECIFICATION_HEADER.rstrip("\n"),
             f'        Public Const IMPORT_SPEC_FILE   As String = "{SPECIFICATION_FILE.format(version=contract["contract_version"])}"'
             "    'File name the export offers",
             f"        Public Const IMPORT_SPEC_BYTES  As Long = {len(page.encode('utf-8'))}"
             "    'Length of the page in UTF-8 bytes",
             "", "",
             "Public Function ImportSpecificationText() As String",
             "'",
             "'==============================================================================",
             "' PURPOSE",
             "'   The import specification page, lines ended by a line feed.",
             "'==============================================================================",
             "'",
             "    Dim Page    As String    'The page so far",
             "",
             *[f"        AppendPart{number} Page" for number in range(1, len(parts) + 1)],
             "        ImportSpecificationText = Page",
             "",
             "End Function",
             "",
             "",
             "Public Function ImportSpecExample( _",
             "    ByVal Kind As String) _",
             "    As String",
             "'",
             "'==============================================================================",
             "' PURPOSE",
             "'   The example file of Kind, \"NettingSets\" or \"Trades\", as the page",
             "'   shows it: the header and the example records, each line ended by a",
             "'   line feed; \"\" for another kind.",
             "'==============================================================================",
             "'",
             "    Dim Text    As String    'The file so far",
             "",
             "        Select Case Kind"]
    for kind in contract["files"]:
        lines.append(f'            Case "{kind}"')
        lines += [f"                Text = Text & {piece}" for piece in text_pieces(example_text(kind, contract))]
    lines += ["        End Select",
              "        ImportSpecExample = Text",
              "",
              "End Function"]
    for number, part in enumerate(parts, start=1):
        lines += ["", "",
                  f"Private Sub AppendPart{number}( _",
                  "    ByRef Page As String)",
                  "'",
                  f"'   Piece {number} of {len(parts)} of the page.",
                  "'",
                  *[f"        Page = Page & {piece}" for piece in part],
                  "",
                  "End Sub"]
    return "\r\n".join(lines) + "\r\n"


def generate(root: Path) -> dict[str, str]:
    contract = load_contract(root)
    modules = {SCHEMA: schema_module(contract), SPECIFICATION_MODULE: specification_module(contract),
               TESTS: tests_module(root, contract)}
    return {path: content.replace("\r\n", "\n").replace("\n", "\r\n") for path, content in modules.items()}


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    parser.add_argument("--check", action="store_true", help="fail if a module is out of date")
    options = parser.parse_args()
    root = options.root.resolve()
    try:
        modules = generate(root)
    except (OSError, ValueError, KeyError) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 2
    stale = []
    for path, content in modules.items():
        target = root / path
        if options.check:
            current = target.read_bytes().decode("cp1252").replace("\r\n", "\n") if target.exists() else None
            if current != content.replace("\r\n", "\n"):
                stale.append(path)
            continue
        target.write_bytes(content.encode("cp1252"))
        print(f"wrote {path}")
    if stale:
        print("out of date: " + ", ".join(stale) + "; run python tools/generate_csv_vba.py")
        return 1
    if options.check:
        print("generated CSV modules are up to date")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
