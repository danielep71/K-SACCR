"""Deterministic tests of the CSV input contract and its reference implementation (#206)."""
import json
import shutil
import tempfile
import unittest
import zipfile
from pathlib import Path
from typing import Any

import check_csv_contract as gate
import csv_contract as csv
import import_spec

ROOT = Path(__file__).resolve().parents[1]
CONTRACT: dict[str, Any] = csv.load_contract(ROOT)
NS_HEADER = csv.template_text("NettingSets", CONTRACT).rstrip("\n")
TR_HEADER = csv.template_text("Trades", CONTRACT).rstrip("\n")
NS_ROW = "NS-1;CPTY;Y;N;1;N;N;;0;0;0;0;;;;;;;"  # version 3: the sector and the counterparty ID blank
NS_V1_COLUMNS: list[str] = next(v["columns"] for v in CONTRACT["files"]["NettingSets"]["earlier_versions"]
                                 if v["version"] == 1)
NS_SECTOR = NS_HEADER.split(";").index("counterparty_sector")
CP_HEADER = csv.template_text("Counterparties", CONTRACT).rstrip("\n")
TR_ROW = "T1;NS-1;IR;;EUR;Linear;Long;;;;1000;EUR;0;;;2031-01-02;2031-01-02;;;;;;;;;;;"


def codes(data: str | bytes, kind: str = "NettingSets", **options: Any) -> list[tuple[str, int, int, str]]:
    raw = data.encode("utf-8") if isinstance(data, str) else data
    return [(f.code, f.line, f.record, f.column) for f in csv.validate(raw, kind, CONTRACT, **options)[1]]


COUNTRY_LIST = "docs/csv/iso3166-1.csv"  # the assigned country codes (#863)

class ParserTests(unittest.TestCase):
    def test_quoting_rules(self) -> None:
        records, findings = csv.parse('a;"b;c";"d ""e""";\r\n"multi\nline";x;;\n')
        self.assertEqual(findings, [])
        self.assertEqual([r.fields for r in records], [["a", "b;c", 'd "e"', ""], ["multi\nline", "x", "", ""]])
        self.assertEqual([r.line for r in records], [1, 2])

    def test_a_comma_does_not_separate_fields(self) -> None:
        records, findings = csv.parse("1,5;a,b\n")
        self.assertEqual((findings, [r.fields for r in records]), ([], [["1,5", "a,b"]]))

    def test_line_numbers_follow_quoted_line_breaks(self) -> None:
        records, _ = csv.parse('h\n"one\ntwo\nthree"\nnext\n')
        self.assertEqual([r.line for r in records], [1, 2, 5])

    def test_syntax_errors(self) -> None:
        for text, message in (('a"b\n', "quote inside"), ('"a"b\n', "after a closing quote"),
                              ('"open\n', "not closed"), ("a\rb\n", "carriage return")):
            with self.subTest(text=text):
                _, findings = csv.parse(text)
                self.assertEqual([f.code for f in findings], ["CSV-SYNTAX"])
                self.assertIn(message, findings[0].message)

    def test_last_record_needs_no_line_end(self) -> None:
        records, findings = csv.parse("a;b\nc;d")
        self.assertEqual((findings, [r.fields for r in records]), ([], [["a", "b"], ["c", "d"]]))


class EncodingTests(unittest.TestCase):
    def test_bom_and_crlf_variants_of_every_fixture_match_lf(self) -> None:
        for path in sorted((ROOT / gate.FIXTURES).glob("*/*.csv")):
            kind = {"trades": "Trades", "bank-netting-sets": "BankNettingSets", "bank-trades": "BankTrades"}.get(
                path.name.rsplit("-fields", 1)[0].removesuffix(".csv"), "Trades" if path.name.startswith("trades") else "NettingSets")
            plain = path.read_bytes()
            with self.subTest(path=path.name):
                expected = codes(plain, kind)
                self.assertEqual(codes(csv.BOM + plain, kind), expected)
                self.assertEqual(codes(plain.replace(b"\n", b"\r\n"), kind), expected)

    def test_the_bank_files_are_read_as_the_contract_says(self) -> None:
        names = [column["name"] for column in CONTRACT["files"]["BankNettingSets"]["columns"]]
        header = ";".join(names)

        def row(**fields: str) -> str:
            return ";".join(fields.get(name, "") for name in names)

        self.assertEqual(codes(f"{header}\n{row(netting_set_id='NS-1', regime='CRR')}\n", "BankNettingSets"), [])
        # A blank figure is not compared and is no finding; the ID and the regime are required.
        self.assertEqual(codes(f"{header}\n{row(ead='5')}\n", "BankNettingSets"),
                         [("CSV-REQUIRED", 2, 1, "netting_set_id"), ("CSV-REQUIRED", 2, 1, "regime")])
        self.assertEqual(codes(f"{header}\n{row(netting_set_id='N', regime='CRR', multiplier='-1')}\n", "BankNettingSets"),
                         [("CSV-RANGE", 2, 1, "multiplier")])
        # An ID absent from NettingSets is no finding of the file; a repeated one is.
        self.assertEqual([code for code, *_ in codes(
            f"{header}\n{row(netting_set_id='a', regime='CRR')}\n{row(netting_set_id='A', regime='BCBS')}\n",
            "BankNettingSets")], ["CSV-DUPLICATE-KEY"])
        # The limits are those of the contract (the sheets' formatted rows are fewer): a longer file is
        # rejected whole.
        for kind, limit in (("BankNettingSets", 10000), ("BankTrades", 50000)):
            self.assertEqual(CONTRACT["files"][kind]["max_records"], limit)
            columns = [column["name"] for column in CONTRACT["files"][kind]["columns"]]
            key = columns.index(CONTRACT["files"][kind]["key"])
            lines = [";".join(f"K{n}" if i == key else ("CRR" if columns[i] == "regime" else "") for i in range(len(columns)))
                     for n in range(limit + 1)]
            found = codes(";".join(columns) + "\n" + "\n".join(lines) + "\n", kind)
            self.assertEqual([code for code, *_ in found], ["CSV-TOO-MANY-RECORDS"], kind)
            self.assertEqual(codes(";".join(columns) + "\n" + "\n".join(lines[:limit]) + "\n", kind), [], kind)

    def test_invalid_utf8_and_nul(self) -> None:
        self.assertEqual(codes(NS_HEADER.encode() + b"\n\xff\n"), [("CSV-ENCODING", 0, 0, "")])
        self.assertEqual(codes(NS_HEADER + "\n\x00\n")[0][0], "CSV-ENCODING")

    def test_non_ascii_text_is_kept(self) -> None:
        rows, findings = csv.validate((NS_HEADER + "\n" + NS_ROW.replace("CPTY", "Société Générale")).encode(),
                                      "NettingSets", CONTRACT)
        self.assertEqual((findings, rows[0]["counterparty"]), ([], "Société Générale"))


class FileTests(unittest.TestCase):
    def test_empty_file_and_header_only(self) -> None:
        self.assertEqual(codes(b""), [("CSV-EMPTY", 1, 0, "")])
        self.assertEqual(codes(csv.BOM), [("CSV-EMPTY", 1, 0, "")])
        self.assertEqual(csv.validate((NS_HEADER + "\n").encode(), "NettingSets", CONTRACT), ([], []))

    def test_templates_round_trip(self) -> None:
        for kind in CONTRACT["files"]:
            with self.subTest(kind=kind):
                self.assertEqual(csv.validate(csv.template_text(kind, CONTRACT).encode(), kind, CONTRACT), ([], []))

    def test_a_header_error_stops_reading(self) -> None:
        bad_header = NS_HEADER.replace("netting_set_id", "bad_header")
        self.assertEqual(codes(bad_header + '\n"unclosed,quote\n'),
                         [("CSV-HEADER-UNKNOWN", 1, 0, "bad_header"), ("CSV-HEADER-MISSING", 1, 0, "netting_set_id")])
        self.assertEqual(codes(NS_HEADER + '\n"unclosed,quote\n'), [("CSV-SYNTAX", 2, 1, "")])

    def test_validate_records_gives_each_kept_record_its_line(self) -> None:
        text = TR_HEADER + "\n\n" + TR_ROW + "\n" + TR_ROW.replace("T1;", "T2;", 1) + "\n"
        rows, findings = csv.validate_records(text.encode(), "Trades", CONTRACT, keep_records=True)
        self.assertEqual([(line, row["trade_id"]) for line, row in rows], [(3, "T1"), (4, "T2")])
        self.assertEqual([f.code for f in findings], ["CSV-BLANK-RECORD"])

    def test_portfolio_finds_unknown_netting_sets_and_mtm_legs(self) -> None:
        row = dict(zip([c["name"] for c in CONTRACT["files"]["Trades"]["columns"]], TR_ROW.split(";")))
        legs = [(2, dict(row, trade_id="A", economic_trade_id="E1", mtm_leg="Y")),
                (3, dict(row, trade_id="B", economic_trade_id="E1", mtm_leg="N", asset_class="FX",
                          market_value_amount="7")),
                (0, dict(row, trade_id="C", netting_set_id="NS-9"))]
        found = csv.check_portfolio(legs, ["ns-1"], CONTRACT)
        self.assertEqual([(f.code, f.line, f.record, f.column) for f in found],
                         [("CSV-ECON-MTM-VALUE", 3, 2, "market_value_amount"),
                          ("CSV-NETTING-SET-UNKNOWN", 0, 3, "netting_set_id")])
        self.assertEqual(csv.check_portfolio(legs[:1], ["NS-1"], CONTRACT), [])

    def test_staged_rows_are_checked_by_position(self) -> None:
        row = dict(zip([c["name"] for c in CONTRACT["files"]["NettingSets"]["columns"]], NS_ROW.split(";")))
        rows = [(0, {}), (4, dict(row, margined="X")), (0, dict(row, netting_set_id="ns-1"))]
        found = csv.check_staged("NettingSets", rows, CONTRACT)
        self.assertEqual([(f.code, f.line, f.record, f.column) for f in found],
                         [("CSV-BLANK-RECORD", 0, 1, ""), ("CSV-ALLOWED", 4, 2, "margined"),
                          ("CSV-DUPLICATE-KEY", 0, 3, "netting_set_id")])
        self.assertEqual([(f.code, f.record) for f in csv.check_staged("NettingSets", rows, CONTRACT, 2)],
                         [("CSV-TOO-MANY-RECORDS", 3)])

    def test_value_findings_keep_the_records_for_staging(self) -> None:
        blank = ";" * NS_HEADER.count(";")
        text = (NS_HEADER + "\n" + NS_ROW.replace(";Y;", ";X;", 1) + "\n\n" + blank + "\n"
                + NS_ROW.replace("NS-1", "NS-2") + "\n")
        rows, findings = csv.validate(text.encode(), "NettingSets", CONTRACT, keep_records=True)
        self.assertEqual([(f.code, f.record) for f in findings],
                         [("CSV-ALLOWED", 1), ("CSV-BLANK-RECORD", 2), ("CSV-BLANK-RECORD", 3)])
        self.assertTrue(csv.readable(findings))
        self.assertEqual([r["netting_set_id"] for r in rows], ["NS-1", "NS-2"])
        self.assertEqual(csv.validate(text.encode(), "NettingSets", CONTRACT)[0], [])
        short = NS_HEADER + "\n" + NS_ROW + "\nNS-2;CPTY\n"
        rows, findings = csv.validate(short.encode(), "NettingSets", CONTRACT, keep_records=True)
        self.assertEqual(([f.code for f in findings], rows), (["CSV-FIELD-COUNT"], []))
        self.assertFalse(csv.readable(findings))

    def test_another_delimiter_is_one_finding(self) -> None:
        for other in (",", "\t"):
            with self.subTest(delimiter=other):
                text = NS_HEADER.replace(";", other) + "\n" + NS_ROW.replace(";", other) + "\n"
                self.assertEqual(codes(text), [("CSV-DELIMITER", 1, 0, "")])
        self.assertEqual(codes(NS_HEADER.replace(";", ",", 1) + "\n")[0], ("CSV-HEADER-UNKNOWN", 1, 0, "netting_set_id,counterparty"))

    def test_header_order_is_free_and_names_are_exact(self) -> None:
        names = NS_HEADER.split(";")
        values = NS_ROW.split(";")
        reordered = ";".join(reversed(names)) + "\n" + ";".join(reversed(values)) + "\n"
        rows, findings = csv.validate(reordered.encode(), "NettingSets", CONTRACT)
        self.assertEqual((findings, rows[0]["netting_set_id"]), ([], "NS-1"))
        self.assertEqual(codes(NS_HEADER.replace("margined", "Margined") + "\n"),
                         [("CSV-HEADER-UNKNOWN", 1, 0, "Margined"), ("CSV-HEADER-MISSING", 1, 0, "margined")])

    def test_a_version_1_netting_sets_file_reads_with_the_sector_blank(self) -> None:
        values = NS_ROW.split(";")[:len(NS_V1_COLUMNS)]
        text = ";".join(NS_V1_COLUMNS) + "\n" + ";".join(values) + "\n"
        rows, findings = csv.validate(text.encode(), "NettingSets", CONTRACT)
        self.assertEqual((findings, rows[0]["netting_set_id"], rows[0]["counterparty_sector"]), ([], "NS-1", ""))
        reordered = ";".join(reversed(NS_V1_COLUMNS)) + "\n" + ";".join(reversed(values)) + "\n"
        self.assertEqual(csv.validate(reordered.encode(), "NettingSets", CONTRACT), (rows, []))
        self.assertEqual(csv.validate(";".join(NS_V1_COLUMNS).encode() + b"\n", "NettingSets", CONTRACT), ([], []))

    def test_only_a_whole_version_1_header_is_version_1(self) -> None:
        short = ";".join(NS_V1_COLUMNS[:-1])
        self.assertEqual(codes(short + "\n"), [("CSV-HEADER-MISSING", 1, 0, "ccp_retains_variation_margin"),
                                              ("CSV-HEADER-MISSING", 1, 0, "counterparty_sector"),
                                              ("CSV-HEADER-MISSING", 1, 0, "counterparty_id")])
        repeated = ";".join(NS_V1_COLUMNS + ["qccp"])
        self.assertEqual(codes(repeated + "\n"), [("CSV-HEADER-DUPLICATE", 1, 0, "qccp"),
                                                 ("CSV-HEADER-MISSING", 1, 0, "counterparty_sector"),
                                                 ("CSV-HEADER-MISSING", 1, 0, "counterparty_id")])
        self.assertEqual(codes(";".join(NS_V1_COLUMNS) + "\n", kind="NettingSets"), [])
        self.assertEqual(codes(TR_HEADER.replace(";comment", "") + "\n", kind="Trades"),
                         [("CSV-HEADER-MISSING", 1, 0, "comment")])

    def test_the_sector_takes_the_finrep_codes(self) -> None:
        def row(sector: str) -> str:
            fields = NS_ROW.split(";")
            fields[NS_SECTOR] = sector
            return ";".join(fields)
        for sector in ("", "CB", "GG", "CI", "OFC", "NFC", "HH"):
            with self.subTest(sector=sector):
                self.assertEqual(codes(NS_HEADER + "\n" + row(sector) + "\n"), [])
        for sector in ("ci", "BANK", "CCP"):
            with self.subTest(sector=sector):
                self.assertEqual(codes(NS_HEADER + "\n" + row(sector) + "\n"),
                                 [("CSV-ALLOWED", 2, 1, "counterparty_sector")])

    def test_a_version_2_netting_sets_file_reads_with_the_counterparty_id_blank(self) -> None:
        version_2 = next(v["columns"] for v in CONTRACT["files"]["NettingSets"]["earlier_versions"] if v["version"] == 2)
        values = NS_ROW.split(";")[:len(version_2)]
        rows, findings = csv.validate((";".join(version_2) + "\n" + ";".join(values) + "\n").encode(),
                                      "NettingSets", CONTRACT)
        self.assertEqual((findings, rows[0]["counterparty_id"]), ([], ""))

    def test_a_version_1_counterparties_file_reads_with_the_investment_firm_blank(self) -> None:
        version_1 = next(v["columns"] for v in CONTRACT["files"]["Counterparties"]["earlier_versions"]
                         if v["version"] == 1)
        self.assertNotIn("investment_firm", version_1)
        rows, findings = csv.validate((";".join(version_1) + "\nCP-1;Name;NBFI;N;;;;;\n").encode(),
                                      "Counterparties", CONTRACT)
        self.assertEqual((findings, rows[0]["investment_firm"]), ([], ""))

    def test_a_counterparties_file_takes_an_lei_with_its_check_digits_and_a_country_code(self) -> None:
        def found(lei: str = "", country: str = "", limit: str = "", category: str = "",
                  national: str = "", firm: str = "") -> list[tuple[str, int, int, str]]:
            return codes(f"{CP_HEADER}\nCP-1;Name;{category};;{firm};{limit};{lei};{national};{country};\n",
                         kind="Counterparties")
        self.assertEqual(found("5493001KJTIIGC8Y1R12", "IT", "0", "CCP"), [])
        self.assertEqual(found("5493001KJTIIGC8Y1R13"), [("CSV-TYPE", 2, 1, "lei")])
        self.assertEqual(found("5493001kjtiigc8y1r12"), [("CSV-TYPE", 2, 1, "lei")])
        self.assertEqual(found(country="it"), [("CSV-TYPE", 2, 1, "country")])
        self.assertEqual(found(limit="-1"), [("CSV-RANGE", 2, 1, "internal_ead_limit")])
        self.assertEqual(found(category="Bank"), [("CSV-ALLOWED", 2, 1, "report_category")])
        self.assertEqual(found(national="GB01234567", country="GB"), [])  # the code used when there is no LEI
        self.assertEqual(found(national="=1+1"), [("CSV-FORMULA", 2, 1, "national_code")])
        self.assertEqual(found(firm="Y", category="NBFI"), [])                    # #873
        self.assertEqual(found(firm="X"), [("CSV-ALLOWED", 2, 1, "investment_firm")])
        self.assertTrue(csv.lei_checksum_ok("529900T8BM49AURSDO55"))
        self.assertFalse(csv.lei_checksum_ok("529900T8BM49AURSDO56"))

    def test_record_limit_rejects_the_whole_file(self) -> None:
        text = NS_HEADER + "\n" + "\n".join(NS_ROW.replace("NS-1", f"NS-{i}") for i in range(3)) + "\n"
        self.assertEqual(codes(text, max_records=2), [("CSV-TOO-MANY-RECORDS", 4, 3, "")])
        self.assertEqual(codes(text, max_records=3), [])

    def test_a_rejected_file_returns_no_records(self) -> None:
        text = NS_HEADER + "\n" + NS_ROW + "\n" + NS_ROW.replace("NS-1", "NS-2").replace(";Y;N;", ";X;N;") + "\n"
        rows, findings = csv.validate(text.encode(), "NettingSets", CONTRACT)
        self.assertEqual((rows, [f.code for f in findings]), ([], ["CSV-ALLOWED"]))


class FieldTests(unittest.TestCase):
    def check_trade(self, column: str, value: str) -> list[str]:
        names = TR_HEADER.split(";")
        values = TR_ROW.split(";")
        values[names.index(column)] = value
        return [code for code, _, _, _ in codes(TR_HEADER + "\n" + ";".join(values) + "\n", "Trades")]

    def test_numbers(self) -> None:
        for value in ("1000", "0.5", "1.25e6", "1E+7", "123456789012345", "1000000000000000000"):
            with self.subTest(value=value):
                self.assertEqual(self.check_trade("notional_amount", value), [])
        for value in ("+5", "1,000", "1,5", '"1;000"', "1 000", "0x10", ".5", "5.", "007", "1234567890123456", "NaN", "inf"):
            with self.subTest(value=value):
                self.assertEqual(self.check_trade("notional_amount", value), ["CSV-TYPE"])
        self.assertEqual(self.check_trade("market_value_amount", "-250000.75"), [])
        # A zero notional is accepted, as the engine accepts it; a negative one is not (#561).
        self.assertEqual(self.check_trade("notional_amount", "0"), [])
        self.assertEqual(self.check_trade("notional_amount", "-1"), ["CSV-RANGE"])
        for value in ("1e9999", "-1e309", "1e-9999", "1e308"):
            with self.subTest(value=value):
                self.assertIn(self.check_trade("market_value_amount", value), (["CSV-RANGE"],))
        self.assertEqual(self.check_trade("market_value_amount", "0e-9999"), [])

    def test_dates(self) -> None:
        self.assertEqual(self.check_trade("maturity_date", "2200-12-31"), [])
        for value in ("2031-1-2", "02/01/2031", "2031-02-29", "2031-01-02T00:00", "47756"):
            with self.subTest(value=value):
                self.assertEqual(self.check_trade("maturity_date", value), ["CSV-TYPE"])
        self.assertEqual(self.check_trade("maturity_date", "2201-01-01"), ["CSV-RANGE"])

    def test_identifiers_keep_leading_zeros_and_reject_formulas(self) -> None:
        self.assertEqual(self.check_trade("trade_id", "000123"), [])
        self.assertEqual(self.check_trade("trade_id", "=1+1"), ["CSV-FORMULA"])
        self.assertEqual(self.check_trade("trade_id", "-123"), ["CSV-FORMULA"])
        self.assertEqual(self.check_trade("trade_id", "A" * 65), ["CSV-LENGTH"])
        self.assertEqual(self.check_trade("trade_id", "T#1"), ["CSV-TYPE"])
        self.assertEqual(self.check_trade("comment", '"@SUM(A1)"'), ["CSV-FORMULA"])
        self.assertEqual(self.check_trade("comment", '"a\nb"'), [])
        for char in ("\x7f", "\x85", "\x9f"):
            with self.subTest(char=hex(ord(char))):
                self.assertEqual(self.check_trade("trade_id", "T" + char), ["CSV-TYPE"])
                self.assertEqual(self.check_trade("comment", "note" + char), ["CSV-TYPE"])

    def test_codes_are_exact(self) -> None:
        self.assertEqual(self.check_trade("instrument", "Option"), [])
        self.assertEqual(self.check_trade("instrument", "OPTION"), ["CSV-ALLOWED"])
        self.assertEqual(self.check_trade("mtm_leg", "y"), ["CSV-ALLOWED"])
        self.assertEqual(self.check_trade("notional_currency", "Eur"), ["CSV-TYPE"])


def netting_set(role: str, qccp: str = "", retains: str = "") -> str:
    values = NS_ROW.split(";")
    names = NS_HEADER.split(";")
    values[3] = role
    values[names.index("qccp")], values[names.index("ccp_retains_variation_margin")] = qccp, retains
    return NS_HEADER + "\n" + ";".join(values) + "\n"


class RowRuleTests(unittest.TestCase):
    def test_a_rule_is_not_judged_on_a_flawed_predicate(self) -> None:
        self.assertEqual(codes(netting_set("BAD", "Y", "N")), [("CSV-ALLOWED", 2, 1, "clearing_role")])

    def test_a_rule_is_not_judged_on_a_flawed_target(self) -> None:
        self.assertEqual(codes(netting_set("CCP", "BAD")), [("CSV-ALLOWED", 2, 1, "qccp")])

    def test_conditional_rule_both_ways(self) -> None:
        self.assertEqual([c[3] for c in codes(netting_set("CCP"))], ["ccp_retains_variation_margin", "qccp"])
        self.assertEqual(codes(netting_set("CCP", "Y", "N")), [])
        self.assertEqual([c[3] for c in codes(netting_set("CM", "Y"))], ["qccp"])



class ContextTests(unittest.TestCase):
    """The rules that depend on Params (#209), beyond the cases of tests/csv/context.json."""

    def test_every_context_rule_is_exercised_by_a_case(self) -> None:
        cases = json.loads((ROOT / "tests/csv/context.json").read_text(encoding="utf-8"))["cases"]
        found = {finding[0] for case in cases for finding in case["findings"]}
        self.assertEqual(found, {rule["code"] for rule in CONTRACT["context_rules"]})

    def test_pairs_are_read_as_the_engine_reads_them(self) -> None:
        self.assertEqual(csv.normalize_pair("usd/eur"), ("EUR", "USD"))
        self.assertEqual(csv.normalize_pair("EUR.USD"), ("EUR", "USD"))
        self.assertIsNone(csv.normalize_pair("EUR/EUR"))
        self.assertIsNone(csv.normalize_pair("EUR/US"))

    def test_an_invalid_override_reads_as_the_params_regime(self) -> None:
        names = [column["name"] for column in CONTRACT["files"]["Trades"]["columns"]]
        row = dict(zip(names, TR_ROW.replace(";IR;;EUR;", ";OT;;LONGEVITY;").split(";")))
        context = {"as_of": "2026-06-30", "reporting_currency": "EUR", "regime": "BCBS", "currencies": ["EUR"],
                   "factors": {"OT": "CRR"}}
        found = csv.check_context([(2, row)], {"NS-1": "EU"}, context, CONTRACT)
        self.assertEqual([(f.code, f.column) for f in found], [("CSV-CONTEXT-REGIME", "asset_class")])

class GateTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        for path in (csv.CONTRACT, csv.DOCUMENT, gate.CONFIG, gate.SCHEMA, gate.TEMPLATE, gate.EXPECTED, gate.CASES,
                     gate.PORTFOLIO, gate.STAGED, import_spec.SPECIFICATION, COUNTRY_LIST, gate.CURRENCIES,
                     gate.DIAGNOSTICS):
            (self.root / path).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy(ROOT / path, self.root / path)
        shutil.copytree(ROOT / csv.TEMPLATES, self.root / csv.TEMPLATES)
        for folder in ("valid", "invalid"):
            shutil.copytree(ROOT / gate.FIXTURES / folder, self.root / gate.FIXTURES / folder)

    def test_the_lists_sheet_must_hold_the_country_list(self) -> None:
        # The template's hidden Lists sheet and the contract's country list stay equal (#863).
        path = self.root / COUNTRY_LIST
        lines = path.read_text(encoding="utf-8").splitlines(keepends=True)
        path.write_text("".join(lines[:-1]), encoding="utf-8")
        self.assertTrue(any("Lists: the country list differs" in f for f in gate.run_check(self.root)["findings"]))

    def test_the_lists_sheet_must_hold_the_currency_list(self) -> None:
        # The template's hidden Lists sheet and docs/csv/currencies.csv stay equal (#875).
        path = self.root / gate.CURRENCIES
        text = path.read_text(encoding="utf-8")
        path.write_text(text.replace("Pound sterling", "British pound"), encoding="utf-8")
        self.assertTrue(any("Lists: the currency list differs" in f for f in gate.run_check(self.root)["findings"]))

    def test_the_currency_list_keeps_the_euro_first_and_the_codes_in_order(self) -> None:
        path = self.root / gate.CURRENCIES
        lines = path.read_text(encoding="utf-8").splitlines(keepends=True)
        path.write_text("".join([lines[0], lines[2], lines[1], *lines[3:]]), encoding="utf-8")
        self.assertTrue(any("not EUR first" in f for f in gate.run_check(self.root)["findings"]))

    def edit_contract(self, change: Any) -> None:
        path = self.root / csv.CONTRACT
        contract = json.loads(path.read_text(encoding="utf-8"))
        change(contract)
        path.write_text(json.dumps(contract), encoding="utf-8")

    def test_repository_passes(self) -> None:
        self.assertEqual(gate.run_check(self.root)["findings"], [])

    def test_portfolio_cases_must_match_the_reference(self) -> None:
        path = self.root / gate.PORTFOLIO
        cases = json.loads(path.read_text(encoding="utf-8"))
        cases["cases"][1]["findings"] = []
        path.write_text(json.dumps(cases), encoding="utf-8")
        self.assertIn(f"{gate.PORTFOLIO}: case 'netting-set-unknown': findings differ",
                      gate.run_check(self.root)["findings"])

    def test_staged_cases_must_match_the_reference(self) -> None:
        path = self.root / gate.STAGED
        cases = json.loads(path.read_text(encoding="utf-8"))
        cases["cases"][1]["findings"] = []
        cases["cases"][2]["rows"][0]["values"]["no_such_column"] = "x"
        path.write_text(json.dumps(cases), encoding="utf-8")
        findings = gate.run_check(self.root)["findings"]
        self.assertIn(f"{gate.STAGED}: case 'row-added-by-hand': findings differ", findings)
        self.assertIn(f"{gate.STAGED}: case 'blank-row-between' names unknown column(s) ['no_such_column']", findings)

    def test_portfolio_rules_must_name_known_codes_and_columns(self) -> None:
        def change(contract: dict[str, Any]) -> None:
            contract["portfolio_rules"][0]["code"] = "CSV-NOWHERE"
            contract["portfolio_rules"][1]["columns"].append("no_such_column")
        self.edit_contract(change)
        findings = gate.run_check(self.root)["findings"]
        self.assertIn("portfolio rule netting-set-known: code CSV-NOWHERE is not in errors", findings)
        self.assertIn("portfolio rule mtm-leg names unknown column 'no_such_column'", findings)

    def test_context_rules_must_name_known_codes_and_columns(self) -> None:
        def change(contract: dict[str, Any]) -> None:
            contract["context_rules"][0]["code"] = "CSV-NOWHERE"
            contract["context_rules"][1]["columns"].append("no_such_column")
            contract["context_rules"][2]["id"] = contract["context_rules"][3]["id"]
        self.edit_contract(change)
        findings = gate.run_check(self.root)["findings"]
        self.assertIn("context rule matured: code CSV-NOWHERE is not in errors", findings)
        self.assertIn("context rule expired names unknown column 'no_such_column'", findings)
        self.assertIn("context rule 'currency' repeats", findings)

    def test_versions_must_be_consistent(self) -> None:
        def change(contract: dict[str, Any]) -> None:
            netting_sets = contract["files"]["NettingSets"]
            earlier = netting_sets["earlier_versions"][0]
            earlier["columns"] = [n for n in earlier["columns"] if n != "netting_set_id"] + ["no_such_column"]
            earlier["version"] = 3
            contract["files"]["Trades"]["version"] = 3
        self.edit_contract(change)
        findings = gate.run_check(self.root)["findings"]
        self.assertIn("NettingSets version 3: not an earlier version", findings)
        self.assertIn("NettingSets version 3: template 'K-SACCR_NettingSets_v2.csv' does not end in _v3.csv", findings)
        self.assertIn("NettingSets version 3: column 'no_such_column' is not a current column", findings)
        self.assertIn("NettingSets version 3: required column 'netting_set_id' is missing", findings)
        self.assertIn("Trades: template 'K-SACCR_Trades_v1.csv' does not end in _v3.csv", findings)

    def test_allowed_values_must_match_the_template(self) -> None:
        self.edit_contract(lambda c: c["files"]["Trades"]["columns"][5]["allowed"].append("Swap"))
        self.assertTrue(any("instrument: allowed values" in f for f in gate.run_check(self.root)["findings"]))

    def test_sheet_headers_must_match_the_engine(self) -> None:
        self.edit_contract(lambda c: c["files"]["NettingSets"]["columns"][2].update(sheet_header="Margin flag"))
        findings = gate.run_check(self.root)["findings"]
        self.assertIn(f"NettingSets: sheet headers differ from NS_HEADERS in {gate.SCHEMA}", findings)

    def test_templates_must_be_regenerated(self) -> None:
        self.edit_contract(lambda c: c["files"]["NettingSets"]["columns"][1].update(name="counterparty_name"))
        self.assertTrue(any("is not what the contract generates" in f for f in gate.run_check(self.root)["findings"]))

    def test_export_constants_must_match_the_contract(self) -> None:
        config = self.root / gate.CONFIG
        text = config.read_bytes()
        config.write_bytes(text.replace(b'"K-SACCR_Trades_v1.csv"', b'"K-SACCR_Trades.csv"')
                           .replace(b'"trade_id;netting_set_id;', b'"netting_set_id;trade_id;'))
        findings = gate.run_check(self.root)["findings"]
        self.assertIn(f"Trades: CSV_TR_FILE in {gate.CONFIG} differs from the template name K-SACCR_Trades_v1.csv",
                      findings)
        self.assertIn(f"Trades: CSV_TR_HEADER in {gate.CONFIG} differs from the contract's header line", findings)
        self.assertFalse(any(f.startswith("NettingSets: CSV_") for f in findings))

    def test_delimiter_must_be_the_parsers(self) -> None:
        self.edit_contract(lambda c: c["format"].update(delimiter=","))
        self.assertIn("format: delimiter ',' is not the parser's ';'", gate.run_check(self.root)["findings"])

    def edit_template(self, part: str, change: Any) -> None:
        path = self.root / gate.TEMPLATE
        with zipfile.ZipFile(path) as package:
            parts = {item: package.read(item) for item in package.namelist()}
        parts[part] = change(parts[part].decode("utf-8")).encode("utf-8")
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as package:
            for item, data in parts.items():
                package.writestr(item, data)

    def test_staging_sheet_must_follow_the_contract(self) -> None:
        self.edit_template("xl/workbook.xml", lambda x: x.replace("Import_Trades!$C$9", "Import_Trades!$C$8"))
        self.edit_contract(lambda c: c["files"]["NettingSets"]["columns"].reverse())
        findings = gate.run_check(self.root)["findings"]
        self.assertIn("Trades: ImportTrades_Header is 'Import_Trades!$C$8', not Import_Trades!$C$9", findings)
        self.assertIn("NettingSets: the Import_NettingSets header row differs from the contract's sheet headers",
                      findings)
        self.assertIn("NettingSets: the CSV names above the Import_NettingSets header row differ from the "
                      "contract's columns", findings)

    def test_fixture_outcomes_are_pinned(self) -> None:
        (self.root / gate.FIXTURES / "valid/extra.csv").write_text(NS_HEADER + "\n", encoding="utf-8")
        self.assertIn(f"{gate.FIXTURES}/valid/extra.csv: no entry in {gate.EXPECTED}",
                      gate.run_check(self.root)["findings"])


if __name__ == "__main__":
    unittest.main()
