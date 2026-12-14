"""Deterministic tests of the references between the input files: their declaration in the CSV contract, the
reference implementation, the gate, the generated VBA, the engine's lines and the template's drop-downs (#864)."""
import copy
import json
import re
import unittest
import zipfile
from pathlib import Path
from typing import Any

import check_csv_contract as gate
import csv_contract as csv
import generate_csv_vba

ROOT = Path(__file__).resolve().parents[1]
CONTRACT: dict[str, Any] = csv.load_contract(ROOT)
ENGINE = (ROOT / "src" / "core" / "CORE_Engine.bas").read_bytes().decode("cp1252")
TEMPLATE = ROOT / "src" / "workbook" / "SACCR_Template.xlsx"
EXAMPLES = ROOT / "examples" / "pseudo-real"


def results(tables: dict[str, list[dict[str, str]]]) -> dict[str, tuple[list[tuple[int, str]], list[tuple[int, str]]]]:
    return {r.reference: (r.orphans, r.unreferenced) for r in csv.check_references(tables, CONTRACT)}


def trades(*netting_sets: str, trade_ids: list[str] | None = None) -> list[dict[str, str]]:
    ids = trade_ids if trade_ids is not None else [f"T{n}" for n in range(1, len(netting_sets) + 1)]
    return [{"trade_id": tid, "netting_set_id": ns} for tid, ns in zip(ids, netting_sets)]


def netting_sets(*rows: tuple[str, str]) -> list[dict[str, str]]:
    return [{"netting_set_id": ns, "counterparty_id": cp} for ns, cp in rows]


def counterparties(*ids: str) -> list[dict[str, str]]:
    return [{"counterparty_id": cp} for cp in ids]


def procedure(name: str) -> str:
    start = re.search(rf"^Private (?:Sub|Function) {name}\b", ENGINE, re.M)
    assert start is not None, name
    return ENGINE[start.start():ENGINE.index("\r\nEnd ", start.start())]


class DeclarationTests(unittest.TestCase):
    def test_the_contract_declares_both_references(self) -> None:
        found = {reference["id"]: (kind, reference) for kind, reference in csv.foreign_keys(CONTRACT)}
        self.assertEqual(set(found), {"trade-netting-set", "netting-set-counterparty"})
        kind, legs = found["trade-netting-set"]
        self.assertEqual((kind, legs["column"], legs["references"]), ("Trades", "netting_set_id", "NettingSets"))
        self.assertEqual((legs["orphan_severity"], legs["orphan_code"]), ("ERROR", "TR-NETTING-SET"))
        self.assertEqual((legs["unreferenced_severity"], legs["unreferenced_code"]), ("INFO", "NS-NO-TRADES"))
        self.assertEqual(legs["file_rule"], "netting-set-known")
        kind, sets = found["netting-set-counterparty"]
        self.assertEqual((kind, sets["column"], sets["references"]), ("NettingSets", "counterparty_id", "Counterparties"))
        self.assertEqual((sets["orphan_severity"], sets["orphan_code"]), ("WARNING", "NS-COUNTERPARTY-UNKNOWN"))
        self.assertEqual((sets["unreferenced_severity"], sets["unreferenced_code"]), ("INFO", "CP-NO-NETTING-SET"))
        self.assertNotIn("file_rule", sets)  # a NettingSets file may come before its counterparties

    def test_the_bank_files_keep_their_references_with_the_reconciliation(self) -> None:
        self.assertEqual({kind for kind, _ in csv.foreign_keys(CONTRACT)}, {"Trades", "NettingSets"})

    def test_the_existing_codes_keep_their_meaning(self) -> None:
        registry = json.loads((ROOT / "docs" / "diagnostics.json").read_text(encoding="utf-8"))["codes"]
        self.assertIn("#831", registry["NS-COUNTERPARTY-UNKNOWN"]["description"])
        self.assertEqual(registry["NS-NO-TRADES"]["description"], "Netting set has no trades - no EAD.")
        self.assertEqual(registry["CSV-NETTING-SET-UNKNOWN"]["status"], "active")
        for code in ("CP-NO-NETTING-SET", "REF-SUMMARY"):
            self.assertTrue(registry[code]["description"].startswith("INFO:"), code)


class ReferenceTests(unittest.TestCase):
    def test_no_orphan(self) -> None:
        found = results({"Trades": trades("NS-1", "NS-2"), "NettingSets": netting_sets(("NS-1", "CP-1"), ("NS-2", "CP-1")),
                         "Counterparties": counterparties("CP-1")})
        self.assertEqual(found, {"trade-netting-set": ([], []), "netting-set-counterparty": ([], [])})

    def test_one_orphan_and_several(self) -> None:
        found = results({"Trades": trades("NS-1", "NS-9"), "NettingSets": netting_sets(("NS-1", "")),
                         "Counterparties": []})
        self.assertEqual(found["trade-netting-set"], ([(2, "NS-9")], []))
        found = results({"Trades": trades("NS-8", "NS-1", "NS-9", "NS-8"), "NettingSets": netting_sets(("NS-1", ""))})
        self.assertEqual(found["trade-netting-set"], ([(1, "NS-8"), (3, "NS-9"), (4, "NS-8")], []))
        found = results({"NettingSets": netting_sets(("NS-1", "CP-X"), ("NS-2", "CP-Y"), ("NS-3", "CP-1")),
                         "Counterparties": counterparties("CP-1")})
        self.assertEqual(found["netting-set-counterparty"], ([(1, "CP-X"), (2, "CP-Y")], []))

    def test_a_blank_counterparty_id_is_not_linked_and_a_blank_netting_set_is_an_orphan(self) -> None:
        found = results({"Trades": trades("", "NS-1"), "NettingSets": netting_sets(("NS-1", ""), ("NS-2", "  ")),
                         "Counterparties": counterparties("CP-1")})
        self.assertEqual(found["netting-set-counterparty"], ([], [(1, "CP-1")]))
        self.assertEqual(found["trade-netting-set"], ([(1, "")], [(2, "NS-2")]))  # netting_set_id is required

    def test_ids_compare_case_insensitively_and_trimmed(self) -> None:
        found = results({"Trades": trades("ns-1 ", " Ns-2"), "NettingSets": netting_sets(("NS-1", "cp-a"), ("ns-2", "CP-A")),
                         "Counterparties": counterparties(" Cp-A")})
        self.assertEqual(found, {"trade-netting-set": ([], []), "netting-set-counterparty": ([], [])})

    def test_the_rows_that_no_row_names(self) -> None:
        found = results({"Trades": trades("NS-2"), "NettingSets": netting_sets(("NS-1", "CP-2"), ("NS-2", ""), ("NS-3", "")),
                         "Counterparties": counterparties("CP-1", "CP-2", "CP-3")})
        self.assertEqual(found["trade-netting-set"], ([], [(1, "NS-1"), (3, "NS-3")]))
        self.assertEqual(found["netting-set-counterparty"], ([], [(1, "CP-1"), (3, "CP-3")]))

    def test_a_repeated_or_missing_key_is_no_key(self) -> None:
        found = results({"Trades": trades("NS-1"), "NettingSets": netting_sets(("NS-1", ""), ("ns-1", ""), ("", ""))})
        self.assertEqual(found["trade-netting-set"], ([], []))  # the first NS-1 is named; the others are no key

    def test_a_row_without_its_own_key_links_but_is_no_orphan(self) -> None:
        found = results({"Trades": trades("NS-1", "NS-9", trade_ids=["", ""]), "NettingSets": netting_sets(("NS-1", ""))})
        self.assertEqual(found["trade-netting-set"], ([], []))
        found = results({"NettingSets": netting_sets(("", "CP-1"), ("", "CP-9")), "Counterparties": counterparties("CP-1")})
        self.assertEqual(found["netting-set-counterparty"], ([], []))

    def test_missing_files_are_empty(self) -> None:
        self.assertEqual(results({}), {"trade-netting-set": ([], []), "netting-set-counterparty": ([], [])})

    def test_the_pseudo_real_examples_hold_together(self) -> None:
        tables: dict[str, list[dict[str, str]]] = {}
        for kind, name in (("Trades", "K-SACCR_Trades_example.csv"), ("NettingSets", "K-SACCR_NettingSets_example.csv"),
                           ("Counterparties", "K-SACCR_Counterparties_example.csv")):
            rows, findings = csv.validate((EXAMPLES / name).read_bytes(), kind, CONTRACT)
            self.assertEqual(findings, [], name)
            tables[kind] = rows
        self.assertEqual([len(tables[k]) for k in ("Trades", "NettingSets", "Counterparties")], [18091, 728, 613])
        self.assertEqual(results(tables), {"trade-netting-set": ([], []), "netting-set-counterparty": ([], [])})


class GateTests(unittest.TestCase):
    def findings(self, change: Any) -> list[str]:
        contract = copy.deepcopy(CONTRACT)
        change(contract)
        return gate.check_references(ROOT, contract)

    def test_the_committed_declaration_passes(self) -> None:
        self.assertEqual(gate.check_references(ROOT, CONTRACT), [])

    def test_the_gate_fails_on_a_wrong_declaration(self) -> None:
        def change(contract: dict[str, Any]) -> None:
            legs = contract["files"]["Trades"]["foreign_keys"][0]
            legs["column"] = "no_such_column"
            legs["orphan_severity"] = "FATAL"
            legs["unreferenced_code"] = "NS-NOWHERE"
            legs["file_rule"] = "mtm-leg"
            legs["database"] = "sometimes"
            contract["files"]["NettingSets"]["foreign_keys"][0]["references"] = "Nowhere"
        found = self.findings(change)
        self.assertIn("Trades reference trade-netting-set: column 'no_such_column' is not a column of Trades", found)
        self.assertIn("Trades reference trade-netting-set: orphan severity 'FATAL' is not one of ERROR, WARNING, INFO",
                      found)
        self.assertIn("Trades reference trade-netting-set: unreferenced code NS-NOWHERE is not active in "
                      "docs/diagnostics.json", found)
        self.assertIn("Trades reference trade-netting-set: import rule 'mtm-leg' is not a portfolio rule on "
                      "'no_such_column'", found)
        self.assertIn("NettingSets reference netting-set-counterparty: file 'Nowhere' is not in the contract", found)
        self.assertIn("Trades reference trade-netting-set: database 'sometimes' is not one of enforced, not enforced",
                      found)

    def test_the_gate_fails_on_a_repeated_id_or_a_key_of_several_columns(self) -> None:
        def change(contract: dict[str, Any]) -> None:
            contract["files"]["NettingSets"]["foreign_keys"][0]["id"] = "trade-netting-set"
            contract["files"]["NettingSets"]["foreign_keys"][0]["references"] = "RunHistory"
        found = self.findings(change)
        self.assertIn("reference 'trade-netting-set' repeats", found)
        self.assertIn("NettingSets reference trade-netting-set: RunHistory has a key of several columns", found)

    def test_the_generated_module_and_the_document_follow_the_declaration(self) -> None:
        module = generate_csv_vba.schema_module(CONTRACT)
        self.assertIn("Public Const CSV_REFERENCE_COUNT  As Long = 2", module)
        for kind, reference in csv.foreign_keys(CONTRACT):
            self.assertIn(f'Reference.Id = "{reference["id"]}"', module)
            self.assertIn(f'Reference.OrphanCode = "{reference["orphan_code"]}"', module)
            self.assertIn(f'Reference.UnreferencedCode = "{reference["unreferenced_code"]}"', module)
        document = (ROOT / csv.DOCUMENT).read_text(encoding="utf-8")
        self.assertIn(csv.reference_table(CONTRACT), document)
        changed = copy.deepcopy(CONTRACT)
        changed["files"]["Trades"]["foreign_keys"][0]["description"] = "Changed."
        self.assertNotEqual(csv.with_tables(document, changed), document)


class EngineTests(unittest.TestCase):
    def test_the_summary_reads_the_generated_declaration(self) -> None:
        body = procedure("SummarizeReferences")
        self.assertIn("For Index = 1 To CSV_REFERENCE_COUNT", body)
        self.assertIn("CsvReferenceOf(Index, Reference)", body)
        self.assertIn("Case Reference.OrphanCode", body)
        self.assertIn("Case Reference.UnreferencedCode", body)
        self.assertIn("LogMsg DIAG_REF_SUMMARY, \"\", SEV_INFO, Spec.Sheet, Reference.Id", body)
        code = "\n".join(line for line in body.splitlines() if not line.lstrip().startswith("'"))
        self.assertNotIn("TR-NETTING-SET", code)  # no code is written twice

    def test_the_summary_follows_every_line_it_counts(self) -> None:
        calculate = ENGINE[ENGINE.index("Public Function Calculate("):ENGINE.index("Public Function TotalStatusText(")]
        order = [calculate.index(f"        {name}") for name in
                 ("CheckCounterparties", "ProcessTrades WriteOutputs", "ComputeNettingSets WriteOutputs",
                  "SummarizeReferences")]
        self.assertEqual(order, sorted(order))
        self.assertLess(calculate.index("SummarizeReferences"), calculate.index("Finish:"))

    def test_every_orphan_and_unreferenced_line_has_its_row(self) -> None:
        self.assertEqual(len(re.findall(r'LogMsg DIAG_NS_NO_TRADES, [^\r\n]*_\r\n\s+mNS\(k\)\.SheetRow', ENGINE)), 2)
        self.assertIn("mCpRows(Position)", procedure("CheckCounterparties"))
        self.assertIn(".SheetRow = RowNumber", procedure("LoadNettingSets"))
        trade_line = re.search(r"AddErr DIAG_TR_NETTING_SET[^\r\n]*", ENGINE)
        self.assertIsNotNone(trade_line)  # AddErr logs the trade's row (mDiagnosticTradeRow)

    def test_an_invalid_netting_set_without_legs_is_reported(self) -> None:
        body = procedure("ComputeNettingSets")
        invalid = body[body.index("If mNS(k).InputErrors > 0 Then"):body.index("If mNS(k).Rejected > 0 Then")]
        self.assertIn("If mNS(k).Trades + mNS(k).Rejected = 0 Then", invalid)
        self.assertIn("DIAG_NS_NO_TRADES", invalid)


class DropDownTests(unittest.TestCase):
    def setUp(self) -> None:
        with zipfile.ZipFile(TEMPLATE) as package:
            self.book = package.read("xl/workbook.xml").decode("utf-8")
            self.trades = package.read("xl/worksheets/sheet4.xml").decode("utf-8")
            self.netting_sets = package.read("xl/worksheets/sheet3.xml").decode("utf-8")

    def name(self, name: str) -> str:
        found = re.search(rf'<definedName name="{name}">([^<]*)</definedName>', self.book)
        self.assertIsNotNone(found, name)
        assert found is not None
        return found.group(1).replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"')

    def test_the_names_follow_the_rows(self) -> None:
        for name, sheet in (("NettingSets_IDs", "NettingSets"), ("Counterparties_IDs", "Counterparties")):
            column = f"{sheet}!$C$5:$C$10004"
            self.assertEqual(self.name(name),
                             f'{sheet}!$C$5:INDEX({column},MAX(1,IFERROR(LOOKUP(2,1/({column}<>""),'
                             f'ROW({column})-ROW({sheet}!$C$4)),1)))')

    def test_the_referring_columns_offer_the_ids_with_a_warning_only(self) -> None:
        rule = re.search(r'<x14:dataValidation (?:(?!</x14:dataValidation>).)*<xm:sqref>D5:D100004</xm:sqref>',
                         self.trades, re.S)
        self.assertIsNotNone(rule)
        assert rule is not None
        self.assertIn('type="list" errorStyle="warning"', rule.group(0))
        self.assertIn("<xm:f>NettingSets_IDs</xm:f>", rule.group(0))
        rule = re.search(r'<dataValidation [^>]*sqref="U5:U10004"[^>]*><formula1>([^<]*)</formula1>', self.netting_sets)
        self.assertIsNotNone(rule)
        assert rule is not None
        self.assertEqual(rule.group(1), "Counterparties_IDs")
        self.assertIn('type="list" errorStyle="warning"', rule.group(0))

    def test_the_counterparty_column_is_the_one_the_engine_reads(self) -> None:
        config = (ROOT / "src" / "core" / "CORE_Config.bas").read_text(encoding="cp1252")
        column = int(re.search(r"Public Const NS_CPTY_ID\s+As Long = (\d+)", config).group(1))  # type: ignore[union-attr]
        self.assertEqual(chr(ord("C") + column - 1), "U")


if __name__ == "__main__":
    unittest.main()
