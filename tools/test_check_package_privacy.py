#!/usr/bin/env python3
"""Tests of check_package_privacy.py (#1094). Every name and folder here is invented."""
from __future__ import annotations

import contextlib
import io
import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from check_package_privacy import LOCAL_PATH, check_package, main

TEMPLATE = Path(__file__).resolve().parents[1] / "src" / "workbook" / "SACCR_Template.xlsx"
PERSON = "Jane Example"
# Built from parts, so that check_local_paths finds no folder in this file.
FOLDER = "C:" + "\\Users\\example\\Downloads\\"
HOME = "/" + "home/example"
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def core(author: str = "", last: str = "") -> str:
    return ('<cp:coreProperties xmlns:cp="urn:cp" xmlns:dc="urn:dc">'
            f"<dc:creator>{author}</dc:creator><cp:lastModifiedBy>{last}</cp:lastModifiedBy>"
            "</cp:coreProperties>")


def sheet(cells: str) -> str:
    return f'<worksheet xmlns="{MAIN}"><sheetData><row r="1">{cells}</row></sheetData></worksheet>'


def comments(author: str, text: str = "note") -> str:
    return (f'<comments xmlns="{MAIN}"><authors><author>{author}</author></authors><commentList>'
            f'<comment ref="A1" authorId="0"><text><t>{text}</t></text></comment>'
            "</commentList></comments>")


CLEAN = {
    "xl/workbook.xml": f'<workbook xmlns="{MAIN}"/>',
    "docProps/core.xml": core(),
    "docProps/app.xml": "<Properties><Company></Company><Manager/></Properties>",
    "xl/sharedStrings.xml": f'<sst xmlns="{MAIN}"><si><t>https://example.org/home/page</t></si></sst>',
    "xl/worksheets/sheet1.xml": sheet('<c r="A1" t="s"><v>0</v></c>'),
}


class PackagePrivacyTests(unittest.TestCase):
    def setUp(self) -> None:
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = Path(folder.name) / "book.xlsm"

    def build(self, **parts: str) -> Path:
        with zipfile.ZipFile(self.path, "w") as package:
            for name, content in {**CLEAN, **parts}.items():
                package.writestr(name, content)
        return self.path

    def assert_finding(self, part: str, content: str, expected: str) -> None:
        findings = check_package(self.build(**{part: content}))
        self.assertEqual([(part, expected)], findings)

    def test_a_clean_package_passes(self) -> None:
        self.assertEqual([], check_package(self.build()))

    def test_author_properties(self) -> None:
        self.assert_finding("docProps/core.xml", core(author=PERSON), "property creator is not empty")
        self.assert_finding("docProps/core.xml", core(last=PERSON),
                            "property lastModifiedBy is not empty")
        path = self.build(**{"docProps/core.xml": core(PERSON, PERSON)})
        self.assertEqual([], check_package(path, frozenset({PERSON})))

    def test_company_and_manager(self) -> None:
        for name in ("Company", "Manager"):
            self.assert_finding("docProps/app.xml", f"<Properties><{name}>X</{name}></Properties>",
                                f"property {name} is not empty")

    def test_folder_and_file_sharing_user(self) -> None:
        self.assert_finding(
            "xl/workbook.xml",
            f'<workbook xmlns="{MAIN}" xmlns:x="urn:x15ac"><x:absPath url="{FOLDER}"/></workbook>',
            "absPath records the folder the file was saved from")
        self.assert_finding(
            "xl/workbook.xml",
            f'<workbook xmlns="{MAIN}"><fileSharing userName="{PERSON}"/></workbook>',
            "fileSharing names a user")

    def test_shared_string_is_reported_by_cell(self) -> None:
        # Split over two rich-text runs, as Excel may store it.
        parts = {"xl/sharedStrings.xml": f'<sst xmlns="{MAIN}"><si><r><t>C:</t></r>'
                                         "<r><t>\\data\\a.csv</t></r></si></sst>"}
        self.assertEqual([("xl/worksheets/sheet1.xml", "cell A1 holds a local path")],
                         check_package(self.build(**parts)))
        parts["xl/worksheets/sheet1.xml"] = sheet("")
        self.assertEqual([("xl/sharedStrings.xml", "string 0 holds a local path (no cell uses it)")],
                         check_package(self.build(**parts)))

    def test_inline_and_formula_strings(self) -> None:
        for cell in (f'<c r="B2" t="inlineStr"><is><t>{FOLDER}a.csv</t></is></c>',
                     f'<c r="B2" t="str"><f>X1</f><v>{HOME}/a.csv</v></c>'):
            self.assert_finding("xl/worksheets/sheet1.xml", sheet(cell), "cell B2 holds a local path")

    def test_path_forms(self) -> None:
        for text in (FOLDER, "d:/data", "\\\\server\\share\\a.csv", "/" + "Users/example/a",
                     "see " + HOME, "file:///tmp/a"):
            self.assertRegex(text, LOCAL_PATH)
        for text in ("https://example.org/home/x", "EUR/USD", "Ratio A: B", "a\\\\b", "docs/home/x"):
            self.assertNotRegex(text, LOCAL_PATH)

    def test_comments(self) -> None:
        self.assert_finding("xl/comments1.xml", comments(PERSON),
                            "comment author 1 is not in the allow-list")
        self.assert_finding("xl/comments/comment1.xml", comments("", FOLDER),
                            "comment A1 holds a local path")
        self.assert_finding("xl/threadedComments/threadedComment1.xml",
                            f'<T><threadedComment ref="C3"><text>{FOLDER}</text></threadedComment></T>',
                            "comment C3 holds a local path")
        self.assert_finding("xl/persons/person.xml",
                            f'<personList><person displayName="{PERSON}"/></personList>',
                            "comment person 1 is not in the allow-list")

    def test_external_link(self) -> None:
        self.assert_finding(
            "xl/externalLinks/_rels/externalLink1.xml.rels",
            '<Relationships><Relationship Id="rId1" TargetMode="External" '
            'Target="file:///C:%5CUsers%5Cexample%5Cbook.xlsx"/></Relationships>',
            "external link rId1 points to a local path")

    def run_main(self, *arguments: str) -> tuple[int, str]:
        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            code = main(list(arguments))
        return code, output.getvalue()

    def test_command_line_never_repeats_a_value(self) -> None:
        path = str(self.build(**{"docProps/core.xml": core(last=PERSON)}))
        code, text = self.run_main(path)
        self.assertEqual(1, code)
        self.assertIn(f"{path}: docProps/core.xml: property lastModifiedBy is not empty", text)
        self.assertNotIn(PERSON, text)
        code, text = self.run_main("--json", "--allow-author", PERSON, path)
        self.assertEqual((0, "pass"), (code, json.loads(text)["status"]))

    def test_a_file_that_is_no_workbook_does_not_pass(self) -> None:
        self.path.write_text("not a zip", encoding="utf-8")
        self.assertEqual(2, self.run_main(str(self.path))[0])
        with zipfile.ZipFile(self.path, "w") as package:
            package.writestr("other.txt", "")
        self.assertEqual(2, self.run_main(str(self.path))[0])

    def test_the_template_names_only_the_product_as_note_author(self) -> None:
        self.assertEqual([], check_package(TEMPLATE, frozenset({"K-SACCR"})))
        # Without the allow-list the only findings are those note authors.
        self.assertEqual({"comment author 1 is not in the allow-list"},
                         {finding for _, finding in check_package(TEMPLATE)})


if __name__ == "__main__":
    unittest.main()
