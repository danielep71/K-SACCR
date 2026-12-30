#!/usr/bin/env python3
"""Check that a workbook package names no person and no local folder (#1094).

Reads each .xlsx or .xlsm as a zip and reports an author or company property,
the folder Excel records on saving, a local path in a cell, a comment or an
external link, and a comment author that --allow-author does not name. A
finding says where the value is and never repeats it, so that the output can
be shared. The VBA project, drawings and pictures are not read. Exit code: 0
clean, 1 findings, 2 a file could not be read. Standard library only.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
import zlib
from pathlib import Path
from typing import Iterable, Iterator
from urllib.parse import unquote
from xml.etree import ElementTree

# Drive letter, UNC share, macOS or Linux home folder, or a file: address.
LOCAL_PATH = re.compile(
    r"(?<![A-Za-z0-9])[A-Za-z]:[\\/]"
    r"|(?<![\\\w])\\\\[\w.$-]+\\"
    r"|(?<![\w.])/(?:Users|home)/[^/\s]"
    r"|\b(?i:file):[\\/]"
)

Finding = tuple[str, str]  # part, finding


def local_name(element: ElementTree.Element) -> str:
    """The tag without its namespace, the same in transitional and strict files."""
    return element.tag.rsplit("}", 1)[-1]


def named(root: ElementTree.Element, name: str) -> Iterator[ElementTree.Element]:
    return (element for element in root.iter() if local_name(element) == name)


def text_of(element: ElementTree.Element) -> str:
    """The text of a string item, its rich-text runs joined; phonetic hints left out."""
    parts = []
    for child in element:
        if local_name(child) == "t":
            parts.append(child.text or "")
        elif local_name(child) == "r":
            parts.extend(t.text or "" for t in child if local_name(t) == "t")
    return "".join(parts)


def property_findings(root: ElementTree.Element, names: Iterable[str],
                      allowed: frozenset[str]) -> Iterator[str]:
    for name in names:
        for element in named(root, name):
            value = (element.text or "").strip()
            if value and value not in allowed:
                yield f"property {name} is not empty"


def cell_findings(root: ElementTree.Element, shared: dict[int, bool],
                  used: set[int]) -> Iterator[str]:
    """One finding per cell that shows a local path: shared, inline or formula string."""
    for cell in named(root, "c"):
        kind, texts = cell.get("t"), []
        for child in cell:
            if kind == "s" and local_name(child) == "v":
                index = int(child.text or "-1")
                if shared.get(index):
                    used.add(index)
                    yield f"cell {cell.get('r', '?')} holds a local path"
            elif kind == "inlineStr" and local_name(child) == "is":
                texts.append(text_of(child))
            elif kind == "str" and local_name(child) == "v":
                texts.append(child.text or "")
        if any(LOCAL_PATH.search(text) for text in texts):
            yield f"cell {cell.get('r', '?')} holds a local path"


def check_package(path: Path, allowed: frozenset[str] = frozenset()) -> list[Finding]:
    """Return the findings of one workbook; raise ValueError if it is not one."""
    findings: list[Finding] = []
    with zipfile.ZipFile(path) as package:
        names = sorted(package.namelist())
        if "xl/workbook.xml" not in names:
            raise ValueError("not an .xlsx or .xlsm workbook: no xl/workbook.xml")

        def parse(part: str) -> ElementTree.Element:
            return ElementTree.fromstring(package.read(part))

        def add(part: str, found: Iterable[str]) -> None:
            findings.extend((part, finding) for finding in found)

        shared: dict[int, bool] = {}
        if "xl/sharedStrings.xml" in names:
            for index, item in enumerate(named(parse("xl/sharedStrings.xml"), "si")):
                shared[index] = bool(LOCAL_PATH.search(text_of(item)))
        used: set[int] = set()

        for part in names:
            if part == "docProps/core.xml":
                add(part, property_findings(parse(part), ("creator", "lastModifiedBy"), allowed))
            elif part == "docProps/app.xml":
                add(part, property_findings(parse(part), ("Company", "Manager"), frozenset()))
            elif part == "xl/workbook.xml":
                root = parse(part)
                add(part, ("absPath records the folder the file was saved from"
                           for _ in named(root, "absPath")))
                add(part, ("fileSharing names a user" for element in named(root, "fileSharing")
                           if element.get("userName", "") not in allowed | {""}))
            elif re.fullmatch(r"xl/worksheets/[^/]+\.xml", part):
                add(part, cell_findings(parse(part), shared, used))
            elif re.fullmatch(r"xl/(?:.+/)?comments?\d*\.xml", part):
                root = parse(part)
                add(part, (f"comment author {number} is not in the allow-list"
                           for number, author in enumerate(named(root, "author"), start=1)
                           if (author.text or "").strip() not in allowed | {""}))
                add(part, (f"comment {element.get('ref', '?')} holds a local path"
                           for element in named(root, "comment")
                           if LOCAL_PATH.search("".join(element.itertext()))))
            elif re.fullmatch(r"xl/threadedComments/[^/]+\.xml", part):
                add(part, (f"comment {element.get('ref', '?')} holds a local path"
                           for element in named(parse(part), "threadedComment")
                           if LOCAL_PATH.search("".join(element.itertext()))))
            elif re.fullmatch(r"xl/persons/[^/]+\.xml", part):
                for number, person in enumerate(named(parse(part), "person"), start=1):
                    identities = {person.get("displayName", ""), person.get("userId", "")}
                    if not identities <= allowed | {""}:
                        add(part, [f"comment person {number} is not in the allow-list"])
            elif part.endswith(".rels"):
                add(part, (f"external link {element.get('Id', '?')} points to a local path"
                           for element in named(parse(part), "Relationship")
                           if element.get("TargetMode") == "External"
                           and LOCAL_PATH.search(unquote(element.get("Target", "")))))

        add("xl/sharedStrings.xml",
            (f"string {index} holds a local path (no cell uses it)"
             for index, local in shared.items() if local and index not in used))
    return findings


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbooks", nargs="+", type=Path, help=".xlsx or .xlsm files")
    parser.add_argument("--allow-author", action="append", default=[], metavar="NAME",
                        help="an author name that may appear; repeat for more (default: none)")
    parser.add_argument("--json", action="store_true", help="print a JSON report")
    args = parser.parse_args(argv)
    findings: list[dict[str, str]] = []
    errors: list[dict[str, str]] = []
    for path in args.workbooks:
        try:
            found = check_package(path, frozenset(args.allow_author))
        except (OSError, ValueError, RuntimeError, NotImplementedError, zipfile.BadZipFile,
                zlib.error, ElementTree.ParseError) as error:
            errors.append({"file": str(path), "error": str(error)})
            continue
        findings.extend({"file": str(path), "part": part, "finding": finding}
                        for part, finding in found)
    status = "error" if errors else "fail" if findings else "pass"
    if args.json:
        print(json.dumps({"schema_version": 1, "status": status, "findings": findings,
                          "errors": errors}, indent=2))
    else:
        for item in findings:
            print(f"{item['file']}: {item['part']}: {item['finding']}")
        for item in errors:
            print(f"{item['file']}: could not be read: {item['error']}")
        print(f"Package privacy: {status.upper()} ({len(args.workbooks)} file(s), "
              f"{len(findings)} finding(s))")
    return 2 if errors else 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())
