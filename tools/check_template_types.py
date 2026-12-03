#!/usr/bin/env python3
"""Check the types of the workbook template's XML attributes and the uniqueness of
the macros that its buttons and Ribbon run, without running Excel (#856).

The template is edited by rewriting its XML, so a value of the wrong type can
slip in unseen: on #855 a row's height, 76.5, was written into its
``customHeight`` attribute, a boolean, and Excel opened the file with no repair
prompt but failed the next macro with error 1004. Every sheet part of
``src/workbook/SACCR_Template.xlsx`` is read, and an attribute is refused when
its value does not fit its type in the OOXML schema:

- a boolean (``customHeight``, ``hidden``, ``showGridLines``, the flags of
  ``sheetProtection`` and others) is ``0``, ``1``, ``true`` or ``false``;
- a number (``ht``, ``width``, ``s``, ``zoomScale`` and others) is a number,
  whole where the schema asks for an unsigned integer;
- a cell reference (``r`` of a cell, ``topLeftCell``) is a cell, a ``ref`` is a
  range and an ``sqref`` is a list of ranges;
- the type ``t`` of a cell is one of the schema's codes.

A finding names the sheet, the element and where it is, the attribute and the
value.

The macros of the template are the ``macro`` of each shape of its drawings
(the sheet buttons) and the callbacks of ``src/workbook/customUI14.xml`` (the
Ribbon). Each must be defined by exactly one procedure of the standard modules
of ``src/`` and ``tests/modules/``, whatever its visibility: on #855 a private
test helper named ``ClearCounterparties``, like the macro of the Counterparties
button, made Excel fail the next recalculation with error 1004. Procedures of
the same name that no button or Ribbon runs are not refused: the project has
many private helpers of the same name in different modules, which VBA allows."""
from __future__ import annotations

import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Iterable, Mapping
from pathlib import Path
from typing import Any

from _gatelib import parse_report_args, run_gate
from check_workbook_protection import TEMPLATE, sheet_parts

RIBBON = "src/workbook/customUI14.xml"
MODULE_GLOBS = ("src/**/*.bas", "tests/modules/*.bas")
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

BOOLEAN = "boolean"
UNSIGNED = "unsigned integer"
DOUBLE = "number"
CELL = "cell reference"
RANGE = "range"
SQREF = "list of ranges"
CELL_TYPE = "cell type"

# The attributes of each element of a worksheet that the schema types narrowly and that hand edits touch.
TYPES: dict[str, dict[str, str]] = {
    "row": {"r": UNSIGNED, "s": UNSIGNED, "ht": DOUBLE, "outlineLevel": UNSIGNED, "customHeight": BOOLEAN,
            "hidden": BOOLEAN, "customFormat": BOOLEAN, "collapsed": BOOLEAN, "thickTop": BOOLEAN,
            "thickBot": BOOLEAN, "ph": BOOLEAN},
    "col": {"min": UNSIGNED, "max": UNSIGNED, "width": DOUBLE, "style": UNSIGNED, "outlineLevel": UNSIGNED,
            "customWidth": BOOLEAN, "hidden": BOOLEAN, "bestFit": BOOLEAN, "collapsed": BOOLEAN,
            "phonetic": BOOLEAN},
    "c": {"r": CELL, "s": UNSIGNED, "t": CELL_TYPE, "cm": UNSIGNED, "vm": UNSIGNED, "ph": BOOLEAN},
    "sheetFormatPr": {"baseColWidth": UNSIGNED, "defaultColWidth": DOUBLE, "defaultRowHeight": DOUBLE,
                      "customHeight": BOOLEAN, "zeroHeight": BOOLEAN, "thickTop": BOOLEAN, "thickBottom": BOOLEAN,
                      "outlineLevelRow": UNSIGNED, "outlineLevelCol": UNSIGNED},
    "sheetView": {"windowProtection": BOOLEAN, "showFormulas": BOOLEAN, "showGridLines": BOOLEAN,
                  "showRowColHeaders": BOOLEAN, "showZeros": BOOLEAN, "rightToLeft": BOOLEAN,
                  "tabSelected": BOOLEAN, "showRuler": BOOLEAN, "showOutlineSymbols": BOOLEAN,
                  "defaultGridColor": BOOLEAN, "showWhiteSpace": BOOLEAN, "topLeftCell": CELL,
                  "colorId": UNSIGNED, "zoomScale": UNSIGNED, "zoomScaleNormal": UNSIGNED,
                  "zoomScaleSheetLayoutView": UNSIGNED, "zoomScalePageLayoutView": UNSIGNED,
                  "workbookViewId": UNSIGNED},
    "pane": {"xSplit": DOUBLE, "ySplit": DOUBLE, "topLeftCell": CELL},
    "selection": {"activeCell": CELL, "activeCellId": UNSIGNED, "sqref": SQREF},
    "sheetProtection": {name: BOOLEAN for name in (
        "sheet", "objects", "scenarios", "formatCells", "formatColumns", "formatRows", "insertColumns",
        "insertRows", "insertHyperlinks", "deleteColumns", "deleteRows", "selectLockedCells", "sort",
        "autoFilter", "pivotTables", "selectUnlockedCells")} | {"spinCount": UNSIGNED},
    "outlinePr": {"applyStyles": BOOLEAN, "summaryBelow": BOOLEAN, "summaryRight": BOOLEAN,
                  "showOutlineSymbols": BOOLEAN},
    "dimension": {"ref": RANGE},
    "mergeCell": {"ref": RANGE},
    "autoFilter": {"ref": RANGE},
    "hyperlink": {"ref": RANGE},
    "dataValidation": {"sqref": SQREF, "allowBlank": BOOLEAN, "showDropDown": BOOLEAN,
                       "showInputMessage": BOOLEAN, "showErrorMessage": BOOLEAN},
    "conditionalFormatting": {"sqref": SQREF},
    "f": {"ref": RANGE, "si": UNSIGNED, "aca": BOOLEAN, "dt2D": BOOLEAN, "dtr": BOOLEAN, "del1": BOOLEAN,
          "del2": BOOLEAN, "ca": BOOLEAN, "bx": BOOLEAN},
}

BOOLEANS = {"0", "1", "true", "false"}
CELL_TYPES = {"b", "d", "e", "inlineStr", "n", "s", "str"}
COLUMN = r"\$?[A-Z]{1,3}"
ROW = r"\$?[1-9][0-9]{0,6}"
CELL_REF = re.compile(rf"^{COLUMN}{ROW}$")
RANGE_REF = re.compile(rf"^(?:{COLUMN}{ROW}(?::{COLUMN}{ROW})?|{COLUMN}:{COLUMN}|{ROW}:{ROW})$")
UNSIGNED_TEXT = re.compile(r"^[0-9]+$")
DOUBLE_TEXT = re.compile(r"^[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?$")
LAST_COLUMN = 16384  # XFD, the widest a sheet can be

PROCEDURE = re.compile(
    r"^\s*(?:(?P<visibility>Public|Private|Friend)\s+)?(?:Static\s+)?"
    r"(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+(?P<name>[A-Za-z_][A-Za-z0-9_]*)",
    re.IGNORECASE)
MACRO_ATTRIBUTE = re.compile(r'\bmacro="([^"]*)"')
CALLBACK_ATTRIBUTE = re.compile(r'\b(?:on[A-Z]\w*|get[A-Z]\w*|loadImage)="([^"]+)"')


def column_index(letters: str) -> int:
    number = 0
    for letter in letters:
        number = number * 26 + ord(letter) - 64
    return number


def fits(kind: str, value: str) -> bool:
    """Whether an attribute's value is of the given schema type."""
    if kind == BOOLEAN:
        return value in BOOLEANS
    if kind == UNSIGNED:
        return bool(UNSIGNED_TEXT.match(value))
    if kind == DOUBLE:
        return bool(DOUBLE_TEXT.match(value))
    if kind == CELL_TYPE:
        return value in CELL_TYPES
    if kind == CELL:
        return bool(CELL_REF.match(value)) and column_index(re.sub(r"[^A-Z]", "", value)) <= LAST_COLUMN
    if kind == RANGE:
        return bool(RANGE_REF.match(value)) and all(
            column_index(letters) <= LAST_COLUMN for letters in re.findall(r"[A-Z]+", value))
    if kind == SQREF:
        parts = value.split()
        return bool(parts) and all(fits(RANGE, part) for part in parts)
    raise ValueError(f"unknown attribute type {kind}")


def where(element: ET.Element, tag: str) -> str:
    """Where an element is, as a person reads it: a row by its number, a cell or range by its reference."""
    for key in ("r", "ref", "sqref", "min"):
        value = element.get(key)
        if value is not None:
            if tag == "row":
                return f"row {value}"
            if tag == "col":
                return f"columns {value} to {element.get('max', value)}"
            return f"{tag} {value}"
    return tag


def type_findings(sheet: str, data: bytes) -> list[str]:
    """Every attribute of a worksheet part whose value does not fit its type."""
    findings = []
    for element in ET.fromstring(data).iter():
        if not element.tag.startswith(f"{{{MAIN}}}"):
            continue
        tag = element.tag.split("}", 1)[1]
        types = TYPES.get(tag)
        if not types:
            continue
        for name, kind in types.items():
            value = element.get(name)
            if value is not None and not fits(kind, value):
                article = "an" if kind[0] in "aeiou" else "a"
                findings.append(f"{sheet}: {where(element, tag)}: attribute {name}=\"{value}\" of <{tag}> "
                                f"is not {article} {kind}")
    return findings


def macro_names(drawings: Iterable[tuple[str, str]], ribbon: str) -> dict[str, str]:
    """The macros the template runs, each with where it is declared: the buttons of the drawings, whose macro
    is written [0]!Name or Module.Name, and the Ribbon's callbacks."""
    macros: dict[str, str] = {}
    for part, text in drawings:
        for value in MACRO_ATTRIBUTE.findall(text):
            name = value.split("!")[-1].strip("'").split(".")[-1]
            if name:
                macros.setdefault(name, f"a button of {part}")
    for value in CALLBACK_ATTRIBUTE.findall(ribbon):
        macros.setdefault(value.split(".")[-1], f"the Ribbon ({RIBBON})")
    return macros


def procedures(modules: Mapping[str, str]) -> dict[str, list[tuple[str, str]]]:
    """Each procedure name, case-insensitive, with the modules and visibilities that define it."""
    found: dict[str, list[tuple[str, str]]] = {}
    for module, text in modules.items():
        for line in text.splitlines():
            match = PROCEDURE.match(line)
            if match:
                visibility = (match.group("visibility") or "Public").capitalize()
                found.setdefault(match.group("name").lower(), []).append((module, visibility))
    return found


def macro_findings(macros: Mapping[str, str], modules: Mapping[str, str]) -> list[str]:
    """A macro of a button or of the Ribbon that no procedure, or more than one, of the standard modules defines."""
    defined = procedures(modules)
    findings = []
    for name in sorted(macros, key=str.lower):
        owners = defined.get(name.lower(), [])
        if not owners:
            findings.append(f"macro {name}, run by {macros[name]}, is defined by no procedure of the standard "
                            "modules: Excel cannot run it")
        elif len(owners) > 1:
            listed = ", ".join(f"{module} ({visibility})" for module, visibility in sorted(owners))
            findings.append(f"macro {name}, run by {macros[name]}, is defined by {len(owners)} procedures: "
                            f"{listed}. Excel cannot tell them apart; give the others another name")
    return findings


def module_texts(root: Path) -> dict[str, str]:
    texts = {}
    for pattern in MODULE_GLOBS:
        for path in sorted(root.glob(pattern)):
            texts[path.relative_to(root).as_posix()] = path.read_bytes().decode("cp1252")
    return texts


def run_check(root: Path) -> dict[str, Any]:
    findings: list[str] = []
    with zipfile.ZipFile(root / TEMPLATE) as archive:
        parts = sheet_parts(archive)
        for name, part in parts.items():
            findings += type_findings(name, archive.read(part))
        drawings = [(part, archive.read(part).decode("utf-8")) for part in sorted(archive.namelist())
                    if part.startswith("xl/drawings/") and part.endswith(".xml")]
    ribbon = (root / RIBBON).read_text(encoding="utf-8")
    macros = macro_names(drawings, ribbon)
    modules = module_texts(root)
    findings += macro_findings(macros, modules)
    return {"schema_version": 1, "status": "fail" if findings else "pass", "sheets": len(parts),
            "macros": len(macros), "modules": len(modules), "findings": findings}


def markdown_report(report: dict[str, Any]) -> str:
    lines = [f"Template types: {report['status'].upper()} ({report['sheets']} sheet(s), {report['macros']} "
             f"macro(s) of buttons and Ribbon, {report['modules']} standard module(s))"]
    lines.extend(report["findings"])
    return "\n".join(lines) + "\n"


def main() -> int:
    options = parse_report_args(sys.argv[1:], description=__doc__)
    return run_gate(options, build=lambda: run_check(options.root.resolve()),
                    markdown=markdown_report,
                    errors=(OSError, ValueError, KeyError, UnicodeDecodeError, zipfile.BadZipFile, ET.ParseError))


if __name__ == "__main__":
    raise SystemExit(main())
