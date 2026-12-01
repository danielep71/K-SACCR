#!/usr/bin/env python3
"""The parameters of the workbook template, for the Settings pages of the desktop preview (#871).

    python tools/preview_params.py            # write desktop/preview/demo_params.json
    python tools/preview_params.py --check    # fail when the file is not what the template gives

The desktop preview reads no workbook. Its Settings pages (Run Settings, Supervisory
Parameters, FX Rates) show the values of the template's Params sheet, which this tool
extracts with the standard library only: the run settings (the user's choices), the
regulatory parameters and the supervisory-factor table, the FX table with its source and
price date, the closing days of the calendar, and the currency list of the hidden Lists
sheet (#875). Each cell is found from the workbook name the VBA code reads (AsOfDate,
SF_Table, FX_Table, Holiday_Table, Lists_Currency, ...), never from a row number. The
allowed values of a setting are those of the cell's data validation, read through the
workbook name of a list drawn from another sheet.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from datetime import date, timedelta
from pathlib import Path
from typing import Any
from xml.etree import ElementTree

import template_layout as layout

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = Path("src/workbook/SACCR_Template.xlsx")
OUTPUT = Path("desktop/preview/demo_params.json")
MAIN = layout.MAIN
EPOCH = date(1899, 12, 30)

# The settings a user chooses for a run (the yellow cells of Params), in the order of the page.
RUN_SETTINGS = ("AsOfDate", "ReportingCcy", "Regime", "DaycountConvention", "YearConvention", "Calendar",
                "WeekendMask")
# The regulatory parameters (the grey cells of Params), in the order of the sheet.
PARAMETERS = ("Alpha", "MultiplierFloor", "BusinessDaysPerYear", "MinMaturityBD", "SDFloorBD",
              "MPORFloorBilateral", "MPORFloorCleared", "MPORFloorLarge", "BasisFactor", "VolatilityFactor",
              "IRCorrBucket12", "IRCorrBucket23", "IRCorrBucket13", "IRBucketOffset", "LambdaThresholdIR",
              "LambdaThresholdCO")
DATES = {"AsOfDate"}
SF_COLUMNS = ("key", "asset_class", "category", "factor", "correlation", "option_volatility",
              "commodity_hedging_set", "regimes", "reference")


class Template:
    """The Params sheet of the template: typed cell values by row and column."""

    def __init__(self, path: Path) -> None:
        self.package = zipfile.ZipFile(path)
        self.names = layout.defined_names(self.package)
        shared = ElementTree.fromstring(self.package.read("xl/sharedStrings.xml"))
        self.strings = ["".join(t.text or "" for t in item.iter(MAIN + "t")) for item in shared.findall(MAIN + "si")]
        self.sheet = ElementTree.fromstring(self.package.read(self.sheet_part("Params")))
        self.cells = self.read_cells(self.sheet)
        self.others: dict[str, dict[tuple[int, int], Any]] = {"Params": self.cells}

    def read_cells(self, sheet: ElementTree.Element) -> dict[tuple[int, int], Any]:
        """The typed values of a sheet, by row and column."""
        cells: dict[tuple[int, int], Any] = {}
        for cell in sheet.iter(MAIN + "c"):
            match = re.match(r"([A-Z]+)(\d+)$", cell.get("r", ""))
            if match:
                cells[(int(match.group(2)), layout.column_number(match.group(1)))] = self.value(cell)
        return cells

    def sheet_cells(self, name: str) -> dict[tuple[int, int], Any]:
        """The typed values of another sheet of the template, read once."""
        if name not in self.others:
            self.others[name] = self.read_cells(ElementTree.fromstring(self.package.read(self.sheet_part(name))))
        return self.others[name]

    def named_column(self, name: str) -> list[Any]:
        """The non-blank values of a one-column workbook name, on whatever sheet it is."""
        match = re.match(r"'?([^'!]+)'?!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$", self.names[name])
        if match is None:
            raise ValueError(f"{name} is not a range of one column: {self.names[name]}")
        cells, column = self.sheet_cells(match.group(1)), layout.column_number(match.group(2))
        values = [cells.get((row, column)) for row in range(int(match.group(3)), int(match.group(5)) + 1)]
        return [value for value in values if value not in (None, "")]

    def sheet_part(self, name: str) -> str:
        book = ElementTree.fromstring(self.package.read("xl/workbook.xml"))
        rels = ElementTree.fromstring(self.package.read("xl/_rels/workbook.xml.rels"))
        relation = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        for sheet in book.iter(MAIN + "sheet"):
            if sheet.get("name") == name:
                target = next(r.get("Target", "") for r in rels if r.get("Id") == sheet.get(relation))
                return "xl/" + target.lstrip("/").removeprefix("xl/")
        raise ValueError(f"{TEMPLATE}: sheet {name} not found")

    def value(self, cell: ElementTree.Element) -> Any:
        """The cell's value as the workbook holds it: text, a number, a boolean, or None."""
        kind = cell.get("t")
        node = cell.find(MAIN + "v")
        if kind == "inlineStr":
            return "".join(t.text or "" for t in cell.iter(MAIN + "t"))
        if node is None or node.text is None:
            return None
        text = node.text
        if kind == "s":
            return self.strings[int(text)]
        if kind == "b":
            return text == "1"
        if kind in ("str", "e"):
            return text
        number = float(text)
        return int(number) if number.is_integer() else number

    def corner(self, name: str) -> tuple[int, int]:
        """The row and column of the top-left cell of a workbook name."""
        cell = layout.named_cell(self.package, name)
        return cell.row, layout.column_number(cell.column)

    def at(self, row: int, column: int) -> Any:
        return self.cells.get((row, column))

    def named(self, name: str) -> Any:
        return self.at(*self.corner(name))

    def table(self, name: str, width: int) -> list[list[Any]]:
        """The rows below the header row of a table name, down to the first blank key."""
        row, column = self.corner(name)
        rows: list[list[Any]] = []
        while self.at(row + 1 + len(rows), column) not in (None, ""):
            line = row + 1 + len(rows)
            rows.append([self.at(line, column + offset) for offset in range(width)])
        return rows

    def choices(self) -> dict[str, list[str]]:
        """The allowed values of each list validation of the sheet, by its top-left cell."""
        found: dict[str, list[str]] = {}
        for validation in self.sheet.iter(MAIN + "dataValidation"):
            formula = validation.find(MAIN + "formula1")
            if validation.get("type") != "list" or formula is None or not formula.text:
                continue
            text = formula.text
            if text.startswith('"'):
                values = text.strip('"').split(",")
            elif text in self.names:
                values = [str(value) for value in self.named_column(text)]
            else:
                match = re.match(r"\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$", text)
                if match is None:
                    continue
                column = layout.column_number(match.group(1))
                values = [str(self.at(r, column)) for r in range(int(match.group(2)), int(match.group(4)) + 1)
                          if self.at(r, column) not in (None, "")]
            for reference in (validation.get("sqref") or "").split():
                found[reference.split(":")[0]] = values
        return found


def iso(serial: Any) -> str | None:
    """A date serial of the workbook as yyyy-mm-dd."""
    if isinstance(serial, (int, float)):
        return (EPOCH + timedelta(days=int(serial))).isoformat()
    return None


def text(value: Any) -> str:
    return "" if value is None else str(value)


def entry(template: Template, code: str, choices: dict[str, list[str]]) -> dict[str, Any]:
    """One parameter of Params: code, description, value, reference and allowed values."""
    row, column = template.corner(code)
    value = template.at(row, column)
    item: dict[str, Any] = {
        "code": code,
        "description": text(template.at(row, column - 1)),
        "value": iso(value) if code in DATES else value,
        "reference": text(template.at(row, column + 1)),
    }
    allowed = choices.get(f"{layout.column_letters(column)}{row}")
    if allowed:
        item["choices"] = allowed
    return item


def currencies(template: Template) -> list[dict[str, str]]:
    """The currency list of the Lists sheet (#875): each code of Lists_Currency with the name beside it."""
    row, column = template.corner("Lists_Currency")
    sheet = template.names["Lists_Currency"].split("!")[0].strip("'")
    cells = template.sheet_cells(sheet)
    codes = template.named_column("Lists_Currency")
    return [{"code": text(code), "name": text(cells.get((row + offset, column + 1)))}
            for offset, code in enumerate(codes)]


def build(root: Path = ROOT) -> dict[str, Any]:
    """The preview's parameters, from the template."""
    template = Template(root / TEMPLATE)
    choices = template.choices()
    sf_table = [dict(zip(SF_COLUMNS, row, strict=True)) for row in template.table("SF_Table", len(SF_COLUMNS))]
    fx_table = [{"code": text(code), "description": text(description), "units_per_reporting_ccy": rate}
                for code, description, rate in template.table("FX_Table", 3)]
    holidays = [{"date": iso(day), "description": text(note)} for day, note in template.table("Holiday_Table", 2)]
    return {
        "source": f"{TEMPLATE.as_posix()}, sheet Params (#871); generated by tools/preview_params.py",
        "run_settings": [entry(template, code, choices) for code in RUN_SETTINGS],
        "parameters": [entry(template, code, choices) for code in PARAMETERS],
        "sf_table": sf_table,
        "fx_source": text(template.named("FX_Source")),
        "fx_price_date": iso(template.named("FX_PriceDate")),
        "fx_table": fx_table,
        "holidays": holidays,
        "currencies": currencies(template),
    }


def render(data: dict[str, Any]) -> str:
    return json.dumps(data, indent=2, ensure_ascii=False) + "\n"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--root", type=Path, default=ROOT)
    parser.add_argument("--check", action="store_true", help="fail when the file differs from the template")
    args = parser.parse_args(argv)
    root = args.root.resolve()
    expected = render(build(root))
    target = root / OUTPUT
    if args.check:
        current = target.read_text(encoding="utf-8") if target.is_file() else None
        if current != expected:
            print(f"{OUTPUT.as_posix()} is not what the template gives; run python tools/preview_params.py")
            return 1
        print(f"{OUTPUT.as_posix()} matches {TEMPLATE.as_posix()}")
        return 0
    target.write_text(expected, encoding="utf-8", newline="\n")
    print(f"wrote {OUTPUT.as_posix()}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
