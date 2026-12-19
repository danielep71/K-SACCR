#!/usr/bin/env python3
"""Write the Cover sheet into the workbook template, or check it (#1038).

The Cover is the first sheet of src/workbook/SACCR_Template.xlsx and the one
the template opens on. It holds no input of the calculation:

* a banner in row 2 (workbook name Cover_Notice) says that macros are
  disabled; with macros enabled the workbook hides its row when it opens and
  shows it again for every save, so a reader who opens a saved file without
  macros sees it (M_Main.ApplyOpeningView, CoverNoticeBeforeSave,
  CoverNoticeAfterSave);
* a text block on the left: the version label from VERSION, the title, the
  subtitle and the scope line;
* a status block of formulas only, so that it works with macros disabled:
  the reporting date, currency and regime of Params, and the run time, the
  EAD and the netting sets of the last run, read from the Dashboard's named
  blocks (workbook name Cover_Status);
* four internal links (Home, Dashboard, Reports, README), which work
  without macros;
* two unlocked cells for the entity and the classification printed on the
  cover (Cover_Entity, Cover_Classification), blank in the template. They
  are on the Cover, not on Params, because the code and value columns of
  Params are part of the run's input fingerprint: a name typed there would
  show the results as out of date;
* a decorative mosaic of filled cells on the right, in the K-SACCR palette,
  darkening from left to right and fading out at its edges. It is drawn from
  a fixed seed, so it is the same at every write.

The Cover carries no navigation bar (tools/navigation_bar.py lists it in the
bar's Start section on every other sheet). It prints on one landscape page.

``--write`` adds the sheet when the template has none, as the first sheet and
the active one, or rewrites it in place; every other part of the package is
kept byte for byte, except the formats the sheet needs, which are added to
the styles once. Without it the script writes the Cover on a copy of the
committed template and fails when the result differs from the committed
template, so a cover cell, the mosaic or the version label changed by hand,
or a VERSION that moved on, is reported.
"""
from __future__ import annotations

import argparse
import posixpath
import random
import re
import sys
from pathlib import Path
from xml.sax.saxutils import escape

from navigation_bar import Package, need, relationships, unescape

TEMPLATE = "src/workbook/SACCR_Template.xlsx"
VERSION_FILE = "VERSION"
SHEET = "Cover"
CODE_NAME = "shCover"
TAB_COLOR = "1F3864"             # the Instructions role of docs/workbook/sheet-style.json

# ------------------------------------------------------------------ design ----
NAVY, BLUE, GREY, LIGHT_GREY = "1F3864", "265A99", "595959", "7F7F7F"
NOTICE_TEXT, NOTICE_FILL = "9C5700", "FFEB9C"   # not FFF2CC, the input fill
FONT = "Aptos"
RAMP = ((0.0, "FFFFFF"), (0.30, "DCE4EF"), (0.55, "9DB2CF"), (0.75, "5F82B0"), (0.90, "265A99"), (1.0, "1F3864"))
LEVELS = 40                      # shades of the mosaic: each is one fill and one cell format
SEED = 1038
TILES_ACROSS, TILES_DOWN = 17, 11

MARGIN_WIDTH = "3.75"            # columns A and B
GRID_WIDTH = "1.71"              # every grid column: about 12 px
GRID_COLUMNS = 118               # C to DP
FIRST = 3                        # column C
DEFAULT_ROW = 9.0                # points: about 12 px
LAST_ROW = 58
TEXT_LAST = FIRST + 29           # AF: the text block's last column
VALUE_FIRST = FIRST + 13         # P: the status values
FIELD_FIRST = FIRST + 6          # I: the entity and classification
MOSAIC_LEFT = FIRST + 30         # AG
MOSAIC_RIGHT = FIRST + GRID_COLUMNS - 2
MOSAIC_TOP, MOSAIC_BOTTOM = 6, LAST_ROW - 4

NOTICE_ROW = 2
LABEL_ROW = 17
STATUS_ROW = 22
LINK_ROW = 29
FIELD_ROW = 34

NOTICE = ("Macros are disabled. The workbook can be read and every link works; the commands on the K-SACCR tab "
          "need macros enabled.")
TITLE = "K-SACCR"
SUBTITLE = "SA-CCR exposure at default for derivative netting sets"
SCOPE = "EU CRR (default) and Basel CRE52, from trade to EAD"
REGIME = 'IF(INDEX(Dashboard_Run,4)="BCBS",2,1)'
STATUS = (  # label, formula, number format code (None: General)
    ("Reporting date", 'IF(ISNUMBER(AsOfDate),AsOfDate,"Not set")', r"yyyy\-mm\-dd"),
    ("Reporting currency", 'IF(ReportingCcy="","Not set",ReportingCcy)', None),
    ("Default regime", 'IF(Regime="","CRR",Regime)', None),
    ("Last run", 'IF(INDEX(Dashboard_Run,2)="","No run yet",INDEX(Dashboard_Run,2))', r"yyyy\-mm\-dd hh:mm:ss"),
    ("EAD", 'IF(INDEX(Dashboard_KeyFigures,1,%s)="","-",INDEX(Dashboard_KeyFigures,1,%s))' % (REGIME, REGIME),
     "#,##0"),
    ("Netting sets", 'IF(INDEX(Dashboard_KeyFigures,4,%s)="","-",INDEX(Dashboard_KeyFigures,4,%s))' % (REGIME, REGIME),
     "#,##0"),
)
# The EAD's label names the regime of the last run and the unit of the Dashboard (#810).
EAD_LABEL = ('"EAD, "&IF(INDEX(Dashboard_Run,4)="BCBS","BCBS","CRR")'
             '&IF(INDEX(Dashboard_Scale,1,2)="",""," ("&INDEX(Dashboard_Scale,1,2)&")")')
LINKS = (("Start here: Home", "Home"), ("Dashboard", "Dashboard"), ("Reports", "Reports"), ("README", "README"))
FIELDS = (
    ("Entity", "Cover_Entity",
     "The entity the workbook is prepared for, shown and printed on the cover. Leave it blank for none."),
    ("Classification", "Cover_Classification",
     "The classification shown and printed on the cover, such as Internal or Confidential. Leave it blank for none."),
)
NAME_NOTICE = "Cover_Notice"
NAME_STATUS = "Cover_Status"

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_WORKSHEET = NS_R + "/worksheet"
CT_WORKSHEET = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"


# ------------------------------------------------------------------ mosaic ----
def hex_rgb(colour: str) -> tuple[int, int, int]:
    return int(colour[0:2], 16), int(colour[2:4], 16), int(colour[4:6], 16)


def ramp(level: float) -> str:
    """The colour of a level from 0 (white) to 1 (navy), between the stops of RAMP."""
    for (low, low_colour), (high, high_colour) in zip(RAMP, RAMP[1:]):
        if level <= high:
            share = (level - low) / (high - low)
            a, b = hex_rgb(low_colour), hex_rgb(high_colour)
            return "".join("%02X" % round(a[i] + (b[i] - a[i]) * share) for i in range(3))
    return RAMP[-1][1]


def smooth(edge0: float, edge1: float, x: float) -> float:
    t = min(1.0, max(0.0, (x - edge0) / (edge1 - edge0)))
    return t * t * (3 - 2 * t)


def tiles() -> list[list[float]]:
    generator = random.Random(SEED)
    return [[generator.random() for _ in range(TILES_ACROSS)] for _ in range(TILES_DOWN)]


def level(u: float, v: float, grid: list[list[float]]) -> float:
    """The mosaic's level at a point of the unit square, rounded to one of LEVELS shades: tiles that darken to
    the right, fading out over the left 42% and at the other edges."""
    if not (0 <= u < 1 and 0 <= v < 1):
        return 0.0
    tile = grid[int(v * TILES_DOWN)][int(u * TILES_ACROSS)]
    value = min(1.0, max(0.0, 0.12 + 0.80 * u ** 1.15 + (tile - 0.5) * 0.38))
    fade = smooth(0.0, 0.42, u) * (1 - smooth(0.955, 1.0, u)) * smooth(0.0, 0.07, v) * (1 - smooth(0.93, 1.0, v))
    return float(round(value * fade * LEVELS) / LEVELS)


# ------------------------------------------------------------------ styles ----
class Styles:
    """The cell formats the Cover uses, found in xl/styles.xml or added to it once."""

    def __init__(self, xml: str):
        self.xml = xml

    def _children(self, tag: str) -> tuple[re.Match[str], list[str]]:
        block = need(r"<%s\b[^>]*>(.*?)</%s>" % (tag, tag), self.xml, re.S)
        child = {"cellXfs": "xf"}.get(tag, tag[:-1])
        items = re.findall(r"<%s\b[^>]*?(?:/>|>.*?</%s>)" % (child, child), block.group(1), re.S)
        return block, items

    def _index(self, tag: str, element: str) -> int:
        block, items = self._children(tag)
        if element in items:
            return items.index(element)
        opening = need(r"<%s\b[^>]*>" % tag, block.group(0)).group(0)
        counted = re.sub(r'\bcount="\d+"', 'count="%d"' % (len(items) + 1), opening)
        new = counted + block.group(0)[len(opening):-len("</%s>" % tag)] + element + "</%s>" % tag
        self.xml = self.xml[:block.start()] + new + self.xml[block.end():]
        return len(items)

    def number_format(self, code: str | None) -> int:
        if code is None:
            return 0
        if code == "#,##0":
            return 3
        found = re.search(r'<numFmt numFmtId="(\d+)" formatCode="%s"/>' % re.escape(escape(code, {'"': "&quot;"})),
                          self.xml)
        if not found:
            raise ValueError(f"{TEMPLATE}: no number format {code} in the styles")
        return int(found.group(1))

    def font(self, size: float, colour: str, bold: bool = False, italic: bool = False) -> int:
        element = "<font>%s%s<sz val=\"%s\"/><color rgb=\"FF%s\"/><name val=\"%s\"/><family val=\"2\"/></font>" % (
            "<b/>" if bold else "", "<i/>" if italic else "", ("%g" % size), colour, FONT)
        return self._index("fonts", element)

    def fill(self, colour: str | None) -> int:
        if colour is None:
            return 0
        element = ('<fill><patternFill patternType="solid"><fgColor rgb="FF%s"/><bgColor indexed="64"/>'
                   '</patternFill></fill>' % colour)
        return self._index("fills", element)

    def border(self, underline: bool) -> int:
        if not underline:
            return 0
        element = ('<border><left/><right/><top/><bottom style="hair"><color rgb="FF%s"/></bottom><diagonal/>'
                   '</border>' % LIGHT_GREY)
        return self._index("borders", element)

    def cell(self, font: int = 0, fill: int = 0, number: int = 0, border: int = 0, left: bool = False,
             wrap: bool = False, unlocked: bool = False) -> int:
        alignment = '<alignment%s vertical="center"%s/>' % (' horizontal="left"' if left else "",
                                                          ' wrapText="1"' if wrap else "")
        element = ('<xf numFmtId="%d" fontId="%d" fillId="%d" borderId="%d" xfId="0"%s%s%s%s applyAlignment="1"%s>'
                   '%s%s</xf>') % (
            number, font, fill, border, ' applyNumberFormat="1"' if number else "", ' applyFont="1"' if font else "",
            ' applyFill="1"' if fill else "", ' applyBorder="1"' if border else "",
            ' applyProtection="1"' if unlocked else "", alignment, '<protection locked="0"/>' if unlocked else "")
        return self._index("cellXfs", element)


# ------------------------------------------------------------------- cells ----
def column_letter(index: int) -> str:
    letters = ""
    while index:
        index, rest = divmod(index - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


def ref(column: int, row: int) -> str:
    return "%s%d" % (column_letter(column), row)


def text_cell(reference: str, style: int, text: str) -> str:
    return '<c r="%s" s="%d" t="inlineStr"><is><t>%s</t></is></c>' % (reference, style, escape(text))


class Number(str):
    """A cached number, kept as the text the package holds it in."""


def formula_cell(reference: str, style: int, formula: str, cached: object) -> str:
    if isinstance(cached, str) and not isinstance(cached, Number):
        return '<c r="%s" s="%d" t="str"><f>%s</f><v>%s</v></c>' % (reference, style, escape(formula), escape(cached))
    return '<c r="%s" s="%d"><f>%s</f><v>%s</v></c>' % (reference, style, escape(formula), cached)


# ----------------------------------------------------------------- package ----
def sheet_list(package: Package) -> list[tuple[str, str, str]]:
    """(name, relationship id, part) of every sheet, in tab order."""
    workbook = package.text("xl/workbook.xml")
    targets = relationships(package.text("xl/_rels/workbook.xml.rels"))
    found = []
    for element in re.findall(r"<sheet\b[^>]*/>", workbook):
        name = unescape(need(r'\bname="([^"]+)"', element).group(1))
        rid = need(r'\br:id="([^"]+)"', element).group(1)
        target = targets[rid][1]
        part = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))
        found.append((name, rid, part))
    return found


def defined_names(workbook: str) -> dict[str, str]:
    return {unescape(name): unescape(value) for name, value in
            re.findall(r'<definedName name="([^"]+)"(?![^>]*localSheetId)[^>]*>([^<]*)</definedName>', workbook)}


def cell_value(package: Package, reference: str) -> object:
    """The cached value of a cell given as Sheet!$C$5, or None: a number as written, a text as text."""
    sheet, cell = need(r"^'?(.*?)'?!\$?([A-Z]+)\$?(\d+)", reference).group(1), "".join(
        need(r"!\$?([A-Z]+)\$?(\d+)", reference).groups())
    part = next(p for name, _, p in sheet_list(package) if name == sheet)
    element = re.search(r'<c r="%s"(?: [^>]*?)?(?:/>|>(.*?)</c>)' % cell, package.text(part), re.S)
    if element is None or element.group(1) is None:
        return None
    value = re.search(r"<v>([^<]*)</v>", element.group(1))
    if 't="s"' in element.group(0) and value:
        strings = re.findall(r"<si>(.*?)</si>", package.text("xl/sharedStrings.xml"), re.S)
        return unescape("".join(re.findall(r"<t[^>]*>([^<]*)</t>", strings[int(value.group(1))])))
    if 't="inlineStr"' in element.group(0):
        return unescape("".join(re.findall(r"<t[^>]*>([^<]*)</t>", element.group(1))))
    if value is None:
        return None
    return unescape(value.group(1)) if re.search(r'\bt="(?:str|e)"', element.group(0)) else Number(value.group(1))


def block_cell(names: dict[str, str], name: str, row: int, column: int) -> str:
    """The address of the cell at (row, column), 1-based, of a named block, as INDEX reads it."""
    sheet, first_column, first_row = need(r"^(.*)!\$([A-Z]+)\$(\d+)", names[name]).groups()
    number = 0
    for letter in first_column:
        number = number * 26 + ord(letter) - 64
    return "%s!$%s$%d" % (sheet, column_letter(number + column - 1), int(first_row) + row - 1)


def cached_status(package: Package, names: dict[str, str]) -> list[object]:
    """The values Excel shows in the status block for the template's own inputs, cached in the cells."""
    def value(name: str, row: int = 1, column: int = 1) -> object:
        return cell_value(package, block_cell(names, name, row, column))
    run_regime = value("Dashboard_Run", 4)
    column = 2 if run_regime == "BCBS" else 1
    as_of, currency, regime = value("AsOfDate"), value("ReportingCcy"), value("Regime")
    run_time, ead, sets = value("Dashboard_Run", 2), value("Dashboard_KeyFigures", 1, column), \
        value("Dashboard_KeyFigures", 4, column)
    return [as_of if isinstance(as_of, Number) else "Not set",
            currency or "Not set", regime or "CRR", run_time if run_time not in (None, "") else "No run yet",
            ead if ead not in (None, "") else "-", sets if sets not in (None, "") else "-"]


def cached_ead_label(package: Package, names: dict[str, str]) -> str:
    regime = cell_value(package, block_cell(names, "Dashboard_Run", 4, 1))
    unit = cell_value(package, block_cell(names, "Dashboard_Scale", 1, 2))
    return "EAD, " + ("BCBS" if regime == "BCBS" else "CRR") + (" (%s)" % unit if unit else "")


def add_sheet(package: Package) -> str:
    """Add an empty Cover as the first sheet, the active one; return its part. Sheet-scoped names move with
    the sheets they belong to."""
    workbook = package.text("xl/workbook.xml")
    rels = package.text("xl/_rels/workbook.xml.rels")
    number = 1
    while package.has("xl/worksheets/sheet%d.xml" % number):
        number += 1
    part = "xl/worksheets/sheet%d.xml" % number
    rid = "rIdCover"
    if 'Id="%s"' % rid in rels:
        raise ValueError(f"{TEMPLATE}: relationship {rid} exists without a Cover sheet")
    package.put("xl/_rels/workbook.xml.rels", rels.replace(
        "</Relationships>", '<Relationship Id="%s" Type="%s" Target="worksheets/sheet%d.xml"/></Relationships>' % (
            rid, REL_WORKSHEET, number)))
    types = package.text("[Content_Types].xml")
    package.put("[Content_Types].xml", types.replace(
        "</Types>", '<Override PartName="/%s" ContentType="%s"/></Types>' % (part, CT_WORKSHEET)))
    sheet_id = max(int(n) for n in re.findall(r'<sheet\b[^>]*\bsheetId="(\d+)"', workbook)) + 1
    workbook = workbook.replace("<sheets>", '<sheets><sheet name="%s" sheetId="%d" r:id="%s"/>' % (
        SHEET, sheet_id, rid), 1)
    workbook = re.sub(r'localSheetId="(\d+)"', lambda m: 'localSheetId="%d"' % (int(m.group(1)) + 1), workbook)
    package.put("xl/workbook.xml", workbook)
    for _, _, other in sheet_list(package):
        if package.has(other):
            package.put(other, re.sub(r'(<sheetView\b[^>]*?) tabSelected="1"', r"\1", package.text(other), count=1))
    package.put(part, "")
    return part


def put_name(workbook: str, name: str, value: str, local: int | None = None) -> str:
    """Set a workbook name, or a name of the sheet at index `local`, keeping the names in Excel's order."""
    scope = ' localSheetId="%d"' % local if local is not None else ""
    element = '<definedName name="%s"%s>%s</definedName>' % (name, scope, escape(value))
    pattern = r'<definedName name="%s"%s[^>]*>[^<]*</definedName>' % (re.escape(name), re.escape(scope))
    if re.search(pattern, workbook):
        return re.sub(pattern, lambda _: element, workbook, count=1)
    for existing in re.finditer(r'<definedName name="([^"]+)"([^>]*)>', workbook):
        if (existing.group(1).lower(), existing.group(2)) > (name.lower(), scope):
            return workbook[:existing.start()] + element + workbook[existing.start():]
    return workbook.replace("</definedNames>", element + "</definedNames>", 1)


# ------------------------------------------------------------------- build ----
def version(root: Path) -> str:
    text = (root / VERSION_FILE).read_text(encoding="utf-8").strip()
    if not re.fullmatch(r"\d+\.\d+\.\d+", text):
        raise ValueError(f"{VERSION_FILE}: {text!r} is not a version x.y.z")
    return text


def build(package: Package, release: str) -> list[str]:
    """Write the Cover into the package; return what was done."""
    sheets = sheet_list(package)
    names_found = [name for name, _, _ in sheets]
    report = []
    if SHEET in names_found:
        if names_found[0] != SHEET:
            raise ValueError(f"{TEMPLATE}: {SHEET} is the sheet {names_found.index(SHEET) + 1}, not the first")
        part = sheets[0][2]
    else:
        part = add_sheet(package)
        report.append(f"{SHEET} added as the first sheet ({part})")

    workbook = package.text("xl/workbook.xml")
    names = defined_names(workbook)
    styles = Styles(package.text("xl/styles.xml"))
    grid = tiles()

    heights = {row: DEFAULT_ROW for row in range(1, LAST_ROW + 1)}
    heights.update({NOTICE_ROW: 21.0, LABEL_ROW: 15.0, LABEL_ROW + 1: 44.0, LABEL_ROW + 2: 21.0, LABEL_ROW + 3: 16.0})
    heights.update({STATUS_ROW + i: 16.0 for i in range(len(STATUS))})
    heights.update({LINK_ROW + i: 17.0 for i in range(len(LINKS))})
    heights.update({FIELD_ROW + i: 16.0 for i in range(len(FIELDS))})
    cells: dict[int, dict[int, str]] = {row: {} for row in range(1, LAST_ROW + 1)}
    merges: list[str] = []

    # The macro notice: a banner across the grid, hidden by the workbook's code when macros run.
    notice_fill = styles.fill(NOTICE_FILL)
    notice = styles.cell(styles.font(10, NOTICE_TEXT, bold=True), notice_fill)
    band = styles.cell(fill=notice_fill)
    cells[NOTICE_ROW][FIRST] = text_cell(ref(FIRST, NOTICE_ROW), notice, "\u26a0  " + NOTICE)
    for column in range(FIRST + 1, FIRST + GRID_COLUMNS):
        cells[NOTICE_ROW][column] = '<c r="%s" s="%d"/>' % (ref(column, NOTICE_ROW), band)

    # The text block.
    texts = ((LABEL_ROW, styles.font(9, BLUE, bold=True), "K-SACCR   \u00b7   VERSION %s" % release),
             (LABEL_ROW + 1, styles.font(32, NAVY, bold=True), TITLE),
             (LABEL_ROW + 2, styles.font(13, NAVY), SUBTITLE),
             (LABEL_ROW + 3, styles.font(10, GREY), SCOPE))
    for row, font, text in texts:
        cells[row][FIRST] = text_cell(ref(FIRST, row), styles.cell(font), text)

    # The status block: formulas, with the values Excel shows for the template cached.
    label = styles.cell(styles.font(9, LIGHT_GREY))
    values = cached_status(package, names)
    for index, (caption, formula, code) in enumerate(STATUS):
        row = STATUS_ROW + index
        if caption == "EAD":
            cells[row][FIRST] = formula_cell(ref(FIRST, row), label, EAD_LABEL, cached_ead_label(package, names))
        else:
            cells[row][FIRST] = text_cell(ref(FIRST, row), label, caption)
        style = styles.cell(styles.font(10, NAVY, bold=True), number=styles.number_format(code), left=True)
        cells[row][VALUE_FIRST] = formula_cell(ref(VALUE_FIRST, row), style, formula, values[index])
        merges.append("%s:%s" % (ref(VALUE_FIRST, row), ref(TEXT_LAST, row)))

    # The links: internal hyperlinks, which work without macros.
    link_style = styles.cell(styles.font(10, BLUE, bold=True))
    hyperlinks = []
    for index, (caption, target) in enumerate(LINKS):
        row = LINK_ROW + index
        cells[row][FIRST] = text_cell(ref(FIRST, row), link_style, caption + "   \u203a")
        hyperlinks.append('<hyperlink ref="%s" location="\'%s\'!A1" display="%s"/>' % (
            ref(FIRST, row), target, escape(target)))

    # The entity and the classification: two unlocked cells with a prompt, blank in the template.
    field_label = styles.cell(styles.font(8, LIGHT_GREY))
    field = styles.cell(styles.font(9, NAVY, bold=True), border=styles.border(True), left=True, unlocked=True)
    validations = []
    for index, (caption, _, prompt) in enumerate(FIELDS):
        row = FIELD_ROW + index
        cells[row][FIRST] = text_cell(ref(FIRST, row), field_label, caption)
        for column in range(FIELD_FIRST, TEXT_LAST + 1):
            cells[row][column] = '<c r="%s" s="%d"/>' % (ref(column, row), field)
        merges.append("%s:%s" % (ref(FIELD_FIRST, row), ref(TEXT_LAST, row)))
        validations.append('<dataValidation allowBlank="1" showInputMessage="1" promptTitle="%s" prompt="%s" '
                           'sqref="%s"/>' % (caption, escape(prompt, {'"': "&quot;"}), ref(FIELD_FIRST, row)))

    shades = mosaic(cells, heights, styles, grid)

    last_column = column_letter(FIRST + GRID_COLUMNS - 1)
    rows = "".join('<row r="%d" ht="%g" customHeight="1">%s</row>' % (
        row, heights[row], "".join(cells[row][c] for c in sorted(cells[row]))) for row in range(1, LAST_ROW + 1))
    sheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<worksheet xmlns="%s" xmlns:r="%s">'
        '<sheetPr codeName="%s"><tabColor rgb="FF%s"/><pageSetUpPr fitToPage="1"/></sheetPr>'
        '<dimension ref="A1:%s%d"/>'
        '<sheetViews><sheetView tabSelected="1" showGridLines="0" showRowColHeaders="0" zoomScaleNormal="100" '
        'workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>'
        '<sheetFormatPr defaultRowHeight="%g" customHeight="1"/>'
        '<cols><col min="1" max="2" width="%s" customWidth="1"/><col min="%d" max="%d" width="%s" customWidth="1"/>'
        '<col min="%d" max="16384" width="0" hidden="1" customWidth="1"/></cols>'
        '<sheetData>%s</sheetData>'
        '<sheetProtection sheet="1" objects="1" scenarios="1"/>'
        '<mergeCells count="%d">%s</mergeCells>'
        '<dataValidations count="%d">%s</dataValidations>'
        '<hyperlinks>%s</hyperlinks>'
        '<printOptions horizontalCentered="1" verticalCentered="1"/>'
        '<pageMargins left="0.25" right="0.25" top="0.25" bottom="0.25" header="0" footer="0"/>'
        '<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="1"/>'
        '</worksheet>') % (
        NS_MAIN, NS_R, CODE_NAME, TAB_COLOR, last_column, LAST_ROW, DEFAULT_ROW, MARGIN_WIDTH, FIRST,
        FIRST + GRID_COLUMNS - 1, GRID_WIDTH, FIRST + GRID_COLUMNS, rows, len(merges),
        "".join('<mergeCell ref="%s"/>' % m for m in merges), len(validations), "".join(validations),
        "".join(hyperlinks))
    package.put(part, sheet)
    package.put("xl/styles.xml", styles.xml)

    workbook = re.sub(r'(<workbookView\b[^>]*?)\s+activeTab="\d+"', r"\1", workbook, count=1)
    workbook = re.sub(r"(<workbookView\b)", r'\1 activeTab="0"', workbook, count=1) \
        if 'activeTab="0"' not in workbook else workbook
    workbook = re.sub(r'(<workbookView\b[^>]*?)\s+firstSheet="\d+"', r"\1", workbook, count=1)
    package.put("xl/workbook.xml", cover_names(workbook))
    report.append(f"{SHEET}: {shades} shades, {sum(len(c) for c in cells.values())} cells, version {release}")
    return report


def mosaic(cells: dict[int, dict[int, str]], heights: dict[int, float], styles: Styles,
           grid: list[list[float]]) -> int:
    """Fill the mosaic's cells that hold nothing else, placed by each cell's centre in pixels, so that taller
    text rows keep the tiles' proportions; return the number of shades used."""
    tops, y = {}, 0.0
    for row in range(1, LAST_ROW + 1):
        tops[row] = y
        y += heights[row] * 4 / 3
    top_px, bottom_px = tops[MOSAIC_TOP], tops[MOSAIC_BOTTOM]
    shades: dict[str, int] = {}
    for row in range(1, LAST_ROW + 1):
        v = (tops[row] + heights[row] * 2 / 3 - top_px) / (bottom_px - top_px)
        for column in range(MOSAIC_LEFT, MOSAIC_RIGHT + 1):
            u = (column - MOSAIC_LEFT + 0.5) / (MOSAIC_RIGHT - MOSAIC_LEFT + 1)
            shade = level(u, v, grid)
            if shade <= 0 or column in cells[row]:
                continue
            colour = ramp(shade)
            if colour not in shades:
                shades[colour] = styles.cell(fill=styles.fill(colour))
            cells[row][column] = '<c r="%s" s="%d"/>' % (ref(column, row), shades[colour])
    return len(shades)


def cover_names(workbook: str) -> str:
    """The workbook with the Cover's names: its print area, the notice, the status block and the two fields."""
    last_column = column_letter(FIRST + GRID_COLUMNS - 1)
    workbook = put_name(workbook, "_xlnm.Print_Area", "%s!$A$1:$%s$%d" % (SHEET, last_column, LAST_ROW), 0)
    workbook = put_name(workbook, NAME_NOTICE, "%s!$%s$%d" % (SHEET, column_letter(FIRST), NOTICE_ROW))
    workbook = put_name(workbook, NAME_STATUS, "%s!$%s$%d:$%s$%d" % (
        SHEET, column_letter(VALUE_FIRST), STATUS_ROW, column_letter(VALUE_FIRST), STATUS_ROW + len(STATUS) - 1))
    for index, (_, name, _) in enumerate(FIELDS):
        workbook = put_name(workbook, name, "%s!$%s$%d:$%s$%d" % (SHEET, column_letter(FIELD_FIRST), FIELD_ROW + index,
                                                                  column_letter(TEXT_LAST), FIELD_ROW + index))
    return workbook


# ------------------------------------------------------------------- check ----
def cover_problems(package: Package, release: str) -> list[str]:
    """The Cover is the first, active sheet, with its CodeName, names, links and the version of VERSION."""
    found: list[str] = []
    sheets = sheet_list(package)
    names_found = [name for name, _, _ in sheets]
    if not names_found or names_found[0] != SHEET:
        return [f"{TEMPLATE}: {SHEET} is not the first sheet"]
    workbook = package.text("xl/workbook.xml")
    if not re.search(r'<workbookView\b[^>]*\bactiveTab="0"', workbook):
        found.append(f"{TEMPLATE}: the template does not open on {SHEET} (activeTab is not 0)")
    xml = package.text(sheets[0][2])
    if 'codeName="%s"' % CODE_NAME not in xml:
        found.append(f"{TEMPLATE}: {SHEET} has not the CodeName {CODE_NAME}")
    if "VERSION %s<" % release not in xml:
        found.append(f"{TEMPLATE}: the version label of {SHEET} is not {release}, the version of {VERSION_FILE}")
    if '<drawing ' in xml:
        found.append(f"{TEMPLATE}: {SHEET} carries a drawing; it has no navigation bar")
    for target in re.findall(r"<hyperlink [^>]*location=\"'([^']+)'!A1\"", xml):
        if target not in names_found:
            found.append(f"{TEMPLATE}: the {SHEET} links to {target}, which is not a sheet")
    names = defined_names(workbook)
    for name in (NAME_NOTICE, NAME_STATUS) + tuple(name for _, name, _ in FIELDS):
        if not names.get(name, "").startswith(SHEET + "!"):
            found.append(f"{TEMPLATE}: the workbook name {name} does not refer to {SHEET}")
    others = [part for name, _, part in sheets[1:] if package.has(part)]
    if any(re.search(r'<sheetView\b[^>]*tabSelected="1"', package.text(part)) for part in others):
        found.append(f"{TEMPLATE}: a sheet other than {SHEET} is selected")
    return found


def problems(root: Path) -> list[str]:
    template = root / TEMPLATE
    try:
        release = version(root)
    except (OSError, ValueError) as error:
        return [str(error)]
    committed = Package(template)
    found = cover_problems(committed, release)
    rebuilt = Package(template)
    try:
        build(rebuilt, release)
    except (ValueError, KeyError, StopIteration) as error:
        return found + [f"{TEMPLATE}: {error}"]
    changed = sorted(name for name in rebuilt.entries if committed.entries.get(name) != rebuilt.entries[name])
    if changed:
        found.append(f"{TEMPLATE}: the Cover is not current in {', '.join(changed)}; run tools/cover_sheet.py --write")
    return found


def write(root: Path) -> list[str]:
    template = root / TEMPLATE
    package = Package(template)
    report = build(package, version(root))
    package.write(template)
    return report


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    parser.add_argument("--write", action="store_true", help="write the Cover into the template")
    args = parser.parse_args()
    root = args.root.resolve()
    if args.write:
        for line in write(root):
            print(line)
    found = problems(root)
    for problem in found:
        print(problem, file=sys.stderr)
    if not found:
        print(f"{TEMPLATE}: the {SHEET} is current")
    return 1 if found else 0


if __name__ == "__main__":
    sys.exit(main())
