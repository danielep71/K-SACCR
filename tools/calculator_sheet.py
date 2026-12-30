#!/usr/bin/env python3
"""Write the Calculator sheet into the workbook template, or check it (#848).

The Calculator takes one trade and the netting set it sits alone in, and shows
every SA-CCR step under the EU CRR and under Basel CRE52 side by side, from
the notional in the reporting currency to the EAD. It is made of Excel
formulas only, with no call to the workbook's VBA, so that it works with
macros disabled and changes as the user types (owner's decision of
2026-12-28). It reads Params as the engine does: the reporting date and
currency, the FX rates, the supervisory table, alpha, the floors and the
closing days of the calendar table.

* the inputs (yellow, unlocked) are the fields of Trades and NettingSets that
  matter for one trade, each with a workbook name ``Calc_<Field>``; the two
  blocks are ``Calc_TradeInputs`` and ``Calc_NettingSetInputs``;
* the steps are rows with a CRR column and a BCBS column; the trade check, the
  netting set check and the status hold OK or why a regime gives no figure (a
  check the engine makes), shown as Rejected so that the rows keep the sheet's
  height, with the reason in the Rule and reference column (#1092); the
  figures the engine reports are named ``Calc_AddOn``, ``Calc_RC``, ``Calc_Multiplier``,
  ``Calc_PFE`` and ``Calc_EAD`` (a CRR cell and a BCBS cell each);
* a credit sub-class of one regime is read under the other as its equivalent
  row (CQS1 = AAA and AA, ..., CQS6 = CCC), which the sheet states; the engine
  itself does not map them;
* S, E, M and T are calendar days from the reporting date over the year basis,
  less the closing days of the Params table when the calendar is TABLE; a row
  says so when Params use the ACTUAL year or the WEEKENDS or TARGET calendars,
  which the Calculator does not follow;
* not covered: CCP netting sets, several margin agreements, a trade split into
  economic legs.

The template keeps the values Excel would show for the example trade, so
``evaluate`` repeats every formula of the sheet in Python; tools/
test_calculator_sheet.py compares it with the engine's expected results, and
the VBA test TEST_Calculator compares the sheet with the engine in Excel.

``--write`` adds the sheet before TestCatalogue when the template has none,
with its row on Home and on README, or rewrites it in place, and then draws
the navigation bar (tools/navigation_bar.py); every other part of the package
is kept byte for byte, except the formats and strings the sheet needs. Without
it the script writes the sheet on a copy of the committed template and fails
when the result differs from the committed template.
"""
from __future__ import annotations

import argparse
import math
import re
import sys
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from xml.sax.saxutils import escape

import navigation_bar
from cover_sheet import Styles, defined_names, put_name, sheet_list
from navigation_bar import Package, need

TEMPLATE = "src/workbook/SACCR_Template.xlsx"
SHEET = "Calculator"
CODE_NAME = "shCalculator"
BEFORE = "TestCatalogue"         # the sheet the Calculator is inserted before
TAB_COLOR = "1F3864"             # the Reference role of docs/workbook/sheet-style.json
TITLE = "Calculator"
DESCRIPTION = ("One trade in its own netting set, every SA-CCR step under the CRR and Basel CRE52 side by side. "
               "Yellow cells are inputs; Excel formulas only, so it works with macros disabled.")
HOME_TEXT = ("Reference and tests. One trade in its own netting set: every SA-CCR step under the CRR and Basel "
             "side by side, with Excel formulas only.")
README_TEXT = ("Calculator - one trade in its own netting set, entered on the sheet: every step from the notional "
               "to the EAD under the CRR and Basel CRE52 side by side, with Excel formulas that read Params as the "
               "engine does; it works with macros disabled and does not change the run (#848)")

# ------------------------------------------------------------------ layout ----
LABEL, INPUT, GAP, STEP, CRR, BCBS, RULE = "C", "D", "E", "F", "G", "H", "I"
REGIMES = (CRR, BCBS)
WIDTHS = {LABEL: 26.75, INPUT: 16.75, GAP: 2.75, STEP: 34.75, CRR: 16.75, BCBS: 16.75, RULE: 62.75}
ROW_HEIGHT = 18.0
TITLE_HEIGHTS = {1: 24.0, 2: 26.1, 3: 30.0, 4: 40.65}
FIRST_STEP_ROW = 7
TRADE_ROW = 7                    # the first trade input
PARAMS = "Params!"
SF_KEYS, SF_FACTORS, SF_VOLS, SF_REGIMES = (PARAMS + "$%s$35:$%s$60" % (c, c) for c in "CFHJ")
SF_CATEGORIES = PARAMS + "$E$35:$E$60"
FX_ROWS = 200                    # the rows of the FX table, its currencies and those a user adds (FX_SPARE)
FX_CODES, FX_RATES = PARAMS + "$C$64:$C$%d" % (63 + FX_ROWS), PARAMS + "$E$64:$E$%d" % (63 + FX_ROWS)
HOLIDAYS = PARAMS + "$I$64:$I$163"
CR_RATINGS = ("AAA", "AA", "A", "BBB", "BB", "B", "CCC")
CR_STEPS = ("CQS1", "CQS1", "CQS2", "CQS3", "CQS4", "CQS5", "CQS6")
QUOTE_ORDER = ("EUR", "GBP", "AUD", "NZD", "USD", "CAD", "CHF", "JPY")   # FX_QUOTE_ORDER of CORE_Config


@dataclass(frozen=True)
class Field:
    name: str                    # Calc_<name>
    label: str
    kind: str                    # text, list, amount, date, number, whole
    choices: str | None          # a list: "A,B" or the name of a range
    prompt: str
    example: object = None


TRADE_FIELDS = (
    Field("AssetClass", "Asset class", "list", "IR,FX,CR,EQ,CO,OT",
          "IR, FX, CR (credit), EQ (equity), CO (commodity) or OT (other risks, CRR only).", "IR"),
    Field("SubClass", "Sub-class", "list", "Calc_SubClasses",
          "Blank for IR, FX and OT. CR: a rating (Basel) or a credit quality step (CRR), or IG_INDEX, SG_INDEX. "
          "EQ: SINGLE, INDEX. CO: the commodity type. As on Trades."),
    Field("RiskFactor", "Risk factor / reference", "text", None,
          "FX: the currency pair, such as EURUSD; an FX option in market quote order. Other classes: a "
          "reference for the reader, not used by the calculation.", "EUR"),
    Field("Instrument", "Instrument", "list", "Linear,Option,CDO",
          "Linear (blank), Option, or CDO for a credit tranche.", "Linear"),
    Field("Direction", "Direction", "list", "Long,Short",
          "Long or Short in the primary risk factor, as on Trades: IR long = pay fixed; CR long = protection "
          "bought; options long = bought.", "Long"),
    Field("OptionType", "Option type", "list", "Call,Put", "Options only: Call or Put."),
    Field("Nature", "Nature", "list", "Standard,Basis,Volatility",
          "Standard (blank); Basis multiplies the supervisory factor by BasisFactor, Volatility by "
          "VolatilityFactor of Params.", "Standard"),
    Field("Notional", "Notional", "amount", None,
          "Zero or more, in the notional currency; the sign comes from Direction.", 10000000),
    Field("NotionalCcy", "Notional CCY", "list", "Calc_Currencies",
          "A currency of the FX rates of Params; blank = the reporting currency.", "EUR"),
    Field("MtM", "MtM", "amount", None,
          "Market value of the trade, in the MtM currency: positive = asset, negative = liability.", 50000),
    Field("MtMCcy", "MtM CCY", "list", "Calc_Currencies",
          "A currency of the FX rates of Params; blank = the notional currency.", "EUR"),
    Field("StartDate", "Start date (S)", "date", None,
          "IR and CR only; blank = already started. IR and credit options need it (the start of the underlying)."),
    Field("EndDate", "End date (E)", "date", None,
          "IR and CR: the end of the period referenced. Blank = the maturity date.", 47391),
    Field("MaturityDate", "Maturity date (M)", "date", None,
          "Latest date the contract may still be active. Blank = the end date, then the option expiry."),
    Field("ExpiryDate", "Option expiry (T)", "date", None, "Options only: the latest exercise date."),
    Field("Price", "Underlying price (P)", "number", None, "Options only: the price of the underlying."),
    Field("Strike", "Strike (K)", "number", None, "Options only: the strike, in the units of the price."),
    Field("Lambda", "Lambda shift", "number", None,
          "Options, Basel: the shift for negative prices or rates; blank = 0. Under the CRR, IR and commodity "
          "options use the RTS formula and ignore this cell."),
    Field("Attachment", "Attachment (A)", "number", None, "CDO only: attachment point, a decimal from 0 to 0.9999."),
    Field("Detachment", "Detachment (D)", "number", None, "CDO only: detachment point, a decimal above A, at most 1."),
    Field("Settlement", "Settlement type", "list", "N,STM",
          "N (blank) or STM, settled to market: M is then the time to the next reset."),
    Field("NextReset", "Next reset date", "date", None, "STM only: the next date the trade is settled to market."),
)
NETTING_SET_FIELDS = (
    Field("Margined", "Margined", "list", "Y,N", "Y = margined netting set (variation margin); blank = N.", "N"),
    Field("ClearingRole", "Client clearing role", "list", "N,CM,CLIENT",
          "N (blank), CM = clearing member of a client trade, CLIENT = client of a clearing member. Sets the "
          "MPOR floor. CCP netting sets are not covered.", "N"),
    Field("RemarginBD", "Remargin freq. (BD)", "whole", None, "Margined: business days between margin calls; blank = 1."),
    Field("LargeIlliquid", "Large or illiquid", "list", "Y,N",
          "Margined: Y raises the MPOR floor to MPORFloorLarge of Params (Art. 285(3), CRE52.51)."),
    Field("Disputes", "Margin disputes", "list", "Y,N", "Margined: Y doubles the MPOR (Art. 285(4), CRE52.51)."),
    Field("MPOROverride", "MPOR override (BD)", "whole", None,
          "Margined: an MPOR of your own; used only when at least the floor."),
    Field("VM", "Net VM", "amount", None,
          "Variation margin in the reporting currency: held positive, posted negative; blank = 0."),
    Field("NICA", "NICA", "amount", None,
          "Net independent collateral in the reporting currency: held positive, posted negative; blank = 0."),
    Field("TH", "Threshold (TH)", "amount", None, "Margined: threshold, zero or more, in the reporting currency."),
    Field("MTA", "MTA", "amount", None, "Margined: minimum transfer amount, zero or more, in the reporting currency."),
    Field("AlphaOverride", "Alpha override", "number", None, "Blank = Alpha of Params."),
)
INPUT_SECTIONS = (("Trade", TRADE_FIELDS), ("Netting set", NETTING_SET_FIELDS))


def name(field: str) -> str:
    return "Calc_" + field


# ------------------------------------------------------------- formulas -------
def p(param: str, default: float) -> str:
    """A Params value with the engine's default when the cell is blank."""
    return 'IF(%s="",%s,%s)' % (param, repr_number(default), param)


def repr_number(value: float) -> str:
    return ("%r" % value).rstrip("0").rstrip(".") if isinstance(value, float) else str(value)


AC, SUB, INSTRUMENT = name("AssetClass"), name("SubClass"), name("Instrument")
IS_OPTION, IS_CDO = '%s="Option"' % INSTRUMENT, '%s="CDO"' % INSTRUMENT
IR_CR = 'OR(%s="IR",%s="CR")' % (AC, AC)
MARGINED = '%s="Y"' % name("Margined")
BDY = p("BusinessDaysPerYear", 250)


def years(date: str) -> str:
    """The years from the reporting date to `date`, as the engine counts them on its default path."""
    closed = 'SUMPRODUCT((%s>AsOfDate)*(%s<=%s)/COUNTIF(%s,%s&""))' % (HOLIDAYS, HOLIDAYS, date, HOLIDAYS, HOLIDAYS)
    return "(%s-AsOfDate-IF(Calc_UseTable,%s,0))/Calc_YearBasis" % (date, closed)


def multiplier(v_minus_c: str, add_on: str) -> str:
    floor = p("MultiplierFloor", 0.05)
    scale = "2*(1-%s)*%s" % (floor, add_on)
    return ("IF(%s=0,1,IF(%s>=0,1,IF(%s<-700*%s,%s,MIN(1,%s+(1-%s)*EXP((%s)/(%s))))))" % (
        add_on, v_minus_c, v_minus_c, scale, floor, floor, floor, v_minus_c, scale))


def rate(code: str) -> str:
    # The engine ignores a rate that is missing or not positive; the reporting currency then counts at 1.
    found = "INDEX(%s,MATCH(%s,%s,0))" % (FX_RATES, code, FX_CODES)
    return 'IFERROR(IF(AND(ISNUMBER(%s),%s>0),%s,NA()),IF(%s=ReportingCcy,1,"Not in Params"))' % (
        found, found, found, code)


@dataclass(frozen=True)
class Step:
    key: str
    label: str
    style: str                   # text, amount, factor, years, date, rate, percent, whole, status
    formula: Callable[[str, dict[str, int]], str]
    rule: str
    shared: bool = False         # the same in both regimes: the BCBS cell repeats the CRR one, unless gated
    gated: bool = True           # blank unless the status is OK


def at(column: str, rows: dict[str, int], key: str) -> str:
    return "%s%d" % (column, rows[key])


def gate(column: str, rows: dict[str, int], body: str) -> str:
    return 'IF(%s<>"OK","",%s)' % (at(column, rows, "status"), body)


def regime(column: str) -> str:
    return "%s$6" % column


def sf_lookup(table: str, column: str, rows: dict[str, int]) -> str:
    return "INDEX(%s,MATCH(%s,%s,0))" % (table, at(column, rows, "key"), SF_KEYS)


def key_formula(column: str, rows: dict[str, int]) -> str:
    if column == CRR:
        mapped = 'IFERROR(INDEX({%s},MATCH(%s,{%s},0)),%s)' % (
            ",".join('"%s"' % s for s in CR_STEPS), SUB, ",".join('"%s"' % s for s in CR_RATINGS), SUB)
    else:
        mapped = 'IFERROR(INDEX({%s},MATCH(%s,{%s},0)),%s)' % (
            ",".join('"%s"' % s for s in ("AAA",) + CR_RATINGS[2:]), SUB,
            ",".join('"CQS%d"' % i for i in range(1, 7)), SUB)
    return ('IF(%s="","",IF(OR(%s="IR",%s="FX",%s="OT"),%s,%s&"_"&IF(%s="CR",%s,%s)))' % (
        AC, AC, AC, AC, AC, AC, AC, mapped, SUB))


def fx_pair(column: str, rows: dict[str, int]) -> str:
    stripped = name("RiskFactor")
    for character in "/- .":
        stripped = 'SUBSTITUTE(%s,"%s","")' % (stripped, character)
    return 'IF(%s<>"FX","-",UPPER(%s))' % (AC, stripped)


def pair_sign(column: str, rows: dict[str, int]) -> str:
    pair = at(column, rows, "pair")
    return 'IF(%s<>"FX","-",IF(LEN(%s)<>6,"",IF(LEFT(%s,3)<RIGHT(%s,3),1,-1)))' % (AC, pair, pair, pair)


def quote_rank(code: str) -> str:
    return "IFERROR(MATCH(%s,{%s},0),9)" % (code, ",".join('"%s"' % c for c in QUOTE_ORDER))


def trade_check(column: str, rows: dict[str, int]) -> str:
    """The first reason the engine would reject the trade under the column's regime, or OK."""
    reg, key, pair = regime(column), at(column, rows, "key"), at(column, rows, "pair")
    maturity, lam = at(column, rows, "maturity_date"), at(column, rows, "lambda")
    first, second = "LEFT(%s,3)" % pair, "RIGHT(%s,3)" % pair
    known = "ISNUMBER(%s)"
    price, strike = name("Price"), name("Strike")
    checks = (
        # The engine stops the run when the FX table was not rebased to the reporting currency.
        ("ABS(%s-1)>0.0000001" % rate("ReportingCcy"), '"The rate of the reporting currency on Params must be 1"'),
        ('AND(%s="OT",%s="BCBS")' % (AC, reg), '"Not available under BCBS: other risks are a CRR class"'),
        ('AND(OR(%s="CR",%s="EQ",%s="CO"),%s="")' % (AC, AC, AC, SUB), '"Choose the sub-class"'),
        ("ISNA(MATCH(%s,%s,0))" % (key, SF_KEYS), '"The sub-class is not one of the asset class in Params"'),
        ('NOT(OR(%s="BOTH",%s="",%s=%s))' % ((sf_lookup(SF_REGIMES, column, rows),) * 3 + (reg,)),
         '"Not available under "&%s&": the Params row is for the other regime"' % reg),
        ('NOT(OR(%s="Long",%s="Short"))' % (name("Direction"), name("Direction")), '"Choose Long or Short"'),
        ("IF(ISNUMBER(%s),%s<0,TRUE)" % (name("Notional"), name("Notional")), '"Enter the notional, zero or more"'),
        ("NOT(ISNUMBER(%s))" % name("MtM"), '"Enter the MtM"'),
        ("NOT(ISNUMBER(%s))" % at(column, rows, "notional_rate"), '"The notional currency is not in the FX rates of Params"'),
        ("NOT(ISNUMBER(%s))" % at(column, rows, "mtm_rate"), '"The MtM currency is not in the FX rates of Params"'),
        ("NOT(ISNUMBER(%s))" % maturity, '"Enter the maturity or the end date"'),
        ("%s<=AsOfDate" % maturity, '"The trade has matured"'),
        ("IF(%s,%s<=MAX(N(%s),AsOfDate),FALSE)" % (IR_CR, at(column, rows, "end_date"), name("StartDate")),
         '"The end date must follow the start and the reporting date"'),
        ('AND(%s,%s<>"CR")' % (IS_CDO, AC), '"A CDO tranche is a credit trade"'),
        ("IF(%s,IF(AND(ISNUMBER(%s),ISNUMBER(%s)),OR(%s<0,%s>1,%s>=%s),TRUE),FALSE)" % (
            IS_CDO, name("Attachment"), name("Detachment"), name("Attachment"), name("Detachment"),
            name("Attachment"), name("Detachment")),
         '"Enter attachment and detachment, 0 <= A < D <= 1"'),
        ('AND(%s,NOT(OR(%s="Call",%s="Put")))' % (IS_OPTION, name("OptionType"), name("OptionType")),
         '"Choose Call or Put"'),
        ("IF(%s,IF(ISNUMBER(%s),OR(%s<=AsOfDate,%s>%s),TRUE),FALSE)" % (
            IS_OPTION, name("ExpiryDate"), name("ExpiryDate"), name("ExpiryDate"), maturity),
         '"Expiry must be after the reporting date, at most the maturity"'),
        # Every day to the expiry closed on the Params table: no time left to price, as the engine rejects it.
        ("IF(%s,%s<=0,FALSE)" % (IS_OPTION, years(name("ExpiryDate"))), '"No counted day is left before the expiry"'),
        ("AND(%s,%s,NOT(ISNUMBER(%s)))" % (IS_OPTION, IR_CR, name("StartDate")),
         '"IR and credit options need the start date of the underlying"'),
        ("AND(%s,NOT(AND(ISNUMBER(%s),ISNUMBER(%s))))" % (IS_OPTION, price, strike),
         '"Enter the underlying price and the strike"'),
        ("IF(%s,IF(ISNUMBER(%s),OR(%s+%s<=0,%s+%s<=0),TRUE),FALSE)" % (IS_OPTION, lam, price, lam, strike, lam),
         '"Price and strike plus lambda must be above zero"'),
        ("AND(%s,NOT(N(%s)>0))" % (IS_OPTION, at(column, rows, "vol")),
         '"The Params row has no supervisory option volatility"'),
        ('IF(%s="FX",OR(LEN(%s)<>6,%s=%s),FALSE)' % (AC, pair, first, second),
         '"Enter the FX pair as six letters, such as EURUSD"'),
        ('IF(%s="FX",NOT(AND(%s,%s)),FALSE)' % (AC, known % rate(first), known % rate(second)),
         '"A currency of the pair is not in the FX rates of Params"'),
        ('IF(%s="FX",AND(%s<>%s,%s<>%s),FALSE)' % (AC, at(column, rows, "notional_ccy"), first,
                                               at(column, rows, "notional_ccy"), second),
         '"The notional currency must be one of the pair"'),
        ('IF(AND(%s="FX",%s),NOT(OR(%s<%s,AND(%s=9,%s=9,%s<%s))),FALSE)' % (
            AC, IS_OPTION, quote_rank(first), quote_rank(second), quote_rank(first), quote_rank(second),
            first, second),
         '"Enter an FX option pair in market quote order, as USDJPY"'),
        ('IF(%s="STM",IF(ISNUMBER(%s),OR(%s<=AsOfDate,%s>%s),TRUE),FALSE)' % (
            name("Settlement"), name("NextReset"), name("NextReset"), name("NextReset"), maturity),
         '"Next reset: after the reporting date, at most the maturity"'),
        ('AND(%s<>"STM",%s<>"")' % (name("Settlement"), name("NextReset")), '"A next reset date needs the settlement type STM"'),
    )
    body = '"OK"'
    for condition, message in reversed(checks):
        body = "IF(%s,%s,%s)" % (condition, message, body)
    return 'IF(%s="","Enter a trade",%s)' % (AC, body)


def netting_set_check(column: str, rows: dict[str, int]) -> str:
    reg = regime(column)
    checks = (
        ("AND(NOT(%s),N(%s)>0)" % (MARGINED, name("VM")), '"VM held on an unmargined netting set"'),
        ('AND(%s="CRR",NOT(%s),N(%s)<0)' % (reg, MARGINED, name("VM")),
         '"VM posted on an unmargined set (CRR Art. 272(7a))"'),
        ('AND(%s,%s="STM")' % (MARGINED, name("Settlement")),
         '"A trade settled to market cannot be in a margined netting set"'),
        ('AND(%s="CRR",%s="IR",ISLOGICAL(IRBucketOffset),IRBucketOffset=FALSE)' % (reg, AC),
         '"IRBucketOffset FALSE of Params is not allowed under the CRR"'),
        ("OR(N(%s)<0,N(%s)<0)" % (name("TH"), name("MTA")), '"Threshold and MTA must be zero or more"'),
    )
    body = '"OK"'
    for condition, message in reversed(checks):
        body = "IF(%s,%s,%s)" % (condition, message, body)
    return body


def mpor_floor(column: str, rows: dict[str, int]) -> str:
    role = name("ClearingRole")
    cleared, bilateral = p("MPORFloorCleared", 5), p("MPORFloorBilateral", 10)
    floor = 'IF(%s="CM",%s,IF(%s="CLIENT",IF(%s="CRR",%s,%s),%s))' % (
        role, cleared, role, regime(column), cleared, bilateral, bilateral)
    floor = 'IF(%s="Y",MAX(%s,%s),%s)' % (name("LargeIlliquid"), floor, p("MPORFloorLarge", 20), floor)
    return gate(column, rows, 'IF(NOT(%s),"-",(%s+MAX(1,N(%s))-1)*IF(%s="Y",2,1))' % (
        MARGINED, floor, name("RemarginBD"), name("Disputes")))


def option_delta(column: str, rows: dict[str, int]) -> str:
    lam, vol, expiry = at(column, rows, "lambda"), at(column, rows, "vol"), at(column, rows, "T")
    d1 = "(LN((%s+%s)/(%s+%s))+0.5*%s^2*%s)/(%s*SQRT(%s))" % (
        name("Price"), lam, name("Strike"), lam, vol, expiry, vol, expiry)
    shape = 'IF(%s,IF(%s="Call",NORMSDIST(%s),-NORMSDIST(-%s)),IF(%s,15/((1+14*%s)*(1+14*%s)),1))' % (
        IS_OPTION, name("OptionType"), d1, d1, IS_CDO, name("Attachment"), name("Detachment"))
    return gate(column, rows, '%s*IF(%s="Long",1,-1)*IF(%s="FX",%s,1)' % (
        shape, name("Direction"), AC, at(column, rows, "pair_sign")))


STEPS = (
    Step("trade_check", "Trade check", "status", trade_check,
         "OK, or Rejected: the first rule of the engine the trade fails is then shown here.", gated=False),
    Step("set_check", "Netting set check", "status", netting_set_check,
         "OK, or Rejected: the rule of the engine the netting set fails is then shown here.", gated=False),
    Step("status", "Status", "status",
         lambda c, r: 'IF(%s<>"OK",%s,%s)' % (at(c, r, "trade_check"), at(c, r, "trade_check"), at(c, r, "set_check")),
         "OK when both checks above are OK, else Rejected. The figures below need OK.", gated=False),
    Step("key", "Supervisory factor row", "text", key_formula,
         "SF_Key of the Params table. Credit: the equivalent row of the regime (CQS1 = AAA and AA, CQS2 = A, "
         "CQS3 = BBB, CQS4 = BB, CQS5 = B, CQS6 = CCC).", gated=False),
    Step("pair", "FX pair", "text", fx_pair,
         "FX: the risk factor without separators.", shared=True, gated=False),
    Step("pair_sign", "FX pair order", "whole", pair_sign,
         "FX: +1 when the pair is in alphabetical order, -1 when inverted: the delta's sign, as on TradeCalc.",
         shared=True, gated=False),
    Step("notional_ccy", "Notional currency", "text",
         lambda c, r: 'IF(%s="","",IF(%s="",ReportingCcy,UPPER(%s)))' % (AC, name("NotionalCcy"), name("NotionalCcy")),
         "Blank = the reporting currency.", shared=True, gated=False),
    Step("notional_rate", "FX rate, notional currency", "rate",
         lambda c, r: 'IF(%s="","",%s)' % (at(c, r, "notional_ccy"), rate(at(c, r, "notional_ccy"))),
         "Units of the currency per 1 unit of the reporting currency (Params FX rates).", shared=True, gated=False),
    Step("notional", "Notional, reporting currency", "amount",
         lambda c, r: 'IF(AND(ISNUMBER(%s),ISNUMBER(%s)),%s/%s,"")' % (
             name("Notional"), at(c, r, "notional_rate"), name("Notional"), at(c, r, "notional_rate")),
         "Notional / FX rate.", shared=True, gated=False),
    Step("mtm_ccy", "MtM currency", "text",
         lambda c, r: 'IF(%s="","",IF(%s="",%s,UPPER(%s)))' % (AC, name("MtMCcy"), at(c, r, "notional_ccy"),
                                                             name("MtMCcy")),
         "Blank = the notional currency.", shared=True, gated=False),
    Step("mtm_rate", "FX rate, MtM currency", "rate",
         lambda c, r: 'IF(%s="","",%s)' % (at(c, r, "mtm_ccy"), rate(at(c, r, "mtm_ccy"))),
         "Units of the currency per 1 unit of the reporting currency.", shared=True, gated=False),
    Step("V", "V: MtM, reporting currency", "amount",
         lambda c, r: 'IF(AND(ISNUMBER(%s),ISNUMBER(%s)),%s/%s,"")' % (
             name("MtM"), at(c, r, "mtm_rate"), name("MtM"), at(c, r, "mtm_rate")),
         "MtM / FX rate; the value V of the netting set's only trade.", shared=True, gated=False),
    Step("maturity_date", "Maturity date used", "date",
         lambda c, r: 'IF(%s="","",IF(ISNUMBER(%s),%s,IF(ISNUMBER(%s),%s,IF(ISNUMBER(%s),%s,""))))' % (
             AC, name("MaturityDate"), name("MaturityDate"), name("EndDate"), name("EndDate"),
             name("ExpiryDate"), name("ExpiryDate")),
         "Maturity; blank = end date, then option expiry.", shared=True, gated=False),
    Step("end_date", "End date used", "date",
         lambda c, r: 'IF(%s="","",IF(ISNUMBER(%s),%s,%s))' % (AC, name("EndDate"), name("EndDate"),
                                                             at(c, r, "maturity_date")),
         "End; blank = the maturity date used.", shared=True, gated=False),
    Step("S", "S, start (years)", "years",
         lambda c, r: 'IF(%s="","",IF(ISNUMBER(%s),MAX(0,%s),0))' % (AC, name("StartDate"), years(name("StartDate"))),
         "Days from the reporting date / year basis, floored at 0; blank start = 0 (CRE52.34; Art. 279b).",
         shared=True, gated=False),
    Step("E", "E, end (years)", "years",
         lambda c, r: 'IF(ISNUMBER(%s),%s,"")' % (at(c, r, "end_date"), years(at(c, r, "end_date"))),
         "Days from the reporting date to the end date / year basis.", shared=True, gated=False),
    Step("M", "M, maturity (years)", "years",
         lambda c, r: 'IF(ISNUMBER(%s),IF(%s="STM",IF(ISNUMBER(%s),%s,""),%s),"")' % (
             at(c, r, "maturity_date"), name("Settlement"), name("NextReset"), years(name("NextReset")),
             years(at(c, r, "maturity_date"))),
         "To the maturity date; STM: to the next reset (CRE52.48; Art. 279c(1)(a)).", shared=True, gated=False),
    Step("T", "T, option expiry (years)", "years",
         lambda c, r: 'IF(NOT(%s),"-",IF(ISNUMBER(%s),%s,""))' % (IS_OPTION, name("ExpiryDate"),
                                                                years(name("ExpiryDate"))),
         "Options only.", shared=True, gated=False),
    Step("SD", "Supervisory duration SD", "factor",
         lambda c, r: gate(c, r, 'IF(%s,MAX((EXP(-0.05*%s)-EXP(-0.05*%s))/0.05,%s/%s),"-")' % (
             IR_CR, at(c, r, "S"), at(c, r, "E"), p("SDFloorBD", 10), BDY)),
         "IR and CR: (exp(-0.05 S) - exp(-0.05 E)) / 0.05, floored at SDFloorBD / BusinessDaysPerYear "
         "(CRE52.34; Art. 279b(1)(a)).", shared=True),
    Step("d", "Adjusted notional d", "amount",
         lambda c, r: gate(c, r, "IF(%s,%s*%s,%s)" % (IR_CR, at(c, r, "notional"), at(c, r, "SD"),
                                                      at(c, r, "notional"))),
         "IR and CR: notional x SD; FX, EQ, CO, OT: the notional (CRE52.34-36; Art. 279b).", shared=True),
    Step("vol", "Supervisory option volatility", "percent",
         lambda c, r: 'IF(NOT(%s),"-",IFERROR(%s,""))' % (IS_OPTION, sf_lookup(SF_VOLS, c, r)),
         "Options: the volatility of the supervisory factor row (CRE52.72; Art. 279a Table 1).", gated=False),
    Step("lambda", "Lambda shift", "factor",
         lambda c, r: ('IF(NOT(%s),"-",IF(AND(%s="CRR",OR(%s="IR",%s="CO")),IF(AND(ISNUMBER(%s),ISNUMBER(%s)),'
                       'IF(%s="IR",MAX(%s-MIN(%s,%s),0),MAX(-(1+%s)*MIN(%s,%s),0)),""),N(%s)))') % (
             IS_OPTION, regime(c), AC, AC, name("Price"), name("Strike"), AC, p("LambdaThresholdIR", 0.001),
             name("Price"), name("Strike"), p("LambdaThresholdCO", 0.1), name("Price"), name("Strike"),
             name("Lambda")),
         "CRR, IR and commodity options: the RTS shift from the Params thresholds (Del. Reg. 2021/931 Art. 5); "
         "otherwise the lambda entered, blank = 0 (CRE52.40 FAQ).", gated=False),
    Step("delta", "Supervisory delta", "factor", option_delta,
         "Linear +1 / -1; options N(d1) or -N(-d1), sold with the opposite sign (CRE52.40; Art. 279a); CDO "
         "+/-15 / ((1 + 14 A)(1 + 14 D)) (CRE52.41); x FX pair order."),
    Step("SF", "Supervisory factor", "percent",
         lambda c, r: gate(c, r, '%s*IF(%s="Basis",%s,IF(%s="Volatility",%s,1))' % (
             sf_lookup(SF_FACTORS, c, r), name("Nature"), p("BasisFactor", 0.5), name("Nature"),
             p("VolatilityFactor", 5))),
         "The factor of the row, x BasisFactor for a basis trade, x VolatilityFactor for a volatility trade "
         "(CRE52.72, 52.46-47; Art. 280a-280f)."),
    Step("MF_U", "Maturity factor, unmargined", "factor",
         lambda c, r: gate(c, r, "SQRT(MIN(MAX(%s,%s/%s),1))" % (at(c, r, "M"), p("MinMaturityBD", 10), BDY)),
         "sqrt(min(max(M, MinMaturityBD / BusinessDaysPerYear), 1)) (CRE52.48; Art. 279c(1)(a)).", shared=True),
    Step("MPOR_floor", "MPOR before override (BD)", "whole", mpor_floor,
         "Margined: floor + remargin frequency - 1, doubled with disputes; floor 10 BD bilateral, 5 cleared "
         "(the client under the CRR only), 20 large or illiquid (CRE52.50-52; Art. 285(2)-(5))."),
    Step("MPOR", "MPOR (BD)", "whole",
         lambda c, r: gate(c, r, 'IF(NOT(%s),"-",IF(AND(ISNUMBER(%s),N(%s)>=%s),%s,%s))' % (
             MARGINED, name("MPOROverride"), name("MPOROverride"), at(c, r, "MPOR_floor"), name("MPOROverride"),
             at(c, r, "MPOR_floor"))),
         "The override when it is at least the floor, otherwise the floor."),
    Step("MF_M", "Maturity factor, margined", "factor",
         lambda c, r: gate(c, r, 'IF(NOT(%s),"-",1.5*SQRT(%s/%s))' % (MARGINED, at(c, r, "MPOR"), BDY)),
         "1.5 x sqrt(MPOR / BusinessDaysPerYear) (CRE52.52; Art. 279c(1)(b))."),
    Step("EN", "Effective notional", "amount",
         lambda c, r: gate(c, r, "%s*%s*IF(%s,%s,%s)" % (at(c, r, "delta"), at(c, r, "d"), MARGINED,
                                                        at(c, r, "MF_M"), at(c, r, "MF_U"))),
         "delta x d x MF of the netting set's basis."),
    Step("AddOn", "Add-on", "amount",
         lambda c, r: gate(c, r, "%s*ABS(%s)" % (at(c, r, "SF"), at(c, r, "EN"))),
         "SF x |effective notional|: for one trade every asset-class formula gives this (CRE52.57-71; "
         "Art. 280a-280f)."),
    Step("C", "C = VM + NICA", "amount",
         lambda c, r: gate(c, r, "N(%s)+N(%s)" % (name("VM"), name("NICA"))),
         "Collateral held positive, posted negative."),
    Step("RC", "Replacement cost RC", "amount",
         lambda c, r: gate(c, r, "IF(%s,MAX(%s-%s,N(%s)+N(%s)-N(%s),0),MAX(%s-%s,0))" % (
             MARGINED, at(c, r, "V"), at(c, r, "C"), name("TH"), name("MTA"), name("NICA"), at(c, r, "V"),
             at(c, r, "C"))),
         "Unmargined max(V - C, 0); margined max(V - C, TH + MTA - NICA, 0) (CRE52.10, 52.18; Art. 275)."),
    Step("multiplier", "Multiplier", "factor",
         lambda c, r: gate(c, r, multiplier("%s-%s" % (at(c, r, "V"), at(c, r, "C")), at(c, r, "AddOn"))),
         "min(1, floor + (1 - floor) exp((V - C) / (2 (1 - floor) add-on))), floor MultiplierFloor "
         "(CRE52.23; Art. 278(3))."),
    Step("PFE", "PFE", "amount",
         lambda c, r: gate(c, r, "%s*%s" % (at(c, r, "multiplier"), at(c, r, "AddOn"))),
         "Multiplier x add-on (CRE52.20; Art. 278(1))."),
    Step("alpha", "Alpha", "factor",
         lambda c, r: gate(c, r, "IF(AND(ISNUMBER(%s),N(%s)>0),%s,%s)" % (
             name("AlphaOverride"), name("AlphaOverride"), name("AlphaOverride"), p("Alpha", 1.4))),
         "The override, otherwise Alpha of Params (CRE52.1; Art. 274(2)).", shared=True),
    Step("EAD_basis", "EAD before the cap", "amount",
         lambda c, r: gate(c, r, "%s*(%s+%s)" % (at(c, r, "alpha"), at(c, r, "RC"), at(c, r, "PFE"))),
         "alpha x (RC + PFE)."),
    Step("cap_C", "Cap: C, NICA only", "amount",
         lambda c, r: gate(c, r, 'IF(NOT(%s),"-",N(%s))' % (MARGINED, name("NICA"))),
         "Margined: the unmargined basis counts the NICA only, in both regimes (CRE52.2; Art. 274(3))."),
    Step("cap_RC", "Cap: RC", "amount",
         lambda c, r: gate(c, r, 'IF(NOT(%s),"-",MAX(%s-%s,0))' % (MARGINED, at(c, r, "V"), at(c, r, "cap_C"))),
         "max(V - NICA, 0)."),
    Step("cap_AddOn", "Cap: add-on, unmargined", "amount",
         lambda c, r: gate(c, r, 'IF(NOT(%s),"-",%s*ABS(%s*%s*%s))' % (
             MARGINED, at(c, r, "SF"), at(c, r, "delta"), at(c, r, "d"), at(c, r, "MF_U"))),
         "The add-on with the unmargined maturity factor."),
    Step("cap_multiplier", "Cap: multiplier", "factor",
         lambda c, r: gate(c, r, 'IF(NOT(%s),"-",%s)' % (MARGINED, multiplier(
             "%s-%s" % (at(c, r, "V"), at(c, r, "cap_C")), at(c, r, "cap_AddOn")))),
         "The multiplier of V - NICA and the unmargined add-on."),
    Step("cap_EAD", "Cap: EAD, unmargined", "amount",
         lambda c, r: gate(c, r, 'IF(NOT(%s),"-",%s*(%s+%s*%s))' % (
             MARGINED, at(c, r, "alpha"), at(c, r, "cap_RC"), at(c, r, "cap_multiplier"), at(c, r, "cap_AddOn"))),
         "alpha x (RC + multiplier x add-on), unmargined."),
    Step("EAD", "EAD", "amount",
         lambda c, r: gate(c, r, "IF(%s,MIN(%s,%s),%s)" % (MARGINED, at(c, r, "EAD_basis"), at(c, r, "cap_EAD"),
                                                           at(c, r, "EAD_basis"))),
         "Margined: the lower of the EAD and its unmargined cap; unmargined: the EAD (CRE52.1-2; Art. 274)."),
    Step("cap_applied", "Cap applied", "text",
         lambda c, r: gate(c, r, 'IF(NOT(%s),"n/a",IF(%s<%s,"Y","N"))' % (MARGINED, at(c, r, "cap_EAD"),
                                                                         at(c, r, "EAD_basis"))),
         "Y when the unmargined cap is lower, as on Results."),
)
STEP_ROWS = {step.key: FIRST_STEP_ROW + index for index, step in enumerate(STEPS)}
OUTPUT_NAMES = {"Calc_Status": "status", "Calc_AddOn": "AddOn", "Calc_RC": "RC", "Calc_Multiplier": "multiplier",
                "Calc_PFE": "PFE", "Calc_EAD": "EAD"}

# The check rows keep the sheet's row height (#1092). Their CRR and BCBS cells still hold OK or the full reason,
# which Calc_Status and the gates of the steps read; a conditional format shows a reason as Rejected, and the
# Rule and reference cell of the trade and netting set checks shows the reason itself, where there is room.
REJECTED = "Rejected"
NO_TRADE = "Enter a trade"       # the checks of an empty trade: short enough to show as it is
CHECK_ROWS = tuple(step.key for step in STEPS if step.style == "status")
REASON_ROWS = ("trade_check", "set_check")   # the Status row repeats one of their reasons: its rule stays


def reason_formula(row: int, rule: str) -> str:
    """The Rule and reference cell of a check row: the rule while both regimes are OK, else the reason of each
    regime that is not OK, once when both give the same."""
    crr, bcbs = "%s%d" % (CRR, row), "%s%d" % (BCBS, row)
    return ('IF(OR(AND(%s="OK",%s="OK"),%s="%s"),"%s",IF(%s=%s,%s,IF(%s="OK",%s&": "&%s,IF(%s="OK",%s&": "&%s,'
            '%s&": "&%s&"; "&%s&": "&%s))))') % (
        crr, bcbs, crr, NO_TRADE, rule.replace('"', '""'), crr, bcbs, crr, crr, regime(BCBS), bcbs, bcbs,
        regime(CRR), crr, regime(CRR), crr, regime(BCBS), bcbs)


def reason_text(crr: object, bcbs: object, rule: str) -> str:
    """What `reason_formula` shows, for the values of the two regimes."""
    if (_eq(crr, "OK") and _eq(bcbs, "OK")) or _eq(crr, NO_TRADE):
        return rule
    if _text(crr).upper() == _text(bcbs).upper():
        return _text(crr)
    if _eq(crr, "OK"):
        return "BCBS: " + _text(bcbs)
    if _eq(bcbs, "OK"):
        return "CRR: " + _text(crr)
    return "CRR: %s; BCBS: %s" % (_text(crr), _text(bcbs))

NOTES = (
    ("How it works", "The trade is the only one of its netting set. Each step is an Excel formula that reads Params "
     "as the engine does (supervisory factors, FX rates, alpha, floors), so the sheet works with macros disabled, "
     "changes as you type and leaves the run, the results and the fingerprint of the inputs unchanged."),
    ("Credit ratings", "The CRR has credit quality steps where Basel has ratings, with the same factors. The "
     "calculator reads a sub-class of either regime as the equivalent row of the other: CQS1 = AAA and AA, CQS2 = "
     "A, CQS3 = BBB, CQS4 = BB, CQS5 = B, CQS6 = CCC. The engine does not map them: on Trades, enter the "
     "sub-class of the netting set's regime."),
    ("Dates", "S, E, M and T are the calendar days from the reporting date over the year basis of Params, less "
     "the closing days of the Params table when the calendar is TABLE. The calculator does not follow the ACTUAL "
     "year or the WEEKENDS and TARGET calendars; the Params block on the left says when Params use them."),
    ("Not covered", "CCP netting sets, several margin agreements in one netting set and trades split into economic "
     "legs: enter them on Trades and NettingSets and run the engine."),
)


# ----------------------------------------------------------------- mirror -----
def _text(value: object) -> str:
    return "" if value is None else str(value)


def _eq(value: object, text: str) -> bool:
    return isinstance(value, str) and value.upper() == text.upper()


def _num(value: object) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _n(value: object) -> float:
    return float(value) if _num(value) else 0.0  # type: ignore[arg-type]


def _param(params: dict[str, object], key: str, default: float) -> float:
    value = params.get(key)
    return default if value in (None, "") else float(value)  # type: ignore[arg-type]


def norm_cdf(x: float) -> float:
    return 0.5 * math.erfc(-x / math.sqrt(2.0))


def _multiplier(v_minus_c: float, add_on: float, floor: float) -> float:
    if add_on == 0:
        return 1.0
    if v_minus_c >= 0:
        return 1.0
    scale = 2 * (1 - floor) * add_on
    if v_minus_c < -700 * scale:
        return floor
    return min(1.0, floor + (1 - floor) * math.exp(v_minus_c / scale))


@dataclass
class ParamsView:
    """What the Calculator reads from Params."""
    values: dict[str, object]
    table: list[tuple[str, float, object, str]]     # SF_Key, factor, vol, regimes
    fx: dict[str, float]
    holidays: list[float]

    def years_basis(self) -> float:
        value = self.values.get("YearConvention")
        return float(value) if _num(value) else 365.0  # type: ignore[arg-type]

    def use_table(self) -> bool:
        calendar = _text(self.values.get("Calendar")).strip().upper()
        return calendar in ("", "TABLE")

    def years(self, date: float) -> float:
        as_of = float(self.values["AsOfDate"])  # type: ignore[arg-type]
        closed = 0.0
        if self.use_table():
            closed = float(len({h for h in self.holidays if as_of < h <= date}))
        return (date - as_of - closed) / self.years_basis()

    def rate(self, code: str) -> object:
        if code in self.fx:
            return self.fx[code]
        return 1.0 if code == _text(self.values.get("ReportingCcy")).upper() else "Not in Params"

    def row(self, key: str) -> tuple[str, float, object, str] | None:
        return next((r for r in self.table if r[0].upper() == key.upper()), None)


def evaluate(inputs: dict[str, object], view: ParamsView) -> dict[str, tuple[object, object]]:
    """The value of every step under CRR and BCBS, as the sheet's formulas give it."""
    out = {regime_name: _evaluate(inputs, view, regime_name) for regime_name in ("CRR", "BCBS")}
    return {step.key: (out["CRR"][step.key], out["BCBS"][step.key]) for step in STEPS}


def _evaluate(i: dict[str, object], view: ParamsView, regime_name: str) -> dict[str, object]:  # noqa: C901
    v = view.values
    as_of = float(v["AsOfDate"])  # type: ignore[arg-type]
    g: dict[str, object] = {}
    ac = _text(i.get("AssetClass")).upper()
    sub = _text(i.get("SubClass")).upper()
    option, cdo = _eq(i.get("Instrument"), "Option"), _eq(i.get("Instrument"), "CDO")
    margined = _eq(i.get("Margined"), "Y")
    bdy = _param(v, "BusinessDaysPerYear", 250)

    if ac == "":
        g["key"] = ""
    elif ac in ("IR", "FX", "OT"):
        g["key"] = ac
    elif ac == "CR":
        if regime_name == "CRR":
            mapped = CR_STEPS[CR_RATINGS.index(sub)] if sub in CR_RATINGS else sub
        else:
            steps = tuple("CQS%d" % n for n in range(1, 7))
            mapped = (("AAA",) + CR_RATINGS[2:])[steps.index(sub)] if sub in steps else sub
        g["key"] = ac + "_" + mapped
    else:
        g["key"] = ac + "_" + sub
    row = view.row(_text(g["key"])) if g["key"] else None

    pair = re.sub(r"[/\- .]", "", _text(i.get("RiskFactor"))).upper()
    g["pair"] = pair if ac == "FX" else "-"
    g["pair_sign"] = "-" if ac != "FX" else ("" if len(pair) != 6 else (1 if pair[:3] < pair[3:] else -1))
    g["notional_ccy"] = "" if ac == "" else (_text(i.get("NotionalCcy")).upper() or _text(v.get("ReportingCcy")))
    g["notional_rate"] = "" if g["notional_ccy"] == "" else view.rate(_text(g["notional_ccy"]))
    g["notional"] = (_n(i.get("Notional")) / float(g["notional_rate"])  # type: ignore[arg-type]
                     if _num(i.get("Notional")) and _num(g["notional_rate"]) else "")
    g["mtm_ccy"] = "" if ac == "" else (_text(i.get("MtMCcy")).upper() or _text(g["notional_ccy"]))
    g["mtm_rate"] = "" if g["mtm_ccy"] == "" else view.rate(_text(g["mtm_ccy"]))
    g["V"] = (_n(i.get("MtM")) / float(g["mtm_rate"])  # type: ignore[arg-type]
              if _num(i.get("MtM")) and _num(g["mtm_rate"]) else "")
    maturity: object = ""
    if ac != "":
        for field in ("MaturityDate", "EndDate", "ExpiryDate"):
            if _num(i.get(field)):
                maturity = i[field]
                break
    g["maturity_date"] = maturity
    g["end_date"] = "" if ac == "" else (i["EndDate"] if _num(i.get("EndDate")) else maturity)
    g["S"] = "" if ac == "" else (max(0.0, view.years(_n(i.get("StartDate")))) if _num(i.get("StartDate")) else 0)
    g["E"] = view.years(_n(g["end_date"])) if _num(g["end_date"]) else ""
    if not _num(maturity):
        g["M"] = ""
    elif _eq(i.get("Settlement"), "STM"):
        g["M"] = view.years(_n(i.get("NextReset"))) if _num(i.get("NextReset")) else ""
    else:
        g["M"] = view.years(_n(maturity))
    g["T"] = "-" if not option else (view.years(_n(i.get("ExpiryDate"))) if _num(i.get("ExpiryDate")) else "")
    g["vol"] = "-" if not option else (row[2] if row else "")
    price, strike = i.get("Price"), i.get("Strike")
    if not option:
        g["lambda"] = "-"
    elif regime_name == "CRR" and ac in ("IR", "CO"):
        if _num(price) and _num(strike):
            low = min(_n(price), _n(strike))
            g["lambda"] = (max(_param(v, "LambdaThresholdIR", 0.001) - low, 0.0) if ac == "IR"
                           else max(-(1 + _param(v, "LambdaThresholdCO", 0.1)) * low, 0.0))
        else:
            g["lambda"] = ""
    else:
        g["lambda"] = _n(i.get("Lambda"))

    g["trade_check"] = _trade_check(i, view, g, row, regime_name, ac, sub, option, cdo, as_of)
    g["set_check"] = _set_check(i, v, regime_name, ac, margined)
    g["status"] = g["trade_check"] if g["trade_check"] != "OK" else g["set_check"]
    ok = g["status"] == "OK"
    for key in ("SD", "d", "delta", "SF", "MF_U", "MPOR_floor", "MPOR", "MF_M", "EN", "AddOn", "C", "RC",
                "multiplier", "PFE", "alpha", "EAD_basis", "cap_C", "cap_RC", "cap_AddOn", "cap_multiplier",
                "cap_EAD", "EAD", "cap_applied"):
        g[key] = ""
    if not ok:
        return g
    assert row is not None
    s_years, e_years, m_years = _n(g["S"]), _n(g["E"]), _n(g["M"])
    notional = _n(g["notional"])
    if ac in ("IR", "CR"):
        g["SD"] = max((math.exp(-0.05 * s_years) - math.exp(-0.05 * e_years)) / 0.05,
                      _param(v, "SDFloorBD", 10) / bdy)
        g["d"] = notional * _n(g["SD"])
    else:
        g["SD"] = "-"
        g["d"] = notional
    sign = 1.0 if _eq(i.get("Direction"), "Long") else -1.0
    if option:
        lam, vol, t = _n(g["lambda"]), _n(g["vol"]), _n(g["T"])
        d1 = (math.log((_n(price) + lam) / (_n(strike) + lam)) + 0.5 * vol ** 2 * t) / (vol * math.sqrt(t))
        shape = norm_cdf(d1) if _eq(i.get("OptionType"), "Call") else -norm_cdf(-d1)
    elif cdo:
        shape = 15 / ((1 + 14 * _n(i.get("Attachment"))) * (1 + 14 * _n(i.get("Detachment"))))
    else:
        shape = 1.0
    g["delta"] = shape * sign * (_n(g["pair_sign"]) if ac == "FX" else 1.0)
    nature = 1.0
    if _eq(i.get("Nature"), "Basis"):
        nature = _param(v, "BasisFactor", 0.5)
    elif _eq(i.get("Nature"), "Volatility"):
        nature = _param(v, "VolatilityFactor", 5)
    g["SF"] = row[1] * nature
    g["MF_U"] = math.sqrt(min(max(m_years, _param(v, "MinMaturityBD", 10) / bdy), 1.0))
    if margined:
        role = _text(i.get("ClearingRole")).upper()
        cleared, bilateral = _param(v, "MPORFloorCleared", 5), _param(v, "MPORFloorBilateral", 10)
        floor = cleared if role == "CM" else (
            (cleared if regime_name == "CRR" else bilateral) if role == "CLIENT" else bilateral)
        if _eq(i.get("LargeIlliquid"), "Y"):
            floor = max(floor, _param(v, "MPORFloorLarge", 20))
        g["MPOR_floor"] = (floor + max(1.0, _n(i.get("RemarginBD"))) - 1) * (2 if _eq(i.get("Disputes"), "Y") else 1)
        override = i.get("MPOROverride")
        g["MPOR"] = override if _num(override) and _n(override) >= _n(g["MPOR_floor"]) else g["MPOR_floor"]
        g["MF_M"] = 1.5 * math.sqrt(_n(g["MPOR"]) / bdy)
    else:
        g["MPOR_floor"] = g["MPOR"] = g["MF_M"] = "-"
    delta, d = _n(g["delta"]), _n(g["d"])
    g["EN"] = delta * d * (_n(g["MF_M"]) if margined else _n(g["MF_U"]))
    g["AddOn"] = _n(g["SF"]) * abs(_n(g["EN"]))
    g["C"] = _n(i.get("VM")) + _n(i.get("NICA"))
    value, collateral, add_on = _n(g["V"]), _n(g["C"]), _n(g["AddOn"])
    if margined:
        g["RC"] = max(value - collateral, _n(i.get("TH")) + _n(i.get("MTA")) - _n(i.get("NICA")), 0.0)
    else:
        g["RC"] = max(value - collateral, 0.0)
    floor_pct = _param(v, "MultiplierFloor", 0.05)
    g["multiplier"] = _multiplier(value - collateral, add_on, floor_pct)
    g["PFE"] = _n(g["multiplier"]) * add_on
    override = i.get("AlphaOverride")
    g["alpha"] = override if _num(override) and _n(override) > 0 else _param(v, "Alpha", 1.4)
    g["EAD_basis"] = _n(g["alpha"]) * (_n(g["RC"]) + _n(g["PFE"]))
    if margined:
        g["cap_C"] = _n(i.get("NICA"))
        g["cap_RC"] = max(value - _n(g["cap_C"]), 0.0)
        g["cap_AddOn"] = _n(g["SF"]) * abs(delta * d * _n(g["MF_U"]))
        g["cap_multiplier"] = _multiplier(value - _n(g["cap_C"]), _n(g["cap_AddOn"]), floor_pct)
        g["cap_EAD"] = _n(g["alpha"]) * (_n(g["cap_RC"]) + _n(g["cap_multiplier"]) * _n(g["cap_AddOn"]))
        g["EAD"] = min(_n(g["EAD_basis"]), _n(g["cap_EAD"]))
        g["cap_applied"] = "Y" if _n(g["cap_EAD"]) < _n(g["EAD_basis"]) else "N"
    else:
        for key in ("cap_C", "cap_RC", "cap_AddOn", "cap_multiplier", "cap_EAD"):
            g[key] = "-"
        g["EAD"] = g["EAD_basis"]
        g["cap_applied"] = "n/a"
    return g


def _trade_check(i: dict[str, object], view: ParamsView, g: dict[str, object],  # noqa: C901
                 row: tuple[str, float, object, str] | None, regime_name: str, ac: str, sub: str, option: bool,
                 cdo: bool, as_of: float) -> str:
    if ac == "":
        return "Enter a trade"
    reporting_rate = view.rate(_text(view.values.get("ReportingCcy")).upper())
    if not _num(reporting_rate) or abs(_n(reporting_rate) - 1) > 1e-7:
        return "The rate of the reporting currency on Params must be 1"
    if ac == "OT" and regime_name == "BCBS":
        return "Not available under BCBS: other risks are a CRR class"
    if ac in ("CR", "EQ", "CO") and sub == "":
        return "Choose the sub-class"
    if row is None:
        return "The sub-class is not one of the asset class in Params"
    if _text(row[3]).upper() not in ("BOTH", "", regime_name):
        return "Not available under %s: the Params row is for the other regime" % regime_name
    if not (_eq(i.get("Direction"), "Long") or _eq(i.get("Direction"), "Short")):
        return "Choose Long or Short"
    if not _num(i.get("Notional")) or _n(i.get("Notional")) < 0:
        return "Enter the notional, zero or more"
    if not _num(i.get("MtM")):
        return "Enter the MtM"
    if not _num(g["notional_rate"]):
        return "The notional currency is not in the FX rates of Params"
    if not _num(g["mtm_rate"]):
        return "The MtM currency is not in the FX rates of Params"
    maturity = g["maturity_date"]
    if not _num(maturity):
        return "Enter the maturity or the end date"
    if _n(maturity) <= as_of:
        return "The trade has matured"
    if ac in ("IR", "CR") and _n(g["end_date"]) <= max(_n(i.get("StartDate")), as_of):
        return "The end date must follow the start and the reporting date"
    if cdo and ac != "CR":
        return "A CDO tranche is a credit trade"
    if cdo:
        a, d = i.get("Attachment"), i.get("Detachment")
        if not (_num(a) and _num(d)) or _n(a) < 0 or _n(d) > 1 or _n(a) >= _n(d):
            return "Enter attachment and detachment, 0 <= A < D <= 1"
    if option and not (_eq(i.get("OptionType"), "Call") or _eq(i.get("OptionType"), "Put")):
        return "Choose Call or Put"
    if option:
        expiry = i.get("ExpiryDate")
        if not _num(expiry) or _n(expiry) <= as_of or _n(expiry) > _n(maturity):
            return "Expiry must be after the reporting date, at most the maturity"
        if view.years(_n(expiry)) <= 0:
            return "No counted day is left before the expiry"
    if option and ac in ("IR", "CR") and not _num(i.get("StartDate")):
        return "IR and credit options need the start date of the underlying"
    if option and not (_num(i.get("Price")) and _num(i.get("Strike"))):
        return "Enter the underlying price and the strike"
    if option:
        lam = g["lambda"]
        if not _num(lam) or _n(i.get("Price")) + _n(lam) <= 0 or _n(i.get("Strike")) + _n(lam) <= 0:
            return "Price and strike plus lambda must be above zero"
        if not (_num(g["vol"]) and _n(g["vol"]) > 0):
            return "The Params row has no supervisory option volatility"
    if ac == "FX":
        pair = _text(g["pair"])
        first, second = pair[:3], pair[-3:]
        if len(pair) != 6 or first == second:
            return "Enter the FX pair as six letters, such as EURUSD"
        reporting = _text(view.values.get("ReportingCcy")).upper()
        if not all(code in view.fx or code == reporting for code in (first, second)):
            return "A currency of the pair is not in the FX rates of Params"
        if g["notional_ccy"] not in (first, second):
            return "The notional currency must be one of the pair"
        if option:
            def rank(code: str) -> int:
                return QUOTE_ORDER.index(code) + 1 if code in QUOTE_ORDER else 9
            if not (rank(first) < rank(second) or (rank(first) == 9 and rank(second) == 9 and first < second)):
                return "Enter an FX option pair in market quote order, as USDJPY"
    if _eq(i.get("Settlement"), "STM"):
        reset = i.get("NextReset")
        if not _num(reset) or _n(reset) <= as_of or _n(reset) > _n(maturity):
            return "Next reset: after the reporting date, at most the maturity"
    elif i.get("NextReset") not in (None, ""):
        return "A next reset date needs the settlement type STM"
    return "OK"


def _set_check(i: dict[str, object], v: dict[str, object], regime_name: str, ac: str, margined: bool) -> str:
    if not margined and _n(i.get("VM")) > 0:
        return "VM held on an unmargined netting set"
    if regime_name == "CRR" and not margined and _n(i.get("VM")) < 0:
        return "VM posted on an unmargined set (CRR Art. 272(7a))"
    if margined and _eq(i.get("Settlement"), "STM"):
        return "A trade settled to market cannot be in a margined netting set"
    if regime_name == "CRR" and ac == "IR" and v.get("IRBucketOffset") is False:
        return "IRBucketOffset FALSE of Params is not allowed under the CRR"
    if _n(i.get("TH")) < 0 or _n(i.get("MTA")) < 0:
        return "Threshold and MTA must be zero or more"
    return "OK"


# ------------------------------------------------------------- the template ---
INPUT_ROWS: dict[str, int] = {}
SECTION_ROWS: dict[str, int] = {}
_row = TRADE_ROW - 2
for _title, _fields in INPUT_SECTIONS:
    SECTION_ROWS[_title] = _row
    for _index, _field in enumerate(_fields):
        INPUT_ROWS[_field.name] = _row + 2 + _index
    _row += 2 + len(_fields) + 1
PARAMS_SECTION_ROW = _row
PARAMS_ROWS = ("Reporting date", "Reporting currency", "Year basis (days)", "Closing days of the table", "Note")
NOTES_ROW = max(STEP_ROWS.values()) + 2
CONVENTION_NOTE = (
    'IF(OR(AND(YearConvention<>"",NOT(ISNUMBER(YearConvention))),NOT(OR(TRIM(Calendar)="",'
    'UPPER(TRIM(Calendar))="TABLE",UPPER(TRIM(Calendar))="NONE"))),"Params use the "&IF(ISNUMBER(YearConvention),'
    '"",YearConvention&" year and the ")&IF(TRIM(Calendar)="","TABLE",Calendar)&" calendar: the calculator counts '
    'calendar days, so S, E, M and T, and the figures, can differ from the engine\'s.","S, E, M and T follow Params: '
    'calendar days over the year basis, less the closing days of the table when the calendar is TABLE.")')
PARAMS_FORMULAS = (
    ("AsOfDate", "date", None),
    ("ReportingCcy", "text", None),
    ("IF(ISNUMBER(YearConvention),YearConvention,365)", "whole", "Calc_YearBasis"),
    ('OR(TRIM(Calendar)="",UPPER(TRIM(Calendar))="TABLE")', "text", "Calc_UseTable"),
    (CONVENTION_NOTE, "note", None),
)
LAST_ROW = max(NOTES_ROW + len(NOTES), PARAMS_SECTION_ROW + 1 + len(PARAMS_ROWS))

STEP_FORMATS = {"amount": 4, "factor": 166, "years": 168, "date": 164, "rate": 170, "percent": 169, "whole": 1,
                "text": 0, "status": 0}
INPUT_FORMATS = {"amount": 174, "number": 174, "whole": 1, "date": 164, "text": 49, "list": 49}
EXISTING = {"title": 21, "title_margin": 22, "title_band": 23, "subtitle": 25, "subtitle_margin": 26,
            "subtitle_band": 27, "description": 2, "section": 37, "header": 40, "header_centre": 38}
PROMPT_LIMIT, TITLE_LIMIT = 255, 32


class SheetStyles(Styles):
    """The Calculator's cell formats: the title band, section and header formats of the other sheets by index,
    the rest found in the styles or added to them once."""

    def __init__(self, xml: str):
        super().__init__(xml)
        borders = need(r"<borders\b[^>]*>(.*?)</borders>", self.xml, re.S).group(1)
        grid = ('<border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/>'
                '</right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/>'
                '</bottom><diagonal/></border>')
        found = re.findall(r"<border\b.*?</border>|<border/>", borders, re.S)
        if grid not in found:
            raise ValueError(f"{TEMPLATE}: no thin grey border in the styles")
        self.grid = found.index(grid)
        self.check_existing()

    def check_existing(self) -> None:
        xfs = re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)", need(r"<cellXfs\b[^>]*>(.*?)</cellXfs>", self.xml, re.S).group(1),
                         re.S)
        for role, index in (("header", 40), ("header_centre", 38)):
            if 'fillId="0"' in xfs[index] or 'borderId="%d"' % self.grid not in xfs[index]:
                raise ValueError(f"{TEMPLATE}: the cell format {index} is no longer the table header ({role})")

    def format(self, font: int, number: int = 0, fill: int = 0, border: int = 0, horizontal: str | None = None,
               wrap: bool = False, unlocked: bool = False) -> int:
        alignment = '<alignment%s vertical="center"%s/>' % (' horizontal="%s"' % horizontal if horizontal else "",
                                                          ' wrapText="1"' if wrap else "")
        element = ('<xf numFmtId="%d" fontId="%d" fillId="%d" borderId="%d" xfId="0"%s%s%s%s applyAlignment="1"%s>'
                   '%s%s</xf>') % (
            number, font, fill, border, ' applyNumberFormat="1"' if number else "", ' applyFont="1"' if font else "",
            ' applyFill="1"' if fill else "", ' applyBorder="1"' if border else "",
            ' applyProtection="1"' if unlocked else "", alignment, '<protection locked="0"/>' if unlocked else "")
        return self._index("cellXfs", element)

    def rejected(self) -> int:
        """The conditional format of a check cell that holds a reason: the reason shows as Rejected, in the red of
        the workbook's other problem cells."""
        code = escape(';;;"%s"' % REJECTED, {'"': "&quot;"})
        found = re.search(r'<numFmt numFmtId="(\d+)" formatCode="%s"/>' % re.escape(code), self.xml)
        number = int(found.group(1)) if found else 1 + max(int(n) for n in re.findall(r'numFmtId="(\d+)"', self.xml))
        element = ('<dxf><font><color rgb="FF9C0006"/></font><numFmt numFmtId="%d" formatCode="%s"/><fill>'
                   '<patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>' % (number, code))
        return self._index("dxfs", element)


@dataclass
class Formats:
    label: int
    note: int
    rule: int
    reason: int
    status: int
    rejected: int
    inputs: dict[str, int]
    steps: dict[str, int]
    key_value: int


def formats(styles: SheetStyles) -> Formats:
    plain, bold = styles.font(9, "000000"), styles.font(9, "000000", bold=True)
    grey = styles.font(8, "595959")
    yellow, light = styles.fill("FFF2CC"), styles.fill("F7F7F7")
    inputs = {kind: styles.format(plain, number, yellow, styles.grid, "center", unlocked=True)
              for kind, number in INPUT_FORMATS.items()}
    steps = {kind: styles.format(bold if kind == "status" else plain, number, light, styles.grid, "center",
                                 wrap=kind == "status")
             for kind, number in STEP_FORMATS.items()}
    return Formats(label=styles.format(plain, border=styles.grid, horizontal="left"),
                   note=styles.format(plain, horizontal="left", wrap=True),
                   rule=styles.format(grey, border=styles.grid, horizontal="left", wrap=True),
                   # A reason longer than the column runs on into the empty columns: the row keeps its height.
                   reason=styles.format(grey, border=styles.grid, horizontal="left"),
                   status=steps["status"], rejected=styles.rejected(), inputs=inputs, steps=steps,
                   key_value=styles.format(bold, 4, light, styles.grid, "center"))


class Strings:
    """The shared strings of the package, with the ones the sheet needs added once."""

    def __init__(self, xml: str):
        self.xml = xml
        self.items = re.findall(r"<si>(.*?)</si>", xml, re.S)

    def index(self, text: str) -> int:
        element = "<t>%s</t>" % escape(text) if text == text.strip() else '<t xml:space="preserve">%s</t>' % escape(text)
        if element in self.items:
            return self.items.index(element)
        self.items.append(element)
        count = len(self.items)
        self.xml = re.sub(r'\buniqueCount="\d+"', 'uniqueCount="%d"' % count, self.xml, count=1)
        self.xml = re.sub(r'\bcount="(\d+)"', lambda m: 'count="%d"' % (int(m.group(1)) + 1), self.xml, count=1)
        self.xml = self.xml.replace("</sst>", "<si>%s</si></sst>" % element)
        return count - 1


def string_cell(reference: str, style: int, strings: Strings, text: str) -> str:
    return '<c r="%s" s="%d" t="s"><v>%d</v></c>' % (reference, style, strings.index(text))


def value_cell(reference: str, style: int, value: object) -> str:
    if value is None or value == "":
        return '<c r="%s" s="%d"/>' % (reference, style)
    if isinstance(value, str):
        return '<c r="%s" s="%d" t="inlineStr"><is><t>%s</t></is></c>' % (reference, style, escape(value))
    return '<c r="%s" s="%d"><v>%s</v></c>' % (reference, style, number_text(value))


def number_text(value: object) -> str:
    if isinstance(value, bool):
        return "1" if value else "0"
    number = float(value)  # type: ignore[arg-type]
    return str(int(number)) if number.is_integer() and abs(number) < 1e15 else repr(number)


def formula_cell(reference: str, style: int, formula: str, cached: object) -> str:
    if isinstance(cached, bool):
        return '<c r="%s" s="%d" t="b"><f>%s</f><v>%d</v></c>' % (reference, style, escape(formula), cached)
    if isinstance(cached, str):
        return '<c r="%s" s="%d" t="str"><f>%s</f><v>%s</v></c>' % (reference, style, escape(formula), escape(cached))
    return '<c r="%s" s="%d"><f>%s</f><v>%s</v></c>' % (reference, style, escape(formula), number_text(cached))


def params_view(package: Package) -> ParamsView:
    """Params as the template holds them: the named values, the supervisory table, the FX rates and the closing
    days, from the cached values."""
    from cover_sheet import cell_value
    names = defined_names(package.text("xl/workbook.xml"))
    values: dict[str, object] = {}
    for key in ("AsOfDate", "ReportingCcy", "Alpha", "MultiplierFloor", "BusinessDaysPerYear", "MinMaturityBD",
                "SDFloorBD", "MPORFloorBilateral", "MPORFloorCleared", "MPORFloorLarge", "BasisFactor",
                "VolatilityFactor", "IRBucketOffset", "LambdaThresholdIR", "LambdaThresholdCO", "YearConvention",
                "Calendar"):
        values[key] = _cached(cell_value(package, names[key]))
    offset = names["IRBucketOffset"]
    cell = re.search(r'<c r="%s"([^>]*)>(?:<f>[^<]*</f>)?<v>([^<]*)</v>' % offset.replace("$", "").split("!")[1],
                     package.text(next(p for n, _, p in sheet_list(package) if n == "Params")))
    if cell and 't="b"' in cell.group(1):
        values["IRBucketOffset"] = cell.group(2) == "1"
    table = []
    for row in range(35, 61):
        sf_key = _cached(cell_value(package, "Params!$C$%d" % row))
        if sf_key:
            table.append((str(sf_key), float(_cached(cell_value(package, "Params!$F$%d" % row)) or 0),  # type: ignore[arg-type]
                          _cached(cell_value(package, "Params!$H$%d" % row)),
                          str(_cached(cell_value(package, "Params!$J$%d" % row)) or "")))
    fx: dict[str, float] = {}
    seen: set[str] = set()
    for row in range(64, 64 + FX_ROWS):
        code, value = _cached(cell_value(package, "Params!$C$%d" % row)), _cached(cell_value(package, "Params!$E$%d" % row))
        if code and str(code).upper() not in seen:
            seen.add(str(code).upper())   # the first row of a currency, as MATCH finds it
            if _num(value) and float(value) > 0:  # type: ignore[arg-type]
                fx[str(code).upper()] = float(value)  # type: ignore[arg-type]
    holidays = [float(v) for row in range(64, 164)  # type: ignore[arg-type]
                if _num(v := _cached(cell_value(package, "Params!$I$%d" % row)))]
    return ParamsView(values, table, fx, holidays)


def _cached(value: object) -> object:
    if value is None:
        return None
    if type(value).__name__ == "Number":
        number = float(str(value))
        return int(number) if number.is_integer() else number
    return value


def example_inputs() -> dict[str, object]:
    return {field.name: field.example for _, fields in INPUT_SECTIONS for field in fields}


def validation(field: Field, reference: str) -> str:
    title = field.label if len(field.label) <= TITLE_LIMIT else field.label[:TITLE_LIMIT]
    if len(field.prompt) > PROMPT_LIMIT:
        raise ValueError(f"the prompt of {field.name} is longer than {PROMPT_LIMIT} characters")
    common = 'allowBlank="1" showInputMessage="1" showErrorMessage="1" promptTitle="%s" prompt="%s" sqref="%s"' % (
        escape(title, {'"': "&quot;"}), escape(field.prompt, {'"': "&quot;"}), reference)
    error = 'errorTitle="%s" error="%%s"' % escape(("Invalid " + field.label.lower())[:TITLE_LIMIT], {'"': "&quot;"})
    if field.kind == "list":
        source = '"%s"' % field.choices if "," in (field.choices or "") else field.choices
        return '<dataValidation type="list" %s %s><formula1>%s</formula1></dataValidation>' % (
            error % "Choose a value of the list.", common, escape(source or ""))
    if field.kind == "date":
        return ('<dataValidation type="date" %s %s><formula1>18264</formula1><formula2>110958</formula2>'
                '</dataValidation>') % (error % "Enter a date from 1950 to 2200.", common)
    if field.kind == "whole":
        return ('<dataValidation type="whole" %s %s><formula1>%s</formula1><formula2>10000</formula2>'
                '</dataValidation>') % (error % "Enter a whole number of business days.", common,
                                        "1" if field.name == "MPOROverride" else "0")
    if field.name in ("Notional", "TH", "MTA"):
        return ('<dataValidation type="decimal" operator="greaterThanOrEqual" %s %s><formula1>0</formula1>'
                '</dataValidation>') % (error % "Enter an amount, zero or more.", common)
    if field.name == "AlphaOverride":
        return ('<dataValidation type="decimal" operator="greaterThan" %s %s><formula1>0</formula1>'
                '</dataValidation>') % (error % "Enter a number above zero.", common)
    if field.name in ("Attachment", "Detachment"):
        return ('<dataValidation type="decimal" %s %s><formula1>0</formula1><formula2>1</formula2></dataValidation>'
                % (error % "Enter a decimal from 0 to 1.", common))
    if field.name == "Lambda":
        return ('<dataValidation type="decimal" operator="greaterThanOrEqual" %s %s><formula1>0</formula1>'
                '</dataValidation>') % (error % "Enter a shift, zero or more.", common)
    if field.kind in ("amount", "number"):
        return ('<dataValidation type="custom" %s %s><formula1>ISNUMBER(%s)</formula1></dataValidation>' % (
            error % "Enter a number.", common, reference))
    return '<dataValidation %s/>' % common


# ------------------------------------------------------------------- sheet ----
NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_WORKSHEET = NS_R + "/worksheet"
CT_WORKSHEET = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
NOTE_CHARS = 118                 # characters of a note on one line across G:I
RULE_CHARS = 84                  # characters of a rule on one line in column I
CONVENTION_HEIGHT = 63.0


def lines(text: str, width: int) -> int:
    return max(1, math.ceil(len(text) / width))


def sheet_xml(package: Package, styles: SheetStyles, strings: Strings, existing: str | None) -> str:
    """The Calculator's worksheet part; the parts the navigation bar draws are kept from the existing sheet."""
    look = formats(styles)
    view = params_view(package)
    values = evaluate(example_inputs(), view)
    cells: dict[int, dict[str, str]] = {row: {} for row in range(1, LAST_ROW + 1)}
    heights = {row: ROW_HEIGHT for row in range(1, LAST_ROW + 1)}
    heights.update(TITLE_HEIGHTS)
    merges: list[str] = []
    validations: list[str] = []

    # The title band, as on the other sheets (tools/navigation_bar.py moves nothing: the titles are in C).
    cells[1]["B"] = '<c r="B1" s="%d"/>' % EXISTING["title_margin"]
    cells[1]["C"] = string_cell("C1", EXISTING["title"], strings, "K-SACCR")
    cells[2]["B"] = '<c r="B2" s="%d"/>' % EXISTING["subtitle_margin"]
    cells[2]["C"] = string_cell("C2", EXISTING["subtitle"], strings, TITLE)
    for column in "DEFGHI":
        cells[1][column] = '<c r="%s1" s="%d"/>' % (column, EXISTING["title_band"])
        cells[2][column] = '<c r="%s2" s="%d"/>' % (column, EXISTING["subtitle_band"])
    cells[3]["C"] = string_cell("C3", EXISTING["description"], strings, DESCRIPTION)

    # Row 4, frozen with the titles: the EAD of both regimes stays in view.
    ead = STEP_ROWS["EAD"]
    cells[4]["F"] = string_cell("F4", look.label, strings, "EAD, reporting currency")
    for index, column in enumerate(REGIMES):
        cells[4][column] = formula_cell("%s4" % column, look.key_value, "%s%d" % (column, ead), values["EAD"][index])

    # The inputs.
    for title, fields in INPUT_SECTIONS:
        top = SECTION_ROWS[title]
        cells[top][LABEL] = string_cell("%s%d" % (LABEL, top), EXISTING["section"], strings, title)
        header(cells, strings, top + 1, ((LABEL, "Field", False), (INPUT, "Value", True)))
        for field in fields:
            row = INPUT_ROWS[field.name]
            cells[row][LABEL] = string_cell("%s%d" % (LABEL, row), look.label, strings, field.label)
            cells[row][INPUT] = value_cell("%s%d" % (INPUT, row), look.inputs[field.kind], field.example)
            validations.append(validation(field, "%s%d" % (INPUT, row)))

    # What the calculator reads from Params, and whether it follows their conventions.
    top = PARAMS_SECTION_ROW
    cells[top][LABEL] = string_cell("%s%d" % (LABEL, top), EXISTING["section"], strings, "Params read here")
    header(cells, strings, top + 1, ((LABEL, "Item", False), (INPUT, "Value", True)))
    cached_params = (view.values["AsOfDate"], view.values["ReportingCcy"], view.years_basis(), view.use_table(),
                     convention_note(view))
    for index, (caption, (formula, kind, _)) in enumerate(zip(PARAMS_ROWS, PARAMS_FORMULAS)):
        row = top + 2 + index
        cached = cached_params[index]
        if isinstance(cached, float) and cached.is_integer():
            cached = int(cached)
        if kind == "note":
            cells[row][LABEL] = formula_cell("%s%d" % (LABEL, row), look.note, formula, cached)
            cells[row][INPUT] = '<c r="%s%d" s="%d"/>' % (INPUT, row, look.note)
            merges.append("%s%d:%s%d" % (LABEL, row, INPUT, row))
            heights[row] = max(heights[row], CONVENTION_HEIGHT)
        else:
            cells[row][LABEL] = string_cell("%s%d" % (LABEL, row), look.label, strings, caption)
            cells[row][INPUT] = formula_cell("%s%d" % (INPUT, row), look.steps[kind], formula, cached)

    # The steps.
    cells[SECTION_ROWS["Trade"]][STEP] = string_cell("%s%d" % (STEP, SECTION_ROWS["Trade"]), EXISTING["section"],
                                                     strings, "Calculation, step by step")
    header(cells, strings, TRADE_ROW - 1, ((STEP, "Step", False), (CRR, "CRR", True), (BCBS, "BCBS", True),
                                           (RULE, "Rule and reference", False)))
    for step in STEPS:
        row = STEP_ROWS[step.key]
        cells[row][STEP] = string_cell("%s%d" % (STEP, row), look.label, strings, step.label)
        style = look.steps[step.style]
        for index, column in enumerate(REGIMES):
            # A step that waits for the status is worked out in each column: one regime may reject the trade.
            same = step.shared and not step.gated and column == BCBS
            formula = ("%s%d" % (CRR, row)) if same else step.formula(column, STEP_ROWS)
            cells[row][column] = formula_cell("%s%d" % (column, row), style, formula, values[step.key][index])
        if step.key in REASON_ROWS:
            cells[row][RULE] = formula_cell("%s%d" % (RULE, row), look.reason, reason_formula(row, step.rule),
                                            reason_text(*values[step.key], step.rule))
        else:
            cells[row][RULE] = string_cell("%s%d" % (RULE, row), look.rule, strings, step.rule)
        heights[row] = max(heights[row], lines(step.rule, RULE_CHARS) * 11.0 + 4)
    checks = "%s%d:%s%d" % (CRR, STEP_ROWS[CHECK_ROWS[0]], BCBS, STEP_ROWS[CHECK_ROWS[-1]])
    first = "%s%d" % (CRR, STEP_ROWS[CHECK_ROWS[0]])
    conditional = ('<conditionalFormatting sqref="%s"><cfRule type="expression" dxfId="%d" priority="1"><formula>%s'
                   '</formula></cfRule></conditionalFormatting>') % (
        checks, look.rejected, escape('AND(%s<>"OK",%s<>"%s")' % (first, first, NO_TRADE)))

    # The notes.
    cells[NOTES_ROW][STEP] = string_cell("%s%d" % (STEP, NOTES_ROW), EXISTING["section"], strings, "Notes")
    for index, (caption, text) in enumerate(NOTES):
        row = NOTES_ROW + 1 + index
        cells[row][STEP] = string_cell("%s%d" % (STEP, row), look.label, strings, caption)
        cells[row][CRR] = string_cell("%s%d" % (CRR, row), look.note, strings, text)
        for column in (BCBS, RULE):
            cells[row][column] = '<c r="%s%d" s="%d"/>' % (column, row, look.note)
        merges.append("%s%d:%s%d" % (CRR, row, RULE, row))
        heights[row] = max(heights[row], lines(text, NOTE_CHARS) * 12.0 + 6)

    order = "ABCDEFGHI"
    rows = "".join('<row r="%d" spans="2:9" ht="%s" customHeight="1">%s</row>' % (
        row, ("%.2f" % heights[row]).rstrip("0").rstrip("."),
        "".join(cells[row][c] for c in sorted(cells[row], key=order.index))) for row in range(1, LAST_ROW + 1))
    views = ('<sheetViews><sheetView showGridLines="0" zoomScaleNormal="100" workbookViewId="0">'
             '<pane xSplit="2" ySplit="4" topLeftCell="C5" activePane="bottomRight" state="frozen"/>'
             '<selection pane="topRight" activeCell="C1" sqref="C1"/>'
             '<selection pane="bottomLeft" activeCell="A5" sqref="A5"/>'
             '<selection pane="bottomRight" activeCell="D7" sqref="D7"/></sheetView></sheetViews>')
    margin_cols = navigation_bar.ORIGINAL_COLS
    drawing = ""
    if existing:
        views = need(r"<sheetViews>.*?</sheetViews>", existing, re.S).group(0)
        margin_cols = "".join(re.findall(r'<col min="[12]" max="[12]"[^>]*/>', existing)) or margin_cols
        found = re.search(r"<drawing r:id=\"[^\"]+\"/>", existing)
        drawing = found.group(0) if found else ""
    cols = margin_cols + "".join('<col min="%d" max="%d" width="%s" customWidth="1"/>' % (
        index, index, WIDTHS[letter]) for index, letter in ((order.index(c) + 1, c) for c in "CDEFGHI"))
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<worksheet xmlns="%s" xmlns:r="%s">'
        '<sheetPr codeName="%s"><tabColor rgb="FF%s"/><pageSetUpPr fitToPage="1"/></sheetPr>'
        '<dimension ref="A1:I%d"/>%s<sheetFormatPr defaultRowHeight="15"/><cols>%s</cols>'
        '<sheetData>%s</sheetData>'
        '<sheetProtection sheet="1" objects="1" scenarios="1"/>'
        '<mergeCells count="%d">%s</mergeCells>%s'
        '<dataValidations count="%d">%s</dataValidations>'
        '<pageMargins left="0.25" right="0.25" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>'
        '<pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/>%s'
        '</worksheet>') % (
        NS_MAIN, NS_R, CODE_NAME, TAB_COLOR, LAST_ROW, views, cols, rows, len(merges),
        "".join('<mergeCell ref="%s"/>' % m for m in merges), conditional, len(validations), "".join(validations),
        drawing)


def header(cells: dict[int, dict[str, str]], strings: Strings, row: int,
           columns: tuple[tuple[str, str, bool], ...]) -> None:
    for column, text, centre in columns:
        cells[row][column] = string_cell("%s%d" % (column, row),
                                         EXISTING["header_centre" if centre else "header"], strings, text)


def convention_note(view: ParamsView) -> str:
    calendar = _text(view.values.get("Calendar")).strip()
    year = view.values.get("YearConvention")
    if (year not in (None, "") and not _num(year)) or calendar.upper() not in ("", "TABLE", "NONE"):
        return ("Params use the " + ("" if _num(year) else "%s year and the " % year) + (calendar or "TABLE") +
                " calendar: the calculator counts calendar days, so S, E, M and T, and the figures, can differ "
                "from the engine's.")
    return ("S, E, M and T follow Params: calendar days over the year basis, less the closing days of the table "
            "when the calendar is TABLE.")


# ----------------------------------------------------------------- package ----
def add_sheet(package: Package) -> str:
    """Add an empty Calculator before TestCatalogue; return its part. Sheet-scoped names move with their
    sheets."""
    workbook = package.text("xl/workbook.xml")
    rels = package.text("xl/_rels/workbook.xml.rels")
    names = [name_ for name_, _, _ in sheet_list(package)]
    position = names.index(BEFORE)
    number = 1
    while package.has("xl/worksheets/sheet%d.xml" % number):
        number += 1
    part = "xl/worksheets/sheet%d.xml" % number
    rid = "rIdCalculator"
    package.put("xl/_rels/workbook.xml.rels", rels.replace(
        "</Relationships>", '<Relationship Id="%s" Type="%s" Target="worksheets/sheet%d.xml"/></Relationships>' % (
            rid, REL_WORKSHEET, number)))
    types = package.text("[Content_Types].xml")
    package.put("[Content_Types].xml", types.replace(
        "</Types>", '<Override PartName="/%s" ContentType="%s"/></Types>' % (part, CT_WORKSHEET)))
    sheet_id = max(int(n) for n in re.findall(r'<sheet\b[^>]*\bsheetId="(\d+)"', workbook)) + 1
    anchor = need(r'<sheet name="%s"' % BEFORE, workbook)
    workbook = (workbook[:anchor.start()] + '<sheet name="%s" sheetId="%d" r:id="%s"/>' % (SHEET, sheet_id, rid) +
                workbook[anchor.start():])
    workbook = re.sub(r'localSheetId="(\d+)"', lambda m: 'localSheetId="%d"' % (
        int(m.group(1)) + (1 if int(m.group(1)) >= position else 0)), workbook)
    package.put("xl/workbook.xml", workbook)
    package.put(part, "")
    return part


def shift_reference(reference: str, at_row: int) -> str:
    def move(match: re.Match[str]) -> str:
        row = int(match.group(3))
        return "%s%s%s%d" % (match.group(1), match.group(2), match.group(4) or "", row + 1 if row >= at_row else row)
    return re.sub(r"(\$?)([A-Z]{1,3})(\$?)(\d+)", lambda m: "%s%s%s%d" % (
        m.group(1), m.group(2), m.group(3), int(m.group(4)) + (1 if int(m.group(4)) >= at_row else 0)), reference)


def insert_row(xml: str, at_row: int, new_row: str) -> str:
    """Insert `new_row` as row `at_row` of a sheet, moving the rows from there down by one."""
    def row_element(match: re.Match[str]) -> str:
        number = int(match.group(1))
        if number < at_row:
            return match.group(0)
        text = re.sub(r'(<row r=")%d"' % number, r'\g<1>%d"' % (number + 1), match.group(0), count=1)
        return re.sub(r'(<c r="[A-Z]{1,3})%d"' % number, r'\g<1>%d"' % (number + 1), text)
    xml = re.sub(r'<row r="(\d+)"[^>]*?(?:/>|>.*?</row>)', row_element, xml, flags=re.S)
    for attribute_name in ("ref", "sqref"):
        xml = re.sub(r'(<(?:dimension|hyperlink|mergeCell|conditionalFormatting|dataValidation)\b[^>]*\b%s=")'
                     r'([^"]+)"' % attribute_name,
                     lambda m: m.group(1) + shift_reference(m.group(2), at_row) + '"', xml)
    before = re.search(r'<row r="%d"' % (at_row + 1), xml)
    if before is None:
        raise ValueError("no row %d to insert before" % at_row)
    return xml[:before.start()] + new_row + xml[before.start():]


def cell_text(xml: str, reference: str, strings: Strings) -> str | None:
    element = re.search(r'<c r="%s"([^>]*?)(?:/>|>(.*?)</c>)' % reference, xml, re.S)
    if element is None or element.group(2) is None:
        return None
    value = re.search(r"<v>([^<]*)</v>", element.group(2))
    if 't="s"' in element.group(1) and value:
        return navigation_bar.unescape("".join(re.findall(r"<t[^>]*>([^<]*)</t>", strings.items[int(value.group(1))])))
    return None


def list_row(xml: str, strings: Strings, column: str, text: str) -> int | None:
    for number in re.findall(r'<row r="(\d+)"', xml):
        if cell_text(xml, "%s%s" % (column, number), strings) == text:
            return int(number)
    return None


def add_home_row(package: Package, strings: Strings) -> bool:
    """A row for the Calculator in Home's list of sheets, linked to it, before TestCatalogue."""
    part = next(p for n, _, p in sheet_list(package) if n == "Home")
    xml = package.text(part)
    if "location=\"'%s'!A1\"" % SHEET in xml:
        return False
    at_row = list_row(xml, strings, "C", BEFORE)
    if at_row is None:
        raise ValueError(f"{TEMPLATE}: Home lists no {BEFORE}")
    model = need(r'<row r="%d"[^>]*>' % at_row, xml).group(0)
    styles = re.findall(r'<c r="([CD])%d" s="(\d+)"' % at_row, xml)
    style = dict(styles)
    new_row = '%s%s%s</row>' % (
        model.replace('r="%d"' % at_row, 'r="%d"' % at_row, 1),
        string_cell("C%d" % at_row, int(style["C"]), strings, SHEET),
        string_cell("D%d" % at_row, int(style["D"]), strings, HOME_TEXT))
    xml = insert_row(xml, at_row, new_row)
    link = need(r"<hyperlink [^>]*location=\"'%s'!A1\"[^>]*/>" % BEFORE, xml)
    xml = xml[:link.start()] + ('<hyperlink ref="C%d" location="\'%s\'!A1" display="%s"/>' % (at_row, SHEET, SHEET)) + \
        xml[link.start():]
    package.put(part, xml)
    return True


def add_readme_row(package: Package, strings: Strings) -> bool:
    """A row for the Calculator in the Sheets table of README, before TestCatalogue; the link to the reference
    card follows its row."""
    part = next(p for n, _, p in sheet_list(package) if n == "README")
    xml = package.text(part)
    added = False
    if list_row(xml, strings, "C", SHEET) is None:
        at_row = list_row(xml, strings, "C", BEFORE)
        if at_row is None:
            raise ValueError(f"{TEMPLATE}: README lists no {BEFORE}")
        model = need(r'<row r="%d"[^>]*>' % at_row, xml).group(0)
        style = dict(re.findall(r'<c r="([CD])%d" s="(\d+)"' % at_row, xml))
        new_row = "%s%s%s</row>" % (model, string_cell("C%d" % at_row, int(style["C"]), strings, SHEET),
                                    string_cell("D%d" % at_row, int(style["D"]), strings, README_TEXT))
        xml = insert_row(xml, at_row, new_row)
        added = True
    card = list_row(xml, strings, "C", "Reference card")
    if card is None:
        raise ValueError(f"{TEMPLATE}: README has no Reference card")
    xml = re.sub(r'HYPERLINK\("#README!C\d+"', 'HYPERLINK("#README!C%d"' % card, xml)
    package.put(part, xml)
    return added


def sheet_names(workbook: str, position: int) -> str:
    def block(rows: tuple[int, int]) -> str:
        return "%s!$%s$%d:$%s$%d" % (SHEET, INPUT, rows[0], INPUT, rows[1])
    for field in TRADE_FIELDS + NETTING_SET_FIELDS:
        workbook = put_name(workbook, name(field.name), "%s!$%s$%d" % (SHEET, INPUT, INPUT_ROWS[field.name]))
    workbook = put_name(workbook, "Calc_TradeInputs", block((INPUT_ROWS[TRADE_FIELDS[0].name],
                                                             INPUT_ROWS[TRADE_FIELDS[-1].name])))
    workbook = put_name(workbook, "Calc_NettingSetInputs", block((INPUT_ROWS[NETTING_SET_FIELDS[0].name],
                                                                  INPUT_ROWS[NETTING_SET_FIELDS[-1].name])))
    for output, key in OUTPUT_NAMES.items():
        workbook = put_name(workbook, output, "%s!$%s$%d:$%s$%d" % (SHEET, CRR, STEP_ROWS[key], BCBS, STEP_ROWS[key]))
    for index, (_, _, label) in enumerate(PARAMS_FORMULAS):
        if label:
            workbook = put_name(workbook, label, "%s!$%s$%d" % (SHEET, INPUT, PARAMS_SECTION_ROW + 2 + index))
    workbook = put_name(workbook, "Calc_SubClasses", SF_CATEGORIES)
    workbook = put_name(workbook, "Calc_Currencies", FX_CODES)
    workbook = put_name(workbook, "_xlnm.Print_Area", "%s!$C$1:$I$%d" % (SHEET, LAST_ROW), position)
    return workbook


# ------------------------------------------------------------------- build ----
def build(package: Package, contract: str) -> list[str]:
    """Write the Calculator into the package, then the navigation bar; return what was done."""
    sheets = sheet_list(package)
    names_found = [name_ for name_, _, _ in sheets]
    report = []
    existing = None
    if SHEET in names_found:
        if names_found.index(SHEET) + 1 != names_found.index(BEFORE):
            raise ValueError(f"{TEMPLATE}: {SHEET} is not the sheet before {BEFORE}")
        part = sheets[names_found.index(SHEET)][2]
        existing = package.text(part)
    else:
        part = add_sheet(package)
        report.append(f"{SHEET} added before {BEFORE} ({part})")
    position = [name_ for name_, _, _ in sheet_list(package)].index(SHEET)
    strings = Strings(package.text("xl/sharedStrings.xml"))
    styles = SheetStyles(package.text("xl/styles.xml"))
    if add_home_row(package, strings):
        report.append(f"Home lists {SHEET}")
    if add_readme_row(package, strings):
        report.append(f"README lists {SHEET}")
    package.put(part, sheet_xml(package, styles, strings, existing))
    package.put("xl/styles.xml", styles.xml)
    package.put("xl/sharedStrings.xml", strings.xml)
    package.put("xl/workbook.xml", sheet_names(package.text("xl/workbook.xml"), position))
    navigation_bar.build(package, contract)
    report.append(f"{SHEET}: {len(STEPS)} steps, {len(TRADE_FIELDS) + len(NETTING_SET_FIELDS)} inputs")
    return report


# ------------------------------------------------------------------- check ----
def problems(root: Path) -> list[str]:
    template = root / TEMPLATE
    contract = (root / navigation_bar.CONTRACT).read_text(encoding="utf-8")
    committed = Package(template)
    found: list[str] = []
    if SHEET not in [name_ for name_, _, _ in sheet_list(committed)]:
        return [f"{TEMPLATE}: no {SHEET} sheet; run tools/calculator_sheet.py --write"]
    rebuilt = Package(template)
    try:
        build(rebuilt, contract)
    except (ValueError, KeyError, StopIteration) as error:
        return [f"{TEMPLATE}: {error}"]
    changed = sorted(name_ for name_ in rebuilt.entries if committed.entries.get(name_) != rebuilt.entries[name_])
    if changed:
        found.append(f"{TEMPLATE}: the {SHEET} is not current in {', '.join(changed)}; "
                     "run tools/calculator_sheet.py --write")
    return found


def write(root: Path) -> list[str]:
    template = root / TEMPLATE
    package = Package(template)
    report = build(package, (root / navigation_bar.CONTRACT).read_text(encoding="utf-8"))
    package.write(template)
    return report


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    parser.add_argument("--write", action="store_true", help="write the Calculator into the template")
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
