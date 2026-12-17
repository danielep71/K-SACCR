# Stable Checks diagnostics

From v1.3.0, Checks and the exported `CHECKS` section have eight columns:

| Position | Header | Contract |
| --- | --- | --- |
| 1–6 | Severity, Sheet, Row, Reference, Message, Origin | Existing positions preserved. |
| 7 | Code | Stable, case-sensitive rule identifier. |
| 8 | Field | Field concerned; empty for a rule spanning fields or the whole run. |

`CORE_Config.bas` declares the codes. [diagnostics.json](diagnostics.json) is the
reviewable registry of meanings and active/retired status. No retired values may
be reused or deleted. Change wording freely; a changed rule meaning needs a new
code. Shared validators use one code with explicit field context (for example
`NS-FLAG` + `QCCP`), not a separate identifier per field. INFO rows also have codes.
The existing `CSV-*` identifiers and staging message prefixes retain their meaning.
CSV field names remain the contract's snake_case names; engine fields use workbook
labels. CSV diagnostics are documented in [the CSV contract](csv/CSV_CONTRACT.md).

The first run, input validation, staging validation or clear operation upgrades
older templates in place: Code and Field are appended after Origin, with no
column insertion. Rebuild from current sources before using the new interface.
The headers and data are covered by the existing output-layout and protection
lifecycle. There is no calculation-formula change.

Trade violations are now separate Checks rows instead of one concatenated ERROR
per rejected trade. The TradeCalc reason text stays aggregated; error counts now
count individual violations. Rejected-trade counts and EAD withholding do not
change. Economic-trade violations appear for each affected leg. Consumers must
match Code (and Field when appropriate), rather than message wording or a fixed
number of error lines. Existing INFO prose assertions can still verify detailed
regulatory explanations.

`RunSACCR_Silent` and `ValidateInputs_Silent` add `; codes=...` to the result
line, just before the closing `; cleanup=...`: distinct ERROR/WARNING codes in
encounter order, comma-separated, or empty if there are none. Codes come from the current engine log. Clear does not report
codes. Existing result fields retain their meaning except the more granular
error count. Consumers should parse named fields, not require an exact whole-line
match. Unexpected raised exceptions still use the established exception contract.

Evidence CSV export and output fingerprints use `CK_NCOLS = 8`: Code/Field are
included and changing either makes exported output stale. Earlier evidence stays
historical evidence with its original six-column schema; it must not be rewritten.

## Validation

`python tools/check_diagnostics.py --root .` runs in `tools/check.py`. It rejects
a Checks width other than eight or missing/mispositioned Code/Field constants,
missing/unknown engine emission codes, registry/constant mismatches, retired code
use and unused active codes. Only the private, reviewed forwarding wrappers may
pass a dynamic code. Mutation tests cover comments, strings, continuations,
missing/unknown codes, retirement, registry drift and the shared output width. Static analysis does not
replace Excel compilation or runtime verification.

The input-validation suite checks ERROR/WARNING identifiers, with explicit field
checks for shared text/date/flag validators; `RunCaseExpectingStop` now takes a
code. INFO-detail tests retain their wording checks. The staging suite verifies
Code/Field alongside its existing origin, cell-link and message contract.

## Registry

| Code | Status | Meaning / existing message context |
| --- | --- | --- |
| `C34-CODE-MISSING` | active | A counterparty in the COREP C 34.06 top twenty with neither an LEI nor a national code (WARNING); its EAD is unaffected (#903). |
| `C34-INVESTMENT-FIRM` | active | A counterparty in the COREP C 34.06 top twenty whose netting sets give the sector OFC while Investment firm is not Y or N, so the detailed sector cannot be chosen (WARNING) (#873). |
| `C34-SECTOR` | active | A counterparty in the COREP C 34.06 top twenty whose netting sets have no sector or different sectors (WARNING) (#903). |
| `C34-UNRANKED` | active | VALID CRR netting sets without a counterparty on Counterparties, which COREP C 34.06 cannot rank: their number and EAD (WARNING), when at least one VALID CRR netting set is linked (#903). |
| `CP-CATEGORY` | active | A report category outside BANK, NBFI, CORPORATE, CCP and CLEARING_BROKER (#831). |
| `CP-COUNTRY` | active | A country that is not an assigned ISO 3166-1 alpha-2 code, as listed on the hidden Lists sheet (#831, #863). |
| `CP-ID` | active | A Counterparties row with data but no ID, or an ID longer than 64 characters or holding \| or # (#831). |
| `CP-ID-DUPLICATE` | active | A counterparty ID repeated on Counterparties, compared case-insensitively (#831). |
| `CP-INTRAGROUP` | active | Intragroup is not Y or N (#831). |
| `CP-INVESTMENT-FIRM` | active | Investment firm is not Y or N (#873). |
| `CP-LEI` | active | An LEI of the wrong form, or whose ISO 7064 MOD 97-10 check digits fail (#831). |
| `CP-LEI-REQUIRED` | active | A counterparty of report category BANK without an LEI (WARNING): COREP C 34.06 reports an institution by its LEI (#903). |
| `CP-LIMIT` | active | An internal EAD limit that is not a number, or is negative (#831). |
| `CP-NAME` | active | A counterparty without a name (#831). |
| `CP-NO-NETTING-SET` | active | INFO: a counterparty that no netting set names in its Counterparty ID; the reverse of the reference netting-set-counterparty of the CSV contract (#864). |
| `LIMIT-ESCALATION` | active | WARNING: a counterparty's EAD is above the escalation level of its internal limit (LimitEscalation on Params); the line gives the utilisation and the regime (#837). |
| `LIMIT-BREACH` | active | WARNING: a counterparty's EAD is above the breach level of its internal limit, up to the escalation level (#837). |
| `LIMIT-EARLY-WARNING` | active | INFO: a counterparty's EAD has reached the early-warning level of its internal limit, up to the breach level (#837). |
| `LIMIT-ZERO` | active | INFO: a counterparty has an internal limit of zero and an EAD above zero; it is EARLY WARNING, with no utilisation (#837). |
| `CSV-ALLOWED` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-BLANK-RECORD` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-CONTEXT-CURRENCY` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-CONTEXT-EXPIRED` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-CONTEXT-FACTOR` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-CONTEXT-FX-NOTIONAL` | active | The notional currency of an FX trade, or the reporting currency when it is blank, is not a currency of its pair (#678). |
| `CSV-CONTEXT-MATURED` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-CONTEXT-PAIR` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-CONTEXT-PARAMS` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-CONTEXT-REGIME` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-CONTEXT-RESET` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-DELIMITER` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-DUPLICATE-KEY` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-ECON-ASSET-CLASS` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-ECON-MTM-LEG` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-ECON-MTM-VALUE` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-ECON-NETTING-SET` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-ECON-SETTLEMENT` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-EMPTY` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-ENCODING` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-FIELD-COUNT` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-FORMULA` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-HEADER-DUPLICATE` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-HEADER-MISSING` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-HEADER-UNKNOWN` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-LENGTH` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-NETTING-SET-UNKNOWN` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-RANGE` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-REQUIRED` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-RESERVED-KEY` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-ROW-RULE` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-SYNTAX` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-TOO-LARGE` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-TOO-MANY-RECORDS` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `CSV-TYPE` | active | Existing CSV contract diagnostic; meaning unchanged. |
| `ECON-ASSET-CLASS` | active | it has   legs in asset class |
| `ECON-ID` | active | Economic trade ID must be text or blank (found an error value on row |
| `ECON-MTM-COUNT` | active | exactly one leg must be the MtM leg (MtM leg = Y), found |
| `ECON-MTM-FLAG` | active | MtM leg must be Y or N (found an error value on row |
| `ECON-MTM-VALUE` | active | leg   is not the MtM leg, so its MtM |
| `ECON-NETTING-SET` | active | its legs are in different netting sets ( , |
| `ECON-RESET` | active | its legs have different next reset dates |
| `ECON-SETTLEMENT` | active | its legs have different settlement types ( |
| `ECON-WHOLE-MTM` | active | a trade without an Economic trade ID carries its own MtM, so |
| `FX-DUP` | active | Currency listed twice with different rates. |
| `FX-DUP-SAME` | active | Currency listed twice with the same rate - first row used. |
| `FX-RATE` | active | FX rate missing or not positive - currency ignored. |
| `FX-REPORTING-RATE` | active | Rate of the reporting currency must be 1 (found |
| `FX-TABLE` | active | FX table not found (workbook name ' '). |
| `IMPORT-SUMMARY` | active | Staging validation summary. |
| `LAYOUT-DATE-SYSTEM` | active | The workbook uses the 1904 date system, which is not supported. |
| `LAYOUT-HEADER` | active | A table header differs from the required column name. |
| `LAYOUT-HEADER-NAME` | active | The workbook name of an input table's header is missing or no longer refers to its first header cell. |
| `LAYOUT-PARAM-NAME` | active | A workbook name of the Params layout is missing or no longer refers to a cell. |
| `LAYOUT-PARAM-POSITION` | active | A workbook name of the Params layout refers to a cell on another sheet. |
| `LAYOUT-PARAM-ROW` | active | The Params code and value names are not on the same row. |
| `LAYOUT-SHEET` | active | A sheet the run needs is missing. |
| `NS-ALPHA` | active | Alpha override must be greater than zero (found |
| `NS-CCP-FLAG-REQUIRED` | active | (Y/N) is required for Client clearing role CCP. |
| `NS-CCP-UNMARGINED` | active | on an unmargined netting set: no MPOR |
| `NS-CLEARING-UNMARGINED` | active | Client clearing role   on an unmargined |
| `NS-CODE` | active | A coded netting-set field holds a value outside its list; the message names the field and the allowed codes. |
| `NS-COUNTERPARTY-UNKNOWN` | active | A netting set names a counterparty ID that is not on Counterparties (WARNING); its EAD is unaffected (#831). |
| `NS-DUP-ID` | active | Netting set ID listed twice - row ignored and EAD withheld. |
| `NS-EMPTY` | active | No netting sets defined. |
| `NS-FLAG` | active | must be Y or N (found  ). |
| `NS-ID-MISSING` | active | Row has netting-set data but no ID - row ignored. |
| `NS-ID-RESERVED` | active | Netting set ID   is reserved for a TOTAL row on Results - row ignored. |
| `NS-INPUT-INCOMPLETE` | active | The EAD of a netting set is withheld because of invalid netting-set fields. |
| `NS-IR-OFFSET` | active | IRBucketOffset is FALSE, but the |
| `NS-LARGE` | active | WARNING: a netting set with more than 5,000 trades; the large-netting-set flag may apply (20-day MPOR floor). |
| `NS-MARGIN-MULTIPLE` | active | Several margin agreements, or margined and unmargined |
| `NS-MARGIN-SHARED` | active | One margin agreement over several netting sets is not |
| `NS-MPOR` | active | MPOR override must be a whole number of business days |
| `NS-MPOR-FLOOR` | active | An MPOR override below the regulatory floor; the floor is applied. |
| `NS-MPOR-INFO` | active | INFO: the MPOR floor, the rule and the clearing role applied to a margined netting set. |
| `NS-MTA` | active | MTA must not be negative (found  ). |
| `NS-MULTILEVEL` | active | A multi-level client structure is not supported |
| `NS-NO-TRADES` | active | Netting set has no trades - no EAD. |
| `NS-NONE-VALID` | active | No valid netting sets. |
| `NS-NUMBER` | active | must be a number (found  ). |
| `NS-ONEWAY` | active | VM posted under a one-way margin agreement: unmargined |
| `NS-QCCP-ROLE` | active | QCCP applies only to Client clearing role CCP - |
| `NS-REGIME` | active | Regime override must be BCBS or CRR (found |
| `NS-REMARGIN` | active | Remargin frequency must be a whole number of business days |
| `NS-REMARGIN-FLOOR` | active | A remargining frequency below 1 business day; daily remargining is used. |
| `NS-RETAINS-ROLE` | active | CCP retains VM applies only to Client clearing role |
| `NS-RETAINS-UNMARGINED` | active | CCP retains VM is Y on an unmargined netting set: |
| `NS-STM-MARGINED` | active | Trade   is settled-to-market (STM) in a |
| `NS-TH` | active | Threshold TH must not be negative (found  ). |
| `NS-TRADE-INCOMPLETE` | active | The EAD of a netting set is withheld because some of its trades were rejected. |
| `NS-VM-POSTED` | active | VM posted on an unmargined CRR netting set: under CRR |
| `NS-VM-RECEIVED` | active | VM received on an unmargined netting set: a counterparty |
| `PRM-ALPHA` | active | Alpha must be greater than zero. |
| `PRM-ASOF` | active | Reporting date missing or not a date (enter a date, |
| `PRM-BOOLEAN` | active | Parameter must be TRUE or FALSE (found |
| `PRM-CALENDAR` | active | Calendar must be NONE, TABLE, TARGET, TARGET+TABLE, WEEKENDS or WEEKENDS+TABLE, or the TARGET calendar starts on 1 January 1999 and the reporting date is earlier. |
| `PRM-CURRENCY` | active | Reporting currency must be three letters A to Z, |
| `PRM-CURRENCY-MISSING` | active | Reporting currency missing. |
| `PRM-DAYCOUNT` | active | Day-count convention must be 366, 365, 364, 360, 252, 250 or ACTUAL, or the day-count numerator ACTUAL (found |
| `PRM-DEFAULT` | active | Parameter missing - default   used. |
| `PRM-DUP` | active | Parameter listed twice with different values (rows |
| `PRM-DUP-SAME` | active | Parameter listed twice with the same value (rows |
| `PRM-HOLIDAY` | active | Closing day on a row of the Params table is not a date from 1 March 1900. |
| `PRM-IR-CORRELATION` | active | The IR bucket correlations  , |
| `PRM-LIMITS` | active | The three limit levels (LimitEarlyWarning, LimitBreach, LimitEscalation) must be numbers above zero and increase; otherwise no limit status is written. |
| `PRM-WEEKEND` | active | Weekend mask must be a whole number from 1 to 126 (Monday 1 to Sunday 64; 96 = Saturday and Sunday) or day names such as SAT,SUN; a blank cell or 0 counts as 96. |
| `PRM-NAME` | active | A Params workbook name is missing or no longer refers to a cell (#REF!); every parameter is read through its name. |
| `PRM-NUMBER` | active | Parameter must be a number (found  ). |
| `PRM-RANGE` | active | A Params value is outside its allowed range; the message gives the range and the value found. |
| `PRM-READ` | active | Params cannot be read; the message gives the reason. |
| `PRM-REGIME` | active | Regime must be BCBS or CRR (found an error value). |
| `PRM-REGIME-DEFAULT` | active | Regime missing - CRR assumed. |
| `REF-SUMMARY` | active | INFO: one line per reference between the input sheets declared in the CSV contract that has an orphan or a row that no row refers to, with the number of each (#864). |
| `RUN-CLEAN` | active | No issues found. |
| `RUN-ERROR` | active | The run stopped on an unexpected error; the message gives its number and description. |
| `RUN-TOTAL` | active | INFO: the trade exposures to CCPs in a regime's total, with their EAD; risk weights are not applied. |
| `RUN-WHATIF` | active | WARNING: a regulatory parameter differs from the regulatory set, so the run is WHAT-IF; the message names it. |
| `SF-DUP` | active | Supervisory factor key listed twice with different values. |
| `SF-DUP-SAME` | active | Supervisory factor key listed twice with the same values - |
| `SF-EMPTY` | active | Supervisory factor table is empty. |
| `SF-NUMBER` | active | Supervisory factor, correlation and volatility must be numbers. |
| `SF-RANGE` | active | Supervisory factor and correlation must be from 0 to 1 and |
| `SF-TABLE` | active | The supervisory-factor table is not found through its workbook name. |
| `TABLE-GAP` | active | row below a blank row - not read; |
| `TABLE-KEY` | active | row has a value but no key - not read. |
| `TR-ASSET-CLASS` | active | asset class must be IR, FX, CR, EQ, CO or OT |
| `TR-BASIS-LABEL` | active | basis trade needs a hedging-set label |
| `TR-CDO-CLASS` | active | CDO tranches are credit (CR) trades |
| `TR-CDO-POINTS` | active | CDO tranche needs attachment and detachment points |
| `TR-CDO-RANGE` | active | attachment/detachment must satisfy 0 <= A < D <= 1 |
| `TR-COMMODITY-GROUP` | active | No commodity hedging set for the trade's factor key. |
| `TR-DATE` | active | A trade date field holds a value that is not a date. |
| `TR-DATE-ORDER` | active | end date must be after start date |
| `TR-DIRECTION` | active | direction must be Long or Short |
| `TR-DUP-ID` | active | duplicate Trade ID (first used on row  ) |
| `TR-EMPTY` | active | No trades found. |
| `TR-EXPIRED` | active | The option has expired on or before the reporting date, or no counted day is left before its expiry on the calendar. |
| `TR-EXPIRY-MATURITY` | active | option expiry is after the maturity date (M is the latest |
| `TR-EXPIRY-MISSING` | active | option expiry missing |
| `TR-FACTOR` | active | No supervisory-factor row exists for the asset class/sub-class. |
| `TR-FACTOR-REGIME` | active | The supervisory-factor row excludes the effective regime. |
| `TR-FX-NOTIONAL` | active | notional currency ' ' is not a currency of the pair |
| `TR-FX-PAIR` | active | FX risk factor must be a currency pair such as EUR/USD |
| `TR-FX-PAIR-RATE` | active | A currency in the FX pair has no usable FX rate. |
| `TR-FX-QUOTE` | active | FX option must be entered in market quote order as |
| `TR-ID-MISSING` | active | Row has trade data but no Trade ID - trade rejected. |
| `TR-INSTRUMENT` | active | instrument type must be Linear, Option or CDO |
| `TR-IR-CURRENCY` | active | interest-rate risk factor must be a 3-letter currency code such as EUR, |
| `TR-LABEL-CHAR` | active | hedging-set label must not contain '/' or '#' |
| `TR-LAMBDA-IGNORED` | active | lambda input ignored under CRR - RTS lambda applied |
| `TR-LAMBDA-NUMBER` | active | lambda must be a number (found  ) |
| `TR-MATURED` | active | The trade maturity is on or before the reporting date. |
| `TR-MATURITY-MISSING` | active | maturity / end date missing |
| `TR-MTM-CURRENCY` | active | The MtM currency has no FX rate. |
| `TR-MTM-MISSING` | active | MtM missing (enter 0 if the trade has no value) |
| `TR-MTM-NUMBER` | active | MtM must be a number (found  ) |
| `TR-NATURE` | active | nature must be Standard, Basis or Volatility |
| `TR-NETTING-SET` | active | A trade refers to a netting set that is not on NettingSets. |
| `TR-NOTIONAL-CURRENCY` | active | The notional currency has no FX rate. |
| `TR-NOTIONAL-MISSING` | active | notional missing |
| `TR-NOTIONAL-NEGATIVE` | active | notional must not be negative (use Direction for the sign) |
| `TR-NOTIONAL-NUMBER` | active | notional must be a number (found  ) |
| `TR-OPTION-INPUTS` | active | option needs underlying price and strike |
| `TR-OPTION-TYPE` | active | option type must be Call or Put |
| `TR-OTHER-REGIME` | active | Other risks (OT) is unavailable under the effective regime. |
| `TR-REFERENCE-CHAR` | active | risk factor / reference must not contain '/' or '#' |
| `TR-REFERENCE-CONFLICT` | active | Reference ' ' is   here but |
| `TR-REFERENCE-MISSING` | active | risk factor / reference missing |
| `TR-RESET-MATURITY` | active | next reset date is after the maturity date |
| `TR-RESET-MISSING` | active | a settled-to-market trade (STM) needs its next reset date |
| `TR-RESET-NONSTM` | active | a next reset date is given but the settlement type is not STM |
| `TR-RESET-PAST` | active | The STM next reset date is on or before the reporting date. |
| `TR-SETTLEMENT` | active | settlement type must be N, STM or blank (found |
| `TR-SHIFTED-PRICE` | active | price and strike must be > 0 after lambda shift (BCBS: enter lambda per CRE52.40 FAQ) |
| `TR-START-REQUIRED` | active | an interest-rate or credit option needs the start date S of its underlying |
| `TR-TEXT` | active | must be text or blank (found an error value) |
| `TR-VOL-LABEL` | active | volatility trade needs a hedging-set label |
| `TR-VOLATILITY` | active | No supervisory option volatility for the trade's factor key. |
