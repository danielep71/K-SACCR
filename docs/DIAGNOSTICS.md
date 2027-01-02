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
| `CSV-ALLOWED` | active | A code or a flag is not one of the allowed values of its column; the message lists them. |
| `CSV-BLANK-RECORD` | active | An empty line, or a record with every field blank. |
| `CSV-CONTEXT-CURRENCY` | active | The notional or the MtM currency of a trade has no rate in the FX table. |
| `CSV-CONTEXT-EXPIRED` | active | The expiry of an option that has not matured is on or before the reporting date. |
| `CSV-CONTEXT-FACTOR` | active | The supervisory-factor table has no row for the asset class and sub-class of a trade. |
| `CSV-CONTEXT-FX-NOTIONAL` | active | The notional currency of an FX trade, or the reporting currency when it is blank, is not a currency of its pair (#678). |
| `CSV-CONTEXT-MATURED` | active | The maturity date of a trade, or else its end date, or else its option expiry, is on or before the reporting date. |
| `CSV-CONTEXT-PAIR` | active | A currency of the pair of an FX trade has no rate in the FX table. |
| `CSV-CONTEXT-PARAMS` | active | Params, the supervisory-factor table or the FX table cannot be read as a run reads them, so the rules that depend on them are not checked; the message gives the reason. |
| `CSV-CONTEXT-REGIME` | active | The asset class of a trade (OT), or its supervisory-factor row, is not available under the regime of its netting set. |
| `CSV-CONTEXT-RESET` | active | The next reset date of an STM trade is on or before the reporting date. |
| `CSV-DELIMITER` | active | The header is a single field that contains a comma or a tab: the file uses another delimiter than ;. |
| `CSV-DUPLICATE-KEY` | active | The key of a record repeats that of an earlier record, compared case-insensitively. |
| `CSV-ECON-ASSET-CLASS` | active | An economic trade has several legs in one asset class that are not all options. |
| `CSV-ECON-MTM-LEG` | active | An economic trade does not have exactly one MtM leg, or MtM leg is N on a trade without an Economic trade ID. |
| `CSV-ECON-MTM-VALUE` | active | A leg that is not the MtM leg of its economic trade has an MtM other than 0. |
| `CSV-ECON-NETTING-SET` | active | The legs of an economic trade are in different netting sets. |
| `CSV-ECON-SETTLEMENT` | active | The legs of an economic trade have different settlement types or next reset dates. |
| `CSV-EMPTY` | active | The file has no header record. |
| `CSV-ENCODING` | active | The file is not valid UTF-8 or contains a NUL character. |
| `CSV-FIELD-COUNT` | active | A record has a different number of fields from the header. |
| `CSV-FORMULA` | active | A value other than a number starts with =, +, -, @, a tab or a carriage return, so it could become a formula. |
| `CSV-HEADER-DUPLICATE` | active | A column name appears more than once in the header. |
| `CSV-HEADER-MISSING` | active | A column of the contract is missing from the header. |
| `CSV-HEADER-UNKNOWN` | active | The header names a column that is not in the contract. |
| `CSV-LENGTH` | active | An identifier has more than 64 characters or a text more than 500. |
| `CSV-NETTING-SET-UNKNOWN` | active | The netting set of a leg is not among the netting sets it is checked against, the staged ones or those on NettingSets. |
| `CSV-RANGE` | active | A number or a date is outside the range the contract allows for its column or type. |
| `CSV-REQUIRED` | active | A required field is blank. |
| `CSV-RESERVED-KEY` | active | A netting-set ID is TOTAL, TOTAL CRR or TOTAL BCBS, reserved for the TOTAL rows on Results. |
| `CSV-ROW-RULE` | active | A record breaks a rule between its fields: a field that another field requires is blank, a field that must be blank is filled, or an end date or a detachment point is not after or above its start or attachment. |
| `CSV-SYNTAX` | active | The file is not valid CSV: a quote inside an unquoted field, text after a closing quote, a carriage return that does not end a line, or a quoted field left open at the end of the file; reading stops there. |
| `CSV-TOO-LARGE` | active | The file has more than 134,217,728 bytes (128 MiB). |
| `CSV-TOO-MANY-RECORDS` | active | The file or the staging sheet has more records than the contract allows for its kind; the message gives the limit. |
| `CSV-TYPE` | active | A value does not have the form its type requires, or has a leading or trailing space, a control character or, in an identifier, \| or #; the message says which. |
| `ECON-ASSET-CLASS` | active | An economic trade has several legs in one asset class that are not all options; only an option structure may be split into options (CRE52.42-43; CRR Art. 274(6), 277(3)). |
| `ECON-ID` | active | An Economic trade ID is an Excel error value; it must be text or blank. |
| `ECON-MTM-COUNT` | active | An economic trade does not have exactly one MtM leg (MtM leg = Y); the message gives the number found. |
| `ECON-MTM-FLAG` | active | MtM leg is neither Y nor N, or is an error value. |
| `ECON-MTM-VALUE` | active | A leg that is not the MtM leg of its economic trade has an MtM other than 0. |
| `ECON-NETTING-SET` | active | The legs of an economic trade are in different netting sets. |
| `ECON-RESET` | active | The legs of an economic trade have different next reset dates. |
| `ECON-SETTLEMENT` | active | The legs of an economic trade have different settlement types. |
| `ECON-WHOLE-MTM` | active | MtM leg is N on a trade without an Economic trade ID, which carries its own MtM; it must be Y or blank. |
| `FX-DUP` | active | Currency listed twice with different rates. |
| `FX-DUP-SAME` | active | Currency listed twice with the same rate - first row used. |
| `FX-RATE` | active | FX rate missing or not positive - currency ignored. |
| `FX-REPORTING-RATE` | active | The FX table gives the reporting currency a rate other than 1; rates are units of the currency per 1 unit of the reporting currency. The run stops. |
| `FX-TABLE` | active | The FX table is not found through its workbook name. |
| `IMPORT-SUMMARY` | active | Staging validation summary. |
| `LAYOUT-DATE-SYSTEM` | active | The workbook uses the 1904 date system, which is not supported. |
| `LAYOUT-HEADER` | active | A table header differs from the required column name. |
| `LAYOUT-HEADER-NAME` | active | The workbook name of an input table's header is missing or no longer refers to its first header cell. |
| `LAYOUT-PARAM-NAME` | active | A workbook name of the Params layout is missing or no longer refers to a cell. |
| `LAYOUT-PARAM-POSITION` | active | A workbook name of the Params layout refers to a cell on another sheet. |
| `LAYOUT-PARAM-ROW` | active | The Params code and value names are not on the same row. |
| `LAYOUT-SHEET` | active | A sheet the run needs is missing. |
| `NS-ALPHA` | active | The alpha override of a netting set is not greater than zero; blank uses the alpha of Params. |
| `NS-CCP-FLAG-REQUIRED` | active | QCCP or CCP retains VM is blank for the clearing role CCP, which requires both. |
| `NS-CCP-UNMARGINED` | active | INFO: the clearing role CCP is on an unmargined netting set: no MPOR floor applies, and the maturity factor of each trade uses its remaining maturity; the line also states the risk-weight rule, which is not applied. |
| `NS-CLEARING-UNMARGINED` | active | INFO: the clearing role CM or CLIENT is on an unmargined netting set: no MPOR floor applies, and the maturity factor of each trade uses its remaining maturity (CRE52.48; CRR Art. 279c(1)(a)). |
| `NS-CODE` | active | A coded netting-set field holds a value outside its list; the message names the field and the allowed codes. |
| `NS-COUNTERPARTY-UNKNOWN` | active | A netting set names a counterparty ID that is not on Counterparties (WARNING); its EAD is unaffected (#831). |
| `NS-DUP-ID` | active | Netting set ID listed twice - row ignored and EAD withheld. |
| `NS-EMPTY` | active | No netting sets defined. |
| `NS-FLAG` | active | A Y/N field of a netting set holds another value; the message names the field. |
| `NS-ID-MISSING` | active | Row has netting-set data but no ID - row ignored. |
| `NS-ID-RESERVED` | active | A netting-set ID is TOTAL, TOTAL CRR or TOTAL BCBS, reserved for the TOTAL rows on Results; the row is ignored. |
| `NS-INPUT-INCOMPLETE` | active | The EAD of a netting set is withheld because of invalid netting-set fields. |
| `NS-IR-OFFSET` | active | IRBucketOffset is FALSE for a CRR netting set with interest-rate trades: the CRR allows only the formula with offsets across maturity buckets (Art. 280a(3)). The netting set is INVALID and its EAD is withheld. |
| `NS-LARGE` | active | WARNING: a margined netting set not flagged large or illiquid has more than 5,000 trades; the flag may apply (20-day MPOR floor). |
| `NS-MARGIN-MULTIPLE` | active | A netting set is declared with several margin agreements, or with margined and unmargined trades; this is not supported (CRE52.74; CRR Art. 274(4)). |
| `NS-MARGIN-SHARED` | active | A margin agreement is declared over several netting sets; this is not supported (CRE52.75; CRR Art. 275(3), 278(2)). |
| `NS-MPOR` | active | The MPOR override of a netting set is not a whole number of business days greater than zero; blank means no override. |
| `NS-MPOR-FLOOR` | active | An MPOR override below the regulatory floor; the floor is applied. |
| `NS-MPOR-INFO` | active | INFO: the MPOR floor, the rule and the clearing role applied to a margined netting set whose clearing role is CM, CLIENT or CCP. |
| `NS-MTA` | active | The minimum transfer amount (MTA) of a netting set is negative. |
| `NS-MULTILEVEL` | active | The clearing role of a netting set declares a multi-level client structure, which is not supported (CRE54.14(3); CRR Art. 305(4)). |
| `NS-NO-TRADES` | active | Netting set has no trades - no EAD. |
| `NS-NONE-VALID` | active | No valid netting sets. |
| `NS-NUMBER` | active | A numeric field of a netting set holds text or an error value; the message names the field. |
| `NS-ONEWAY` | active | INFO: variation margin is posted on an unmargined BCBS netting set under a one-way margin agreement; it is included in C with a negative sign (CRE52.10). |
| `NS-QCCP-ROLE` | active | QCCP is filled for a clearing role other than CCP; it must be blank. |
| `NS-REGIME` | active | The regime override of a netting set is neither BCBS nor CRR, or is an error value; blank uses the regime of Params. |
| `NS-REMARGIN` | active | The remargining frequency of a netting set is not a whole number of business days from 0 to 10000. |
| `NS-REMARGIN-FLOOR` | active | A remargining frequency below 1 business day; daily remargining is used. |
| `NS-RETAINS-ROLE` | active | CCP retains VM is filled for a clearing role other than CCP; it must be blank. |
| `NS-RETAINS-UNMARGINED` | active | CCP retains VM is Y on an unmargined netting set; variation margin needs Margined = Y. |
| `NS-STM-MARGINED` | active | A settled-to-market (STM) trade is in a margined netting set: STM requires unmargined treatment, and mixed sets are not supported (CRE52.74; CRR Art. 274(4)). The netting set is INVALID and its EAD is withheld. |
| `NS-TH` | active | The threshold (TH) of a netting set is negative. |
| `NS-TRADE-INCOMPLETE` | active | The EAD of a netting set is withheld because some of its trades were rejected. |
| `NS-VM-POSTED` | active | Variation margin is posted on an unmargined CRR netting set: under CRR a one-way margin agreement is a margin agreement (Art. 272(7a)), so Margined must be Y. |
| `NS-VM-RECEIVED` | active | Variation margin is received on an unmargined netting set: a counterparty that posts variation margin makes the set margined, so Margined must be Y. |
| `PRM-ALPHA` | active | Alpha must be greater than zero. |
| `PRM-ASOF` | active | The reporting date on Params is missing or is not a date; enter a date, or text in the form yyyy-mm-dd. The run stops. |
| `PRM-BOOLEAN` | active | IRBucketOffset on Params is not TRUE or FALSE; the run stops. |
| `PRM-CALENDAR` | active | Calendar must be NONE, TABLE, TARGET, TARGET+TABLE, WEEKENDS or WEEKENDS+TABLE, or the TARGET calendar starts on 1 January 1999 and the reporting date is earlier. |
| `PRM-CURRENCY` | active | The reporting currency on Params is not three letters A to Z, such as EUR; the run stops. |
| `PRM-CURRENCY-MISSING` | active | Reporting currency missing. |
| `PRM-DAYCOUNT` | active | The day-count convention on Params is not 366, 365, 364, 360, 252, 250 or ACTUAL, or the day-count numerator is not ACTUAL; the run stops. |
| `PRM-DEFAULT` | active | WARNING: a numeric parameter or a limit level on Params is blank; its default, given in the message, is used. |
| `PRM-DUP` | active | A parameter code is listed twice on Params with different values; the message gives both rows and the run stops. |
| `PRM-DUP-SAME` | active | WARNING: a parameter code is listed twice on Params with the same value; the message gives both rows and the run continues. |
| `PRM-HOLIDAY` | active | Closing day on a row of the Params table is not a date from 1 March 1900. |
| `PRM-IR-CORRELATION` | active | The three interest-rate bucket correlations on Params do not form a valid correlation matrix, so the effective notional would be undefined (CRE52.57); the run stops. |
| `PRM-LIMITS` | active | The three limit levels (LimitEarlyWarning, LimitBreach, LimitEscalation) must be numbers above zero and increase; otherwise no limit status is written. |
| `PRM-WEEKEND` | active | Weekend mask must be a whole number from 1 to 126 (Monday 1 to Sunday 64; 96 = Saturday and Sunday) or day names such as SAT,SUN; a blank cell or 0 counts as 96. |
| `PRM-NAME` | active | A Params workbook name is missing or no longer refers to a cell (#REF!); every parameter is read through its name. |
| `PRM-NUMBER` | active | A numeric parameter on Params holds text or an error value; the run stops. |
| `PRM-RANGE` | active | A Params value is outside its allowed range; the message gives the range and the value found. |
| `PRM-READ` | active | Params cannot be read; the message gives the reason. |
| `PRM-REGIME` | active | The default regime on Params is neither BCBS nor CRR, or is an error value; the run stops. |
| `PRM-REGIME-DEFAULT` | active | Regime missing - CRR assumed. |
| `REF-SUMMARY` | active | INFO: one line per reference between the input sheets declared in the CSV contract that has an orphan or a row that no row refers to, with the number of each (#864). |
| `RUN-CLEAN` | active | No issues found. |
| `RUN-ERROR` | active | The run stopped on an unexpected error; the message gives its number and description. |
| `RUN-TOTAL` | active | INFO: the trade exposures to CCPs in a regime's total, with their EAD; risk weights are not applied. |
| `RUN-WHATIF` | active | WARNING: a regulatory parameter differs from the regulatory set, so the run is WHAT-IF; the message names it. |
| `SF-DUP` | active | Supervisory factor key listed twice with different values. |
| `SF-DUP-SAME` | active | WARNING: a supervisory-factor key is listed twice with the same values; the first row is used. |
| `SF-EMPTY` | active | Supervisory factor table is empty. |
| `SF-NUMBER` | active | Supervisory factor, correlation and volatility must be numbers. |
| `SF-RANGE` | active | A supervisory factor or a correlation is outside 0 to 1, or an option volatility is outside 0 to 5; the message gives the three values. |
| `SF-TABLE` | active | The supervisory-factor table is not found through its workbook name. |
| `TABLE-GAP` | active | A row of the supervisory-factor or the FX table stands below a blank row, where the table ends; it is not read, and the run stops until the blank row is removed. |
| `TABLE-KEY` | active | A row of the supervisory-factor or the FX table has a value but no key; the row is not read and the run stops. |
| `TR-ASSET-CLASS` | active | asset class must be IR, FX, CR, EQ, CO or OT |
| `TR-BASIS-LABEL` | active | basis trade needs a hedging-set label |
| `TR-CDO-CLASS` | active | CDO tranches are credit (CR) trades |
| `TR-CDO-POINTS` | active | CDO tranche needs attachment and detachment points |
| `TR-CDO-RANGE` | active | attachment/detachment must satisfy 0 <= A < D <= 1 |
| `TR-COMMODITY-GROUP` | active | No commodity hedging set for the trade's factor key. |
| `TR-DATE` | active | A trade date field holds a value that is not a date. |
| `TR-DATE-ORDER` | active | The end date of an interest-rate or credit trade is not after the later of its start date and the reporting date. |
| `TR-DIRECTION` | active | direction must be Long or Short |
| `TR-DUP-ID` | active | A Trade ID repeats an earlier row of Trades; the message gives that row and the later trade is rejected. |
| `TR-EMPTY` | active | No trades found. |
| `TR-EXPIRED` | active | The option has expired on or before the reporting date, or no counted day is left before its expiry on the calendar. |
| `TR-EXPIRY-MATURITY` | active | The option expiry of a trade is after its maturity date, the latest date the contract may still be active. |
| `TR-EXPIRY-MISSING` | active | option expiry missing |
| `TR-FACTOR` | active | No supervisory-factor row exists for the asset class/sub-class. |
| `TR-FACTOR-REGIME` | active | The supervisory-factor row excludes the effective regime. |
| `TR-FX-NOTIONAL` | active | The notional currency of an FX trade, or the reporting currency when it is blank, is not a currency of the pair. |
| `TR-FX-PAIR` | active | FX risk factor must be a currency pair such as EUR/USD |
| `TR-FX-PAIR-RATE` | active | A currency in the FX pair has no usable FX rate. |
| `TR-FX-QUOTE` | active | An FX option is not entered in market quote order, such as USD/JPY and not JPY/USD, with its price and strike in that order (CRE52.59 FAQ1). |
| `TR-ID-MISSING` | active | Row has trade data but no Trade ID - trade rejected. |
| `TR-INSTRUMENT` | active | instrument type must be Linear, Option or CDO |
| `TR-IR-CURRENCY` | active | The risk factor of an interest-rate trade is not a 3-letter currency code such as EUR, or EUR-INFL for inflation. |
| `TR-LABEL-CHAR` | active | The hedging-set label of a trade contains \| or #, which are not allowed. |
| `TR-LAMBDA-IGNORED` | active | lambda input ignored under CRR - RTS lambda applied |
| `TR-LAMBDA-NUMBER` | active | The lambda shift of an option is text or an error value, not a number. |
| `TR-MATURED` | active | The trade maturity is on or before the reporting date. |
| `TR-MATURITY-MISSING` | active | maturity / end date missing |
| `TR-MTM-CURRENCY` | active | The MtM currency has no FX rate. |
| `TR-MTM-MISSING` | active | MtM missing (enter 0 if the trade has no value) |
| `TR-MTM-NUMBER` | active | The MtM of a trade is text or an error value, not a number. |
| `TR-NATURE` | active | nature must be Standard, Basis or Volatility |
| `TR-NETTING-SET` | active | A trade refers to a netting set that is not on NettingSets. |
| `TR-NOTIONAL-CURRENCY` | active | The notional currency has no FX rate. |
| `TR-NOTIONAL-MISSING` | active | notional missing |
| `TR-NOTIONAL-NEGATIVE` | active | notional must not be negative (use Direction for the sign) |
| `TR-NOTIONAL-NUMBER` | active | The notional of a trade is text or an error value, not a number. |
| `TR-OPTION-INPUTS` | active | option needs underlying price and strike |
| `TR-OPTION-TYPE` | active | option type must be Call or Put |
| `TR-OTHER-REGIME` | active | Other risks (OT) is unavailable under the effective regime. |
| `TR-REFERENCE-CHAR` | active | The risk factor / reference of a trade contains \| or #, which are not allowed; / is allowed, as in EUR/USD. |
| `TR-REFERENCE-CONFLICT` | active | One reference has different supervisory-factor keys on two trades of a netting set; the netting set is INVALID and its EAD is withheld. |
| `TR-REFERENCE-MISSING` | active | risk factor / reference missing |
| `TR-RESET-MATURITY` | active | next reset date is after the maturity date |
| `TR-RESET-MISSING` | active | a settled-to-market trade (STM) needs its next reset date |
| `TR-RESET-NONSTM` | active | a next reset date is given but the settlement type is not STM |
| `TR-RESET-PAST` | active | The STM next reset date is on or before the reporting date. |
| `TR-SETTLEMENT` | active | The settlement type of a trade is not N, STM or blank. |
| `TR-SHIFTED-PRICE` | active | price and strike must be > 0 after lambda shift (BCBS: enter lambda per CRE52.40 FAQ) |
| `TR-START-REQUIRED` | active | an interest-rate or credit option needs the start date S of its underlying |
| `TR-TEXT` | active | An optional text field of a trade holds an Excel error value; the message names the field. |
| `TR-VOL-LABEL` | active | volatility trade needs a hedging-set label |
| `TR-VOLATILITY` | active | No supervisory option volatility for the trade's factor key. |
