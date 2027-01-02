# CSV input contract

This document specifies version 7 of the contract for the CSV files of the
workbook: the two files that carry the inputs of the `NettingSets` and `Trades`
sheets, the `Counterparties` file of the counterparty input, the two that
carry a bank's own figures for the `BankNettingSets` and `BankTrades` sheets,
the `RunHistory` file of the totals of recorded runs and the `ResultsHistory` file of
their netting-set detail. It
says what a file must contain, how each field is written and read, and how a
file is rejected. It covers NettingSets files of version 3, which still reads
versions 1 and 2, Trades files of version 1, Counterparties files of version 2,
which still reads version 1, and BankNettingSets, BankTrades, RunHistory
and ResultsHistory files of version 1. The contract came with the CSV import of v1.1.0 (#206); parsing,
staging, validation and commit are built on it in #207 to #211, NettingSets
version 2 adds the counterparty sector (#674) and version 3 the counterparty ID
(#831), the Counterparties file comes with the counterparty input (#831) and its
version 2 adds the investment-firm flag (#873), the two bank files are the
contract of the import of the reconciliation inputs (#718), and version 6 of the
contract adds the RunHistory file, the `datetime` type and keys of two columns
(#832), and version 7 the ResultsHistory file (#1011).

The machine-readable contract is [`contract.json`](contract.json). The field
tables below are generated from it, and
[`tools/csv_contract.py`](../../tools/csv_contract.py) implements it as the
reference against which the importer is tested. The
`check_csv_contract` gate keeps the contract, the engine's expected headers,
the template's validation lists, the blank templates, the header lines the
workbook exports, this document's tables and the
[test fixtures](../../tests/csv/) consistent.

## 📄 Files and templates

| File | Version | Sheet | Key | Blank template |
| --- | --- | --- | --- | --- |
| NettingSets | 3 | `NettingSets` | `netting_set_id` | [`K-SACCR_NettingSets_v3.csv`](templates/K-SACCR_NettingSets_v3.csv) |
| Trades | 1 | `Trades` | `trade_id` | [`K-SACCR_Trades_v1.csv`](templates/K-SACCR_Trades_v1.csv) |
| Counterparties | 2 | `Counterparties` | `counterparty_id` | [`K-SACCR_Counterparties_v2.csv`](templates/K-SACCR_Counterparties_v2.csv) |
| BankNettingSets | 1 | `BankNettingSets` | `netting_set_id` | [`K-SACCR_BankNettingSets_v1.csv`](templates/K-SACCR_BankNettingSets_v1.csv) |
| BankTrades | 1 | `BankTrades` | `trade_id` | [`K-SACCR_BankTrades_v1.csv`](templates/K-SACCR_BankTrades_v1.csv) |
| RunHistory | 1 | `RunHistory` | `reference_date` + `regime` | [`K-SACCR_RunHistory_v1.csv`](templates/K-SACCR_RunHistory_v1.csv) |
| ResultsHistory | 1 | `ResultsHistory` | `reference_date` + `regime` + `netting_set` | [`K-SACCR_ResultsHistory_v1.csv`](templates/K-SACCR_ResultsHistory_v1.csv) |

A template is the header record alone. The version 1 and 2 NettingSets templates,
[`K-SACCR_NettingSets_v1.csv`](templates/K-SACCR_NettingSets_v1.csv) and
[`K-SACCR_NettingSets_v2.csv`](templates/K-SACCR_NettingSets_v2.csv), and the
version 1 Counterparties template,
[`K-SACCR_Counterparties_v1.csv`](templates/K-SACCR_Counterparties_v1.csv), are kept
for the files written to them, which are still read. Each CSV column maps to exactly one
column of its sheet, named in the tables below; the CSV uses short
`snake_case` names because several sheet headers contain commas and
brackets.

The country codes a `country` field may hold are in
[`iso3166-1.csv`](iso3166-1.csv) (#863): the 249 officially assigned codes of
ISO 3166-1, with the alpha-2 code, the alpha-3 code and the English short name,
taken on 2026-11-30 from `pycountry` 26.2.16, which carries the ISO 3166-1 data
of Debian's `iso-codes`. The generated `CSV_COUNTRY_CODES` of `CORE_CsvSchema`
and the hidden `Lists` sheet of the workbook hold the same list, and the
`check_csv_contract` gate keeps the three equal; a change of ISO 3166-1 is a
change of that file, then of the two others.

In the workbook, **NettingSets template**, **Trades template**, **Counterparties
template**, **BankNettingSets template**, **BankTrades template**, **RunHistory template** and **ResultsHistory template** in the **Templates** menu of the K-SACCR Ribbon
tab write the same file, byte for byte, to a file the user chooses. The macros take the header line from constants in `CORE_Config`,
which the `check_csv_contract` gate compares with the contract.

One record of `Trades` is one **leg**, not necessarily one economic trade. An
economic trade with several risk drivers has one record per leg, all with the
same `economic_trade_id` and `netting_set_id`; exactly one leg has
`mtm_leg` `Y` and carries the whole MtM, and the others have `mtm_leg` `N` and
an MtM of `0`. The engine rejects every leg of an economic trade that breaks
this rule (see the
[user manual](../user-manual/v1.3.7/K-SACCR_v1.3.7_User_Manual.md#multi-leg-economic-trades-prevent-mtm-double-counting)).

## 🧾 File format

- **Encoding.** UTF-8, with or without a byte-order mark. A file that is not
  valid UTF-8, or contains a NUL character, is rejected.
- **Records.** Records are separated by CRLF or LF; the last record may end
  without one. A carriage return anywhere else, outside a quoted field, is an
  error.
- **Fields.** Fields are separated by semicolons (`;`), as in the evidence
  export. Where the comma is the decimal or thousands separator, as in Italy,
  Excel also uses `;` as its list separator, so the file opens in columns;
  and a value such as `1,5` or `1,000` stays one field and is rejected as a
  number, instead of shifting the fields after it. A field that contains a
  semicolon, a quote or a line break is enclosed in double quotes, and a
  quote inside it is written twice (`""`), as in RFC 4180 with `;` in place
  of the comma. A quote inside an unquoted field, text after a closing quote,
  or a quoted field left open at the end of the file is a syntax error. A
  file saved by Excel in such a locale still writes decimal commas and local
  dates, which the [value types](#-value-types) reject.
- **Lines and records.** A quoted field can span several physical lines.
  Every finding names the physical line on which its record starts and the
  record number, counted from 1 after the header; the header is record 0.
- **Spaces.** Spaces are part of a field. A value of type `id`, `code`,
  `flag`, `currency`, `lei`, `country`, `integer`, `number`, `date` or `datetime`
  with a leading or trailing space is rejected, never trimmed.

## 🏷️ Header and schema version

The first record is the header. It names every column of the file's
contract exactly once, in any order; names are case-sensitive. A repeated,
missing or unknown column is an error, and the file is not read further. A
header that is one field containing a comma or a tab is a file of another
CSV dialect, such as Excel's comma-separated save: it gets one
`CSV-DELIMITER` finding instead.
There are no optional columns: an optional field is a column whose value may
be blank.

The column set is the file's schema version, and a template carries its
version in its name. A later version that adds, removes or renames a column is
a new version with its own template; a file is never mapped to a version by
guessing what a column means.

| File | Version | Change |
| --- | --- | --- |
| NettingSets | 1 | The 17 columns from `netting_set_id` to `ccp_retains_variation_margin` (v1.1.0) |
| NettingSets | 2 | Adds `counterparty_sector`, last (#674) |
| NettingSets | 3 | Adds `counterparty_id`, last: the link to the Counterparties sheet (#831) |
| Counterparties | 1 | The 9 columns from `counterparty_id` to `comment` (#831) |
| Counterparties | 2 | Adds `investment_firm`, after `intragroup`: the detailed OFC sector of COREP C 34.06 (#873) |
| Trades | 1 | The 28 columns (v1.1.0) |
| RunHistory | 1 | The 9 columns from `reference_date` to `recorded_at` (#832) |
| ResultsHistory | 1 | The 17 columns from `reference_date` to `input_fingerprint` (#1011) |

A file is read as an earlier version only when its header is exactly that
version's column set, each column once, in any order. Version 1 and 2
NettingSets files are still read in this way: the columns they lack,
`counterparty_sector` and `counterparty_id` for version 1 and `counterparty_id`
for version 2, are blank in each of their records, as if the columns were
present and empty. Any other header is judged against the current version, so
a version 1 header with a column missing or added reports the later columns as
missing too. The contract
lists each earlier version that is still read, with its columns and template
(`earlier_versions` in `contract.json`); `CORE_CsvReader` and
`tools/csv_contract.py` accept the same sets. A version 1 Counterparties file is
read in the same way, with `investment_firm` blank in each record.

## 🔤 Value types

| Type | Written as | Rules |
| --- | --- | --- |
| `id` | Text | At most 64 characters; no `\|` or `#`; no control character (Unicode category Cc, which includes DEL and the C1 controls). Read as text, so leading zeros are kept (`00123`). Keys are compared case-insensitively, as the engine compares them: in upper case, one character at a time |
| `text` | Text | At most 500 characters; line breaks allowed, other control characters (category Cc) not |
| `code` | One of the listed values | Exact spelling and case, as in the sheet's validation list (`Linear`, `IR`, `CLIENT`); `linear` is rejected |
| `flag` | `Y` or `N` | Exact; `y`, `Yes`, `TRUE` or `1` are rejected |
| `currency` | Three capital letters | `EUR`, not `eur` or `€` |
| `lei` | Twenty capital letters or digits | A Legal Entity Identifier (ISO 17442): 18 capital letters or digits, then 2 check digits that pass ISO 7064 MOD 97-10, as each letter is read as its number from 10 (`A`) to 35 (`Z`) (#831); `5493001KJTIIGC8Y1R12`, not a lower-case or shortened code |
| `country` | Two capital letters | An assigned ISO 3166-1 alpha-2 code (#831, #863): `IT`, not `it`, `ITA` or the unassigned `ZZ`. The codes are those of [`iso3166-1.csv`](iso3166-1.csv), which the hidden `Lists` sheet of the workbook holds for the Country drop-down |
| `integer` | `-?digits` | No sign `+`, no leading zero, no decimal point |
| `number` | `-?digits[.digits][e±digits]` | Decimal point `.`, no thousands separator, no sign `+`, no leading zero (`0.5` is a number, `007.5` is not); at most 15 significant digits, so a value is never rounded when it is read; a non-zero magnitude from 2.2250738585072014e-308 to 9.99999999999999e307, as a worksheet cell holds; `NaN` and `inf` are not numbers |
| `date` | `yyyy-mm-dd` | A calendar date from 1950-01-01 to 2200-12-31, as the sheet's validation allows; `31/03/2027` and serial numbers are rejected |
| `datetime` | `yyyy-mm-dd hh:mm:ss` | A `date` as above, one space, then a time of day from `00:00:00` to `23:59:59`, local time with no zone (#832); `2027-01-04T17:40:12` and `2027-01-04 17:40` are rejected |

Text that starts with `=`, `+`, `-`, `@`, a tab or a carriage return is
rejected (`CSV-FORMULA`), so a field can never become a formula when it is
written to a sheet. The rule covers every type except `number` and
`integer` (`id`, `text`, `code`, `flag`, `currency`, `lei`, `country`, `date` and `datetime`), so a date
written as `-2027-03-31` is a `CSV-FORMULA` finding, not a `CSV-TYPE` one; a
negative `number` or `integer` is a value, not a formula.

## ⬜ Blank fields, blank records and empty files

- A **blank field** is an empty one. A required field must not be blank; an
  optional blank field takes the meaning the tables give, which is the
  sheet's.
- A **blank record**, whose fields are all empty, and an **empty line** are
  errors; a file is not padded with them.
- A **header-only file** is valid and holds no record. Committing it never
  clears the live inputs: a staging sheet without rows leaves its input sheet
  as it is (#211).
- A file is accepted or rejected **as a whole**: one finding rejects every
  record, and no record is ever dropped or truncated.

## 📏 Limits

| File | Records per file |
| --- | --- |
| NettingSets | 10,000 |
| Trades | 100,000 |
| Counterparties | 10,000 |
| BankNettingSets | 10,000 |
| BankTrades | 50,000 |
| RunHistory | 10,000 |
| ResultsHistory | 50,000 |

A file of more than 128 MiB (134,217,728 bytes, a byte-order mark included)
is rejected from its size alone, before any of it is read
(`CSV-TOO-LARGE`). 100,000 Trades records of the size of the fixtures' are
about 10 MB.

A file with more records is rejected whole (`CSV-TOO-MANY-RECORDS`). These
limits are the import's, and differ from two other numbers. The sheets'
validation lists cover `NettingSets` rows 5 to 10,004 and `Trades` rows 5 to
100,004, which bounds only typing on the sheet. The engine reads every row
down to the last one used, and was measured with 500,000 legs
([portfolio size](../../INSTALLATION.md#portfolio-size)).

The staging sheets and the input sheets hold a file up to these limits
without a change to the template. A load formats and writes as many staging
rows as the file has records, from the first row below the staging header,
and a commit writes as many input rows. The value columns of both are
unlocked down to the last row of the sheet
([workbook protection](../workbook/WORKBOOK_PROTECTION.md)). Committed rows
below the validation lists are read and calculated like the others, without
dropdowns. At 100,000 legs, loading the Trades file took 55.0 s, validating
the staging sheets 45.0 s and committing them 52.1 s
([record](../excel-runs/2026-12-24-benchmark-46a301a.md));
`TEST_Benchmark.RunCsvBenchmark` times the reader only.

The two bank files hold figures a user compares with the workbook's, not inputs
of a run, and carry no scale and no tolerance: both stay on the sheet (the amount
scale in `D4`, the absolute tolerance in `D5` and the relative tolerance in `D6`).
An amount in a bank file is written in the scale of the sheet. A blank figure is
not compared. Their limits are 10,000 netting sets (`BankNettingSets`) and 50,000
legs (`BankTrades`): a file with more records is rejected whole
(`CSV-TOO-MANY-RECORDS`), never truncated. The template formats and validates the
first 200 rows of `BankNettingSets` and the first 500 of `BankTrades` (rows 9 to
208 and 9 to 508: dropdowns, the warning on a repeated ID, the number formats);
a load writes every record, and the rows below those have the number formats of
the first row and no dropdown or warning, as the committed rows of the input
sheets do. A reconciliation writes one row per figure, 11 for each trade leg, to a
sheet that holds 1,048,576 rows: when the rows it needs do not fit, it is not made
and the run message says how many it needs.
A bank file has no rule against the other files: an ID that is not on
`NettingSets` or on `Trades` is a row the reconciliation reports as
`MISSING IN CALCULATOR`, not a finding of the file.

## 📋 NettingSets columns

<!-- BEGIN GENERATED: NettingSets -->
| CSV column | Sheet header | Type | Required | Blank means | Description | Example |
| --- | --- | --- | --- | --- | --- | --- |
| `netting_set_id` | NettingSetID | id (<= 64 characters) | yes |  | Unique netting-set ID, compared case-insensitively; referenced by every trade. | `NS-001` |
| `counterparty` | Counterparty | text (<= 500 characters) | no |  | Descriptive counterparty name or identifier. | `CPTY-A` |
| `margined` | Margined | flag: `Y`, `N` | no | N | Y for a supported margin agreement. | `Y` |
| `clearing_role` | Client clearing role | code: `N`, `CM`, `CLIENT`, `CCP`, `MULTI` | no | N | Bank's clearing role; MULTI is accepted by the file and makes the netting set INVALID in the engine. | `CM` |
| `remargin_period_business_days` | Remargin freq. (BD) | integer (>= 0, <= 10000) | no | 1 | Remargining every N business days; 0 is read as daily with a warning. | `1` |
| `large_or_illiquid` | Large or illiquid | flag: `Y`, `N` | no | N | Y applies the 20-business-day MPOR floor. | `N` |
| `margin_disputes` | Margin disputes | flag: `Y`, `N` | no | N | Y doubles the MPOR. | `N` |
| `mpor_override_business_days` | MPOR override (BD) | integer (>= 1) | no | no override | MPOR in business days, applied only when not below the computed MPOR. | `20` |
| `variation_margin_net_amount` | Net VM | number | no | 0 | Net variation margin: held positive, posted negative. | `-150000` |
| `independent_collateral_net_amount` | NICA | number | no | 0 | Net independent collateral amount. | `250000` |
| `threshold_amount` | Threshold (TH) | number (>= 0) | no | 0 | Margin threshold, unscaled. | `0` |
| `minimum_transfer_amount` | MTA | number (>= 0) | no | 0 | Minimum transfer amount, unscaled. | `100000` |
| `alpha_factor` | Alpha override | number (> 0) | no | the Params alpha | Alpha for this netting set; a value other than 1.4 classifies the run WHAT-IF. | `1.4` |
| `regime_override` | Regime override | code: `CRR`, `BCBS` | no | the Params regime | Regime of this netting set and all its trades. | `CRR` |
| `margin_agreements` | Margin agreements | code: `MIXED`, `SHARED` | no | a single agreement or none | MIXED or SHARED declares an unsupported structure, which the engine rejects. |  |
| `qccp` | QCCP | flag: `Y`, `N` | no |  | Role CCP only, and then required: Y if the CCP is qualifying. |  |
| `ccp_retains_variation_margin` | CCP retains VM | flag: `Y`, `N` | no |  | Role CCP only, and then required: Y if the CCP retains VM and the collateral is not protected. |  |
| `counterparty_sector` | Counterparty sector | code: `CB`, `GG`, `CI`, `OFC`, `NFC`, `HH` | no | Not classified | FINREP counterparty sector: central banks, general governments, credit institutions, other financial corporations, non-financial corporations, households. Not used by any SA-CCR rule; a CCP is recognised from its clearing role. | `CI` |
| `counterparty_id` | Counterparty ID | id (<= 64 characters) | no | not linked | ID of the counterparty on the Counterparties sheet, compared case-insensitively (#831). Not used by any SA-CCR rule. | `CP-001` |
<!-- END GENERATED: NettingSets -->

Reserved keys: `TOTAL`, `TOTAL CRR` and `TOTAL BCBS`, in any case, label the
total rows on `Results` and are rejected as netting-set IDs.

## 📋 Trades columns

<!-- BEGIN GENERATED: Trades -->
| CSV column | Sheet header | Type | Required | Blank means | Description | Example |
| --- | --- | --- | --- | --- | --- | --- |
| `trade_id` | TradeID | id (<= 64 characters) | yes |  | Unique leg ID, compared case-insensitively. | `TRD-101-IR` |
| `netting_set_id` | NettingSetID | id (<= 64 characters) | yes |  | ID of the leg's netting set in NettingSets. | `NS-001` |
| `asset_class` | Asset class | code: `IR`, `FX`, `CR`, `EQ`, `CO`, `OT` | yes |  | Asset class; OT is CRR only. | `IR` |
| `sub_class` | Sub-class | id (<= 64 characters) | no |  | Regulatory sub-class, such as AAA or CQS3 for credit, SINGLE or INDEX for equity; required by the engine where the asset class needs one. |  |
| `risk_factor` | Risk factor / reference | id (<= 64 characters) | yes |  | Currency, currency pair, reference entity or other hedging key. | `EUR` |
| `instrument` | Instrument | code: `Linear`, `Option`, `CDO` | no | Linear | Instrument type. | `Linear` |
| `direction` | Direction | code: `Long`, `Short` | yes |  | Long or Short. | `Long` |
| `option_type` | Option type | code: `Call`, `Put` | no |  | Call or Put; required by the engine for an option. |  |
| `nature` | Nature | code: `Standard`, `Basis`, `Volatility` | no | Standard | Hedging-set nature. | `Standard` |
| `hedging_set_label` | Hedging-set label | id (<= 64 characters) | no |  | Label of a basis or volatility hedging set; required by the engine for those. |  |
| `notional_amount` | Notional | number (>= 0) | yes |  | Unscaled notional of this leg. | `10000000` |
| `notional_currency` | Notional CCY | currency | no | the reporting currency | Currency of the notional. | `EUR` |
| `market_value_amount` | MtM | number | yes |  | Mark-to-market of the leg; in an economic trade, only its MtM leg carries a value. | `250000` |
| `market_value_currency` | MtM CCY | currency | no | the notional currency | Currency of the MtM. |  |
| `start_date` | Start date (S) | date | no |  | Start date S. | `2026-10-01` |
| `end_date` | End date (E) | date | no |  | End date E; after the start date when both are given. | `2031-10-01` |
| `maturity_date` | Maturity date (M) | date | no |  | Contractual maturity M. | `2031-10-01` |
| `option_expiry_date` | Option expiry (T) | date | no |  | Option expiry T; required by the engine for an option. |  |
| `underlying_price` | Underlying price (P) | number | no |  | Option underlying price or rate P. |  |
| `strike_price` | Strike (K) | number | no |  | Option strike K. |  |
| `lambda_price` | Lambda shift | number (>= 0) | no |  | Lambda shift added to P and K. |  |
| `attachment_rate` | Attachment (A) | number (>= 0, <= 0.9999) | no |  | CDO tranche attachment point, a fraction. |  |
| `detachment_rate` | Detachment (D) | number (> 0, <= 1) | no |  | CDO tranche detachment point, a fraction above the attachment point. |  |
| `economic_trade_id` | Economic trade ID | id (<= 64 characters) | no | the row is a whole trade | Groups the legs of one economic trade. | `TRD-101` |
| `mtm_leg` | MtM leg | flag: `Y`, `N` | no |  | Y on the one leg of an economic trade that carries its whole MtM. | `Y` |
| `settlement_type` | Settlement type | code: `N`, `STM` | no | N | STM for a settled-to-market trade. |  |
| `next_reset_date` | Next reset date | date | no |  | STM only, and then required: the first settlement date after the reporting date. |  |
| `comment` | Comment | text (<= 500 characters) | no |  | Free-text note; not read by the engine. |  |
<!-- END GENERATED: Trades -->

## 📋 Counterparties columns

<!-- BEGIN GENERATED: Counterparties -->
| CSV column | Sheet header | Type | Required | Blank means | Description | Example |
| --- | --- | --- | --- | --- | --- | --- |
| `counterparty_id` | CounterpartyID | id (<= 64 characters) | yes |  | Unique counterparty ID, compared case-insensitively; NettingSets refers to it in its Counterparty ID column. | `CP-001` |
| `counterparty_name` | Counterparty name | text (<= 500 characters) | yes |  | Name of the counterparty. | `Synthetic Bank, London` |
| `report_category` | Report category | code: `BANK`, `NBFI`, `CORPORATE`, `CCP`, `CLEARING_BROKER` | no | not classified | Category of the counterparty in the report views: bank, non-bank financial institution, corporate, central counterparty or clearing broker. Never inferred from the name or the FINREP sector. | `BANK` |
| `intragroup` | Intragroup | flag: `Y`, `N` | no | not provided | Y for a counterparty of the reporting bank's own group. | `N` |
| `investment_firm` | Investment firm | flag: `Y`, `N` | no | not provided | Y for an investment firm, N for another financial corporation; read only for a counterparty whose netting sets give the sector OFC, to report the detailed sector of COREP C 34.06. | `N` |
| `internal_ead_limit` | Internal EAD limit | number (>= 0) | no | no limit | Internal limit on the counterparty's EAD, in the reporting currency; 0 is a limit of zero, not a missing limit. | `25000000` |
| `lei` | LEI | LEI: 20 characters, ISO 17442 check digits | no | not provided | Legal Entity Identifier (ISO 17442): 20 upper-case letters and digits whose check digits pass ISO 7064 MOD 97-10. | `5493001KJTIIGC8Y1R12` |
| `national_code` | National code | text (<= 500 characters) | no | not provided | National identification code of the counterparty, used when it has no LEI: COREP C 34.06 reports the type of code, LEI or national code. | `GB01234567` |
| `country` | Country | country: ISO 3166-1 alpha-2, assigned | no | not provided | Country of residence of the counterparty, as an assigned ISO 3166-1 alpha-2 code in upper case, one of docs/csv/iso3166-1.csv (the Lists sheet). | `GB` |
| `comment` | Comment | text (<= 500 characters) | no |  | Free text, not read by the workbook. | `Limit withdrawn` |
<!-- END GENERATED: Counterparties -->

The Counterparties file holds the counterparty input of #831: one record per
counterparty, which a netting set names in its `counterparty_id`. No SA-CCR
rule reads it. A blank `report_category` is a counterparty not classified, and
the category is never inferred from the name or from the FINREP sector of
NettingSets; a blank `intragroup` is not provided; `investment_firm` is Y for an
investment firm and N for another financial corporation, and COREP C 34.06
reads it only for a counterparty whose netting sets give the sector OFC, to
report the detailed sector (#873), blank being not provided; a blank `internal_ead_limit`
is no limit, and `0` is a limit of zero. `national_code` is the national
identification code of a counterparty without an LEI, which COREP C 34.06
reports as the type of code, LEI or national code.

## 📋 BankNettingSets columns

<!-- BEGIN GENERATED: BankNettingSets -->
| CSV column | Sheet header | Type | Required | Blank means | Description | Example |
| --- | --- | --- | --- | --- | --- | --- |
| `netting_set_id` | NettingSetID | id (<= 64 characters) | yes |  | Netting-set ID of the bank's figures, matched to the ID on NettingSets case-insensitively. | `NS-001` |
| `regime` | Regime (BCBS / CRR) | code: `BCBS`, `CRR` | yes |  | Regime of the bank's figures; figures are never compared across regimes. | `BCBS` |
| `ead` | EAD | number | no | not compared | Bank EAD, in the amount scale of the sheet. | `350913.6` |
| `rc` | RC | number | no | not compared | Bank replacement cost, in the amount scale of the sheet. | `120000` |
| `pfe` | PFE | number | no | not compared | Bank potential future exposure, in the amount scale of the sheet. | `230913.6` |
| `addon_aggregate` | AddOn aggregate | number | no | not compared | Bank aggregate add-on, in the amount scale of the sheet. | `225000` |
| `addon_ir` | AddOn IR | number | no | not compared | Bank interest-rate add-on, in the amount scale of the sheet. | `200000` |
| `addon_fx` | AddOn FX | number | no | not compared | Bank FX add-on, in the amount scale of the sheet. | `25000` |
| `addon_cr` | AddOn CR | number | no | not compared | Bank credit add-on, in the amount scale of the sheet. | `0` |
| `addon_eq` | AddOn EQ | number | no | not compared | Bank equity add-on, in the amount scale of the sheet. | `0` |
| `addon_co` | AddOn CO | number | no | not compared | Bank commodity add-on, in the amount scale of the sheet. | `0` |
| `addon_ot` | AddOn OT | number | no | not compared | Bank other add-on, in the amount scale of the sheet. | `0` |
| `multiplier` | Multiplier | number (>= 0) | no | not compared | Bank multiplier, a ratio that is never scaled. | `1` |
| `comment` | Comment | text (<= 500 characters) | no |  | Free text, not read by the reconciliation. | `Month-end figures` |
<!-- END GENERATED: BankNettingSets -->

## 📋 BankTrades columns

<!-- BEGIN GENERATED: BankTrades -->
| CSV column | Sheet header | Type | Required | Blank means | Description | Example |
| --- | --- | --- | --- | --- | --- | --- |
| `trade_id` | TradeID | id (<= 64 characters) | yes |  | Leg ID of the bank's figures, matched to the TradeID on Trades case-insensitively. | `TRD-101-IR` |
| `notional` | Notional (rep ccy) | number | no | not compared | Bank notional in the reporting currency, in the amount scale of the sheet. | `5000000` |
| `mtm` | MtM (rep ccy) | number | no | not compared | Bank mark-to-market in the reporting currency, in the amount scale of the sheet. | `-1200000` |
| `maturity` | M (years) | number | no | not compared | Bank maturity in years, never scaled. | `3` |
| `supervisory_duration` | Supervisory duration | number | no | not compared | Bank supervisory duration, never scaled. | `2.8` |
| `adjusted_notional` | Adjusted notional d | number | no | not compared | Bank adjusted notional, in the amount scale of the sheet. | `14000000` |
| `supervisory_delta` | Supervisory delta | number | no | not compared | Bank supervisory delta, never scaled. | `-1` |
| `mf_unmargined` | MF unmargined | number | no | not compared | Bank maturity factor of an unmargined netting set, never scaled. | `1` |
| `mf_margined` | MF margined | number | no | not compared | Bank maturity factor of a margined netting set, never scaled. | `0.3` |
| `effective_notional_unmargined` | Effective notional unmargined | number | no | not compared | Bank effective notional of an unmargined netting set, in the amount scale of the sheet. | `14000000` |
| `effective_notional_margined` | Effective notional margined | number | no | not compared | Bank effective notional of a margined netting set, in the amount scale of the sheet. | `4200000` |
| `standalone_addon` | Stand-alone add-on | number | no | not compared | Bank stand-alone add-on, in the amount scale of the sheet. | `70000` |
| `comment` | Comment | text (<= 500 characters) | no |  | Free text, not read by the reconciliation. | `Month-end figures` |
<!-- END GENERATED: BankTrades -->

## 📋 RunHistory columns

`reference_date` and `regime` together are the key: no two records have the
same reference date and regime, compared as the other keys are (#832). The
sheet adds two columns the file does not carry; see
[the RunHistory file](#-the-runhistory-file).

<!-- BEGIN GENERATED: RunHistory -->
| CSV column | Sheet header | Type | Required | Blank means | Description | Example |
| --- | --- | --- | --- | --- | --- | --- |
| `reference_date` | Reference date | date | yes |  | Reporting date (Params AsOfDate) of the recorded run; with the regime, the key of the record. | `2026-12-31` |
| `regime` | Regime | code: `BCBS`, `CRR` | yes |  | Regime of the run's TOTAL row; a run with both regimes gives two records. | `CRR` |
| `ead` | EAD | number (>= 0) | yes |  | EAD of the regime's TOTAL row on Results, in the reporting currency. | `1310000` |
| `rc` | RC | number (>= 0) | yes |  | Replacement cost of the regime's TOTAL row on Results, in the reporting currency. | `420000` |
| `pfe` | PFE | number (>= 0) | yes |  | PFE of the regime's TOTAL row on Results, in the reporting currency. | `515714.29` |
| `netting_sets` | Netting sets | integer (>= 0) | yes |  | VALID netting sets of the regime, the ones its TOTAL row sums. | `13` |
| `trade_legs` | Trade legs | integer (>= 0) | yes |  | Trade legs calculated (status OK on TradeCalc) in those netting sets. | `361` |
| `input_fingerprint` | Input fingerprint | id (<= 64 characters) | yes |  | Fingerprint of the inputs of the recorded run, as the results status compares it. | `7F00E19A` |
| `recorded_at` | Recorded at | datetime: `yyyy-mm-dd hh:mm:ss` | yes |  | Local date and time at which the run was recorded. | `2027-01-04 17:40:12` |
<!-- END GENERATED: RunHistory -->

## 📋 ResultsHistory columns

`reference_date`, `regime` and `netting_set` together are the key: no two records
have the same reference date, regime and netting set, compared as the other keys
are (#1011). The sheet adds two columns the file does not carry; see
[the ResultsHistory file](#-the-resultshistory-file).

<!-- BEGIN GENERATED: ResultsHistory -->
| CSV column | Sheet header | Type | Required | Blank means | Description | Example |
| --- | --- | --- | --- | --- | --- | --- |
| `reference_date` | Reference date | date | yes |  | Reporting date (Params AsOfDate) of the recorded run; with the regime and the netting set, the key of the record. | `2026-12-31` |
| `regime` | Regime | code: `BCBS`, `CRR` | yes |  | Regime of the netting set's row on Results. | `CRR` |
| `netting_set` | NettingSetID | id (<= 64 characters) | yes |  | ID of the VALID netting set, as Results shows it. | `NS-001` |
| `counterparty` | Counterparty | text (<= 500 characters) | no | not provided | Counterparty of the netting set as Results shows it, at the time of the record. | `Synthetic Bank, London` |
| `report_category` | Report category | code: `BANK`, `NBFI`, `CORPORATE`, `CCP`, `CLEARING_BROKER` | no | not classified | Category of the netting set's counterparty on the Counterparties sheet at the time of the record; blank when the netting set has no counterparty ID or the counterparty has no category. | `BANK` |
| `intragroup` | Intragroup | flag: `Y`, `N` | no | not provided | Intragroup flag of that counterparty at the time of the record. | `N` |
| `margined` | Margined | flag: `Y`, `N` | yes |  | Y for a margined netting set, N for an unmargined one, as Results shows it. | `Y` |
| `rc` | RC | number (>= 0) | yes |  | Replacement cost of the netting set, in the reporting currency. | `120000` |
| `pfe` | PFE | number (>= 0) | yes |  | Potential future exposure of the netting set, in the reporting currency. | `95000.5` |
| `ead` | EAD | number (>= 0) | yes |  | EAD reported of the netting set (after the cap), in the reporting currency. | `258000.6` |
| `addon_ir` | Add-on IR | number (>= 0) | yes |  | Interest-rate add-on of the netting set, in the reporting currency. | `60000` |
| `addon_fx` | Add-on FX | number (>= 0) | yes |  | Foreign-exchange add-on of the netting set, in the reporting currency. | `15000` |
| `addon_cr` | Add-on CR | number (>= 0) | yes |  | Credit add-on of the netting set, in the reporting currency. | `0` |
| `addon_eq` | Add-on EQ | number (>= 0) | yes |  | Equity add-on of the netting set, in the reporting currency. | `0` |
| `addon_co` | Add-on CO | number (>= 0) | yes |  | Commodity add-on of the netting set, in the reporting currency. | `0` |
| `addon_ot` | Add-on OT | number (>= 0) | yes |  | Other-risks add-on of the netting set, in the reporting currency; CRR only, zero under BCBS. | `0` |
| `input_fingerprint` | Input fingerprint | id (<= 64 characters) | yes |  | Fingerprint of the inputs of the recorded run, as RunHistory carries it. | `7F00E19A` |
<!-- END GENERATED: ResultsHistory -->

## 🔗 Rules between fields of a record

| File | Rule | Requirement |
| --- | --- | --- |
| NettingSets | `ccp-flags` | With `clearing_role` `CCP`, `qccp` and `ccp_retains_variation_margin` are required; with any other role both are blank |
| Trades | `stm-reset` | With `settlement_type` `STM`, `next_reset_date` is required; otherwise it is blank |
| Trades | `end-after-start` | When both are given, `end_date` is after `start_date` |
| Trades | `detachment-above-attachment` | When both are given, `detachment_rate` is above `attachment_rate` |

A rule is not judged when one of its fields, the field its condition reads included, already has a finding of its own.

## 🧩 Rules between records

`portfolio_rules` in the contract are the rules that need more than one
record: they judge the `Trades` records of a portfolio against each other and
against the netting sets they may refer to (#209). They are the engine's own
rules, as `CORE_Engine` applies them to the Trades sheet, so that staged and
manual inputs are judged alike. The workbook's reader applies them with
`CheckPortfolio`, the reference with `check_portfolio`.

| Rule | Code | Requirement |
| --- | --- | --- |
| `netting-set-known` | `CSV-NETTING-SET-UNKNOWN` | Each leg's `netting_set_id` is one of the netting sets, compared case-insensitively |
| `mtm-leg` | `CSV-ECON-MTM-LEG` | An economic trade (legs sharing an `economic_trade_id`) has exactly one leg with `mtm_leg` `Y`, reported on every leg; a whole trade, with no `economic_trade_id`, has `Y` or blank |
| `mtm-value` | `CSV-ECON-MTM-VALUE` | In an economic trade, every leg but the MtM leg has a `market_value_amount` of 0 |
| `same-netting-set` | `CSV-ECON-NETTING-SET` | The legs of an economic trade are in its first leg's netting set |
| `same-settlement` | `CSV-ECON-SETTLEMENT` | The legs of an economic trade have its first leg's `settlement_type` (blank read as `N`) and, when that agrees, its `next_reset_date` |
| `asset-class` | `CSV-ECON-ASSET-CLASS` | Two legs of an economic trade in one `asset_class` are both options, reported on each of them |

A row with a blank `trade_id` is left out, as the engine leaves it out. A
finding's record is the row's position among the records judged, and its
line the row's CSV line, 0 for a row added on a staging sheet. A
`market_value_amount` counts as other than 0 when it is a number with a
non-zero digit before its exponent.

## 🔗 References between files

Beside its key, a file declares in `foreign_keys` the columns that hold
another file's key (#864): each reference names its column, the file it
refers to, and the severity and code of its two findings, an **orphan** (a
value that is no key of the file referred to) and a row of that file that no
row refers to. The workbook, the reference implementation and this table read
the same declaration: `CORE_CsvSchema` is generated from it, and the gate
fails when the declared codes are not in the diagnostics registry, a reference
names an unknown column or file, or its import rule is not a portfolio rule on
the same column. Its `database` value, `enforced` or `not enforced`, says
whether the desktop application's portfolio database refuses an orphan with a
foreign key ([PORTFOLIO_DATABASE.md](../desktop/PORTFOLIO_DATABASE.md), #865);
the workbook still reports an orphan with the declared severity.

<!-- BEGIN GENERATED: references -->
| Reference | Column | Refers to | Orphan | Not referred to | Import rule | Database | Description |
| --- | --- | --- | --- | --- | --- | --- | --- |
| `netting-set-counterparty` | NettingSets.`counterparty_id` | Counterparties.`counterparty_id` | WARNING `NS-COUNTERPARTY-UNKNOWN` | INFO `CP-NO-NETTING-SET` |  | enforced | A netting set's Counterparty ID names a counterparty on Counterparties; a blank ID is not linked. An orphan leaves the EAD unchanged in the workbook, and the desktop application's portfolio database refuses it (#865); a counterparty that no netting set names is reported for information. |
| `trade-netting-set` | Trades.`netting_set_id` | NettingSets.`netting_set_id` | ERROR `TR-NETTING-SET` | INFO `NS-NO-TRADES` | `netting-set-known` | enforced | Each trade leg names a netting set on NettingSets. An orphan leg is rejected and the import refuses it; a netting set that no leg names has no EAD and is reported for information. |
<!-- END GENERATED: references -->

IDs compare case-insensitively and trimmed, as every key does. A blank value
is not linked when its column is optional, such as a netting set's
`counterparty_id`; a blank `netting_set_id` is a finding of its own. A
referred-to row without a key, or repeating one, is no key. A value that is a
key links its row even when the row has no key of its own, and a value that
is no key is an orphan only of a row with a key, a row without one being
reported by its own rule. The reference implementation applies the
declaration with `check_references`.

**Run SA-CCR** and **Validate inputs** apply both references to the sheets:
each orphan and each row not referred to is a line on Checks with its sheet,
row and ID, under the declared code, and each reference that has either adds
one INFO line, `REF-SUMMARY`, with the number of each; references that hold
together add none, so that a clean run still reads "No issues found." No line changes an EAD or the run
class, except that a leg whose netting set is unknown stays rejected, as it
always was. Only the reference of the legs to their netting sets is judged on
import (`netting-set-known`), because a NettingSets file may be loaded before
its counterparties. The bank files' references to NettingSets and Trades stay
with the reconciliation, which reports both sides.

## 📅 Rules against Params

`context_rules` in the contract judge the `Trades` records against what a run
reads from Params (#209): the reporting date, the FX table, the
supervisory-factor table and the regime of each netting set, its
`regime_override` or else the Params regime. They are the engine's own rules,
and the engine and the workbook's reader share their code: `CORE_Engine`
holds each rule and its message (`MaturedText`, `ExpiredText`, `ResetText`,
`NoRateText`, `NoPairRateText`, `FxNotionalText`, `FactorKey`, `MissingFactorText`,
`OtherRisksRegimeText`, `FactorRegimeText`), and both a run and
`CheckContext` call them. The reference applies them with `check_context`.

| Rule | Code | Requirement |
| --- | --- | --- |
| `matured` | `CSV-CONTEXT-MATURED` | The `maturity_date`, or else the `end_date`, or else the `option_expiry_date`, the first that can be read, is after the reporting date; reported on that date |
| `expired` | `CSV-CONTEXT-EXPIRED` | An `Option` that has not matured has its `option_expiry_date` after the reporting date |
| `reset` | `CSV-CONTEXT-RESET` | An `STM` trade has its `next_reset_date` after the reporting date |
| `currency` | `CSV-CONTEXT-CURRENCY` | The `notional_currency` and `market_value_currency` have a rate in the FX table; a blank one is the reporting currency, or for the MtM the notional currency, and is not reported |
| `pair` | `CSV-CONTEXT-PAIR` | Both currencies of an `FX` pair in `risk_factor`, read as the engine reads it, have a rate; the first without one is reported |
| `fx-notional` | `CSV-CONTEXT-FX-NOTIONAL` | Once both currencies of the pair have a rate, the `notional_currency` of an `FX` trade, or the reporting currency when it is blank, is one of them, in either order of the pair; reported on `notional_currency` |
| `factor` | `CSV-CONTEXT-FACTOR` | The supervisory-factor table has the trade's key: `IR`, `FX` or `OT`, or else the asset class and sub-class, such as `CR_AAA`; a blank sub-class gives a key such as `CR_`, which no row has |
| `regime` | `CSV-CONTEXT-REGIME` | Under the netting set's regime, `OT` is CRR-only, and else a factor row limited to one regime is that regime; an override other than `CRR` or `BCBS` reads as the Params regime, as in a run |

A field that is blank or not of its type is not judged here: its own finding
comes from the field checks. A row with a blank `trade_id` is left out, and
so are the regime rules for a leg whose netting set is unknown, which has
its own finding. The reporting currency always has a rate, as in a run.

## 🚫 What the contract does not check

The contract checks each file on its own, its rules between records check
the legs of `Trades` against each other and the netting sets, and its rules
against Params check them against the reporting date, the two tables and
the regime. The engine's validation still applies, unchanged, at the next
run to what the contract does not judge:

- the supervisory volatility of an option and the commodity hedging set of a
  commodity trade, which its factor row must give;
- an option's type and price and strike, and its expiry relative to the
  maturity, the FX pair's form and quote order, the hedging-set label of a
  basis or volatility trade;
- the reset date relative to the maturity, an `STM` trade in a margined
  netting set;
- the netting sets' own rules that depend on Params.

A file that passes the contract can therefore still have netting sets that
are `INVALID` and trades that are excluded, exactly as on the sheets.

## ⚠️ Findings

Each finding has a stable code, the physical line, the record and the column.

| Code | Meaning |
| --- | --- |
| `CSV-ENCODING` | Not valid UTF-8, or a NUL character |
| `CSV-SYNTAX` | Not valid CSV; reading stops at the first syntax error |
| `CSV-EMPTY` | No header record |
| `CSV-DELIMITER` | A header of one field that contains a comma or a tab: another delimiter than `;` |
| `CSV-HEADER-DUPLICATE` | A column named twice in the header |
| `CSV-HEADER-MISSING` | A contract column missing from the header |
| `CSV-HEADER-UNKNOWN` | A header column not in the contract |
| `CSV-FIELD-COUNT` | A record with more or fewer fields than the header |
| `CSV-BLANK-RECORD` | A record with every field blank, or an empty line |
| `CSV-TOO-MANY-RECORDS` | More records than the file's limit |
| `CSV-TOO-LARGE` | More bytes than the file size limit |
| `CSV-REQUIRED` | A required field is blank |
| `CSV-TYPE` | A value not of its type's form |
| `CSV-RANGE` | A value outside its allowed range |
| `CSV-ALLOWED` | A value not among the allowed values |
| `CSV-LENGTH` | Text longer than its type allows |
| `CSV-FORMULA` | Text that starts like a formula |
| `CSV-DUPLICATE-KEY` | A key that repeats an earlier record, ignoring case; a key of two columns repeats when both values do |
| `CSV-RESERVED-KEY` | A reserved key |
| `CSV-ROW-RULE` | A rule between fields of the record broken |
| `CSV-NETTING-SET-UNKNOWN` | A leg whose netting set is not on NettingSets |
| `CSV-ECON-MTM-LEG` | An economic trade without exactly one MtM leg, or a whole trade flagged `N` |
| `CSV-ECON-MTM-VALUE` | A leg other than the MtM leg with a MtM other than 0 |
| `CSV-ECON-NETTING-SET` | Legs of one economic trade in different netting sets |
| `CSV-ECON-SETTLEMENT` | Legs of one economic trade with different settlement types or reset dates |
| `CSV-ECON-ASSET-CLASS` | Two legs of one economic trade in one asset class, not both options |
| `CSV-CONTEXT-PARAMS` | Params, its layout or one of its two tables cannot be read as a run reads them; on staging only |
| `CSV-CONTEXT-MATURED` | A trade whose maturity is not after the reporting date |
| `CSV-CONTEXT-EXPIRED` | An option whose expiry is not after the reporting date |
| `CSV-CONTEXT-RESET` | An `STM` trade whose next reset is not after the reporting date |
| `CSV-CONTEXT-CURRENCY` | A notional or MtM currency without a rate in the FX table |
| `CSV-CONTEXT-PAIR` | A currency of an FX pair without a rate in the FX table |
| `CSV-CONTEXT-FX-NOTIONAL` | An FX trade whose notional currency, or the reporting currency for a blank one, is not a currency of its pair |
| `CSV-CONTEXT-FACTOR` | No row of the supervisory-factor table for the trade |
| `CSV-CONTEXT-REGIME` | `OT`, or a factor row limited to a regime, under another regime |

## 🧪 Reference implementation and fixtures

```sh
python tools/csv_contract.py --kind Trades path/to/trades.csv
python tools/csv_contract.py --write-templates
```

The first command validates a file and lists its findings; the second
writes the blank templates and the field tables of this document from the
contract. The fixtures in [`tests/csv/`](../../tests/csv/) are synthetic:
`valid/` files must be accepted, `invalid/` files must be rejected with
exactly the findings recorded in
[`expected.json`](../../tests/csv/expected.json). The inline cases of
[`cases.json`](../../tests/csv/cases.json) pin the edge cases the fixtures
leave out: invalid UTF-8, characters outside the basic plane, spaces and
control characters, number forms and magnitudes, dates, keys, quoting and the
limits. The portfolio cases of
[`portfolio.json`](../../tests/csv/portfolio.json) pin the rules between
records: a Trades file, the netting sets its legs may refer to, and every
finding. The staged cases of [`staged.json`](../../tests/csv/staged.json)
pin the checks of a staging sheet's rows: each row's CSV line, 0 for a row
added by hand, its values, and every finding. The context cases of
[`context.json`](../../tests/csv/context.json) pin the rules against Params:
a Trades file, a reporting date, a reporting currency and regime, the FX
currencies, the factor keys with their regimes, the netting sets with their
overrides, and every finding. The tests in `tools/test_csv_contract.py` also read every fixture
with a byte-order mark and with CRLF line ends, and expect the same outcome.

## 📘 Import specification for users

[`K-SACCR_Import_Specification.html`](K-SACCR_Import_Specification.html) is
this contract for a user who has only the workbook (#473): one standalone
page, with no script and no external file, that works offline and prints on
A4 landscape. It gives the contract version, the file format, the header,
the value types, the blank and empty-file rules, the limits, every column
with its meaning, type, limits, allowed values and blank meaning, the rules
between fields, between records and against Params, the findings, and an
example of each file to copy.

In the workbook, **Export import specifications** on `Import_NettingSets` and
`Import_Trades` saves the same page, byte for byte, to a file the user
chooses, and offers to open it; a file that exists is replaced only after a
confirmation. The page is held by `CORE_ImportSpec`, which
`tools/generate_csv_vba.py` generates with it.

```sh
python tools/import_spec.py --write
```

writes the page from the contract. Its examples are the `examples` of each
file in [`contract.json`](contract.json): three to five synthetic records,
every column not named being blank. Together they show a leading-zero
identifier, a quoted text with a semicolon, quotes and characters that HTML
escapes, optional blank fields, an economic trade with two legs, an option,
a trade settled to market and a CCP netting set. The `check_csv_contract`
gate fails when the page is not what the contract generates, and when the
two examples would not import together into the template: each file as the
reference validates it, the rules between records, and the rules against
the template's Params, read from its `AsOfDate`, `ReportingCcy`, `Regime`,
`FX_Table` and `SF_Table`.

## 📥 The workbook's reader

The workbook reads a file with `CORE_CsvReader` (#207), which applies this
contract without Excel converting anything: it decodes the bytes itself,
checks numbers as text and converts them with `Val`, which always reads a
`.` decimal point, and checks dates digit by digit, so the outcome does not
depend on the Windows locale. It writes nothing: a file is accepted or
rejected whole, and an accepted file's records are returned as their raw
text, in contract column order. The macros `CheckTradesCsv` and
`CheckNettingSetsCsv` (Macros dialog, Alt+F8) check a file and list its first
findings with their line, record and column, and
`TEST_Benchmark.RunCsvBenchmark` measures the reader on files of up to the
record limit.

`tools/generate_csv_vba.py` writes the contract into `CORE_CsvSchema` and
every fixture and case into the test suite `TEST_CsvReader`, which expects
the reader to report exactly the findings `tools/csv_contract.py` reports;
`python tools/check.py` fails when either module is out of date.

## 👥 The Counterparties file

A `Counterparties` file has no staging sheet either (#831): **Counterparties
file...** in the Import CSV menu of the K-SACCR tab, and the **Import CSV**
button of the Counterparties sheet, read the file with the reader of this
contract and write it onto the sheet at once, as for a bank file below: the
file is accepted or rejected as a whole, a sheet that holds counterparties asks
before they are replaced, every field but the limit is written as text, the
limit as a number, and an error while writing puts the old rows back.
**Clear** on the sheet empties it, after a confirmation. A netting set that
names an ID the sheet does not hold is not a finding of either file.

**Run SA-CCR** and **Validate inputs** check what is on the sheet, typed or
loaded, with the rules of this contract, and write each finding to Checks with
its code: `CP-ID` (a row without an ID, or an ID longer than 64 characters or
holding `|` or `#`), `CP-ID-DUPLICATE`, `CP-NAME`, `CP-CATEGORY`,
`CP-INTRAGROUP` and `CP-INVESTMENT-FIRM` (Y or N, as the engine reads a flag), `CP-LIMIT`, `CP-LEI` and
`CP-COUNTRY` are **ERROR** lines, and a netting set whose `counterparty_id` is
not on the sheet is a **WARNING** line, `NS-COUNTERPARTY-UNKNOWN`; a counterparty that no netting set
names is an **INFO** line, `CP-NO-NETTING-SET` (see [References between files](#-references-between-files)). None of them
withholds an EAD or changes the run class, because no SA-CCR rule reads the
counterparty input; an empty sheet gives no line. An Excel error value in a field, or in
a netting set's Counterparty ID, is a finding, never a blank; a row with a comment only is not a
counterparty and gives no line, as it does not enter the fingerprint either. The sheet is part of the
input fingerprint, so an edit there shows the results as out of date.

## 🏦 The bank files

`BankNettingSets` and `BankTrades` files have no staging sheet: **BankNettingSets
file...** and **BankTrades file...** in the **Import bank figures** menu of the K-SACCR tab, and the
**Import CSV** button of each bank sheet (#718), read the file with the reader of this
contract and write it onto the sheet at once, because the sheet holds figures only and
the reconciliation reports what does not match.

- A file is accepted or rejected **as a whole**. One finding, a record too many for the
  sheet (`CSV-TOO-MANY-RECORDS`) or a header-only file changes nothing; the findings are
  listed in the dialog and nothing is written to Checks.
- A sheet that holds figures asks before they are replaced, with No as the default.
- The figures and comments of the sheet are cleared and the records written from the
  first row below the header. The identifier, the regime and the comment are written
  as text, so `00731` keeps its leading zeros; a figure is written as a number, read
  with the point of the file in every locale; a blank figure is an empty cell, which the
  reconciliation does not compare. The amount scale and the tolerances above the table
  are not read from the file and are not touched.
- An error while the sheet is written puts the old figures back and restores the Excel
  settings.
- `ImportBankCsv_Silent` is the entry point for automation and tests
  ([INSTALLATION](../../INSTALLATION.md#importbankcsv_silent)).

## 🕘 The RunHistory file

A `RunHistory` file carries the totals of recorded runs (#832), so that the
history of a workbook moves to the workbook of the next period or release. It
has no staging sheet: **Export RunHistory file...** in the History group of the
K-SACCR tab writes the rows of the `RunHistory` sheet to a file, and **Import
RunHistory file...** reads a file with the reader of this contract and writes it
onto the sheet at once, as for a bank file.

- Rows reach the sheet only from **Record run** or from this file: the sheet is
  protected and nothing on it is typed. **Record run** writes one row per TOTAL
  row of Results, `TOTAL CRR` and `TOTAL BCBS`, only while the results are
  current.
- The sheet has two columns after the file's: `Source`, `RECORDED` for a row of
  **Record run** and `IMPORTED` for a row of a file, and `Source file`, the name
  of the file an imported row came from. The export writes the nine columns of
  the file and leaves these two out; an import sets them on every row it writes.
- A file is accepted or rejected **as a whole**. One finding, a record too many
  (`CSV-TOO-MANY-RECORDS`) or a header-only file changes nothing.
- A sheet that holds rows asks before they are replaced, with No as the default.
- The dates and the time are written as dates, the totals and the counts as
  numbers, read with the point of the file in every locale, and the regime and the
  fingerprint as text, so a fingerprint such as `00731E2F` keeps its leading zeros.
- An export writes numbers with the point and up to 15 significant digits, the
  dates as `yyyy-mm-dd` and the time as `yyyy-mm-dd hh:mm:ss`, in every locale, so
  that the file it writes is read back unchanged.

## 📚 The ResultsHistory file

A `ResultsHistory` file carries the netting-set detail of recorded runs (#1011): one
record per reference date, regime and VALID netting set, with its counterparty, the
category and intragroup flag of that counterparty at the time of the record, whether
it is margined, its RC, PFE and EAD, and its add-on of each asset class. The six
add-on columns follow the asset classes of Results; `addon_ot` is only ever above zero
under CRR. The file holds netting sets only, never a trade or a hedging set.

- **Record run** writes this sheet and `RunHistory` in one operation, with the same
  rules: a run that is not current is not recorded, and rows of the same date and
  regime are replaced only on confirmation. A run whose detail does not add up to
  its RunHistory row (EAD, RC, PFE and the number of netting sets) is refused, and
  neither sheet changes.
- **Export ResultsHistory file...** and **Import ResultsHistory file...** in the
  History group of the K-SACCR tab work as for RunHistory: no staging sheet, a file
  accepted or rejected as a whole, a question before existing rows are replaced, and
  the columns `Source` and `Source file` set on every imported row and left out of an
  export.
- An import is refused when a reference date and regime of the file has no row in
  `RunHistory`, or when its records do not add up to that row, so import the
  RunHistory file first. An import of a RunHistory file leaves ResultsHistory as it
  is: after replacing RunHistory, import the ResultsHistory file of the same export
  too, or the two sheets may describe different runs.
- `report_category` is the category of the counterparty on `Counterparties` when the
  run was recorded (`BANK`, `NBFI`, `CORPORATE`, `CCP` or `CLEARING_BROKER`), blank
  when the netting set has no classified counterparty; it is not changed when the
  counterparty is edited later.
- `CORE_Config` holds a row count above which **Record run** and an import warn that
  the sheet is getting long; the hard limit is the 50,000 records of the file.

## 📦 Staging

The **Import CSV** button on `Import_Trades` or `Import_NettingSets` (#208)
loads a file onto that staging sheet, where its records can be checked and
corrected before they replace `Trades` or `NettingSets` (#209 to #211). The
input sheets, Results and the run fingerprints are not changed.

A file is staged unless a finding is **structural**: `CSV-ENCODING`,
`CSV-SYNTAX`, `CSV-EMPTY`, `CSV-DELIMITER`, `CSV-HEADER-DUPLICATE`,
`CSV-HEADER-MISSING`, `CSV-HEADER-UNKNOWN`, `CSV-FIELD-COUNT`,
`CSV-TOO-MANY-RECORDS` or `CSV-TOO-LARGE`. With one of those, nothing is
loaded and the sheet is left as it was. The other findings are about values;
they are listed when the file is loaded, and the records stay on the sheet to
be corrected there. A blank record is not loaded. `STRUCTURAL` in
`tools/csv_contract.py` and `STRUCTURAL_CODES` in `CORE_CsvReader` are this
list, and `TEST_CsvReader` checks, for every fixture and case, that the
reader keeps exactly the records the reference implementation keeps.

On the sheet, each record is one row: its **CSV line**, the physical line it
starts on, then its values in contract order, under the sheet headers with
the CSV column names above them. Every value is written as text, exactly as
in the file, into cells formatted as text, so leading zeros, long IDs, ISO
dates and text that starts like a formula stay as written and nothing is
calculated. A row added on the sheet has no CSV line; none is ever invented.

At the top, the sheet shows the file, the time of the load, the record count
and a status: `EMPTY` before any load and after **Clear staging** (#1091), which removes
the staged rows and these details, `LOADED` after one, `EDITED` once a
cell below the header changes, then `VALID`, `INVALID` or `OUT OF DATE`
after a validation (below). The fingerprint of the block as loaded is kept
in a hidden name. When the block no longer matches it, or holds a formula,
even one whose value is the text it replaced, a new load asks before it
replaces the changes, even if they were made with events off and the status
still reads `LOADED`. A load that fails while writing puts the sheet
back as it was, formulas included. A value longer than an Excel cell holds,
32,767 characters, cannot be staged whole: the load stops before the sheet
changes.

### Validating the staged rows

**Validate staging** (`ValidateStaging`, #209), on either staging sheet,
checks the rows of both. It first recalculates the workbook, as a run does,
so that a formula on Params, `NettingSets` or `Trades` is judged by its
current result also in manual calculation; **Commit import** does the same
before it checks that the validation still holds (#519). Each sheet that holds rows is checked as a file's
records are (`CheckStagedRecords`; `check_staged` in the reference): each
field, the rules between fields and the keys. A row whose fields are all
blank is one finding, and more rows than the limit is one finding. Then the
rules between records: the staged legs against each other and against the
netting sets of `Import_NettingSets` when it holds rows, or else of
`NettingSets`; with only netting sets staged, each leg on `Trades` against
them, which finds the legs a commit of those netting sets would orphan. A
finding's record is the row's position on the sheet, and its line the row's
CSV line, 0 for a row added there.

Then the rules against Params. What a run reads before the input sheets, the
layout, Params and its two tables, is read as a run reads it, with the same
procedures (`CORE_Engine.LoadRunContext`), and the staged legs are judged
against it with the regime of their netting set, staged or live
(`CheckContext`). With only netting sets staged, the factor and regime rules
judge each leg on `Trades`, because a staged regime override can change its
outcome; a finding is on its `Trades` cell, which is not marked. When a run
would stop at Params instead, nothing that depends on it is judged: one
`CSV-CONTEXT-PARAMS` finding gives the error the run would give, on the cell
it names, the parameter's cell or the cell of its row on Params, and no
staging sheet is `VALID`. Reading Params this way leaves the last run's
messages, counters and fingerprints as they were.

The findings replace the lines of `Checks`, with the origin `IMPORT` in its
Origin column: an `INFO` line with the counts, then one `ERROR` line per
finding, every finding of the contract being an error, with the sheet, the
row, a link to the cell in Reference, and the code, column, message and CSV
line. A finding that names no column is on the row's CSV line cell. At most
10,000 findings are listed; the `INFO` line gives the full count. The staged
cells with a finding get a red fill, after the red fills of the last
validation are taken off, and other fills are left alone; a cell of a live
sheet is never marked or changed. Each staging sheet that holds rows then
reads `VALID` or `INVALID` in its status cell, until a cell changes and it
reads `EDITED`. A
formula in a staging block refuses the validation, as nothing staged does,
and changes nothing.

A validation without a finding stores, in a hidden name, a fingerprint of
what it judged: both staging blocks, `NettingSets`, `Trades` and Params with
its two tables. `StagingValidationCurrent()` is `True` only while that
fingerprint still matches and no staging block holds a formula, so a change
made with events off, or to Params, is found too; any other result empties
the name. The commit refuses unless it is `True` (below).

A status cell is updated by the change handler only for an edit made on its
sheet with events on. So that a sheet does not keep reading `VALID` after
Params, `NettingSets`, `Trades` or the other staging sheet changed, or after
an edit made with events off, the fingerprint of every validation, whatever
its result, is kept in a second hidden name, and activating a staging sheet
runs `RefreshStagingStatus` (#210): while that fingerprint no longer matches,
or a staging block holds a formula, a sheet that reads `VALID` reads
`OUT OF DATE`; once it matches again, `OUT OF DATE` reads `VALID`. `EDITED`
and `INVALID` are left as they are. The status is shown as text as well as
by the marks, and it is for the user only: the commit checks
`StagingValidationCurrent()`, never the text, so a saved `VALID` is never
enough to commit. Every finding of the staging validation is an error;
there is no warning to approve.

The input sheets, Results and the run's fingerprints are not changed, but
`Checks` no longer shows the run's own checks: `ResultsStatus()` reads
`EDITED` instead of `CURRENT`, and the evidence export refuses until the next
**Run SA-CCR**, whose
lines carry the origin `RUN`.

### Committing the staged rows

The commit (**Commit import** on either staging sheet, `CommitImport`; for
automation `CommitStaging_Silent`, #211) replaces `NettingSets` with the
rows of `Import_NettingSets` when it holds any, and `Trades` with those of
`Import_Trades` when it holds any; a staging sheet without rows leaves its
input sheet as it is, so nothing is ever erased for lack of staged rows. Each
replacement is whole, with no incremental merge or update by key: the staged
rows are written from the first data row, and the input cells of the rows below that held a value or a formula,
whatever the formula returns, are cleared (#512). Every row written gets the
format of the first data row: number format, alignment, fill, font and borders
(#811), so that a portfolio longer than the rows the template formats looks the
same to its last row. Data validation, names and the other sheets are not
changed: the validation and the duplicate-ID highlight of `NettingSets` and
`Trades` already cover the contract's limit of rows.

- **A confirmation.** The button first asks, giving for each input sheet its
  rows now and the staged rows that replace them, or that it is left as it
  is; Cancel is the default. In silent mode, where no dialog is shown, the
  button commits nothing; automation calls `CommitStaging_Silent`, which
  asks nothing.
- **Only a current validation.** The commit refuses, and writes nothing,
  unless `StagingValidationCurrent()` is `True`: the last validation was
  `VALID` and nothing it judged has changed since, the staging blocks, the
  input sheets or Params, also with events off. The status text is never
  read.
- **Values as typed by hand.** A number or an integer is written as a number,
  read as the reader reads it; a date as an Excel date; every other type as
  text with a leading apostrophe, so that leading zeros and text that looks
  like a number or a date stay as staged. A blank field stays blank. A cell
  that was formatted `General` and receives a date takes a date format, as
  it would when a date is typed into it.
- **Read back, and put back on failure.** Before writing, the commit keeps the
  values and formulas of every input cell it may touch; a text that starts
  with `=` is kept as text, not taken for a formula. It reads each sheet
  back after writing; a cell that does not read as written is a failure. On
  any failure it writes the kept cells back to every input sheet it touched
  and reads them back, and reports that apart from the error: `VERIFIED`, or
  `FAILED` with what could not be put back, which then needs checking by
  hand before any run.
- **After a commit** each committed staging sheet reads `COMMITTED`, its rows
  kept as a record of what was loaded, and the stored `VALID` validation is
  emptied, so the same rows are not committed twice without a new
  validation. Results, `Checks` and the run and reconciliation fingerprints
  are not changed: as after any edit of the inputs, `ResultsStatus()` returns
  `STALE`, Results C5 reads `OUT OF DATE` and the evidence export refuses
  until the next **Run SA-CCR**, which the commit never starts.
