# 📐 Methodology

This directory records **what K-SACCR implements and on what authority**: the
regulatory texts and their versions, assumptions, parameter sources, open
decisions, and the trace from each rule to code and tests. The numerical
test-case format is in [`TEST_CASES.md`](TEST_CASES.md).

> [!IMPORTANT]
> The engine implements CRR and Basel CRE52. Under
> [`TEST_CASES.md`](TEST_CASES.md), only Basel rules are validated, by the
> published CRE99 examples (T01–T14); no CRR rule is validated in v1.2.0
> ([evidence for v1.2.0](#assumptions-and-scope)). Since v1.3.0,
> the CRR rules that a real bank portfolio exercises are validated by a
> [production reconciliation](TEST_CASES.md#production-reconciliation) against
> the bank's production SA-CCR engine (#667), and the CRR rules that the R
> package `SACCR`, registered as an independent implementation, computes as
> the engine does are validated by its values (#100). The [traceability](#traceability)
> table gives the status of each rule. The CRR and CRE52 versions in the
> source register and the supervisory parameters were checked against the
> official texts on 2026-10-09.

What the exposure value is made of, as a map of the sections below; the
picture summarises them and is not a source (select it to open it full size):

<p align="center">
  <a href="../assets/SACCR_EAD_tree.svg">
    <img width="100%"
         alt="What the exposure value is made of: EAD = alpha x (RC + PFE); RC = max(V - C, TH + MTA - NICA when margined, 0), never negative; PFE from the multiplier (V - C, the aggregate add-on, a 5% floor) and the aggregate add-on, built from supervisory factors, correlations (between IR maturity buckets, credit and equity entities, and commodity types) and effective notionals D = delta x d x MF with their trade-level inputs"
         src="../assets/SACCR_EAD_tree.svg">
  </a>
</p>

For a teaching introduction to SA-CCR, from the nature of the risk to the
uses of the exposure, see the
[slide guide](../assets/README.md#sa-ccr-guide)
(`docs/assets/SACCR_Counterparty_Credit_Risk.pptx`); like the picture, it
summarises and is not a source.

<a id="regulatory-basis"></a>

## ⚖️ Regulatory basis

See issue #8.

| Regime | Identifier | Role |
| --- | --- | --- |
| EU Capital Requirements Regulation, SA-CCR | `CRR` | **Baseline.** Default for every calculation and test case |
| Basel Framework, CRE52 | `BCBS` | Also supported; implemented as differences from the baseline |

The regime is set on Params, `CRR` by default, and can be overridden per
netting set on the NettingSets sheet. Every result reports the regime it was
calculated under, and every expected result names its regime. Where the two
texts agree, the engine has one implementation tagged with both rule
identifiers. Where they differ, the difference is recorded in
[Regime differences](#regime-differences) before any code depends on it.

<a id="source-register"></a>

## 📚 Source register

Cite sources by ID in code `REFERENCE` sections, in the traceability table and
in test cases. Record the exact version date when a source is first relied on;
a later version is a new row, not an edit.

| ID | Source | Scope relied on | Version / date | Status |
| --- | --- | --- | --- | --- |
| `CRR` | Regulation (EU) No 575/2013, Part Three, Title II, Chapter 6, Section 3 (Articles 274–280f), as amended by Regulation (EU) 2019/876 and Regulation (EU) 2024/1623 | SA-CCR exposure value, replacement cost, PFE, add-ons | Consolidated text of 26.06.2026 (version 021.001), EUR-Lex | Articles 274(2)–(7), 275, 277, 277a, 278(3), 279a–279c, 280–280f and 285(2)–(5) checked 2026-10-09; Article 278(1)–(2) checked 2026-10-10 in the EUR-Lex PDF |
| `CRR-CCP` | Regulation (EU) No 575/2013, Article 4(1)(88)–(91) and Part Three, Title II, Chapter 6, Section 9 (Articles 300–311), as amended by Regulation (EU) 2019/876 | Exposures to central counterparties: the definitions of QCCP, default fund and trade exposure; the clearing member's and the client's treatment, trade exposures and default-fund contributions. Used by the [clearing coverage](CLEARING_COVERAGE.md) and, for Client clearing role CCP, by the MPOR floor and horizon of trade exposures (Art. 304(3)(b), (d)), the QCCP status of column R (Art. 4(1)(88)) and the risk-weight rule stated on Checks (Art. 306(1)); default-fund contributions are not calculated | Consolidated text of 26.06.2026 (version 021.001), EUR-Lex | Articles 4(1)(88)–(91) and 300–311 checked 2026-10-18 in the EUR-Lex PDF |
| `CRR-RTS` | Commission Delegated Regulation (EU) 2021/931, as amended by Delegated Regulation (EU) 2025/855 | Primary risk driver and risk-category mapping; supervisory delta and lambda shift of interest-rate and commodity options | Consolidated text of 25.05.2025 (version 001.001), EUR-Lex | Article 5 checked 2026-10-09. Articles 1–4 (risk drivers and their mapping) and 6 (long or short position) are not checked: the engine does not apply them, and the user maps each leg (#38) |
| `EBA-QA-2023_6962` | EBA Single Rulebook Q&A 2023_6962 | Collateral C in the cap on the exposure value of a margined netting set (CRR Art. 274(3)): NICA | Final, published 15/03/2024 | Answer checked 2026-10-10 |
| `BCBS` | Basel Framework, chapter CRE52 | Basel SA-CCR | Effective 1 January 2023, last updated 5 June 2020 | Paragraph locators and the CRE52.72 table checked 2026-10-09 |
| `CRE50` | Basel Framework, chapter CRE50, *Counterparty credit risk definitions and terminology* | Definition of a qualifying CCP (CRE50.3), which a `BCBS` netting set with Client clearing role CCP declares in NettingSets column R; the status is the user's attestation, and K-SACCR states the risk-weight rule it sets without applying it | Effective 15 December 2019, updated for the FAQ published 5 July 2024 | CRE50.2 to CRE50.4 checked 2026-10-22 |
| `CRE54` | Basel Framework, chapter CRE54, *Capital requirements for bank exposures to central counterparties* | MPOR floor of client clearing: at least 5 days for the clearing member facing its client (CRE54.12). For the client facing its clearing member, 10 days: where the conditions of CRE54.15 are met, the client takes the clearing member's treatment towards a CCP (CRE54.14), whose 10-day minimum is stated for OTC derivatives (CRE54.8(2)); where only the protection against the joint default of the clearing member and another client is missing, the risk weight becomes 4% (CRE54.16); where CRE54.14–.16 are not met, the exposure is a bilateral trade (CRE54.17) under the bilateral floors of CRE52.50. K-SACCR does not check the conditions or calculate risk weights. Trade exposures to a CCP (Client clearing role CCP): the 10-day MPOR floor (CRE54.8(2)), the horizon where the CCP retains VM and the collateral is not protected (CRE54.8(3)), and the risk-weight rules stated on Checks, 2% for a QCCP (CRE54.7) and the standardised weight for a non-qualifying CCP (CRE54.41) | Effective 1 January 2023, published 27 March 2020 | CRE54.8, CRE54.12 and CRE54.14 checked 2026-10-16; CRE54.15 to CRE54.17 checked 2026-10-18; CRE54.1 to CRE54.42 read for the [clearing coverage](CLEARING_COVERAGE.md) 2026-10-18; CRE54.7, CRE54.8 and CRE54.41 checked again 2026-10-22 |
| `BCBS-279` | BCBS, *The standardised approach for measuring counterparty credit risk exposures* (2014) | Background; Annex 4a worked examples (printed pages 22–30) | March 2014, revised April 2014 | Example 4 checked 2026-10-09; copy registered in [`sources/`](sources/README.md) 2026-10-18 |
| `CRE99` | Basel Framework, chapter CRE99, *Application guidance*: the SA-CCR worked examples | Published values of the `cre99-example-*` cases. Amounts in USD thousands; intermediate results unrounded, displayed results and final EAD rounded (CRE99.20); 250 business days a year (CRE99.28) | Effective 1 January 2023, published 27 March 2020 | Examples 1–5: the values used by the cases checked 2026-10-09 |
| `IMPL-R-SACCR` | R package `SACCR` ("SA Counterparty Credit Risk under CRR2"), CRAN, GPL-3, with its trade classes from the R package `Trading`; an external implementation by another author, called but not copied | Full SA-CCR under CRR2: replacement cost, add-ons of every asset class, multiplier, PFE and exposure value of the netting sets it represents as the engine does (`tools/rsaccr_crosscheck.py` lists what it does not) | SACCR 3.4 (published 2026-01-19), Trading 3.2, run under R 4.3.3 | Registered 2026-11-11 after the fixture and workbook comparisons of #352: values of the `rsaccr-portfolio-*` cases (#100); since 2026-11-23 also catalogue values T15, T19, T21, T24, T25 and T28 and 14 FormulaTest checks (`tools/rsaccr_formulas.R`). Known deviations, which no case uses: its commodity add-on loses the sign of a commodity type, and its multiplier uses min(V − C, V) |

Reference values may only be taken from a source in this register. Add a row
before citing a new one. An external implementation, the only source of an
`independent` value, is registered with an ID starting `IMPL-`
([reference classes](TEST_CASES.md#reference-classes)). An implementation
examined and not registered is recorded under
[independent validation](#implementations-examined-and-not-registered).

Copies of the checked versions, with their addresses and SHA-256 hashes, are in
[`sources/`](sources/README.md).

<a id="assumptions-and-scope"></a>

## 🧭 Assumptions and scope

| Topic | Current position |
| --- | --- |
| Units | Amounts in the netting set's calculation currency, unscaled; rates and factors as decimals; periods in years. See [`VBA_HOUSE_STYLE.md`](../VBA_HOUSE_STYLE.md#units-and-domains) |
| Inputs | Trade-level data supplied by the caller; K-SACCR does not price trades or source market data |
| Supervisory parameters | Taken from the cited regime text and recorded in the parameter table below, never typed in code without a reference |
| Running test cases | VBA generated from the JSON by a checked tool; cases feed the engine through its input sheets. See [`TEST_CASES.md`](TEST_CASES.md#consumption) (#44) |
| Evidence for v1.2.0 | Release 1.2.0, like 1.0.0 to 1.1.0, validates rules only with the `published` values of CRE99 (the BCBS 279 Annex 4a examples), checked against the registered text. It has no `independent` values: no external implementation is registered as a source. Every other case stays `illustrative`, including those of the clearing, CCP and settled-to-market rules added in 1.0.2, whose values come from the derivations in `tests/derivations/` ([clearing coverage](CLEARING_COVERAGE.md)). Because the published examples are Basel examples, they substantiate the Basel cases and the calculation paths they exercise, not the whole framework; CRR provisions were checked against the registered sources, but CRR-specific numerical validation remains incomplete under this policy, and the release says so. The comparison with the R package `SACCR` 3.4 in `tools/rsaccr_crosscheck.py` agrees on the values it can compute; in v1.2.0 that agreement was not counted as validation (#352). Since v1.3.0 the package is the registered source `IMPL-R-SACCR`, and the values of the `rsaccr-portfolio-*` cases are `independent` ([#100](https://github.com/danielep71/K-SACCR/issues/100)) (#44) |
| Evidence since v1.3.0 | The CRR rules exercised by a real bank portfolio are validated by a [production reconciliation](TEST_CASES.md#production-reconciliation) (#667). The portfolio is reported at 30 June 2026 and holds about 900 netting sets and 4,300 trades: interest-rate, inflation and OIS swaps, caps and floors, bond options and futures, FX forwards, swaps and options, and equity options. It was compared netting set by netting set and trade by trade with the bank's production SA-CCR engine. Every difference was traced: the day-count convention (business days of 252 a year at the bank, calendar days of 365 and 250 business days here) explains those of the add-ons, and the remaining ones come from treatments of the comparison engine. No defect was found in K-SACCR. The rules the portfolio does not exercise, and every rule under BCBS, keep the status of v1.2.0 |
| Independent implementation (since v1.3.0) | The CRAN package `SACCR` 3.4, with `Trading` 3.2 under R 4.3.3, is an external implementation by another author, registered as the source `IMPL-R-SACCR` on 2026-11-11 (#100, #352). On 2026-11-11 it agreed with every one of the 24 expected values it can compute, in 12 of the 22 fixtures then committed (`tools/rsaccr_crosscheck.py`, before the `rsaccr-portfolio-*` cases were added); 10 were outside its scope and are listed with the reason. On the same day a workbook run of a synthetic portfolio was compared with it netting set by netting set (`tools/rsaccr_portfolio.py`, seed 352: 40 netting sets, 10 margined, 384 trades in every asset class, CRR, EUR, reporting date 2026-09-30; NettingSets file, version 1, SHA-256 `e2c0d625…fc9afdb`, Trades file `497e140e…6b3ad0`). 37 netting sets agree on regime, status, trades used, RC, every add-on, multiplier, PFE and EAD within the full-precision tolerance. The 13 differences, in 3 netting sets, come from the package: its commodity add-on keeps the absolute value of a running sum, so a long and a short on one commodity, or two commodity types of one hedging set, do not offset (CRE52.71, CRR Art. 280e); and its multiplier uses min(V − C, V), so collateral posted by the bank does not raise it, where K-SACCR applies V − C (CRE52.23, CRR Art. 278(3)). No K-SACCR defect was found. Six of the agreeing netting sets, which together cover every asset class, interest-rate and equity options and margined netting sets with threshold, MTA and NICA, are the `independent` cases `rsaccr-portfolio-*`, whose values validate the CRR rules they exercise ([traceability](#traceability)). The package does not cover clearing roles, MPOR floors and overrides, settled-to-market trades, commodity options or BCBS; those rules are not compared. On 2026-11-23 the comparison of the committed fixtures agreed on all 99 values it can compute, in 22 fixtures; the catalogue values T15, T19, T21, T24, T25 and T28 and 14 of the 22 FormulaTest checks became `independent`, and the rules no external source covers are listed under [independent validation](#independent-validation) |
| Sources | `CRR` is the consolidated CRR of 26.06.2026 (version 021.001), checked on 2026-10-09, with Delegated Regulation (EU) 2021/931 as amended by (EU) 2025/855 and the EBA Q&A `EBA-QA-2023_6962`; `BCBS` is the Basel Framework CRE52 effective 1 January 2023, last updated 5 June 2020, checked on 2026-10-09 (#33) |
| Scope | The full SA-CCR only, including a clearing member's trade exposures to a CCP since v1.0.2 ([clearing coverage](CLEARING_COVERAGE.md)). Simplified SA-CCR (CRR Article 281), the original exposure method (Article 282), default-fund contributions to CCPs, risk weights applied to CCP exposures, securities financing transactions, CVA and RWA are outside v1.3.0. Inputs that ask for them are rejected; a limitation stated only in prose is not enough. Simplified SA-CCR and the original exposure method are planned in their own issues, listed in the [support matrix](#support-matrix), and the [milestones](https://github.com/danielep71/K-SACCR/milestones) hold their schedule; SFTs, CVA, RWA and default-fund contributions are developed outside K-SACCR ([roadmap](../../README.md#roadmap)) (#33) |
| Margined netting sets | In scope since v1.0.0, with VM, NICA, threshold, MTA and MPOR as inputs (#33) |
| Day count | S, E, M and T are years: the ACTUAL days between the reporting date and the date, counted on a calendar, over the days of a conventional year (#721). The numerator is `ACTUAL` (`DaycountConvention` on Params, locked, the only one for the moment). The denominator is `YearConvention`: 366, 365 (the default), 364, 360, 252 or 250, or `ACTUAL`, the ACT/ACT ISDA convention (#885): the days counted in each calendar year over the days the calendar counts in that whole year, summed, the years split on 1 January as ISDA does (it counts the first day and not the last, K-SACCR the last and not the first, so the days of (date, 1 January] are those of [date, 1 January) one day later); with `NONE` or an empty `TABLE` each year has 365 or 366 days and the result is ACT/ACT ISDA exactly, with a business-day calendar each year has its own business days, and a year wholly inside the period counts 1. A date before the reporting date is then measured in calendar days over 365 or 366. The calendar (`Calendar`) decides which days are counted: `TABLE` (the default) counts every day except those of the table of closing days on Params, so an empty table gives calendar days and the default reads dates exactly as K-SACCR always has; `NONE` counts every day and ignores the table, whatever it holds (#884); `TARGET` counts the business days of the EUR TARGET rule; `TARGET+TABLE` counts them with the days of the table closed too; `WEEKENDS` counts Monday to Friday, with no holiday; `WEEKENDS+TABLE` counts them with the days of the table closed too, so that the table holds only the bank's own holidays (#884). `NONE`, `TARGET` and `WEEKENDS` ignore the table. The weekend of the business-day calendars (`TARGET`, `TARGET+TABLE`, `WEEKENDS`, `WEEKENDS+TABLE`) is the weekend mask `WeekendMask` on Params (#892), with the convention of K-PRICING's `KPR_Cal_IsWeekend`: a bit per day, Monday 1, Tuesday 2, Wednesday 4, Thursday 8, Friday 16, Saturday 32, Sunday 64, added up; 96, Saturday and Sunday, is the default and leaves every result as before, and 48 is a Friday and Saturday weekend. A blank cell or 0 is 96, and day names (`SAT,SUN`, `FRI SAT`) are read too; 127, every day closed, is refused, as it would leave no business day, and so is Excel's `NETWORKDAYS.INTL` text of seven 0s and 1s (`"0000011"`), which as a number would be another mask. `TABLE` and `NONE` count weekends by definition, so the mask does not change them; on `TARGET` another mask than 96 makes a custom calendar, the TARGET holidays on that weekend. The run records it (`weekend_mask`). Business days are normally used only with a denominator of 252 or 250. The floors and MPOR are business days of 250 a year (`BusinessDaysPerYear`) whatever the day count. The CRR asks for each of these periods to be expressed "using the relevant business day convention" (Italian: "pertinente convenzione sui giorni lavorativi"): T in Article 279a(1)(a); S, E and OneBusinessYear in Article 279b(1)(a); M and OneBusinessYear in Article 279c(1)(a); OneBusinessYear in Article 279c(1)(b), where MPOR itself follows Article 285(2) to (5). S, E, M and T are to be expressed in years, and OneBusinessYear is one year expressed in business days. These articles name no calendar and no divisor (250, 252, TARGET or another), and they do not endorse calendar days over 365 either. Two choices of K-SACCR follow from this. OneBusinessYear is 250 business days (`BusinessDaysPerYear`) whatever the day count: a model assumption in the unit the text requires, whose value the text does not set. The default day count of S, E, M and T, ACTUAL over 365 on an empty `TABLE`, counts Saturdays, Sundays and holidays: it is the engine's historical default, kept so that dates read as they always have, not a convention the CRR approves. The calendar and the divisor are selectable for that reason: a bank that uses the results for prudential purposes must be able to justify that the convention it applies is the relevant one. A bank's engine reviewed for #721 computes the supervisory duration of Article 279b(1)(a) with S and E in business days over 250, and the floor as 10 business days over 250; to reconcile with such an engine, set `YearConvention` to 250 and choose the `Calendar` (and the table of closing days) that gives the bank's business days. A test case may set `YearConvention` to reproduce a published maturity (#33). The TARGET calendar is defined by rule, not by a yearly list: 1 January, Good Friday, Easter Monday, 1 May, 25 December and 26 December, with Easter by the Anonymous Gregorian algorithm; Saturday and Sunday never count. Range of validity: TARGET opened on 1 January 1999; in 1999 it closed on 1 January, 25 December and 31 December, in 2001 also on 31 December, and Good Friday, Easter Monday, 1 May and 26 December closed it only from 2000, so an interval that touches a year before 1999 is refused under the rule (the reporting date before 1999 is refused with a TARGET calendar; `WEEKENDS` has no first year). The count is `SACCR_BusinessDays`, with the Python reference `tools/business_calendar.py`. Sources: the ECB's list of TARGET closing days, and the Gregorian Easter algorithm of the Computus (checked against a second method, Gauss's rule, for 1999 to 2099); for the business-day convention, the consolidated text of the CRR in force on 2026-11-26 (CELEX 02013R0575-20260626, EUR-Lex), Articles 279a to 279c in English and Italian, checked word for word by the owner on that date against the CRR2 text and its published corrigenda. A bank's own engine may count other days: the calendar is selectable and the table editable so that a national calendar can be entered; results on two day counts are never to be compared without saying which (#721). So every run records its day count: the run summary on Results C4, the result line of `RunSACCR_Silent` and the evidence report give `year_convention`, `calendar` and `holiday_table` (the number of closing days in the table and its fingerprint, when the calendar uses it), and `tools/rsaccr_portfolio.py compare` refuses an evidence file of a run on another day count than the portfolio's. Two cases on 250 business days of the TARGET calendar carry the R package's figures (`rsaccr-portfolio-rs-010-y250-target`, `rsaccr-portfolio-rs-011-y250-target`) |
| Currency | Trade amounts are converted into the reporting currency with the FX table on Params, whose rates the user supplies as the market quotes them, in units of the currency per 1 unit of the reporting currency (EUR/USD 1.16 with a EUR reporting currency; the amount is divided by the rate, #725), or downloads with **Download prices** from the source chosen beside it: the closing price of each pair on the reporting date, or the ECB euro reference rate, crossed through the euro for another reporting currency (#721, #745). The source and the date of the rates are shown beside the button. Rates of different sources differ, and so do the results: two runs whose rates come from different sources have different inputs and are compared only knowing it. So every run records the source as `fx_source` (Results C4, the result line, the evidence): the source and the date while the FX table is as Download prices wrote it, `Manual (edited after <source> download)` once it changed after the download, as Download prices stores the fingerprint of the table it wrote, and `Manual` without a download (#745). A test fixture holds amounts already in its calculation currency, whose rate is set to 1 (#33) |
| Interest-rate aggregation | Under `BCBS` both CRE52.57 formulas are supported, chosen with `IRBucketOffset`: the bucket formula that recognises offsets across maturity buckets, and the sum of absolute bucket values. Under `CRR` only the formula with offsets is supported: Article 280a(3), checked on 2026-10-09, prints no other. Each supported formula needs a value test: the formula with offsets has the published T03; the sum of absolutes has `illustrative-ir-sum-of-absolutes` (#39) (#33) |
| Open treatments | Climatic conditions take 18% (Articles 277a(1)(e)(v), 280e(5)); there is no unrated sub-class, and the user enters CQS3, CQS5 where Article 128 applies, or the step mapped from an internal rating (Article 280c(5)(a)); other risks keep one hedging set per identical primary risk driver (Article 277a(1)(f)); inflation is interest rate, entered as a currency followed by `-INFL` (such as `EUR-INFL`) in its own hedging set (Articles 277(4)(a), 277a(1)); the optional reductions for sold options and sold credit protection (Article 274(5) and (7)) are not applied, which gives an exposure value not lower than with them (equal where they would not bind) and is permitted; several margin agreements in one netting set and one agreement over several netting sets (Articles 274(4), 275(3)) are declared and rejected ([margin-agreement structures](#assumptions-and-scope), #39) (#33) |
| Collateral of the cap and one-way agreements | The cap of a margined netting set uses C = NICA in both regimes, the collateral of the same netting set without a margin agreement (CRE52.2, CRE52.10; CRR Art. 274(3), 275(1), `EBA-QA-2023_6962`). VM held on an unmargined netting set is rejected, because a counterparty that posts VM makes it margined (CRE52.2; CRR Art. 272(7)). VM posted on an unmargined netting set is the one-way agreement in favour of the counterparty: under `BCBS` it stays unmargined and C includes that VM with a negative sign (CRE52.10, footnote 2); under `CRR` it is rejected, because a one-way agreement is a margin agreement (Art. 272(7a)) and the netting set must be entered as margined (#39) |
| Client clearing | The NettingSets column is the bank's role, N, CM or CLIENT; CCP is the bank's trade exposure, as clearing member, to a CCP, with its QCCP status in column R and whether the CCP retains VM without protecting the collateral in column S (#112), and MULTI a multi-level client structure, which is rejected (#359). Every CM, CLIENT and CCP netting set has an INFO line on Checks with its role, floor and rule; a CCP line also states the risk-weight rule, which is not applied. The 5-day MPOR floor applies to CM in both regimes (CRE54.12; CRR Art. 279c(1)) and to CLIENT under `CRR` only; a `BCBS` client keeps the 10-day floor, whether its arrangement qualifies under CRE54.14–.16 (the CCP treatment, 10 days for OTC derivatives, CRE54.8(2); CRE54.16 changes only the risk weight) or not (a bilateral trade, CRE54.17; CRE52.50). Eligibility of the arrangement is the user's to check (#39). The `BCBS` client's 10 days is a conservative interpretation: CRE54.2's footnote applies CRE54.12, which grants five days to the clearing member and does not name the client; the rationale is [decision 1](CLEARING_COVERAGE.md#decisions) of the clearing coverage, which holds every clearing arrangement, CCP rule and gap (#358) |
| MPOR combinations | After margin disputes the engine doubles F + N - 1, which is the `BCBS` rule (CRE52.50(2), CRE52.51(3)) and meets every reading of CRR Art. 285(4)–(5), being higher than the CRR minimum when remargining is not daily. A large or illiquid netting set takes 20 + N - 1 in both regimes: CRR Art. 285(3) and (5) give this; CRE52.51 sets 20 days without saying whether N - 1 is added, and adding it is not lower than either reading (#39). One flag covers both the trade count and illiquidity, so the 20 days also apply where the trade-count floor does not (CRR Art. 285(3)(a), 304(3)(c); CRE54.8(1)): a conservative limitation, kept in v1.0.2 also for CCP netting sets ([decisions 3 and 12](CLEARING_COVERAGE.md#decisions)) |
| Margin-agreement structures | Several margin agreements, or margined and unmargined trades, in one netting set (CRE52.74; CRR Art. 274(4)) and one agreement over several netting sets (CRE52.75; CRR Art. 275(3), 278(2)) are declared in the Margin agreements column as MIXED or SHARED, and the netting set is rejected (#33, #39) |

<a id="support-matrix"></a>

## 🧾 Support matrix

What the release branch calculates (v1.3.5, unreleased; the day counts of
#884, #885 and #892 are new since v1.3.0), what the user must enter in a
supported form, and what is outside it (#33). "Not supported" means nothing is calculated for the case:
it cannot be entered or, where it can be declared, the netting set is
rejected; where neither holds, the row says it cannot be detected. Whether a
supported rule is also validated is in the [traceability](#traceability)
table.

| Area | Item | Status | How it is entered or treated | Reference |
| --- | --- | --- | --- | --- |
| Methods | Full SA-CCR, CRR (default) and Basel CRE52, chosen per netting set | Supported | Regime on Params, override per netting set | [Assumptions](#assumptions-and-scope): sources and scope |
| Methods | Simplified SA-CCR, original exposure method, CCP default-fund exposures, SFTs, CVA, RWA | Not supported | Cannot be entered. Simplified SA-CCR and OEM are planned, per the current [milestones](https://github.com/danielep71/K-SACCR/milestones), in #107 (v1.5.0) and #111 (v1.6.0); SFTs, CVA, RWA and CCP default funds are outside K-SACCR ([roadmap](../../README.md#roadmap)) | [Assumptions](#assumptions-and-scope): scope |
| Asset classes | Interest rate, foreign exchange, credit, equity, commodity | Supported | Asset class IR, FX, CR, EQ, CO | CRR Art. 277; CRE52.72 |
| Asset classes | Other risks | Supported under CRR; rejected under BCBS | Asset class OT; one hedging set per identical primary risk driver | CRR Art. 277(1)(f), 277a(1)(f), 280f |
| Asset classes | Inflation | Supported | IR with risk factor such as `EUR-INFL`, own hedging set per currency | CRR Art. 277(4)(a), 277a(1) |
| Asset classes | Climatic conditions | Supported under CRR | CO sub-class `CLIMATIC`, own hedging set, factor 18% | CRR Art. 277a(1)(e)(v), 280e(5) |
| Instruments | Linear derivatives (swaps, forwards, futures, single-name and index credit derivatives) | Supported | Instrument `Linear`; delta +1 long, -1 short | CRE52.39; CRR Art. 279a(1)(c) |
| Instruments | Options: European, American and Bermudan (the latest exercise date), Asian (the current value of the average) | Supported | Instrument `Option` with price, strike and expiry; CRR lambda for IR and commodity options | CRE52.40; CRR Art. 279a(1)(a); `CRR-RTS` Art. 5 |
| Instruments | Digital options | Not supported, under either regime | There is no digital instrument. Options entered as legs of one economic trade are calculated as an ordinary option combination, not as a digital: the payoff-sized collar of CRR Art. 274(6) is not defined or checked, and the BCBS cap of the effective notional at the payoff divided by the supervisory factor is not applied. Planned in #120 (v1.4.0) | CRR Art. 274(6); CRE52.42 |
| Instruments | CDO tranches and nth-to-default credit derivatives | Supported | Instrument `CDO` with attachment and detachment; nth-to-default as A = (n - 1)/k, D = n/k | CRE52.41; CRR Art. 279a(1)(b) |
| Instruments | Basis and volatility transactions | Supported | Nature `Basis` or `Volatility` with a hedging-set label | CRE52.46–.47; CRR Art. 277a(2), 280 |
| Instruments | Transactions with several material risk drivers | Supported with legs | One row (leg) per risk category, mapped by the user, all with the same Economic trade ID. Exactly one leg is the MtM leg (Y) and carries the trade's market value; every other leg must hold 0, so the value enters V once. Legs in different netting sets are rejected. The engine checks these rules and rejects every leg of a trade that breaks them; the mapping itself is the user's (#38) | CRR Art. 277(3) (mandatory); CRE52.28 (where the supervisor requires it); `CRR-RTS` Articles 1–4, which the user applies and which K-SACCR has not checked |
| Instruments | Option combinations: collars, spreads, straddles, strangles, caps and floors | Supported with legs | One option leg per component, same Economic trade ID, MtM on the MtM leg; a cap or floor as its caplets or floorlets. Legs in the same asset class must all be options: a linear product such as a swap may not be split (#38) | CRR Art. 274(6) (mandatory); CRE52.42(4), CRE52.43, CRE52.1 FAQ3 (decomposition) |
| Instruments | Sold options and sold credit protection | Supported, without the optional reductions | Calculated as ordinary trades; the zero EAD and premium cap are not applied, so the EAD is not lower than with them (it can be equal) | CRR Art. 274(5), (7); CRE52.1 FAQ1–2 |
| Credit factors | Rated single names; quoted IG and SG indices | Supported | Sub-class AAA–CCC under BCBS, CQS1–CQS6 under CRR; a sub-class of the other regime's scale is rejected (`TR-FACTOR-REGIME`, #659). `IG_INDEX`, `SG_INDEX` in both | CRE52.72; CRR Art. 280c(5) |
| Credit factors | Unrated single names | Entered by the user | CQS3, CQS5 where Art. 128 applies, or the mapped step | CRR Art. 280c(5)(a) |
| Credit factors | Unlisted multi-name positions (a basket that is not an index listed on a recognised exchange) | Not supported; cannot be detected | No factor row computes the notional-weighted factor of the constituents, and the `CQS1`–`CQS6` rows carry the single-name correlation of 50% where a multi-name credit reference entity takes 80%. A basket entered with a step or an index row is calculated with the wrong factor or correlation, and the engine cannot tell it from a single name or a listed index: do not relabel a basket as `IG_INDEX` or `SG_INDEX` or round its factor to a credit quality step. A factor-table row with the weighted factor and a correlation of 80%, added after a maintenance unlock of Params, gives a `WHAT-IF` run (#580) | CRR Art. 280c(1)(b), (3), (5)(b)(ii) |
| Netting sets | Unmargined netting set | Supported | Margined = N; collateral in NICA | CRE52.10; CRR Art. 275(1) |
| Netting sets | Margined netting set with VM, NICA, threshold and MTA | Supported | Margined = Y; MPOR from floor, remargining frequency, large or illiquid flag, disputes and override. The remargining frequency is a whole number of business days from 0 to 10,000 (0 is read as daily, with a warning); the MPOR override is a whole number above 0, used only if it is not below the computed MPOR | CRE52.18, .50–.53; CRR Art. 275(2), 279c, 285 |
| Netting sets | Cap of a margined netting set | Supported | Cap with C = NICA in both regimes | CRE52.2, CRE52.10; CRR Art. 274(3), 275(1) |
| Netting sets | One-way margin agreement where only the bank posts VM | Supported under BCBS; entered as margined under CRR | BCBS: Margined = N with the posted VM, included in C. CRR: Margined = Y, with the threshold of the agreement; VM on an unmargined CRR netting set is rejected | CRE52.2, CRE52.10 footnote 2; CRR Art. 272(7a), 275(2) |
| Netting sets | Several margin agreements, or margined and unmargined trades, in one netting set; one agreement over several netting sets | Not supported | Declared as MIXED or SHARED in the Margin agreements column; the netting set is rejected | CRR Art. 274(4), 275(3), 278(2); CRE52.74–.76 |
| Netting sets | Settled-to-market trade in a margined netting set | Not supported | A settled trade needs the unmargined treatment. If every trade of a margined netting set is `STM`, the set is misclassified; if it also holds margined trades, it is a mixed netting set, whose CRE52.74 treatment is not implemented. Either way the netting set is `INVALID: STM requires unmargined treatment; mixed margined/unmargined netting sets are not supported`: a limitation of the engine, not a regulatory prohibition (#360) | Basel FAQ to CRE52.31–.32; CRE52.74; CRR Art. 274(4) |
| Netting sets | Client clearing | Supported with a user declaration | Client clearing role CM applies the 5-business-day MPOR floor in both regimes, CLIENT under CRR only; a BCBS client keeps 10 days. Eligibility is the user's to check. See the [clearing coverage](CLEARING_COVERAGE.md) | CRE54.8, CRE54.12, CRE54.14 to CRE54.17; CRR Art. 279c(1) |
| Netting sets | Clearing member's trade exposure to a CCP | Supported with a user declaration | Client clearing role CCP with QCCP (column R) and CCP retains VM, collateral not protected (column S), both required; a margined set takes the 10-business-day MPOR floor in both regimes, and with retained VM each trade the larger of that MPOR and the lower of one year and its remaining maturity, at least 10 business days. The EAD stays in the regime total and Checks gives the CCP subtotal; the risk weight is stated, not applied. Entered with role N instead, a CCP is calculated as bilateral and cannot be detected. See the [clearing coverage](CLEARING_COVERAGE.md#ccp-trade-exposure-input-contract) | `CRR-CCP` Art. 4(1)(88), 304(3)(b), (d), 306(1); CRE50.3; CRE54.7, CRE54.8, CRE54.41 |
| Netting sets | Multi-level client structures; default-fund contributions to a CCP | Not supported | A multi-level client structure is declared with role MULTI and rejected; entered as CM or CLIENT instead, it cannot be detected. Default-fund contributions cannot be entered; they are outside K-SACCR ([clearing coverage](CLEARING_COVERAGE.md#decisions)) | `CRR-CCP` Art. 305(4), 307–310; CRE54.14(3), CRE54.25–.40 |
| Collateral | Haircuts, eligibility, segregated initial margin | Entered by the user | Amounts after haircuts; segregated collateral posted by the bank excluded from NICA | CRE52.11, .17; CRR Art. 276 |
| Parameters | IR aggregation without offsets across buckets | Supported under BCBS only | `IRBucketOffset` = FALSE; a CRR netting set with IR trades is then INVALID | CRE52.57(5); CRR Art. 280a(3) |
| Parameters | Alpha override per netting set | Supported for what-if runs | Alpha column on NettingSets; any value other than 1.4 makes the run WHAT-IF (#41) | CRE52.1; CRR Art. 274(2) |
| Parameters | Regulatory or what-if run | Supported | Every run is classified: REGULATORY when the Params values, the factor table and the alpha overrides equal the regulatory parameter set below, WHAT-IF otherwise, with each difference listed on Checks (#41) | Parameter set `CRE52-CRR-2026-10-09` |
| Currency and dates | Reporting currency and conversion | Supported | FX table on Params, rates supplied by the user in units of the currency per 1 unit of the reporting currency (#725). The reporting currency must be three letters A-Z (case and surrounding spaces ignored) and its FX rate must be 1, or the run stops | [Assumptions](#assumptions-and-scope): currency |
| Currency and dates | Day count | Supported | ACTUAL days over 366, 365 (default), 364, 360, 252 or 250, or ACTUAL: ACT/ACT ISDA, each calendar year over its own counted days (`YearConvention`, #885), counted on the calendar `TABLE` (every day but those of the table: calendar days while it is empty; the default), `NONE` (every day), `TARGET` (business days of the EUR rule), `TARGET+TABLE`, `WEEKENDS` (Monday to Friday) or `WEEKENDS+TABLE` (#721, #884), on a weekend mask (`WeekendMask`, 96 = Saturday and Sunday by default, #892); 250 business days for floors and MPOR | [Assumptions](#assumptions-and-scope): day count |
| Currency and dates | Date entry | Supported | A date, a number holding a date serial of the 1900 date system, or text in the form yyyy-mm-dd. Other text, such as 30/09/2031, is not read, because its meaning depends on the Windows regional settings: in a trade it rejects the trade, as the reporting date it stops the run. A workbook set to the 1904 date system stops the run (#40) | [Assumptions](#assumptions-and-scope): day count |
| Currency and dates | Trade dates S, E, M and T | Supported | Years from the reporting date: the ACTUAL days after it, up to and including the date, on the `Calendar`, over the days of the year of `YearConvention` (365 calendar days by default). M is the maturity date, or else the end date, or else the option expiry; E is the end date, or else M; S is the start date, or 0 when it is blank or before the reporting date; T is the option expiry. For an option on an interest-rate or credit instrument, S and E are those of the underlying: for a swaption S is the exercise date and E the end of the underlying swap; for a Bermudan swaption S is the earliest allowed exercise date and T the latest; for a cap or floor S is the start of the first period. Such an option without a start date is rejected rather than read as S = 0 (#40). A trade with M on or before the reporting date, an option expiring on or before it and an option expiring after M are rejected; an IR or credit trade needs E after S. The IR maturity buckets by E are: under CRR, up to and including 1 year, over 1 to 5 years, over 5 years; under BCBS, under 1 year, 1 to 5 years, over 5 years. An end date of exactly 1 year is in bucket 1 under CRR and bucket 2 under BCBS (#40, #191) | CRE52.31, CRE52.32 Table 1, CRE52.34, CRE52.42(1)–(2), CRE52.57(3); CRR Art. 279a(1)(a), 279b(1)(a), 279c(1)(a), 280a |
| Currency and dates | Variable notionals and resetting trades | Entered by the user | One notional and one maturity per row, as entered; no schedule is read. Enter the time-weighted average of the remaining notionals of an amortising or accreting IR or credit trade; the notional times the leverage factor of a leveraged swap; the notional times the number of principal exchanges (BCBS) or of remaining payments (CRR). A trade whose exposure is settled and value reset to zero on set dates is declared settled-to-market, below, rather than entered with the next reset date as M (#40, #360) | CRE52.37(2)–(5); CRR Art. 279b(2), 279c(2) |
| Currency and dates | Settled-to-market trades | Supported with a user declaration | Settlement type `STM` declares that the contract settles its outstanding exposure and resets its value to zero on set dates; daily variation margin alone is not `STM`, and whether the contract qualifies is the user's. The trade gives its next reset date, the first after the reporting date and not after the maturity as entered (a reset on the maturity date is accepted); M is then the time to it, floored at 10 business days in the maturity factor, while S, E and T keep their meaning. Blank or N is the ordinary treatment, without a reset date. A reset date on or before the reporting date or after the maturity, a reset date without `STM`, `STM` without one, another code, and legs of one economic trade that differ in settlement type (blank and N alike) or reset date are rejected. See the [input contract](CLEARING_COVERAGE.md#settled-to-market-input-contract) | CRE52.37(5), CRE52.48, Basel FAQ to CRE52.31–.32; CRR Art. 279b(1)(a), 279c(1)(a), 279c(2) |
| Currency and dates | FX pairs and notional | Supported | The risk factor is two different currency codes, such as EUR/USD or EURUSD, and both need an FX rate on Params. The hedging set is the pair in alphabetical order; a pair entered the other way round has its delta sign reversed, so a long USD/EUR forward offsets a long EUR/USD forward of the same notional. The notional is that of one leg, in that leg's currency, which must be one of the pair's: the foreign-currency leg, or, when both legs are foreign, the leg with the larger value in the reporting currency. Choosing the leg is the user's; the engine checks only the currency (#40) | CRE52.35, CRE52.58; CRR Art. 279b(1)(b), 280b |
| Currency and dates | Quote order of FX options | Supported, checked | An FX option must be entered in market quote order, with price and strike quoted in that order: the base currency is the one listed first in EUR, GBP, AUD, NZD, USD, CAD, CHF, JPY (EUR/USD, GBP/USD, USD/JPY, EUR/CHF); a currency not listed comes after the listed ones (USD/SEK), and of two unlisted currencies the alphabetical first is the base (NOK/SEK). An FX option entered the other way round is rejected, because a call on EUR/USD and the economically identical put on USD/EUR give different deltas. The delta is computed on the quote as entered, and its sign is reversed when the market order is not the alphabetical order of the hedging set (USD/JPY in JPY/USD). Linear FX trades may be entered in either order (#40) | CRE52.59 FAQ1 |
| Results | Status of a netting set | Supported | One Results row per input netting set, with a status. `INVALID`: a netting-set-level input error, namely an invalid field on NettingSets (a multi-level client structure shows `INVALID: multi-level client structure, not supported`), a settled-to-market trade in a margined netting set (`INVALID: STM requires unmargined treatment; mixed margined/unmargined netting sets are not supported`), the netting-set ID listed twice, one reference given different sub-classes by two of its trades, or interest-rate trades in a `CRR` netting set while `IRBucketOffset` is FALSE. `INCOMPLETE`: at least one of its trades is rejected. `NO TRADES`: it has no trades. `VALID`: otherwise. The checks run in that order, so a set with both an invalid field and a rejected trade is `INVALID`. `INVALID` and `INCOMPLETE` rows are highlighted in light red. Only a `VALID` netting set has figures. The EAD of an `INVALID` or `INCOMPLETE` set is withheld rather than calculated from part of the portfolio; a `NO TRADES` set has no EAD and is not withheld | #36 |
| Results | Portfolio totals | Supported, one per regime | After the netting-set rows, one row per regime with netting sets: `TOTAL CRR`, then `TOTAL BCBS`. Each sums, over that regime's `VALID` netting sets only, V, C, RC, the add-on of each asset class, the aggregate add-on, PFE and EAD, and shows its regime; every other column stays empty. Its status says what it covers, in the form "6 of 8 netting set(s) VALID; 2 withheld": `VALID` sets of all the regime's sets, then the `INVALID` and `INCOMPLETE` ones. A `NO TRADES` set counts among all the sets but is neither `VALID` nor withheld. There is no total across regimes, because a CRR and a BCBS EAD of the same portfolio are alternatives, not parts. The message box and the silent result line (`total_ead_crr`, `total_ead_bcbs`) follow the same rule. `TOTAL`, `TOTAL CRR` and `TOTAL BCBS` cannot be netting-set IDs | #198 |

<a id="open-decisions"></a>

## ❓ Open decisions

These are deliberately undecided. Each is settled by the owner in an issue and
moved into the tables above; none may be assumed by code or tests meanwhile.

None at present. Settled points are recorded in
[Assumptions and scope](#assumptions-and-scope); those of the clearing work of
v1.0.2 are in the [clearing coverage](CLEARING_COVERAGE.md#decisions).

<a id="regime-differences"></a>

## 🔀 Regime differences

Each confirmed difference between `CRR` and `BCBS` that affects a result gets a
row, with locators in both texts. No difference is asserted until both texts
have been compared for that rule.

| Topic | `CRR` (locator) | `BCBS` (locator) | Effect | Test cases |
| --- | --- | --- | --- | --- |
| Interest-rate aggregation across maturity buckets | Only the formula with offsets (Art. 280a(3)) | The formula with offsets, or the sum of absolute bucket values at the bank's choice (CRE52.57(5)) | `IRBucketOffset` = FALSE is valid only under `BCBS` | `TEST_Invariants` (relation); `illustrative-ir-sum-of-absolutes` (BCBS); `TEST_InputValidation` (`params-ir-sum-of-absolutes-crr`, `params-ir-sum-of-absolutes-bcbs`) |
| Asset classes | Six, with other risks (Art. 277(1)(f), 280f: factor 8%) | Five (CRE52.72) | Other-risk trades are rejected under `BCBS` | T24, T25 (independent, CRR); T26 (illustrative) |
| Commodity hedging sets | Energy, metals, agricultural goods, other commodities and climatic conditions (Art. 277a(1)(e)); climatic conditions take 18% (Art. 280e(5)) | Energy, metals, agricultural and other commodities (CRE52.45, CRE52.70 step 2); CRE52.72 sets the factors by commodity type (electricity, oil/gas, metals, agricultural, other), not the hedging sets | Climatic trades form their own hedging set under `CRR` only | T27 (illustrative) |
| Single-name credit factor | By credit quality step 1–6 (Art. 280c(5), Table 3) | By rating AAA to CCC (CRE52.72) | Same factors on a different scale: CQS 1 = 0.38%, CQS 2 = 0.42%, CQS 3 = 0.54%, CQS 4 = 1.06%, CQS 5 = 1.6%, CQS 6 = 6.0%; AAA and AA = 0.38%, A = 0.42%, BBB = 0.54%, BB = 1.06%, B = 1.6%, CCC = 6.0%. Each regime takes only its own scale: a rating under `CRR` or a step under `BCBS` is rejected (#659) | T28 (independent, CRR); `TEST_InputValidation` (`credit-rating-under-crr`, `credit-step-under-bcbs`) |
| Supervisory delta of interest-rate and commodity options | Shifted by the regulatory lambda (`CRR-RTS` Art. 5) | CRE52.40 | Delta differs when a price or strike is near or below zero | T21 (independent, CRR); T20, T22, T23 (illustrative) |
| Interest-rate maturity bucket 1 | End date > 0 and <= 1 year (Art. 280a(3), Table 2) | Less than one year (CRE52.57(3)) | An end date of exactly 1 year is in bucket 1 under `CRR` and bucket 2 under `BCBS`; bucket 2 includes exactly 5 years in both (#191) | `TEST_InputValidation` (`ir-bucket-boundaries-crr`, `ir-bucket-boundaries-bcbs`; the add-on effect in `ir-bucket-offset-crr`, `ir-bucket-offset-bcbs`) |
| MPOR floor of a client facing its clearing member | 5 business days: the client, like the clearing member, replaces the 10-day minimum of Art. 285(2)(b) with five business days (Art. 279c(1)(b)) | 10 business days: if the conditions of CRE54.15 are met, the client takes the clearing member's treatment towards a CCP (CRE54.14), whose minimum MPOR for OTC derivatives is 10 days (CRE54.8(2)); CRE54.16 changes only the risk weight, to 4%, when just the protection against a joint default is missing; if CRE54.14–.16 are not met, the exposure is a bilateral trade (CRE54.17) under CRE52.50. The 5-day floor of CRE54.12 is for the clearing member facing its client | A margined netting set with Client clearing role CLIENT has a lower MPOR, and so a lower maturity factor, under `CRR`; CM takes 5 days in both regimes | Fixture `illustrative-clearing-client-listed` (MPOR 9 under `CRR`, 14 under `BCBS`); `TEST_InputValidation` (`netting-set-clearing-client-crr`, `netting-set-clearing-client-bcbs`; CM in `netting-set-clearing-member-crr`, `netting-set-clearing-member-bcbs`) |
| Variation margin posted under a one-way margin agreement (the bank posts, the counterparty does not) | A one-way margin agreement is a margin agreement (Art. 272(7), (7a)), so the netting set is margined (Art. 275(2)); entered as unmargined with VM posted, it is rejected | The netting set is unmargined (CRE52.2) and C includes the posted VM with a negative sign (CRE52.10, footnote 2) | An unmargined netting set with posted VM is `INVALID` under `CRR` and `VALID` under `BCBS`, where the posted VM raises RC | `TEST_InputValidation` (`netting-set-unmargined-vm-posted-crr`, `netting-set-unmargined-vm-posted-bcbs`) |

The cap of a margined netting set is not recorded as a difference. Both texts
cap the EAD at that of the same netting set without margin (CRR Art. 274(3);
CRE52.2), and both define the unmargined collateral without variation margin:
CRR Art. 275(1) uses NICA (`EBA-QA-2023_6962`), and CRE52.10 uses the net
collateral of the NICA methodology in CRE52.17, adding posted variation margin
with a negative sign only for a one-way margin agreement where the bank alone
posts (CRE52.10, footnote 2), which CRE52.2 treats as unmargined. The
engine's cap uses NICA in both regimes (#39).

<a id="parameters"></a>

## 🔢 Supervisory parameters

Values checked on 2026-10-09 against the consolidated CRR of 26.06.2026,
`CRR-RTS` Article 5 and the CRE52.72 table; each matches the template's Params
sheet, except the CCP MPOR floor, a constant in `CORE_Config`. Rows marked
`CRR` are as printed in the CRR; rows marked `BCBS` are the CRE52.72 values,
which equal the CRR values wherever both texts give one.

| Parameter | Value | Regime | Source locator | Used by |
| --- | --- | --- | --- | --- |
| Alpha | 1.4 | CRR | Art. 274(2) | `Alpha` |
| Multiplier floor | 5% | CRR | Art. 278(3) | `MultiplierFloor` |
| Supervisory discount rate R | 5% | CRR | Art. 279b(1)(a) | `SACCR_SupervisoryDuration` |
| Business days per year (OneBusinessYear) | 250, the [day-count convention](#assumptions-and-scope) | CRR | Art. 279c(1); CRE52.49, CRE52.53 | `BusinessDaysPerYear` |
| Supervisory duration floor | 10 / OneBusinessYear | CRR | Art. 279b(1)(a) | `SDFloorBD` |
| Maturity floor, unmargined | 10 / OneBusinessYear | CRR | Art. 279c(1)(a) | `MinMaturityBD` |
| Maturity factor, margined | 3/2 x sqrt(MPOR / OneBusinessYear) | CRR | Art. 279c(1)(b) | `SACCR_MaturityFactor` |
| MPOR floor | 10 business days; 5 for transactions between a client and a clearing member | CRR | Art. 285(2)(b); Art. 279c(1)(b) | `MPORFloorBilateral`, `MPORFloorCleared` |
| MPOR floor, over 5 000 trades or illiquid collateral or a hard-to-replace OTC derivative | 20 business days | CRR | Art. 285(3) | `MPORFloorLarge` |
| MPOR floor of a clearing member's trade exposure to a CCP | 10 business days | CRR | `CRR-CCP` Art. 304(3)(b); CRE54.8(2) | Constant `MPOR_CCP_BD` in `CORE_Config` |
| MPOR with margin disputes | at least double | CRR | Art. 285(4) | `CORE_Engine.LoadNettingSets` |
| MPOR with remargining every N days | F + N - 1 | CRR | Art. 285(5) | `CORE_Engine.LoadNettingSets` |
| Hedging-set coefficient | 1; 5 for volatility; 0.5 for basis | CRR | Art. 280 | `VolatilityFactor`, `BasisFactor` |
| Interest rate: factor; option volatility | 0.5%; 50% | CRR | Art. 280a(2); `CRR-RTS` Art. 5(3) | Params row `IR` |
| Interest rate: buckets; correlations | <= 1, 1 to 5, > 5 years; correlations 0.7, 0.7, 0.3 (cross terms 1.4, 1.4, 0.6) | CRR | Art. 280a(3), Table 2 | `IRCorrBucket12`, `IRCorrBucket23`, `IRCorrBucket13` |
| Foreign exchange: factor; option volatility | 4%; 15% | CRR | Art. 280b(2); Art. 279a Table 1 | Params row `FX` |
| Credit, single name: factor by credit quality step 1 to 6 | 0.38%, 0.42%, 0.54%, 1.06%, 1.6%, 6.0% | CRR | Art. 280c(5), Table 3 | Params rows `CR_CQS1` to `CR_CQS6` |
| Credit, unrated single name | 0.54% under the standardised approach, 1.6% where Art. 128 applies; IRB banks map the internal rating | CRR | Art. 280c(5)(a) | Entered as `CQS3`, `CQS5` or the mapped step |
| Credit, quoted index: factor | 0.38% investment grade; 1.06% non-investment grade | CRR | Art. 280c(5), Table 4 | Params rows `CR_IG_INDEX`, `CR_SG_INDEX` |
| Credit: correlation; option volatility | 50% single name, 80% index; 100% single name, 80% index | CRR | Art. 280c(3); Art. 279a Table 1 | Params credit rows |
| Equity: factor; correlation; option volatility | 32%, 50%, 120% single name; 20%, 80%, 75% index | CRR | Art. 280d(3)–(4); Art. 279a Table 1 | Params rows `EQ_SINGLE`, `EQ_INDEX` |
| Commodity: factor | 18%; 40% for electricity | CRR | Art. 280e(5) | Params `CO_` rows |
| Commodity, climatic conditions: factor | 18% (a commodity hedging set other than electricity) | CRR | Art. 277a(1)(e)(v); Art. 280e(5) | Params row `CO_CLIMATIC` |
| Commodity: correlation; option volatility | 40%; 70%, 150% for electricity | CRR | Art. 280e(4); `CRR-RTS` Art. 5(3) | Params `CO_` rows |
| Other risks: factor; option volatility | 8%; 150% | CRR | Art. 280f(2); Art. 279a Table 1 | Params row `OT` |
| Lambda thresholds | 0.10% for interest rate; 0.1 for commodity | CRR | `CRR-RTS` Art. 5(2) | `LambdaThresholdIR`, `LambdaThresholdCO` |
| Interest rate: factor; option volatility | 0.50%; 50% | BCBS | CRE52.72 | Params row `IR` |
| Foreign exchange: factor; option volatility | 4.0%; 15% | BCBS | CRE52.72 | Params row `FX` |
| Credit, single name by rating AAA, AA, A, BBB, BB, B, CCC | 0.38%, 0.38%, 0.42%, 0.54%, 1.06%, 1.6%, 6.0%; correlation 50%; volatility 100% | BCBS | CRE52.72 | Params rows `CR_AAA` to `CR_CCC` |
| Credit, index IG, SG | 0.38%, 1.06%; correlation 80%; volatility 80% | BCBS | CRE52.72 | Params rows `CR_IG_INDEX`, `CR_SG_INDEX` |
| Equity, single name; index | 32%, correlation 50%, volatility 120%; 20%, 80%, 75% | BCBS | CRE52.72 | Params rows `EQ_SINGLE`, `EQ_INDEX` |
| Commodity: electricity; oil/gas, metals, agricultural, other | 40%; 18%; correlation 40%; volatility 150%; 70% | BCBS | CRE52.72 | Params `CO_` rows |

These values are the regulatory parameter set `CRE52-CRR-2026-10-09`
(`CORE_Config.REF_SET_ID`), built into the engine with the Basel and CRR
factor rows of the template (#41). Every run compares the numeric parameters
on Params, every factor-table row and each netting set's alpha override with
it. When all are equal the run is `REGULATORY`: the run summary on Results C4
and the message box name the set, and the result line gives
`run_class=REGULATORY`; any difference makes it `WHAT-IF`, and each
difference is a warning starting "What-if:" on Checks. `YearConvention` (the days of the year, 360 in CRE99 example 3) and
`Calendar` (#721), which are settings of the run like the reporting date, and
`DaycountConvention` and `IRBucketOffset` (the
bank's option under CRE52.57(5), rejected under CRR) do not change the class.
The reporting currency's FX rate must be 1. **Restore parameters** on the
K-SACCR tab writes this set back to Params, the conventions with it as
`ACTUAL` and TRUE; it leaves the day-count convention and the calendar as
they are (#357, #721).

How the points found in the CRR text are handled (#33):

- Article 280a prints only the formula with offsets across maturity buckets.
  With `IRBucketOffset` = FALSE, a `CRR` netting set with interest-rate trades
  is `INVALID` and its EAD withheld; `BCBS` netting sets may use either
  formula.
- Inflation trades are entered as `EUR-INFL` and similar, each in its own
  hedging set.
- The optional reductions of Article 274(5) and (7) are not applied
  ([open treatments](#assumptions-and-scope)). As printed, Article 274(5) allows a
  zero exposure value only for a netting set that consists solely of sold
  options, whose current market value is negative at all times, whose
  premiums were all received upfront, and that is not subject to a margin
  agreement. Article 274(7) allows a credit derivative long the underlying
  (protection sold) to be capped at the outstanding unpaid premium only if it
  is its own netting set, not subject to a margin agreement. CRE52.1 FAQ1 and
  FAQ2 give the Basel counterparts for options and protection outside netting
  and margin agreements. Implementing either would need these conditions as
  inputs.
- Article 274(4) and 275(3) are declared as MIXED or SHARED in the Margin
  agreements column, and the netting set is rejected (#39).
- Article 280c(5)(b)(ii) (an unlisted multi-name credit position takes the
  notional-weighted factor of its constituents) is not supported. That factor
  need not equal any credit quality step or quoted-index factor, and such a
  position is a multi-name credit reference entity, with a correlation of 80%
  (Art. 280c(1)(b), (3)), while the `CQS1`–`CQS6` rows carry the single-name
  50%. Entering a step or `IG_INDEX`/`SG_INDEX` for a basket gives a wrong
  add-on in a run still classified `REGULATORY`. The only workaround is a
  factor-table row with the weighted factor and a correlation of 80%, added
  after a maintenance unlock of Params; the run is then `WHAT-IF` (#580).

<a id="traceability"></a>

## 🔗 Traceability

One row per implemented rule. Rule IDs are the regime identifier and the
article or paragraph, for example `CRR.275.1` or `CRE52.<paragraph>`; `CRE52` alone
marks a paragraph not yet located. A rule shared by
both regimes lists both IDs.

Article numbers were checked against the CRR on 2026-10-09. CRE52 paragraph
numbers were checked against the CRE52 contents for EAD and alpha (.1), the cap
(.2), RC (.10, .18), PFE (.20), the multiplier (.22–.23), the aggregate add-on
(.25), supervisory duration (.34), adjusted notional (.35, .36), delta (.39,
.40, .41), basis and volatility (.46, .47, .73), maturity factor (.48–.49,
.52–.53), MPOR (.50, .51), interest rate (.56, .57), FX (.58, .59), credit
(.60, .61, .64), equity (.65, .66, .68), commodity (.69, .70) and the
parameters (.72).
CRE52.64 concerns the single credit hedging set and CRE52.68 the equity
supervisory factors; CRE52.65 and CRE52.69 introduce the equity and commodity
offsets.
Test IDs `T01`–`T28` are listed in
[`tests/README.md`](../../tests/README.md#ported-prototype-catalogue). Status
uses five terms:

- **Validated**: a `published` or `independent` output whose rule is this one
  passes in Excel for that regime; "validated by an independent
  implementation" names the second. Only these count for the
  [completeness policy](TEST_CASES.md#completeness-policy).
- **Validated by production reconciliation**: a recorded
  [production reconciliation](TEST_CASES.md#production-reconciliation)
  exercises the rule for that regime and explains every difference on it.
  Counted for the completeness policy.
- **Exercised**: no `published` or `independent` output names the rule, but
  such a value that passes depends on it, so an error in it would very
  probably fail that value; "exercised by an independent implementation"
  names the second. Not counted as validated.
- **Not validated**: implemented; any cases are illustrative.
- **Not implemented**: listed below the table.

| Rule ID | Requirement | VBA procedure | Test cases | Status |
| --- | --- | --- | --- | --- |
| `CRE52.1`, `CRR.274.2` | EAD = alpha x (RC + PFE), alpha 1.4 | `CORE_Engine.ComputeNettingSets` | Published: T04, T06, T07, T10, T14. Relations: `TEST_Invariants`. Independent (CRR): T15, T19, T25, `rsaccr-portfolio-*` | BCBS validated; CRR validated by an independent implementation (`rsaccr-portfolio-*`, #100) and by production reconciliation (#667) |
| `CRE52.2`, `CRR.274.3` | EAD of a margined netting set capped at its unmargined EAD; the cap uses C = NICA in both regimes (CRE52.10; `EBA-QA-2023_6962`) | `CORE_Engine.ComputeNettingSets` | Illustrative: T16, T17, T18 (the CRR cap flag) and the `cap_applied` output of `illustrative-posted-vm-cap.bcbs`. Independent (CRR): T15, where the cap does not bind. Relations: `TEST_Invariants` | Not validated: no published example makes the cap bind; the production reconciliation of #667 does not cover it, because the comparison engine does not apply the cap; the R package's own cap ignores NICA, so its agreement on the binding cap is not independent ([rules with no external source](#rules-with-no-external-source)) |
| `CRE52.10`, `CRR.275.1` | RC of an unmargined netting set = max(V - C, 0); under BCBS, C includes VM posted under a one-way agreement (CRE52.10 footnote 2); VM held, or VM posted under CRR, is rejected | `SACCR_ReplacementCost`, `CORE_Engine.LoadNettingSets`, `CORE_Engine.ComputeNettingSets` | Published: T08. Illustrative: `illustrative-ir-swap-unmargined`, `TEST_InputValidation` (one-way agreement). Independent (CRR): `rsaccr-portfolio-*` | BCBS validated; CRR validated by an independent implementation (`rsaccr-portfolio-*`, #100) and by production reconciliation (#667) |
| `CRE52.18`, `CRR.275.2` | RC of a margined netting set = max(V - C, TH + MTA - NICA, 0) | `SACCR_ReplacementCost`, `CORE_Engine.ComputeNettingSets` | Published EAD T14 (Example 5). Independent (CRR): `rsaccr-portfolio-*`; FormulaTest row 21 (`TEST_Formulas`) | BCBS exercised; CRR validated by an independent implementation (`rsaccr-portfolio-*`, #100), with threshold, MTA and NICA, and by production reconciliation (#667) |
| `CRE52.20`, `CRR.278.1` | PFE = multiplier x aggregate add-on | `CORE_Engine.ComputeNettingSets` | Published EADs T04, T06, T07, T10, T14. Relations: `TEST_Invariants`. Independent (CRR): `rsaccr-portfolio-*` | BCBS exercised; CRR validated by an independent implementation (`rsaccr-portfolio-*`, #100) and by production reconciliation (#667) |
| `CRE52.23`, `CRR.278.3` | Multiplier, floor 5% | `SACCR_Multiplier`, `CORE_Engine.ComputeNettingSets` | Published: T05, T13. Relations: `TEST_Invariants`. Independent (CRR): `rsaccr-portfolio-*`; FormulaTest rows 19 and 20 (`TEST_Formulas`) | BCBS validated; CRR validated by an independent implementation (`rsaccr-portfolio-*`, #100) with net collateral held, and by production reconciliation (#667) |
| `CRE52.25`, `CRR.278.1` | Aggregate add-on = sum of the asset-class add-ons; under CRR only the risk categories to which at least one trade of the netting set is mapped | `CORE_Engine.ComputeNettingSets` | Published: T09, T12. Relations: `TEST_Invariants`. Independent (CRR): `rsaccr-portfolio-*` | BCBS validated; CRR validated by an independent implementation (`rsaccr-portfolio-*`, #100) and by production reconciliation (#667) |
| `CRE52.34`, `CRR.279b` | Supervisory duration, floored at 10 business days, and adjusted notional of interest-rate and credit trades | `SACCR_SupervisoryDuration`, `CORE_Engine.ProcessTrades` | Published: T01. Independent (CRR): `rsaccr-portfolio-*`; FormulaTest rows 7 and 8 (`TEST_Formulas`; the floor, row 9, has no external value) | BCBS validated; CRR exercised by an independent implementation (`rsaccr-portfolio-*`, #100), with forward-starting trades, and validated by production reconciliation (#667) |
| `CRE52.40`, `CRR.279a` | Supervisory delta of options | `SACCR_OptionDelta`, `CORE_Engine.ProcessTrades` | Published: T02. Independent (CRR): `rsaccr-portfolio-*`; FormulaTest rows 13, 14, 22 and 23 (`TEST_Formulas`) | BCBS validated; CRR exercised by an independent implementation (`rsaccr-portfolio-*`, #100) for interest-rate and equity options, and validated by production reconciliation (#667) |
| `CRR-RTS.5` | CRR lambda shift for interest-rate and commodity options with negative or low prices | `SACCR_LambdaCRR`, `CORE_Engine.ProcessTrades` | Independent (CRR): T21; FormulaTest rows 24 and 25 (`TEST_Formulas`), through the delta. Illustrative: T20, T23; T22 (rejected under BCBS) | CRR validated by an independent implementation for an interest-rate option whose price and strike have opposite signs (T21, #100) and by production reconciliation for interest-rate options (#667); the shift of a positive price below the threshold and commodity options not validated ([rules with no external source](#rules-with-no-external-source)) |
| `CRE52.41` | Supervisory delta of CDO tranches | `SACCR_CDODelta`, `CORE_Engine.ProcessTrades` | `TEST_Harness` (input domain only). Independent: FormulaTest row 16 (`TEST_Formulas`, #100) | The formula validated by an independent implementation for a tranche bought; no case runs a CDO tranche through the engine |
| `CRE52.46`, `CRE52.73`, `CRR.277a`, `CRR.280` | Basis transactions: own hedging set per basis, factor x 0.5 | `CORE_Engine.ProcessTrades` | `TEST_Aggregation` (relation: a basis swap adds half a standard swap's add-on) | Not validated |
| `CRE52.47`, `CRE52.73`, `CRR.277a`, `CRR.280` | Volatility transactions: own hedging sets built as in CRE52.45, factor x 5 | `CORE_Engine.ProcessTrades` | Relations only: `TEST_Invariants` on the demo portfolio (trade B09); no value test | Not validated |
| `CRE52.48`, `CRE52.49`, `CRR.279c` | Maturity factor of an unmargined trade, sqrt(min(M, 1)), M floored at 10 business days | `SACCR_MaturityFactor`, `CORE_Engine.ProcessTrades` | Published EAD T07 (9-month trade). Illustrative: `illustrative-settled-to-market-daily` (M at the floor) and `illustrative-settled-to-market-periodic`. Independent (CRR): `rsaccr-portfolio-*`; FormulaTest row 10 (`TEST_Formulas`; the floor, row 11, has no external value) | BCBS exercised; CRR exercised by an independent implementation (`rsaccr-portfolio-*`, #100) and validated by production reconciliation (#667) |
| `CRE52.37`, `CRR.279c` | Remaining maturity of a settled-to-market trade: the time to the next reset date, with S, E and T unchanged; the reset date's checks | `CORE_Engine.ReadTradeSettlement`, `CORE_Engine.CheckEconomicTrades` | Illustrative: `illustrative-settled-to-market-daily`, `illustrative-settled-to-market-periodic`; `TEST_InputValidation` (`stm-*`, `settlement-*`, `legs-settlement-*`, `legs-reset-differ`, `separate-trades-settlement-differ`) | Not validated |
| `CRE52.50`, `CRE52.52`, `CRE52.53`, `CRR.279c`, `CRR.285` | MPOR floor F plus the remargining period N less one: F is 10 business days for a bilateral netting set and 5 for client clearing: the clearing member facing its client in both regimes (CRE54.12, `CRR.279c.1`), the client facing its clearing member under CRR only, a BCBS client keeping 10 (CRE54.8, CRE54.14); maturity factor of a margined netting set, 1.5 x sqrt(MPOR / 250) | `CORE_Engine.LoadNettingSets`, `SACCR_MaturityFactor` | Published: T11 (weekly remargining, 14 days); EAD T14. Independent: FormulaTest row 12 (`TEST_Formulas`). Illustrative: `TEST_InputValidation` (MPOR of each clearing role, also with a large flag, disputes and an override), `illustrative-clearing-member-listed`, `illustrative-clearing-client-listed`. Independent (CRR): `rsaccr-portfolio-*` | BCBS validated (MPOR with remargining), exercised (maturity factor); CRR exercised by an independent implementation for remargining every 1 and 5 business days (`rsaccr-portfolio-*`, #100) and validated by production reconciliation for daily remargining (#667) |
| `CRE52.51`, `CRR.285` | MPOR exceptions: 20 business days for over 5,000 trades or illiquid collateral or a hard-to-replace derivative; the floor doubled after margin disputes | `CORE_Engine.LoadNettingSets` | Illustrative: `TEST_InputValidation` (disputes, 28 days, and a large netting set, 24 days, with weekly remargining; the warning for more than 5,000 trades with the flag N) | CRR validated by production reconciliation for the 20-business-day floor of a netting set flagged large (#667); otherwise not validated. The engine doubles F + N - 1 after disputes. Under BCBS this is the text: the floor for non-daily remargining is nine business days plus N (CRE52.50), and CRE52.51(3) doubles that floor. Under CRR, Art. 285(4) doubles F and Art. 285(5) adds N - 1 to F, so the engine's MPOR is higher than the CRR text requires when remargining is not daily. A large or illiquid set takes 20 + N - 1 in both regimes. Both are recorded under [MPOR combinations](#assumptions-and-scope). The flag is the user's: the 20-day floor follows from the trade count in the previous quarter, which the workbook does not see, so a margined netting set of more than 5,000 trades with the flag N gives a warning |
| `CRE54.8`, `CRR.304.3` | Trade exposure to a CCP (Client clearing role CCP): MPOR floor of 10 business days plus N - 1, doubled after disputes, 20 with the large or illiquid flag; where the CCP retains VM and the collateral is not protected, each trade's horizon is the larger of the MPOR and min(250, M x 250) business days, at least 10, in its own margined maturity factor; QCCP and retained VM required for role CCP and blank otherwise; the risk-weight rule (CRE54.7, CRE54.41; `CRR.306.1`) stated on Checks, not applied, and a CCP EAD subtotal per regime | `CORE_Engine.LoadNettingSets`, `CORE_Engine.UseTrade`, `CORE_Engine.ComputeNettingSets` | Illustrative: `illustrative-ccp-trade-exposure` (CRR and BCBS), `illustrative-ccp-retained-vm` (CRR and BCBS; horizons under 10 business days, between the MPOR and a year, and over a year), `illustrative-ccp-non-qualifying`, values from `tests/derivations/ccp_trade_exposure.py`; `TEST_InputValidation` (`netting-set-ccp-*`, required and misplaced flags, MPOR with weekly remargining, disputes, the large flag and overrides, INFO lines and subtotal) | Not validated: no published case |
| `CRE52.57`, `CRR.280a` | Interest rate: hedging set per currency (CRE52.57(2)), maturity buckets (.57(3)), bucket formula or, under `BCBS` only, sum of absolutes (.57(5)) | `CORE_Engine.ProcessTrades`, `SACCR_IREffectiveNotional`, `CORE_Engine.ComputeHedgingSets` | Published: T03. Illustrative: `illustrative-ir-sum-of-absolutes` (sum of absolutes). Relations: `TEST_Invariants`, `TEST_Aggregation`. Independent (CRR): `rsaccr-portfolio-*` | BCBS validated (formula with offsets); sum of absolutes not validated; CRR validated by an independent implementation in four currencies and the 1–5 and over-5-year buckets (`rsaccr-portfolio-*`, #100) and by production reconciliation (#667) |
| `CRE52.58`, `CRE52.59`, `CRR.280b` | Foreign exchange: hedging set per currency pair, add-on = factor x abs(effective notional) | `CORE_Engine.ProcessTrades`, `CORE_Engine.ComputeHedgingSets` | Illustrative: `TEST_InputValidation` (legs-two-risk-categories, FX add-on 400). Independent (CRR): `rsaccr-portfolio-*` | BCBS not validated; CRR validated by an independent implementation (`rsaccr-portfolio-*`, #100), with a pair entered in reverse order, and by production reconciliation (#667) |
| `CRE52.60`, `CRE52.61`, `CRE52.64`, `CRR.280c` | Credit: entity buckets, single-factor aggregation, factor by rating (BCBS) or credit quality step (CRR) | `CORE_Engine.ProcessTrades`, `CORE_Engine.ComputeHedgingSets` (the worksheet function `SACCR_FactorAggregation` implements the same formula) | Published EAD T06. Relations: `TEST_Aggregation`. Independent (CRR): T28, `rsaccr-portfolio-*` | BCBS exercised; CRR validated by an independent implementation for credit quality steps 1 to 6 and investment-grade and speculative-grade indices (`rsaccr-portfolio-*`, #100) |
| `CRE52.65`, `CRE52.66`, `CRE52.68`, `CRR.280d` | Equity: entity buckets, single-factor aggregation | `CORE_Engine.ProcessTrades`, `CORE_Engine.ComputeHedgingSets` (the worksheet function `SACCR_FactorAggregation` implements the same formula) | Illustrative: `TEST_InputValidation` (legs-two-risk-categories, equity add-on 3,200). Independent (CRR): `rsaccr-portfolio-*` | BCBS not validated; CRR validated by an independent implementation (`rsaccr-portfolio-*`, #100) for single names and indices, and by production reconciliation (#667) |
| `CRE52.69`, `CRE52.70`, `CRR.280e` | Commodity: hedging sets energy, metals, agricultural and other, commodity-type buckets, single-factor aggregation | `CORE_Engine.ProcessTrades`, `CORE_Engine.ComputeHedgingSets` (the worksheet function `SACCR_FactorAggregation` implements the same formula) | Published EADs T07, T12. Independent (CRR): `rsaccr-portfolio-*` | BCBS exercised; CRR validated by an independent implementation for the energy, metals, agricultural and other hedging sets with positions of one sign (`rsaccr-portfolio-*`, #100); the offset between positions of opposite sign is not validated, because the implementation drops it |
| `CRR.277a`, `CRR.280e` | CRR climatic-conditions commodity hedging set, factor 18% | `CORE_Engine.ProcessTrades` | Illustrative: T27 | Not validated. The 18% factor was checked against Art. 280e(5) on 2026-10-09; that is a source check, not a numerical validation |
| `CRR.277.1`, `CRR.280f` | CRR other-risks asset class, factor 8%; rejected under BCBS | `CORE_Engine.ProcessTrades`, `CORE_Engine.ComputeHedgingSets` | Illustrative: T26. Independent (CRR): T24, T25, `rsaccr-portfolio-*` | CRR validated by an independent implementation (`rsaccr-portfolio-*`, #100) |
| `CRE52.72` | Supervisory factors, correlations and option volatilities on Params | `CORE_Engine.LoadSFTable` | Published values T01–T14, for the factors their trades use. Independent (CRR): `rsaccr-portfolio-*` | BCBS exercised for those factors; CRR exercised by an independent implementation for the interest-rate, FX, credit, equity, commodity (except electricity and climatic) and other-risks factors (`rsaccr-portfolio-*`, #100) and validated by production reconciliation for the interest-rate, FX and equity factors (#667) |

Not implemented, as recorded on the template's Basel_vs_CRR sheet; where the
sheet says so, the user enters such trades in a form the engine supports:
several margin agreements in one netting set (CRE52.74, `CRR.274.4`) and one margin agreement covering several netting sets
(`CRR.275.3`, `CRR.278.2`), which the user declares so that the netting set is
rejected; the special treatment of sold options and sold credit
protection (`CRR.274.5`, `CRR.274.7`); automatic decomposition of option
combinations (`CRR.274.6`) and automated mapping of risk drivers
(`CRR.277.2`, `CRR.277.3`), both of which the user enters as legs of one
economic trade (#38);
simplified SA-CCR (`CRR.281`) and the original exposure method (`CRR.282`).
Collateral is an input after haircuts, and trade amounts are converted with
the FX table on Params ([currency](#assumptions-and-scope)); neither is
validated.

A rule is **validated** only when at least one case with a `published` or
`independent` reference passes for it in each regime it claims, or when a
recorded production reconciliation validates it for that regime; see the
[completeness policy](TEST_CASES.md#completeness-policy). Illustrative cases
never count.

<a id="independent-validation"></a>

## 🧪 Independent validation: coverage and limits

Issue #100 asked for independent values beyond the published CRE99 examples.
This section records what the registered external implementation,
`IMPL-R-SACCR`, now covers, the rules no external source covers, and the
implementation examined and not registered. Its figures were obtained on
2026-11-23 with R 4.3.3, `SACCR` 3.4 and `Trading` 3.2.

<a id="independent-values-of-the-formulatest-checks"></a>

### Independent values of the FormulaTest checks

The FormulaTest sheet has 22 checks of the worksheet functions. Their Expected
column is an Excel formula of the same reading as the code, so it validates
nothing by itself (#163). `tools/rsaccr_formulas.R` computes, with the
package's own trade classes, the value of every check the package can
compute. The case `formula-test.independent` of `TEST_Formulas` calls the
worksheet function on the row's inputs and compares it with that value, to
within 1E-12 (1E-15 for the normal distribution in the tail).

| Row | Check | Package value | Not covered because |
| --- | --- | --- | --- |
| 7, 8 | Supervisory duration | `CalcSupervDuration` | |
| 9 | Supervisory duration at the floor of 10 business days | | The package has no floor on the supervisory duration |
| 10 | Unmargined maturity factor, M = 0.75 | `CalcMaturityFactor` | |
| 11 | Unmargined maturity factor at the floor | | The package floors the factor at 10/252, not M at 10 business days: for M = 3 days it gives 0.0907, the rule 0.2 |
| 12 | Margined maturity factor, MPOR 10 business days | `CSA$CalcMF` | |
| 13, 14 | Supervisory delta, bought put and sold call | `CalcSupervDelta` | |
| 15 | Delta with an entered lambda of 1% | | The package computes its own lambda and takes no entered one |
| 16 | CDO tranche delta | `CDOTranche$CalcSupervDelta` | |
| 17, 18 | IR effective notional and single-factor aggregation | | The package computes them inside its add-on, with no function for given inputs. Their inputs are those of CRE99 examples 1 and 2, whose published add-ons the package reproduces (`tools/rsaccr_crosscheck.py`) |
| 19, 20 | Multiplier | `CalcPFE` | |
| 21 | Margined replacement cost | `CalcRC` | |
| 22, 23 | Standard normal distribution | `pnorm`, which the package's deltas use | |
| 24, 25 | CRR lambda for interest rates, P = −0.2% with K = 0.1%, and P = 2% with K = 3% | Checked through the delta it shifts, a bought call with T = 2 and volatility 50%: the package's delta and `SACCR_OptionDelta` with `SACCR_LambdaCRR` | |
| 26 | CRR lambda for interest rates, P = 0.05% with K = 1% | | The package shifts only when P and K have opposite signs; the rule (`CRR-RTS` Art. 5(2)) also shifts when the lower of the two is below the threshold of 0.1%, here by 0.05% |
| 27, 28 | CRR lambda for commodities | | The package has no commodity option |

The catalogue values the package reproduces at full precision are recorded as
`independent` in their cases: T15, T19, T21, T24, T25 and T28
([tests](../../tests/README.md#ported-prototype-catalogue)).

<a id="rules-with-no-external-source"></a>

### Rules with no external source

No registered source gives an independent value for the following rules.
Their cases stay `illustrative`, and the [traceability](#traceability) table
does not count them as validated.

- **The CRR lambda shift** beyond a price and strike of opposite signs: a
  positive price or strike below the threshold (row 26, T20 itself) and
  commodity options (T23, rows 27 and 28).
- **The climatic-conditions commodity hedging set** of the CRR (T27): the
  case checks the hedging set, which the package does not report; the package
  runs the fixture, but the case has no figure to compare it with.
- **The cap of a margined netting set** where it binds, under both regimes
  (T16, T17, T18), and the basis of the CRR cap: the package's own cap
  ignores NICA, so `tools/rsaccr_run.R` rebuilds the cap on the engine's rule
  (C = NICA, `EBA-QA-2023_6962`), and the agreement is not independent.
- **Variation margin posted by the bank**, including the one-way margin
  agreement under BCBS, where it enters C of an unmargined netting set
  (CRE52.10, footnote 2; `TEST_InputValidation`): the package's multiplier
  uses min(V − C, V), so posted collateral does not raise it, and the package
  follows CRR2.
- **The offset of commodity positions of opposite sign**, which the package
  drops (#352).
- **Every rule under BCBS** except those the published CRE99 examples
  exercise: the package follows CRR2, and the sum of absolutes of
  CRE52.57(5) (`illustrative-ir-sum-of-absolutes`) has no counterpart in it.
- **Clearing roles, MPOR floors and overrides, settled-to-market trades** and
  the CCP rules: the package's MPOR is 10 + N − 1 business days only; their
  values come from the derivations in `tests/derivations/`.

<a id="implementations-examined-and-not-registered"></a>

### Implementations examined and not registered

**Open Source Risk Engine (ORE) 1.8.17** (OpenSourceRisk/Engine, published
September 2026; PyPI `open-source-risk-engine` 1.8.17) has an SA-CCR analytic
under BCBS. It was examined on 2026-11-23 as a second source for BCBS and not
registered. On an unmargined portfolio of its own example market
(`tools/ore_saccr_probe.py`, which writes the portfolio, runs ORE and checks
each point), it gives:

1. an interest-rate add-on that is the signed sum of the effective notionals
   of a currency, with no maturity buckets (CRE52.57): a net payer gives a
   negative add-on and a negative exposure value;
2. no treatment of a credit default swap, which it leaves out of the netting
   set, and a credit add-on left at zero (CRE52.60–.64);
3. an option delta with the volatility and the time swapped in one of its two
   calls of the formula (CRE52.40): 0.6216 for a bought FX call where the
   rule gives 0.6459;
4. a netting-set value in USD whatever the base currency, so that with a EUR
   base RC and the multiplier mix two currencies.

It also takes S of an interest-rate or credit trade as the first payment date
of any leg, not the start date, and counts years on Actual/Actual (ISDA).
Comparable cases would have been limited to linear trades on a USD base and
interest-rate hedging sets of one bucket with a positive net, which the R
package already covers, so no value of ORE is used.
