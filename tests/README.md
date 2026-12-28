# 🧪 Tests

`tests/` holds all verification source and stable test data. Layout rules are in
[`docs/REPOSITORY_STRUCTURE.md`](../docs/REPOSITORY_STRUCTURE.md).

| Location | Contents |
| --- | --- |
| `modules/` | The harness `TEST_Harness.bas`, the shared suite lifecycle `TEST_Kit.bas`, the shared case runner `TEST_CaseRunner.bas`, the generated `TEST_Cases.bas`, the `TEST_Formulas`, `TEST_MainState`, `TEST_InputValidation`, `TEST_Aggregation`, `TEST_Invariants`, `TEST_Calculator` and `TEST_Reconcile` suites, the generated `TEST_CsvReader` suite, the `TEST_Import`, `TEST_FormulaRandom`, `TEST_Dashboard`, `TEST_Corep`, `TEST_Report`, `TEST_ReportViews` and `TEST_Buttons` suites, `TEST_Suite.bas`, whose `Test_RunAll` runs them all, and the benchmark `TEST_Benchmark.bas` |
| `fixtures/` | Synthetic inputs: trades, netting sets, collateral terms ([`TEST_CASES.md`](../docs/methodology/TEST_CASES.md)); `ecb/` holds a sample answer of the ECB data portal, with illustrative rates, which `TEST_MainState` reads for Download prices (#745) |
| `expected/` | Expected values per regime, each with its reference class and source ([`TEST_CASES.md`](../docs/methodology/TEST_CASES.md)) |
| `csv/` | Synthetic CSV input files of the [CSV contract](../docs/csv/CSV_CONTRACT.md): `valid/` files that must be accepted, `invalid/` files that must be rejected, `expected.json` with the findings of each, `cases.json`, inline cases with their findings, `portfolio.json`, Trades files with the netting sets their legs may refer to and the findings between their records, `staged.json`, rows as a staging sheet holds them with their findings, and `context.json`, Trades records with the Params context they are checked against and their findings (#209); `tools/generate_csv_vba.py` turns all of them into `TEST_CsvReader` |
| `derivations/` | Separate Python implementations, sharing no code with the engine, that compute the expected values an `expected/` file cites in its `derivation`; run from the repository root. Each defines `expected()`, which `tools/check_derivations.py` compares with the expected files |
| `accuracy-contracts.json` | The accuracy claimed for each quantity family, with its calibration and held-out cases ([`TEST_CASES.md`](../docs/methodology/TEST_CASES.md#accuracy-contracts)) |

`TEST_Suite.Test_RunAll` runs the harness and every suite and prints a
summary. In the order it runs them, the entry points of the single suites are
`TEST_Harness.RunTests`, `TEST_Formulas.RunFormulaTests`,
`TEST_MainState.RunMainStateTests`, `TEST_Cases.RunCaseTests`,
`TEST_InputValidation.RunInputValidationTests`,
`TEST_Aggregation.RunAggregationTests`, `TEST_Invariants.RunInvariantTests`,
`TEST_Calculator.RunCalculatorTests`, `TEST_Reconcile.RunReconcileTests`, `TEST_CsvReader.RunCsvReaderTests`,
`TEST_Import.RunImportTests`, `TEST_FormulaRandom.RunFormulaRandomTests`, `TEST_Dashboard.RunDashboardTests`, `TEST_Corep.RunCorepTests`, `TEST_Report.RunReportTests`,
`TEST_ReportViews.RunReportViewTests` and `TEST_Buttons.RunButtonTests`;
`TEST_Cases`, `TEST_InputValidation`, `TEST_Aggregation`, `TEST_Invariants`,
`TEST_Calculator`, `TEST_Dashboard`, `TEST_Corep`, `TEST_Report`, `TEST_ReportViews` and `TEST_Benchmark` need
`TEST_CaseRunner`. How to run them and what a passing log looks like is in
[`INSTALLATION.md`](../INSTALLATION.md#running-the-harness).

`TEST_Benchmark.RunBenchmark` is not a suite: it times the engine on large
synthetic portfolios (#291), its timings depend on the machine, and neither
`Test_RunAll` nor the Excel evidence includes it. It also needs
`TEST_CaseRunner`; see [the benchmark](../INSTALLATION.md#benchmark).

Rules:

- Test modules are never part of the production import set.
- Fixtures are synthetic. Never commit real trades, counterparties, collateral
  agreements or portfolio extracts.
- Expected values never come from running the implementation: they come from
  published regulatory examples, from an external implementation registered
  as a source, or, for `illustrative` cases, from a separate derivation.
  Cases named `illustrative-*` hold only illustrative values: they show a
  behaviour and validate nothing.
- Run output, logs and generated workbooks are not committed.
- `python tools/check.py` validates every fixture and expected file against
  the format (`check_test_cases`) and checks that the generated
  `modules/TEST_Cases.bas` is current. `TEST_Cases.RunCaseTests` runs them in
  Excel through `modules/TEST_CaseRunner.bas`.

<a id="ported-prototype-catalogue"></a>

## Ported prototype catalogue

The 28 checks of the prototype workbook's TestCatalogue sheet (#59), with the
catalogue's expected value. Inputs come from the template's NettingSets and
Trades sheets, valued on 2026-09-30. The `cre99-example-*` cases are in USD,
unscaled: CRE99 prints USD thousands, so their amounts and expected values are
the printed figures times 1,000, with a tolerance of half a printed unit
(500 USD), except T15, which holds the R package's figure at full precision. The
other cases keep the template's figures, labelled EUR. Netting sets that the
workbook duplicates per regime with identical inputs (`BCBS-EX5` and `CRR-EX5`,
`BCBS-VMCAP` and `CRR-VMCAP`, `BCBS-NEGIR` and `CRR-NEGIR`) are one fixture with
an expected file per regime, except where the CRR values became `independent`
(#100): a case named `illustrative-*` holds only illustrative values, so
`negative-ir-forward` and `other-risks` hold the CRR expected file and
`illustrative-negative-ir-forward` and `illustrative-other-risks` the BCBS one,
on the same inputs. T22 and T26 read trades `NIR-B` and
`OT-X` in the workbook; the fixtures hold the same inputs as `NIR-C` and
`OT-1`. T28 needs only trade `B03` of `NS-GAMMA`.

| Test | Case and regime | Quantity (trade) | Expected | Class |
| --- | --- | --- | --- | --- |
| T01 | `cre99-example-1.bcbs` | `adjusted_notional` (EX1-T1) | 78,694,000 USD | published |
| T02 | `cre99-example-1.bcbs` | `supervisory_delta` (EX1-T3) | -0.2694 | published |
| T03 | `cre99-example-1.bcbs` | `add_on.interest_rate` | 347,000 USD | published |
| T04 | `cre99-example-1.bcbs` | `exposure_value` | 569,000 USD | published |
| T05 | `cre99-example-2.bcbs` | `multiplier` | 0.965 | published |
| T06 | `cre99-example-2.bcbs` | `exposure_value` | 381,000 USD | published |
| T07 | `cre99-example-3.bcbs` | `exposure_value` | 5,406,000 USD | published |
| T08 | `cre99-example-4.bcbs` | `replacement_cost` | 40,000 USD | published |
| T09 | `cre99-example-4.bcbs` | `aggregate_add_on` | 629,000 USD | published |
| T10 | `cre99-example-4.bcbs` | `exposure_value` | 936,000 USD | published |
| T11 | `cre99-example-5.bcbs` | `margin_period_of_risk` | 14 business days | published |
| T12 | `cre99-example-5.bcbs` | `aggregate_add_on` | 1,401,000 USD | published |
| T13 | `cre99-example-5.bcbs` | `multiplier` | 0.958 | published |
| T14 | `cre99-example-5.bcbs` | `exposure_value` | 1,879,000 USD | published |
| T15 | `cre99-example-5.crr` | `exposure_value` | 1879212.63150155 USD | independent |
| T16 | `illustrative-posted-vm-cap.bcbs` | `exposure_value` | 40774849.34860364 EUR | illustrative |
| T17 | `illustrative-posted-vm-cap.crr` | `exposure_value` | 40774849.34860364 EUR | illustrative |
| T18 | `illustrative-posted-vm-cap.crr` | `cap_applied` | `Y` | illustrative |
| T19 | `swaption-forward-1pct.crr` | `exposure_value` | 760.4939328393385 EUR | independent |
| T20 | `negative-ir-forward.crr` | `lambda_shift` (NIR-C) | 0.003 | illustrative |
| T21 | `negative-ir-forward.crr` | `supervisory_delta` (NIR-C) | -0.9941752720429311 | independent |
| T22 | `illustrative-negative-ir-forward.bcbs` | `trade_status` (NIR-C) | `EXCLUDED` | illustrative |
| T23 | `illustrative-negative-commodity-price.crr` | `lambda_shift` (NCO-1) | 5.5 price | illustrative |
| T24 | `other-risks.crr` | `add_on.other` | 880 EUR | independent |
| T25 | `other-risks.crr` | `exposure_value` | 1,232 EUR | independent |
| T26 | `illustrative-other-risks.bcbs` | `trade_status` (OT-1) | `EXCLUDED` | illustrative |
| T27 | `illustrative-climatic-commodity.crr` | `hedging_set` (CL-1) | `CO\|CLIMATIC\|STD` | illustrative |
| T28 | `credit-quality-step.crr` | `supervisory_factor` (B03) | 0.0042 | independent |

The 17 expected files with no catalogue ID are additional illustrative cases
that do not come from the catalogue; each records its own derivation:

- `illustrative-ir-sum-of-absolutes.bcbs`, `illustrative-ir-swap-unmargined.bcbs`,
  `illustrative-ir-swap-unmargined.crr` and `illustrative-partly-rejected.crr`:
  a hand calculation, a format example or the engine behaviour it checks;
- the five CCP files `illustrative-ccp-*`, the four client-clearing files
  `illustrative-clearing-*` and the four settled-to-market files
  `illustrative-settled-to-market-*`: the scripts in
  [`derivations/`](derivations/), which share no code with the engine.

The eight expected files `rsaccr-portfolio-*.crr` are `independent` cases
(#100): netting sets of the synthetic portfolio of #352 (seed 352) whose
values come from the R package `SACCR` 3.4, the registered source
`IMPL-R-SACCR`. On six of them, on the default day count, a workbook run
agreed on every figure. The other two, `rsaccr-portfolio-rs-010-y250-target`
and `rsaccr-portfolio-rs-011-y250-target`, are the netting sets of two of the
six on 250 business days of the TARGET calendar (#721): their fixtures set
`YearConvention` 250 and `Calendar` `TARGET`, the package ran on the times
`tools/business_calendar.py` counts, and `TEST_Cases` is their first
comparison with the workbook. `python tools/rsaccr_portfolio.py cases` writes
them ([tools](../tools/README.md)).

T15, T19, T21, T24, T25 and T28 are `independent` too (#100): the R
package, run on their fixtures by `tools/rsaccr_crosscheck.py`, gives the
same value at full precision (T15 within the catalogue's rounding of CRE99's
1,879,000 USD, so the case now holds the package's figure). The other
catalogue values stay illustrative: the package follows CRR2, so it gives no
BCBS value where the regimes differ (T22, T26); its own cap ignores NICA, so
the cross-check rebuilds the cap on the engine's rule and its agreement on
the binding cap (T16, T17, T18) is not independent; it does not report the
lambda itself (T20, which T21's delta depends on); it has no commodity option (T23); and it computes the climatic
commodity hedging set on another rule (T27). `TEST_Formulas` checks 14 of the
22 FormulaTest rows against the package in the same way (#100,
[methodology](../docs/methodology/README.md#independent-values-of-the-formulatest-checks)).

`published` values are printed in the Basel Framework chapter CRE99 (and BCBS
279 Annex 4a), rounded to the printed digit, and were checked against the text
on 2026-10-09. T02 is printed as -0.2694; the prototype catalogue had -0.27,
and the workbook's TestCatalogue sheet now uses -0.2694 (#267). Example 3
prints a residual maturity of 9 months for trade 1, so its case runs with
`YearConvention` 360 and 270 days to give exactly 0.75 years. `illustrative`
values came from a Python implementation that is not in the repository, from
hand calculations or from the scripts in `derivations/`, and stay
illustrative unless an external implementation registered as a source
reproduces them (#100). The values and tolerances of
T15 to T28 are the catalogue's, except T15, which holds the R package's figure
(#100), and T16, revised in #39 (#130) to the cap with C = NICA only.
The workbook's TestCatalogue sheet shows the same classes, and T15 as the
package's figure in USD thousands with a relative tolerance of 1E-9;
`tools/test_test_catalogue_sheet.py` compares the sheet with the expected
files (#1015).
