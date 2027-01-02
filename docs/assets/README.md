# 🖼️ Documentation images

The images and the slide guide in this directory illustrate K-SACCR. They do not certify the
engine or replace the [methodology](../methodology/README.md), which holds the
regulatory sources, the support matrix and the traceability of each rule. Each
section below says what its images show, how they were made and when to update
them.

<a id="screenshots"></a>

## 📸 Screenshots

The images below show sheets of the workbook built from
`src/workbook/SACCR_Template.xlsx`, with the demonstration portfolio. They were
taken in Excel for Windows on 2026-12-31 by
`tools/Take-SACCR-Screenshots.ps1` (#616, #1015), which the
[Excel quick check](../EXCEL_EVIDENCE.md#automatic-quick-check) runs in its mode
`screenshots` on the self-hosted runner (unregistered after 1.3.7, and registered
again for 1.3.8), from commit `cc6a5e9` of the branch that prepared 1.3.7 (#1095,
run 52932732119). `SACCR_Cover.png`, which shows the version, was taken again in
the same way on 2027-01-02, from commit `cda9fa8` of the branch that prepared
1.3.8 (#1129, run 53301153418). Two are older: `SACCR_Ribbon.png`, taken by hand on
2026-11-27 from the 1.3.0 workbook, before the K-SACCR tab had its eleven groups, and `SACCR_Evidence_CSV.png`, taken on 2026-10-16. The
staging files were loaded from the public documents of Windows, so the Source
file cell names no folder of the runner (#1096).

| Image | Shows |
| --- | --- |
| `SACCR_Ribbon.png` | The K-SACCR Ribbon tab: its groups and the status of the results and of both staging sheets |
| `SACCR_Cover.png` | The Cover the workbook opens on, after a run |
| `SACCR_Home.png` | The start page, with a link to every sheet |
| `SACCR_Counterparties.png`, `SACCR_NettingSets.png`, `SACCR_Trades.png` | The input sheets |
| `SACCR_Params.png`, `SACCR_Params_Supervisory.png` | Run parameters, and the supervisory table |
| `SACCR_Import_NettingSets.png`, `SACCR_Import_Trades.png` | The staging sheets after Import CSV of the example files of the import specification, before Validate staging |
| `SACCR_README_sheet.png` | The in-workbook guide |
| `SACCR_Dashboard.png`, `SACCR_Dashboard_Charts.png` | The Dashboard after a run: the cards, the run, the key figures and the first table with its chart, then the tables and charts below |
| `SACCR_Results_AddOns.png`, `SACCR_Results_EAD.png` | Results after a run: RC and add-ons, then PFE, EAD, the cap and its basis, and EAD pre-CRM |
| `SACCR_TradeCalc_Inputs.png`, `SACCR_TradeCalc_AddOns.png` | Every trade-level quantity of that run: dates, duration, adjusted notional and delta, then maturity factors, effective notionals and add-on |
| `SACCR_HedgingSets.png`, `SACCR_Buckets.png` | The hedging-set and bucket detail of that run |
| `SACCR_Checks.png` | The lines of that run: excluded trades and withheld netting sets, then information on the counterparties |
| `SACCR_Limits.png` | The EAD of each counterparty of that run against its internal limit |
| `SACCR_Corep_C34_02a.png` | The COREP template C 34.02, part a, of that run for all CCR exposures, to the exposure value (column 0170) |
| `SACCR_Reports_Overview.png`, `SACCR_Reports_CounterpartyType.png`, `SACCR_Reports_Top10.png`, `SACCR_Reports_Limits.png`, `SACCR_Reports_NettingSet.png` | The five views of Reports after two earlier quarters and the current one are recorded; the Netting set view on NS-GAMMA |
| `SACCR_RunHistory.png`, `SACCR_ResultsHistory.png` | The two history sheets after those three records: the totals of each period, then its netting sets |
| `SACCR_BankNettingSets.png`, `SACCR_Reconciliation.png`, `SACCR_ReconSummary.png` | A reconciliation: the bank's EAD for BCBS-EX1, copied from Results (MATCH), 5,300 for BCBS-EX3 (DIFFERENCE), a netting set the calculator does not have (MISSING IN CALCULATOR), and the netting sets not in the bank file; then its summary per measure |
| `SACCR_Calculator.png` | The Calculator with its example trade: the inputs, every step under the CRR and Basel side by side, and the notes (#848) |
| `SACCR_TestCatalogue.png`, `SACCR_FormulaTest.png` | The reference-test catalogue and the worksheet-function unit tests |
| `SACCR_Basel_vs_CRR.png` | The first rows of the regime comparison |
| `SACCR_Evidence_CSV.png` | The start of the evidence CSV of a run, opened in Notepad: the RUN and PARAMS sections and the start of SF_TABLE |

The input sheets show the template's own content, except BankNettingSets,
which is empty in the template: the script enters its rows for the
reconciliation screenshot. The output sheets show a run of that portfolio on
that day.

- **Method:** the script prepares five states through the workbook's silent
  entry points: the template (`ClearOutputs_Silent`), the staged example files
  (`ImportCsv_Silent`), a run (`RunSACCR_Silent`), the bank figures with a
  second run, and the history: the portfolio with every notional and MtM
  times 0.85, then 0.93, run and recorded (`RecordRun_Silent`) and moved back
  six and three months, then the portfolio itself run and recorded, so that
  RunHistory and ResultsHistory hold three quarters and every view of Reports
  compares the run with the previous one. It pictures each sheet from row 1 to
  the rows and columns its plan names, hiding the middle columns of the two
  split sheets (Results, TradeCalc), and each view of Reports through its
  navigation routine to the end of its block, so that no window, tab, scroll
  bar or status bar is in the picture.
  `tools/screenshots.py ARTIFACT/screenshots --manual docs/user-manual/v1.3.8 --write`
  then writes them here and replaces the user manual's copies of the same
  pictures. The Ribbon was taken by hand; the tabs of other add-ins were removed
  from its tab row, so that only Excel's own tabs and K-SACCR show.
- **Processing:** reduced to a 256-colour PNG palette without dithering. They
  are not otherwise edited.
- **Number format:** the sheet values follow the regional settings of the
  machine that took them (decimal comma, thousands point); the workbook itself
  reads and writes locale-independent values, as the CSV shows.
- **Use:** the root README shows the Ribbon, Home, the Dashboard, Results and
  Checks, and in collapsible sections the calculation detail, the
  reconciliation, the CSV staging, the evidence file, the input sheets
  (NettingSets, Trades, Params, the supervisory table and the README sheet),
  the regime comparison and the two test sheets.
- **CRE99 Example 3:** the demonstration workbook shows an EAD of 5,405
  (thousands), the published figure 5,406. The demo enters the WTI trade with
  actual dates over 365 days a year (TradeCalc shows M = 0.7507); the
  regression fixture enters 270 days over 360, exactly 0.75 years as printed,
  and matches 5,406.

Retake the screenshots when the layout or content of a sheet changes: run
`tools/Verify-SACCR-Branch.ps1 -Branch NAME -Screenshots` on a Windows machine with
Excel and process its pictures as above. The rows and columns of each picture are in `Get-ScreenshotPlan` of the
script.

<a id="run-pictures"></a>

## 🧪 Pictures of an Excel run

`screenshots/` holds pictures written by the sheet review of a quick Excel run
(#706), `tools/Review-SACCR-Sheets.ps1`, named `check-SHORTSHA-Sheet.png`
after the commit the run checked. Unlike the screenshots above they are the
original PNGs as the review wrote them: not cropped, palette-reduced or
otherwise edited, and taken after the run of the demonstration portfolio.
Each set is described and linked by its dated record in
[`docs/excel-runs/`](../excel-runs/README.md); the paths and names of the host
appear in no picture.

| Image | Shows | Record |
| --- | --- | --- |
| `screenshots/check-369abf4-Results.png` | Results after the run: run summary, one row per netting set from V and C to EAD and status, the TOTAL rows | [2026-11-15](../excel-runs/2026-11-15-quick-369abf4.md) |
| `screenshots/check-369abf4-Checks.png` | Checks after the run: the six ERROR lines of the demonstration portfolio | [2026-11-15](../excel-runs/2026-11-15-quick-369abf4.md) |
| `screenshots/check-369abf4-NettingSets.png` | The NettingSets input sheet with the demonstration netting sets | [2026-11-15](../excel-runs/2026-11-15-quick-369abf4.md) |
| `screenshots/check-369abf4-Params.png` | Params: the run parameters and the supervisory-factor table (first 60 rows) | [2026-11-15](../excel-runs/2026-11-15-quick-369abf4.md) |

The [run of 2026-11-15](../excel-runs/2026-11-15-quick-369abf4.md) links these four.
Keep only the pictures a page shows: a quick run writes 38 of about 18 MB,
and the others stay in its run folder.

<a id="ead-reference-card"></a>

## 🧮 EAD reference card

`SACCR_EAD_reference.svg` summarises the SA-CCR formulas and supervisory
parameters as K-SACCR implements them. What is supported, and on what
authority, is in the methodology: the
[support matrix](../methodology/README.md#support-matrix), the
[supervisory parameters](../methodology/README.md#parameters) and the
[regime differences](../methodology/README.md#regime-differences); the card
summarises them and is not a source.

- **Dates:** the card gives S, E, M and T in years of 365 days. That is the
  default of the `YearConvention` parameter on Params, which accepts 366,
  365, 364, 360, 252 or 250; the engine uses the value set.
- **Sources:** the card's source line names CRE52, the CRR and Delegated
  Regulation (EU) 2021/931. Its MPOR line also relies on CRE54.8, CRE54.12,
  CRE54.14 to CRE54.17, registered as `CRE54` in the
  [source register](../methodology/README.md#source-register).

The SVG is the source. Its values were checked against the methodology
parameter table on the release branch on 2026-10-15, when the SVG last
changed; update the card when a supervisory parameter or formula changes.

The workbook carries the card as a picture on its README sheet, under the
"Reference card" heading, so a user never has to leave Excel (#281).
README!D23 links to C94, a cell behind the lower part of the picture:
Excel scrolls only until the target cell is in view, so a link to the
heading would leave the picture below the window. The picture is a PNG of
this SVG: when the SVG changes, render it again and replace the picture in
the template (`xl/media/image1.png`, shown 1640 px wide, the width of
columns C:D):

1. Open the SVG in an HTML page that shows it at 1800 x 1444 px and take a
   screenshot with headless Chromium at a device scale factor of 1, in a
   window taller than 1444 px; crop it to 1800 x 1444.
2. Quantize it to 256 colours (Pillow `quantize(colors=256,
   method=MEDIANCUT, dither=NONE)`) and save it with `optimize=True`, as for
   the screenshots above.

<a id="saccr-uses-in-crr"></a>

## 🧭 Where SA-CCR is used in the CRR

`SACCR_uses_in_CRR.svg` shows the parts of the CRR that use SA-CCR. Solid
lines lead to those that take the risk-based exposure value of a netting set
as calculated; dashed lines to the leverage ratio and the output floor, which
recalculate SA-CCR with their own adjustments (see the calculation contexts
below):
- counterparty credit risk under the standardised approach (Art. 107);
- exposures to CCPs (Art. 301–311);
- large exposures (Art. 390);
- the leverage ratio, with RC net of eligible cash variation margin only and a
  PFE multiplier of 1, except for client trades cleared through a QCCP
  (Art. 429c);
- CVA risk, through the standardised method under CRR2 and BA-CVA under CRR3
  (Art. 382–386);
- the output floor of CRR3, 50% of standardised RWA in 2025 rising to 72.5%;
  until 31 December 2029, contracts whose un-floored exposure value comes from
  the internal model method may use α = 1 in SA-CCR for the floor
  (Art. 92(3), 465(4)).

Each part is coloured by the regulation that brought it in, CRR2 (Regulation
(EU) 2019/876, SA-CCR applied from 28 June 2021) or CRR3 (Regulation (EU)
2024/1623, applied from 1 January 2025), and names what K-SACCR does with it:
the exposure value it supplies, with the calculation that is developed outside
K-SACCR, or out of scope. It is an orientation picture, not a
source: K-SACCR calculates only the exposure value at its centre.

- **Origin:** drawn for this repository from the CRR. The idea of a single
  exposure value feeding several frameworks follows the European Banking
  Federation's annex on the use of SA-CCR across the prudential framework; no
  part of that figure is reproduced.
- **Sources:** Art. 429c(3)–(5) and 465(4) were checked on
  EUR-Lex on 2026-10-17, in the consolidated CRR of 26 June 2026 (the version
  registered as `CRR` in the
  [source register](../methodology/README.md#source-register)) and in
  Regulation (EU) 2024/1623 (CRR III). The other references name the parts
  of the CRR that take the exposure value; the picture is not a source for
  their rules.
- **Separate calculation contexts:** the leverage ratio keeps α = 1.4 and sets
  the PFE multiplier to 1 (Art. 429c(5)); RC still follows Art. 275, with
  only eligible cash variation margin received (Art. 429c(3)) and, for
  qualifying client trades cleared through a QCCP, the wider collateral of
  Art. 429c(4a). The α = 1 of Art. 465(4) applies only to the output floor
  and only where the same exposures are calculated with the IMM in the
  un-floored total risk exposure amount. Neither is the risk-based SA-CCR
  that K-SACCR calculates.

The SVG is the source, shown by the README and the website (`docs/index.html`);
`SACCR_uses_in_CRR.png`, used by the Wiki, is rendered
from it at 1600 x 1040 px with headless Chromium at a device scale factor of
1, then quantized to 256 colours as the screenshots above. Render it again
whenever the SVG changes.

<a id="ccr-framework"></a>

## 🏛️ Counterparty credit risk framework

`CCR_framework.svg` shows where K-SACCR belongs in counterparty credit risk,
from exposures to capital requirements, in four steps:

1. two exposure engines, K-SACCR for derivatives and one for SFTs, which is
   not part of this project;
2. a classification by counterparty, feeding the ordinary and CCP branches;
3. the ordinary capital engine (SA or IRB risk weights) and CCP capital
   (trade exposures and default-fund contributions, qualifying or not);
4. the aggregation into the capital requirement for counterparty default
   risk and its RWA.

CVA risk appears below them as a memo item only: it belongs to market risk
and is excluded from that total.

- **Origin:** drawn on 2026-10-26 on request (#462), as one
  picture of the whole framework. It is an orientation
  picture, not a source: it does not certify implemented functionality, and
  K-SACCR calculates only the derivatives box.
- **Sources:** its reference line names Basel CRE20, CRE22, CRE30-36,
  CRE51-54 and MAR50, and CRR Art. 111-191, 192-241, 271-311 and 381-386.
  The risk weights of its CCP table and the Basel citation of the QCCP cap
  are a summary, not checked against the CRR text for this picture.
- **Rendering:** the SVG is the source, shown by the README.
  `CCR_framework.png` is rendered from it with headless Chromium at
  1600 x 1528 px, the size of the SVG's view box, as an RGBA image. Render it
  again whenever the SVG changes.

<a id="sa-ccr-explainers"></a>

## 🧩 SA-CCR explainers

Three pictures explain how the exposure value is built. Like the EAD reference
card they summarise the [methodology](../methodology/README.md) and are not a
source; the card holds the parameters and the full formulas.

| Image | Shows | Used by |
| --- | --- | --- |
| `SACCR_aggregation.svg` | How a netting set is aggregated: each trade assigned to its netting set, asset class and hedging set, then the effective notional, hedging-set, asset-class and aggregate add-ons, PFE and EAD | README ("How a run works"), the website, the Wiki (SA-CCR Overview) |
| `SACCR_EAD_tree.svg` | The exposure value broken down into RC, PFE and α, down to the trade-level inputs | The methodology, the Wiki (SA-CCR Overview) |
| `SACCR_RC_PFE.svg` | The replacement cost of a margined netting set on an illustrative value path, the add-on levels and the PFE multiplier, plotted from its formula | The Wiki (Replacement Cost and Collateral, Potential Future Exposure); the user manual from 1.0.1 |

- **Origin:** drawn for this repository from CRE52 and CRR Art. 274–280f and
  285, after commonly used teaching diagrams of SA-CCR (an aggregation flow, a
  breakdown of the EAD, an RC chart); no part of any of them is reproduced.
  The value path in `SACCR_RC_PFE.svg` is illustrative, not data.
- **Rendering:** the SVGs are the source. `SACCR_aggregation.png`,
  `SACCR_EAD_tree.png` and `SACCR_RC_PFE.png`, used by the Wiki, are rendered
  from them at their own size (1800 x 1550, 1820 x 1568 and 1800 x 1060 px)
  with headless Chromium at a device scale factor of 1, then quantized to 256
  colours as the screenshots above. Render them again whenever an SVG
  changes, and update the pictures when a formula or a supervisory parameter
  they show changes.

<a id="sa-ccr-guide"></a>

## 🎓 SA-CCR guide (slides)

`SACCR_Counterparty_Credit_Risk.pptx` is a 76-slide guide to the theory behind
the workbook, with speaker notes on every slide. It covers why derivative
exposure differs from a loan, the Basel and EU rulebook, the move from CEM to
SA-CCR, the calculation chain in the workbook's order (replacement cost, the
multiplier, trade-level inputs, the add-on of each asset class, margined
netting sets and a full worked example), the simplified methods, the other
uses of the exposure (CVA, CCPs, leverage ratio, large exposures, output
floor), calibration and limitations, and CCR management beyond capital.

- **Status:** the regulatory status is the one stated on the slides, November
  2026. Like the pictures above, the guide summarises and is not a source: the
  [methodology](../methodology/README.md) holds the authoritative texts, the
  support matrix and the traceability.
- **Figures:** the worked examples are the guide's own calculations on an
  illustrative portfolio, in EUR millions; they are neither the CRE99 examples
  nor test cases of the workbook. Market figures cite the BIS statistics named
  on their slide.
- **Origin:** written for this project; its five charts are generated from the
  formulas they show. The text uses IBM Plex Sans, which the file does not
  embed: without the font, PowerPoint substitutes another.
- **Update** the guide when a rule, a supervisory parameter or a sheet name it
  cites changes.

<a id="website-banner"></a>

## 🏙️ Website banner

`SACCR_banner.webp` is the background of the banner under the navigation of
the website (`docs/index.html`). It is a decorative photograph provided for the
project, cropped to 1536 x 512 px from the middle of the original so that none of
its own lettering remains, and saved as WebP at quality 80. The banner's text
(SA-CCR for derivatives, Basel CRE52, EU CRR) is HTML, not part of the image.
It is a promotional image: it shows no workbook, data or result.

<a id="social-preview"></a>

## 🪧 Social preview

`SACCR_social_preview.html` is the source for `SACCR_social_preview.png`, the
repository's social preview image (1280 x 640 px, under GitHub's 1 MB limit).
It is a promotional image.

- **Figures:** the netting-set card shows CRE99 Example 5 in USD thousands:
  MPOR 14 business days (CRE99.83), aggregate add-on 1,401 (CRE99.95),
  multiplier 0.958 (CRE99.96) and EAD 1,879 (CRE99.97). PFE is
  0.958 x 1,401 = 1,342 and RC is 0, since 1.4 x (0 + 1,342) = 1,879. The strip
  shows the published EAD of Examples 1 to 5 (CRE99.40, .58, .76, .79, .97),
  the `published` values in `tests/expected/cre99-example-*.bcbs.json`.
- **Curve:** the PFE multiplier m = min(1, F + (1 - F) exp((V - C) /
  (2 (1 - F) AddOn))) with F = 5% (CRE52.23), plotted for (V - C) / AddOn from
  -4 to +1.
- **Name:** the title is the project name, K-SACCR; the method, SA-CCR, is
  named in the label beside the status.
- **Status:** the image names the current release, "Release 1.3.8", the last
  public release.

Regenerate by opening the HTML in a Chromium browser with a 1280 x 640 viewport
at device scale factor 1, after the Google Fonts (Barlow Condensed, Barlow,
JetBrains Mono) have loaded, and capturing the full page. Then upload the PNG
in **Settings > General > Social preview**; GitHub has no API for this setting.
