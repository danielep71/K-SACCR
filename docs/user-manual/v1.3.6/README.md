# K-SACCR user manual, version 1.3.6

The source of the user manual for K-SACCR 1.3.6. The PDF built from it is
attached to the
[1.3.6 GitHub Release](https://github.com/danielep71/K-SACCR/releases/tag/v1.3.6);
it is not stored in this repository.

| File | Contents |
| --- | --- |
| [`K-SACCR_v1.3.6_User_Manual.md`](K-SACCR_v1.3.6_User_Manual.md) | The manual, in pandoc Markdown |
| `assets/data_flow.png`, `assets/evidence_gate.png`, `assets/rc_pfe.png` | The three diagrams of the earlier manuals, unchanged from 1.2.0; `rc_pfe.png` is a copy of `docs/assets/SACCR_RC_PFE.png` |
| `assets/home.png`, `assets/params.png`, `assets/nettingsets.png`, `assets/import_nettingsets.png`, `assets/dashboard.png`, `assets/dashboard_charts.png`, `assets/results_ead.png`, `assets/checks.png`, `assets/banknettingsets.png`, `assets/reconciliation.png`, `assets/reconsummary.png` | Screenshots of the 1.3.0 workbook, unchanged from the 1.3.5 manual: copies of `docs/assets/SACCR_Home.png`, `SACCR_Params.png`, `SACCR_NettingSets.png`, `SACCR_Import_NettingSets.png`, `SACCR_Dashboard.png`, `SACCR_Dashboard_Charts.png`, `SACCR_Results_EAD.png`, `SACCR_Checks.png`, `SACCR_BankNettingSets.png`, `SACCR_Reconciliation.png` and `SACCR_ReconSummary.png`, taken on 2026-11-27 ([provenance](../../assets/README.md#screenshots)) |
| `assets/reports_overview.png`, `assets/runhistory.png`, `assets/resultshistory.png` | Pictures of the 1.3.6 workbook, cropped from the sheet pictures of the Excel quick check of 2026-12 (the Reports sheet on the Overview view after one run of the example portfolio; the two history sheets with no run recorded) |
| `header.tex` | The LaTeX header the PDF build needs (`\Needspace`, the link colour `KBlue`), unchanged from 1.2.0 |

The images are copies, so that the folder builds on its own and keeps the
pictures it was released with when `docs/assets/` is retaken later. They show
the 1.3.0 workbook: they lack the Counterparties sheet, the COREP sheets, the
`Reports`, `RunHistory` and `ResultsHistory` sheets and their links in the
navigation bar and on `Home`, `WeekendMask`, the Counterparty ID column and
its drop-down, and the EAD pre-CRM column, and the captions describe only what
they show. The screenshot of the K-SACCR tab is left out, since the tab now
has eleven groups; the manual describes them in text. The new
sheets have three pictures, taken from the Excel quick check: they show the
sheets as that check leaves them, and the pictures with a recorded run are
listed under *Status*.

The Markdown is written for pandoc and LaTeX: page-break commands
(`\Needspace`, `\newpage`, `\clearpage`) and display formulas in `\[ … \]`
appear as plain text when the file is viewed on GitHub. Read the PDF.

## Status

Written for 1.3.6 <!-- TODO: release date of 1.3.6 -->. Started from the 1.3.5
manual and updated for the changes of 1.3.6:

- the **Reports** sheet, in a new chapter after the Dashboard (#833): the bar
  of five views, Overview, Counterparty type, Top 10, Limits and Netting set,
  and the routine that shows one view at a time; the four views other than
  Overview are described as planned (#835 to #838), with their titles only;
- the **Overview** view (#834): the total EAD, RC and PFE of the `TOTAL` row
  of the default regime, the change against the previous period recorded on
  `RunHistory`, the history table and trend chart, when it shows no change or
  no figure, and its **OUT OF DATE** state;
- the **RunHistory** and **ResultsHistory** sheets, in a new chapter after
  Reports (#832, #1011): their columns, **Record run** with its refusals, the
  replacement after a confirmation, both sheets or neither, the sum check
  against the run totals, the 40,000-row warning, and the export and import
  of the two CSV files, a RunHistory import leaving ResultsHistory unchanged;
  the History group of the K-SACCR tab and the silent entry points
  `RecordRun_Silent`, `ExportRunHistory_Silent`, `ImportRunHistory_Silent`,
  `ExportResultsHistory_Silent` and `ImportResultsHistory_Silent`;
- the **references between the input sheets** (#864), in a new section of the
  Trades chapter: the two references of the CSV contract, the orphan and
  unreferenced codes (`TR-NETTING-SET`, `CSV-NETTING-SET-UNKNOWN`,
  `NS-NO-TRADES`, `NS-COUNTERPARTY-UNKNOWN`, `CP-NO-NETTING-SET`), the
  `REF-SUMMARY` line and the drop-downs on `Counterparty ID` and
  `NettingSetID`;
- **Sheet help** on the Ribbon in place of the Help buttons of the sheets
  (#988), and the Help group;
- the K-SACCR tab in eleven groups, with History and Help; **Go to** and the
  navigation bar with `Reports`, `RunHistory` and `ResultsHistory` in their
  Outputs section; the tabs of the `Reports` bar among the sheet buttons
  (#928);
- **COREP C 34.03** meeting the EBA 4.2 validation rules (#922, decisions 19
  and 20 of `docs/corep/C34.md`): the market value netted per number of risk
  categories, a transaction counted in the currency or pair of its largest
  leg only; the known gaps of C 34.03 are removed;
- the netting set, status and regime of each leg on `TradeCalc` in the check
  of edited outputs (#832);
- the CSV contract version 7: the RunHistory and ResultsHistory files, keys of
  several columns, the `datetime` type, the import specification of seven
  files;
- the short description of K-SACCR Desktop, a preview of v2.0.0 (#944, #698,
  #950, #865); the **K-SACCR Desktop** button still leads to the design
  preview in `desktop/preview`;
- the map of the 33 worksheets, the protection matrix, *Moving inputs from
  1.3.5* in place of *Moving inputs from 1.3.0*, the automation entry points,
  the progress table, the troubleshooting table, the known limitations, the
  checklists, the delivered files, the glossary and the quick-reference card.

Screenshots to retake from the 1.3.6 workbook before the PDF is built, if
time allows: the K-SACCR tab (eleven groups); new pictures of `Reports` with
the Overview after a run and a recorded earlier period (the one in the manual
has no earlier period, so no change and no trend), of `RunHistory` and of
`ResultsHistory` after **Record run** (the two in the manual show the empty
sheets); and every screenshot whose navigation
bar lacks `Reports`, `RunHistory` and `ResultsHistory`, that is all eleven
above, in particular `Home` (its links), `NettingSets` (Counterparty ID and
its drop-down), `Params` (`WeekendMask`, the Pair column), `Results` (EAD
pre-CRM), `Checks` (the `REF-SUMMARY` and `CP-NO-NETTING-SET` lines a run of
the demonstration portfolio may now write) and the Dashboard; and still the
pictures of `Counterparties` and of a COREP sheet listed for 1.3.5.

As before, the manual is written for someone who receives only the workbook
`K-SACCR_1.3.6.xlsm` and `SHA256SUMS.txt`: it does not mention the source
repository, building the workbook from source or the release process, and of
the testing it gives only the summary result. K-SACCR Desktop is described
only as programs outside the workbook. It quotes no input fingerprint and no
total of the demonstration portfolio, which change with the template. The
release's PDF is built from this folder at the release tag, and its SHA-256
is listed in the release's `SHA256SUMS.txt`. The 1.0.0, 1.0.1, 1.0.2, 1.1.0,
1.2.0, 1.3.0 and 1.3.5 manuals stay as released in
[`../v1.0.0/`](../v1.0.0/README.md), [`../v1.0.1/`](../v1.0.1/README.md),
[`../v1.0.2/`](../v1.0.2/README.md), [`../v1.1.0/`](../v1.1.0/README.md),
[`../v1.2.0/`](../v1.2.0/README.md), [`../v1.3.0/`](../v1.3.0/README.md) and
[`../v1.3.5/`](../v1.3.5/README.md).

## Building the PDF

Requires pandoc 3 and a XeLaTeX distribution with the `needspace` package
(for example TeX Live with `texlive-xetex` and `texlive-latex-extra`) and the
DejaVu fonts. From this folder:

```sh
pandoc K-SACCR_v1.3.6_User_Manual.md \
  --from markdown+tex_math_single_backslash \
  --pdf-engine=xelatex --toc --number-sections \
  -H header.tex -V geometry:margin=2cm -V fontsize=10pt \
  -V mainfont="DejaVu Sans" -V monofont="DejaVu Sans Mono" \
  --resource-path=. -o K-SACCR_User_Manual_1.3.6.pdf
```

Edit the Markdown, not the PDF. A later version of the manual goes in a folder
of its own under `docs/user-manual/`, named after its version; once 1.3.6 is
released, this one stays as released.
