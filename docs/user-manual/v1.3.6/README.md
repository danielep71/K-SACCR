# K-SACCR user manual, version 1.3.6

The source of the user manual for K-SACCR 1.3.6. The PDF built from it is
attached to the
[1.3.6 GitHub Release](https://github.com/danielep71/K-SACCR/releases/tag/v1.3.6);
it is not stored in this repository.

| File | Contents |
| --- | --- |
| [`K-SACCR_v1.3.6_User_Manual.md`](K-SACCR_v1.3.6_User_Manual.md) | The manual, in pandoc Markdown |
| `assets/data_flow.png`, `assets/evidence_gate.png`, `assets/rc_pfe.png` | The three diagrams of the earlier manuals, unchanged from 1.2.0; `rc_pfe.png` is a copy of `docs/assets/SACCR_RC_PFE.png` |
| `assets/home.png`, `assets/params.png`, `assets/nettingsets.png`, `assets/import_nettingsets.png`, `assets/dashboard.png`, `assets/dashboard_charts.png`, `assets/results_ead.png`, `assets/checks.png`, `assets/banknettingsets.png`, `assets/reconciliation.png`, `assets/reconsummary.png`, `assets/reports_overview.png`, `assets/runhistory.png`, `assets/resultshistory.png` | Screenshots of the 1.3.6 development workbook, copies of `docs/assets/SACCR_Home.png`, `SACCR_Params.png`, `SACCR_NettingSets.png`, `SACCR_Import_NettingSets.png`, `SACCR_Dashboard.png`, `SACCR_Dashboard_Charts.png`, `SACCR_Results_EAD.png`, `SACCR_Checks.png`, `SACCR_BankNettingSets.png`, `SACCR_Reconciliation.png`, `SACCR_ReconSummary.png`, `SACCR_Reports_Overview.png`, `SACCR_RunHistory.png` and `SACCR_ResultsHistory.png`, taken on 2026-12-23 by the screenshots mode of the Excel quick check ([provenance](../../assets/README.md#screenshots)) |
| `header.tex` | The LaTeX header the PDF build needs (`\Needspace`, the link colour `KBlue`), unchanged from 1.2.0 |

The images are copies, so that the folder builds on its own and keeps the
pictures it was released with when `docs/assets/` is retaken later. They were
taken before the `Calculator` sheet was added, so the navigation bar in them
has no link to it, and the captions describe only what they show. The
screenshot of the K-SACCR tab is left out, since the tab now has eleven
groups; the manual describes them in text. The Cover, `Limits` and the views
of `Reports` other than the Overview are described in text only.

The Markdown is written for pandoc and LaTeX: page-break commands
(`\Needspace`, `\newpage`, `\clearpage`) and display formulas in `\[ … \]`
appear as plain text when the file is viewed on GitHub. Read the PDF.

## Status

Written for 1.3.6, released on 2026-12-29. Started from the 1.3.5 manual and
updated for the changes of 1.3.6:

- the **Cover** (#1038), a new section of the first chapter: the first sheet,
  on which the workbook opens with macros enabled, its status lines, its four
  links, the Entity and Classification lines for the printout, and its notice
  for a reader without macros; the opening on `Cover` in the user journey, the
  check of the delivered workbook, the walkthrough and the checklist;
- the **Reports** sheet, in a new chapter after the Dashboard (#833): the bar
  of five views and the routine that shows one view at a time, and each view
  stating what it lacks when a source is empty (#839);
- the **Overview** view (#834): the total EAD, RC and PFE of the `TOTAL` row
  of the default regime, the change against the previous period recorded on
  `RunHistory`, the history table and trend chart, the chart by counterparty
  type and the table of exposure concentration, and its **OUT OF DATE** state;
- the **Counterparty type** view (#835) and the **Top 10** view (#836): the
  netting sets by the category of their counterparty and the counterparties
  ranked by EAD, each with its change against the previous period from
  `ResultsHistory`, and the previous period refused when its netting sets do
  not add up to its totals (#1035);
- the **Limits** view and the **Netting set** view (#837, #838): the ten most
  critical counterparties against their internal limit; the SA-CCR breakdown
  of one netting set chosen in two drop-downs, the only cells of `Reports`
  you type, recomputed from `Results` and compared with the engine;
- **Limits**, a new chapter (#837): the `Limits` sheet, the three limit
  levels on `Params` (`E29:E31`), the six statuses, the summary and table of
  the sheet, the `LIMIT-…` and `PRM-LIMITS` lines on `Checks`; the levels in
  the Params table, in *Moving inputs from 1.3.5* and in the input
  fingerprint, and the `Params` addresses three rows lower (`D62`,
  `C64:E263`, `I64:J163`);
- the **Calculator** sheet (#848), in the chapter of the calculation anatomy:
  one trade in its own netting set, worked out under the CRR and Basel side by
  side, with Excel formulas only;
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
  navigation bar with `Cover` beside `Home` in their Start section, `Reports`,
  `Limits`, `RunHistory` and `ResultsHistory` in their Outputs section and
  `Calculator` in their Reference and tests section; the Cover without a
  navigation bar; the tabs of the `Reports` bar among the sheet buttons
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
- the times measured at bank scale (#917, #1054, #1055): the end of a run and
  the XLSX report at 100,000 legs, and an import of 100,000 legs;
- the short description of K-SACCR Desktop, a preview of v2.0.0 (#944, #698,
  #950, #865, #1003, #1014): its fourteen pages and the shortcuts Ctrl+1 to
  Ctrl+9; the **K-SACCR Desktop** button still leads to the design preview in
  `desktop/preview`;
- the map of the 36 worksheets, the protection matrix (the Cover's two lines,
  the two selections of `Reports`, the limit levels, `Limits` among the
  filtered output sheets), *Moving inputs from 1.3.5* in place of *Moving
  inputs from 1.3.0*, the automation entry points, the progress table, the
  troubleshooting table, the known limitations, the checklists, the delivered
  files, the glossary, the quick-reference card and the count of seventeen
  test suites.

The screenshots were retaken from the 1.3.6 development workbook on
2026-12-23 by the screenshots mode of the Excel quick check (#1015), with the
pictures of `docs/assets`: `Reports` on the Overview after two earlier quarters
and the current run were recorded, `RunHistory` and `ResultsHistory` after those
records, and every other picture of this folder with the navigation bar of that
day, before the `Calculator` sheet. The K-SACCR tab with its eleven groups,
which had to be taken by hand, was not taken: the released manual does not
picture it. The pictures of
`Counterparties`, `Limits`, a COREP sheet, the Cover, `Calculator` and the four
other views of `Reports` are in `docs/assets` if a chapter is to show them.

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

**Corrected on 2026-12-30** (#1096): in `assets/import_nettingsets.png` a grey
box covers the folder of the machine that took the picture; nothing else in the
picture changed. The text of the manual and the released PDF are unchanged, so
a PDF built from this folder now differs from the released one in that picture.

**Known error, noted on 2026-12-31** (#1095): the section on the input
fingerprint says that 1.3.5 and 1.3.6 give the same inputs the same
fingerprint. They do not: since 1.3.6 the fingerprint includes the limit levels
of `Params`, as *Moving inputs from 1.3.5* says. The 1.3.7 manual is correct;
this text and its PDF stay as released.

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

Edit the Markdown, not the PDF. Each later version of the manual has a folder
of its own under `docs/user-manual/`, named after its version; 1.3.6 is
released, so this one stays as released.
