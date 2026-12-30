# K-SACCR user manual, version 1.3.5

The source of the user manual for K-SACCR 1.3.5. The PDF built from it is
attached to the
[1.3.5 GitHub Release](https://github.com/danielep71/K-SACCR/releases/tag/v1.3.5);
it is not stored in this repository.

| File | Contents |
| --- | --- |
| [`K-SACCR_v1.3.5_User_Manual.md`](K-SACCR_v1.3.5_User_Manual.md) | The manual, in pandoc Markdown |
| `assets/data_flow.png`, `assets/evidence_gate.png`, `assets/rc_pfe.png` | The three diagrams of the earlier manuals, unchanged from 1.2.0; `rc_pfe.png` is a copy of `docs/assets/SACCR_RC_PFE.png` |
| `assets/home.png`, `assets/params.png`, `assets/nettingsets.png`, `assets/import_nettingsets.png`, `assets/dashboard.png`, `assets/dashboard_charts.png`, `assets/results_ead.png`, `assets/checks.png`, `assets/banknettingsets.png`, `assets/reconciliation.png`, `assets/reconsummary.png` | Screenshots of the 1.3.0 workbook, copies of `docs/assets/SACCR_Home.png`, `SACCR_Params.png`, `SACCR_NettingSets.png`, `SACCR_Import_NettingSets.png`, `SACCR_Dashboard.png`, `SACCR_Dashboard_Charts.png`, `SACCR_Results_EAD.png`, `SACCR_Checks.png`, `SACCR_BankNettingSets.png`, `SACCR_Reconciliation.png` and `SACCR_ReconSummary.png`, taken on 2026-11-27 ([provenance](../../assets/README.md#screenshots)) |
| `header.tex` | The LaTeX header the PDF build needs (`\Needspace`, the link colour `KBlue`), unchanged from 1.2.0 |

The images are copies, so that the folder builds on its own and keeps the
pictures it was released with when `docs/assets/` is retaken later. They show
the 1.3.0 workbook: they lack the Help buttons, the Counterparties sheet, the
COREP sheets and links, `WeekendMask`, the Counterparty ID column and the
EAD pre-CRM column, and the captions describe only what they show. The
screenshot of the K-SACCR tab is left out, since the tab now has nine groups;
the manual describes them in text. Retaking them is listed under *Status*.

The Markdown is written for pandoc and LaTeX: page-break commands
(`\Needspace`, `\newpage`, `\clearpage`) and display formulas in `\[ … \]`
appear as plain text when the file is viewed on GitHub. Read the PDF.

## Status

Written for 1.3.5 (8 December 2026). Started from the 1.3.0 manual and
updated for the changes of 1.3.5:

- the **Counterparties** sheet, in a new chapter (#831, #863, #873): its
  columns, the LEI and country lists, the checks of a run (`CP-` codes and
  `NS-COUNTERPARTY-UNKNOWN`), the direct CSV import, the template and
  **Clear counterparties**; the **Counterparty ID** column of `NettingSets`;
- the **COREP C 34** sheets, in a new chapter (#666, #903, #912, #873): the
  eight sheets, the look of their cells, the CRR `VALID` netting sets read
  and the completeness indicator in `C8`, how the filled cells are computed,
  C 34.06 and its run findings (`C34-` codes, `CP-LEI-REQUIRED`), the known
  gaps of C 34.03, and the **EAD pre-CRM** column of `Results`;
- the **Help** button of every sheet, its fixed place, and the pressed look of
  a sheet button (#863, #926, #928);
- the K-SACCR tab in nine groups (#905): **Run SA-CCR**, the Reconciliation
  group, the **Dashboard** button, the COREP menu, the Python app group with
  **K-SACCR Desktop**, described briefly as a preview (#861); **Go to** and the
  navigation bar in seven sections, with whole sections in the frozen rows;
- the day count (#884, #885, #892): `ACTUAL` (ACT/ACT ISDA), the calendars
  `NONE`, `WEEKENDS` and `WEEKENDS+TABLE`, the weekend mask and
  `SACCR_WeekendMask`, `PRM-WEEKEND`;
- the currencies (#875, #887): the `ReportingCcy` list, the FX table of the
  euro and the 29 ECB currencies, the Pair column;
- the CSV contract version 5, NettingSets files of version 3, the
  Counterparties file and the import specification of five files;
- the exports, which recalculate before they judge the run (#930);
- the map of the 30 worksheets, the protection matrix, *Moving inputs from
  1.3.0* in place of *Moving inputs from 1.2.0*, the automation entry points,
  the troubleshooting table, the known limitations, the checklists, the
  delivered files, the sources, the glossary and the quick-reference card.

The screenshots were not retaken for 1.3.5: the manual was released with the
pictures of the 1.3.0 manual, so `Home`, `Params`, `NettingSets`,
`Import_NettingSets`, `Results`, `Checks`, the Dashboard and the bank and
reconciliation sheets show the 1.3.0 workbook (without `WeekendMask`, the Pair
column, the Counterparty ID, EAD pre-CRM and the Help buttons), and neither
`Counterparties` nor a COREP sheet is pictured.

As before, the manual is written for someone who receives only the workbook
`K-SACCR_1.3.5.xlsm` and `SHA256SUMS.txt`: it does not mention the source
repository, building the workbook from source or the release process, and of
the testing it gives only the summary result. The K-SACCR Desktop preview is
described only as a program outside the workbook. It quotes no input
fingerprint and no total of the demonstration portfolio, which change with the
template. The release's PDF is built from this folder at the release tag, and
its SHA-256 is listed in the release's `SHA256SUMS.txt`. The 1.0.0, 1.0.1,
1.0.2, 1.1.0, 1.2.0 and 1.3.0 manuals stay as released in
[`../v1.0.0/`](../v1.0.0/README.md), [`../v1.0.1/`](../v1.0.1/README.md),
[`../v1.0.2/`](../v1.0.2/README.md), [`../v1.1.0/`](../v1.1.0/README.md),
[`../v1.2.0/`](../v1.2.0/README.md) and [`../v1.3.0/`](../v1.3.0/README.md).

**Corrected on 2026-12-30** (#1096): in `assets/import_nettingsets.png` a grey
box covers the folder of the machine that took the picture; nothing else in the
picture changed. The text of the manual and the released PDF are unchanged, so
a PDF built from this folder now differs from the released one in that picture.

## Building the PDF

Requires pandoc 3 and a XeLaTeX distribution with the `needspace` package
(for example TeX Live with `texlive-xetex` and `texlive-latex-extra`) and the
DejaVu fonts. From this folder:

```sh
pandoc K-SACCR_v1.3.5_User_Manual.md \
  --from markdown+tex_math_single_backslash \
  --pdf-engine=xelatex --toc --number-sections \
  -H header.tex -V geometry:margin=2cm -V fontsize=10pt \
  -V mainfont="DejaVu Sans" -V monofont="DejaVu Sans Mono" \
  --resource-path=. -o K-SACCR_User_Manual_1.3.5.pdf
```

Edit the Markdown, not the PDF. Each later version of the manual has its own
folder (`docs/user-manual/v1.3.6/` and so on); 1.3.5 is released, so this one
stays as released.
