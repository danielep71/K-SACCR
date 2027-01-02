# K-SACCR user manual, version 1.3.8

The source of the user manual for K-SACCR 1.3.8. The PDF built from it is
attached to the
[1.3.8 GitHub Release](https://github.com/danielep71/K-SACCR/releases/tag/v1.3.8);
it is not stored in this repository.

| File | Contents |
| --- | --- |
| [`K-SACCR_v1.3.8_User_Manual.md`](K-SACCR_v1.3.8_User_Manual.md) | The manual, in pandoc Markdown |
| `assets/data_flow.png`, `assets/evidence_gate.png`, `assets/rc_pfe.png` | The three diagrams of the earlier manuals, unchanged from 1.2.0; `rc_pfe.png` is a copy of `docs/assets/SACCR_RC_PFE.png` |
| `assets/home.png`, `assets/params.png`, `assets/nettingsets.png`, `assets/import_nettingsets.png`, `assets/dashboard.png`, `assets/dashboard_charts.png`, `assets/results_ead.png`, `assets/checks.png`, `assets/banknettingsets.png`, `assets/reconciliation.png`, `assets/reconsummary.png`, `assets/reports_overview.png`, `assets/runhistory.png`, `assets/resultshistory.png` | Screenshots of the 1.3.7 workbook, copies of `docs/assets/SACCR_Home.png`, `SACCR_Params.png`, `SACCR_NettingSets.png`, `SACCR_Import_NettingSets.png`, `SACCR_Dashboard.png`, `SACCR_Dashboard_Charts.png`, `SACCR_Results_EAD.png`, `SACCR_Checks.png`, `SACCR_BankNettingSets.png`, `SACCR_Reconciliation.png`, `SACCR_ReconSummary.png`, `SACCR_Reports_Overview.png`, `SACCR_RunHistory.png` and `SACCR_ResultsHistory.png`, taken on 2026-12-31 by the screenshots mode of the Excel quick check ([provenance](../../assets/README.md#screenshots)) |
| `header.tex` | The LaTeX header the PDF build needs (`\Needspace`, the link colour `KBlue`), unchanged from 1.2.0 |

The images are copies, so that the folder builds on its own and keeps the
pictures it was released with if `docs/assets/` is retaken later. The
screenshot of the K-SACCR tab is left out, since the tab now has eleven
groups; the manual describes them in text. The Cover, `Limits` and the views
of `Reports` other than the Overview are described in text only.

The Markdown is written for pandoc and LaTeX: page-break commands
(`\Needspace`, `\newpage`, `\clearpage`) and display formulas in `\[ … \]`
appear as plain text when the file is viewed on GitHub. Read the PDF.

## Status

Written for 1.3.8, released on 2027-01-03, the last public release. It is the
1.3.7 manual, with its later corrections, updated for #1129:

- *Version, evidence and validation boundary* says what 1.3.8 corrects: the input
  prompt of the FX rates on `Params`, and two statements of the import
  specification;
- *Moving inputs from 1.3.7*, in place of *Moving inputs from 1.3.6*, starts with
  the check of the direction of the FX rates typed in 1.3.0 to 1.3.7.

The screenshots are those of the 1.3.7 manual: the sheets look the same, and no
picture shows the corrected prompt or the version. The `Calculator`,
`Counterparties`, a COREP sheet and the K-SACCR tab are described in text only;
the first three are pictured in `docs/assets`.

As before, the manual is written for someone who receives only the workbook
`K-SACCR_1.3.8.xlsm`, the example workbook and `SHA256SUMS.txt`: it does not
mention the source repository, building the workbook from source or the release
process, and of the testing it gives only the summary result. K-SACCR Desktop is
described only as programs outside the workbook. It quotes no input fingerprint
and no total of the demonstration portfolio, which change with the template. The
release's PDF is built from this folder at the release tag, and its SHA-256 is
listed in the release's `SHA256SUMS.txt`. The manuals of the earlier versions
stay as released, in the folders beside this one.

## Building the PDF

Requires pandoc 3 and a XeLaTeX distribution with the `needspace` package
(for example TeX Live with `texlive-xetex` and `texlive-latex-extra`) and the
DejaVu fonts. From this folder:

```sh
pandoc K-SACCR_v1.3.8_User_Manual.md \
  --from markdown+tex_math_single_backslash \
  --pdf-engine=xelatex --toc --number-sections \
  -H header.tex -V geometry:margin=2cm -V fontsize=10pt \
  -V mainfont="DejaVu Sans" -V monofont="DejaVu Sans Mono" \
  --resource-path=. -o K-SACCR_User_Manual_1.3.8.pdf
```

Edit the Markdown, not the PDF. Each version of the manual has a folder of its
own under `docs/user-manual/`, named after its version; 1.3.8 is the last.
