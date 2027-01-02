# K-SACCR user manual, version 1.3.7

The source of the user manual for K-SACCR 1.3.7. The PDF built from it is
attached to the
[1.3.7 GitHub Release](https://github.com/danielep71/K-SACCR/releases/tag/v1.3.7);
it is not stored in this repository.

| File | Contents |
| --- | --- |
| [`K-SACCR_v1.3.7_User_Manual.md`](K-SACCR_v1.3.7_User_Manual.md) | The manual, in pandoc Markdown |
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

Written for 1.3.7, released on 2026-12-31, the last public release. Started
from the 1.3.6 manual and updated for the changes of 1.3.7:

- **Clear staging** (#1091): the button of the two staging sheets, the two
  entries of the Import CSV menu with their keytips and macros, what they
  clear and keep, and the entry point `ClearStaging_Silent`; it replaces the
  header-only file as the way to empty a staging sheet in the procedures, the
  troubleshooting table, the limitations and the checklist;
- the **Calculator** (#1092): `Rejected` in the check rows, with the reason in
  the *Rule and reference* column;
- the **COREP C 34** cells of the simplified SA-CCR and of the original
  exposure method, grey with their reason in a note (#1096);
- the reconciliation tiles and `ReconSummary` in manual calculation (#1096);
- the **example workbook** delivered beside the workbook (#1093);
- **K-SACCR Desktop** as an unfinished preview, not continued after 1.3.7;
- *Moving inputs from 1.3.6* in place of *Moving inputs from 1.3.5*, and the
  last public release in the texts on versions;
- a correction: the section on the input fingerprint said that 1.3.5 and 1.3.6
  give the same inputs the same fingerprint. They do not, as *Moving inputs
  from 1.3.5* of the 1.3.6 manual says: since 1.3.6 it includes the limit
  levels of `Params`.

The screenshots are retaken from the 1.3.7 workbook: the navigation bar has its
link to the `Calculator`, and the picture of `Import_NettingSets` the **Clear
staging** button. The `Calculator`, `Counterparties`, a COREP sheet and the
K-SACCR tab are described in text only; the first three are pictured in
`docs/assets`.

As before, the manual is written for someone who receives only the workbook
`K-SACCR_1.3.7.xlsm`, the example workbook and `SHA256SUMS.txt`: it does not mention the source
repository, building the workbook from source or the release process, and of
the testing it gives only the summary result. K-SACCR Desktop is described
only as programs outside the workbook. It quotes no input fingerprint and no
total of the demonstration portfolio, which change with the template. The
release's PDF is built from this folder at the release tag, and its SHA-256
is listed in the release's `SHA256SUMS.txt`. The 1.0.0, 1.0.1, 1.0.2, 1.1.0,
1.2.0, 1.3.0, 1.3.5 and 1.3.6 manuals stay as released in
[`../v1.0.0/`](../v1.0.0/README.md), [`../v1.0.1/`](../v1.0.1/README.md),
[`../v1.0.2/`](../v1.0.2/README.md), [`../v1.1.0/`](../v1.1.0/README.md),
[`../v1.2.0/`](../v1.2.0/README.md), [`../v1.3.0/`](../v1.3.0/README.md),
[`../v1.3.5/`](../v1.3.5/README.md) and [`../v1.3.6/`](../v1.3.6/README.md).

**Corrected on 2026-12-31** (#1095), after the release: the RunHistory and
ResultsHistory files are new in 1.3.6, not 1.3.7; the staging sheets have five
buttons, not four; one reference names the section *Moving inputs from 1.3.6*.

**Corrected on 2027-01-02:** the check of the delivered workbook names the five
buttons of the staging sheets, not four; the workbooks before 1.3.7 are built from
their tags, as they are no longer attached to their releases; the caption under the
picture of Checks is printed again.

1.3.8 corrects this version and replaces it as the last public release (#1129):
read its [manual](../v1.3.8/README.md).

The released PDF is unchanged, so a PDF built from this folder now differs
from it in these passages.

## Building the PDF

Requires pandoc 3 and a XeLaTeX distribution with the `needspace` package
(for example TeX Live with `texlive-xetex` and `texlive-latex-extra`) and the
DejaVu fonts. From this folder:

```sh
pandoc K-SACCR_v1.3.7_User_Manual.md \
  --from markdown+tex_math_single_backslash \
  --pdf-engine=xelatex --toc --number-sections \
  -H header.tex -V geometry:margin=2cm -V fontsize=10pt \
  -V mainfont="DejaVu Sans" -V monofont="DejaVu Sans Mono" \
  --resource-path=. -o K-SACCR_User_Manual_1.3.7.pdf
```

Edit the Markdown, not the PDF. Each version of the manual has a folder of its
own under `docs/user-manual/`, named after its version.
