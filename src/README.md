# 🧩 Production Source

`src/` holds the production VBA source and the macro-free workbook template:
the only inputs from which the K-SACCR workbook is built. Layout, visibility and
dependency rules, including what each subdirectory holds, are defined in
[`docs/REPOSITORY_STRUCTURE.md`](../docs/REPOSITORY_STRUCTURE.md).

Current source:

- `core/CORE_Config.bas`: sheet names, the workbook names of the tables,
  column numbers, parameter codes and error numbers;
- `core/CORE_Corep.bas`: the cells of the COREP C 34 sheets that a run
  fills, computed from the rows of the output and input sheets that `M_Main`
  reads (#666); it reads no sheet;
- `core/CORE_CsvReader.bas`: the reading of a CSV file of the contract
  (Trades, NettingSets, Counterparties, BankNettingSets, BankTrades, RunHistory or ResultsHistory) under the [CSV input contract](../docs/csv/CSV_CONTRACT.md); it writes no
  sheet;
- `core/CORE_CsvSchema.bas`: the CSV input contract for the reader, generated
  from `docs/csv/contract.json` by `tools/generate_csv_vba.py`;
- `core/CORE_ImportSpec.bas`: the CSV import specification page and its
  example files, generated from `docs/csv/contract.json` by
  `tools/generate_csv_vba.py`, for **Import specification...** on the Ribbon
  and the **Export import specifications** button;
- `core/CORE_Dashboard.bas`: the blocks of the Dashboard, computed from the
  rows of the output sheets that `M_Main` reads (#675); it reads no sheet;
- `core/CORE_Engine.bas`: the calculation of EAD per netting set, which reads
  the input sheets and writes the output sheets;
- `core/CORE_Export.bas`: the CSV encoding of the evidence report and the text
  of the formatted run report (#259); it reads no sheet;
- `core/CORE_Reconcile.bas`: the comparison of a bank's figures with Results
  and TradeCalc; it reads no sheet;
- `core/CORE_Reports.bas`: the figures of the views of the Reports sheet,
  computed from the run's totals and netting sets and the rows of
  RunHistory and ResultsHistory that `M_Main` reads: the change and the
  history of the Overview (#834), the figures by counterparty type and
  their change against the previous recorded period (#835), the ten largest
  counterparties (#836), the limit figures (#837), and the check
  that the rows of ResultsHistory add up to RunHistory (#1011); it reads no
  sheet;
- `core/CORE_Util.bas`: value conversions, keyed lookups and sheet helpers;
- `modules/SACCR_Formulas.bas`: the public `SACCR_*` worksheet functions,
  listed in [`docs/PUBLIC_API.txt`](../docs/PUBLIC_API.txt);
- `workbook/M_Main.bas`: the command macros, the CSV check macros, the
  automation entry points and status functions, and the reading and writing
  of the reconciliation sheets, the staging sheets (`Import_NettingSets`,
  `Import_Trades`), the RunHistory sheet of the recorded run totals (#832),
  the ResultsHistory sheet of their netting sets (#1011) and the evidence
  file;
- `workbook/M_Ribbon.bas`: the callbacks of the K-SACCR Ribbon tab, which
  call the `M_Main` macros and read the status cells
  ([contract](../docs/workbook/RIBBON.md));
- `workbook/customUI14.xml`: the Ribbon source, which the template carries
  as its `customUI/customUI14.xml` part (`tools/ribbon_template.py`);
- `workbook/ThisWorkbook.cls` and the `sh*.cls` sheet modules: the document
  modules, which hold only `Option Explicit`, but for the change handlers of
  `shImportNettingSets` and `shImportTrades`, which mark a staging sheet as
  edited, and their activation handlers, which refresh its status (#210),
  and the events of `ThisWorkbook`, which refresh the Ribbon tab on
  activation and after an edit, keep its pointer out of every saved file
  (#216), and save the navigation bar shown even while it is hidden
  (#620);
- `workbook/SACCR_Template.xlsx`: the 36 visible sheets, in tab order (Cover, Home, Params,
  Counterparties, NettingSets, Trades, Import_NettingSets, Import_Trades, Dashboard, Reports, Results,
  Limits, HedgingSets, Buckets, TradeCalc, Checks, RunHistory, ResultsHistory, BankNettingSets,
  Reconciliation, BankTrades, TradeReconciliation, ReconSummary, the eight COREP C 34 sheets
  C_34.02.a(0001) to C_34.10, Calculator, TestCatalogue, FormulaTest, Basel_vs_CRR,
  README), and the hidden Lists sheet of the drop-down lists (countries #863,
  currencies #875), with their
  formulas, named ranges, data validation, buttons and the Ribbon part, and no
  VBA project or document properties.

The engine does not yet follow every rule of the layout: `CORE_Engine` and
`CORE_Util` read and write worksheets from `src/core`, and `M_Main` is a
standard module kept with the workbook glue because the Ribbon and the
staging-sheet buttons call it.
See [known deviations](../docs/REPOSITORY_STRUCTURE.md#known-deviations).

Do not place tests, examples, built workbooks or generated output here.
