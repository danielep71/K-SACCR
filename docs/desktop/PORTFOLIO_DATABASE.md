# 🗄️ Portfolio database of the desktop application

Status: an unfinished preview, not completed and not continued after 1.3.7
([decision record](ARCHITECTURE.md)). This page describes what the code does today.

The desktop application keeps each portfolio in one SQLite file (#865):
counterparties, netting sets, trades, the bank's own figures and the runs
made on them. SQLite is Python's own `sqlite3`: no server, no installation,
one file the user can copy. The workbook is unchanged: it keeps its own
checks between its sheets (#864) and stays one file.

| Item | Value |
| --- | --- |
| Module | [`desktop/ksaccr_app/portfolio_store.py`](../../desktop/ksaccr_app/portfolio_store.py) |
| Schema | [`portfolio-schema.sql`](portfolio-schema.sql), generated from the [CSV contract](../csv/CSV_CONTRACT.md) |
| Gate | `python tools/portfolio_schema.py --check`, run by `tools/check.py` |
| File | `portfolio.sqlite` in the data folder, or the file chosen as **Portfolio file** on Calculation |
| Schema version | `PRAGMA user_version` = 1; `PRAGMA application_id` = `0x4B534352` |

## 📐 One definition: the CSV contract

The tables follow from [`docs/csv/contract.json`](../csv/contract.json), so
the workbook, the CSV files and the database share one definition:

| Contract file | Table | Key | Foreign key |
| --- | --- | --- | --- |
| Counterparties | `counterparties` | `counterparty_id` | — |
| NettingSets | `netting_sets` | `netting_set_id` | `counterparty_id` → `counterparties` |
| Trades | `trades` | `trade_id` | `netting_set_id` → `netting_sets` |
| BankNettingSets | `bank_netting_sets` | `netting_set_id` | — |
| BankTrades | `bank_trades` | `trade_id` | — |

Each table has one text column per contract column, in the contract's order,
and three more:

- `position`, the record's place in its file, so that an export writes the
  records in the order they came;
- `record_key`, the key folded to upper case as the contract compares keys
  (`csv_contract.fold`), the primary key;
- for each reference the contract marks `"database": "enforced"`, a column
  `<column>_key` with the folded value, which is the foreign key. A blank
  reference, such as a netting set without a counterparty ID, is `NULL`:
  not linked.

`PRAGMA foreign_keys = ON` is set on every connection, so the database itself
refuses an orphan, also from a program that writes around the application.
`CHECK` constraints refuse a blank required field, a code or flag outside its
allowed values, a currency, country or LEI of the wrong form, a date that is
not `yyyy-mm-dd` within the contract's limits, a reserved netting-set key, an
identifier with `|` or `#`, and a text longer than its type allows. The
contract's reference implementation still checks every value first: the
constraints are the database's own guard, not the only one. The referring
columns are indexed.

Values are kept as the contract's text, exactly as a CSV file holds them, so
a portfolio moves between the workbook, its CSV files and the database
without loss: the pseudo-real examples of #847 go through the database and
come back byte for byte, apart from line ends (`tools/test_portfolio_store.py`).

### What the database refuses that the workbook only reports

| Case | Workbook | Application |
| --- | --- | --- |
| A trade leg on a netting set that is not there | `ERROR TR-NETTING-SET`, import refused | Refused |
| A netting set naming a counterparty ID that is not there | `WARNING NS-COUNTERPARTY-UNKNOWN`, EAD unchanged | Refused: add the counterparty first, or leave the ID blank (decision, #865) |
| A bank figure for a netting set or trade that is not in the portfolio | Reported by the reconciliation | Kept: the bank's files are compared, not linked |

The `database` value of each reference in the contract says which of its
references the database enforces; the gate fails when it is neither
`enforced` nor `not enforced`.

## 🔁 Import, export and runs

- **Import a folder** reads the contract's CSV files, the bank's two files
  included, as the workbook reads them: a file is accepted or rejected as a
  whole, and the whole folder is written to the database in one transaction
  or not at all.
- **Export** writes the five files, the bank's files even when empty, so that
  an export folder never keeps an older file beside them.
- **Each change** on an input page is saved at once: only the records that
  changed are written, in one transaction. A change the database refuses is
  undone and told on the page.
- **A run** writes the portfolio as the contract's CSV files to
  `run-inputs` in the data folder, the bank's files only when there are
  bank figures, and the run copies them again before the engine reads them.
- **The run is kept** in the file when it ends: its identifier, state,
  times, engine and version, the inputs' fingerprint and each file's name,
  size and SHA-256 (`run_inputs`), the run settings, the parameters the
  request sent and the parameter set read back from the engine
  (`run_parameters`), and the whole run document as the JSON export writes it,
  compressed (`runs.document`). A result is therefore traceable as in the
  evidence CSV.
- **The recorded runs** (History page, #1014) are kept in the `history`
  table: one row per file, RunHistory and ResultsHistory, holding the CSV
  contract v7 document the workbook would export. Recording a run, or
  importing a folder, replaces them in one transaction; they are given to
  the engine before each run (schema version 2).

## 🧬 Schema version and migration

The file records its schema version in `PRAGMA user_version` and, per table,
the digest of the definition it was built with (`ksaccr_meta`). When the
application opens a file:

| File | What happens |
| --- | --- |
| None at the path | A new, empty portfolio file is created |
| Of the current version and contract | Opened as it is |
| Of an earlier version, or built from an earlier contract | Copied next to itself as `<name>.before-v<N>-<date>-<time>.sqlite`, then migrated in one transaction; when the copy cannot be made, refused unchanged |
| Of a later version | Refused, unchanged: a later K-SACCR made it |
| Not a SQLite file, or not a K-SACCR portfolio | Refused, unchanged |

A migration applies the schema steps from the file's version to the current
one (`MIGRATIONS` in the module), then rebuilds each table whose contract
definition changed: its records are copied, a new column is blank, a new
reference column is filled from the column it folds, and a column the
contract no longer has is dropped only when it is blank everywhere. The
foreign keys are checked before the transaction commits. A record that the
new definition refuses stops the migration and leaves the file as it was.

**Changing the schema.** A change of the contract changes the generated
schema, so the gate fails until `python tools/portfolio_schema.py --write`
writes the new `portfolio-schema.sql`. A change that a table rebuild cannot
make (renaming a column, splitting a table) needs a step: raise
`SCHEMA_VERSION`, add the step to `MIGRATIONS` under the version it starts
from, and test it from a file of the previous version.

## 💾 Back-up

- **Back up** next to the portfolio file on Calculation writes a consistent
  copy of the whole file, runs included, while it is open (SQLite's backup).
- With the application closed, copying the file is a back-up as well.
- To go back to a copy, choose it as the **Portfolio file**.
- The copy made before a migration stays next to the file until the user
  removes it.

## 📦 The CSV folder of earlier versions

Before #865 the application kept the portfolio as CSV files in a folder,
`portfolio` in the data folder by default. When a new portfolio file is
created and that folder holds a portfolio, the application reads it into the
file once and leaves the folder as it was. A folder the database refuses,
for example a netting set naming a counterparty that is not on
Counterparties, is not read: the input pages say why, and the folder can be
imported once corrected.

## 🚫 Not in scope

No database in the workbook, no server database, no several users on one
file: one application writes a portfolio file at a time.
