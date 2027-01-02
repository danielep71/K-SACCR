# 🗂️ Repository Structure

[![Profile: application](https://img.shields.io/badge/profile-application-217346)](#profile-decision)
[![Model: source first](https://img.shields.io/badge/model-source--first-0969da)](#repository-layout)
[![Boundary: facade over core](https://img.shields.io/badge/boundary-facade%20over%20core-6f42c1)](#public-api-boundary)

This document is authoritative for **the project profile, where every durable
artifact belongs and the boundary between the calculation core, the public
interface and the Excel host**.
Import order and host support are owned by [`INSTALLATION.md`](../INSTALLATION.md);
how VBA is written by [`VBA_HOUSE_STYLE.md`](VBA_HOUSE_STYLE.md).

<a id="profile-decision"></a>

## 🧭 Profile decision

**K-SACCR uses the `application` profile.** Decided on 2026-10-06 in
issue #3.

| Question | Answer for K-SACCR |
| --- | --- |
| Who calls it? | A user working in the K-SACCR workbook: entering trades and netting sets, running the calculation, reading results. |
| What does it own? | The workbook: input and result sheets, the calculation engine and their startup and packaging. |
| Lifecycle | The workbook is the deliverable; it is built from the exported source in this repository. |
| Supported environments | Excel for Windows; see [supported hosts](../INSTALLATION.md#supported-hosts). |

**Why not `library`:** the end product is a workbook, with its business UI and
production packaging, not only callable functions. Choosing `library` would
have forced a profile change later.

**What stays library-like:** the calculation core is meant to be
host-independent, never touching workbook objects, so that the engine can be
tested without a workbook and reused if a library deliverable is ever wanted.
The engine imported from the prototype does not meet this yet: see
[Known deviations](#known-deviations) and #220.

<a id="repository-layout"></a>

## 📁 Repository layout

```text
.github/            workflows, issue and pull-request templates, label catalogue
                    and its scripts, Excel evidence policy
docs/               contracts, architecture, governance, evidence record
  index.html        public project landing page (GitHub Pages); WEBSITE.md is its runbook
  licenses/         third-party notices (none at present)
  assets/           images and diagrams of the documentation, with their sources
    screenshots/    pictures of a quick Excel run, named after its commit
  excel-runs/       dated records of quick Excel runs and phase benchmarks (not certifications)
  release-audits/   dated reports of the maintenance audit before a release
  corep/            COREP C 34 layouts, the mapping of their cells and its specification (#666)
  csv/              CSV input contract, its specification and blank templates
  desktop/          architecture, engine, database and coverage of the desktop application
  setup/            recorded GitHub settings
  workbook/         Ribbon contract and protection matrix of the workbook template
  methodology/      regulatory basis, support matrix, traceability, test-case format
    sources/        regulatory source documents
  user-manual/      user manual source, one folder per version (v1.0.0/, v1.0.1/, v1.0.2/, v1.1.0/, v1.2.0/, v1.3.0/, v1.3.5/, v1.3.6/, v1.3.7/, v1.3.8/)
src/                production VBA source: the only input to the workbook
  core/             calculation engine (internal)
  modules/          public worksheet functions
  workbook/         template, Ribbon source and its icons (ribbon-icons/), M_Main,
                    M_Ribbon, M_FormulaTest and the document modules
tests/              verification source and test data
  modules/          harness, shared suite kit, case runner, suites and Test_RunAll
  fixtures/         synthetic case inputs
  expected/         expected results with their reference class
  csv/              synthetic CSV input files and their expected findings
  derivations/      separate Python derivations of illustrative expected values
  accuracy-contracts.json  accuracy claimed per quantity family
tools/              static checks, case generator, VBA synchronizer and
                    exporter, one-command Excel certification, Excel
                    evidence writer and validator
examples/           example portfolios as CSV files
  pseudo-real/      the pseudo-real example portfolio, realistic in size and composition (#847)
desktop/            Python desktop application, an unfinished preview not continued after 1.3.7
  ksaccr_desktop/   the windows and pages of the application
  ksaccr_app/       the portfolio database, the settings and the runs
  ksaccr_engine/    the adapters that run the engine, the hidden Excel among them
  preview/          the preview and its launcher (#861)
```

The root holds the project documents (`README.md`, `INSTALLATION.md`,
`CONTRIBUTING.md`, `RELEASING.md`, `SECURITY.md`, `CODE_OF_CONDUCT.md`,
`CHANGELOG.md`, `LICENSE`), the released version in `VERSION`, and the
repository configuration (`.editorconfig`, `.gitattributes`, `.gitignore`,
`pyproject.toml`). `src/classes/` and `src/forms/` are reserved locations:
neither exists yet, and each is created with its first file.

| Directory | Owns | Must not own |
| --- | --- | --- |
| `src/` | Production components that go into the workbook, and the workbook template | Tests, examples, built workbooks |
| `tests/` | Test modules, synthetic fixtures, reviewed expected values | Production entry points, run output |
| `examples/` | Example portfolios as CSV files, and examples that use only the public API | Tests, real data |
| `desktop/` | The Python desktop preview and its launcher (#861), and the engine contract with its Excel/VBA adapter (#696) | Calculation logic of the workbook, real data |
| `docs/` | Contracts, architecture, [methodology](methodology/README.md) | Copies of root documents, Wiki pages |
| `tools/` | Deterministic checks, build and evidence scripts | Calculation logic |

`src/`, `tests/` and `tools/` each have a `README.md`, as do `docs/assets/`,
`docs/excel-runs/`, `docs/release-audits/`, `docs/methodology/`, `docs/methodology/sources/`,
`examples/pseudo-real/`, `desktop/preview/`, `desktop/ksaccr_engine/`, `desktop/ksaccr_app/`, `desktop/ksaccr_desktop/` and each version folder of
`docs/user-manual/`.
Subdirectories are created with their first real file, never empty.

### Production source

| Location | Holds | Visibility |
| --- | --- | --- |
| `src/core/` | Calculation engine: configuration, validation, parsing, aggregation, reconciliation, evidence encoding, shared helpers | In-project only. Every module declares `Option Private Module`. |
| `src/modules/` | Public facade: the supported entry points, constants and enums | Supported API, listed in [`PUBLIC_API.txt`](PUBLIC_API.txt) |
| `src/classes/` | Class modules, e.g. trade or netting-set objects, state managers; reserved, none yet | Status stated in each class header |
| `src/workbook/` | Exported document modules: `ThisWorkbook` and sheet modules, the macro-free template `SACCR_Template.xlsx` and the Ribbon source `customUI14.xml` ([contract](workbook/RIBBON.md)); also `M_Main`, `M_Ribbon` and `M_FormulaTest` (a [known deviation](#known-deviations)) and the Ribbon icons in `ribbon-icons/` | Host glue only; no calculation logic |
| `src/forms/` | UserForms, `.frm` beside its `.frx`, only if a form is ever needed; reserved, none yet | — |

### Wiki

The GitHub Wiki is maintained directly in its own repository, in two
sections, Regulation and Workbook. It links to files and images of this
repository only on `main`, and it is not part of this repository's source or
checks. Where it differs from the versioned documents here, the versioned
documents govern.

### Verification and examples

| Location | Holds |
| --- | --- |
| `tests/modules/` | The harness, `TEST_Kit`, the case runner, the suites, `TEST_Suite` and the benchmark |
| `tests/fixtures/` | Synthetic inputs: trades, netting sets, collateral terms |
| `tests/expected/` | Expected values per regime with their provenance ([test cases](methodology/TEST_CASES.md)) |
| `tests/derivations/` | Separate implementations that compute expected values, cited in their `derivation` |
| `tests/accuracy-contracts.json` | The [accuracy contracts](methodology/TEST_CASES.md#accuracy-contracts) of the quantity families |
| `tests/csv/` | Synthetic CSV input files and their expected findings under the [CSV contract](csv/CSV_CONTRACT.md) |
| `examples/modules/` | Example modules calling the public facade; created with the first example |

`tools/check_source.py` enforces rules 1 and 2 of the placement rules below,
and the content of a committed workbook under rule 5, on every run of
`python tools/check.py`; the others are kept by review.

## 🔀 Dependency direction

```text
src/workbook  ──▶  src/modules (facade)  ──▶  src/core
                         │                       ▲
src/classes  ◀───────────┘                       │
tests/       ────────────────────────────────────┘ (may test core directly)
examples/    ──▶  src/modules only
```

- `src/core` depends on nothing outside `src/core`. No Excel object model, no
  workbook, sheet or range access, no UI.
- `src/modules` validates inputs at the public boundary and delegates to the
  core. It holds no formulas of its own.
- `src/workbook` connects sheets and events to the facade. It does not compute.
- `tests` may call core procedures directly; `examples` may not.

<a id="public-api-boundary"></a>

## 🧩 Public API boundary

A VBA `Public` declaration is not automatically supported API.

- **Supported:** declarations in `src/modules/` listed in
  [`PUBLIC_API.txt`](PUBLIC_API.txt). Changing one is a contract change under
  [`CONTRIBUTING.md`](../CONTRIBUTING.md).
- **In-project only:** everything in `src/core/`, kept off the external surface
  by `Option Private Module`, and anything in `src/modules/` not listed in the
  manifest.
- **Never supported:** test and example modules. They are not part of the
  workbook.

The manifest lists the twelve `SACCR_*` worksheet functions in `SACCR_Formulas`.

<a id="known-deviations"></a>

### Known deviations: imported prototype engine

The engine imported from the prototype workbook `SACCR_Calculator.xlsm` keeps
its original structure until it is refactored:

| Rule | Deviation |
| --- | --- |
| `src/core` never touches Excel | `CORE_Engine` and `CORE_Util` read the input sheets and write the output sheets |
| `src/workbook` holds document modules | `M_Main`, a standard module, holds the command macros of the Ribbon and of the sheet buttons ([list](../INSTALLATION.md)), and reads and writes the reconciliation and staging sheets; `M_Ribbon`, a standard module, holds the Ribbon callbacks, which call `M_Main`; `M_FormulaTest`, a standard module, holds the macros of the FormulaTest buttons |
| Naming rules in `VBA_HOUSE_STYLE.md` | `M_Main` keeps the prototype's `M_` prefix, and `M_Ribbon` follows it; they have no role prefix of their own until they move out of the standard modules |
| Dependency direction | `CORE_Engine` calls `SACCR_*` worksheet functions in `src/modules` |
| Facade holds no formulas | `SACCR_Formulas` implements the SA-CCR formulas itself |
| `src/workbook` calls only the facade | `M_Main` calls `CORE_Engine`, `CORE_Reconcile`, `CORE_CsvReader`, `CORE_CsvSchema`, `CORE_Export`, `CORE_ImportSpec`, `CORE_Config` and `CORE_Util` directly; `M_Ribbon` also calls `CORE_Config` and `CORE_Util`. `CORE_Dashboard` is reached through the facade (`CORE_Engine.DashboardBlocks`, #675), so are `CORE_Corep` (`CORE_Engine.CorepValues`, #666) and `CORE_Reports` (`CORE_Engine.ReportOverview`, #834; `CORE_Engine.ReportCounterpartyType` and `ReportCounterpartyTypeChange`, #835; `CORE_Engine.ReportTop10` and `ReportTop10Change`, #836) |
| No module state in `src/core` | `CORE_Engine` keeps run state in module variables; `CORE_Dashboard` keeps the rows of one call of `DashboardBlocks` and releases them before it returns (#675), and `CORE_Corep` those of one call of `CorepValues` (#666); `CORE_Reports` keeps none (#834) |

`tools/check_vba_dependencies.py` enforces static module/member/type references
against these layers. Its exact source/target exceptions are recorded in
[`../tools/vba-dependency-exceptions.json`](../tools/vba-dependency-exceptions.json)
and linked to #220. Core Excel references are allowed only for the existing
`CORE_Engine` and `CORE_Util` roots/types (`Range`, `Worksheet`, `ThisWorkbook`).
A new forbidden edge fails; no wildcard exception is permitted. The facade may
accept Excel host inputs (for example `Range`) at its worksheet-function boundary;
this does not permit the core to acquire that dependency. Classes may depend on
core; forms on the facade/classes/host. Dynamic or late-bound targets still need
review, so this gate does not certify complete host independence.

Each deviation is removed by a reviewed change, not by reformatting. They
remain in the last version.

## 🚦 Placement rules

1. VBA components (`.bas`, `.cls`, `.frm`, `.frx`) live only in
   `src/core/`, `src/modules/`, `src/classes/`, `src/workbook/`, `src/forms/`,
   `tests/` or `examples/`.
2. Every standard module in `src/core/` declares `Option Private Module`.
3. Test and example modules never go into the production import set.
4. Fixtures are synthetic; never commit real trades, counterparties or
   portfolios.
5. Workbooks are built from source and never committed, except at an exact
   path explicitly re-included in `.gitignore`. The one such path is
   `src/workbook/SACCR_Template.xlsx`, the macro-free template that holds the
   sheets, formulas, named ranges and buttons; it contains no VBA project and
   no document properties (`docProps/`).
6. A new location for VBA components, fixtures or the workbook becomes
   contractual only when this document, the directory README,
   `INSTALLATION.md` and the checks are updated together. Documentation
   folders such as `docs/assets/` and `docs/user-manual/` need only this
   document and their own README.

Rules 1 and 2, and the content of a committed workbook under rule 5, are
enforced by `tools/check_source.py`; the others by review.

## 📚 Directory guides

- [`../src/README.md`](../src/README.md)
- [`../tests/README.md`](../tests/README.md)
- [`assets/README.md`](assets/README.md)
- [`methodology/README.md`](methodology/README.md)
- [`methodology/sources/README.md`](methodology/sources/README.md)
- [`user-manual/v1.0.0/README.md`](user-manual/v1.0.0/README.md)
- [`user-manual/v1.0.1/README.md`](user-manual/v1.0.1/README.md)
- [`user-manual/v1.0.2/README.md`](user-manual/v1.0.2/README.md)
- [`user-manual/v1.1.0/README.md`](user-manual/v1.1.0/README.md)
- [`user-manual/v1.2.0/README.md`](user-manual/v1.2.0/README.md)
- [`user-manual/v1.3.0/README.md`](user-manual/v1.3.0/README.md)
- [`user-manual/v1.3.5/README.md`](user-manual/v1.3.5/README.md)
- [`user-manual/v1.3.6/README.md`](user-manual/v1.3.6/README.md)
- [`user-manual/v1.3.7/README.md`](user-manual/v1.3.7/README.md)
- [`user-manual/v1.3.8/README.md`](user-manual/v1.3.8/README.md)
- [`../tools/README.md`](../tools/README.md)
- [`../examples/pseudo-real/README.md`](../examples/pseudo-real/README.md)
- [`../desktop/preview/README.md`](../desktop/preview/README.md)
- [`../desktop/ksaccr_engine/README.md`](../desktop/ksaccr_engine/README.md)
- [`../desktop/ksaccr_app/README.md`](../desktop/ksaccr_app/README.md)
- [`../desktop/ksaccr_desktop/README.md`](../desktop/ksaccr_desktop/README.md)

---

**Structure principle:** one home per responsibility, the engine never touches
Excel, and only the facade is supported API.
