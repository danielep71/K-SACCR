### 🎯 Problem and user

The example files of K-SACCR are small: the demonstration portfolio and the two examples of the import specification. A user who tries the workbook, and the checks that measure it at scale, have no portfolio of a realistic size and mix. The production reconciliation of #667 used a real bank portfolio (about 900 netting sets and 4,300 trades), which cannot be published.

### 🧩 Requested behavior

- **Example files.** NettingSets and Trades CSV files of a realistic size, and the counterparty file of #831 and bank files for a reconciliation where they help, built from the real portfolio:
  - **sanitized:** every identifier and counterparty name replaced by an invented one, amounts rescaled by random factors, dates shifted, so that no trade, counterparty or position of the bank can be recognised;
  - **modified:** trades changed so that the files do not reproduce the portfolio's structure one for one;
  - **supplemented:** synthetic trades for what the portfolio lacks, such as credit and commodity trades, margined netting sets and CCP exposures.
- **Where it is done.** The sanitizing runs on the owner's machine, with a script in `tools/` that reads the real files and writes the sanitized ones. The real files, any mapping from real to invented identifiers, and the random seed never enter the repository; the owner reviews the output before it is committed.
- **The examples of the import specification** (owner, 2026-11-28): the example NettingSets file names counterparty `CP-001`, which is not among the demonstration counterparties, so a run of the examples gives one WARNING `NS-COUNTERPARTY-UNKNOWN` (seen in the protection checks of #855). Make the examples consistent, with an example Counterparties file or an ID the demonstration has, so that the example run has no warning, and update any check that records it.
- **Checks.** The files import `VALID` through the staging sheets, and Run SA-CCR uses them with no error that is not intended. The documentation says how they were built, without the secrets, and what they are fit for: examples and scale tests, not validation.

### 🏁 Acceptance criteria

- [ ] The sanitized files are in the repository with a README, and no real identifier, name or amount of the bank's portfolio appears in them (owner's review, recorded in the pull request).
- [ ] The sanitizing script is in `tools/`, without the seed or any real data, and documented.
- [ ] The files import `VALID` and run; the run's totals and errors are recorded.
- [ ] A run of the import-specification examples gives no warning.
- [ ] `python tools/check.py` passes; CHANGELOG entry.

### 📐 Scope and non-goals

Example data and its tooling only. No change to any calculation; the files are not validation evidence.

### 🔗 Dependencies and blocking status

None blocking. #831 adds the counterparty file, which the examples include once it exists. The production reconciliation (#667) is the source of the real portfolio.

### 💥 Compatibility impact

New files only.

## 📅 Planning dates

- **Planned start date:** 2026-11-30
- **Target completion date:** 2026-12-11
- **Milestone deadline:** 2026-12-13

Added on 2026-11-28. Dates use Europe/Rome and are planning targets, not actual execution dates or completion evidence. Replan explicitly if verification slips.