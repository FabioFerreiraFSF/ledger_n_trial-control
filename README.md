# Ledger and Trial Balance Control

[![tests](https://github.com/FabioFerreiraFSF/ledger_n_trial-control/actions/workflows/tests.yml/badge.svg)](https://github.com/FabioFerreiraFSF/ledger_n_trial-control/actions/workflows/tests.yml) ![Python](https://img.shields.io/badge/python-3.10%2B-blue) ![License: MIT](https://img.shields.io/badge/license-MIT-green)

**English** | [Português](README.pt-BR.md)

**Review the month-end close in minutes, not line by line.** This Python tool reads the trial balance and general ledger PDFs that the accountant sends every month. It builds Excel workbooks that show what changed, how each account moved and which entries look posted to the wrong account.

![Monthly control, January to December, built from the fictional sample data](docs/monthly_control.png)

> This is a cleaned, generic version of a tool I run in production for a financial services group. All companies, people and numbers in this repository are fictional.

## The problem

Many companies outsource their accounting and receive the books as PDFs. The finance team then has to answer three questions by eye, every month:

1. The accountant sent a new version of March. **What changed?**
2. Marketing doubled in April. **Which accounts moved, and by how much?**
3. The phone bill is in Software this month. **Which other entries are in the wrong account?**

## What it does

| Function | Input | Output |
| --- | --- | --- |
| 1. Compare versions | Two trial balances of the same month | Report with every account added, removed or changed |
| 2. Monthly control | One or more trial balances | One workbook per company and year: a column per month, with arrows, Δ % and totals, plus an income statement |
| 3. Ledger control | One or more ledgers | Every entry of the year, three classification alerts and a list of issues to follow up |

Every label in Excel is bilingual, English and Portuguese, so the same workbook works for a local accountant and an international head office.

<details>
<summary>Screenshot: comparison of two versions of March</summary>

![Comparison of two versions of the same month](docs/comparison.png)

</details>

### All months side by side

In the control, income statement and variations sheets, the Δ % columns are grouped. Click **1** above the columns to hide all of them and see the months side by side, and **2** to show them again. The next run keeps your choice.

<details>
<summary>Screenshot: the full year with the Δ % columns hidden</summary>

![Monthly control with the twelve months side by side](docs/monthly_control_all_months.png)

</details>

### Income statement

The monthly workbook has a second view of the same numbers: the P&L accounts arranged from gross revenue to net income, with EBITDA. Every value is a formula linked to the control sheet, and a check row proves that both give the same result. The structure is a list in [`config.py`](ledger_trial_control/config.py).

![Income statement with the Δ % columns hidden](docs/income_statement.png)

### The three ledger alerts

| Alert | Example planted in the sample data |
| --- | --- |
| Same supplier in different accounts | MetroCab rides in Travel instead of Local transport |
| Similar description in different accounts | Office coffee in Office supplies instead of Pantry |
| Recurring entry missing | The cleaning company, billed every month, has no entry in May |

![Issues found in the sample data](docs/ledger_issues.png)

Each issue has a status that survives every run:

- **Open**: found by the program, waiting for a review.
- **Resolved**: set by the program when the corrected ledger is processed and the entry is no longer there.
- **Accepted**: set by you when the entry is right. It leaves the alert sheets, and your note is kept.

```mermaid
flowchart LR
    A[Ledger PDF] --> B[Program finds<br/>an issue: Open]
    B --> C{Is the entry<br/>right?}
    C -->|yes| D[You set it<br/>to Accepted]
    C -->|no| E[Accountant corrects it<br/>and exports the month again]
    E --> F[New PDF replaces<br/>the month]
    F --> G[Issue becomes<br/>Resolved]
```

## Quick start (2 minutes, no real data needed)

Requires Python 3.10 or newer.

```bash
git clone https://github.com/FabioFerreiraFSF/ledger_n_trial-control.git
cd ledger_n_trial-control
python -m venv .venv
.venv\Scripts\activate          # Windows  (macOS/Linux: source .venv/bin/activate)
pip install -r requirements.txt
python -m ledger_trial_control demo
```

The demo runs the three functions on a full year (January to December 2026) of the fictional **Northwind Advisory Group**, and then processes a corrected March to show two issues being resolved. Open the results in `demo_output/controls/` and `demo_output/reports/`.

```
--- 3. Ledger control
  Issues: 10 open, 0 accepted, 0 resolved
--- 4. The accountant corrected one month: process it again
  2026-03: month replaced (5 accounts changed)
  Issues: 8 open, 0 accepted, 2 resolved
```

## Daily use

Start the watcher and drop PDFs into the folder of the function you want:

```bash
python -m ledger_trial_control
```

```
workspace/
├── inbox/
│   ├── 1_compare_versions/     <- two PDFs of the same month
│   ├── 2_monthly_control/      <- trial balances
│   └── 3_ledger_control/       <- ledgers, one month per PDF
├── controls/                   <- the workbooks (and backup/)
├── reports/                    <- version comparisons
├── processed/                  <- PDFs already read
└── errors/                     <- PDFs refused, with the reason in error.txt
```

Or run one function at a time:

```bash
python -m ledger_trial_control compare march_v1.pdf march_v2.pdf
python -m ledger_trial_control monthly january.pdf february.pdf
python -m ledger_trial_control ledger  ledger_january.pdf
python -m ledger_trial_control rebuild      # apply a status or a limit changed in Excel
```

Company names for the files, highlight limits, income statement structure, chart of accounts groups and alert settings are in [`config.py`](ledger_trial_control/config.py).

## Why the numbers can be trusted

- **Every PDF is checked before it is used.** Opening + debit − credit = closing on each account, debits = credits, assets = liabilities + result, and the sum of the entries = the total printed in the PDF. The results are in the *Validation* sheet.
- **The two reports check each other.** The *Ledger Check* sheet compares the trial balance with the ledger, account by account.
- **Exact arithmetic.** Amounts are read as `Decimal`, never as floating point.
- **Nothing is lost.** Running a month again replaces it and logs what changed. The previous workbook goes to `backup/` before every save, and a file open in Excel is never overwritten.
- **Tests compare the parsers with a simulator.** The sample PDFs come from a double-entry simulator, so each entry read is compared with the entry posted.

## Reading difficult PDFs

The accounting system's PDFs have no table structure, and some traps: invisible grey copies of the text, descriptions on several lines, names cut by the column, and accounts missing from the trial balance because they open and close the month at zero. The parsers work with the position, color and font of each piece of text, and the missing accounts are filled in from the ledger. The samples reproduce these traps.

## Project structure

```
ledger_trial_control/
├── pdf_text.py              text position, amounts, header and period
├── trial_balance.py         trial balance parser and checks
├── ledger.py                general ledger parser and checks
├── compare.py               differences between two versions
├── income_statement.py      P&L accounts from gross revenue to net income
├── analysis.py              supplier recognition and the three alerts
├── labels.py                every bilingual label, in one place
├── *_workbook.py            the three Excel outputs
└── app.py                   the three functions and the folder watcher
scripts/make_samples.py      fictional company: simulator and PDF printers
tests/                       pytest suite, run by GitHub Actions
```

## Limits

- It reads one layout: the *Balancete* and *Razão* reports of a Brazilian accounting system, with text in Portuguese. For another system, adapt `trial_balance.py` and `ledger.py`; the rest only uses their output.
- Scanned PDFs (images) are not supported.
- The alerts are suggestions. They compare entries with each other and do not know your accounting policy.

## License

[MIT](LICENSE)
