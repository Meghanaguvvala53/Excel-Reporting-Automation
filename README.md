<p align="center">
  <img src="assets/header.svg" alt="excel-reporting-automation" width="100%">
</p>

<br/>

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.11+-10b981?style=flat-square&logo=python&logoColor=white"/>
  &nbsp;
  <img src="https://img.shields.io/badge/OpenPyXL-formatted%20Excel-217346?style=flat-square"/>
  &nbsp;
  <img src="https://img.shields.io/badge/outputs-5%20sheet%20workbook-2563EB?style=flat-square"/>
  &nbsp;
  <img src="https://img.shields.io/badge/schedule-monthly-f59e0b?style=flat-square"/>
  &nbsp;
  <img src="https://img.shields.io/badge/tests-9%20passing-22c55e?style=flat-square"/>
</p>

<br/>

> At every finance team I have been part of, month-end close follows the same ritual. Export three reports. Open the master workbook. Copy-paste into the right tabs. Refresh all pivot tables. Fix the broken cell references. Reformat the headers. Send it out. Three hours, minimum, every single month.
>
> This pipeline replaces that ritual with one command.

<br/>

## What it replaces

<p align="center">
  <img src="assets/architecture.svg" alt="architecture" width="100%">
</p>

<br/>

## What gets generated

A single formatted Excel workbook with five sheets, built from three source CSVs in under 10 seconds:

| Sheet | Contents |
|:---|:---|
| Executive Summary | YTD KPI cards + monthly P&L summary table |
| Monthly P&L | Full income statement with EBITDA margin color scale |
| Department Expenses | Pivot-style breakdown by department and cost category |
| Revenue by Product | Product mix with revenue share data bars |
| Cost per Head | Headcount efficiency by department |

An HTML email digest is also generated on every run, ready to paste into any email client. Set `EMAIL_TO` in `.env` to send it automatically.

<br/>

## Quick start

```bash
pip install -r requirements.txt

python seed_data.py      # generates sample: 516 sales, 432 expenses, 72 headcount rows
python run.py            # builds the Excel workbook and email digest
```

The report lands in `output/finance_report_YYYY-MM-DD.xlsx`.

To run on a **monthly schedule** (1st of every month at 07:00):

```bash
python run.py --schedule
```

To send the email digest automatically, copy `.env.example` to `.env` and fill in your SMTP credentials:

```bash
cp .env.example .env
# set EMAIL_FROM, EMAIL_TO, SMTP_HOST, SMTP_USER, SMTP_PASSWORD
python run.py --email
```

Tests:

```bash
pytest
```

<br/>

## Project structure

```
excel-reporting-automation/
├── assets/                  # README visuals
├── data/                    # source CSVs (seeded)
├── seed_data.py             # generates sample company data
├── transform.py             # P&L, dept rollup, product mix, cost per head
├── report.py                # builds the 5-sheet Excel workbook
├── dispatch.py              # email digest + SMTP send
├── run.py                   # orchestrator + monthly scheduler
└── tests/test_transform.py  # validates transformation logic
```

<br/>

## Challenges and learnings

**The `reset_index()` rename was silent.** After grouping by Period and converting to timestamp, `reset_index()` produced a column called `date` instead of `month`. Everything ran without error but downstream code failed on a `KeyError: 'month'`. Explicit rename mapping fixed it. The lesson is to print column names immediately after any reset or merge, not after several chained operations have run.

**Conditional formatting needs cell range strings not DataFrame slices.** OpenPyXL's `conditional_formatting.add()` takes a string like `"H4:H16"` but the range end depends on how many rows the DataFrame has, which varies with the data. Building the range string dynamically from `len(df)` rather than hardcoding it makes the formatting survive when the source data changes month to month.

**Email without credentials should still produce output.** The first version of `dispatch.py` raised an exception when `EMAIL_TO` was not set, which meant the whole pipeline crashed during a dry run. The fix was to always write the digest HTML to disk first, then attempt SMTP only if credentials exist. The report being saved locally is the primary output; email is a bonus delivery mechanism.

<br/>

## Stack

Python, Pandas, OpenPyXL, smtplib, schedule

<br/>

<p align="center">
  <sub>MIT license &nbsp;·&nbsp; sample data is fully synthetic</sub>
</p>
