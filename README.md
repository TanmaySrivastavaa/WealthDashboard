<p align="center">
  <img src="assets/banner.png" alt="Wealth Analytics banner" width="100%">
</p>

<p align="center">
  <img alt="Python" src="https://img.shields.io/badge/Python-3.10%2B-3776AB?style=flat-square&logo=python&logoColor=white">
  <img alt="Tests" src="https://img.shields.io/badge/tests-51%20passing-2ea44f?style=flat-square&logo=pytest&logoColor=white">
  <img alt="Type" src="https://img.shields.io/badge/type-personal%20project-6f42c1?style=flat-square">
  <img alt="Privacy" src="https://img.shields.io/badge/privacy-blur%20mode%20built--in-0aa06e?style=flat-square">
  <img alt="Built with Claude" src="https://img.shields.io/badge/built%20with-Claude-D97757?style=flat-square">
</p>

<p align="center"><i>A single, self-contained dashboard that turns scattered financial paperwork into one live view of net worth — built as a real, actively-used personal system, not a demo.</i></p>

---

## Why This Exists

Every year the same paperwork piles up in a dozen different formats — bank e-statements, mutual fund CAS PDFs, ULIP consolidated statements, demat holding sheets, insurance policy documents, tax reports — and none of it talks to any of the others. This project parses all of it into one structured dataset and renders it as a single browser-based dashboard, with live market pricing layered on top so the numbers are current, not just a snapshot from whenever the last statement arrived.

It has been in continuous, real use for months, refreshed on every new statement.

## Features

- **Unified parsing** of bank/card statements (PDF, CSV, XLSX), mutual fund CAS reports, ULIP statements, and demat holdings into one dataset
- **Rule-based transaction classifier** (`classify.py`) — tags spend by category, routes family self-transfers correctly, with a 51-test suite guarding every rule
- **Live pricing layer** — mutual fund NAVs, gold/silver spot price, and demat equity prices refresh independently of the main dashboard build
- **ULIP XIRR calculation** from premium payment history and current fund value
- **Daily net worth history**, tracked automatically on every rebuild, so long-term trend is chartable
- **Six focused dashboard views** — Home, Mutual Fund Central, ULIP, Insurance, Income Tax, Bank/Spend Analytics — each filterable and searchable
- **Privacy Mode** — a single toggle blurs every number on screen, so the dashboard can be shown, screen-shared, or recorded without exposing real figures

## Architecture

<p align="center">
  <img src="assets/architecture-diagram.png" alt="Architecture: source documents to dashboard pipeline" width="100%">
</p>

See [`architecture.html`](architecture.html) for the full interactive walkthrough.

## Screenshots

> Captured directly from the live dashboard with **Privacy Mode** enabled. Each image is cropped to the top summary-card region only — every figure shown is fully blurred, and no charts, tables, or account-photo elements are included.

<table>
<tr>
<td width="50%"><img src="screenshots/01-home-overview.png" alt="Home overview - all six dashboards at a glance"><br><sub align="center">Home — all six dashboards at a glance</sub></td>
<td width="50%"><img src="screenshots/02-wealth-analytics.png" alt="Wealth Analytics KPIs"><br><sub align="center">Wealth Analytics</sub></td>
</tr>
<tr>
<td width="50%"><img src="screenshots/03-mutual-fund-analytics.png" alt="Mutual Fund Analytics KPIs"><br><sub align="center">Mutual Fund Analytics</sub></td>
<td width="50%"><img src="screenshots/04-insurance-analytics.png" alt="Insurance Analytics KPIs"><br><sub align="center">Insurance Analytics</sub></td>
</tr>
<tr>
<td width="50%"><img src="screenshots/05-income-tax-analytics.png" alt="Income Tax Analytics KPIs"><br><sub align="center">Income Tax Analytics</sub></td>
<td width="50%"><img src="screenshots/06-spend-analytics.png" alt="Spend Analytics KPIs"><br><sub align="center">Spend Analytics</sub></td>
</tr>
</table>

## Tech Stack

**Language:** Python (pandas, openpyxl)
**Testing:** pytest — 51 tests covering the classification engine, running on every push via GitHub Actions across Python 3.10–3.12
**Output:** a single self-contained HTML/CSS/JS bundle per dashboard — no server, no database, opens directly in any browser
**Design principle:** parsing, classification, computation, and presentation are cleanly separated (`classify.py`, `utils/loader.py`, `utils/calculations.py`, `app.py`), so a new statement format only ever touches one file

## Project Structure

```
├── app.py                    # Orchestrates parsing → computation → dashboard output
├── config.py                 # All file paths and constants, centralised
├── classify.py                # Rule-based transaction classifier (unit tested)
├── update_mf_navs.py           # Refreshes live mutual fund NAV data
├── update_demat_prices.py      # Refreshes live equity prices for demat holdings
├── update_gold_price.py        # Refreshes live gold/silver spot price
├── import_cas_downloads.py     # Ingests new CAS/CAMS statement downloads
├── utils/
│   ├── loader.py               # Document parsers
│   └── calculations.py         # XIRR, trend, and net-worth calculations
├── tests/
│   └── test_classify.py        # 51 tests for the classification engine
├── architecture.html           # Interactive architecture walkthrough
└── assets/                     # Banner + architecture diagram (generated, see build_assets.py)
```

## Note on This Repository

This is a portfolio version of a real, actively-used personal project. All source financial documents, account data, and identifying personal information have been intentionally excluded from this repository and its history — only the application code, tests, architecture, and blurred screenshots are included.

## Running It Yourself

1. Install Python 3.10+
2. `pip install -r requirements.txt`
3. Supply your own financial source documents in the folder structure expected by `config.py`
4. `python app.py` to generate the dashboard, then open the generated HTML files in your browser

---

<p align="center"><sub>Built by Tanmay Srivastava · developed collaboratively with Claude</sub></p>
