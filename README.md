# Automated IBOVESPA Tracker for Google Sheets

> **A Google Apps Script automation that keeps a Google Sheet synchronized with the current IBOVESPA composition, market prices, dividend yield estimates, and recent cash distributions.**

The project was designed as a lightweight, low-cost way to maintain an operational stock-monitoring spreadsheet using public data sources and native Google Sheets capabilities.

<p>
  <img src="https://img.shields.io/badge/Google%20Apps%20Script-Automation-4285F4?logo=google&logoColor=white" alt="Google Apps Script">
  <img src="https://img.shields.io/badge/Google%20Sheets-Workflow-34A853?logo=googlesheets&logoColor=white" alt="Google Sheets">
  <img src="https://img.shields.io/badge/B3-IBOVESPA-blue" alt="B3 IBOVESPA">
</p>

---

## The problem

Maintaining a spreadsheet with the current IBOVESPA constituents, prices, and recent dividend information manually is repetitive and error-prone.

This project automates that workflow while keeping the spreadsheet itself as the user interface.

```text
B3
├── IBOV composition
└── cash distributions
        ↓
Google Apps Script
        ↓
Google Sheets
        ↑
GOOGLEFINANCE
        │
Yahoo Finance fallback
```

---

## What the automation does

The script:

1. retrieves the current IBOVESPA composition from B3;
2. preserves the spreadsheet column responsible for `GOOGLEFINANCE` prices;
3. fills ticker, company name, and security type;
4. reads the current quotation available in the spreadsheet;
5. retrieves cash-distribution records from B3;
6. calculates an approximate trailing dividend yield;
7. stores the latest payment date;
8. exposes commands through a custom Google Sheets menu;
9. can create or remove a daily scheduled update trigger.

---

## Spreadsheet structure

The expected sheet is named:

```text
IBOVESPA
```

with the following columns:

| Column | Information |
|---|---|
| A | Ticker |
| B | Company |
| C | Security type |
| D | Current price |
| E | Dividend Yield |
| F | Last payment date |

The script intentionally does **not** overwrite column `D`.

The current price remains under spreadsheet control using `GOOGLEFINANCE`, avoiding unnecessary manipulation of formulas and locale-specific separators from Apps Script.

Example formula for `D2` in a Portuguese-locale Google Sheet:

```excel
=SE(A2="";"";GOOGLEFINANCE(CONCATENAR("BVMF:";A2);"PRICE"))
```

---

## Data sources

### B3

Used for:

- the current IBOVESPA portfolio composition;
- cash-distribution records used by the project.

### GOOGLEFINANCE

Used directly in Google Sheets to obtain the current market quotation.

### Yahoo Finance

Used only as a free fallback for quotation data during dividend-yield calculation when the spreadsheet price is not yet available.

---

## Dividend Yield calculation

The script does not consume a ready-made DY value.

It calculates:

```text
Dividend Yield =
Cash distributions paid during the last 12 months
--------------------------------------------------
Current quotation
```

This should be interpreted as a **practical screening indicator**, not as an official valuation metric.

Different providers may report different DY values because of differences in:

- reference dates;
- price methodology;
- corporate-action treatment;
- time windows;
- data adjustments.

---

## Last payment date

The most recent valid distribution date is stored in the spreadsheet.

By default, the configuration can restrict the result to payments that have already occurred:

```javascript
considerarPagamentosFuturos: false
```

To include future announced payments:

```javascript
considerarPagamentosFuturos: true
```

---

## Google Sheets menu

After installation, the script creates a custom **IBOVESPA** menu with operational actions such as:

| Action | Purpose |
|---|---|
| Update portfolio, DY and distributions | Runs the main synchronization workflow |
| Test B3 distributions with ABEV3 | Executes a focused test |
| Diagnose ABEV3 distributions | Exposes returned fields for troubleshooting |
| Create daily update | Installs a scheduled trigger |
| Remove daily update | Removes the scheduled trigger |

---

## Daily automation

The project can create a Google Apps Script trigger that runs approximately once per day around 8 a.m.

This turns the spreadsheet into a lightweight scheduled data workflow without requiring a dedicated server.

---

## Installation

1. Create or open a Google Sheet.
2. Create a sheet named `IBOVESPA`.
3. Add the expected headers to row 1.
4. Add the `GOOGLEFINANCE` formula to column `D`.
5. Open **Extensions → Apps Script**.
6. Replace the default script with the contents of [`Code.gs`](./Code.gs).
7. Save the project.
8. Reload the spreadsheet.
9. Authorize the script on first execution.
10. Use the custom **IBOVESPA** menu to run the workflow.

---

## What this project demonstrates

- workflow automation with Google Apps Script;
- integration with public market-data sources;
- defensive use of fallback data sources;
- separation between spreadsheet formulas and script-controlled fields;
- scheduled execution through triggers;
- lightweight operational data pipelines;
- practical handling of financial-data limitations;
- user-facing automation without paid infrastructure.

---

## Repository structure

```text
.
├── Code.gs
├── README.md
└── .gitignore
```

---

## Limitations

- the solution depends on public endpoints used by B3 pages, which may change without notice;
- `GOOGLEFINANCE` may experience delays or temporary unavailability;
- Yahoo Finance is only a fallback source in this implementation;
- the calculated DY is approximate and intended for screening;
- the workflow is not a substitute for official issuer disclosures or B3 documentation.

---

## Disclaimer

This project is intended for **educational, informational, and operational purposes only**.

It does not constitute financial advice or a recommendation to buy, sell, or hold any security.

---

## Author

**Rodrigo Terra**

Data & AI professional interested in automation, analytics, data products, Artificial Intelligence, and quantitative decision-support systems.

- GitHub: [Rodrigo Terra](https://github.com/rodrigorissettoterra)
- LinkedIn: [Rodrigo Terra](https://www.linkedin.com/in/rodrigo-rissetto-terra/)
