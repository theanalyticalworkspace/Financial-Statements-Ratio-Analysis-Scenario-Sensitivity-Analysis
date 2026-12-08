# Financial-Statements-Ratio-Analysis-Scenario-Sensitivity-Analysis
Integrated 3-statement financial model in Excel featuring 76 unique financial ratios, Excel Data Validation, strict Historical (2024A) vs. Forecast (2025E–2027E) separation, and isolated, formula-driven Sensitivity &amp; Multi-Driver Scenario Analysis engines (zero VBA).

# Integrated 3-Statement Financial Model & Interactive Analysis (Excel)

A professional, institutional-grade **3-Statement Financial Model** built entirely in Microsoft Excel using pure, acyclic formulas (**zero VBA/macros**, **zero circular references**). The workbook connects historical actuals (`2024A`) and dynamic forecast assumptions (`2025E–2027E`) across the Income Statement, Balance Sheet, Cash Flow Statement, 76 unique Financial Ratios, and fully isolated **Sensitivity Analysis** and **Scenario Analysis** engines.

---

## Key Features

- **Integrated 3-Statement Architecture (`2024A–2027E`)**
  - Clean separation between **Historical Actuals (`2024A`)** (direct manual inputs) and **Forecast Periods (`2025E–2027E`)** (assumption-driven projections).
  - Automated accounting integrity checks verifying `Total Assets = Total Liabilities + Total Equity` (`Balance Check = 0`) and Cash Flow reconciliation (`Ending Cash - Balance Sheet Cash = 0`) across all periods.
- **Comprehensive Financial Ratios (`76` Unique Ratios across `7` Categories)**
  - Profitability, Liquidity, Activity / Efficiency, Leverage / Solvency, Coverage, Cash Flow, and Market Value / Valuation ratios.
  - Dedicated `Ratio Supporting Inputs` worksheet for non-statement inputs (share counts, market price, credit sales/purchases, and lease commitments) with explicit `N/A` and zero-denominator error guards.
- **Interactive Sensitivity Analysis (`Sensitivity Analysis` Tab)**
  - **1-Variable Sensitivity Table** across `14` actual forecast drivers and `19` output metrics for any chosen forecast year (`2025E`, `2026E`, or `2027E`).
  - Supports both **Relative (% Change)** and **Absolute / Percentage-Point Change**.
  - **Polarity-Aware Classification** & Base / Best / Worst comparison (e.g., higher revenue is favorable, lower COGS % or lower Debt-to-Equity is favorable).
  - **Optional `5×5` Two-Variable Sensitivity Matrix** with dynamic conditional formatting.
- **Interactive Multi-Driver Scenario Analysis (`Scenario Analysis` Tab)**
  - Simultaneously adjust up to **8 financial drivers** across **Base**, **Best**, and **Worst** cases using **Direct Override Value**, **Relative (% Change)**, or **Absolute / Percentage-Point Change**.
  - Live **19-Metric Dashboard**, **KPI Spotlight**, **Balance Sheet & Cash Flow Integrity Checks** for every scenario, and **2 Clustered Column Charts** (Income Statement & Cash Flow / Liquidity).
- **100% Model Isolation Guarantee**
  - Both `Sensitivity Analysis` and `Scenario Analysis` run independent 3-statement simulation engines in hidden helper columns and **never overwrite or alter** `Assumptions`, `Income Statement`, `Balance Sheet`, `Cash Flow Statement`, `Ratio Supporting Inputs`, or `Financial Ratios`.
- **Input Validation & Auditability**
  - Excel **Data Validation** rules across user input cells and dropdown lists.
  - Standardized styling (`Times New Roman`, `11pt`):
    - **Blue text on yellow fill**: Editable manual inputs & dropdowns
    - **Green text**: Cross-sheet formula links
    - **Black text**: Same-sheet calculations
  - Password-free sheet protection with formula inspection (`F2`) enabled.

---

## Workbook Structure (`9` Worksheets)

| # | Worksheet Name | Purpose |
| :---: | :--- | :--- |
| `01` | `Financial Statements >` | Navigation index, sheet directory, and color-coding guide |
| `02` | `Assumptions` | Opening balances (`2024A`) and forecast drivers (`2025E–2027E`) |
| `03` | `Income Statement` | Revenue through Net Income and margin percentages (`2024A–2027E`) |
| `04` | `Balance Sheet` | Assets, Liabilities, Equity, and Balance Check (`2024A–2027E`) |
| `05` | `Cash Flow Statement` | Operating, Investing, Financing Cash Flows, and Cash Check (`2024A–2027E`) |
| `06` | `Ratio Supporting Inputs` | Supplemental market, share, credit, and lease inputs |
| `07` | `Financial Ratios` | 76 unique ratios across 7 analytical categories (`2024A–2027E`) |
| `08` | `Sensitivity Analysis` | Isolated 1-variable & 2-variable sensitivity tables (`2025E–2027E`) |
| `09` | `Scenario Analysis` | Multi-driver Base / Best / Worst 3-statement engine, dashboard, & charts |

---

## Files Included

### Final Recommended Workbooks
- **`Financial Statements - Interactive Analysis.xlsx`** — Clean, blank master template ready for your own company's historical and forecast data.
- **`Financial Statements - Interactive Analysis (Sample Data).xlsx`** — Fully populated demonstration copy (`2024A–2027E` sample company data + pre-configured 1D/2D Sensitivity and 8-driver Scenario Analysis with cached Excel calculation results).
- **`Financial Model Testing Report.md`** — Full validation report detailing statement balance checks, formula audits, ratio verification, sensitivity tests, and edge-case validation.

*(Note: Earlier milestone snapshots — `Financial Statements.xlsx`, `Financial Statements - Sample Data.xlsx`, `Financial Statements - Improved.xlsx`, `Financial Statement - Improved (Sample Data).xlsx`, and `Financial Statements - Fully Tested.xlsx` — may also be present for version history.)*

---

## How to Use

1. **Download & Open** `Financial Statements - Interactive Analysis.xlsx` in Microsoft Excel (or explore `Financial Statements - Interactive Analysis (Sample Data).xlsx` first).
2. **Enter Company Data**: Populate yellow input cells in `Assumptions`, `Income Statement` (`2024A`), `Balance Sheet` (`2024A`), `Cash Flow Statement` (`2024A`), and `Ratio Supporting Inputs`.
3. **Run Sensitivity Analysis**: Open `Sensitivity Analysis`, select Forecast Period (`C6`), Driver (`C7`), Adjustment Method (`C8`), Output Metric (`C9`), and enter steps in `Row 15` (and optionally `Var 2` in `C10:C11` + `Row 16` for the `5×5` matrix).
4. **Run Scenario Analysis**: Open `Scenario Analysis`, select Forecast Period (`C6`), Adjustment Method (`C7`), choose up to `8` drivers (`B11:B18`), and enter Best/Worst values (`D11:E18`).
5. **Verify Integrity**: Confirm `ALL SCENARIOS BALANCED` and `ALL CASH FLOWS RECONCILED` at the bottom of the Scenario Dashboard.

---

## Requirements

- **Microsoft Excel** (Desktop / Microsoft 365 recommended for full interactive dropdowns, conditional formatting, and charts).
- **No macros or external add-ins required** — works out of the box with standard Excel formulas.
