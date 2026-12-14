# Personal Expense Tracker and Budget Dashboard

An end-to-end B.Tech Data Analytics project by **Tanvi Chaudhary** (**ABES Engineering College**) analyzing synthetic 2025 personal finance transactions and monthly budgets in INR (`₹`) using **Python, Pandas, NumPy, Matplotlib, Seaborn, SQLite, SQL, Microsoft Excel, Jupyter Notebook, Streamlit, Power BI, and GitHub**.

> **Privacy Note:** All records in this project come from an AI-generated synthetic dataset (`RANDOM_SEED = 42`) and contain no real personal, banking, or payment information.

---

## Problem Statement

Many individuals and students struggle to manage their personal finances because their income and daily expense records remain scattered across unorganized spreadsheets, bank messages, and manual notes without structured analysis. Without a systematic way to compare monthly income against spending, track category-wise budgets, and monitor savings, people often fail to notice high-spending habits and overspending until their funds are depleted. This project builds a **Personal Expense Tracker and Budget Dashboard** using Python, SQL, Excel, Streamlit, and Power BI to clean financial transaction data, analyze spending and savings patterns, detect budget overruns, and present clear, actionable insights through interactive visualizations.

## Objectives & Features

- Inspect, clean, and standardize raw Excel transaction (`1,000` rows) and monthly budget (`96` rows) datasets without silently dropping records.
- Store cleaned data in a 6-table SQLite star-schema database (`Date_Dimension`, `Category_Dimension`, `Account_Dimension`, `Payment_Method_Dimension`, `Transactions`, `Monthly_Budgets`) and run 14 analytical SQL queries.
- Compute 12 financial & budget KPIs dynamically (`Total Income`, `Total Expenses`, `Total Savings`, `Savings Rate`, `Average Monthly Expenses`, `Highest Spending Category`, `Total Monthly Budget`, `Actual Spending`, `Budget Remaining`, `Budget Utilisation %`, `Overspending Categories`, `Overspending Amount`).
- Build a 9-sheet formula-driven Excel workbook (`reports/expense_analysis.xlsx`) with conditional formatting, Excel Tables, 8 KPI cards, and 5 native Excel charts.
- Deliver an interactive **Streamlit** dashboard (`dashboard/app.py`) with 5 KPI cards, 6 sidebar filters, 6 Plotly charts, overspending detection, and searchable transaction history, alongside **Power BI** Power Query (`M`) & DAX templates (`powerbi/`).

## Dataset Description

- `data/raw/transactions.xlsx` → `data/processed/cleaned_transactions.csv`: `1,000` synthetic transactions (`48` Income, `952` Expense) from `2025-01-01` to `2025-12-31` across 8 columns (`Transaction_ID`, `Date`, `Transaction_Type`, `Category`, `Amount`, `Payment_Method`, `Account_Type`, `Description`).
- `data/raw/monthly_budgets.xlsx` → `data/processed/cleaned_monthly_budgets.csv`: `96` monthly category budget records (`12` months × `8` expense categories) across 4 columns (`Budget_ID`, `Month`, `Category`, `Budget_Amount`).

## Technology Stack

- **Data & Spreadsheets:** Microsoft Excel, OpenPyXL
- **Python Analytics:** Python 3.14, Pandas, NumPy, Matplotlib, Seaborn, Jupyter Notebook
- **Database:** SQLite 3, SQL
- **Web & BI Dashboards:** Streamlit, Plotly, Power BI Desktop (Power Query M & DAX)
- **QA & Version Control:** Pytest, Git, GitHub

## Folder Structure

```text
hcl project/
├── .gitignore
├── README.md
├── requirements.txt
├── dashboard/
│   └── app.py
├── data/
│   ├── clean/
│   ├── processed/
│   │   ├── cleaned_monthly_budgets.csv
│   │   └── cleaned_transactions.csv
│   └── raw/
│       ├── HCL_Project_Personal_Expense_Dataset (1).xlsx
│       ├── monthly_budgets.xlsx
│       └── transactions.xlsx
├── database/
│   ├── expense_tracker.db        # Local SQLite DB (excluded via .gitignore)
│   ├── queries.sql
│   └── schema.sql
├── docs/
│   ├── Final_Project_Report.docx
│   ├── Final_Project_Report.pdf
│   ├── FINAL_COMPLETION_CHECKLIST.md
│   ├── ER_diagram.png
│   └── ... (P1–P15 phase reports, data dictionary, cleaning log)
├── notebooks/
│   └── personal_expense_analysis.ipynb
├── powerbi/
│   ├── P12_Measures.dax
│   ├── P12_Model_Setup.md
│   ├── P12_PowerQuery.m
│   └── Personal_Expense_Tracker_P12.pbix
├── reports/
│   ├── charts/
│   ├── screenshots/
│   ├── expense_analysis.xlsx
│   └── kpi_summary.xlsx
├── src/
│   ├── build_excel_workbook.py
│   ├── data_cleaning.py
│   ├── database_pipeline.py
│   ├── eda_analysis.py
│   ├── generate_dataset.py
│   └── run_pipeline.py
└── tests/
    └── ... (8 pytest modules, 29 tests)
```

## Installation & Execution (Windows PowerShell)

### 1. Environment Setup
```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

### 2. Python Pipeline & Excel Workbook
```powershell
python src\data_cleaning.py
python src\eda_analysis.py
python src\build_excel_workbook.py
python src\run_pipeline.py
```

### 3. SQLite Database & SQL Queries
```powershell
python src\database_pipeline.py
```
Creates/verifies `database/expense_tracker.db` from `database/schema.sql`, runs all 14 queries in `database/queries.sql`, and reconciles totals with Python (`0.0` discrepancy).

### 4. Interactive Streamlit Dashboard
```powershell
streamlit run dashboard/app.py
```

### 5. Excel & Power BI Details
- **Excel Workbook:** Open [reports/expense_analysis.xlsx](reports/expense_analysis.xlsx) for 9 sheets (`Transactions`, `Monthly_Budget`, `Categories`, `Accounts`, `KPI_Summary`, `Monthly_Analysis`, `Category_Analysis`, `Payment_Analysis`, `Dashboard`) powered by live Excel formulas and 5 charts.
- **Power BI Dashboard:** `powerbi/P12_PowerQuery.m`, `powerbi/P12_Measures.dax`, and `powerbi/P12_Model_Setup.md` define the 2-fact star schema and 3-page dashboard (`Executive Overview`, `Budget Analysis`, `Transaction Analysis`). Note: `powerbi/Personal_Expense_Tracker_P12.pbix` currently holds the loaded model nodes and 1 placeholder table visual on Page 1; final visual layout and refresh must be completed manually inside Microsoft Power BI Desktop.

### 6. Run Automated Tests
```powershell
pytest -v
```

## Output Screenshots

| Excel Executive Dashboard | Streamlit Overview & KPIs |
|---|---|
| ![Excel Dashboard](reports/screenshots/12_excel_dashboard.png) | ![Streamlit Dashboard Overview](reports/screenshots/17_streamlit_dashboard_overview.png) |

| Streamlit Overspending Detection | Monthly Income vs. Expenses |
|---|---|
| ![Streamlit Overspending](reports/screenshots/19_streamlit_budget_overspending.png) | ![Monthly Income vs Expenses](reports/screenshots/05_monthly_income_vs_expenses_chart.png) |

## Testing Results & Key Findings

- **Testing (`pytest -v`):** **29 passed in 6.49s** (`0` failed, `0` skipped) covering raw data, cleaning, SQLite schema/constraints, 14 SQL queries + reconciliation (`8/8` match), EDA KPIs, 9-sheet Excel formulas/cached values, executed Jupyter notebook, Power BI M/DAX templates, and Streamlit `AppTest`.
- **Total Income:** `₹1,005,553.86` (`48` transactions)
- **Total Expenses:** `₹1,112,994.51` (`952` transactions)
- **Total Savings:** `-₹107,440.65` (`-10.68%` savings rate; `5` surplus months, `7` deficit months)
- **Average Monthly Expenses:** `₹92,749.54` (peaking at `₹122,966.41` in November 2025)
- **Highest Spending Category:** `Shopping` (`₹310,409.71`, `27.89%` of total expenses), followed by `Bills` (`23.27%`) and `Food` (`20.25%`)
- **Budget & Overspending:** `₹570,000.00` 12-month budget vs. `₹1,112,994.51` actual spending (`195.26%` utilization; `-₹542,994.51` remaining; `84/96` monthly category rows overspent, totaling `₹557,868.98` in monthly overruns)
- **Payment & Accounts:** `UPI` led frequency (`464` txns, `46.40%`), `Net Banking` led monetary volume (`₹1,085,784.67`), and `Savings Account` accounted for `71.45%` of total spending.

## Limitations & Future Scope

- **Limitations:** Uses a static AI-generated synthetic dataset (no live bank/UPI APIs), single-user local execution, and manual Power BI Desktop GUI steps for final `.pbix` visual placement.
- **Future Scope:** Custom CSV/Excel upload inside Streamlit, time-series expense forecasting, automated recurring bill alerts, and publishing the finalized 3-page Power BI report to Power BI Service.

## GitHub Repository

- **GitHub Username:** `Tanvichaudhary10`
- **Repository URL:** https://github.com/Tanvichaudhary10/hcl-project
