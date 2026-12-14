# Personal Expense Tracker and Budget Dashboard

An end-to-end B.Tech Data Analytics project analyzing personal finance transactions and monthly budgets in INR (`₹`) using **Python, Pandas, NumPy, Matplotlib, Seaborn, SQLite, SQL, Jupyter Notebook, Microsoft Excel, Power BI, Streamlit, and GitHub**.

> **Privacy Note:** All financial records in this project come from an AI-generated synthetic dataset (`RANDOM_SEED = 42`) and contain no real personal, banking, or payment information.

---

## Problem Statement

Many individuals and students struggle to manage their personal finances because their income and daily expense records remain scattered across unorganized spreadsheets, bank messages, and manual notes without structured analysis. Without a systematic way to compare monthly income against spending, track category-wise budgets, and monitor savings, people often fail to notice high-spending habits and overspending until their funds are depleted. This project builds a **Personal Expense Tracker and Budget Dashboard** using Python, SQL, Streamlit, and Power BI to clean financial transaction data, analyze spending and savings patterns, detect budget overruns, and present clear, actionable insights through interactive visualizations.

## Objectives & Features

- Inspect, clean, and standardize raw Excel transaction (`1,000` rows) and monthly budget (`96` rows) datasets without silently dropping records.
- Store cleaned data in a 6-table SQLite star-schema database (`Date_Dimension`, `Category_Dimension`, `Account_Dimension`, `Payment_Method_Dimension`, `Transactions`, `Monthly_Budgets`) and run 14 analytical SQL queries.
- Compute 12 financial & budget KPIs dynamically (`Total Income`, `Total Expenses`, `Total Savings`, `Savings Rate`, `Average Monthly Expenses`, `Highest Spending Category`, `Total Monthly Budget`, `Actual Spending`, `Budget Remaining`, `Budget Utilisation %`, `Overspending Categories`, `Overspending Amount`).
- Identify high-spending categories, compare monthly income vs. expenses, and flag overspending rows.
- Deliver an interactive **Streamlit** dashboard (`dashboard/app.py`) with 5 KPI cards, 6 sidebar filters, 6 Plotly charts, overspending detection, and searchable transaction history, alongside **Power BI** Power Query (`M`) & DAX templates (`powerbi/`).

## Technology Stack

- **Data & Spreadsheets:** Microsoft Excel, OpenPyXL
- **Python Analytics:** Python 3.14, Pandas, NumPy, Matplotlib, Seaborn, Jupyter Notebook
- **Database:** SQLite 3, SQL
- **Dashboards:** Streamlit, Plotly, Power BI Desktop (Power Query M & DAX)
- **Testing & Version Control:** Pytest, Git, GitHub

## Dataset Information

- `data/raw/transactions.xlsx` → `data/processed/cleaned_transactions.csv`: `1,000` synthetic transactions (`48` Income, `952` Expense) from `2025-01-01` to `2025-12-31` across 8 columns (`Transaction_ID`, `Date`, `Transaction_Type`, `Category`, `Amount`, `Payment_Method`, `Account_Type`, `Description`).
- `data/raw/monthly_budgets.xlsx` → `data/processed/cleaned_monthly_budgets.csv`: `96` monthly category budget records (`12` months × `8` expense categories) across 4 columns (`Budget_ID`, `Month`, `Category`, `Budget_Amount`).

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
│   ├── expense_tracker.db
│   ├── queries.sql
│   └── schema.sql
├── docs/
│   ├── Final_Project_Report.docx
│   ├── Final_Project_Report.pdf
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
│   └── kpi_summary.xlsx
├── src/
│   ├── generate_dataset.py
│   ├── data_cleaning.py
│   ├── database_pipeline.py
│   ├── eda_analysis.py
│   └── run_pipeline.py
└── tests/
    └── ... (7 pytest modules, 26 tests)
```

## Installation & Execution (Windows PowerShell)

1. Create and activate the virtual environment:
   ```powershell
   python -m venv .venv
   .venv\Scripts\Activate.ps1
   ```
2. Install dependencies:
   ```powershell
   pip install -r requirements.txt
   ```
3. Run the unified Python + SQLite + EDA verification pipeline:
   ```powershell
   python src\run_pipeline.py
   ```
4. Launch the interactive Streamlit dashboard:
   ```powershell
   streamlit run dashboard/app.py
   ```
5. Open Power BI model templates in `powerbi/` following `powerbi/P12_Model_Setup.md` in Microsoft Power BI Desktop.
6. Run the automated test suite:
   ```powershell
   pytest -v
   ```

## Dashboard & Output Screenshots

| Streamlit Overview & KPIs | Budget Monitoring & Overspending |
|---|---|
| ![Streamlit Dashboard Overview](reports/screenshots/16_streamlit_dashboard_overview.png) | ![Streamlit Overspending Detection](reports/screenshots/18_streamlit_budget_overspending.png) |

| Monthly Income vs. Expenses | Category Budget vs. Actual |
|---|---|
| ![Monthly Income vs Expenses](reports/screenshots/05_monthly_income_vs_expenses_chart.png) | ![Budget vs Actual](reports/screenshots/08_budget_vs_actual_chart.png) |

## Key Findings (2025 Synthetic Dataset)

- **Total Income:** `₹1,005,553.86` (`48` transactions)
- **Total Expenses:** `₹1,112,994.51` (`952` transactions)
- **Total Savings:** `-₹107,440.65` (`-10.68%` savings rate; `5` surplus months, `7` deficit months)
- **Average Monthly Expenses:** `₹92,749.54` (peaking at `₹122,966.41` in November 2025)
- **Highest Spending Category:** `Shopping` (`₹310,409.71`, `27.89%` of total expenses), followed by `Bills` (`23.27%`) and `Food` (`20.25%`)
- **Budget & Overspending:** `₹570,000.00` 12-month budget vs. `₹1,112,994.51` actual spending (`195.26%` utilization; `-₹542,994.51` remaining; `84/96` monthly category pairs overspent, totaling `₹557,868.98` in monthly overruns)
- **Payment & Accounts:** `UPI` led transaction count (`464` txns, `46.40%`), while `Net Banking` led transaction volume (`₹1,085,784.67`); `Savings Account` accounted for `71.45%` of total spending.

## Testing

- **Pytest Suite (`pytest -v`):** `26/26` tests passing across raw dataset schema, data cleaning, SQLite star-schema constraints, 14 SQL queries + Python reconciliation (`8/8` exact matches), EDA/KPIs, executed Jupyter notebook, Power BI M/DAX template consistency, and Streamlit `AppTest`.

## GitHub Repository Information

- **GitHub Username:** `Tanvichaudhary10`
- **Repository Name:** `hcl-project` (HCL Project)
- **Repository URL:** https://github.com/Tanvichaudhary10/hcl-project
