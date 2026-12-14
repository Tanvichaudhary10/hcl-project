# P12 - Power BI Data Model and DAX Measures

This phase uses the existing cleaned datasets. It does not create, replace, or
edit any project data. The SQLite database and the Phase 7 schema are retained
as project artifacts; the import templates below use the cleaned CSVs to avoid
requiring a separate SQLite ODBC driver in Power BI Desktop.

## Prepared files

- `P12_PowerQuery.m` - Power Query templates for the two existing facts and
  their model dimensions.
- `P12_Measures.dax` - DAX measures for income, expenses, savings, budgets,
  and overspending.

## Build the model in Power BI Desktop

Power BI Desktop is a separate application and cannot be operated from this
workspace. Complete the following steps there:

1. Open Power BI Desktop and save a new report as
   `powerbi/Personal_Expense_Tracker_P12.pbix`.
2. Select **Transform data** to open Power Query Editor.
3. Create a text parameter named `ProjectFolderPath`. Set its current value
   to this project's root folder, for example
   `C:\Users\tanvi\Desktop\hcl project`.
4. For each query listed in `P12_PowerQuery.m`, create a **Blank Query**, open
   **Advanced Editor**, paste that query's `let ... in` expression, and give
   the query the exact name shown in the file.
5. Ensure the two fact tables and dimensions load into the model. Select
   **Close & Apply**.
6. In Model view, create these one-to-many relationships. Keep cross-filter
   direction **Single** and make each relationship active:

   | One side | Many side |
   | --- | --- |
   | `DimDate[Date]` | `FactTransactions[Date]` |
   | `DimMonth[MonthStart]` | `FactTransactions[MonthStart]` |
   | `DimMonth[MonthStart]` | `FactBudgets[MonthStart]` |
   | `DimCategory[Category]` | `FactTransactions[Category]` |
   | `DimCategory[Category]` | `FactBudgets[Category]` |
   | `DimAccount[Account_Type]` | `FactTransactions[Account_Type]` |
   | `DimPaymentMethod[Payment_Method]` | `FactTransactions[Payment_Method]` |
   | `DimTransactionType[Transaction_Type]` | `FactTransactions[Transaction_Type]` |

7. Mark `DimDate` as the date table using `DimDate[Date]`. Sort
   `DimMonth[MonthLabel]` by `DimMonth[MonthStart]`.
8. Create the measures in `P12_Measures.dax` one at a time (Power BI Desktop
   does not import a plain `.dax` file as a measure package). Set their
   formatting as described in the DAX file.
9. Build the three dashboard pages in Power BI Desktop:
   - **Page 1 — Executive Overview:**
     - KPI Cards: `Total Income (INR)`, `Total Expenses (INR)`, `Total Savings (INR)`, `Savings Rate (%)`
     - Visuals: Monthly Income vs. Expenses line/column chart (`DimMonth[MonthLabel]`), Category-wise Expenses bar chart (`DimCategory[Category]`), Monthly Savings column/line chart (`DimMonth[MonthLabel]`), Transaction Type distribution (`DimTransactionType[Transaction_Type]`)
   - **Page 2 — Budget Analysis:**
     - KPI Cards: `Budget Amount (INR)`, `Actual Spending (INR)`, `Budget Remaining (INR)`, `Budget Utilization (%)`
     - Visuals: Budget vs. Actual comparison chart (`DimCategory[Category]`), Category-wise Overspending bar chart (`[Overspending Amount (INR)]`), Monthly Budget Trend (`DimMonth[MonthLabel]`), Overspending Category Table (`DimMonth[MonthLabel]`, `DimCategory[Category]`, `[Budget Amount (INR)]`, `[Actual Spending (INR)]`, `[Overspending Amount (INR)]`, filtered or conditionally formatted for over-budget vs. within-budget rows)
   - **Page 3 — Transaction Analysis:**
     - KPI Cards: `Transaction Count`, Average Transaction Value (`AVERAGEX(FactTransactions, FactTransactions[Amount])` or `DIVIDE([Total Income (INR)] + [Total Expenses (INR)], [Transaction Count])`)
     - Visuals: Payment Method distribution (`DimPaymentMethod[Payment_Method]`), Account-wise spending (`DimAccount[Account_Type]`), Category-wise spending (`DimCategory[Category]`), Transaction History table (`Transaction_ID`, `Date`, `Description`, `Category`, `Transaction_Type`, `Account_Type`, `Payment_Method`, `Amount`)
   - **Interactivity across all pages:** Add slicers for Month (`DimMonth[MonthLabel]`), Category (`DimCategory[Category]`), Account (`DimAccount[Account_Type]`), Transaction Type (`DimTransactionType[Transaction_Type]`), and Payment Method (`DimPaymentMethod[Payment_Method]`), and verify cross-filtering and tooltips.
10. Save the PBIX (`powerbi/Personal_Expense_Tracker_P12.pbix`). If an older stub query (`QueryFactTransactions_Generated`) exists in Power Query Editor, delete it so only the single `FactTransactions` query remains.

## Expected Unfiltered Benchmark Values (Verified Against P8 SQL & P9 Python)

- `Total Income (INR)`: ₹1,005,553.86
- `Total Expenses (INR)`: ₹1,112,994.51
- `Total Savings (INR)`: -₹107,440.65
- `Savings Rate (%)`: -10.68%
- `Average Monthly Expenses (INR)`: ₹92,749.54
- `Budget Amount (INR)` (12M): ₹570,000.00
- `Budget Remaining (INR)`: -₹542,994.51
- `Budget Utilization (%)`: 195.26%
- `Total Monthly Overspending (INR)`: ₹557,868.98 across `84` `Overspent Budget Rows`

## Model notes

- The model is a two-fact star schema: `FactTransactions` contains
  transaction-level data, while `FactBudgets` contains monthly category budget
  targets.
- `DimMonth` is shared by the two facts so monthly actuals and budgets can be
  compared at the same grain. `DimDate` supports daily transaction analysis.
- A daily date selection filters transactions; it does not prorate a full
  monthly budget. Use `DimMonth` when comparing budget and actual values.
- DAX budget comparison measures respond to category/month context. The
  `Total Monthly Overspending` measure sums positive overruns at the
  month-category budget-row grain rather than subtracting annual totals.
- All monetary columns are INR, sourced from the existing cleaned CSVs.

## Validation boundary

The Power Query and DAX templates can be checked into the project, but the
PBIX's data refresh, relationship cardinality, and DAX evaluation must be
verified in Power BI Desktop after completing the steps above. No PBIX file is
claimed as created until it has actually been saved and refreshed there.
