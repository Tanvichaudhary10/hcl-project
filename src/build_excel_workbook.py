"""Build the complete 9-sheet analytical Excel workbook at reports/expense_analysis.xlsx.

Uses cleaned Phase 6 CSV datasets (without altering raw/processed files),
creates dynamic Excel formulas (SUMIFS, COUNTIF, AVERAGE, INDEX/MATCH, IFERROR),
applies Excel Tables, freeze panes, INR (₹) and percentage formatting,
conditional formatting for overspending, and embeds 5 live Excel charts
on the Dashboard sheet.
"""

from __future__ import annotations

from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

PROJECT_ROOT = Path(__file__).resolve().parent.parent
CLEAN_TXN_PATH = PROJECT_ROOT / "data" / "processed" / "cleaned_transactions.csv"
CLEAN_BDG_PATH = PROJECT_ROOT / "data" / "processed" / "cleaned_monthly_budgets.csv"
EXCEL_OUT_PATH = PROJECT_ROOT / "reports" / "expense_analysis.xlsx"

INR_FMT = "₹#,##0.00;[Red]-₹#,##0.00;\"₹0.00\""
PCT_FMT = "0.00%"
INT_FMT = "#,##0"
DATE_FMT = "yyyy-mm-dd"

NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SLATE_FILL = PatternFill("solid", fgColor="2B6CB0")
CARD_BG_FILL = PatternFill("solid", fgColor="F1F5F9")
ALT_ROW_FILL = PatternFill("solid", fgColor="F8FAFC")
TOTAL_FILL = PatternFill("solid", fgColor="E2E8F0")
RED_FILL = PatternFill("solid", fgColor="FEE2E2")
GREEN_FILL = PatternFill("solid", fgColor="DCFCE7")

HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Calibri", size=10.5, color="1E293B")
BOLD_FONT = Font(name="Calibri", size=10.5, bold=True, color="0F172A")
TITLE_FONT = Font(name="Calibri", size=16, bold=True, color="1F4E79")
SUBTITLE_FONT = Font(name="Calibri", size=10.5, italic=True, color="475569")
CARD_LABEL_FONT = Font(name="Calibri", size=9.5, bold=True, color="475569")
CARD_VAL_FONT = Font(name="Calibri", size=14, bold=True, color="1F4E79")
RED_FONT = Font(name="Calibri", size=10.5, bold=True, color="991B1B")
GREEN_FONT = Font(name="Calibri", size=10.5, bold=True, color="166534")

THIN_BORDER = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)

CATEGORY_INFO = [
    ("Food", "Expense", "Yes", "Groceries, vegetables, dining, canteen meals, coffee, and food delivery"),
    ("Transportation", "Expense", "Yes", "Metro, bus passes, auto rickshaw, cab rides, fuel, and train tickets"),
    ("Shopping", "Expense", "Yes", "Clothing, footwear, personal care, household supplies, and electronics"),
    ("Education", "Expense", "Yes", "Textbooks, online courses, exam fees, stationery, and workshops"),
    ("Healthcare", "Expense", "Yes", "Medicines, physician consultations, diagnostic tests, and dental visits"),
    ("Bills", "Expense", "Yes", "Monthly rent, electricity, internet broadband, mobile recharge, and utilities"),
    ("Entertainment", "Expense", "Yes", "Movie tickets, streaming subscriptions, outings, and leisure activities"),
    ("Other", "Both", "Yes", "Miscellaneous personal expenses as well as cashback, gifts, or resale income"),
    ("Salary", "Income", "No", "Regular monthly employer payroll salary deposits"),
    ("Freelancing", "Income", "No", "Project-based data analytics, consulting, and technical writing payouts"),
]

ACCOUNT_INFO = [
    ("Savings Account", "Bank", "Primary bank savings account used for Salary, Net Banking, UPI, and Debit Card"),
    ("Cash Wallet", "Cash", "Physical cash wallet used for everyday cash purchases"),
    ("Credit Card", "Credit", "Revolving credit card account used for shopping, bills, and discretionary spend"),
]

PAYMENT_METHODS = ["UPI", "Cash", "Debit Card", "Credit Card", "Net Banking"]


def _style_header_row(ws, max_col: int, row_idx: int = 1) -> None:
    ws.row_dimensions[row_idx].height = 24
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.fill = NAVY_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER


def _add_excel_table(ws, name: str, ref: str) -> None:
    tab = Table(displayName=name, ref=ref)
    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tab)


def _auto_fit_columns(ws, min_width: int = 14, max_width: int = 46) -> None:
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len = 0
        for cell in col_cells:
            val = str(cell.value or "")
            if val.startswith("="):
                val = "₹1,000,000.00"
            max_len = max(max_len, len(val))
        # Extra padding (+6) keeps header text clear of Excel auto-filter dropdown buttons
        ws.column_dimensions[col_letter].width = max(min_width, min(max_len + 6, max_width))


def build_excel_workbook(out_path: Path = EXCEL_OUT_PATH) -> Path:
    """Create and save the 9-sheet analytical Excel workbook."""
    txn_df = pd.read_csv(CLEAN_TXN_PATH)
    txn_df["Date"] = pd.to_datetime(txn_df["Date"])
    bdg_df = pd.read_csv(CLEAN_BDG_PATH)

    txn_count = len(txn_df)
    bdg_count = len(bdg_df)
    txn_last_row = txn_count + 1
    bdg_last_row = bdg_count + 1

    wb = Workbook()

    # ==================== Sheet 1: Transactions ====================
    ws_txn = wb.active
    ws_txn.title = "Transactions"
    txn_headers = [
        "Transaction_ID",
        "Date",
        "Description",
        "Category",
        "Transaction_Type",
        "Account_Type",
        "Payment_Method",
        "Amount",
        "Month",
        "MonthStart",
    ]
    ws_txn.append(txn_headers)
    _style_header_row(ws_txn, len(txn_headers))

    for idx, row in enumerate(txn_df.itertuples(index=False), start=2):
        ws_txn.append([
            row.Transaction_ID,
            row.Date.date(),
            row.Description,
            row.Category,
            row.Transaction_Type,
            row.Account_Type,
            row.Payment_Method,
            float(row.Amount),
            f'=TEXT(B{idx},"yyyy-mm")',
            f"=DATE(YEAR(B{idx}),MONTH(B{idx}),1)",
        ])
        ws_txn.cell(row=idx, column=2).number_format = DATE_FMT
        ws_txn.cell(row=idx, column=8).number_format = INR_FMT
        ws_txn.cell(row=idx, column=10).number_format = DATE_FMT
        for c in range(1, 11):
            ws_txn.cell(row=idx, column=c).font = BODY_FONT
            ws_txn.cell(row=idx, column=c).border = THIN_BORDER

    ws_txn.freeze_panes = "A2"
    _add_excel_table(ws_txn, "TransactionsTable", f"A1:J{txn_last_row}")
    _auto_fit_columns(ws_txn, max_width=36)

    # ==================== Sheet 2: Monthly_Budget ====================
    ws_bdg = wb.create_sheet("Monthly_Budget")
    bdg_headers = ["Budget_ID", "Month", "Category", "Budget_Amount", "MonthStart"]
    ws_bdg.append(bdg_headers)
    _style_header_row(ws_bdg, len(bdg_headers))

    for idx, row in enumerate(bdg_df.itertuples(index=False), start=2):
        ws_bdg.append([
            row.Budget_ID,
            row.Month,
            row.Category,
            float(row.Budget_Amount),
            f"=DATE(VALUE(LEFT(B{idx},4)),VALUE(RIGHT(B{idx},2)),1)",
        ])
        ws_bdg.cell(row=idx, column=4).number_format = INR_FMT
        ws_bdg.cell(row=idx, column=5).number_format = DATE_FMT
        for c in range(1, 6):
            ws_bdg.cell(row=idx, column=c).font = BODY_FONT
            ws_bdg.cell(row=idx, column=c).border = THIN_BORDER

    ws_bdg.freeze_panes = "A2"
    _add_excel_table(ws_bdg, "MonthlyBudgetTable", f"A1:E{bdg_last_row}")
    _auto_fit_columns(ws_bdg)

    # ==================== Sheet 3: Categories ====================
    ws_cat_dim = wb.create_sheet("Categories")
    cat_dim_headers = [
        "Category",
        "Category_Group",
        "Is_Budgeted",
        "Description",
        "Transaction_Count",
        "Total_Volume_INR",
    ]
    ws_cat_dim.append(cat_dim_headers)
    _style_header_row(ws_cat_dim, len(cat_dim_headers))

    for idx, (cat, grp, is_b, desc) in enumerate(CATEGORY_INFO, start=2):
        ws_cat_dim.append([
            cat,
            grp,
            is_b,
            desc,
            f"=COUNTIF(Transactions!$D$2:$D${txn_last_row},A{idx})",
            f"=SUMIF(Transactions!$D$2:$D${txn_last_row},A{idx},Transactions!$H$2:$H${txn_last_row})",
        ])
        ws_cat_dim.cell(row=idx, column=5).number_format = INT_FMT
        ws_cat_dim.cell(row=idx, column=6).number_format = INR_FMT
        for c in range(1, 7):
            ws_cat_dim.cell(row=idx, column=c).font = BODY_FONT
            ws_cat_dim.cell(row=idx, column=c).border = THIN_BORDER

    ws_cat_dim.freeze_panes = "A2"
    _add_excel_table(ws_cat_dim, "CategoriesTable", f"A1:F{len(CATEGORY_INFO) + 1}")
    _auto_fit_columns(ws_cat_dim, max_width=58)

    # ==================== Sheet 4: Accounts ====================
    ws_acc = wb.create_sheet("Accounts")
    acc_headers = [
        "Account_Type",
        "Account_Category",
        "Description",
        "Transaction_Count",
        "Total_Income_INR",
        "Total_Expenses_INR",
        "Net_Flow_INR",
    ]
    ws_acc.append(acc_headers)
    _style_header_row(ws_acc, len(acc_headers))

    for idx, (acct, acat, desc) in enumerate(ACCOUNT_INFO, start=2):
        ws_acc.append([
            acct,
            acat,
            desc,
            f"=COUNTIF(Transactions!$F$2:$F${txn_last_row},A{idx})",
            f'=SUMIFS(Transactions!$H$2:$H${txn_last_row},Transactions!$F$2:$F${txn_last_row},A{idx},Transactions!$E$2:$E${txn_last_row},"Income")',
            f'=SUMIFS(Transactions!$H$2:$H${txn_last_row},Transactions!$F$2:$F${txn_last_row},A{idx},Transactions!$E$2:$E${txn_last_row},"Expense")',
            f"=E{idx}-F{idx}",
        ])
        ws_acc.cell(row=idx, column=4).number_format = INT_FMT
        for c_col in (5, 6, 7):
            ws_acc.cell(row=idx, column=c_col).number_format = INR_FMT
        for c in range(1, 8):
            ws_acc.cell(row=idx, column=c).font = BODY_FONT
            ws_acc.cell(row=idx, column=c).border = THIN_BORDER

    ws_acc.freeze_panes = "A2"
    _add_excel_table(ws_acc, "AccountsTable", f"A1:G{len(ACCOUNT_INFO) + 1}")
    _auto_fit_columns(ws_acc, max_width=56)

    # ==================== Sheet 6 (pre-referenced): Monthly_Analysis ====================
    ws_mon = wb.create_sheet("Monthly_Analysis")
    mon_headers = [
        "Month",
        "Monthly Income",
        "Monthly Expenses",
        "Monthly Savings",
        "Monthly Savings Rate",
    ]
    ws_mon.append(mon_headers)
    _style_header_row(ws_mon, len(mon_headers))

    months = sorted(bdg_df["Month"].unique().tolist())
    for idx, m in enumerate(months, start=2):
        ws_mon.append([
            m,
            f'=SUMIFS(Transactions!$H$2:$H${txn_last_row},Transactions!$I$2:$I${txn_last_row},A{idx},Transactions!$E$2:$E${txn_last_row},"Income")',
            f'=SUMIFS(Transactions!$H$2:$H${txn_last_row},Transactions!$I$2:$I${txn_last_row},A{idx},Transactions!$E$2:$E${txn_last_row},"Expense")',
            f"=B{idx}-C{idx}",
            f"=IFERROR(D{idx}/B{idx},0)",
        ])
        for c_col in (2, 3, 4):
            ws_mon.cell(row=idx, column=c_col).number_format = INR_FMT
        ws_mon.cell(row=idx, column=5).number_format = PCT_FMT
        for c in range(1, 6):
            ws_mon.cell(row=idx, column=c).font = BODY_FONT
            ws_mon.cell(row=idx, column=c).border = THIN_BORDER

    mon_tot_row = len(months) + 2
    ws_mon.append([
        "Total / Overall",
        f"=SUM(B2:B{mon_tot_row - 1})",
        f"=SUM(C2:C{mon_tot_row - 1})",
        f"=SUM(D2:D{mon_tot_row - 1})",
        f"=IFERROR(D{mon_tot_row}/B{mon_tot_row},0)",
    ])
    for c in range(1, 6):
        cell = ws_mon.cell(row=mon_tot_row, column=c)
        cell.font = BOLD_FONT
        cell.fill = TOTAL_FILL
        cell.border = THIN_BORDER
    for c_col in (2, 3, 4):
        ws_mon.cell(row=mon_tot_row, column=c_col).number_format = INR_FMT
    ws_mon.cell(row=mon_tot_row, column=5).number_format = PCT_FMT

    ws_mon.conditional_formatting.add(
        f"D2:D{mon_tot_row - 1}",
        CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL, font=RED_FONT),
    )
    ws_mon.conditional_formatting.add(
        f"D2:D{mon_tot_row - 1}",
        CellIsRule(operator="greaterThanOrEqual", formula=["0"], fill=GREEN_FILL, font=GREEN_FONT),
    )
    ws_mon.freeze_panes = "A2"
    ws_mon.auto_filter.ref = f"A1:E{mon_tot_row - 1}"
    _auto_fit_columns(ws_mon)

    # ==================== Sheet 7 (pre-referenced): Category_Analysis ====================
    ws_cat = wb.create_sheet("Category_Analysis")
    cat_headers = [
        "Category",
        "Total Expenses",
        "Percentage of Total Expenses",
        "Budget Amount",
        "Actual Spending",
        "Budget Difference",
        "Budget Status",
    ]
    ws_cat.append(cat_headers)
    _style_header_row(ws_cat, len(cat_headers))

    # Order expense categories dynamically by actual expense descending
    exp_cats = (
        txn_df[txn_df["Transaction_Type"] == "Expense"]
        .groupby("Category")["Amount"]
        .sum()
        .sort_values(ascending=False)
        .index.tolist()
    )
    cat_tot_row = len(exp_cats) + 2

    for idx, cat in enumerate(exp_cats, start=2):
        ws_cat.append([
            cat,
            f'=SUMIFS(Transactions!$H$2:$H${txn_last_row},Transactions!$D$2:$D${txn_last_row},A{idx},Transactions!$E$2:$E${txn_last_row},"Expense")',
            f"=IFERROR(B{idx}/$B${cat_tot_row},0)",
            f"=SUMIF(Monthly_Budget!$C$2:$C${bdg_last_row},A{idx},Monthly_Budget!$D$2:$D${bdg_last_row})",
            f"=B{idx}",
            f"=D{idx}-E{idx}",
            f'=IF(E{idx}>D{idx},"Overspent","Within Budget")',
        ])
        for c_col in (2, 4, 5, 6):
            ws_cat.cell(row=idx, column=c_col).number_format = INR_FMT
        ws_cat.cell(row=idx, column=3).number_format = PCT_FMT
        for c in range(1, 8):
            ws_cat.cell(row=idx, column=c).font = BODY_FONT
            ws_cat.cell(row=idx, column=c).border = THIN_BORDER

    ws_cat.append([
        "Total",
        f"=SUM(B2:B{cat_tot_row - 1})",
        f"=SUM(C2:C{cat_tot_row - 1})",
        f"=SUM(D2:D{cat_tot_row - 1})",
        f"=SUM(E2:E{cat_tot_row - 1})",
        f"=SUM(F2:F{cat_tot_row - 1})",
        f'=IF(E{cat_tot_row}>D{cat_tot_row},"Overspent","Within Budget")',
    ])
    for c in range(1, 8):
        cell = ws_cat.cell(row=cat_tot_row, column=c)
        cell.font = BOLD_FONT
        cell.fill = TOTAL_FILL
        cell.border = THIN_BORDER
    for c_col in (2, 4, 5, 6):
        ws_cat.cell(row=cat_tot_row, column=c_col).number_format = INR_FMT
    ws_cat.cell(row=cat_tot_row, column=3).number_format = PCT_FMT

    ws_cat.conditional_formatting.add(
        f"G2:G{cat_tot_row}",
        CellIsRule(operator="equal", formula=['"Overspent"'], fill=RED_FILL, font=RED_FONT),
    )
    ws_cat.conditional_formatting.add(
        f"F2:F{cat_tot_row}",
        CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL, font=RED_FONT),
    )
    ws_cat.freeze_panes = "A2"
    ws_cat.auto_filter.ref = f"A1:G{cat_tot_row - 1}"
    _auto_fit_columns(ws_cat)

    # ==================== Sheet 8: Payment_Analysis ====================
    ws_pay = wb.create_sheet("Payment_Analysis")
    pay_headers = [
        "Payment_Method",
        "Transaction_Count",
        "Expense_Count",
        "Total_Spending_INR",
        "Total_Volume_INR",
        "Transaction_Share",
    ]
    ws_pay.append(pay_headers)
    _style_header_row(ws_pay, len(pay_headers))

    pay_tot_row = len(PAYMENT_METHODS) + 2
    for idx, pm in enumerate(PAYMENT_METHODS, start=2):
        ws_pay.append([
            pm,
            f"=COUNTIF(Transactions!$G$2:$G${txn_last_row},A{idx})",
            f'=COUNTIFS(Transactions!$G$2:$G${txn_last_row},A{idx},Transactions!$E$2:$E${txn_last_row},"Expense")',
            f'=SUMIFS(Transactions!$H$2:$H${txn_last_row},Transactions!$G$2:$G${txn_last_row},A{idx},Transactions!$E$2:$E${txn_last_row},"Expense")',
            f"=SUMIF(Transactions!$G$2:$G${txn_last_row},A{idx},Transactions!$H$2:$H${txn_last_row})",
            f"=IFERROR(B{idx}/$B${pay_tot_row},0)",
        ])
        ws_pay.cell(row=idx, column=2).number_format = INT_FMT
        ws_pay.cell(row=idx, column=3).number_format = INT_FMT
        ws_pay.cell(row=idx, column=4).number_format = INR_FMT
        ws_pay.cell(row=idx, column=5).number_format = INR_FMT
        ws_pay.cell(row=idx, column=6).number_format = PCT_FMT
        for c in range(1, 7):
            ws_pay.cell(row=idx, column=c).font = BODY_FONT
            ws_pay.cell(row=idx, column=c).border = THIN_BORDER

    ws_pay.append([
        "Total",
        f"=SUM(B2:B{pay_tot_row - 1})",
        f"=SUM(C2:C{pay_tot_row - 1})",
        f"=SUM(D2:D{pay_tot_row - 1})",
        f"=SUM(E2:E{pay_tot_row - 1})",
        f"=SUM(F2:F{pay_tot_row - 1})",
    ])
    for c in range(1, 7):
        cell = ws_pay.cell(row=pay_tot_row, column=c)
        cell.font = BOLD_FONT
        cell.fill = TOTAL_FILL
        cell.border = THIN_BORDER
    ws_pay.cell(row=pay_tot_row, column=2).number_format = INT_FMT
    ws_pay.cell(row=pay_tot_row, column=3).number_format = INT_FMT
    ws_pay.cell(row=pay_tot_row, column=4).number_format = INR_FMT
    ws_pay.cell(row=pay_tot_row, column=5).number_format = INR_FMT
    ws_pay.cell(row=pay_tot_row, column=6).number_format = PCT_FMT
    ws_pay.freeze_panes = "A2"
    ws_pay.auto_filter.ref = f"A1:F{pay_tot_row - 1}"
    _auto_fit_columns(ws_pay)

    # ==================== Sheet 5: KPI_Summary ====================
    ws_kpi = wb.create_sheet("KPI_Summary", 4)
    kpi_headers = ["KPI Name", "Calculated Value", "Formula Description"]
    ws_kpi.append(kpi_headers)
    _style_header_row(ws_kpi, len(kpi_headers))

    kpi_rows = [
        ("Total Income", f'=SUMIFS(Transactions!$H$2:$H${txn_last_row},Transactions!$E$2:$E${txn_last_row},"Income")', INR_FMT, "Sum of all Income transactions (INR ₹)"),
        ("Total Expenses", f'=SUMIFS(Transactions!$H$2:$H${txn_last_row},Transactions!$E$2:$E${txn_last_row},"Expense")', INR_FMT, "Sum of all Expense transactions (INR ₹)"),
        ("Total Savings", "=B2-B3", INR_FMT, "Total Income minus Total Expenses"),
        ("Savings Rate", "=IFERROR(B4/B2,0)", PCT_FMT, "Total Savings divided by Total Income"),
        ("Average Monthly Expenses", "=AVERAGE(Monthly_Analysis!$C$2:$C$13)", INR_FMT, "Average expense across the 12 months"),
        ("Highest Spending Category", "=INDEX(Category_Analysis!$A$2:$A$9,MATCH(MAX(Category_Analysis!$B$2:$B$9),Category_Analysis!$B$2:$B$9,0))", "@", "Category with maximum total expense"),
        ("Total Transactions", f"=COUNTA(Transactions!$A$2:$A${txn_last_row})", INT_FMT, "Count of all transaction records"),
        ("Average Transaction Value", f"=AVERAGE(Transactions!$H$2:$H${txn_last_row})", INR_FMT, "Mean transaction amount across all records"),
        ("Total Planned Budget (12M)", f"=SUM(Monthly_Budget!$D$2:$D${bdg_last_row})", INR_FMT, "Sum of 96 monthly expense category budgets"),
        ("Budget Remaining", "=B10-B3", INR_FMT, "Total Planned Budget minus Total Expenses"),
        ("Budget Utilization %", "=IFERROR(B3/B10,0)", PCT_FMT, "Actual Expenses divided by Total Planned Budget"),
    ]
    for idx, (name, formula, num_fmt, desc) in enumerate(kpi_rows, start=2):
        ws_kpi.append([name, formula, desc])
        ws_kpi.cell(row=idx, column=1).font = BOLD_FONT
        ws_kpi.cell(row=idx, column=2).font = BOLD_FONT
        ws_kpi.cell(row=idx, column=2).number_format = num_fmt
        ws_kpi.cell(row=idx, column=3).font = BODY_FONT
        for c in range(1, 4):
            ws_kpi.cell(row=idx, column=c).border = THIN_BORDER

    ws_kpi.freeze_panes = "A2"
    _auto_fit_columns(ws_kpi, max_width=52)

    # Ensure exact sheet order:
    # 1 Transactions, 2 Monthly_Budget, 3 Categories, 4 Accounts,
    # 5 KPI_Summary, 6 Monthly_Analysis, 7 Category_Analysis, 8 Payment_Analysis, 9 Dashboard
    # (Already in order 1..8 right now!)

    # ==================== Sheet 9: Dashboard ====================
    ws_dash = wb.create_sheet("Dashboard")
    ws_dash.views.sheetView[0].showGridLines = False

    ws_dash.merge_cells("B2:M2")
    ws_dash["B2"] = "Personal Expense Tracker and Budget Dashboard — Excel Executive Dashboard (2025)"
    ws_dash["B2"].font = TITLE_FONT
    ws_dash["B2"].alignment = Alignment(horizontal="left", vertical="center")
    ws_dash.row_dimensions[2].height = 28

    ws_dash.merge_cells("B3:M3")
    ws_dash["B3"] = "Dynamic Excel Formulas Linked to Synthetic INR (₹) Transactions (1,000 rows) & Monthly Budgets (96 rows)"
    ws_dash["B3"].font = SUBTITLE_FONT
    ws_dash.row_dimensions[3].height = 20

    # KPI Cards row 1 (B5:M6) & row 2 (B8:M9)
    cards = [
        ("B5", "D5", "B6", "D6", "TOTAL INCOME", "=KPI_Summary!B2", INR_FMT),
        ("E5", "G5", "E6", "G6", "TOTAL EXPENSES", "=KPI_Summary!B3", INR_FMT),
        ("H5", "J5", "H6", "J6", "TOTAL SAVINGS", "=KPI_Summary!B4", INR_FMT),
        ("K5", "M5", "K6", "M6", "SAVINGS RATE", "=KPI_Summary!B5", PCT_FMT),
        ("B8", "D8", "B9", "D9", "AVG MONTHLY EXPENSES", "=KPI_Summary!B6", INR_FMT),
        ("E8", "G8", "E9", "G9", "TOP EXPENSE CATEGORY", "=KPI_Summary!B7", "@"),
        ("H8", "J8", "H9", "J9", "TOTAL BUDGET (12M)", "=KPI_Summary!B10", INR_FMT),
        ("K8", "M8", "K9", "M9", "BUDGET REMAINING", "=KPI_Summary!B11", INR_FMT),
    ]
    for l_start, l_end, v_start, v_end, title, formula, fmt in cards:
        ws_dash.merge_cells(f"{l_start}:{l_end}")
        ws_dash.merge_cells(f"{v_start}:{v_end}")
        ws_dash[l_start] = title
        ws_dash[l_start].font = CARD_LABEL_FONT
        ws_dash[l_start].alignment = Alignment(horizontal="center", vertical="center")
        ws_dash[v_start] = formula
        ws_dash[v_start].font = CARD_VAL_FONT
        ws_dash[v_start].number_format = fmt
        ws_dash[v_start].alignment = Alignment(horizontal="center", vertical="center")

        # Style merged card box
        start_col = ws_dash[l_start].column
        end_col = ws_dash[l_end].column
        l_row = ws_dash[l_start].row
        v_row = ws_dash[v_start].row
        for r in (l_row, v_row):
            for c in range(start_col, end_col + 1):
                cell = ws_dash.cell(row=r, column=c)
                cell.fill = CARD_BG_FILL
                cell.border = THIN_BORDER
    ws_dash.row_dimensions[5].height = 20
    ws_dash.row_dimensions[6].height = 28
    ws_dash.row_dimensions[8].height = 20
    ws_dash.row_dimensions[9].height = 28

    for col_idx in range(2, 14):
        ws_dash.column_dimensions[get_column_letter(col_idx)].width = 15

    # Chart 1: Monthly Income vs Expenses
    c1 = BarChart()
    c1.type = "col"
    c1.grouping = "clustered"
    c1.title = "Monthly Income vs. Expenses (INR ₹)"
    c1.y_axis.number_format = '₹#,##0,"k"'
    c1.x_axis.delete = False
    c1.y_axis.delete = False
    c1.legend.position = "b"
    data1 = Reference(ws_mon, min_col=2, max_col=3, min_row=1, max_row=13)
    cats1 = Reference(ws_mon, min_col=1, min_row=2, max_row=13)
    c1.add_data(data1, titles_from_data=True)
    c1.set_categories(cats1)
    c1.width = 16.0
    c1.height = 9.5
    ws_dash.add_chart(c1, "B11")

    # Chart 2: Monthly Savings Trend
    c2 = LineChart()
    c2.title = "Monthly Net Savings Trend (INR ₹)"
    c2.y_axis.number_format = '₹#,##0,"k";-₹#,##0,"k";₹0'
    c2.y_axis.crosses = "min"
    c2.x_axis.tickLblPos = "low"
    c2.x_axis.delete = False
    c2.y_axis.delete = False
    c2.legend = None
    data2 = Reference(ws_mon, min_col=4, max_col=4, min_row=1, max_row=13)
    c2.add_data(data2, titles_from_data=True)
    c2.set_categories(cats1)
    if c2.series:
        c2.series[0].graphicalProperties.line.solidFill = "1F4E79"
        c2.series[0].graphicalProperties.line.width = 28000
        c2.series[0].marker.symbol = "circle"
        c2.series[0].marker.size = 6
    c2.width = 16.0
    c2.height = 9.5
    ws_dash.add_chart(c2, "H11")

    # Chart 3: Category-wise Expenses
    c3 = BarChart()
    c3.type = "bar"
    c3.title = "Category-wise Total Expenses (INR ₹)"
    c3.y_axis.number_format = '₹#,##0,"k"'
    c3.x_axis.delete = False
    c3.y_axis.delete = False
    c3.legend = None
    data3 = Reference(ws_cat, min_col=2, max_col=2, min_row=1, max_row=9)
    cats3 = Reference(ws_cat, min_col=1, min_row=2, max_row=9)
    c3.add_data(data3, titles_from_data=True)
    c3.set_categories(cats3)
    if c3.series:
        c3.series[0].graphicalProperties.solidFill = "2B6CB0"
    c3.width = 16.0
    c3.height = 9.5
    ws_dash.add_chart(c3, "B30")

    # Chart 4: Budget vs Actual Spending
    c4 = BarChart()
    c4.type = "col"
    c4.grouping = "clustered"
    c4.title = "Category Budget vs. Actual Spending (12M)"
    c4.y_axis.number_format = '₹#,##0,"k"'
    c4.x_axis.delete = False
    c4.y_axis.delete = False
    c4.legend.position = "b"
    data4 = Reference(ws_cat, min_col=4, max_col=5, min_row=1, max_row=9)
    c4.add_data(data4, titles_from_data=True)
    c4.set_categories(cats3)
    c4.width = 16.0
    c4.height = 9.5
    ws_dash.add_chart(c4, "H30")

    # Chart 5: Payment Method Distribution
    c5 = DoughnutChart()
    c5.title = "Payment Method Transaction Distribution"
    c5.legend.position = "r"
    data5 = Reference(ws_pay, min_col=2, max_col=2, min_row=1, max_row=6)
    cats5 = Reference(ws_pay, min_col=1, min_row=2, max_row=6)
    c5.add_data(data5, titles_from_data=True)
    c5.set_categories(cats5)
    c5.width = 16.0
    c5.height = 9.5
    ws_dash.add_chart(c5, "B49")

    # Summary Overspending Mini-Table on Dashboard (H49:M58)
    ws_dash["H49"] = "Category"
    ws_dash["I49"] = "Budget (12M)"
    ws_dash["J49"] = "Actual Spend"
    ws_dash["K49"] = "Difference"
    ws_dash["L49"] = "Share %"
    ws_dash["M49"] = "Status"
    for col_i in range(8, 14):
        cell = ws_dash.cell(row=49, column=col_i)
        cell.fill = NAVY_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER
    for offset in range(8):
        src_r = 2 + offset
        dst_r = 50 + offset
        ws_dash.cell(row=dst_r, column=8, value=f"=Category_Analysis!A{src_r}").font = BODY_FONT
        c_b = ws_dash.cell(row=dst_r, column=9, value=f"=Category_Analysis!D{src_r}")
        c_a = ws_dash.cell(row=dst_r, column=10, value=f"=Category_Analysis!E{src_r}")
        c_d = ws_dash.cell(row=dst_r, column=11, value=f"=Category_Analysis!F{src_r}")
        c_s = ws_dash.cell(row=dst_r, column=12, value=f"=Category_Analysis!C{src_r}")
        c_st = ws_dash.cell(row=dst_r, column=13, value=f"=Category_Analysis!G{src_r}")
        for mc in (c_b, c_a, c_d):
            mc.number_format = INR_FMT
            mc.font = BODY_FONT
        c_s.number_format = PCT_FMT
        c_s.font = BODY_FONT
        c_st.font = RED_FONT
        c_st.fill = RED_FILL
        for col_i in range(8, 14):
            ws_dash.cell(row=dst_r, column=col_i).border = THIN_BORDER

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


def main() -> None:
    path = build_excel_workbook()
    print(f"Created {path} ({path.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
