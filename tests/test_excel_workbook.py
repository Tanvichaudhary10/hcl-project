"""Tests for Phase 2 analytical Excel workbook (reports/expense_analysis.xlsx)."""

from pathlib import Path
from openpyxl import load_workbook

PROJECT_ROOT = Path(__file__).resolve().parent.parent
EXCEL_PATH = PROJECT_ROOT / "reports" / "expense_analysis.xlsx"


def test_excel_workbook_exists_and_has_all_nine_sheets():
    assert EXCEL_PATH.exists()
    wb = load_workbook(EXCEL_PATH, data_only=False)
    expected_sheets = [
        "Transactions",
        "Monthly_Budget",
        "Categories",
        "Accounts",
        "KPI_Summary",
        "Monthly_Analysis",
        "Category_Analysis",
        "Payment_Analysis",
        "Dashboard",
    ]
    assert wb.sheetnames == expected_sheets


def test_excel_sheets_have_expected_rows_columns_and_charts():
    wb = load_workbook(EXCEL_PATH, data_only=False)

    ws_txn = wb["Transactions"]
    txn_headers = [ws_txn.cell(1, c).value for c in range(1, 11)]
    assert txn_headers == [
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
    assert ws_txn.max_row == 1001

    ws_bdg = wb["Monthly_Budget"]
    bdg_headers = [ws_bdg.cell(1, c).value for c in range(1, 6)]
    assert bdg_headers == ["Budget_ID", "Month", "Category", "Budget_Amount", "MonthStart"]
    assert ws_bdg.max_row == 97

    ws_dash = wb["Dashboard"]
    assert len(ws_dash._charts) == 5


def test_excel_kpis_use_dynamic_formulas_and_cache_verified_values():
    wb_f = load_workbook(EXCEL_PATH, data_only=False)
    ws_kpi_f = wb_f["KPI_Summary"]
    for row_idx in range(2, 13):
        val = ws_kpi_f.cell(row_idx, 2).value
        assert isinstance(val, str) and val.startswith("="), f"Row {row_idx} should be an Excel formula"

    # Also verify cached values written by Excel COM recalculation match P9/SQLite totals
    wb_v = load_workbook(EXCEL_PATH, data_only=True)
    ws_kpi_v = wb_v["KPI_Summary"]
    assert round(float(ws_kpi_v["B2"].value), 2) == 1005553.86
    assert round(float(ws_kpi_v["B3"].value), 2) == 1112994.51
    assert round(float(ws_kpi_v["B4"].value), 2) == -107440.65
    assert ws_kpi_v["B7"].value == "Shopping"
    assert int(ws_kpi_v["B8"].value) == 1000
    assert round(float(ws_kpi_v["B10"].value), 2) == 570000.00
    assert round(float(ws_kpi_v["B11"].value), 2) == -542994.51

    # Verify zero Excel formula error strings across all sheets
    error_tokens = {"#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!"}
    for sheet in wb_v.worksheets:
        for row in sheet.iter_rows(values_only=True):
            for cell_val in row:
                if isinstance(cell_val, str):
                    assert cell_val not in error_tokens
