from pathlib import Path
from openpyxl import load_workbook


MASTER_XLSX = Path(__file__).resolve().parents[1] / "reports" / "Personal_Expense_Tracker_Master.xlsx"

EXPECTED_SHEETS = [
    "Executive_Summary",
    "Monthly_And_Category_KPIs",
    "Account_Payment_Charts",
    "Data_Quality_And_Tests",
    "Q1_to_Q3_Overall_KPIs",
    "Q4_Q5_Q12_Monthly_CashFlow",
    "Q6_Q7_Category_Expenses",
    "Q8_Monthly_Budget_vs_Actual",
    "Q9_Overspending_Rows",
    "Q10_Q11_Account_And_Payment",
    "CLEAN_Date_Dimension",
    "CLEAN_Category_Dimension",
    "CLEAN_Account_Dimension",
    "CLEAN_Payment_Method_Dim",
    "CLEAN_Transactions",
    "CLEAN_Monthly_Budgets",
    "Data_Dictionary",
]

ERROR_TOKENS = {"#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!"}


def test_master_workbook_exists_and_has_17_sheets():
    assert MASTER_XLSX.exists(), f"Missing master workbook: {MASTER_XLSX}"
    wb = load_workbook(MASTER_XLSX, read_only=True, data_only=False)
    try:
        assert wb.sheetnames == EXPECTED_SHEETS
    finally:
        wb.close()


def test_master_workbook_live_formulas_and_parity():
    wb_f = load_workbook(MASTER_XLSX, data_only=False)
    wb_v = load_workbook(MASTER_XLSX, data_only=True)
    try:
        exec_f = wb_f["Executive_Summary"]
        exec_v = wb_v["Executive_Summary"]
        for row in range(18, 28):
            formula_cell = exec_f[f"B{row}"].value
            parity_formula = exec_f[f"D{row}"].value
            parity_cached = exec_v[f"D{row}"].value
            assert isinstance(formula_cell, str) and formula_cell.startswith("="), (
                f"Expected formula in Executive_Summary!B{row}, got {formula_cell!r}"
            )
            assert isinstance(parity_formula, str) and parity_formula.startswith("="), (
                f"Expected parity formula in Executive_Summary!D{row}, got {parity_formula!r}"
            )
            assert parity_cached == "MATCH", (
                f"Expected MATCH in Executive_Summary!D{row}, got {parity_cached!r} "
                f"(Excel={exec_v[f'B{row}'].value!r}, Benchmark={exec_v[f'C{row}'].value!r})"
            )

        # Verify Monthly_And_Category_KPIs and Account_Payment_Charts contain live formulas
        mk_f = wb_f["Monthly_And_Category_KPIs"]
        mk_formulas = [
            cell.value
            for row in mk_f.iter_rows(values_only=False)
            for cell in row
            if isinstance(cell.value, str) and cell.value.startswith("=")
        ]
        assert len(mk_formulas) > 0, "Expected live formulas in Monthly_And_Category_KPIs"

        ap_f = wb_f["Account_Payment_Charts"]
        ap_formulas = [
            cell.value
            for row in ap_f.iter_rows(values_only=False)
            for cell in row
            if isinstance(cell.value, str) and cell.value.startswith("=")
        ]
        assert len(ap_formulas) > 0, "Expected live formulas in Account_Payment_Charts"
        assert len(ap_f._charts) == 4, f"Expected 4 charts on Account_Payment_Charts, got {len(ap_f._charts)}"
    finally:
        wb_f.close()
        wb_v.close()


def test_master_workbook_data_counts_and_zero_errors():
    wb_v = load_workbook(MASTER_XLSX, data_only=True)
    try:
        tx_ws = wb_v["CLEAN_Transactions"]
        assert tx_ws.max_row - 1 == 1000, f"Expected 1000 transaction rows, got {tx_ws.max_row - 1}"

        bg_ws = wb_v["CLEAN_Monthly_Budgets"]
        assert bg_ws.max_row - 1 == 96, f"Expected 96 monthly budget rows, got {bg_ws.max_row - 1}"

        for name in wb_v.sheetnames:
            ws = wb_v[name]
            for row in ws.iter_rows(values_only=True):
                for val in row:
                    if isinstance(val, str):
                        assert val.strip() not in ERROR_TOKENS, f"Formula error {val!r} found in sheet {name}"
    finally:
        wb_v.close()
