"""Tests for Phase 6 data cleaning pipeline and output artifacts."""

import sys
from pathlib import Path

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from data_cleaning import (  # noqa: E402
    CLEAN_BUDGETS_PATH,
    CLEAN_TRANSACTIONS_PATH,
    CLEANING_LOG_PATH,
    EXPECTED_BUDGET_COLUMNS,
    EXPECTED_TXN_COLUMNS,
    RAW_BUDGETS_PATH,
    RAW_TRANSACTIONS_PATH,
    clean_budgets,
    clean_transactions,
)


def test_processed_outputs_and_log_exist():
    assert CLEAN_TRANSACTIONS_PATH.exists()
    assert CLEAN_BUDGETS_PATH.exists()
    assert CLEANING_LOG_PATH.exists()
    assert (PROJECT_ROOT / "docs" / "data_quality_report.docx").exists()


def test_cleaned_csv_schemas_types_and_counts():
    raw_txn = pd.read_excel(RAW_TRANSACTIONS_PATH)
    raw_bdg = pd.read_excel(RAW_BUDGETS_PATH)

    clean_txn = pd.read_csv(CLEAN_TRANSACTIONS_PATH, parse_dates=["Date"])
    clean_bdg = pd.read_csv(CLEAN_BUDGETS_PATH)

    assert list(clean_txn.columns) == EXPECTED_TXN_COLUMNS
    assert list(clean_bdg.columns) == EXPECTED_BUDGET_COLUMNS
    assert len(clean_txn) == len(raw_txn) == 1000
    assert len(clean_bdg) == len(raw_bdg) == 96

    assert pd.api.types.is_datetime64_any_dtype(clean_txn["Date"])
    assert pd.api.types.is_numeric_dtype(clean_txn["Amount"])
    assert pd.api.types.is_numeric_dtype(clean_bdg["Budget_Amount"])
    assert clean_txn.isna().sum().sum() == 0
    assert clean_bdg.isna().sum().sum() == 0


def test_cleaning_log_sheets_present():
    xl = pd.ExcelFile(CLEANING_LOG_PATH)
    assert set(xl.sheet_names) == {"Summary", "Cleaning_Steps", "Flagged_Records"}
    summary = pd.read_excel(CLEANING_LOG_PATH, sheet_name="Summary")
    assert len(summary) == 2


def test_cleaning_standardizes_and_flags_instead_of_dropping():
    dirty_txn = pd.DataFrame([
        {
            "Transaction_ID": " TXN9001 ",
            "Date": "2025-05-10",
            "Transaction_Type": "expense",
            "Category": " food ",
            "Amount": "250.50",
            "Payment_Method": "upi",
            "Account_Type": None,
            "Description": None,
        },
        {
            "Transaction_ID": " TXN9001 ",
            "Date": "2025-05-10",
            "Transaction_Type": "expense",
            "Category": " food ",
            "Amount": "250.50",
            "Payment_Method": "upi",
            "Account_Type": None,
            "Description": None,
        },
        {
            "Transaction_ID": "TXN9002",
            "Date": "invalid-date",
            "Transaction_Type": "Expense",
            "Category": "Bills",
            "Amount": -100.0,
            "Payment_Method": "Cash",
            "Account_Type": "Cash Wallet",
            "Description": "Bad row to flag",
        },
    ])
    logs = []
    cleaned, flagged = clean_transactions(dirty_txn, logs)

    # Exact duplicate row removed (3 -> 2), uncorrectable row preserved & flagged
    assert len(cleaned) == 2
    assert len(flagged) == 1
    assert flagged.iloc[0]["Transaction_ID"] == "TXN9002"
    row1 = cleaned[cleaned["Transaction_ID"] == "TXN9001"].iloc[0]
    assert row1["Transaction_Type"] == "Expense"
    assert row1["Category"] == "Food"
    assert row1["Payment_Method"] == "UPI"
    assert row1["Account_Type"] == "Savings Account"
    assert row1["Description"] == "No Description Provided"

    dirty_bdg = pd.DataFrame([
        {"Budget_ID": "BDG901", "Month": "2025-05", "Category": " food ", "Budget_Amount": "5000"},
    ])
    cleaned_b, flagged_b = clean_budgets(dirty_bdg, logs)
    assert len(cleaned_b) == 1
    assert len(flagged_b) == 0
    assert cleaned_b.iloc[0]["Category"] == "Food"
    assert cleaned_b.iloc[0]["Budget_Amount"] == 5000.0
