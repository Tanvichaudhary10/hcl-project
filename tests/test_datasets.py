"""Validation tests for generated raw synthetic datasets (Phase 4)."""

import sqlite3
from pathlib import Path

import numpy as np
import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parent.parent
TRANSACTIONS_PATH = PROJECT_ROOT / "data" / "raw" / "transactions.xlsx"
BUDGETS_PATH = PROJECT_ROOT / "data" / "raw" / "monthly_budgets.xlsx"

ALLOWED_TYPES = {"Income", "Expense"}
ALLOWED_CATEGORIES = {
    "Food",
    "Transportation",
    "Shopping",
    "Education",
    "Healthcare",
    "Bills",
    "Entertainment",
    "Salary",
    "Freelancing",
    "Other",
}
EXPENSE_CATEGORIES = {
    "Food",
    "Transportation",
    "Shopping",
    "Education",
    "Healthcare",
    "Bills",
    "Entertainment",
    "Other",
}
ALLOWED_PAYMENT_METHODS = {"Cash", "UPI", "Debit Card", "Credit Card", "Net Banking"}
ALLOWED_ACCOUNT_TYPES = {"Savings Account", "Cash Wallet", "Credit Card"}


def test_raw_files_exist():
    assert TRANSACTIONS_PATH.exists()
    assert BUDGETS_PATH.exists()


def test_transactions_quality_and_schema():
    df = pd.read_excel(TRANSACTIONS_PATH)
    expected_cols = [
        "Transaction_ID",
        "Date",
        "Transaction_Type",
        "Category",
        "Amount",
        "Payment_Method",
        "Account_Type",
        "Description",
    ]
    assert list(df.columns) == expected_cols
    assert 950 <= len(df) <= 1050

    # Missing values & duplicates
    assert df.isna().sum().sum() == 0
    assert df.duplicated().sum() == 0
    assert df["Transaction_ID"].is_unique

    # Dates cover 12 months and are valid
    dates = pd.to_datetime(df["Date"], errors="coerce")
    assert dates.isna().sum() == 0
    assert dates.dt.to_period("M").nunique() == 12

    # Positive valid amounts
    amounts = pd.to_numeric(df["Amount"], errors="coerce")
    assert amounts.isna().sum() == 0
    assert np.isfinite(amounts).all()
    assert (amounts > 0).all()

    # Consistent categories, types, payment methods, account types
    assert set(df["Transaction_Type"]).issubset(ALLOWED_TYPES)
    assert {"Income", "Expense"}.issubset(set(df["Transaction_Type"]))
    assert set(df["Category"]) == ALLOWED_CATEGORIES
    assert (df["Category"] == df["Category"].str.strip()).all()
    assert set(df["Payment_Method"]) == ALLOWED_PAYMENT_METHODS
    assert set(df["Account_Type"]) == ALLOWED_ACCOUNT_TYPES


def test_monthly_budgets_quality_and_schema():
    df = pd.read_excel(BUDGETS_PATH)
    assert list(df.columns) == ["Budget_ID", "Month", "Category", "Budget_Amount"]
    assert len(df) == 96
    assert df.isna().sum().sum() == 0
    assert df.duplicated().sum() == 0
    assert df["Budget_ID"].is_unique
    assert df.duplicated(subset=["Month", "Category"]).sum() == 0
    assert set(df["Category"]) == EXPENSE_CATEGORIES
    assert (df["Budget_Amount"] > 0).all()


def test_sqlite_loading_and_querying():
    txn_df = pd.read_excel(TRANSACTIONS_PATH)
    bdg_df = pd.read_excel(BUDGETS_PATH)

    conn = sqlite3.connect(":memory:")
    try:
        txn_df.to_sql("transactions", conn, index=False, if_exists="replace")
        bdg_df.to_sql("monthly_budgets", conn, index=False, if_exists="replace")

        txn_count = conn.execute("SELECT COUNT(*) FROM transactions").fetchone()[0]
        bdg_count = conn.execute("SELECT COUNT(*) FROM monthly_budgets").fetchone()[0]
        assert txn_count == len(txn_df)
        assert bdg_count == len(bdg_df)

        # Verify income and expense can be grouped and budgets joined by month + category
        joined = conn.execute(
            """
            SELECT b.Month, b.Category, b.Budget_Amount,
                   COALESCE(SUM(t.Amount), 0) AS Actual_Spend
            FROM monthly_budgets b
            LEFT JOIN transactions t
              ON strftime('%Y-%m', t.Date) = b.Month
             AND t.Category = b.Category
             AND t.Transaction_Type = 'Expense'
            GROUP BY b.Month, b.Category, b.Budget_Amount
            """
        ).fetchall()
        assert len(joined) == 96
    finally:
        conn.close()
