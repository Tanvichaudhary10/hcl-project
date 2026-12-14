"""Tests for P11 Streamlit dashboard data and calculation helpers."""

import sys
from pathlib import Path

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT / "dashboard"))

from app import (  # noqa: E402
    BUDGETS_CSV,
    DATABASE_PATH,
    TRANSACTIONS_CSV,
    apply_filters,
    build_budget_status,
    calculate_kpis,
    load_budgets_from_csv,
    load_transactions_from_csv,
)


def test_p11_source_files_exist():
    assert TRANSACTIONS_CSV.exists()
    assert BUDGETS_CSV.exists()
    assert DATABASE_PATH.exists()


def test_p11_loads_cleaned_data_and_required_columns():
    transactions = load_transactions_from_csv(TRANSACTIONS_CSV)
    budgets = load_budgets_from_csv(BUDGETS_CSV)

    assert len(transactions) == 1000
    assert len(budgets) == 96
    assert {"Month", "Month_Label"}.issubset(transactions.columns)
    assert "Month_Label" in budgets.columns


def test_p11_filters_and_dynamic_kpis():
    transactions = load_transactions_from_csv(TRANSACTIONS_CSV)
    budgets = load_budgets_from_csv(BUDGETS_CSV)

    filtered_transactions, filtered_budgets = apply_filters(
        transactions,
        budgets,
        pd.Timestamp("2025-01-01"),
        pd.Timestamp("2025-01-31"),
        {"2025-01"},
        {"Food"},
        set(),
        set(),
        set(),
    )
    kpis = calculate_kpis(filtered_transactions, filtered_budgets)

    assert kpis["total_income"] == 0.0
    assert kpis["total_expenses"] == round(
        float(
            filtered_transactions.loc[
                filtered_transactions["Transaction_Type"] == "Expense",
                "Amount",
            ].sum()
        ),
        2,
    )
    assert kpis["total_savings"] == kpis["total_income"] - kpis["total_expenses"]
    assert kpis["remaining_budget"] == (
        float(filtered_budgets["Budget_Amount"].sum()) - kpis["total_expenses"]
    )


def test_p11_budget_status_detects_overspending():
    transactions = pd.DataFrame([
        {
            "Transaction_ID": "TXN1",
            "Date": pd.Timestamp("2025-01-10"),
            "Transaction_Type": "Expense",
            "Category": "Food",
            "Amount": 6000.0,
            "Payment_Method": "UPI",
            "Account_Type": "Savings Account",
            "Description": "Groceries",
            "Month": "2025-01",
            "Month_Label": "Jan 2025",
        },
    ])
    budgets = pd.DataFrame([
        {
            "Budget_ID": "BDG1",
            "Month": "2025-01",
            "Month_Label": "Jan 2025",
            "Category": "Food",
            "Budget_Amount": 5000.0,
        },
    ])

    status = build_budget_status(transactions, budgets)
    assert status.iloc[0]["Overspending Amount"] == 1000.0
    assert status.iloc[0]["Remaining Budget"] == -1000.0
    assert status.iloc[0]["Budget Status"] == "Overspent"


def test_p11_empty_and_missing_inputs_handled_safely(tmp_path):
    missing_txn = load_transactions_from_csv(tmp_path / "does_not_exist.csv")
    missing_bdg = load_budgets_from_csv(tmp_path / "missing_budgets.csv")
    assert missing_txn.empty
    assert missing_bdg.empty

    kpis = calculate_kpis(missing_txn, missing_bdg)
    assert kpis == {
        "total_income": 0.0,
        "total_expenses": 0.0,
        "total_savings": 0.0,
        "savings_rate": 0.0,
        "remaining_budget": 0.0,
    }
    assert build_budget_status(missing_txn, missing_bdg).empty


def test_p11_apptest_renders_kpis_filters_and_search():
    from streamlit.testing.v1 import AppTest

    at = AppTest.from_file(str(PROJECT_ROOT / "dashboard" / "app.py")).run(timeout=30)
    assert len(at.exception) == 0

    metrics = {m.label: m.value for m in at.metric}
    assert metrics == {
        "Total Income": "₹1,005,553.86",
        "Total Expenses": "₹1,112,994.51",
        "Total Savings": "₹-107,440.65",
        "Savings Rate": "-10.68%",
        "Remaining Budget": "₹-542,994.51",
    }

    # Filter to Expense only and verify Income drops to ₹0.00 cleanly without chart errors
    type_ms = [ms for ms in at.sidebar.multiselect if ms.label == "Transaction Type"][0]
    type_ms.select("Expense").run(timeout=30)
    assert len(at.exception) == 0
    filtered_metrics = {m.label: m.value for m in at.metric}
    assert filtered_metrics["Total Income"] == "₹0.00"
    assert filtered_metrics["Total Expenses"] == "₹1,112,994.51"

    # Search for a non-matching term in Transaction History tab -> no crash + warning shown
    at.text_input[0].input("NON_EXISTENT_QUERY_XYZ").run(timeout=30)
    assert len(at.exception) == 0
    assert any("No matching transaction records found" in w.value for w in at.warning)
