"""Synthetic dataset generator and verifier for Personal Expense Tracker and Budget Dashboard.

Generates reproducible synthetic financial transaction and monthly budget datasets
in INR (₹) and verifies data quality and compatibility with Pandas and SQLite.
"""

from __future__ import annotations

import os
import random
import sqlite3
from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd

RANDOM_SEED = 42
PROJECT_ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = PROJECT_ROOT / "data" / "raw"
TRANSACTIONS_PATH = RAW_DIR / "transactions.xlsx"
BUDGETS_PATH = RAW_DIR / "monthly_budgets.xlsx"

ALLOWED_TRANSACTION_TYPES = ("Income", "Expense")
ALLOWED_CATEGORIES = (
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
)
EXPENSE_CATEGORIES = (
    "Food",
    "Transportation",
    "Shopping",
    "Education",
    "Healthcare",
    "Bills",
    "Entertainment",
    "Other",
)
INCOME_CATEGORIES = ("Salary", "Freelancing", "Other")
ALLOWED_PAYMENT_METHODS = ("Cash", "UPI", "Debit Card", "Credit Card", "Net Banking")
ALLOWED_ACCOUNT_TYPES = ("Savings Account", "Cash Wallet", "Credit Card")

# Reasonable monthly INR (₹) budgets for each expense category
MONTHLY_BUDGET_BASELINES = {
    "Food": 9000.0,
    "Transportation": 4000.0,
    "Shopping": 6000.0,
    "Education": 4000.0,
    "Healthcare": 3000.0,
    "Bills": 16000.0,
    "Entertainment": 3000.0,
    "Other": 2500.0,
}

CATEGORY_DESCRIPTIONS = {
    "Salary": [
        "Monthly Salary Credit",
        "Employer Payroll Deposit",
    ],
    "Freelancing": [
        "Freelance Data Analytics Project",
        "Freelance Consulting Fee",
        "Part-time Technical Writing Payment",
        "Dashboard Prototype Freelance Payout",
    ],
    "Food": [
        "Grocery Store Purchase",
        "Fresh Vegetables and Fruits",
        "Campus Canteen Lunch",
        "Coffee Shop Snack",
        "Restaurant Dinner",
        "Online Food Order",
        "Bakery and Dairy Items",
    ],
    "Transportation": [
        "Metro Card Recharge",
        "City Bus Pass",
        "Auto Rickshaw Ride",
        "Cab Commute",
        "Two-Wheeler Fuel Refill",
        "Train Ticket Booking",
    ],
    "Shopping": [
        "Clothing and Footwear",
        "Personal Care Essentials",
        "Home Household Supplies",
        "Online Electronics Accessory",
        "Seasonal Apparel Purchase",
        "Backpack and Accessories",
    ],
    "Education": [
        "Reference Textbook Purchase",
        "Online Certification Course",
        "Exam Registration Fee",
        "Stationery and Notebooks",
        "Technical Workshop Registration",
    ],
    "Healthcare": [
        "Medical Pharmacy Medicines",
        "General Physician Consultation",
        "Diagnostic Lab Test",
        "Dental Checkup",
        "First Aid and Vitamins",
    ],
    "Bills": [
        "Monthly House Rent",
        "Electricity Bill Payment",
        "Broadband Internet Bill",
        "Mobile Postpaid Recharge",
        "Water and Maintenance Charge",
        "Cooking Gas Cylinder Refill",
    ],
    "Entertainment": [
        "Movie Ticket Booking",
        "Streaming Subscription Renewal",
        "Weekend Outing with Friends",
        "Indoor Games and Bowling",
        "Music App Subscription",
    ],
    "Other": {
        "Income": [
            "Bank Cashback Reward",
            "Family Gift Transfer",
            "Unused Item Resale",
        ],
        "Expense": [
            "ATM Convenience Fee",
            "Courier and Postage Charge",
            "Charity Donation",
            "Miscellaneous Personal Expense",
        ],
    },
}


def _pick_payment_and_account(rng: random.Random, category: str, txn_type: str) -> tuple[str, str]:
    """Select logically consistent Payment_Method and Account_Type."""
    if txn_type == "Income":
        if category == "Salary":
            return "Net Banking", "Savings Account"
        method = rng.choices(["Net Banking", "UPI"], weights=[0.55, 0.45], k=1)[0]
        return method, "Savings Account"

    if category == "Bills":
        method = rng.choices(["UPI", "Net Banking", "Debit Card", "Credit Card"], weights=[0.45, 0.30, 0.15, 0.10], k=1)[0]
    elif category in ("Food", "Transportation"):
        method = rng.choices(["UPI", "Cash", "Debit Card", "Credit Card"], weights=[0.55, 0.30, 0.10, 0.05], k=1)[0]
    elif category in ("Shopping", "Entertainment"):
        method = rng.choices(["UPI", "Credit Card", "Debit Card", "Cash"], weights=[0.40, 0.30, 0.20, 0.10], k=1)[0]
    else:
        method = rng.choices(["UPI", "Debit Card", "Net Banking", "Cash", "Credit Card"], weights=[0.45, 0.20, 0.15, 0.10, 0.10], k=1)[0]

    if method == "Cash":
        account = "Cash Wallet"
    elif method == "Credit Card":
        account = "Credit Card"
    else:
        account = "Savings Account"

    return method, account


def _month_days(year: int, month: int) -> int:
    """Return the number of days in a given year and month."""
    if month == 12:
        return 31
    return (date(year, month + 1, 1) - date(year, month, 1)).days


def generate_transactions(year: int = 2025, target_total: int = 1000, seed: int = RANDOM_SEED) -> pd.DataFrame:
    """Generate ~1,000 reproducible synthetic financial transactions covering 12 months."""
    rng = random.Random(seed)
    np_rng = np.random.default_rng(seed)
    records: list[dict] = []

    # 1. Fixed monthly salary (12 records) + monthly rent & core bills
    for month in range(1, 13):
        days_in_month = _month_days(year, month)

        # Monthly Salary on day 1-3
        sal_day = rng.randint(1, 3)
        sal_amount = round(float(np_rng.uniform(52000, 58000)), 2)
        records.append({
            "Date": date(year, month, sal_day),
            "Transaction_Type": "Income",
            "Category": "Salary",
            "Amount": sal_amount,
            "Payment_Method": "Net Banking",
            "Account_Type": "Savings Account",
            "Description": rng.choice(CATEGORY_DESCRIPTIONS["Salary"]),
        })

        # Freelancing income (2-3 entries per month)
        for _ in range(rng.randint(2, 3)):
            f_day = rng.randint(5, days_in_month)
            f_amount = round(float(np_rng.uniform(4500, 16500)), 2)
            method, account = _pick_payment_and_account(rng, "Freelancing", "Income")
            records.append({
                "Date": date(year, month, f_day),
                "Transaction_Type": "Income",
                "Category": "Freelancing",
                "Amount": f_amount,
                "Payment_Method": method,
                "Account_Type": account,
                "Description": rng.choice(CATEGORY_DESCRIPTIONS["Freelancing"]),
            })

        # Occasional Other income (~50% chance per month)
        if rng.random() < 0.55:
            o_day = rng.randint(4, days_in_month)
            o_amount = round(float(np_rng.uniform(400, 2800)), 2)
            method, account = _pick_payment_and_account(rng, "Other", "Income")
            records.append({
                "Date": date(year, month, o_day),
                "Transaction_Type": "Income",
                "Category": "Other",
                "Amount": o_amount,
                "Payment_Method": method,
                "Account_Type": account,
                "Description": rng.choice(CATEGORY_DESCRIPTIONS["Other"]["Income"]),
            })

        # Fixed Rent bill each month
        records.append({
            "Date": date(year, month, rng.randint(2, 5)),
            "Transaction_Type": "Expense",
            "Category": "Bills",
            "Amount": 11500.00,
            "Payment_Method": "Net Banking",
            "Account_Type": "Savings Account",
            "Description": "Monthly House Rent",
        })

    # 2. Fill remaining records up to target_total with realistic daily expenses across 12 months
    remaining = target_total - len(records)
    expense_weights = [0.34, 0.20, 0.13, 0.06, 0.06, 0.08, 0.08, 0.05]
    amount_ranges = {
        "Food": (80, 1250),
        "Transportation": (45, 750),
        "Shopping": (350, 4200),
        "Education": (250, 3200),
        "Healthcare": (180, 2600),
        "Bills": (400, 2400),
        "Entertainment": (180, 1500),
        "Other": (120, 1400),
    }

    for _ in range(remaining):
        # Slightly higher shopping/entertainment activity in Oct-Dec festive season
        month = rng.choices(
            list(range(1, 13)),
            weights=[1.0, 0.95, 1.0, 1.0, 1.0, 1.0, 1.05, 1.05, 1.0, 1.20, 1.25, 1.15],
            k=1,
        )[0]
        days_in_month = _month_days(year, month)
        txn_date = date(year, month, rng.randint(1, days_in_month))
        category = rng.choices(EXPENSE_CATEGORIES, weights=expense_weights, k=1)[0]

        low, high = amount_ranges[category]
        # Festive spike multiplier for Shopping/Food in Oct-Nov to simulate realistic overspending
        multiplier = 1.35 if (month in (10, 11) and category in ("Shopping", "Food", "Entertainment")) else 1.0
        amt = round(float(np_rng.uniform(low, high * multiplier)), 2)

        method, account = _pick_payment_and_account(rng, category, "Expense")
        desc_pool = (
            CATEGORY_DESCRIPTIONS["Other"]["Expense"]
            if category == "Other"
            else CATEGORY_DESCRIPTIONS[category]
        )
        # Skip "Monthly House Rent" for random bill items to avoid duplicate rent entries
        if category == "Bills":
            desc_pool = [d for d in desc_pool if d != "Monthly House Rent"]

        records.append({
            "Date": txn_date,
            "Transaction_Type": "Expense",
            "Category": category,
            "Amount": amt,
            "Payment_Method": method,
            "Account_Type": account,
            "Description": rng.choice(desc_pool),
        })

    df = pd.DataFrame(records)
    df = df.sort_values(by=["Date", "Transaction_Type", "Category"], ascending=[True, False, True]).reset_index(drop=True)
    df.insert(0, "Transaction_ID", [f"TXN{i:04d}" for i in range(1, len(df) + 1)])
    df["Date"] = pd.to_datetime(df["Date"])
    df["Amount"] = df["Amount"].astype(float)

    column_order = [
        "Transaction_ID",
        "Date",
        "Transaction_Type",
        "Category",
        "Amount",
        "Payment_Method",
        "Account_Type",
        "Description",
    ]
    return df[column_order]


def generate_monthly_budgets(year: int = 2025) -> pd.DataFrame:
    """Generate monthly budgets for each expense category across all 12 months."""
    rows = []
    budget_idx = 1
    for month in range(1, 13):
        month_str = f"{year}-{month:02d}"
        for category in EXPENSE_CATEGORIES:
            rows.append({
                "Budget_ID": f"BDG{budget_idx:03d}",
                "Month": month_str,
                "Category": category,
                "Budget_Amount": float(MONTHLY_BUDGET_BASELINES[category]),
            })
            budget_idx += 1

    return pd.DataFrame(rows, columns=["Budget_ID", "Month", "Category", "Budget_Amount"])


def verify_datasets(txn_df: pd.DataFrame, budget_df: pd.DataFrame) -> dict:
    """Run Task 3 & Task 4 data quality and compatibility checks without modifying records."""
    # Task 3 checks on transactions
    txn_missing = {col: int(txn_df[col].isna().sum()) for col in txn_df.columns}
    txn_exact_dups = int(txn_df.duplicated().sum())
    txn_id_dups = int(txn_df["Transaction_ID"].duplicated().sum())
    parsed_dates = pd.to_datetime(txn_df["Date"], errors="coerce")
    invalid_dates = int(parsed_dates.isna().sum())
    numeric_amounts = pd.to_numeric(txn_df["Amount"], errors="coerce")
    invalid_amounts = int(numeric_amounts.isna().sum() + np.isinf(numeric_amounts.fillna(0)).sum())
    non_positive_amounts = int((numeric_amounts <= 0).sum())
    invalid_types = int((~txn_df["Transaction_Type"].isin(ALLOWED_TRANSACTION_TYPES)).sum())
    stripped_cats = txn_df["Category"].astype(str).str.strip()
    inconsistent_cats = int(
        ((txn_df["Category"] != stripped_cats) | (~txn_df["Category"].isin(ALLOWED_CATEGORIES))).sum()
    )
    invalid_payment_methods = int((~txn_df["Payment_Method"].isin(ALLOWED_PAYMENT_METHODS)).sum())
    invalid_account_types = int((~txn_df["Account_Type"].isin(ALLOWED_ACCOUNT_TYPES)).sum())

    # Task 3 checks on monthly budgets
    bdg_missing = {col: int(budget_df[col].isna().sum()) for col in budget_df.columns}
    bdg_exact_dups = int(budget_df.duplicated().sum())
    bdg_id_dups = int(budget_df["Budget_ID"].duplicated().sum())
    bdg_key_dups = int(budget_df.duplicated(subset=["Month", "Category"]).sum())
    bdg_amounts = pd.to_numeric(budget_df["Budget_Amount"], errors="coerce")
    bdg_non_positive = int((bdg_amounts.isna() | (bdg_amounts <= 0)).sum())
    bdg_invalid_cats = int((~budget_df["Category"].isin(EXPENSE_CATEGORIES)).sum())

    # Task 4 compatibility checks: reload from Excel into Pandas & load into SQLite
    reloaded_txn = pd.read_excel(TRANSACTIONS_PATH)
    reloaded_bdg = pd.read_excel(BUDGETS_PATH)

    conn = sqlite3.connect(":memory:")
    try:
        reloaded_txn.to_sql("transactions", conn, index=False, if_exists="replace")
        reloaded_bdg.to_sql("monthly_budgets", conn, index=False, if_exists="replace")
        sql_txn_count = conn.execute("SELECT COUNT(*) FROM transactions").fetchone()[0]
        sql_bdg_count = conn.execute("SELECT COUNT(*) FROM monthly_budgets").fetchone()[0]
        sql_type_counts = dict(
            conn.execute("SELECT Transaction_Type, COUNT(*) FROM transactions GROUP BY Transaction_Type").fetchall()
        )
    finally:
        conn.close()

    return {
        "transaction_count": int(len(txn_df)),
        "budget_count": int(len(budget_df)),
        "date_min": str(parsed_dates.min().date()),
        "date_max": str(parsed_dates.max().date()),
        "distinct_months": int(parsed_dates.dt.to_period("M").nunique()),
        "txn_dtypes": {col: str(dtype) for col, dtype in reloaded_txn.dtypes.items()},
        "budget_dtypes": {col: str(dtype) for col, dtype in reloaded_bdg.dtypes.items()},
        "txn_missing": txn_missing,
        "txn_exact_dups": txn_exact_dups,
        "txn_id_dups": txn_id_dups,
        "invalid_dates": invalid_dates,
        "invalid_amounts": invalid_amounts,
        "non_positive_amounts": non_positive_amounts,
        "invalid_types": invalid_types,
        "inconsistent_cats": inconsistent_cats,
        "invalid_payment_methods": invalid_payment_methods,
        "invalid_account_types": invalid_account_types,
        "bdg_missing": bdg_missing,
        "bdg_exact_dups": bdg_exact_dups,
        "bdg_id_dups": bdg_id_dups,
        "bdg_key_dups": bdg_key_dups,
        "bdg_non_positive": bdg_non_positive,
        "bdg_invalid_cats": bdg_invalid_cats,
        "pandas_reloaded_txn_rows": int(len(reloaded_txn)),
        "pandas_reloaded_bdg_rows": int(len(reloaded_bdg)),
        "sqlite_txn_rows": int(sql_txn_count),
        "sqlite_bdg_rows": int(sql_bdg_count),
        "sqlite_type_counts": sql_type_counts,
        "categories_present": sorted(txn_df["Category"].unique().tolist()),
    }


def main() -> None:
    os.makedirs(RAW_DIR, exist_ok=True)
    txn_df = generate_transactions(year=2025, target_total=1000, seed=RANDOM_SEED)
    budget_df = generate_monthly_budgets(year=2025)

    with pd.ExcelWriter(TRANSACTIONS_PATH, engine="openpyxl", datetime_format="YYYY-MM-DD") as writer:
        txn_df.to_excel(writer, index=False, sheet_name="Transactions")

    with pd.ExcelWriter(BUDGETS_PATH, engine="openpyxl") as writer:
        budget_df.to_excel(writer, index=False, sheet_name="Monthly_Budgets")

    results = verify_datasets(txn_df, budget_df)
    print("Generated transactions:", results["transaction_count"])
    print("Generated budget records:", results["budget_count"])
    print("Date range:", results["date_min"], "to", results["date_max"], f"({results['distinct_months']} months)")
    print("Transaction dtypes:", results["txn_dtypes"])
    print("Budget dtypes:", results["budget_dtypes"])
    print("Verification summary:", results)


if __name__ == "__main__":
    main()
