"""Data inspection, quality assessment, and cleaning pipeline for Phase 6.

Loads the raw synthetic Excel datasets (without modifying them), performs
comprehensive data quality checks, applies documented cleaning and
standardization steps using Pandas and NumPy, flags any uncorrectable records
for review instead of silently deleting them, and saves cleaned CSV outputs
along with an Excel cleaning log.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import re
from typing import Any

import numpy as np
import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = PROJECT_ROOT / "data" / "raw"
PROCESSED_DIR = PROJECT_ROOT / "data" / "processed"
DOCS_DIR = PROJECT_ROOT / "docs"

RAW_TRANSACTIONS_PATH = RAW_DIR / "transactions.xlsx"
RAW_BUDGETS_PATH = RAW_DIR / "monthly_budgets.xlsx"
CLEAN_TRANSACTIONS_PATH = PROCESSED_DIR / "cleaned_transactions.csv"
CLEAN_BUDGETS_PATH = PROCESSED_DIR / "cleaned_monthly_budgets.csv"
CLEANING_LOG_PATH = DOCS_DIR / "cleaning_log.xlsx"

# Canonical domain mappings derived from the P5 Data Dictionary
CANONICAL_TRANSACTION_TYPES = {
    "income": "Income",
    "expense": "Expense",
}

CANONICAL_CATEGORIES = {
    "food": "Food",
    "transportation": "Transportation",
    "shopping": "Shopping",
    "education": "Education",
    "healthcare": "Healthcare",
    "bills": "Bills",
    "entertainment": "Entertainment",
    "salary": "Salary",
    "freelancing": "Freelancing",
    "other": "Other",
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

INCOME_CATEGORIES = {"Salary", "Freelancing", "Other"}

CANONICAL_PAYMENT_METHODS = {
    "cash": "Cash",
    "upi": "UPI",
    "debit card": "Debit Card",
    "credit card": "Credit Card",
    "net banking": "Net Banking",
}

CANONICAL_ACCOUNT_TYPES = {
    "savings account": "Savings Account",
    "cash wallet": "Cash Wallet",
    "credit card": "Credit Card",
}

PAYMENT_TO_ACCOUNT = {
    "Cash": "Cash Wallet",
    "Credit Card": "Credit Card",
    "UPI": "Savings Account",
    "Debit Card": "Savings Account",
    "Net Banking": "Savings Account",
}

EXPECTED_TXN_COLUMNS = [
    "Transaction_ID",
    "Date",
    "Transaction_Type",
    "Category",
    "Amount",
    "Payment_Method",
    "Account_Type",
    "Description",
]

EXPECTED_BUDGET_COLUMNS = [
    "Budget_ID",
    "Month",
    "Category",
    "Budget_Amount",
]


@dataclass
class CleaningLogEntry:
    """Represents a single documented action or check in the cleaning pipeline."""

    Dataset: str
    Step: str
    Action_Taken: str
    Records_Affected: int
    Justification: str
    Timestamp: str


def _normalize_whitespace(series: pd.Series) -> pd.Series:
    """Trim leading/trailing spaces and collapse multiple internal spaces on non-null strings."""
    return series.map(
        lambda v: re.sub(r"\s+", " ", v.strip()) if isinstance(v, str) else v
    )


def inspect_dataframe(df: pd.DataFrame, name: str) -> dict[str, Any]:
    """Task 1: Capture shape, columns, dtypes, head(5), and statistical summary."""
    numeric_cols = df.select_dtypes(include=[np.number]).columns.tolist()
    summary = df.describe(include="all").to_dict() if not df.empty else {}
    return {
        "name": name,
        "shape": df.shape,
        "columns": list(df.columns),
        "dtypes": {col: str(dtype) for col, dtype in df.dtypes.items()},
        "head_5": df.head(5).copy(),
        "numeric_columns": numeric_cols,
        "summary": summary,
    }


def assess_transactions_quality(df: pd.DataFrame) -> dict[str, Any]:
    """Task 2: Run data quality checks on raw transactions without modifying raw data."""
    missing_by_col = {col: int(df[col].isna().sum()) for col in df.columns}
    exact_duplicates = int(df.duplicated().sum())
    duplicate_txn_ids = int(df["Transaction_ID"].duplicated().sum()) if "Transaction_ID" in df.columns else 0

    parsed_dates = pd.to_datetime(df["Date"], errors="coerce")
    invalid_dates = int(parsed_dates.isna().sum())

    numeric_amounts = pd.to_numeric(df["Amount"], errors="coerce")
    invalid_amounts = int((numeric_amounts.isna() | ~np.isfinite(numeric_amounts.fillna(0))).sum())
    negative_amounts = int((numeric_amounts < 0).sum())
    zero_amounts = int((numeric_amounts == 0).sum())

    # Check exact string membership before standardization to detect casing/whitespace issues
    raw_types = df["Transaction_Type"].astype("string")
    invalid_types = int((~raw_types.isin(set(CANONICAL_TRANSACTION_TYPES.values()))).sum())

    raw_cats = df["Category"].astype("string")
    inconsistent_categories = int((~raw_cats.isin(set(CANONICAL_CATEGORIES.values()))).sum())

    raw_payments = df["Payment_Method"].astype("string")
    unexpected_payments = int((~raw_payments.isin(set(CANONICAL_PAYMENT_METHODS.values()))).sum())

    raw_accounts = df["Account_Type"].astype("string")
    unexpected_accounts = int((~raw_accounts.isin(set(CANONICAL_ACCOUNT_TYPES.values()))).sum())

    # Check data types against expected schema
    incorrect_dtypes = []
    if not pd.api.types.is_datetime64_any_dtype(df["Date"]):
        incorrect_dtypes.append(f"Date ({df['Date'].dtype})")
    if not pd.api.types.is_numeric_dtype(df["Amount"]):
        incorrect_dtypes.append(f"Amount ({df['Amount'].dtype})")

    return {
        "original_count": int(len(df)),
        "missing_by_col": missing_by_col,
        "total_missing": int(sum(missing_by_col.values())),
        "exact_duplicates": exact_duplicates,
        "duplicate_transaction_ids": duplicate_txn_ids,
        "invalid_dates": invalid_dates,
        "invalid_amounts": invalid_amounts,
        "negative_amounts": negative_amounts,
        "zero_amounts": zero_amounts,
        "invalid_transaction_types": invalid_types,
        "inconsistent_categories": inconsistent_categories,
        "unexpected_payment_methods": unexpected_payments,
        "unexpected_account_types": unexpected_accounts,
        "incorrect_dtypes": incorrect_dtypes,
    }


def assess_budgets_quality(df: pd.DataFrame) -> dict[str, Any]:
    """Task 2: Run data quality checks on raw monthly budgets without modifying raw data."""
    missing_by_col = {col: int(df[col].isna().sum()) for col in df.columns}
    exact_duplicates = int(df.duplicated().sum())
    duplicate_budget_ids = int(df["Budget_ID"].duplicated().sum()) if "Budget_ID" in df.columns else 0
    duplicate_month_cat = int(df.duplicated(subset=["Month", "Category"]).sum())

    month_pattern_invalid = int((~df["Month"].astype("string").str.match(r"^\d{4}-(0[1-9]|1[0-2])$", na=False)).sum())
    numeric_budget = pd.to_numeric(df["Budget_Amount"], errors="coerce")
    invalid_budget_amounts = int((numeric_budget.isna() | ~np.isfinite(numeric_budget.fillna(0))).sum())
    non_positive_budgets = int((numeric_budget <= 0).sum())
    inconsistent_categories = int((~df["Category"].astype("string").isin(EXPENSE_CATEGORIES)).sum())

    incorrect_dtypes = []
    if not pd.api.types.is_numeric_dtype(df["Budget_Amount"]):
        incorrect_dtypes.append(f"Budget_Amount ({df['Budget_Amount'].dtype})")

    return {
        "original_count": int(len(df)),
        "missing_by_col": missing_by_col,
        "total_missing": int(sum(missing_by_col.values())),
        "exact_duplicates": exact_duplicates,
        "duplicate_budget_ids": duplicate_budget_ids,
        "duplicate_month_category": duplicate_month_cat,
        "invalid_month_format": month_pattern_invalid,
        "invalid_amounts": invalid_budget_amounts,
        "non_positive_amounts": non_positive_budgets,
        "inconsistent_categories": inconsistent_categories,
        "incorrect_dtypes": incorrect_dtypes,
    }


def clean_transactions(
    raw_df: pd.DataFrame,
    log_entries: list[CleaningLogEntry],
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Task 3: Clean and validate transactions while preserving valid records and flagging unfixable ones."""
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    df = raw_df.copy()

    # Ensure expected column order is preserved
    df = df[EXPECTED_TXN_COLUMNS].copy()

    # 1. Remove exact row duplicates only when identical across all columns
    exact_dup_count = int(df.duplicated().sum())
    if exact_dup_count > 0:
        df = df.drop_duplicates().reset_index(drop=True)
    log_entries.append(
        CleaningLogEntry(
            Dataset="transactions.xlsx",
            Step="Remove exact duplicate rows",
            Action_Taken="Dropped identical duplicate rows" if exact_dup_count > 0 else "No exact duplicate rows found",
            Records_Affected=exact_dup_count,
            Justification="Exact duplicate rows represent repeated copies of the same record; unique records are preserved.",
            Timestamp=ts,
        )
    )

    # 2. Trim whitespace on all string columns
    text_cols = ["Transaction_ID", "Transaction_Type", "Category", "Payment_Method", "Account_Type", "Description"]
    whitespace_changes = 0
    for col in text_cols:
        before = df[col].copy()
        df[col] = _normalize_whitespace(df[col])
        changed = int(((before.notna()) & (before.astype(str) != df[col].astype(str))).sum())
        whitespace_changes += changed
    log_entries.append(
        CleaningLogEntry(
            Dataset="transactions.xlsx",
            Step="Whitespace normalization",
            Action_Taken="Trimmed leading/trailing and extra internal spaces on text fields",
            Records_Affected=whitespace_changes,
            Justification="Prevents grouping mismatches caused by stray spaces in categories or payment methods.",
            Timestamp=ts,
        )
    )

    # 3. Standardize Transaction_Type, Category, Payment_Method, and Account_Type
    std_changes = 0
    for col, mapping in [
        ("Transaction_Type", CANONICAL_TRANSACTION_TYPES),
        ("Category", CANONICAL_CATEGORIES),
        ("Payment_Method", CANONICAL_PAYMENT_METHODS),
        ("Account_Type", CANONICAL_ACCOUNT_TYPES),
    ]:
        before = df[col].copy()
        df[col] = df[col].map(lambda v: mapping.get(v.lower(), v) if isinstance(v, str) else v)
        std_changes += int(((before.notna()) & (before.astype(str) != df[col].astype(str))).sum())

    log_entries.append(
        CleaningLogEntry(
            Dataset="transactions.xlsx",
            Step="Standardize categorical labels",
            Action_Taken="Normalized casing and canonical labels for type, category, payment method, and account type",
            Records_Affected=std_changes,
            Justification="Ensures consistent grouping in Python, SQL, and Power BI per Data Dictionary.",
            Timestamp=ts,
        )
    )

    # 4. Handle safe missing values (Description & deterministic Account_Type)
    missing_desc = int(df["Description"].isna().sum() | (df["Description"].astype(str).str.strip() == "").sum())
    if missing_desc > 0:
        df["Description"] = df["Description"].fillna("No Description Provided")
        df.loc[df["Description"].astype(str).str.strip() == "", "Description"] = "No Description Provided"
    log_entries.append(
        CleaningLogEntry(
            Dataset="transactions.xlsx",
            Step="Handle missing Description",
            Action_Taken="Imputed with 'No Description Provided'" if missing_desc > 0 else "No missing descriptions found",
            Records_Affected=missing_desc,
            Justification="Description is descriptive metadata; imputing preserves numeric transaction records without inventing amounts.",
            Timestamp=ts,
        )
    )

    inferred_acct = 0
    acct_missing_mask = df["Account_Type"].isna() & df["Payment_Method"].isin(PAYMENT_TO_ACCOUNT)
    if acct_missing_mask.any():
        inferred_acct = int(acct_missing_mask.sum())
        df.loc[acct_missing_mask, "Account_Type"] = df.loc[acct_missing_mask, "Payment_Method"].map(PAYMENT_TO_ACCOUNT)
    log_entries.append(
        CleaningLogEntry(
            Dataset="transactions.xlsx",
            Step="Handle missing Account_Type",
            Action_Taken="Inferred from Payment_Method mapping" if inferred_acct > 0 else "No missing Account_Type values found",
            Records_Affected=inferred_acct,
            Justification="Payment_Method deterministically maps to Account_Type per project rules.",
            Timestamp=ts,
        )
    )

    # 5. Convert Date to datetime and Amount to numeric float64
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df["Amount"] = pd.to_numeric(df["Amount"], errors="coerce").replace([np.inf, -np.inf], np.nan).astype(float).round(2)
    log_entries.append(
        CleaningLogEntry(
            Dataset="transactions.xlsx",
            Step="Type conversion (Date & Amount)",
            Action_Taken="Converted Date to datetime64 and Amount to float64 rounded to 2 decimals",
            Records_Affected=int(len(df)),
            Justification="Enforces numeric INR (₹) arithmetic and calendar date operations.",
            Timestamp=ts,
        )
    )

    # 6. Validate and flag any uncorrectable records for review instead of silently deleting them
    reasons = pd.Series("", index=df.index, dtype="object")

    def add_reason(mask: pd.Series, message: str) -> None:
        nonlocal reasons
        reasons = np.where(mask, np.where(reasons == "", message, reasons + "; " + message), reasons)

    add_reason(df["Transaction_ID"].isna() | (df["Transaction_ID"].astype(str).str.strip() == ""), "Missing Transaction_ID")
    add_reason(df["Transaction_ID"].duplicated(keep=False), "Duplicate Transaction_ID")
    add_reason(df["Date"].isna(), "Invalid or missing Date")
    add_reason(df["Amount"].isna() | (df["Amount"] <= 0), "Invalid, missing, or non-positive Amount")
    add_reason(~df["Transaction_Type"].isin(CANONICAL_TRANSACTION_TYPES.values()), "Invalid Transaction_Type")
    add_reason(~df["Category"].isin(CANONICAL_CATEGORIES.values()), "Unknown Category")
    add_reason(
        (df["Transaction_Type"] == "Expense") & (~df["Category"].isin(EXPENSE_CATEGORIES)),
        "Income category assigned to Expense",
    )
    add_reason(
        (df["Transaction_Type"] == "Income") & (~df["Category"].isin(INCOME_CATEGORIES)),
        "Expense category assigned to Income",
    )
    add_reason(~df["Payment_Method"].isin(CANONICAL_PAYMENT_METHODS.values()), "Invalid Payment_Method")
    add_reason(~df["Account_Type"].isin(CANONICAL_ACCOUNT_TYPES.values()), "Invalid Account_Type")

    flagged_mask = pd.Series(reasons, index=df.index) != ""
    flagged_df = df.loc[flagged_mask].copy()
    if not flagged_df.empty:
        flagged_df["Flag_Reason"] = pd.Series(reasons, index=df.index).loc[flagged_mask]

    log_entries.append(
        CleaningLogEntry(
            Dataset="transactions.xlsx",
            Step="Flag uncorrectable records for review",
            Action_Taken=(
                "Flagged records for manual review (not silently deleted)"
                if len(flagged_df) > 0
                else "All records passed validation; 0 records flagged"
            ),
            Records_Affected=int(len(flagged_df)),
            Justification="Critical errors (invalid dates, non-positive amounts, duplicate IDs, unknown types) cannot be safely guessed.",
            Timestamp=ts,
        )
    )

    # Sort chronologically for clean downstream usage
    df = df.sort_values(by=["Date", "Transaction_ID"]).reset_index(drop=True)
    return df, flagged_df


def clean_budgets(
    raw_df: pd.DataFrame,
    log_entries: list[CleaningLogEntry],
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Task 3: Clean and validate monthly budgets while flagging any invalid records."""
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    df = raw_df[EXPECTED_BUDGET_COLUMNS].copy()

    # 1. Remove exact duplicate rows if any
    exact_dup_count = int(df.duplicated().sum())
    if exact_dup_count > 0:
        df = df.drop_duplicates().reset_index(drop=True)
    log_entries.append(
        CleaningLogEntry(
            Dataset="monthly_budgets.xlsx",
            Step="Remove exact duplicate rows",
            Action_Taken="Dropped identical duplicate rows" if exact_dup_count > 0 else "No exact duplicate rows found",
            Records_Affected=exact_dup_count,
            Justification="Removes exact duplicate budget lines without losing unique category targets.",
            Timestamp=ts,
        )
    )

    # 2. Normalize whitespace and Category casing
    ws_changes = 0
    for col in ["Budget_ID", "Month", "Category"]:
        before = df[col].copy()
        df[col] = _normalize_whitespace(df[col])
        ws_changes += int(((before.notna()) & (before.astype(str) != df[col].astype(str))).sum())

    cat_before = df["Category"].copy()
    df["Category"] = df["Category"].map(lambda v: CANONICAL_CATEGORIES.get(v.lower(), v) if isinstance(v, str) else v)
    cat_changes = int(((cat_before.notna()) & (cat_before.astype(str) != df["Category"].astype(str))).sum())

    log_entries.append(
        CleaningLogEntry(
            Dataset="monthly_budgets.xlsx",
            Step="Standardize whitespace and Category labels",
            Action_Taken="Normalized Month, Budget_ID, and Category formatting",
            Records_Affected=ws_changes + cat_changes,
            Justification="Guarantees exact join keys on (Month, Category) across Python, SQL, and Power BI.",
            Timestamp=ts,
        )
    )

    # 3. Convert Budget_Amount to numeric float64
    df["Budget_Amount"] = (
        pd.to_numeric(df["Budget_Amount"], errors="coerce")
        .replace([np.inf, -np.inf], np.nan)
        .astype(float)
        .round(2)
    )
    log_entries.append(
        CleaningLogEntry(
            Dataset="monthly_budgets.xlsx",
            Step="Type conversion (Budget_Amount)",
            Action_Taken="Converted Budget_Amount to float64 rounded to 2 decimals",
            Records_Affected=int(len(df)),
            Justification="Supports consistent INR (₹) arithmetic against float64 transaction amounts.",
            Timestamp=ts,
        )
    )

    # 4. Flag any invalid budget rows for review
    reasons = pd.Series("", index=df.index, dtype="object")

    def add_reason(mask: pd.Series, message: str) -> None:
        nonlocal reasons
        reasons = np.where(mask, np.where(reasons == "", message, reasons + "; " + message), reasons)

    add_reason(df["Budget_ID"].isna() | df["Budget_ID"].duplicated(keep=False), "Missing or duplicate Budget_ID")
    add_reason(~df["Month"].astype("string").str.match(r"^\d{4}-(0[1-9]|1[0-2])$", na=False), "Invalid Month format (expected YYYY-MM)")
    add_reason(~df["Category"].isin(EXPENSE_CATEGORIES), "Invalid or non-expense Category")
    add_reason(df.duplicated(subset=["Month", "Category"], keep=False), "Duplicate (Month, Category) budget key")
    add_reason(df["Budget_Amount"].isna() | (df["Budget_Amount"] <= 0), "Invalid, missing, or non-positive Budget_Amount")

    flagged_mask = pd.Series(reasons, index=df.index) != ""
    flagged_df = df.loc[flagged_mask].copy()
    if not flagged_df.empty:
        flagged_df["Flag_Reason"] = pd.Series(reasons, index=df.index).loc[flagged_mask]

    log_entries.append(
        CleaningLogEntry(
            Dataset="monthly_budgets.xlsx",
            Step="Validate monthly budgets & flag anomalies",
            Action_Taken=(
                "Flagged invalid budget records for review"
                if len(flagged_df) > 0
                else "All budget records passed validation; 0 records flagged"
            ),
            Records_Affected=int(len(flagged_df)),
            Justification="Ensures every monthly budget entry is positive, unique per (Month, Category), and valid.",
            Timestamp=ts,
        )
    )

    df = df.sort_values(by=["Month", "Budget_ID"]).reset_index(drop=True)
    return df, flagged_df


def run_cleaning_pipeline() -> dict[str, Any]:
    """Execute Tasks 1-4: load, inspect, assess quality, clean, and save outputs."""
    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    DOCS_DIR.mkdir(parents=True, exist_ok=True)

    # Task 1: Load raw Excel datasets (never modify raw files)
    raw_txn = pd.read_excel(RAW_TRANSACTIONS_PATH)
    raw_bdg = pd.read_excel(RAW_BUDGETS_PATH)

    txn_inspection = inspect_dataframe(raw_txn, "transactions.xlsx")
    bdg_inspection = inspect_dataframe(raw_bdg, "monthly_budgets.xlsx")

    # Task 2: Assess raw data quality
    txn_quality = assess_transactions_quality(raw_txn)
    bdg_quality = assess_budgets_quality(raw_bdg)

    # Task 3: Clean and document decisions
    log_entries: list[CleaningLogEntry] = []
    clean_txn, flagged_txn = clean_transactions(raw_txn, log_entries)
    clean_bdg, flagged_bdg = clean_budgets(raw_bdg, log_entries)

    # Task 4: Save cleaned CSV outputs (keep ISO YYYY-MM-DD dates in CSV)
    clean_txn.to_csv(CLEAN_TRANSACTIONS_PATH, index=False, date_format="%Y-%m-%d")
    clean_bdg.to_csv(CLEAN_BUDGETS_PATH, index=False)

    # Save structured cleaning log to Excel
    log_df = pd.DataFrame([entry.__dict__ for entry in log_entries])
    summary_df = pd.DataFrame([
        {
            "Dataset": "transactions.xlsx",
            "Original_Records": txn_quality["original_count"],
            "Cleaned_Records": int(len(clean_txn)),
            "Duplicates_Removed": txn_quality["exact_duplicates"],
            "Records_Flagged": int(len(flagged_txn)),
            "Missing_Values_Before": txn_quality["total_missing"],
            "Missing_Values_After": int(clean_txn.isna().sum().sum()),
        },
        {
            "Dataset": "monthly_budgets.xlsx",
            "Original_Records": bdg_quality["original_count"],
            "Cleaned_Records": int(len(clean_bdg)),
            "Duplicates_Removed": bdg_quality["exact_duplicates"],
            "Records_Flagged": int(len(flagged_bdg)),
            "Missing_Values_Before": bdg_quality["total_missing"],
            "Missing_Values_After": int(clean_bdg.isna().sum().sum()),
        },
    ])
    flagged_combined = pd.concat(
        [
            flagged_txn.assign(Source_Dataset="transactions.xlsx") if not flagged_txn.empty else pd.DataFrame(),
            flagged_bdg.assign(Source_Dataset="monthly_budgets.xlsx") if not flagged_bdg.empty else pd.DataFrame(),
        ],
        ignore_index=True,
    )
    if flagged_combined.empty:
        flagged_combined = pd.DataFrame(columns=["Source_Dataset", "Record_ID", "Flag_Reason"])

    with pd.ExcelWriter(CLEANING_LOG_PATH, engine="openpyxl") as writer:
        summary_df.to_excel(writer, index=False, sheet_name="Summary")
        log_df.to_excel(writer, index=False, sheet_name="Cleaning_Steps")
        flagged_combined.to_excel(writer, index=False, sheet_name="Flagged_Records")

    return {
        "txn_inspection": txn_inspection,
        "bdg_inspection": bdg_inspection,
        "txn_quality": txn_quality,
        "bdg_quality": bdg_quality,
        "clean_txn_count": int(len(clean_txn)),
        "clean_bdg_count": int(len(clean_bdg)),
        "flagged_txn_count": int(len(flagged_txn)),
        "flagged_bdg_count": int(len(flagged_bdg)),
        "clean_txn_dtypes": {col: str(dtype) for col, dtype in clean_txn.dtypes.items()},
        "clean_bdg_dtypes": {col: str(dtype) for col, dtype in clean_bdg.dtypes.items()},
        "clean_txn_missing_after": int(clean_txn.isna().sum().sum()),
        "clean_bdg_missing_after": int(clean_bdg.isna().sum().sum()),
        "log_entries": [entry.__dict__ for entry in log_entries],
    }


def main() -> None:
    results = run_cleaning_pipeline()
    print("=== TASK 1: INSPECTION ===")
    print("Transactions shape:", results["txn_inspection"]["shape"])
    print("Transactions columns:", results["txn_inspection"]["columns"])
    print("Transactions raw dtypes:", results["txn_inspection"]["dtypes"])
    print("Transactions head(5):\n", results["txn_inspection"]["head_5"].to_string(index=False))
    print("\nBudgets shape:", results["bdg_inspection"]["shape"])
    print("Budgets columns:", results["bdg_inspection"]["columns"])
    print("Budgets raw dtypes:", results["bdg_inspection"]["dtypes"])
    print("Budgets head(5):\n", results["bdg_inspection"]["head_5"].to_string(index=False))

    print("\n=== TASK 2 & 3: QUALITY & CLEANING SUMMARY ===")
    print("Transactions quality:", results["txn_quality"])
    print("Budgets quality:", results["bdg_quality"])
    print("Cleaned transactions count:", results["clean_txn_count"], "| Flagged:", results["flagged_txn_count"])
    print("Cleaned budgets count:", results["clean_bdg_count"], "| Flagged:", results["flagged_bdg_count"])
    print("Cleaned transactions dtypes:", results["clean_txn_dtypes"])
    print("Cleaned budgets dtypes:", results["clean_bdg_dtypes"])


if __name__ == "__main__":
    main()
