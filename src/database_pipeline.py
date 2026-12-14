"""SQLite database creation, cleaned CSV loading, SQL execution, and Python reconciliation (Phase 8)."""

from __future__ import annotations

import re
import sqlite3
from pathlib import Path
from typing import Any

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATABASE_DIR = PROJECT_ROOT / "database"
PROCESSED_DIR = PROJECT_ROOT / "data" / "processed"

SCHEMA_PATH = DATABASE_DIR / "schema.sql"
QUERIES_PATH = DATABASE_DIR / "queries.sql"
DB_PATH = DATABASE_DIR / "expense_tracker.db"

CLEAN_TRANSACTIONS_PATH = PROCESSED_DIR / "cleaned_transactions.csv"
CLEAN_BUDGETS_PATH = PROCESSED_DIR / "cleaned_monthly_budgets.csv"

ACCOUNT_CATEGORY_MAP = {
    "Savings Account": "Bank",
    "Cash Wallet": "Cash",
    "Credit Card": "Credit",
}


def build_date_dimension(txn_df: pd.DataFrame, budget_df: pd.DataFrame) -> pd.DataFrame:
    """Create a complete daily calendar dimension spanning all transaction and budget months."""
    txn_dates = pd.to_datetime(txn_df["Date"])
    budget_start_dates = pd.to_datetime(budget_df["Month"] + "-01")
    min_date = min(txn_dates.min(), budget_start_dates.min())
    max_date = max(txn_dates.max(), budget_start_dates.max() + pd.offsets.MonthEnd(0))

    all_dates = pd.date_range(start=min_date, end=max_date, freq="D")
    rows = []
    for dt in all_dates:
        rows.append({
            "Date_Key": int(dt.strftime("%Y%m%d")),
            "Full_Date": dt.strftime("%Y-%m-%d"),
            "Year": int(dt.year),
            "Quarter": int((dt.month - 1) // 3 + 1),
            "Month": dt.strftime("%Y-%m"),
            "Month_Number": int(dt.month),
            "Month_Name": dt.strftime("%B"),
            "Day_of_Month": int(dt.day),
            "Day_Name": dt.strftime("%A"),
            "Is_Weekend": int(1 if dt.weekday() >= 5 else 0),
        })
    return pd.DataFrame(rows)


def create_and_populate_database(db_path: Path = DB_PATH) -> dict[str, int]:
    """Create database/expense_tracker.db from schema.sql and load cleaned P6 CSV datasets."""
    if db_path.exists():
        raise FileExistsError(
            f"Database already exists at {db_path}. Refusing to overwrite without explicit permission."
        )

    txn_df = pd.read_csv(CLEAN_TRANSACTIONS_PATH)
    budget_df = pd.read_csv(CLEAN_BUDGETS_PATH)
    schema_sql = SCHEMA_PATH.read_text(encoding="utf-8")

    date_dim_df = build_date_dimension(txn_df, budget_df)

    # Derive Category_Dimension attributes dynamically from cleaned data
    all_categories = sorted(set(txn_df["Category"]).union(set(budget_df["Category"])))
    income_cats = set(txn_df.loc[txn_df["Transaction_Type"] == "Income", "Category"])
    expense_cats = set(txn_df.loc[txn_df["Transaction_Type"] == "Expense", "Category"])
    budgeted_cats = set(budget_df["Category"])

    cat_rows = []
    for cat in all_categories:
        in_inc = cat in income_cats
        in_exp = cat in expense_cats or cat in budgeted_cats
        if in_inc and in_exp:
            group = "Both"
        elif in_inc:
            group = "Income"
        else:
            group = "Expense"
        cat_rows.append({
            "Category": cat,
            "Category_Group": group,
            "Is_Budgeted": 1 if cat in budgeted_cats else 0,
        })

    acct_rows = [
        {
            "Account_Type": acct,
            "Account_Category": ACCOUNT_CATEGORY_MAP[acct],
        }
        for acct in sorted(txn_df["Account_Type"].unique())
    ]

    pm_rows = [
        {
            "Payment_Method": pm,
            "Is_Digital": 0 if pm == "Cash" else 1,
        }
        for pm in sorted(txn_df["Payment_Method"].unique())
    ]

    db_path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(db_path)
    try:
        conn.execute("PRAGMA foreign_keys = ON;")
        conn.executescript(schema_sql)

        # Insert Dimensions
        conn.executemany(
            """
            INSERT INTO Date_Dimension (
                Date_Key, Full_Date, Year, Quarter, Month,
                Month_Number, Month_Name, Day_of_Month, Day_Name, Is_Weekend
            ) VALUES (
                :Date_Key, :Full_Date, :Year, :Quarter, :Month,
                :Month_Number, :Month_Name, :Day_of_Month, :Day_Name, :Is_Weekend
            )
            """,
            date_dim_df.to_dict(orient="records"),
        )
        conn.executemany(
            "INSERT INTO Category_Dimension (Category, Category_Group, Is_Budgeted) VALUES (:Category, :Category_Group, :Is_Budgeted)",
            cat_rows,
        )
        conn.executemany(
            "INSERT INTO Account_Dimension (Account_Type, Account_Category) VALUES (:Account_Type, :Account_Category)",
            acct_rows,
        )
        conn.executemany(
            "INSERT INTO Payment_Method_Dimension (Payment_Method, Is_Digital) VALUES (:Payment_Method, :Is_Digital)",
            pm_rows,
        )

        # Build surrogate lookup maps from inserted dimensions
        cat_map = dict(conn.execute("SELECT Category, Category_ID FROM Category_Dimension").fetchall())
        acct_map = dict(conn.execute("SELECT Account_Type, Account_ID FROM Account_Dimension").fetchall())
        pm_map = dict(conn.execute("SELECT Payment_Method, Payment_Method_ID FROM Payment_Method_Dimension").fetchall())

        # Insert Fact: Transactions
        txn_records = []
        for row in txn_df.itertuples(index=False):
            date_key = int(pd.to_datetime(row.Date).strftime("%Y%m%d"))
            txn_records.append({
                "Transaction_ID": row.Transaction_ID,
                "Date_Key": date_key,
                "Category_ID": cat_map[row.Category],
                "Account_ID": acct_map[row.Account_Type],
                "Payment_Method_ID": pm_map[row.Payment_Method],
                "Transaction_Type": row.Transaction_Type,
                "Amount": float(row.Amount),
                "Description": row.Description,
            })

        conn.executemany(
            """
            INSERT INTO Transactions (
                Transaction_ID, Date_Key, Category_ID, Account_ID,
                Payment_Method_ID, Transaction_Type, Amount, Description
            ) VALUES (
                :Transaction_ID, :Date_Key, :Category_ID, :Account_ID,
                :Payment_Method_ID, :Transaction_Type, :Amount, :Description
            )
            """,
            txn_records,
        )

        # Insert Fact: Monthly_Budgets
        budget_records = []
        for row in budget_df.itertuples(index=False):
            month_date_key = int(pd.to_datetime(f"{row.Month}-01").strftime("%Y%m%d"))
            budget_records.append({
                "Budget_ID": row.Budget_ID,
                "Month": row.Month,
                "Month_Date_Key": month_date_key,
                "Category_ID": cat_map[row.Category],
                "Budget_Amount": float(row.Budget_Amount),
            })

        conn.executemany(
            """
            INSERT INTO Monthly_Budgets (
                Budget_ID, Month, Month_Date_Key, Category_ID, Budget_Amount
            ) VALUES (
                :Budget_ID, :Month, :Month_Date_Key, :Category_ID, :Budget_Amount
            )
            """,
            budget_records,
        )

        conn.commit()
    except Exception:
        conn.close()
        if db_path.exists():
            db_path.unlink()
        raise

    counts = get_table_counts(conn)
    conn.close()
    return counts


def get_table_counts(conn: sqlite3.Connection) -> dict[str, int]:
    """Return row counts for every user table in the SQLite database."""
    tables = [
        r[0]
        for r in conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name"
        ).fetchall()
    ]
    return {t: int(conn.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]) for t in tables}


def verify_database_integrity(db_path: Path = DB_PATH) -> dict[str, Any]:
    """Verify row counts, PK uniqueness, FK integrity, schema types, and NULL checks."""
    conn = sqlite3.connect(db_path)
    try:
        conn.execute("PRAGMA foreign_keys = ON;")
        counts = get_table_counts(conn)
        fk_violations = conn.execute("PRAGMA foreign_key_check;").fetchall()

        pk_checks = {
            "Date_Dimension.Date_Key": conn.execute(
                "SELECT COUNT(*) - COUNT(DISTINCT Date_Key) FROM Date_Dimension"
            ).fetchone()[0],
            "Category_Dimension.Category_ID": conn.execute(
                "SELECT COUNT(*) - COUNT(DISTINCT Category_ID) FROM Category_Dimension"
            ).fetchone()[0],
            "Account_Dimension.Account_ID": conn.execute(
                "SELECT COUNT(*) - COUNT(DISTINCT Account_ID) FROM Account_Dimension"
            ).fetchone()[0],
            "Payment_Method_Dimension.Payment_Method_ID": conn.execute(
                "SELECT COUNT(*) - COUNT(DISTINCT Payment_Method_ID) FROM Payment_Method_Dimension"
            ).fetchone()[0],
            "Transactions.Transaction_ID": conn.execute(
                "SELECT COUNT(*) - COUNT(DISTINCT Transaction_ID) FROM Transactions"
            ).fetchone()[0],
            "Monthly_Budgets.Budget_ID": conn.execute(
                "SELECT COUNT(*) - COUNT(DISTINCT Budget_ID) FROM Monthly_Budgets"
            ).fetchone()[0],
        }

        table_schemas: dict[str, list[dict[str, Any]]] = {}
        null_counts: dict[str, dict[str, int]] = {}
        for table in counts:
            cols_info = conn.execute(f"PRAGMA table_info({table})").fetchall()
            table_schemas[table] = [
                {
                    "column": c[1],
                    "type": c[2],
                    "notnull": bool(c[3]),
                    "pk": bool(c[5]),
                }
                for c in cols_info
            ]
            null_counts[table] = {
                c[1]: int(conn.execute(f"SELECT COUNT(*) FROM {table} WHERE {c[1]} IS NULL").fetchone()[0])
                for c in cols_info
            }
    finally:
        conn.close()

    return {
        "counts": counts,
        "fk_violations": fk_violations,
        "pk_duplicates": pk_checks,
        "table_schemas": table_schemas,
        "null_counts": null_counts,
    }


def parse_named_queries(sql_path: Path = QUERIES_PATH) -> list[tuple[str, str]]:
    """Split queries.sql into (query_title, sql_statement) pairs using '-- <N>. <Title>' headers."""
    text = sql_path.read_text(encoding="utf-8")
    pattern = re.compile(r"^--\s*(\d+\.\s+.+)$", re.MULTILINE)
    matches = list(pattern.finditer(text))
    queries: list[tuple[str, str]] = []
    for idx, match in enumerate(matches):
        title = match.group(1).strip()
        start = match.end()
        end = matches[idx + 1].start() if idx + 1 < len(matches) else len(text)
        stmt = text[start:end].strip()
        if stmt:
            queries.append((title, stmt))
    return queries


def execute_all_queries(db_path: Path = DB_PATH, sql_path: Path = QUERIES_PATH) -> dict[str, pd.DataFrame]:
    """Execute all 14 analytical SQL queries and return results keyed by query title."""
    conn = sqlite3.connect(db_path)
    try:
        results: dict[str, pd.DataFrame] = {}
        for title, stmt in parse_named_queries(sql_path):
            results[title] = pd.read_sql_query(stmt, conn)
        return results
    finally:
        conn.close()


def reconcile_sql_vs_python(query_results: dict[str, pd.DataFrame]) -> list[dict[str, Any]]:
    """Task 4: Cross-check key SQL query metrics against independent Pandas calculations."""
    txn_df = pd.read_csv(CLEAN_TRANSACTIONS_PATH)
    txn_df["Month"] = pd.to_datetime(txn_df["Date"]).dt.strftime("%Y-%m")
    budget_df = pd.read_csv(CLEAN_BUDGETS_PATH)

    py_income = round(float(txn_df.loc[txn_df["Transaction_Type"] == "Income", "Amount"].sum()), 2)
    py_expense = round(float(txn_df.loc[txn_df["Transaction_Type"] == "Expense", "Amount"].sum()), 2)
    py_savings = round(py_income - py_expense, 2)
    py_avg_monthly_exp = round(
        float(txn_df.loc[txn_df["Transaction_Type"] == "Expense"].groupby("Month")["Amount"].sum().mean()),
        2,
    )

    py_cat_exp = (
        txn_df.loc[txn_df["Transaction_Type"] == "Expense"]
        .groupby("Category")["Amount"]
        .sum()
        .sort_values(ascending=False)
    )
    py_top_cat = str(py_cat_exp.index[0])
    py_top_cat_amt = round(float(py_cat_exp.iloc[0]), 2)

    py_total_budget = round(float(budget_df["Budget_Amount"].sum()), 2)
    py_budget_remaining = round(py_total_budget - py_expense, 2)

    # Monthly overspending count
    py_monthly_cat = (
        txn_df.loc[txn_df["Transaction_Type"] == "Expense"]
        .groupby(["Month", "Category"], as_index=False)["Amount"]
        .sum()
    )
    merged_budget = budget_df.merge(py_monthly_cat, on=["Month", "Category"], how="left").fillna({"Amount": 0.0})
    py_overspend_count = int((merged_budget["Amount"] > merged_budget["Budget_Amount"]).sum())

    sql_income = float(query_results["1. Total Income"].iloc[0]["Total_Income_INR"])
    sql_expense = float(query_results["2. Total Expenses"].iloc[0]["Total_Expenses_INR"])
    sql_savings = float(query_results["3. Total Savings"].iloc[0]["Total_Savings_INR"])
    sql_top_cat = str(query_results["7. Highest Spending Category"].iloc[0]["Highest_Spending_Category"])
    sql_top_cat_amt = float(query_results["7. Highest Spending Category"].iloc[0]["Total_Expense_INR"])
    sql_avg_monthly_exp = float(query_results["13. Average Monthly Expenses"].iloc[0]["Average_Monthly_Expense_INR"])
    sql_budget_remaining = float(query_results["14. Total Budget Remaining"].iloc[0]["Total_Budget_Remaining_INR"])
    sql_overspend_count = int(len(query_results["9. Overspending Categories"]))

    checks = [
        ("Total Income (INR)", sql_income, py_income),
        ("Total Expenses (INR)", sql_expense, py_expense),
        ("Total Savings (INR)", sql_savings, py_savings),
        ("Highest Spending Category Amount (INR)", sql_top_cat_amt, py_top_cat_amt),
        ("Average Monthly Expenses (INR)", sql_avg_monthly_exp, py_avg_monthly_exp),
        ("Total Budget Remaining (INR)", sql_budget_remaining, py_budget_remaining),
    ]

    comparisons = []
    for metric, sql_val, py_val in checks:
        diff = round(abs(sql_val - py_val), 4)
        comparisons.append({
            "Metric": metric,
            "SQL_Value": sql_val,
            "Python_Value": py_val,
            "Difference": diff,
            "Status": "MATCH" if diff <= 0.01 else "MISMATCH",
        })

    comparisons.append({
        "Metric": "Highest Spending Category Name",
        "SQL_Value": sql_top_cat,
        "Python_Value": py_top_cat,
        "Difference": 0 if sql_top_cat == py_top_cat else 1,
        "Status": "MATCH" if sql_top_cat == py_top_cat else "MISMATCH",
    })
    comparisons.append({
        "Metric": "Overspending (Month, Category) Instances",
        "SQL_Value": sql_overspend_count,
        "Python_Value": py_overspend_count,
        "Difference": abs(sql_overspend_count - py_overspend_count),
        "Status": "MATCH" if sql_overspend_count == py_overspend_count else "MISMATCH",
    })
    return comparisons


def main() -> None:
    if not DB_PATH.exists():
        counts = create_and_populate_database(DB_PATH)
        print("Created database/expense_tracker.db. Table counts:", counts)
    else:
        print("Using existing database/expense_tracker.db (not overwritten).")

    integrity = verify_database_integrity(DB_PATH)
    print("\n=== DATABASE INTEGRITY ===")
    print("Row counts:", integrity["counts"])
    print("FK violations:", len(integrity["fk_violations"]))
    print("PK duplicates:", integrity["pk_duplicates"])
    print("Total NULLs across all tables:", sum(sum(cols.values()) for cols in integrity["null_counts"].values()))

    query_results = execute_all_queries(DB_PATH, QUERIES_PATH)
    print("\n=== SQL QUERY RESULTS ===")
    for title, df in query_results.items():
        print(f"\n--- {title} ({len(df)} rows) ---")
        if len(df) > 15:
            print(df.head(10).to_string(index=False))
            print(f"... ({len(df) - 10} more rows)")
        else:
            print(df.to_string(index=False))

    reconciliation = reconcile_sql_vs_python(query_results)
    print("\n=== SQL VS PYTHON RECONCILIATION ===")
    print(pd.DataFrame(reconciliation).to_string(index=False))


if __name__ == "__main__":
    main()
