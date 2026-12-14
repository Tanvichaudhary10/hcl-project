"""Phase 9: Exploratory Data Analysis, Dynamic KPI Calculation, and Visual Reporting.

Uses cleaned Phase 6 CSV datasets and verifies totals against the Phase 8 SQLite database.
All KPIs, distributions, charts, and Excel summaries are computed dynamically.
"""

from __future__ import annotations

import os
import sqlite3
from pathlib import Path
from typing import Any

# Configure writable Matplotlib cache dir inside project/temp if default is restricted
os.environ.setdefault("MPLCONFIGDIR", str(Path(__file__).resolve().parent.parent / ".matplotlib_cache"))

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import numpy as np
import pandas as pd
import seaborn as sns

PROJECT_ROOT = Path(__file__).resolve().parent.parent
PROCESSED_DIR = PROJECT_ROOT / "data" / "processed"
DB_PATH = PROJECT_ROOT / "database" / "expense_tracker.db"
REPORTS_DIR = PROJECT_ROOT / "reports"
CHARTS_DIR = REPORTS_DIR / "charts"

CLEAN_TRANSACTIONS_PATH = PROCESSED_DIR / "cleaned_transactions.csv"
CLEAN_BUDGETS_PATH = PROCESSED_DIR / "cleaned_monthly_budgets.csv"
KPI_SUMMARY_PATH = REPORTS_DIR / "kpi_summary.xlsx"


def safe_divide(numerator: float, denominator: float, scale: float = 1.0) -> float:
    """Safely divide numbers while guarding against zero or missing denominators."""
    if denominator is None or denominator == 0 or np.isnan(denominator):
        return 0.0
    return float((numerator / denominator) * scale)


def load_data() -> tuple[pd.DataFrame, pd.DataFrame]:
    """Load cleaned Phase 6 datasets and derive calendar Month helper columns."""
    txn_df = pd.read_csv(CLEAN_TRANSACTIONS_PATH)
    txn_df["Date"] = pd.to_datetime(txn_df["Date"])
    txn_df["Month"] = txn_df["Date"].dt.strftime("%Y-%m")
    txn_df["Month_Label"] = txn_df["Date"].dt.strftime("%b %Y")

    budget_df = pd.read_csv(CLEAN_BUDGETS_PATH)
    return txn_df, budget_df


def compute_distribution_stats(series: pd.Series, label: str) -> dict[str, Any]:
    """Compute descriptive statistics for an amount distribution using NumPy and Pandas."""
    arr = series.to_numpy(dtype=float)
    q25, q50, q75 = np.percentile(arr, [25, 50, 75]) if len(arr) > 0 else (0.0, 0.0, 0.0)
    return {
        "Group": label,
        "Count": int(len(arr)),
        "Total_INR": round(float(np.sum(arr)), 2),
        "Mean_INR": round(float(np.mean(arr)), 2) if len(arr) > 0 else 0.0,
        "Std_Dev_INR": round(float(np.std(arr, ddof=1)), 2) if len(arr) > 1 else 0.0,
        "Min_INR": round(float(np.min(arr)), 2) if len(arr) > 0 else 0.0,
        "Q25_INR": round(float(q25), 2),
        "Median_INR": round(float(q50), 2),
        "Q75_INR": round(float(q75), 2),
        "IQR_INR": round(float(q75 - q25), 2),
        "Max_INR": round(float(np.max(arr)), 2) if len(arr) > 0 else 0.0,
        "Skewness": round(float(series.skew()), 3) if len(arr) > 2 else 0.0,
    }


def compute_eda_and_kpis(txn_df: pd.DataFrame, budget_df: pd.DataFrame) -> dict[str, Any]:
    """Calculate all 12 required KPIs and analytical tables dynamically."""
    income_df = txn_df[txn_df["Transaction_Type"] == "Income"].copy()
    expense_df = txn_df[txn_df["Transaction_Type"] == "Expense"].copy()

    # Core financial totals
    total_income = round(float(income_df["Amount"].sum()), 2)
    total_expenses = round(float(expense_df["Amount"].sum()), 2)
    total_savings = round(total_income - total_expenses, 2)
    savings_rate = round(safe_divide(total_savings, total_income, 100.0), 2)

    # Monthly trends
    all_months = sorted(set(txn_df["Month"]).union(set(budget_df["Month"])))
    monthly_inc = income_df.groupby("Month")["Amount"].sum().reindex(all_months, fill_value=0.0)
    monthly_exp = expense_df.groupby("Month")["Amount"].sum().reindex(all_months, fill_value=0.0)
    monthly_bdg = budget_df.groupby("Month")["Budget_Amount"].sum().reindex(all_months, fill_value=0.0)

    monthly_df = pd.DataFrame({
        "Month": all_months,
        "Monthly_Income_INR": monthly_inc.values.round(2),
        "Monthly_Expenses_INR": monthly_exp.values.round(2),
        "Monthly_Budget_INR": monthly_bdg.values.round(2),
    })
    monthly_df["Monthly_Savings_INR"] = (
        monthly_df["Monthly_Income_INR"] - monthly_df["Monthly_Expenses_INR"]
    ).round(2)
    monthly_df["Savings_Rate_Pct"] = [
        round(safe_divide(s, inc, 100.0), 2)
        for s, inc in zip(monthly_df["Monthly_Savings_INR"], monthly_df["Monthly_Income_INR"])
    ]
    monthly_df["Budget_Utilization_Pct"] = [
        round(safe_divide(exp, bdg, 100.0), 2)
        for exp, bdg in zip(monthly_df["Monthly_Expenses_INR"], monthly_df["Monthly_Budget_INR"])
    ]
    monthly_df["Cash_Flow_Status"] = np.where(
        monthly_df["Monthly_Savings_INR"] >= 0, "Surplus", "Deficit"
    )

    active_expense_months = int((monthly_df["Monthly_Expenses_INR"] > 0).sum())
    avg_monthly_expenses = round(safe_divide(total_expenses, active_expense_months), 2)

    # Category-wise expenses
    cat_exp_df = (
        expense_df.groupby("Category", as_index=False)
        .agg(
            Transaction_Count=("Transaction_ID", "count"),
            Total_Expense_INR=("Amount", "sum"),
            Mean_Expense_INR=("Amount", "mean"),
            Median_Expense_INR=("Amount", "median"),
        )
        .sort_values(by="Total_Expense_INR", ascending=False)
        .reset_index(drop=True)
    )
    cat_exp_df["Total_Expense_INR"] = cat_exp_df["Total_Expense_INR"].round(2)
    cat_exp_df["Mean_Expense_INR"] = cat_exp_df["Mean_Expense_INR"].round(2)
    cat_exp_df["Median_Expense_INR"] = cat_exp_df["Median_Expense_INR"].round(2)
    cat_exp_df["Expense_Share_Pct"] = [
        round(safe_divide(val, total_expenses, 100.0), 2) for val in cat_exp_df["Total_Expense_INR"]
    ]

    highest_spending_category = str(cat_exp_df.iloc[0]["Category"]) if not cat_exp_df.empty else "N/A"
    highest_spending_amount = float(cat_exp_df.iloc[0]["Total_Expense_INR"]) if not cat_exp_df.empty else 0.0

    # Budget vs Actual at (Month, Category) grain
    monthly_cat_actual = (
        expense_df.groupby(["Month", "Category"], as_index=False)["Amount"]
        .sum()
        .rename(columns={"Amount": "Actual_Spending_INR"})
    )
    budget_monthly_df = budget_df.merge(monthly_cat_actual, on=["Month", "Category"], how="left")
    budget_monthly_df["Actual_Spending_INR"] = budget_monthly_df["Actual_Spending_INR"].fillna(0.0).round(2)
    budget_monthly_df["Budget_Amount"] = budget_monthly_df["Budget_Amount"].round(2)
    budget_monthly_df["Budget_Remaining_INR"] = (
        budget_monthly_df["Budget_Amount"] - budget_monthly_df["Actual_Spending_INR"]
    ).round(2)
    budget_monthly_df["Overspending_Amount_INR"] = np.maximum(
        0.0, budget_monthly_df["Actual_Spending_INR"] - budget_monthly_df["Budget_Amount"]
    ).round(2)
    budget_monthly_df["Utilization_Pct"] = [
        round(safe_divide(act, bdg, 100.0), 2)
        for act, bdg in zip(budget_monthly_df["Actual_Spending_INR"], budget_monthly_df["Budget_Amount"])
    ]
    budget_monthly_df["Is_Overspent"] = budget_monthly_df["Actual_Spending_INR"] > budget_monthly_df["Budget_Amount"]

    # Budget vs Actual aggregated by Category across the 12-month period
    budget_cat_df = (
        budget_monthly_df.groupby("Category", as_index=False)
        .agg(
            Total_Budget_INR=("Budget_Amount", "sum"),
            Avg_Monthly_Budget_INR=("Budget_Amount", "mean"),
            Actual_Spending_INR=("Actual_Spending_INR", "sum"),
            Months_Overspent=("Is_Overspent", "sum"),
            Monthly_Overrun_Sum_INR=("Overspending_Amount_INR", "sum"),
        )
        .sort_values(by="Actual_Spending_INR", ascending=False)
        .reset_index(drop=True)
    )
    budget_cat_df["Total_Budget_INR"] = budget_cat_df["Total_Budget_INR"].round(2)
    budget_cat_df["Avg_Monthly_Budget_INR"] = budget_cat_df["Avg_Monthly_Budget_INR"].round(2)
    budget_cat_df["Actual_Spending_INR"] = budget_cat_df["Actual_Spending_INR"].round(2)
    budget_cat_df["Budget_Remaining_INR"] = (
        budget_cat_df["Total_Budget_INR"] - budget_cat_df["Actual_Spending_INR"]
    ).round(2)
    budget_cat_df["Annual_Overspending_Amount_INR"] = np.maximum(
        0.0, budget_cat_df["Actual_Spending_INR"] - budget_cat_df["Total_Budget_INR"]
    ).round(2)
    budget_cat_df["Utilization_Pct"] = [
        round(safe_divide(act, bdg, 100.0), 2)
        for act, bdg in zip(budget_cat_df["Actual_Spending_INR"], budget_cat_df["Total_Budget_INR"])
    ]
    budget_cat_df["Is_Category_Overspent"] = (
        budget_cat_df["Actual_Spending_INR"] > budget_cat_df["Total_Budget_INR"]
    )

    # Budget KPIs (Task 2 #7-#12)
    budgeted_categories = set(budget_df["Category"].unique())
    actual_budgeted_spending = round(
        float(expense_df.loc[expense_df["Category"].isin(budgeted_categories), "Amount"].sum()), 2
    )
    total_budget_12m = round(float(budget_df["Budget_Amount"].sum()), 2)
    avg_total_monthly_budget = round(safe_divide(total_budget_12m, len(all_months)), 2)
    budget_remaining = round(total_budget_12m - actual_budgeted_spending, 2)
    budget_utilization_pct = round(safe_divide(actual_budgeted_spending, total_budget_12m, 100.0), 2)

    num_overspending_categories = int(budget_cat_df["Is_Category_Overspent"].sum())
    num_monthly_overspending_instances = int(budget_monthly_df["Is_Overspent"].sum())
    total_overspending_amount_monthly_grain = round(
        float(budget_monthly_df["Overspending_Amount_INR"].sum()), 2
    )
    total_overspending_amount_category_grain = round(
        float(budget_cat_df["Annual_Overspending_Amount_INR"].sum()), 2
    )

    # Payment method & Account summaries
    payment_df = (
        txn_df.groupby("Payment_Method", as_index=False)
        .agg(
            Transaction_Count=("Transaction_ID", "count"),
            Total_Volume_INR=("Amount", "sum"),
            Expense_Amount_INR=("Amount", lambda s: float(s[txn_df.loc[s.index, "Transaction_Type"] == "Expense"].sum())),
            Income_Amount_INR=("Amount", lambda s: float(s[txn_df.loc[s.index, "Transaction_Type"] == "Income"].sum())),
        )
        .sort_values(by="Transaction_Count", ascending=False)
        .reset_index(drop=True)
    )
    payment_df["Count_Share_Pct"] = [
        round(safe_divide(c, len(txn_df), 100.0), 2) for c in payment_df["Transaction_Count"]
    ]
    for col in ("Total_Volume_INR", "Expense_Amount_INR", "Income_Amount_INR"):
        payment_df[col] = payment_df[col].round(2)

    account_df = (
        txn_df.groupby("Account_Type", as_index=False)
        .agg(
            Transaction_Count=("Transaction_ID", "count"),
            Total_Volume_INR=("Amount", "sum"),
            Expense_Amount_INR=("Amount", lambda s: float(s[txn_df.loc[s.index, "Transaction_Type"] == "Expense"].sum())),
            Income_Amount_INR=("Amount", lambda s: float(s[txn_df.loc[s.index, "Transaction_Type"] == "Income"].sum())),
        )
        .sort_values(by="Expense_Amount_INR", ascending=False)
        .reset_index(drop=True)
    )
    account_df["Expense_Share_Pct"] = [
        round(safe_divide(v, total_expenses, 100.0), 2) for v in account_df["Expense_Amount_INR"]
    ]
    for col in ("Total_Volume_INR", "Expense_Amount_INR", "Income_Amount_INR"):
        account_df[col] = account_df[col].round(2)

    # Distributions
    dist_df = pd.DataFrame([
        compute_distribution_stats(income_df["Amount"], "Income"),
        compute_distribution_stats(expense_df["Amount"], "Expense"),
    ])

    income_cat_df = (
        income_df.groupby("Category", as_index=False)
        .agg(Transaction_Count=("Transaction_ID", "count"), Total_Income_INR=("Amount", "sum"))
        .sort_values(by="Total_Income_INR", ascending=False)
        .reset_index(drop=True)
    )
    income_cat_df["Total_Income_INR"] = income_cat_df["Total_Income_INR"].round(2)
    income_cat_df["Income_Share_Pct"] = [
        round(safe_divide(v, total_income, 100.0), 2) for v in income_cat_df["Total_Income_INR"]
    ]

    kpis = [
        {"KPI_Number": 1, "KPI_Name": "Total Income", "Value": total_income, "Unit": "INR (₹)", "Formula": "SUM(Amount) WHERE Transaction_Type = 'Income'"},
        {"KPI_Number": 2, "KPI_Name": "Total Expenses", "Value": total_expenses, "Unit": "INR (₹)", "Formula": "SUM(Amount) WHERE Transaction_Type = 'Expense'"},
        {"KPI_Number": 3, "KPI_Name": "Total Savings", "Value": total_savings, "Unit": "INR (₹)", "Formula": "Total Income - Total Expenses"},
        {"KPI_Number": 4, "KPI_Name": "Savings Rate", "Value": savings_rate, "Unit": "%", "Formula": "(Total Savings / Total Income) * 100"},
        {"KPI_Number": 5, "KPI_Name": "Average Monthly Expenses", "Value": avg_monthly_expenses, "Unit": "INR (₹)/month", "Formula": "Total Expenses / Active Expense Months (12)"},
        {"KPI_Number": 6, "KPI_Name": "Highest Spending Category", "Value": f"{highest_spending_category} (₹{highest_spending_amount:,.2f})", "Unit": "Category (INR ₹)", "Formula": "Category with MAX(SUM(Expense Amount))"},
        {"KPI_Number": 7, "KPI_Name": "Total Monthly Budget (Per Month / 12-Month Total)", "Value": f"₹{avg_total_monthly_budget:,.2f}/mo (12M Total: ₹{total_budget_12m:,.2f})", "Unit": "INR (₹)", "Formula": "Monthly Sum & 12-Month Sum of Budget_Amount"},
        {"KPI_Number": 8, "KPI_Name": "Actual Spending", "Value": actual_budgeted_spending, "Unit": "INR (₹)", "Formula": "SUM(Expense Amount) for budgeted categories"},
        {"KPI_Number": 9, "KPI_Name": "Budget Remaining", "Value": budget_remaining, "Unit": "INR (₹)", "Formula": "Total 12M Budget - Actual Spending"},
        {"KPI_Number": 10, "KPI_Name": "Budget Utilisation Percentage", "Value": budget_utilization_pct, "Unit": "%", "Formula": "(Actual Spending / Total 12M Budget) * 100"},
        {"KPI_Number": 11, "KPI_Name": "Number of Overspending Categories", "Value": f"{num_overspending_categories} of {len(budget_cat_df)} categories ({num_monthly_overspending_instances} of {len(budget_monthly_df)} month-category instances)", "Unit": "Count", "Formula": "Categories where Actual > Budget"},
        {"KPI_Number": 12, "KPI_Name": "Overspending Amount", "Value": f"₹{total_overspending_amount_category_grain:,.2f} (Category Net Overrun) | ₹{total_overspending_amount_monthly_grain:,.2f} (Monthly Overrun Sum)", "Unit": "INR (₹)", "Formula": "SUM(MAX(0, Actual - Budget))"},
    ]

    return {
        "kpis": kpis,
        "raw_kpis": {
            "total_income": total_income,
            "total_expenses": total_expenses,
            "total_savings": total_savings,
            "savings_rate": savings_rate,
            "avg_monthly_expenses": avg_monthly_expenses,
            "highest_spending_category": highest_spending_category,
            "highest_spending_amount": highest_spending_amount,
            "avg_total_monthly_budget": avg_total_monthly_budget,
            "total_budget_12m": total_budget_12m,
            "actual_budgeted_spending": actual_budgeted_spending,
            "budget_remaining": budget_remaining,
            "budget_utilization_pct": budget_utilization_pct,
            "num_overspending_categories": num_overspending_categories,
            "num_monthly_overspending_instances": num_monthly_overspending_instances,
            "total_overspending_amount_category_grain": total_overspending_amount_category_grain,
            "total_overspending_amount_monthly_grain": total_overspending_amount_monthly_grain,
        },
        "monthly_df": monthly_df,
        "cat_exp_df": cat_exp_df,
        "income_cat_df": income_cat_df,
        "budget_monthly_df": budget_monthly_df,
        "budget_cat_df": budget_cat_df,
        "payment_df": payment_df,
        "account_df": account_df,
        "dist_df": dist_df,
    }


def verify_against_sqlite(raw_kpis: dict[str, Any]) -> list[dict[str, Any]]:
    """Cross-verify core EDA KPIs directly against the Phase 8 SQLite database."""
    conn = sqlite3.connect(DB_PATH)
    try:
        sql_income = float(
            conn.execute("SELECT ROUND(SUM(Amount), 2) FROM Transactions WHERE Transaction_Type = 'Income'").fetchone()[0]
        )
        sql_expenses = float(
            conn.execute("SELECT ROUND(SUM(Amount), 2) FROM Transactions WHERE Transaction_Type = 'Expense'").fetchone()[0]
        )
        sql_budget = float(
            conn.execute("SELECT ROUND(SUM(Budget_Amount), 2) FROM Monthly_Budgets").fetchone()[0]
        )
        sql_top_cat = conn.execute(
            """
            SELECT c.Category, ROUND(SUM(t.Amount), 2)
            FROM Transactions t
            JOIN Category_Dimension c ON t.Category_ID = c.Category_ID
            WHERE t.Transaction_Type = 'Expense'
            GROUP BY c.Category
            ORDER BY SUM(t.Amount) DESC
            LIMIT 1
            """
        ).fetchone()
    finally:
        conn.close()

    checks = [
        ("Total Income (INR)", raw_kpis["total_income"], sql_income),
        ("Total Expenses (INR)", raw_kpis["total_expenses"], sql_expenses),
        ("Total Savings (INR)", raw_kpis["total_savings"], round(sql_income - sql_expenses, 2)),
        ("Total 12M Budget (INR)", raw_kpis["total_budget_12m"], sql_budget),
        ("Highest Spending Category Amount (INR)", raw_kpis["highest_spending_amount"], float(sql_top_cat[1])),
    ]
    rows = []
    for name, eda_val, sql_val in checks:
        diff = round(abs(eda_val - sql_val), 4)
        rows.append({
            "Metric": name,
            "EDA_Python_Value": eda_val,
            "SQLite_Value": sql_val,
            "Difference": diff,
            "Status": "MATCH" if diff <= 0.01 else "MISMATCH",
        })
    return rows


def _inr_formatter(x, _pos):
    if abs(x) >= 100000:
        return f"₹{x / 100000:.1f}L"
    if abs(x) >= 1000:
        return f"₹{x / 1000:.0f}k"
    return f"₹{x:.0f}"


def generate_charts(txn_df: pd.DataFrame, analysis: dict[str, Any]) -> dict[str, Path]:
    """Task 3: Generate all 7 clean Matplotlib/Seaborn charts into reports/charts/."""
    CHARTS_DIR.mkdir(parents=True, exist_ok=True)
    sns.set_theme(style="whitegrid", context="notebook")
    plt.rcParams["axes.edgecolor"] = "#CBD5E0"
    plt.rcParams["axes.linewidth"] = 0.8

    monthly_df = analysis["monthly_df"]
    cat_exp_df = analysis["cat_exp_df"]
    budget_cat_df = analysis["budget_cat_df"]
    payment_df = analysis["payment_df"]
    account_df = analysis["account_df"]

    chart_paths: dict[str, Path] = {}

    # 1. Monthly Income vs Expenses
    fig, ax = plt.subplots(figsize=(12, 6), dpi=200)
    x = np.arange(len(monthly_df))
    w = 0.38
    b1 = ax.bar(x - w / 2, monthly_df["Monthly_Income_INR"], width=w, label="Income (₹)", color="#2B6CB0")
    b2 = ax.bar(x + w / 2, monthly_df["Monthly_Expenses_INR"], width=w, label="Expenses (₹)", color="#E53E3E")
    ax.set_xticks(x)
    ax.set_xticklabels(monthly_df["Month"], rotation=30, ha="right")
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(_inr_formatter))
    ax.set_title("Monthly Income vs. Expenses (2025)", fontsize=14, fontweight="bold", color="#1F4E79", pad=12)
    ax.set_xlabel("Month")
    ax.set_ylabel("Amount (INR ₹)")
    ax.legend()
    for bar in b1:
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 1500, f"{bar.get_height()/1000:.0f}k", ha="center", va="bottom", fontsize=7.5, color="#2B6CB0")
    for bar in b2:
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 1500, f"{bar.get_height()/1000:.0f}k", ha="center", va="bottom", fontsize=7.5, color="#C53030")
    ax.set_ylim(0, max(monthly_df["Monthly_Expenses_INR"].max(), monthly_df["Monthly_Income_INR"].max()) * 1.15)
    plt.tight_layout()
    p1 = CHARTS_DIR / "monthly_income_vs_expenses.png"
    plt.savefig(p1, dpi=200)
    plt.close(fig)
    chart_paths["monthly_income_vs_expenses"] = p1

    # 2. Category-wise Expense Chart
    fig, ax = plt.subplots(figsize=(11, 6), dpi=200)
    sorted_cat = cat_exp_df.sort_values(by="Total_Expense_INR", ascending=True)
    colors = ["#2B6CB0" if c != analysis["raw_kpis"]["highest_spending_category"] else "#DD6B20" for c in sorted_cat["Category"]]
    bars = ax.barh(sorted_cat["Category"], sorted_cat["Total_Expense_INR"], color=colors)
    ax.xaxis.set_major_formatter(mticker.FuncFormatter(_inr_formatter))
    ax.set_title("Category-wise Total Expenses (INR ₹)", fontsize=14, fontweight="bold", color="#1F4E79", pad=12)
    ax.set_xlabel("Total Expense (INR ₹)")
    ax.set_ylabel("Expense Category")
    max_val = sorted_cat["Total_Expense_INR"].max()
    for bar, share in zip(bars, sorted_cat["Expense_Share_Pct"]):
        val = bar.get_width()
        ax.text(val + max_val * 0.015, bar.get_y() + bar.get_height() / 2, f"₹{val:,.0f} ({share:.1f}%)", va="center", ha="left", fontsize=9)
    ax.set_xlim(0, max_val * 1.24)
    plt.tight_layout()
    p2 = CHARTS_DIR / "category_wise_expenses.png"
    plt.savefig(p2, dpi=200)
    plt.close(fig)
    chart_paths["category_wise_expenses"] = p2

    # 3. Monthly Savings Trend
    fig, ax = plt.subplots(figsize=(12, 5.5), dpi=200)
    sav_vals = monthly_df["Monthly_Savings_INR"]
    bar_colors = ["#38A169" if v >= 0 else "#E53E3E" for v in sav_vals]
    bars = ax.bar(monthly_df["Month"], sav_vals, color=bar_colors, alpha=0.85, label="Monthly Net Savings")
    ax.plot(monthly_df["Month"], sav_vals, color="#1A365D", marker="o", linewidth=2, label="Savings Trend")
    ax.axhline(0, color="#2D3748", linewidth=1.2, linestyle="--")
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(_inr_formatter))
    ax.set_title("Monthly Net Savings Trend (Surplus vs. Deficit, 2025)", fontsize=14, fontweight="bold", color="#1F4E79", pad=12)
    ax.set_xlabel("Month")
    ax.set_ylabel("Net Savings (INR ₹)")
    plt.xticks(rotation=30, ha="right")
    for bar, v in zip(bars, sav_vals):
        offset = 1800 if v >= 0 else -2400
        va = "bottom" if v >= 0 else "top"
        ax.text(bar.get_x() + bar.get_width() / 2, v + offset, f"₹{v:,.0f}", ha="center", va=va, fontsize=8)
    ax.set_ylim(sav_vals.min() * 1.22, max(sav_vals.max() * 1.35, 12000))
    ax.legend()
    plt.tight_layout()
    p3 = CHARTS_DIR / "monthly_savings_trend.png"
    plt.savefig(p3, dpi=200)
    plt.close(fig)
    chart_paths["monthly_savings_trend"] = p3

    # 4. Budget vs Actual Spending (Category-level 12M comparison)
    fig, ax = plt.subplots(figsize=(12, 6), dpi=200)
    bc = budget_cat_df.sort_values(by="Actual_Spending_INR", ascending=False)
    x = np.arange(len(bc))
    w = 0.38
    b1 = ax.bar(x - w / 2, bc["Total_Budget_INR"], width=w, label="Planned 12M Budget (₹)", color="#4A5568")
    b2 = ax.bar(x + w / 2, bc["Actual_Spending_INR"], width=w, label="Actual Spending (₹)", color="#DD6B20")
    ax.set_xticks(x)
    ax.set_xticklabels(bc["Category"], rotation=25, ha="right")
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(_inr_formatter))
    ax.set_title("Category Budget vs. Actual Spending (12-Month Total)", fontsize=14, fontweight="bold", color="#1F4E79", pad=12)
    ax.set_xlabel("Expense Category")
    ax.set_ylabel("Amount (INR ₹)")
    ax.legend()
    for bar, util in zip(b2, bc["Utilization_Pct"]):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 4000, f"{util:.0f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#C05621")
    ax.set_ylim(0, bc["Actual_Spending_INR"].max() * 1.15)
    plt.tight_layout()
    p4 = CHARTS_DIR / "budget_vs_actual_spending.png"
    plt.savefig(p4, dpi=200)
    plt.close(fig)
    chart_paths["budget_vs_actual_spending"] = p4

    # 5. Payment Method Distribution (Count & Volume)
    fig, axes = plt.subplots(1, 2, figsize=(13, 5.5), dpi=200)
    pm_sorted_cnt = payment_df.sort_values(by="Transaction_Count", ascending=True)
    bars1 = axes[0].barh(pm_sorted_cnt["Payment_Method"], pm_sorted_cnt["Transaction_Count"], color="#3182CE")
    axes[0].set_title("Transaction Count by Payment Method", fontsize=12, fontweight="bold", color="#1F4E79")
    axes[0].set_xlabel("Number of Transactions")
    for bar, share in zip(bars1, pm_sorted_cnt["Count_Share_Pct"]):
        axes[0].text(bar.get_width() + 8, bar.get_y() + bar.get_height() / 2, f"{int(bar.get_width())} ({share:.1f}%)", va="center", fontsize=9)
    axes[0].set_xlim(0, pm_sorted_cnt["Transaction_Count"].max() * 1.28)

    pm_sorted_vol = payment_df.sort_values(by="Total_Volume_INR", ascending=True)
    bars2 = axes[1].barh(pm_sorted_vol["Payment_Method"], pm_sorted_vol["Total_Volume_INR"], color="#2F855A")
    axes[1].xaxis.set_major_formatter(mticker.FuncFormatter(_inr_formatter))
    axes[1].set_title("Total Transaction Volume by Payment Method (INR ₹)", fontsize=12, fontweight="bold", color="#1F4E79")
    axes[1].set_xlabel("Total Volume (INR ₹)")
    max_v = pm_sorted_vol["Total_Volume_INR"].max()
    for bar in bars2:
        axes[1].text(bar.get_width() + max_v * 0.015, bar.get_y() + bar.get_height() / 2, f"₹{bar.get_width():,.0f}", va="center", fontsize=8.5)
    axes[1].set_xlim(0, max_v * 1.28)
    plt.suptitle("Payment Method Usage Analysis", fontsize=14, fontweight="bold", color="#1F4E79", y=1.02)
    plt.tight_layout()
    p5 = CHARTS_DIR / "payment_method_distribution.png"
    plt.savefig(p5, dpi=200, bbox_inches="tight")
    plt.close(fig)
    chart_paths["payment_method_distribution"] = p5

    # 6. Account-wise Spending
    fig, ax = plt.subplots(figsize=(9.5, 5.5), dpi=200)
    ac = account_df.sort_values(by="Expense_Amount_INR", ascending=False)
    bars = ax.bar(ac["Account_Type"], ac["Expense_Amount_INR"], width=0.5, color=["#2B6CB0", "#805AD5", "#38A169"])
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(_inr_formatter))
    ax.set_title("Account-wise Expense Spending (INR ₹)", fontsize=14, fontweight="bold", color="#1F4E79", pad=12)
    ax.set_xlabel("Account Type")
    ax.set_ylabel("Total Expense (INR ₹)")
    for bar, share, cnt in zip(bars, ac["Expense_Share_Pct"], ac["Transaction_Count"]):
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height() + 12000,
            f"₹{bar.get_height():,.0f}\n({share:.1f}% | {cnt} txns)",
            ha="center",
            va="bottom",
            fontsize=9,
        )
    ax.set_ylim(0, ac["Expense_Amount_INR"].max() * 1.18)
    plt.tight_layout()
    p6 = CHARTS_DIR / "account_wise_spending.png"
    plt.savefig(p6, dpi=200)
    plt.close(fig)
    chart_paths["account_wise_spending"] = p6

    # 7. Income vs Expense Distribution (Separate panels for clear readability across scales)
    fig, axes = plt.subplots(1, 2, figsize=(13, 5.5), dpi=200)
    inc_vals = txn_df.loc[txn_df["Transaction_Type"] == "Income", "Amount"]
    exp_vals = txn_df.loc[txn_df["Transaction_Type"] == "Expense", "Amount"]

    sns.histplot(inc_vals, bins=15, kde=True, color="#2B6CB0", ax=axes[0])
    axes[0].axvline(inc_vals.median(), color="#1A365D", linestyle="--", linewidth=1.5, label=f"Median: ₹{inc_vals.median():,.0f}")
    axes[0].xaxis.set_major_formatter(mticker.FuncFormatter(_inr_formatter))
    axes[0].set_title(f"Income Amount Distribution (n={len(inc_vals)})", fontsize=12, fontweight="bold", color="#1F4E79")
    axes[0].set_xlabel("Income Amount (INR ₹)")
    axes[0].set_ylabel("Frequency")
    axes[0].legend()

    sns.histplot(exp_vals, bins=30, kde=True, color="#E53E3E", ax=axes[1])
    axes[1].axvline(exp_vals.median(), color="#742A2A", linestyle="--", linewidth=1.5, label=f"Median: ₹{exp_vals.median():,.0f}")
    axes[1].xaxis.set_major_formatter(mticker.FuncFormatter(_inr_formatter))
    axes[1].set_title(f"Expense Amount Distribution (n={len(exp_vals)})", fontsize=12, fontweight="bold", color="#1F4E79")
    axes[1].set_xlabel("Expense Amount (INR ₹)")
    axes[1].set_ylabel("Frequency")
    axes[1].legend()

    plt.suptitle("Income vs. Expense Transaction Amount Distributions", fontsize=14, fontweight="bold", color="#1F4E79", y=1.02)
    plt.tight_layout()
    p7 = CHARTS_DIR / "income_vs_expense_distribution.png"
    plt.savefig(p7, dpi=200, bbox_inches="tight")
    plt.close(fig)
    chart_paths["income_vs_expense_distribution"] = p7

    return chart_paths


def export_kpi_excel(analysis: dict[str, Any], verification_rows: list[dict[str, Any]]) -> Path:
    """Save KPI summary and analytical tables to reports/kpi_summary.xlsx."""
    REPORTS_DIR.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(KPI_SUMMARY_PATH, engine="openpyxl") as writer:
        pd.DataFrame(analysis["kpis"]).to_excel(writer, index=False, sheet_name="KPI_Summary")
        analysis["monthly_df"].to_excel(writer, index=False, sheet_name="Monthly_Trends")
        analysis["cat_exp_df"].to_excel(writer, index=False, sheet_name="Category_Expenses")
        analysis["income_cat_df"].to_excel(writer, index=False, sheet_name="Income_Sources")
        analysis["budget_cat_df"].to_excel(writer, index=False, sheet_name="Budget_vs_Actual_Cat")
        analysis["budget_monthly_df"].to_excel(writer, index=False, sheet_name="Budget_vs_Actual_Monthly")
        analysis["payment_df"].to_excel(writer, index=False, sheet_name="Payment_Methods")
        analysis["account_df"].to_excel(writer, index=False, sheet_name="Account_Summary")
        analysis["dist_df"].to_excel(writer, index=False, sheet_name="Distribution_Stats")
        pd.DataFrame(verification_rows).to_excel(writer, index=False, sheet_name="SQLite_Verification")
    return KPI_SUMMARY_PATH


def run_eda_pipeline() -> dict[str, Any]:
    """Execute full Phase 9 EDA, KPI calculation, chart generation, and Excel export."""
    txn_df, budget_df = load_data()
    analysis = compute_eda_and_kpis(txn_df, budget_df)
    verification_rows = verify_against_sqlite(analysis["raw_kpis"])
    chart_paths = generate_charts(txn_df, analysis)
    kpi_path = export_kpi_excel(analysis, verification_rows)

    return {
        "analysis": analysis,
        "verification": verification_rows,
        "chart_paths": chart_paths,
        "kpi_path": kpi_path,
    }


def main() -> None:
    out = run_eda_pipeline()
    print("=== PHASE 9: KPI SUMMARY ===")
    for k in out["analysis"]["kpis"]:
        val = f"₹{k['Value']:,.2f}" if isinstance(k["Value"], float) and "INR" in k["Unit"] else str(k["Value"])
        print(f"{k['KPI_Number']:2d}. {k['KPI_Name']}: {val} ({k['Unit']})")

    print("\n=== SQLITE VERIFICATION ===")
    print(pd.DataFrame(out["verification"]).to_string(index=False))

    print("\n=== CHARTS GENERATED ===")
    for name, path in out["chart_paths"].items():
        print(f"- {name}: {path} ({path.stat().st_size} bytes)")
    print("KPI Summary Excel:", out["kpi_path"])


if __name__ == "__main__":
    main()
