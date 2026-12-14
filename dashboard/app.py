"""Streamlit dashboard for the Personal Expense Tracker and Budget Dashboard.

This P11 application reads the existing cleaned datasets (and optionally the
existing SQLite database) and calculates every displayed KPI at runtime.
"""

from __future__ import annotations

import sqlite3
from pathlib import Path
from typing import Iterable

import pandas as pd
import plotly.express as px
import streamlit as st


PROJECT_ROOT = Path(__file__).resolve().parents[1]
TRANSACTIONS_CSV = PROJECT_ROOT / "data" / "processed" / "cleaned_transactions.csv"
BUDGETS_CSV = PROJECT_ROOT / "data" / "processed" / "cleaned_monthly_budgets.csv"
DATABASE_PATH = PROJECT_ROOT / "database" / "expense_tracker.db"


def inr(value: float) -> str:
    """Format a financial value consistently as Indian rupees."""
    return f"₹{float(value):,.2f}"


@st.cache_data(show_spinner=False)
def load_transactions_from_csv(path: Path) -> pd.DataFrame:
    """Load the cleaned transaction CSV when it is available."""
    if not path.exists():
        return pd.DataFrame()

    data = pd.read_csv(path, parse_dates=["Date"])
    required = {
        "Transaction_ID",
        "Date",
        "Transaction_Type",
        "Category",
        "Amount",
        "Payment_Method",
        "Account_Type",
        "Description",
    }
    missing = required.difference(data.columns)
    if missing:
        raise ValueError(f"Transaction data is missing columns: {sorted(missing)}")
    data["Amount"] = pd.to_numeric(data["Amount"], errors="coerce").fillna(0.0)
    data["Date"] = pd.to_datetime(data["Date"], errors="coerce")
    data["Month"] = data["Date"].dt.strftime("%Y-%m")
    data["Month_Label"] = data["Date"].dt.strftime("%b %Y")
    return data


@st.cache_data(show_spinner=False)
def load_budgets_from_csv(path: Path) -> pd.DataFrame:
    """Load the cleaned monthly budget CSV when it is available."""
    if not path.exists():
        return pd.DataFrame()

    data = pd.read_csv(path)
    required = {"Budget_ID", "Month", "Category", "Budget_Amount"}
    missing = required.difference(data.columns)
    if missing:
        raise ValueError(f"Budget data is missing columns: {sorted(missing)}")
    data["Budget_Amount"] = pd.to_numeric(data["Budget_Amount"], errors="coerce").fillna(0.0)
    data["Month"] = data["Month"].astype(str)
    data["Month_Label"] = pd.to_datetime(data["Month"] + "-01", errors="coerce").dt.strftime("%b %Y")
    return data


def load_transactions_from_database(path: Path) -> pd.DataFrame:
    """Load transaction details from SQLite if the CSV is unavailable."""
    if not path.exists():
        return pd.DataFrame()

    query = """
        SELECT t.Transaction_ID,
               d.Full_Date AS Date,
               t.Transaction_Type,
               c.Category,
               t.Amount,
               p.Payment_Method,
               a.Account_Type,
               t.Description
        FROM Transactions t
        JOIN Date_Dimension d ON t.Date_Key = d.Date_Key
        JOIN Category_Dimension c ON t.Category_ID = c.Category_ID
        JOIN Account_Dimension a ON t.Account_ID = a.Account_ID
        JOIN Payment_Method_Dimension p ON t.Payment_Method_ID = p.Payment_Method_ID
    """
    with sqlite3.connect(path) as connection:
        data = pd.read_sql_query(query, connection)

    data["Date"] = pd.to_datetime(data["Date"], errors="coerce")
    data["Amount"] = pd.to_numeric(data["Amount"], errors="coerce").fillna(0.0)
    data["Month"] = data["Date"].dt.strftime("%Y-%m")
    data["Month_Label"] = data["Date"].dt.strftime("%b %Y")
    return data


def load_budgets_from_database(path: Path) -> pd.DataFrame:
    """Load monthly budgets from SQLite if the CSV is unavailable."""
    if not path.exists():
        return pd.DataFrame()

    query = """
        SELECT b.Budget_ID,
               b.Month,
               c.Category,
               b.Budget_Amount
        FROM Monthly_Budgets b
        JOIN Category_Dimension c ON b.Category_ID = c.Category_ID
    """
    with sqlite3.connect(path) as connection:
        data = pd.read_sql_query(query, connection)

    data["Budget_Amount"] = pd.to_numeric(data["Budget_Amount"], errors="coerce").fillna(0.0)
    data["Month_Label"] = pd.to_datetime(data["Month"] + "-01", errors="coerce").dt.strftime("%b %Y")
    return data


def load_data() -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
    """Load the primary cleaned files and report any fallback or missing inputs."""
    warnings: list[str] = []

    try:
        transactions = load_transactions_from_csv(TRANSACTIONS_CSV)
    except (ValueError, pd.errors.EmptyDataError, OSError) as exc:
        warnings.append(f"Could not read cleaned transaction CSV ({exc}).")
        transactions = pd.DataFrame()

    if transactions.empty:
        if not warnings:
            warnings.append("Cleaned transaction CSV was unavailable or empty.")
        transactions = load_transactions_from_database(DATABASE_PATH)
        if not transactions.empty:
            warnings[-1] = "Using the existing SQLite database for transactions."

    try:
        budgets = load_budgets_from_csv(BUDGETS_CSV)
    except (ValueError, pd.errors.EmptyDataError, OSError) as exc:
        warnings.append(f"Could not read cleaned budget CSV ({exc}).")
        budgets = pd.DataFrame()

    if budgets.empty:
        if len(warnings) < 2 and not any("budget" in w.lower() for w in warnings):
            warnings.append("Cleaned budget CSV was unavailable or empty.")
        budgets = load_budgets_from_database(DATABASE_PATH)
        if not budgets.empty:
            warnings[-1] = "Using the existing SQLite database for budgets."

    return transactions, budgets, warnings


def apply_filters(
    transactions: pd.DataFrame,
    budgets: pd.DataFrame,
    date_start: pd.Timestamp | None,
    date_end: pd.Timestamp | None,
    months: Iterable[str],
    categories: Iterable[str],
    transaction_types: Iterable[str],
    payment_methods: Iterable[str],
    account_types: Iterable[str],
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Apply sidebar selections consistently to transactions and budgets."""
    filtered_transactions = transactions.copy()
    filtered_budgets = budgets.copy()

    month_values = set(months)
    category_values = set(categories)
    type_values = set(transaction_types)
    payment_values = set(payment_methods)
    account_values = set(account_types)

    if date_start is not None:
        start_ts = pd.Timestamp(date_start)
        filtered_transactions = filtered_transactions[
            filtered_transactions["Date"] >= start_ts
        ]
        if not filtered_budgets.empty:
            filtered_budgets = filtered_budgets[
                filtered_budgets["Month"] >= start_ts.strftime("%Y-%m")
            ]
    if date_end is not None:
        end_ts = pd.Timestamp(date_end)
        filtered_transactions = filtered_transactions[
            filtered_transactions["Date"] <= end_ts
        ]
        if not filtered_budgets.empty:
            filtered_budgets = filtered_budgets[
                filtered_budgets["Month"] <= end_ts.strftime("%Y-%m")
            ]
    if month_values:
        filtered_transactions = filtered_transactions[
            filtered_transactions["Month"].isin(month_values)
        ]
        filtered_budgets = filtered_budgets[filtered_budgets["Month"].isin(month_values)]
    if category_values:
        filtered_transactions = filtered_transactions[
            filtered_transactions["Category"].isin(category_values)
        ]
        filtered_budgets = filtered_budgets[filtered_budgets["Category"].isin(category_values)]
    if type_values:
        filtered_transactions = filtered_transactions[
            filtered_transactions["Transaction_Type"].isin(type_values)
        ]
    if payment_values:
        filtered_transactions = filtered_transactions[
            filtered_transactions["Payment_Method"].isin(payment_values)
        ]
    if account_values:
        filtered_transactions = filtered_transactions[
            filtered_transactions["Account_Type"].isin(account_values)
        ]

    return filtered_transactions, filtered_budgets


def calculate_kpis(
    transactions: pd.DataFrame,
    budgets: pd.DataFrame,
) -> dict[str, float]:
    """Calculate dashboard KPIs dynamically from filtered data."""
    income = float(
        transactions.loc[
            transactions["Transaction_Type"] == "Income",
            "Amount",
        ].sum()
    ) if not transactions.empty else 0.0
    expenses = float(
        transactions.loc[
            transactions["Transaction_Type"] == "Expense",
            "Amount",
        ].sum()
    ) if not transactions.empty else 0.0
    savings = income - expenses
    savings_rate = (savings / income * 100.0) if income > 0 else 0.0

    if budgets.empty:
        total_budget = 0.0
    else:
        total_budget = float(budgets["Budget_Amount"].sum())
    remaining_budget = total_budget - expenses

    return {
        "total_income": income,
        "total_expenses": expenses,
        "total_savings": savings,
        "savings_rate": savings_rate,
        "remaining_budget": remaining_budget,
    }


def build_budget_status(
    transactions: pd.DataFrame,
    budgets: pd.DataFrame,
) -> pd.DataFrame:
    """Build a category-level budget comparison table."""
    if budgets.empty:
        return pd.DataFrame(
            columns=[
                "Month",
                "Category",
                "Budget Amount",
                "Actual Spending",
                "Remaining Budget",
                "Overspending Amount",
            ]
        )

    expense_transactions = (
        transactions[transactions["Transaction_Type"] == "Expense"]
        if not transactions.empty
        else pd.DataFrame(columns=["Month", "Category", "Amount"])
    )
    actual = (
        expense_transactions.groupby(["Month", "Category"], as_index=False)["Amount"]
        .sum()
        .rename(columns={"Amount": "Actual_Spending"})
        if not expense_transactions.empty
        else pd.DataFrame(columns=["Month", "Category", "Actual_Spending"])
    )

    status = budgets.merge(actual, on=["Month", "Category"], how="left")
    status["Actual_Spending"] = status["Actual_Spending"].fillna(0.0)
    status["Remaining Budget"] = status["Budget_Amount"] - status["Actual_Spending"]
    status["Overspending Amount"] = (
        status["Actual_Spending"] - status["Budget_Amount"]
    ).clip(lower=0.0)
    status["Budget Status"] = [
        "Overspent" if overspent > 0 else "Within Budget"
        for overspent in status["Overspending Amount"]
    ]

    return status[
        [
            "Month_Label",
            "Category",
            "Budget_Amount",
            "Actual_Spending",
            "Remaining Budget",
            "Overspending Amount",
            "Budget Status",
        ]
    ].rename(columns={
        "Month_Label": "Month",
        "Budget_Amount": "Budget Amount",
        "Actual_Spending": "Actual Spending",
    })


def style_currency_columns(dataframe: pd.DataFrame, columns: Iterable[str]):
    """Format currency columns for Streamlit display."""
    formatters = {column: "₹{:,.2f}" for column in columns if column in dataframe.columns}
    return dataframe.style.format(formatters)


def empty_chart(message: str):
    """Display a consistent empty-state card for charts."""
    st.info(message)


def render_kpi_cards(kpis: dict[str, float]) -> None:
    """Render five dynamically calculated KPI cards."""
    card_columns = st.columns(5)
    card_columns[0].metric("Total Income", inr(kpis["total_income"]))
    card_columns[1].metric("Total Expenses", inr(kpis["total_expenses"]))
    card_columns[2].metric("Total Savings", inr(kpis["total_savings"]))
    card_columns[3].metric("Savings Rate", f"{kpis['savings_rate']:,.2f}%")
    card_columns[4].metric("Remaining Budget", inr(kpis["remaining_budget"]))


def render_overview_charts(
    transactions: pd.DataFrame,
    budgets: pd.DataFrame,
) -> None:
    """Render the six interactive Plotly visualisations."""
    if transactions.empty:
        empty_chart("No transactions match the selected filters.")
        return

    expense_transactions = transactions[
        transactions["Transaction_Type"] == "Expense"
    ].copy()

    monthly = (
        transactions.groupby(["Month", "Month_Label", "Transaction_Type"], as_index=False)["Amount"]
        .sum()
        .rename(columns={"Amount": "Amount_INR"})
    )
    if not monthly.empty:
        monthly = monthly.sort_values("Month")
        fig = px.bar(
            monthly,
            x="Month_Label",
            y="Amount_INR",
            color="Transaction_Type",
            barmode="group",
            title="Monthly Income vs Expenses",
            labels={"Month_Label": "Month", "Amount_INR": "Amount (₹)", "Transaction_Type": "Type"},
            color_discrete_map={"Income": "#2D6A4F", "Expense": "#D1495B"},
        )
        fig.update_layout(height=420, legend_title="", yaxis_tickprefix="₹")
        st.plotly_chart(fig, width="stretch")
    else:
        empty_chart("No monthly income or expense data is available.")

    left, right = st.columns(2)
    with left:
        if not expense_transactions.empty:
            category_expenses = (
                expense_transactions.groupby("Category", as_index=False)["Amount"]
                .sum()
                .sort_values("Amount", ascending=False)
            )
            fig = px.bar(
                category_expenses,
                x="Amount",
                y="Category",
                orientation="h",
                title="Expense Category Distribution",
                labels={"Amount": "Expense (₹)", "Category": "Category"},
                color="Amount",
                color_continuous_scale=["#90BEDE", "#1D4E89"],
            )
            fig.update_layout(height=400, yaxis={"categoryorder": "total ascending"}, xaxis_tickprefix="₹")
            st.plotly_chart(fig, width="stretch")
        else:
            empty_chart("No expense transactions match the selected filters.")

    with right:
        monthly_savings = (
            monthly.pivot(index=["Month", "Month_Label"], columns="Transaction_Type", values="Amount_INR")
            .fillna(0.0)
            .reset_index()
            .sort_values("Month")
        )
        income_col = monthly_savings["Income"] if "Income" in monthly_savings else 0.0
        expense_col = monthly_savings["Expense"] if "Expense" in monthly_savings else 0.0
        monthly_savings["Monthly_Savings"] = income_col - expense_col
        if not monthly_savings.empty:
            fig = px.bar(
                monthly_savings,
                x="Month_Label",
                y="Monthly_Savings",
                title="Monthly Savings Trend",
                labels={"Month_Label": "Month", "Monthly_Savings": "Savings (₹)"},
                color="Monthly_Savings",
                color_continuous_scale=["#D1495B", "#90BEDE", "#2D6A4F"],
            )
            fig.update_layout(height=400, showlegend=False, yaxis_tickprefix="₹")
            st.plotly_chart(fig, width="stretch")
        else:
            empty_chart("No monthly savings data is available.")

    budget_status = build_budget_status(transactions, budgets)
    if not budget_status.empty:
        category_budget = (
            budget_status.groupby("Category", as_index=False)[["Budget Amount", "Actual Spending"]]
            .sum()
        )
        fig = px.bar(
            category_budget,
            x="Category",
            y=["Budget Amount", "Actual Spending"],
            barmode="group",
            title="Budget vs Actual Spending",
            labels={"value": "Amount (₹)", "Category": "Category"},
        )
        fig.update_layout(height=420, legend_title="", yaxis_tickprefix="₹")
        st.plotly_chart(fig, width="stretch")
    else:
        empty_chart("No budget records match the selected filters.")

    left, right = st.columns(2)
    with left:
        if not transactions.empty:
            payment = (
                transactions.groupby("Payment_Method", as_index=False)
                .agg(Transaction_Count=("Transaction_ID", "count"), Total=("Amount", "sum"))
                .sort_values("Transaction_Count", ascending=False)
            )
            fig = px.pie(
                payment,
                names="Payment_Method",
                values="Transaction_Count",
                title="Payment Method Distribution",
                hole=0.45,
            )
            fig.update_traces(textinfo="percent+label")
            fig.update_layout(height=400)
            st.plotly_chart(fig, width="stretch")
        else:
            empty_chart("No payment method data is available.")

    with right:
        if not expense_transactions.empty:
            account = (
                expense_transactions.groupby("Account_Type", as_index=False)["Amount"]
                .sum()
                .sort_values("Amount", ascending=False)
            )
            fig = px.bar(
                account,
                x="Account_Type",
                y="Amount",
                title="Account-wise Spending",
                labels={"Account_Type": "Account Type", "Amount": "Expense (₹)"},
                color="Amount",
                color_continuous_scale=["#90BEDE", "#5C677D"],
            )
            fig.update_layout(height=400, yaxis_tickprefix="₹")
            st.plotly_chart(fig, width="stretch")
        else:
            empty_chart("No account-wise spending data is available.")


def render_budget_tab(transactions: pd.DataFrame, budgets: pd.DataFrame) -> None:
    """Render overspending detection summary and detailed budget monitoring table."""
    budget_status = build_budget_status(transactions, budgets)
    if budget_status.empty:
        st.info("No budget records match the selected filters.")
        return

    # Aggregate to category level for clear overspending detection overview
    cat_summary = (
        budget_status.groupby("Category", as_index=False)[["Budget Amount", "Actual Spending"]]
        .sum()
    )
    cat_summary["Overspending Amount"] = (
        cat_summary["Actual Spending"] - cat_summary["Budget Amount"]
    ).clip(lower=0.0)
    overspent_categories = cat_summary[cat_summary["Overspending Amount"] > 0].sort_values(
        "Overspending Amount", ascending=False
    )

    st.subheader("Overspending Detection — Categories Exceeding Budget")
    if overspent_categories.empty:
        st.success("No categories are exceeding their total budget under the current filters.")
    else:
        st.error(
            f"{len(overspent_categories)} category(s) exceeded their planned budget "
            f"(total category overrun: {inr(overspent_categories['Overspending Amount'].sum())})."
        )
        styled_cat = overspent_categories.style.format({
            "Budget Amount": "₹{:,.2f}",
            "Actual Spending": "₹{:,.2f}",
            "Overspending Amount": "₹{:,.2f}",
        })
        st.dataframe(styled_cat, width="stretch", hide_index=True)

    st.subheader("Monthly Category Budget Breakdown")
    display_status = budget_status.copy().sort_values(
        ["Overspending Amount", "Actual Spending"],
        ascending=[False, False],
    )

    def highlight_overspending(row):
        if row["Budget Status"] == "Overspent":
            return ["background-color: #FDE2E4; color: #7A1C25"] * len(row)
        return [""] * len(row)

    styled = display_status.style.apply(highlight_overspending, axis=1).format({
        "Budget Amount": "₹{:,.2f}",
        "Actual Spending": "₹{:,.2f}",
        "Remaining Budget": "₹{:,.2f}",
        "Overspending Amount": "₹{:,.2f}",
    })
    st.dataframe(styled, width="stretch", hide_index=True)

    overspent_rows = display_status[display_status["Budget Status"] == "Overspent"]
    if not overspent_rows.empty:
        st.caption(
            f"{len(overspent_rows)} monthly budget row(s) are highlighted in red as overspent."
        )


def render_transaction_tab(transactions: pd.DataFrame) -> None:
    """Render a searchable, filterable transaction history table."""
    if transactions.empty:
        st.info("No transaction records match the selected filters.")
        return

    search_text = st.text_input(
        "Search transactions",
        placeholder="Search by ID, category, description, or payment method",
    )
    display_transactions = transactions.copy()
    if search_text.strip():
        search = search_text.strip().casefold()
        searchable = display_transactions[
            ["Transaction_ID", "Category", "Description", "Payment_Method", "Account_Type"]
        ].astype(str).apply(lambda column: column.str.casefold())
        match = searchable.apply(lambda column: column.str.contains(search, regex=False)).any(axis=1)
        display_transactions = display_transactions.loc[match]

    if display_transactions.empty:
        st.warning("No matching transaction records found for your search query.")
        return

    columns = [
        "Transaction_ID",
        "Date",
        "Transaction_Type",
        "Category",
        "Amount",
        "Payment_Method",
        "Account_Type",
        "Description",
    ]
    display_transactions = display_transactions[columns].sort_values(
        ["Date", "Transaction_ID"],
        ascending=[False, True],
    )
    display_transactions["Date"] = display_transactions["Date"].dt.strftime("%Y-%m-%d")
    styled = display_transactions.style.format({"Amount": "₹{:,.2f}"})
    st.dataframe(styled, width="stretch", hide_index=True)
    st.caption(f"{len(display_transactions)} matching transaction(s)")


def main() -> None:
    """Configure the page and render all P11 dashboard sections."""
    st.set_page_config(
        page_title="Personal Expense Tracker",
        page_icon="₹",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    st.markdown(
        """
        <style>
        [data-testid="stMetric"] {
            background: #F8FAFC;
            border: 1px solid #E2E8F0;
            border-radius: 12px;
            padding: 16px;
        }
        [data-testid="stMetricLabel"] {
            color: #475569;
            font-weight: 600;
        }
        [data-testid="stMetricValue"] {
            font-size: 1.45rem;
        }
        .block-container {
            padding-top: 1.5rem;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    st.title("Personal Expense Tracker and Budget Dashboard")
    st.caption("Interactive B.Tech Data Analytics project dashboard")

    transactions, budgets, load_warnings = load_data()
    for warning in load_warnings:
        st.warning(warning)

    if transactions.empty:
        st.error(
            "No transaction data could be loaded. "
            "Verify data/processed/cleaned_transactions.csv or database/expense_tracker.db."
        )
        return

    valid_dates = transactions["Date"].dropna()
    if valid_dates.empty:
        st.error("The transaction dataset contains no valid dates.")
        return

    min_date = valid_dates.min().date()
    max_date = valid_dates.max().date()

    st.sidebar.header("Dashboard Filters")
    date_range = st.sidebar.date_input(
        "Date Range",
        value=(min_date, max_date),
        min_value=min_date,
        max_value=max_date,
    )
    if isinstance(date_range, tuple) and len(date_range) == 2:
        date_start, date_end = date_range
    elif isinstance(date_range, tuple) and len(date_range) == 1:
        date_start, date_end = date_range[0], max_date
    else:
        date_start, date_end = min_date, max_date

    def all_options(dataframe: pd.DataFrame, column: str) -> list[str]:
        if dataframe.empty or column not in dataframe.columns:
            return []
        return sorted(dataframe[column].dropna().astype(str).unique().tolist())

    month_options = all_options(transactions, "Month")
    month_labels = {
        month: pd.to_datetime(month + "-01").strftime("%b %Y")
        for month in month_options
    }
    selected_month_labels = st.sidebar.multiselect(
        "Month",
        options=[month_labels[month] for month in month_options],
        default=[],
    )
    selected_months = [
        month for month, label in month_labels.items()
        if label in selected_month_labels
    ]

    selected_categories = st.sidebar.multiselect(
        "Category",
        options=all_options(transactions, "Category"),
        default=[],
    )
    selected_types = st.sidebar.multiselect(
        "Transaction Type",
        options=all_options(transactions, "Transaction_Type"),
        default=[],
    )
    selected_payment_methods = st.sidebar.multiselect(
        "Payment Method",
        options=all_options(transactions, "Payment_Method"),
        default=[],
    )
    selected_accounts = st.sidebar.multiselect(
        "Account Type",
        options=all_options(transactions, "Account_Type"),
        default=[],
    )

    if date_start > date_end:
        st.sidebar.error("Invalid Date Range: start date is after end date.")
        st.warning("Invalid filter range selected: start date must be on or before end date.")

    filtered_transactions, filtered_budgets = apply_filters(
        transactions,
        budgets,
        pd.Timestamp(date_start),
        pd.Timestamp(date_end),
        selected_months,
        selected_categories,
        selected_types,
        selected_payment_methods,
        selected_accounts,
    )

    if filtered_transactions.empty and date_start <= date_end:
        st.warning("No matching transaction records found for the selected filters.")

    kpis = calculate_kpis(filtered_transactions, filtered_budgets)
    render_kpi_cards(kpis)

    overview_tab, budget_tab, transaction_tab = st.tabs(
        ["Overview", "Budget Monitoring", "Transaction History"]
    )
    with overview_tab:
        render_overview_charts(filtered_transactions, filtered_budgets)
    with budget_tab:
        render_budget_tab(filtered_transactions, filtered_budgets)
    with transaction_tab:
        render_transaction_tab(filtered_transactions)


if __name__ == "__main__":
    main()
