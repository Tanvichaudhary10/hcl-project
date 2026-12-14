"""Unified end-to-end pipeline runner and verifier for Personal Expense Tracker (P13).

Safely executes and verifies:
1. Phase 6: Data cleaning & quality assessment (without modifying raw files)
2. Phase 8: SQLite database integrity & 14 analytical SQL queries (never overwrites existing DB)
3. Phase 9: Dynamic EDA, 12 KPIs, charts, Excel summary, and SQLite reconciliation
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(Path(__file__).resolve().parent) not in sys.path:
    sys.path.insert(0, str(Path(__file__).resolve().parent))

from data_cleaning import run_cleaning_pipeline  # noqa: E402
from database_pipeline import (  # noqa: E402
    DB_PATH,
    QUERIES_PATH,
    create_and_populate_database,
    execute_all_queries,
    reconcile_sql_vs_python,
    verify_database_integrity,
)
from eda_analysis import run_eda_pipeline  # noqa: E402


def run_full_pipeline() -> dict[str, Any]:
    """Run and cross-verify the full analytical pipeline safely."""
    cleaning_out = run_cleaning_pipeline()

    if not DB_PATH.exists():
        create_and_populate_database(DB_PATH)

    db_integrity = verify_database_integrity(DB_PATH)
    sql_results = execute_all_queries(DB_PATH, QUERIES_PATH)
    sql_reconciliation = reconcile_sql_vs_python(sql_results)

    eda_out = run_eda_pipeline()

    return {
        "cleaning": {
            "clean_txn_count": cleaning_out["clean_txn_count"],
            "clean_bdg_count": cleaning_out["clean_bdg_count"],
            "flagged_txn_count": cleaning_out["flagged_txn_count"],
            "flagged_bdg_count": cleaning_out["flagged_bdg_count"],
        },
        "database": {
            "counts": db_integrity["counts"],
            "fk_violations": len(db_integrity["fk_violations"]),
            "pk_duplicates": sum(db_integrity["pk_duplicates"].values()),
            "nulls": sum(sum(cols.values()) for cols in db_integrity["null_counts"].values()),
            "queries_executed": len(sql_results),
            "reconciliation_matches": sum(1 for r in sql_reconciliation if r["Status"] == "MATCH"),
            "reconciliation_total": len(sql_reconciliation),
        },
        "eda": {
            "kpi_count": len(eda_out["analysis"]["kpis"]),
            "charts_generated": len(eda_out["chart_paths"]),
            "sqlite_matches": sum(1 for r in eda_out["verification"] if r["Status"] == "MATCH"),
            "sqlite_total": len(eda_out["verification"]),
            "raw_kpis": eda_out["analysis"]["raw_kpis"],
        },
    }


def main() -> None:
    summary = run_full_pipeline()
    print("=== END-TO-END PIPELINE VERIFICATION ===")
    print("1. Cleaning:", summary["cleaning"])
    print("2. SQLite Database:", summary["database"])
    print("3. EDA & KPIs:", {k: v for k, v in summary["eda"].items() if k != "raw_kpis"})
    rk = summary["eda"]["raw_kpis"]
    print(
        f"4. Verified KPIs: Income=₹{rk['total_income']:,.2f} | "
        f"Expenses=₹{rk['total_expenses']:,.2f} | "
        f"Savings=₹{rk['total_savings']:,.2f} ({rk['savings_rate']:.2f}%) | "
        f"Budget Remaining=₹{rk['budget_remaining']:,.2f}"
    )


if __name__ == "__main__":
    main()
