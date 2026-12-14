"""Tests for Phase 8 SQLite database loading, SQL queries, and Python reconciliation."""

import sys
from pathlib import Path

import pytest

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from database_pipeline import (  # noqa: E402
    DB_PATH,
    QUERIES_PATH,
    create_and_populate_database,
    execute_all_queries,
    reconcile_sql_vs_python,
    verify_database_integrity,
)


def test_database_files_and_reports_exist():
    assert DB_PATH.exists()
    assert QUERIES_PATH.exists()
    assert (PROJECT_ROOT / "docs" / "database_verification_report.docx").exists()
    assert (PROJECT_ROOT / "docs" / "sql_analysis_report.docx").exists()


def test_existing_database_is_not_overwritten_without_permission():
    with pytest.raises(FileExistsError):
        create_and_populate_database(DB_PATH)


def test_database_integrity_counts_keys_and_nulls():
    integrity = verify_database_integrity(DB_PATH)
    assert integrity["counts"] == {
        "Account_Dimension": 3,
        "Category_Dimension": 10,
        "Date_Dimension": 365,
        "Monthly_Budgets": 96,
        "Payment_Method_Dimension": 5,
        "Transactions": 1000,
    }
    assert len(integrity["fk_violations"]) == 0
    assert all(dups == 0 for dups in integrity["pk_duplicates"].values())
    assert sum(sum(cols.values()) for cols in integrity["null_counts"].values()) == 0


def test_all_14_sql_queries_and_python_reconciliation():
    results = execute_all_queries(DB_PATH, QUERIES_PATH)
    assert len(results) == 14
    for title, df in results.items():
        assert len(df) >= 1, f"Query returned no rows: {title}"

    reconciliation = reconcile_sql_vs_python(results)
    assert len(reconciliation) == 8
    assert all(row["Status"] == "MATCH" for row in reconciliation)
