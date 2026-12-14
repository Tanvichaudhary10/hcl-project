"""Tests verifying Phase 7 SQLite star-schema syntax and constraints in memory."""

import sqlite3
from pathlib import Path

import pytest

PROJECT_ROOT = Path(__file__).resolve().parent.parent
SCHEMA_PATH = PROJECT_ROOT / "database" / "schema.sql"


@pytest.fixture
def mem_conn():
    sql = SCHEMA_PATH.read_text(encoding="utf-8")
    conn = sqlite3.connect(":memory:")
    conn.executescript(sql)
    yield conn
    conn.close()


def test_schema_creates_all_six_tables(mem_conn):
    tables = {
        row[0]
        for row in mem_conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'"
        ).fetchall()
    }
    assert tables == {
        "Date_Dimension",
        "Category_Dimension",
        "Account_Dimension",
        "Payment_Method_Dimension",
        "Transactions",
        "Monthly_Budgets",
    }


def test_foreign_keys_and_constraints(mem_conn):
    txn_fks = {row[2] for row in mem_conn.execute("PRAGMA foreign_key_list(Transactions)").fetchall()}
    assert txn_fks == {
        "Date_Dimension",
        "Category_Dimension",
        "Account_Dimension",
        "Payment_Method_Dimension",
    }

    bdg_fks = {row[2] for row in mem_conn.execute("PRAGMA foreign_key_list(Monthly_Budgets)").fetchall()}
    assert bdg_fks == {"Date_Dimension", "Category_Dimension"}

    # Verify CHECK and FK constraints enforce valid data
    mem_conn.execute(
        "INSERT INTO Date_Dimension VALUES (20250101, '2025-01-01', 2025, 1, '2025-01', 1, 'January', 1, 'Wednesday', 0)"
    )
    mem_conn.execute("INSERT INTO Category_Dimension (Category, Category_Group, Is_Budgeted) VALUES ('Food', 'Expense', 1)")
    mem_conn.execute("INSERT INTO Account_Dimension (Account_Type, Account_Category) VALUES ('Savings Account', 'Bank')")
    mem_conn.execute("INSERT INTO Payment_Method_Dimension (Payment_Method, Is_Digital) VALUES ('UPI', 1)")

    with pytest.raises(sqlite3.IntegrityError):
        # Negative amount violates CHECK (Amount > 0)
        mem_conn.execute(
            "INSERT INTO Transactions VALUES ('TXN9999', 20250101, 1, 1, 1, 'Expense', -50.0, 'Invalid')"
        )

    with pytest.raises(sqlite3.IntegrityError):
        # Invalid FK violates FOREIGN KEY constraint
        mem_conn.execute(
            "INSERT INTO Transactions VALUES ('TXN9999', 20250101, 999, 1, 1, 'Expense', 50.0, 'Missing Cat')"
        )
