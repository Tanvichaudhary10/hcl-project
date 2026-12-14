"""Tests for Phase 9 EDA, dynamic KPI calculations, charts, and Excel/Docx outputs."""

import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from eda_analysis import (  # noqa: E402
    CHARTS_DIR,
    KPI_SUMMARY_PATH,
    compute_eda_and_kpis,
    load_data,
    safe_divide,
    verify_against_sqlite,
)


def test_safe_divide_handles_zero_denominator():
    assert safe_divide(500.0, 0.0, 100.0) == 0.0
    assert safe_divide(500.0, None, 100.0) == 0.0
    assert safe_divide(50.0, 200.0, 100.0) == 25.0


def test_all_12_kpis_and_sqlite_verification():
    txn_df, budget_df = load_data()
    analysis = compute_eda_and_kpis(txn_df, budget_df)
    assert len(analysis["kpis"]) == 12

    rk = analysis["raw_kpis"]
    assert round(rk["total_income"] - rk["total_expenses"], 2) == rk["total_savings"]
    assert round(rk["total_budget_12m"] - rk["actual_budgeted_spending"], 2) == rk["budget_remaining"]

    verif = verify_against_sqlite(rk)
    assert len(verif) == 5
    assert all(row["Status"] == "MATCH" for row in verif)


def test_charts_excel_and_eda_report_exist():
    expected_charts = [
        "monthly_income_vs_expenses.png",
        "category_wise_expenses.png",
        "monthly_savings_trend.png",
        "budget_vs_actual_spending.png",
        "payment_method_distribution.png",
        "account_wise_spending.png",
        "income_vs_expense_distribution.png",
    ]
    for name in expected_charts:
        p = CHARTS_DIR / name
        assert p.exists(), f"Missing chart: {p}"
        assert p.stat().st_size > 10000

    assert KPI_SUMMARY_PATH.exists()
    xl = pd.ExcelFile(KPI_SUMMARY_PATH)
    assert "KPI_Summary" in xl.sheet_names
    assert len(pd.read_excel(KPI_SUMMARY_PATH, sheet_name="KPI_Summary")) == 12

    report_path = PROJECT_ROOT / "docs" / "EDA_report.docx"
    assert report_path.exists()
    with zipfile.ZipFile(report_path) as zf:
        for name in zf.namelist():
            if name.endswith(".xml") or name.endswith(".rels"):
                ET.fromstring(zf.read(name))
        for chart in expected_charts:
            assert f"word/media/{chart}" in zf.namelist()
