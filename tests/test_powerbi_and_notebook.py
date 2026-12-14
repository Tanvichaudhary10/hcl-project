"""Tests verifying P10 executed notebook, P12 Power BI templates, and P13 full pipeline."""

import json
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from run_pipeline import run_full_pipeline  # noqa: E402


def test_p10_notebook_fully_executed_without_errors():
    nb_path = PROJECT_ROOT / "notebooks" / "personal_expense_analysis.ipynb"
    assert nb_path.exists()
    nb = json.loads(nb_path.read_text(encoding="utf-8"))
    code_cells = [c for c in nb["cells"] if c["cell_type"] == "code"]
    assert len(code_cells) == 13
    for idx, cell in enumerate(code_cells, start=1):
        assert cell.get("execution_count") is not None, f"Code cell {idx} was not executed"
        errors = [o for o in cell.get("outputs", []) if o.get("output_type") == "error"]
        assert not errors, f"Code cell {idx} raised error: {errors}"


def test_p12_powerbi_templates_are_consistent():
    pq_text = (PROJECT_ROOT / "powerbi" / "P12_PowerQuery.m").read_text(encoding="utf-8")
    dax_text = (PROJECT_ROOT / "powerbi" / "P12_Measures.dax").read_text(encoding="utf-8")
    setup_text = (PROJECT_ROOT / "powerbi" / "P12_Model_Setup.md").read_text(encoding="utf-8")

    # Verify the broken stub query reference was fixed
    assert "QueryFactTransactions_Generated" not in pq_text
    for required_query in (
        "// Query: FactTransactions",
        "// Query: FactBudgets",
        "// Query: DimDate",
        "// Query: DimMonth",
        "// Query: DimCategory",
        "// Query: DimAccount",
        "// Query: DimPaymentMethod",
        "// Query: DimTransactionType",
    ):
        assert required_query in pq_text

    # Verify percentage DAX measures don't double-multiply by 100
    assert "DIVIDE([Total Savings (INR)], [Total Income (INR)], 0) * 100" not in dax_text
    assert ") * 100" not in dax_text
    assert "Total Monthly Overspending (INR)" in dax_text
    assert "DimMonth[MonthStart]" in setup_text


def test_p13_unified_pipeline_runner():
    summary = run_full_pipeline()
    assert summary["cleaning"]["clean_txn_count"] == 1000
    assert summary["cleaning"]["clean_bdg_count"] == 96
    assert summary["cleaning"]["flagged_txn_count"] == 0
    assert summary["database"]["fk_violations"] == 0
    assert summary["database"]["pk_duplicates"] == 0
    assert summary["database"]["nulls"] == 0
    assert summary["database"]["queries_executed"] == 14
    assert summary["database"]["reconciliation_matches"] == summary["database"]["reconciliation_total"] == 8
    assert summary["eda"]["kpi_count"] == 12
    assert summary["eda"]["charts_generated"] == 7
    assert summary["eda"]["sqlite_matches"] == summary["eda"]["sqlite_total"] == 5
