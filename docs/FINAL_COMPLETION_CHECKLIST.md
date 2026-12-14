# Final Completion Checklist — Personal Expense Tracker and Budget Dashboard

**Student Name:** Tanvi Chaudhary  
**College:** ABES Engineering College  
**Academic Year:** 2026–27  
**GitHub Repository:** https://github.com/Tanvichaudhary10/hcl-project  

| Deliverable | File Path | Status | Verification |
|---|---|---|---|
| Excel Workbook | `reports/expense_analysis.xlsx` | COMPLETED | Created 9-sheet workbook (`Transactions`, `Monthly_Budget`, `Categories`, `Accounts`, `KPI_Summary`, `Monthly_Analysis`, `Category_Analysis`, `Payment_Analysis`, `Dashboard`) with live formulas and 5 native charts; recalculated in Microsoft Excel COM with `0` formula errors and verified by `tests/test_excel_workbook.py`. |
| Power BI Dashboard | `powerbi/Personal_Expense_Tracker_P12.pbix` | INCOMPLETE | `P12_PowerQuery.m`, `P12_Measures.dax`, and 3-page `P12_Model_Setup.md` are complete and verified. Inside `.pbix`, 9 table nodes are loaded in `DiagramLayout`, while only `1` placeholder visual exists on `Page 1` (requires manual completion in Power BI Desktop GUI because Power BI Desktop lacks headless COM/API visual authoring). |
| Python Analysis | `src/` | COMPLETED | All 6 scripts (`generate_dataset.py`, `data_cleaning.py`, `database_pipeline.py`, `eda_analysis.py`, `build_excel_workbook.py`, `run_pipeline.py`) executed cleanly; `run_pipeline.py` verified 1,000 transactions, 96 budgets, 12 KPIs, 7 charts, and SQLite parity. |
| SQL Database/Queries | `database/` | COMPLETED | `schema.sql` (6 tables, 8 indexes), `queries.sql` (14 analytical queries), and `expense_tracker.db` verified with `0` FK violations, `0` duplicate PKs, `0` NULLs, and `8/8` SQL-vs-Python exact matches. |
| Jupyter Notebook | `notebooks/` | COMPLETED | `notebooks/personal_expense_analysis.ipynb` (`32` cells) executed end-to-end (`13/13` code cells with `0` errors) and exported to HTML screenshot. |
| Streamlit App | `dashboard/` | COMPLETED | `dashboard/app.py` verified via Streamlit `AppTest` (KPIs, filters, overspending detection, search, empty/missing input handling) and live HTTP `200` server check. |
| Screenshots | `reports/screenshots/` | COMPLETED | `22` genuine PNG screenshots captured from Excel COM, live Streamlit, executed Jupyter HTML, Matplotlib/Seaborn charts, SQLite, and `pytest -v`. No fabricated Power BI screenshots created. |
| Test Results | `tests/` | COMPLETED | `pytest -v` executed across 8 test modules: **29 passed in 6.49s** (`0` failed, `0` skipped). |
| Word Report | `docs/Final_Project_Report.docx` | COMPLETED | Updated A4 report (`5,653,192` bytes, `23` pages, `23` embedded figures, updated automatic TOC, page numbers, clickable GitHub link, Tanvi Chaudhary / ABES Engineering College cover page) verified in Microsoft Word. |
| PDF Report | `docs/Final_Project_Report.pdf` | COMPLETED | Exported directly from Microsoft Word (`3,415,700` bytes) and verified. |
| README | `README.md` | COMPLETED | Updated with complete overview, dataset info, Excel/Power BI/SQL/Streamlit run instructions, embedded screenshots, testing results, findings, limitations, future scope, and GitHub URL. |
| GitHub Push | GitHub repository | COMPLETED | Pushed all project files cleanly to `https://github.com/Tanvichaudhary10/hcl-project` (`origin/main`) with `.venv`, caches, and `.db` excluded via `.gitignore`. |
