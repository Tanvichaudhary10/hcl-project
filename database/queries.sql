-- ============================================================================
-- Personal Expense Tracker and Budget Dashboard
-- Phase 8: Analytical SQL Queries (SQLite Star Schema)
-- All monetary values are in INR (₹).
-- ============================================================================

-- 1. Total Income
SELECT
    ROUND(COALESCE(SUM(Amount), 0), 2) AS Total_Income_INR
FROM Transactions
WHERE Transaction_Type = 'Income';

-- 2. Total Expenses
SELECT
    ROUND(COALESCE(SUM(Amount), 0), 2) AS Total_Expenses_INR
FROM Transactions
WHERE Transaction_Type = 'Expense';

-- 3. Total Savings
SELECT
    ROUND(COALESCE(SUM(CASE WHEN Transaction_Type = 'Income' THEN Amount ELSE 0 END), 0), 2) AS Total_Income_INR,
    ROUND(COALESCE(SUM(CASE WHEN Transaction_Type = 'Expense' THEN Amount ELSE 0 END), 0), 2) AS Total_Expenses_INR,
    ROUND(
        COALESCE(SUM(CASE WHEN Transaction_Type = 'Income' THEN Amount ELSE 0 END), 0) -
        COALESCE(SUM(CASE WHEN Transaction_Type = 'Expense' THEN Amount ELSE 0 END), 0),
        2
    ) AS Total_Savings_INR,
    ROUND(
        CASE
            WHEN COALESCE(SUM(CASE WHEN Transaction_Type = 'Income' THEN Amount ELSE 0 END), 0) > 0
            THEN (
                (SUM(CASE WHEN Transaction_Type = 'Income' THEN Amount ELSE 0 END) -
                 SUM(CASE WHEN Transaction_Type = 'Expense' THEN Amount ELSE 0 END)) * 100.0
                / SUM(CASE WHEN Transaction_Type = 'Income' THEN Amount ELSE 0 END)
            )
            ELSE 0
        END,
        2
    ) AS Savings_Rate_Pct
FROM Transactions;

-- 4. Monthly Income
SELECT
    d.Month,
    d.Month_Name,
    COUNT(t.Transaction_ID) AS Income_Transactions,
    ROUND(SUM(t.Amount), 2) AS Monthly_Income_INR
FROM Transactions t
JOIN Date_Dimension d ON t.Date_Key = d.Date_Key
WHERE t.Transaction_Type = 'Income'
GROUP BY d.Month, d.Month_Name
ORDER BY d.Month;

-- 5. Monthly Expenses
SELECT
    d.Month,
    d.Month_Name,
    COUNT(t.Transaction_ID) AS Expense_Transactions,
    ROUND(SUM(t.Amount), 2) AS Monthly_Expenses_INR
FROM Transactions t
JOIN Date_Dimension d ON t.Date_Key = d.Date_Key
WHERE t.Transaction_Type = 'Expense'
GROUP BY d.Month, d.Month_Name
ORDER BY d.Month;

-- 6. Category-wise Expenses
SELECT
    c.Category,
    COUNT(t.Transaction_ID) AS Expense_Count,
    ROUND(SUM(t.Amount), 2) AS Total_Expense_INR,
    ROUND(
        SUM(t.Amount) * 100.0 / (SELECT SUM(Amount) FROM Transactions WHERE Transaction_Type = 'Expense'),
        2
    ) AS Expense_Share_Pct
FROM Transactions t
JOIN Category_Dimension c ON t.Category_ID = c.Category_ID
WHERE t.Transaction_Type = 'Expense'
GROUP BY c.Category
ORDER BY Total_Expense_INR DESC;

-- 7. Highest Spending Category
SELECT
    c.Category AS Highest_Spending_Category,
    COUNT(t.Transaction_ID) AS Expense_Count,
    ROUND(SUM(t.Amount), 2) AS Total_Expense_INR,
    ROUND(
        SUM(t.Amount) * 100.0 / (SELECT SUM(Amount) FROM Transactions WHERE Transaction_Type = 'Expense'),
        2
    ) AS Expense_Share_Pct
FROM Transactions t
JOIN Category_Dimension c ON t.Category_ID = c.Category_ID
WHERE t.Transaction_Type = 'Expense'
GROUP BY c.Category
ORDER BY Total_Expense_INR DESC
LIMIT 1;

-- 8. Monthly Budget vs Actual Spending
WITH Monthly_Category_Actuals AS (
    SELECT
        d.Month,
        t.Category_ID,
        ROUND(SUM(t.Amount), 2) AS Actual_Spending_INR
    FROM Transactions t
    JOIN Date_Dimension d ON t.Date_Key = d.Date_Key
    WHERE t.Transaction_Type = 'Expense'
    GROUP BY d.Month, t.Category_ID
)
SELECT
    b.Month,
    c.Category,
    ROUND(b.Budget_Amount, 2) AS Budget_Amount_INR,
    ROUND(COALESCE(a.Actual_Spending_INR, 0), 2) AS Actual_Spending_INR,
    ROUND(b.Budget_Amount - COALESCE(a.Actual_Spending_INR, 0), 2) AS Variance_INR,
    ROUND(COALESCE(a.Actual_Spending_INR, 0) * 100.0 / b.Budget_Amount, 2) AS Utilization_Pct,
    CASE
        WHEN COALESCE(a.Actual_Spending_INR, 0) > b.Budget_Amount THEN 'Overspent'
        ELSE 'Within Budget'
    END AS Budget_Status
FROM Monthly_Budgets b
JOIN Category_Dimension c ON b.Category_ID = c.Category_ID
LEFT JOIN Monthly_Category_Actuals a
  ON b.Month = a.Month AND b.Category_ID = a.Category_ID
ORDER BY b.Month, c.Category;

-- 9. Overspending Categories
WITH Monthly_Category_Actuals AS (
    SELECT
        d.Month,
        t.Category_ID,
        ROUND(SUM(t.Amount), 2) AS Actual_Spending_INR
    FROM Transactions t
    JOIN Date_Dimension d ON t.Date_Key = d.Date_Key
    WHERE t.Transaction_Type = 'Expense'
    GROUP BY d.Month, t.Category_ID
)
SELECT
    b.Month,
    c.Category,
    ROUND(b.Budget_Amount, 2) AS Budget_Amount_INR,
    ROUND(COALESCE(a.Actual_Spending_INR, 0), 2) AS Actual_Spending_INR,
    ROUND(COALESCE(a.Actual_Spending_INR, 0) - b.Budget_Amount, 2) AS Overspent_By_INR,
    ROUND(COALESCE(a.Actual_Spending_INR, 0) * 100.0 / b.Budget_Amount, 2) AS Utilization_Pct
FROM Monthly_Budgets b
JOIN Category_Dimension c ON b.Category_ID = c.Category_ID
LEFT JOIN Monthly_Category_Actuals a
  ON b.Month = a.Month AND b.Category_ID = a.Category_ID
WHERE COALESCE(a.Actual_Spending_INR, 0) > b.Budget_Amount
ORDER BY Overspent_By_INR DESC, b.Month, c.Category;

-- 10. Account-wise Transactions
SELECT
    a.Account_Type,
    a.Account_Category,
    COUNT(t.Transaction_ID) AS Total_Transactions,
    ROUND(SUM(CASE WHEN t.Transaction_Type = 'Income' THEN t.Amount ELSE 0 END), 2) AS Total_Income_INR,
    ROUND(SUM(CASE WHEN t.Transaction_Type = 'Expense' THEN t.Amount ELSE 0 END), 2) AS Total_Expense_INR,
    ROUND(SUM(t.Amount), 2) AS Total_Volume_INR
FROM Transactions t
JOIN Account_Dimension a ON t.Account_ID = a.Account_ID
GROUP BY a.Account_Type, a.Account_Category
ORDER BY Total_Volume_INR DESC;

-- 11. Payment Method Analysis
SELECT
    p.Payment_Method,
    CASE WHEN p.Is_Digital = 1 THEN 'Digital' ELSE 'Cash' END AS Channel_Type,
    COUNT(t.Transaction_ID) AS Transaction_Count,
    ROUND(SUM(CASE WHEN t.Transaction_Type = 'Income' THEN t.Amount ELSE 0 END), 2) AS Total_Income_INR,
    ROUND(SUM(CASE WHEN t.Transaction_Type = 'Expense' THEN t.Amount ELSE 0 END), 2) AS Total_Expense_INR,
    ROUND(SUM(t.Amount), 2) AS Total_Volume_INR
FROM Transactions t
JOIN Payment_Method_Dimension p ON t.Payment_Method_ID = p.Payment_Method_ID
GROUP BY p.Payment_Method, p.Is_Digital
ORDER BY Transaction_Count DESC, Total_Volume_INR DESC;

-- 12. Monthly Income vs Expense Comparison
SELECT
    d.Month,
    d.Month_Name,
    ROUND(SUM(CASE WHEN t.Transaction_Type = 'Income' THEN t.Amount ELSE 0 END), 2) AS Monthly_Income_INR,
    ROUND(SUM(CASE WHEN t.Transaction_Type = 'Expense' THEN t.Amount ELSE 0 END), 2) AS Monthly_Expenses_INR,
    ROUND(
        SUM(CASE WHEN t.Transaction_Type = 'Income' THEN t.Amount ELSE 0 END) -
        SUM(CASE WHEN t.Transaction_Type = 'Expense' THEN t.Amount ELSE 0 END),
        2
    ) AS Net_Savings_INR,
    CASE
        WHEN SUM(CASE WHEN t.Transaction_Type = 'Income' THEN t.Amount ELSE 0 END) >=
             SUM(CASE WHEN t.Transaction_Type = 'Expense' THEN t.Amount ELSE 0 END)
        THEN 'Surplus'
        ELSE 'Deficit'
    END AS Cash_Flow_Status
FROM Transactions t
JOIN Date_Dimension d ON t.Date_Key = d.Date_Key
GROUP BY d.Month, d.Month_Name
ORDER BY d.Month;

-- 13. Average Monthly Expenses
WITH Monthly_Totals AS (
    SELECT
        d.Month,
        SUM(t.Amount) AS Monthly_Expense
    FROM Transactions t
    JOIN Date_Dimension d ON t.Date_Key = d.Date_Key
    WHERE t.Transaction_Type = 'Expense'
    GROUP BY d.Month
)
SELECT
    COUNT(*) AS Months_Count,
    ROUND(SUM(Monthly_Expense), 2) AS Total_Expenses_INR,
    ROUND(AVG(Monthly_Expense), 2) AS Average_Monthly_Expense_INR,
    ROUND(MIN(Monthly_Expense), 2) AS Min_Monthly_Expense_INR,
    ROUND(MAX(Monthly_Expense), 2) AS Max_Monthly_Expense_INR
FROM Monthly_Totals;

-- 14. Total Budget Remaining
WITH Total_Budget AS (
    SELECT SUM(Budget_Amount) AS Total_Planned_Budget_INR
    FROM Monthly_Budgets
),
Total_Budgeted_Expenses AS (
    SELECT SUM(t.Amount) AS Total_Actual_Expense_INR
    FROM Transactions t
    JOIN Category_Dimension c ON t.Category_ID = c.Category_ID
    WHERE t.Transaction_Type = 'Expense'
      AND c.Is_Budgeted = 1
)
SELECT
    ROUND(tb.Total_Planned_Budget_INR, 2) AS Total_Planned_Budget_INR,
    ROUND(te.Total_Actual_Expense_INR, 2) AS Total_Actual_Expense_INR,
    ROUND(tb.Total_Planned_Budget_INR - te.Total_Actual_Expense_INR, 2) AS Total_Budget_Remaining_INR,
    ROUND(te.Total_Actual_Expense_INR * 100.0 / tb.Total_Planned_Budget_INR, 2) AS Overall_Utilization_Pct
FROM Total_Budget tb
CROSS JOIN Total_Budgeted_Expenses te;
