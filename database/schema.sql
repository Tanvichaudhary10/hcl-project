-- ============================================================================
-- Personal Expense Tracker and Budget Dashboard
-- Phase 7: SQLite Analytical Star-Schema Database Design
-- Note: Schema definition only (datasets are NOT loaded in Phase 7).
-- ============================================================================

PRAGMA foreign_keys = ON;

-- ----------------------------------------------------------------------------
-- 1. Dimension Tables
-- ----------------------------------------------------------------------------

-- Calendar date dimension supporting daily, monthly, and quarterly analysis
CREATE TABLE IF NOT EXISTS Date_Dimension (
    Date_Key      INTEGER PRIMARY KEY,                          -- Surrogate key in YYYYMMDD format (e.g., 20250101)
    Full_Date     TEXT    NOT NULL UNIQUE,                      -- ISO-8601 date string (YYYY-MM-DD)
    Year          INTEGER NOT NULL CHECK (Year >= 2000),
    Quarter       INTEGER NOT NULL CHECK (Quarter BETWEEN 1 AND 4),
    Month         TEXT    NOT NULL CHECK (length(Month) = 7 AND substr(Month, 5, 1) = '-'), -- YYYY-MM
    Month_Number  INTEGER NOT NULL CHECK (Month_Number BETWEEN 1 AND 12),
    Month_Name    TEXT    NOT NULL,
    Day_of_Month  INTEGER NOT NULL CHECK (Day_of_Month BETWEEN 1 AND 31),
    Day_Name      TEXT    NOT NULL,
    Is_Weekend    INTEGER NOT NULL CHECK (Is_Weekend IN (0, 1))
);

-- Standardized category dimension for Income and Expense grouping
CREATE TABLE IF NOT EXISTS Category_Dimension (
    Category_ID    INTEGER PRIMARY KEY AUTOINCREMENT,
    Category       TEXT    NOT NULL UNIQUE,
    Category_Group TEXT    NOT NULL CHECK (Category_Group IN ('Income', 'Expense', 'Both')),
    Is_Budgeted    INTEGER NOT NULL CHECK (Is_Budgeted IN (0, 1))
);

-- Account dimension representing financial accounts/wallets
CREATE TABLE IF NOT EXISTS Account_Dimension (
    Account_ID       INTEGER PRIMARY KEY AUTOINCREMENT,
    Account_Type     TEXT    NOT NULL UNIQUE,                   -- Savings Account, Cash Wallet, Credit Card
    Account_Category TEXT    NOT NULL CHECK (Account_Category IN ('Bank', 'Cash', 'Credit'))
);

-- Payment method dimension representing payment channels
CREATE TABLE IF NOT EXISTS Payment_Method_Dimension (
    Payment_Method_ID INTEGER PRIMARY KEY AUTOINCREMENT,
    Payment_Method    TEXT    NOT NULL UNIQUE,                  -- Cash, UPI, Debit Card, Credit Card, Net Banking
    Is_Digital        INTEGER NOT NULL CHECK (Is_Digital IN (0, 1))
);

-- ----------------------------------------------------------------------------
-- 2. Fact Tables
-- ----------------------------------------------------------------------------

-- Core financial transaction fact table (amounts in INR ₹)
CREATE TABLE IF NOT EXISTS Transactions (
    Transaction_ID    TEXT    PRIMARY KEY,
    Date_Key          INTEGER NOT NULL,
    Category_ID       INTEGER NOT NULL,
    Account_ID        INTEGER NOT NULL,
    Payment_Method_ID INTEGER NOT NULL,
    Transaction_Type  TEXT    NOT NULL CHECK (Transaction_Type IN ('Income', 'Expense')),
    Amount            REAL    NOT NULL CHECK (Amount > 0),
    Description       TEXT    NOT NULL,
    FOREIGN KEY (Date_Key)          REFERENCES Date_Dimension(Date_Key)
        ON UPDATE CASCADE ON DELETE RESTRICT,
    FOREIGN KEY (Category_ID)       REFERENCES Category_Dimension(Category_ID)
        ON UPDATE CASCADE ON DELETE RESTRICT,
    FOREIGN KEY (Account_ID)        REFERENCES Account_Dimension(Account_ID)
        ON UPDATE CASCADE ON DELETE RESTRICT,
    FOREIGN KEY (Payment_Method_ID) REFERENCES Payment_Method_Dimension(Payment_Method_ID)
        ON UPDATE CASCADE ON DELETE RESTRICT
);

-- Monthly budget target fact table by expense category (amounts in INR ₹)
CREATE TABLE IF NOT EXISTS Monthly_Budgets (
    Budget_ID      TEXT    PRIMARY KEY,
    Month          TEXT    NOT NULL CHECK (length(Month) = 7 AND substr(Month, 5, 1) = '-'),
    Month_Date_Key INTEGER NOT NULL,                            -- References 1st day of Month in Date_Dimension
    Category_ID    INTEGER NOT NULL,
    Budget_Amount  REAL    NOT NULL CHECK (Budget_Amount > 0),
    UNIQUE (Month, Category_ID),
    FOREIGN KEY (Month_Date_Key) REFERENCES Date_Dimension(Date_Key)
        ON UPDATE CASCADE ON DELETE RESTRICT,
    FOREIGN KEY (Category_ID)    REFERENCES Category_Dimension(Category_ID)
        ON UPDATE CASCADE ON DELETE RESTRICT
);

-- ----------------------------------------------------------------------------
-- 3. Analytical Indexes
-- ----------------------------------------------------------------------------

CREATE INDEX IF NOT EXISTS idx_date_month              ON Date_Dimension(Month);
CREATE INDEX IF NOT EXISTS idx_txn_date_key            ON Transactions(Date_Key);
CREATE INDEX IF NOT EXISTS idx_txn_category_id         ON Transactions(Category_ID);
CREATE INDEX IF NOT EXISTS idx_txn_account_id          ON Transactions(Account_ID);
CREATE INDEX IF NOT EXISTS idx_txn_payment_method_id   ON Transactions(Payment_Method_ID);
CREATE INDEX IF NOT EXISTS idx_txn_type                ON Transactions(Transaction_Type);
CREATE INDEX IF NOT EXISTS idx_budget_month            ON Monthly_Budgets(Month);
CREATE INDEX IF NOT EXISTS idx_budget_category_id      ON Monthly_Budgets(Category_ID);
