// P12 Power Query templates for the existing cleaned project CSV files.
// Create a text parameter named ProjectFolderPath in Power Query first.
// Example value: C:\Users\tanvi\Desktop\hcl project
//
// Create one blank query for each section below, name it as shown, and paste
// only that section's let...in expression into its Advanced Editor.

// Query: FactTransactions
let
    Source = Csv.Document(
        File.Contents(ProjectFolderPath & "\data\processed\cleaned_transactions.csv"),
        [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]
    ),
    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    TypedColumns = Table.TransformColumnTypes(
        PromotedHeaders,
        {
            {"Transaction_ID", type text},
            {"Date", type date},
            {"Transaction_Type", type text},
            {"Category", type text},
            {"Amount", Currency.Type},
            {"Payment_Method", type text},
            {"Account_Type", type text},
            {"Description", type text}
        },
        "en-US"
    ),
    AddMonthStart = Table.AddColumn(
        TypedColumns,
        "MonthStart",
        each Date.StartOfMonth([Date]),
        type date
    )
in
    AddMonthStart

// Query: FactBudgets
let
    Source = Csv.Document(
        File.Contents(ProjectFolderPath & "\data\processed\cleaned_monthly_budgets.csv"),
        [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]
    ),
    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    TypedColumns = Table.TransformColumnTypes(
        PromotedHeaders,
        {
            {"Budget_ID", type text},
            {"Month", type text},
            {"Category", type text},
            {"Budget_Amount", Currency.Type}
        },
        "en-US"
    ),
    AddMonthStart = Table.AddColumn(
        TypedColumns,
        "MonthStart",
        each Date.FromText([Month] & "-01", [Format = "yyyy-MM-dd", Culture = "en-US"]),
        type date
    )
in
    AddMonthStart

// Query: DimDate
let
    FirstDate = List.Min(FactTransactions[Date]),
    LastDate = List.Max(FactTransactions[Date]),
    DateValues = List.Dates(
        FirstDate,
        Duration.Days(LastDate - FirstDate) + 1,
        #duration(1, 0, 0, 0)
    ),
    AsTable = Table.FromList(DateValues, Splitter.SplitByNothing(), {"Date"}),
    AddYear = Table.AddColumn(AsTable, "Year", each Date.Year([Date]), Int64.Type),
    AddQuarter = Table.AddColumn(
        AddYear,
        "Quarter",
        each "Q" & Number.ToText(Date.QuarterOfYear([Date])),
        type text
    ),
    AddMonthStart = Table.AddColumn(
        AddQuarter,
        "MonthStart",
        each Date.StartOfMonth([Date]),
        type date
    ),
    AddMonthNumber = Table.AddColumn(
        AddMonthStart,
        "MonthNumber",
        each Date.Month([Date]),
        Int64.Type
    ),
    AddMonthName = Table.AddColumn(
        AddMonthNumber,
        "MonthName",
        each Date.ToText([Date], "MMMM", "en-US"),
        type text
    ),
    AddYearMonth = Table.AddColumn(
        AddMonthName,
        "YearMonth",
        each Date.ToText([Date], "yyyy-MM", "en-US"),
        type text
    ),
    AddDayOfWeek = Table.AddColumn(
        AddYearMonth,
        "DayOfWeek",
        each Date.ToText([Date], "dddd", "en-US"),
        type text
    )
in
    AddDayOfWeek

// Query: DimMonth
let
    TransactionMonths = Table.SelectColumns(FactTransactions, {"MonthStart"}),
    BudgetMonths = Table.SelectColumns(FactBudgets, {"MonthStart"}),
    CombinedMonths = Table.Combine({TransactionMonths, BudgetMonths}),
    UniqueMonths = Table.Distinct(CombinedMonths),
    SortedMonths = Table.Sort(UniqueMonths, {{"MonthStart", Order.Ascending}}),
    AddYear = Table.AddColumn(
        SortedMonths,
        "Year",
        each Date.Year([MonthStart]),
        Int64.Type
    ),
    AddMonthNumber = Table.AddColumn(
        AddYear,
        "MonthNumber",
        each Date.Month([MonthStart]),
        Int64.Type
    ),
    AddMonthLabel = Table.AddColumn(
        AddMonthNumber,
        "MonthLabel",
        each Date.ToText([MonthStart], "MMM yyyy", "en-US"),
        type text
    )
in
    AddMonthLabel

// Query: DimCategory
let
    Values = List.Distinct(
        List.Combine({FactTransactions[Category], FactBudgets[Category]})
    ),
    AsTable = Table.FromList(Values, Splitter.SplitByNothing(), {"Category"}),
    SortedCategories = Table.Sort(AsTable, {{"Category", Order.Ascending}}),
    TypedColumns = Table.TransformColumnTypes(SortedCategories, {{"Category", type text}})
in
    TypedColumns

// Query: DimAccount
let
    Values = List.Sort(List.Distinct(FactTransactions[Account_Type])),
    AsTable = Table.FromList(Values, Splitter.SplitByNothing(), {"Account_Type"}),
    TypedColumns = Table.TransformColumnTypes(AsTable, {{"Account_Type", type text}})
in
    TypedColumns

// Query: DimPaymentMethod
let
    Values = List.Sort(List.Distinct(FactTransactions[Payment_Method])),
    AsTable = Table.FromList(Values, Splitter.SplitByNothing(), {"Payment_Method"}),
    TypedColumns = Table.TransformColumnTypes(AsTable, {{"Payment_Method", type text}})
in
    TypedColumns

// Query: DimTransactionType
let
    Values = List.Sort(List.Distinct(FactTransactions[Transaction_Type])),
    AsTable = Table.FromList(Values, Splitter.SplitByNothing(), {"Transaction_Type"}),
    TypedColumns = Table.TransformColumnTypes(AsTable, {{"Transaction_Type", type text}})
in
    TypedColumns
