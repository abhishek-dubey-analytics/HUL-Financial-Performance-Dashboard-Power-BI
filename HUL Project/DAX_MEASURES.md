# DAX Measures Reference

Complete reference for all 41 measures in the ` Measures` table, organized by display folder. All measures verified against source data.

---

## 01 Income Statement

```dax
Total Revenue = CALCULATE(SUM('Income Statement'[Value]), 'Income Statement'[Metric] = "Revenue")
-- Format: ₹ #,##,##0

Total Expenses = CALCULATE(SUM('Income Statement'[Value]), 'Income Statement'[Metric] = "Expenses")
-- Format: ₹ #,##,##0

EBITDA = CALCULATE(SUM('Income Statement'[Value]), 'Income Statement'[Metric] = "EBITDA")
-- Format: ₹ #,##,##0

EBITDA Margin % = DIVIDE([EBITDA], [Total Revenue])
-- Format: 0.0%

Operating Income (EBIT) = CALCULATE(SUM('Income Statement'[Value]), 'Income Statement'[Metric] = "Operating Income")
-- Format: ₹ #,##,##0

Operating Margin % = DIVIDE([Operating Income (EBIT)], [Total Revenue])
-- Format: 0.0%

Net Income (PAT) = CALCULATE(SUM('Income Statement'[Value]), 'Income Statement'[Metric] = "Net Income")
-- Format: ₹ #,##,##0

Net Profit Margin % = DIVIDE([Net Income (PAT)], [Total Revenue])
-- Format: 0.0%

Selling Expenses = CALCULATE(SUM('Income Statement'[Value]), 'Income Statement'[Metric] = "Selling Expenses")
-- Format: ₹ #,##,##0

Depreciation = CALCULATE(SUM('Income Statement'[Value]), 'Income Statement'[Metric] = "Depreciation")
-- Format: ₹ #,##,##0

Interest Income = CALCULATE(SUM('Income Statement'[Value]), 'Income Statement'[Metric] = "Interest Income")
-- Format: ₹ #,##,##0

Tax Paid = CALCULATE(SUM('Income Statement'[Value]), 'Income Statement'[Metric] = "Tax Paid")
-- Format: ₹ #,##,##0

Effective Tax Rate % = DIVIDE([Tax Paid], [Net Income (PAT)] + [Tax Paid])
-- Format: 0.0%

Dividend Paid = CALCULATE(SUM('Income Statement'[Value]), 'Income Statement'[Metric] = "Dividend Paid")
-- Format: ₹ #,##,##0

Dividend Payout % = DIVIDE([Dividend Paid], [Net Income (PAT)])
-- Format: 0.0%
```

## 02 Balance Sheet

```dax
Total Assets = CALCULATE(SUM('Balance Sheet'[Value]), 'Balance Sheet'[Metric] = "Total Assets")
-- Format: ₹ #,##,##0

Total Equity = CALCULATE(SUM('Balance Sheet'[Value]), 'Balance Sheet'[Metric] = "Total Equity")
-- Format: ₹ #,##,##0

Total Debt = CALCULATE(SUM('Balance Sheet'[Value]), 'Balance Sheet'[Metric] = "Total Debt")
-- Format: ₹ #,##,##0

Cash & Equivalents = CALCULATE(SUM('Balance Sheet'[Value]), 'Balance Sheet'[Metric] = "Cash")
-- Format: ₹ #,##,##0

Current Assets = CALCULATE(SUM('Balance Sheet'[Value]), 'Balance Sheet'[Metric] = "Current Assets")
-- Format: ₹ #,##,##0

Current Liabilities = CALCULATE(SUM('Balance Sheet'[Value]), 'Balance Sheet'[Metric] = "Current Liabilities")
-- Format: ₹ #,##,##0

Current Ratio = DIVIDE([Current Assets], [Current Liabilities])
-- Format: 0.00

Fixed Assets = CALCULATE(SUM('Balance Sheet'[Value]), 'Balance Sheet'[Metric] = "Fixed Assets")
-- Format: ₹ #,##,##0

Inventory = CALCULATE(SUM('Balance Sheet'[Value]), 'Balance Sheet'[Metric] = "Inventory")
-- Format: ₹ #,##,##0

Receivables = CALCULATE(SUM('Balance Sheet'[Value]), 'Balance Sheet'[Metric] = "Receivables")
-- Format: ₹ #,##,##0

Retained Earnings = CALCULATE(SUM('Balance Sheet'[Value]), 'Balance Sheet'[Metric] = "Retained Earnings")
-- Format: ₹ #,##,##0

Long Term Debt = CALCULATE(SUM('Balance Sheet'[Value]), 'Balance Sheet'[Metric] = "Long Term Debt")
-- Format: ₹ #,##,##0

Short Term Debt = CALCULATE(SUM('Balance Sheet'[Value]), 'Balance Sheet'[Metric] = "Short Term Debt")
-- Format: ₹ #,##,##0

Debt to Equity = DIVIDE([Total Debt], [Total Equity])
-- Format: 0.00

ROE % = DIVIDE([Net Income (PAT)], [Total Equity])
-- Format: 0.0%

ROA % = DIVIDE([Net Income (PAT)], [Total Assets])
-- Format: 0.0%

ROIC % = DIVIDE([Net Income (PAT)], [Total Equity] + [Total Debt])
-- Format: 0.0%

BS Snapshot Value =
VAR SelMetric = SELECTEDVALUE('Metric Selector'[Metric])
VAR RawValue =
    SWITCH(
        TRUE(),
        SelMetric = "Total Assets", [Total Assets],
        SelMetric = "Total Equity", [Total Equity],
        SelMetric = "Total Debt", [Total Debt],
        SelMetric = "Current Ratio", [Current Ratio],
        SelMetric = "Debt to Equity", [Debt to Equity],
        SelMetric = "ROE %", [ROE %],
        SelMetric = "ROA %", [ROA %],
        SelMetric = "ROIC %", [ROIC %]
    )
VAR IsCurrency = SelMetric IN {"Total Assets", "Total Equity", "Total Debt"}
VAR IsPercent = SelMetric IN {"ROE %", "ROA %", "ROIC %"}
VAR n = ROUND(RawValue, 0)
VAR s = FORMAT(n, "0")
VAR L = LEN(s)
VAR IndianGrouped =
    SWITCH(
        TRUE(),
        L <= 3, s,
        L = 4, LEFT(s,1) & "," & RIGHT(s,3),
        L = 5, LEFT(s,2) & "," & RIGHT(s,3),
        L = 6, LEFT(s,1) & "," & MID(s,2,2) & "," & RIGHT(s,3),
        L = 7, LEFT(s,2) & "," & MID(s,3,2) & "," & RIGHT(s,3),
        L = 8, LEFT(s,1) & "," & MID(s,2,2) & "," & MID(s,4,2) & "," & RIGHT(s,3),
        s
    )
RETURN
    SWITCH(
        TRUE(),
        IsCurrency, "₹ " & IndianGrouped,
        IsPercent, FORMAT(RawValue, "0.0%"),
        FORMAT(RawValue, "0.00")
    )
-- Returns formatted text; paired with the disconnected 'Metric Selector' table
-- to build a compact financial-statement-style matrix (metrics as rows, years as columns)
-- without relying on Power BI's implicit Values-axis swap.
```

## 03 Segment & Profitability

```dax
Segment Revenue = SUM(Segment[Revenue Segment])
-- Format: ₹ #,##,##0

Segment Profit = SUM(Segment[Profit Total])
-- Format: ₹ #,##,##0

Segment EBIT Margin % = DIVIDE([Segment Profit], [Segment Revenue])
-- Format: 0.0%

Segment Revenue Share % = DIVIDE([Segment Revenue], [Total Revenue])
-- Format: 0.0%

Best Performing Segment =
VAR t = TOPN(1, VALUES(Segment[Segment]), [Segment Profit], DESC)
RETURN CONCATENATEX(t, Segment[Segment])
-- Returns the segment name with the highest profit in current filter context
```

## 04 Growth & YoY

```dax
Revenue YoY % =
VAR CurYearNum = SELECTEDVALUE(DimYear[YearNumber])
VAR PriorYear = "FY" & (CurYearNum - 1)
VAR PriorRev = CALCULATE([Total Revenue], DimYear[Year] = PriorYear)
RETURN DIVIDE([Total Revenue] - PriorRev, PriorRev)
-- Format: 0.0%

Net Income YoY % =
VAR CurYearNum = SELECTEDVALUE(DimYear[YearNumber])
VAR PriorYear = "FY" & (CurYearNum - 1)
VAR PriorNI = CALCULATE([Net Income (PAT)], DimYear[Year] = PriorYear)
RETURN DIVIDE([Net Income (PAT)] - PriorNI, PriorNI)
-- Format: 0.0%

EBITDA YoY % =
VAR CurYearNum = SELECTEDVALUE(DimYear[YearNumber])
VAR PriorYear = "FY" & (CurYearNum - 1)
VAR PriorEBITDA = CALCULATE([EBITDA], DimYear[Year] = PriorYear)
RETURN DIVIDE([EBITDA] - PriorEBITDA, PriorEBITDA)
-- Format: 0.0%
```

---

## Supporting Calculated Table

```dax
'Metric Selector' =
DATATABLE(
    "Metric", STRING,
    "SortOrder", INTEGER,
    {
        {"Total Assets", 1}, {"Total Equity", 2}, {"Total Debt", 3},
        {"Current Ratio", 4}, {"Debt to Equity", 5},
        {"ROE %", 6}, {"ROA %", 7}, {"ROIC %", 8}
    }
)
-- Disconnected table (no relationship to the model) used purely to drive
-- the BS Snapshot Value switching measure for the metric-selector matrix pattern.
```
