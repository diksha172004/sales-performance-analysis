# Sales Performance Analysis | Excel + Power BI

An end-to-end data analyst project: messy raw data, cleaning, analysis in Excel, an interactive Power BI dashboard, testing, and business recommendations.

> **Note:** The dataset is synthetic (randomly generated) and was built for practice. Findings are illustrative, not real company data.

## Dashboard preview

![Dashboard overview](images/dashboard_overview.png)

*Filtered to the West region:*

![Dashboard West](images/dashboard_west.png)

## Business question

Where is the business gaining and losing margin, and what should it change to improve profit?

## Key numbers

| Metric | Value |
|---|---|
| Revenue | $144.93K |
| Profit | $38.13K |
| Profit margin | 26.31% |
| Orders | 300 |
| Average rating | 3.55 |
| Return rate | 12.67% |

## Key insights

- **West** has the lowest margin (about 18%), while the other regions are at about 29-30%.
- Margin falls as discounts rise: roughly 30% at 0-10% discount, down to about 15% at 20% or more.
- Orders rated **1-2 stars** are returned about 40% of the time, compared with about 5% for 3-5 stars.
- **Furniture** earns the most profit, and **Desk** is the top product by profit.

## Recommendations

- Cap discounts in the West region and track margin monthly.
- Investigate low-rated products to reduce returns.
- Review pricing and supplier cost for low-margin categories.

## Project workflow

1. **Raw data:** 312 order records with deliberate quality issues.
2. **Data cleaning (Excel):** 312 rows reduced to 300 clean orders, with every fix recorded in the Cleaning Log sheet.
3. **Analysis (Excel):** calculated columns, lookups and summary tables.
4. **Dashboard (Power BI):** data model, date table, DAX measures, KPI cards, slicers and 7 charts.
5. **Testing:** 20 test cases to check every number against Excel.
6. **Insights:** findings and recommendations (above).

### Data cleaning summary

| Issue | Rows | Fix |
|---|---|---|
| Duplicate orders | 12 | Removed |
| Misspelled or inconsistent region | 20 | Standardised |
| Inconsistent category text | 10 | Trimmed, Title Case |
| Dates stored as text | 10 | Converted to dates |
| Missing rating | 15 | Left blank, excluded from the average |
| Missing customer segment | 8 | Labelled "Unknown" |

## Testing

`dashboard_test_log.xlsx` holds 20 test cases covering KPI numbers, slicers, charts, formatting and edge cases. Testing found and fixed real problems during the build:

- A margin card showing 103.32 because it summed row-level percentages instead of using a measure
- Months sorted alphabetically instead of January to December
- A discount chart that used the raw discount column instead of discount bands

## Key DAX measures

```DAX
Total Revenue = SUM ( 'Clean Data'[Revenue] )
Total Profit  = SUM ( 'Clean Data'[Profit] )
Margin %      = DIVIDE ( [Total Profit], [Total Revenue] )
Orders        = DISTINCTCOUNT ( 'Clean Data'[Order ID] )
Avg Rating    = AVERAGE ( 'Clean Data'[Rating] )
Return Rate   = DIVIDE ( CALCULATE ( COUNTROWS ( 'Clean Data' ), 'Clean Data'[Returned] = "Yes" ), COUNTROWS ( 'Clean Data' ) )
```

## Repository structure

```
sales-performance-analysis/
|-- README.md
|-- data/
|   |-- sales_analyst.xlsx
|   `-- dashboard_test_log.xlsx
|-- powerbi/
|   `-- sales_dashboard.pbix
`-- images/
    |-- dashboard_overview.png
    `-- dashboard_west.png
```

- `sales_analyst.xlsx` contains the Raw Data, Cleaning Log, Clean Data, Product Master, Dashboard and Insights sheets.
- Open `sales_dashboard.pbix` with the free Power BI Desktop (Windows).

## Tools used

Excel (cleaning, formulas, summary tables) | Power BI (data model, DAX, dashboard) | Manual test cases

## Author

**Diksha Deve**
[LinkedIn](https://www.linkedin.com/in/diksha-deve-8036b7251/) | [GitHub](https://github.com/diksha172004)
