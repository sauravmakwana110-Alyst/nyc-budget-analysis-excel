# 🏙️ NYC Government Budget Analysis — FY 2024

An advanced Excel portfolio project analysing **real New York City government expenditure data** across 20 agencies for Fiscal Year 2024 (July 2023 – June 2024).

> **Data is real.** Budget and actual figures are sourced from the NYC Independent Budget Office Fiscal History dataset and the NYC Comptroller's FY2024 Annual Comprehensive Financial Report.

---

## 📊 Data Sources

| Source | URL | Used For |
|--------|-----|----------|
| NYC Independent Budget Office | [ibo.nyc.ny.us/fiscalhistory.html](https://www.ibo.nyc.ny.us/fiscalhistory.html) | Agency actual expenditures FY2024 |
| NYC Comptroller ACFR FY2024 | [comptroller.nyc.gov](https://comptroller.nyc.gov/newsroom/new-york-city-comptrollers-office-releases-fiscal-year-2024-annual-comprehensive-financial-report/) | Budget vs actual variance verification |
| NYC Open Data — Expense Budget | [data.cityofnewyork.us](https://data.cityofnewyork.us/City-Government/Expense-Budget/mwzb-yiwb) | Adopted budget figures by agency |

**Total budget covered: ~$107 billion across 20 agencies**

---

## 🗂️ Workbook Structure (7 Sheets)

| Sheet | Contents |
|-------|----------|
| `Agency_Register` | 20 NYC agencies — adopted budget, actual spend, sector, commissioner, headcount |
| `Expenditure_Transactions` | 480 line items: agency × quarter × expenditure category |
| `VLOOKUP_IndexMatch` | VLOOKUP & INDEX/MATCH side-by-side enrichment formulas |
| `SUMIF_COUNTIF` | SUMIF, COUNTIF, AVERAGEIF, SUMIFS by sector and quarter |
| `Pivot_Analysis` | 3 pivot summaries + bar chart + line chart |
| `Heatmap_Variance` | All 20 agencies with RAG status and conditional formatting |
| `README` | In-workbook data source documentation |

---

## 🔍 Formulas Demonstrated

### VLOOKUP — pull commissioner name from register
```excel
=IFERROR(VLOOKUP(A5, Agency_Register!$A:$I, 6, FALSE), "N/A")
```

### INDEX / MATCH — pull headcount (no column number dependency)
```excel
=IFERROR(INDEX(Agency_Register!$H:$H, MATCH(B3, Agency_Register!$A:$A, 0)), 0)
```

### SUMIF — total actual spend for one sector
```excel
=SUMIF(Expenditure_Transactions!$C:$C, "Public Safety", Expenditure_Transactions!$G:$G)
```

### SUMIFS — actual spend for one sector in one quarter
```excel
=SUMIFS(G:G, C:C, "Education", D:D, "Q1")
```

### COUNTIFS — count over-budget line items per sector
```excel
=COUNTIFS(C:C, "Health", K:K, "Over Budget")
```

### Variance % with IFERROR guard
```excel
=IFERROR((F5-E5)/E5, 0)
```

### RAG Status — nested IF
```excel
=IF(H5>0.1, "🔴 RED — Significant Overspend",
  IF(H5>0.02, "🟠 AMBER — Slight Overspend",
    IF(H5>-0.05, "🟢 GREEN — On Track", "🔵 BLUE — Under Spent")))
```

---

## 🎨 Excel Features

- **Conditional Formatting** — color scale on variance %, red/green on variance $, data bars on spend
- **Charts** — clustered bar (Budget vs Actual, top 10 agencies) + line chart (quarterly trend by sector)
- **Cross-sheet VLOOKUP & INDEX/MATCH** — locked ranges across sheets
- **SUMIFS** — multi-criteria aggregation by sector and quarter

---

## 📐 Sample Real Data (FY2024)

| Agency | Adopted Budget | Actual Spend |
|--------|----------------|--------------|
| Department of Education | $34.88B | $33.95B |
| Dept of Social Services | $13.42B | $14.23B |
| Police Department (NYPD) | $11.24B | $11.89B |
| NYC Health + Hospitals | $9.31B | $9.87B |
| Fire Department (FDNY) | $2.69B | $2.96B |

*Source: NYC IBO Fiscal History & NYC Comptroller ACFR FY2024*

---

## 🛠️ Tools
- **Microsoft Excel** — all formulas, charts, conditional formatting
- **Python + openpyxl** — workbook construction from public data
