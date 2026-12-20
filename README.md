# Caspian Lane Retail: Sales Performance Analysis in Excel

Excel analysis of two years of sales for a fictional Azerbaijani electronics and home-goods retailer. It covers the full path from a messy point-of-sale export to a management dashboard and a short list of recommendations.

![Sales dashboard](screenshots/01_sales_dashboard.png)

| | |
|---|---|
| **Deliverable** | [`Caspian_Lane_Sales_Analysis.xlsx`](Caspian_Lane_Sales_Analysis.xlsx) (Excel 2021 / 2024 / Microsoft 365) |
| **Data** | 10,150 raw order lines → 9,986 clean, Jan 2024 – Dec 2025, **synthetic** (see [Dataset](#3-dataset)) |
| **Excel skills** | Power Query, Excel Tables, SUMIFS / COUNTIFS, XLOOKUP, INDEX-MATCH, dynamic arrays (LET, FILTER, UNIQUE, SORTBY), PivotTables, PivotCharts, slicers, GETPIVOTDATA, conditional formatting, data validation |
| **Headline** | 4.27M AZN net revenue, 20.4% gross margin, +10.6% revenue growth in 2025. Discounts above 20% wipe out the margin. |

---

## 1. Business problem

Caspian Lane sells electronics, home appliances, furniture, office supplies and sports goods. It sells through 12 cities and four channels: In-Store, Website, Mobile App and Marketplace. Management receives raw exports from the till and e-commerce systems. The exports have duplicates, five date formats, misspelled cities and inconsistent labels, so nobody trusts the totals.

Management wants to know three things:
- where revenue and profit come from;
- whether the heavy discounting pays off;
- where to focus next year.

## 2. Objectives

| # | Question | Answered in |
|---|---|---|
| 1 | Which products and categories drive revenue and profit? | Dashboard, Analysis §E–F |
| 2 | How do sales develop month to month and year over year? | Dashboard (trend, growth captions), Analysis §B |
| 3 | Which regions and cities perform best, and which are declining? | Dashboard, Analysis §C–D |
| 4 | How do discounts affect profitability? | Analysis §G |
| 5 | Which sales channels and payment methods matter most? | Dashboard, Analysis §H–I |
| 6 | Who are the most valuable customers, and how concentrated is revenue? | Analysis §J–K |
| 7 | What should management do? | Business Insights |

## 3. Dataset

**The data is synthetic.** It describes a fictional company and was generated with a fixed random seed, so every run gives the same file. Realistic behaviour was built in:
- seasonality (Novruz, Black Friday, New Year);
- a shift of customers toward the mobile app;
- discount levels that depend on the channel;
- a small group of frequent buyers;
- return rates that differ by category.

Then typical export errors were injected. The findings below are calculated from the data; none were typed in.

| Item | Value |
|---|---|
| Raw export ([`data/sales_dataset.csv`](data/sales_dataset.csv)) | 10,150 rows × 19 columns |
| Clean table ([`data/sales_dataset_clean.csv`](data/sales_dataset_clean.csv)) | 9,986 rows; 19 source + 15 calculated columns |
| Products | 44 SKUs, 5 categories, 14 subcategories ([`product_master.csv`](data/product_master.csv)) |
| Geography | 12 cities in 9 economic regions ([`city_reference.csv`](data/city_reference.csv)) |
| Customers | 2,600 in the base, 1,895 with at least one completed order |
| Order status | Completed, Returned, Cancelled |

**Problems found in the raw export** (each one is counted by a live formula on the *Data Quality* sheet):

| Problem | Rows | Example |
|---|---:|---|
| Duplicate orders: exact / differing only in spaces or case | 120 / 30 | same order exported twice |
| Dates stored as text, timestamps, year typos | 296 / 82 / 8 | `24/01/2024`, `Jan 3, 2024`, `2042-03-14` on order `ORD-2024-…` |
| City spelling, case, spaces, blanks | 599 | `Bakı`, `BAKU`, `" Baku"`, `Sumqayit` |
| Gender codes, invalid ages | 543 / 195 | `M`, `FEMALE`, `N/A`, `999` |
| Category / product names not matching the master list | 335 / 267 | `ELECTRONICS`, `audio  &  tv` |
| Discount on the wrong scale or blank | 30 / 55 | `15` instead of `0.15` |
| Zero or negative quantity | 14 | `0`, `-2` |
| Channel, payment and status labels | 416 / 254 / 247 | `Web Site`, `credit card`, `Canceled` |

## 4. Data cleaning

The *Raw Data* sheet is never edited. All cleaning happens in one Power Query query (`qCleanSales`, also saved as [`power-query/qCleanSales.m`](power-query/qCleanSales.m)), so the next export is cleaned with **Data → Refresh All**.

| Step | Rule |
|---|---|
| Text | Trim and collapse spaces; proper case with a fixed **en-US** culture |
| Standardise | City through a spelling map, region re-derived from city; mapping tables for channel, status, gender and payment |
| Types | Dates parsed from five text layouts, serial numbers and timestamps; year typos corrected from the year in the Order ID |
| Invalid values | Age outside 18–85 → blank; discount above 1 → divided by 100 |
| Recover before guessing | Missing name, gender, age or city taken from the **same customer's** other orders; missing price or cost from the product master |
| Label what cannot be recovered | `Unknown` (30 channels, 60 payment methods); blank discount → 0% (disclosed, slightly overstates revenue) |
| Remove | 14 rows with quantity ≤ 0, then 150 duplicates. Removing duplicates *after* standardising also catches the near-duplicates. |

**How the cleaning is checked:**
- **29 raw-vs-clean checks** on the *Data Quality* sheet; all PASS.
- The same rules rewritten as **ordinary Excel formulas** (TRIM, PROPER, XLOOKUP, MID-based date parsing) on 16 problem rows, matched to the Power Query output with XLOOKUP.

**Lesson learned: the locale bug.** On Azerbaijani regional settings, `Text.Lower("In-Store")` returns `ın-store` with a dotless ı. That silently turned 4,260 In-Store orders into `Unknown`. Comparing the clean data with the source caught it, and pinning the culture to en-US fixed it. The *Data Quality* sheet keeps a live demonstration.

## 5. Analytical methods

**KPI definitions** (the same in my SQL and Power BI projects, except for returns; see [How this project fits with the others](#how-this-project-fits-with-the-others)):

| KPI | Definition |
|---|---|
| Net revenue | quantity × unit price × (1 − discount), completed orders only (returned and cancelled orders are left out) |
| Gross profit | net revenue − quantity × unit cost |
| Gross margin | Σ gross profit ÷ Σ net revenue (never an average of row margins) |
| Average order value | net revenue ÷ completed orders |
| Average discount | Σ discount amount ÷ Σ gross sales (weighted) |
| Return rate / cancellation rate | returned / cancelled orders ÷ all orders in the segment. A share of orders, because this export records a return only as an order status. |

**Techniques:**
- **Growth:** year-over-year and month-over-month growth, plus seasonality shares.
- **Segments:** product, category, region, city, channel, payment method and age group.
- **Discounts:** the margin at each discount level, and a category × discount-band heat map.
- **Customers:** repeat rate, Pareto concentration (share of revenue from the top 10% and top 20% of customers), and frequency segments.

**Where it lives in the workbook:**

| Sheet | Purpose |
|---|---|
| README | How to use the file, KPI definitions, data dictionary |
| Sales Dashboard | 6 KPI cards with 2025-vs-2024 growth captions, 5 PivotCharts, Year toggle and Channel / Category / Region slicers |
| Business Insights | Executive summary, top 5 priorities, 9 findings with live check formulas |
| Analysis | Formula-based answers to every question. A drop-down switches all tables between Completed, Returned and Cancelled orders; a product scorecard profiles any SKU. |
| Data Quality | Quality KPIs, 29 checks, missing-value profile, formula cleaning workbench |
| Clean Data / Raw Data | `tblClean` (Power Query output plus calculated columns) / untouched source |
| Pivot Analysis | 8 PivotTables on one PivotCache: the engine behind the dashboard |
| Lookups | Product master, city → region, city spelling map |

## 6. Key findings

Completed orders, 2024–2025: **4.27M AZN** net revenue, **869K AZN** gross profit, **20.4%** margin, **9,115** orders, **468.66 AZN** average order value.

1. **Growth comes from more customers, not bigger baskets.** Revenue grew +10.6% and profit +15.0% in 2025. Active customers rose +20.4%, while average order value was flat (−0.2%).
2. **Electronics brings the revenue but dilutes the margin.** It is 44.8% of revenue at a 12.8% margin, against 20.4% overall. All 7 products below a 15% margin are electronic devices, including the 4 biggest SKUs.
3. **Discounts above 20% destroy profit.** Margin falls from 25.8% with no discount to 10.3% at 20%, 2.2% at 25% and −5.6% at 30%. Electronics sold at 21–30% off runs at −10.7%.
4. **The Mobile App is the growth channel; Marketplace is the weakest.** App revenue grew +129.3%. Marketplace has the lowest margin (15.1%) and the highest return rate (9.0% of orders).
5. **Sales are seasonal.** November–December bring 27.9% of annual revenue, but December's margin drops to 16.7% because of promotions. March (Novruz) is about 80% above February.
6. **Baku is half the business** (49.2% of revenue). Shirvan-Salyan (+41%) and Central Aran (+20%) are growing; Guba-Khachmaz (−12%), Shaki-Zagatala (−9%) and Nakhchivan (−8%) are declining.
7. **Revenue is concentrated in loyal customers.** The top 20% of customers generate 61.2% of revenue.
8. **Furniture is the best growth opportunity:** +25.8% growth at a 30.4% margin. It also has the highest return rate of any category (9.0% of orders).
9. **Installment cards carry the big-ticket sales:** 13.5% of orders but 29.4% of revenue. Cash on Delivery has the highest cancellation rate (8.5%).

## 7. Business recommendations

| Priority | Recommendation | Based on | KPI to track |
|---|---|---|---|
| 1 | Cap standard discounts at 20% (15% for Electronics); require approval above the cap. Test it on one channel first. | Findings 2–3 | Margin on orders with >20% discount |
| 2 | Protect Electronics margin: a margin floor on device promotions, supplier rebates, and an accessory attach target | Finding 2 | Electronics margin, attach rate |
| 3 | Move promotional budget from Marketplace to Mobile App offers; renegotiate Marketplace terms | Finding 4 | App revenue share, Marketplace margin and returns |
| 4 | Loyalty tier for the top 10% of customers, plus a second-purchase campaign for new ones | Findings 1, 7 | Repeat rate, revenue from top customers |
| 5 | Reduce Furniture returns and Cash-on-Delivery cancellations; plan stock and delivery for the Nov–Dec and March peaks | Findings 5, 8, 9 | Return rate, COD cancellation rate |

Applying the 20% cap to past orders would have added at most +21K AZN of gross profit. That figure is an **upper bound**: it assumes no customer would have walked away without the deeper discount. That is why recommendation 1 starts with a test.

## 8. Conclusion

The business is growing and profitable, but the growth relies on more customers rather than larger baskets. Too much margin is given away through deep discounts on low-margin electronics and through the Marketplace channel. The quickest profit lever is discount discipline. The best growth levers are the Mobile App, Furniture and the loyal customer base.

---

## How to review this project

- **Quick look:** the screenshots below.
- **Full review:** open the workbook in Excel 2021, 2024 or Microsoft 365. It opens on *Sales Dashboard*; click the Year toggle or a slicer. The *README* sheet explains every other sheet.
- **Without Excel:** the clean data is in [`data/sales_dataset_clean.csv`](data/sales_dataset_clean.csv).
- **Re-create the dataset:** `powershell -ExecutionPolicy Bypass -File scripts\01_generate_data.ps1` writes the same raw CSV and reference files into `data/` (fixed seed).

| | |
|---|---|
| ![Business insights](screenshots/02_business_insights.png) | ![Data quality checks](screenshots/03_data_quality_checks.png) |
| Business Insights | Data Quality checks |
| ![Formula workbench](screenshots/04_formula_cleaning_workbench.png) | ![Headline and monthly](screenshots/05_analysis_headline_monthly.png) |
| Formula cleaning workbench | Analysis: headline KPIs and monthly trend |
| ![Discount impact](screenshots/06_analysis_discount_impact.png) | ![Raw data](screenshots/07_raw_data.png) |
| Analysis: discount impact | Raw export (untouched) |

## Validation

- Every dashboard KPI and growth caption was recomputed independently from the clean CSV and matched to the cent. This was also tested with slicers applied (Mobile App + 2025, Baku).
- No formula errors on any sheet. 29 of 29 data-quality checks pass.
- The published data-generation script reproduces the raw CSV and reference files byte for byte.

## How this project was produced

AI assistance (Claude) was used to write the data-generation script, including the deliberately injected errors, and to automate parts of the workbook setup. The cleaning rules, KPI definitions, analysis and recommendations were reviewed and checked as described under *Validation*. The workbook contains only native Excel objects (Power Query, tables, formulas, PivotTables, slicers), and each one can be inspected in Excel.

## Limitations

- Synthetic data: the patterns are realistic, but no real company is described.
- This dataset is separate from the larger database in my SQL and Power BI projects: same fictional company, generated independently. The figures in the projects are not meant to match.
- Gross profit ignores delivery, marketplace commission and operating costs.
- Prices and unit costs are constant over the two years.
- Dynamic-array formulas need Excel 2021 or later. Google Sheets and LibreOffice will not show the Analysis and Data Quality sheets correctly.

## How this project fits with the others

This is one of three projects about the same fictional retailer, Caspian Lane. Each uses a different tool for a different job, so they are meant to be read together, not compared number by number.

| Project | Data | What it shows |
|---|---|---|
| [Excel sales analysis](https://github.com/ismayil-sh/excel-sales-analysis) **(this project)** | a messy export of 10,150 order lines, 2024–2025 | cleaning data with Power Query and formulas, PivotTables, an Excel dashboard |
| [Oracle SQL retail analysis](https://github.com/ismayil-sh/oracle-sql-retail-analysis) | a 13-table operational database, 2023–2025 (about 40,000 orders) | database design, data-quality checks in SQL, 31 business questions answered with queries |
| [Power BI retail performance](https://github.com/ismayil-sh/power-bi-retail-performance) | the same Oracle database, through reporting views | a star-schema model, DAX measures, an interactive report with store targets |

The Excel dataset was generated separately from the database and is smaller, so its totals differ from the other two. The SQL and Power BI projects use the same database, and the Power BI figures were checked against SQL value by value.

**Shared definitions.** All three projects calculate net revenue, gross profit, gross margin, average order value and average discount in the same way, and the Excel and SQL projects also define cancellation rate the same way (cancelled orders ÷ all orders). Returns are the one difference, because the two data sources record them differently:

| | Excel | SQL and Power BI |
|---|---|---|
| What the data records | the whole order gets the status "Returned" | the returned items, with the refund amount |
| Effect on net revenue | returned orders are left out | the sale stays in revenue; refunds are reported separately |
| Return rate | returned orders ÷ all orders | refunds ÷ net revenue |

## Repository structure

```
excel-sales-analysis/
├── Caspian_Lane_Sales_Analysis.xlsx   the workbook
├── data/                              raw export, clean table, product master, city reference and spelling map
├── power-query/qCleanSales.m          Power Query cleaning script (also embedded in the workbook)
├── scripts/                           seeded generator for the synthetic dataset
└── screenshots/
```

*Ismayil Mammadli · Junior Data Analyst candidate, MBA Business Analytics (UNEC)*
