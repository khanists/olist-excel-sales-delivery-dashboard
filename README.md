# Olist E-Commerce Sales and Delivery Dashboard (Excel)

An end-to-end analysis of Brazilian e-commerce orders built in Excel: data import and cleaning with Power Query, a data model with DAX measures, an interactive dashboard with slicers, and a regional analysis built with classic Excel formulas.

![Dashboard](images/dashboard.png)

## Business questions

1. How have revenue and order volume developed over time, and what is driving growth?
2. Which product categories and states generate the most revenue?
3. How reliable is delivery, and where and when do late deliveries concentrate?

## Data

- **Source:** [Brazilian E-Commerce Public Dataset by Olist](https://www.kaggle.com/datasets/olistbr/brazilian-ecommerce) (Kaggle). The CSV files are not included in this repository.
- **Tables used:** orders, order items, customers, products, and the product category translation table.
- **Period:** September 2016 to August 2018 (delivered orders).
- **Currency:** Brazilian real (R$). Revenue means item price only and excludes freight.

## Tools

Excel 2021, Power Query, Data Model (PivotTables from the Data Model), DAX measures, PivotCharts, slicers. For the regional analysis: XLOOKUP, VLOOKUP, INDEX + MATCH, IFERROR, SUMIF, SUMIFS, COUNTIF, RANK, IF with AND, Data Validation, and Conditional Formatting.

## Data preparation

| Step | What was done | Result |
|---|---|---|
| Import | Loaded 5 CSV files with Power Query. Set the workbook locale to English (US) so decimals parse correctly (otherwise prices were inflated 100 times) | Correct types: IDs as text, dates as date/time, amounts as decimal |
| Merge | Started from the order items table (one row per item sold) and left-joined orders, customers, products, and category translations | 112,650 rows, identical to the items table, so the joins created no duplicate rows |
| Feature engineering | Added `Bulan` (year-month), `Selisih_Hari` (actual minus estimated delivery date, in days), `Status_Kirim` (on time or late), and `Kategori` (English category, or "unknown") | Late = delivered after the estimated date |
| Duplicates | Checked `order_id` + `order_item_id` and full-row duplicates | None found |
| Missing values | 2,454 rows (2.2%) have no delivery date, mostly orders that are not delivered (shipped, invoiced, processing, canceled, and so on). Only 8 delivered rows lack a date | Left as blank and excluded from delay calculations |
| Missing categories | 1,603 rows (1.4%, about 1.3% of revenue) have no category | Labeled "unknown" |
| Category names | One category missing from the translation table was translated manually (`portable_kitchen_food_preparers`). `pc_gamer` was kept as is. Typos from the source data were kept (for example `costruction_tools_garden`) | Documented here |
| Logic validation | No price at or below 0, no negative freight, no delivery date earlier than the purchase date | Passed |
| Outliers | Price: mean R$120.65 vs median R$74.99 (right-skewed), maximum R$6,735 (housewares, about 1.1% of that category's revenue). Delay over 30 days: 369 item rows (about 0.3%), maximum 188 days | Kept: values are valid and do not distort totals |
| Filter | Kept only `order_status = delivered` for analysis. 7 canceled rows that had a delivery date were excluded by this filter | 110,197 item rows, 96,478 orders |

Mean and median price above were computed on the full 112,650 rows before the delivered filter; the mean for delivered orders is about R$120, so the conclusion is the same.

## Dashboard

**KPIs (all delivered orders):** total revenue R$13,221,498, 96,478 orders, R$137 average per order, 6.8% of orders late.

**DAX measures**

```
Total Revenue    = SUM(olist_delivered[price])
Order Count      = DISTINCTCOUNT(olist_delivered[order_id])
Avg per Order    = DIVIDE([Total Revenue], [Order Count])
Late Orders      = CALCULATE(DISTINCTCOUNT(olist_delivered[order_id]), olist_delivered[Status_Kirim] = "Terlambat")
Late %           = DIVIDE([Late Orders], CALCULATE(DISTINCTCOUNT(olist_delivered[order_id]),
                     olist_delivered[Status_Kirim] = "Tepat Waktu" || olist_delivered[Status_Kirim] = "Terlambat"))
```

The measure labels in the workbook are in Indonesian. `Terlambat` means late and `Tepat Waktu` means on time.

**Components:** four KPI cards, slicers for customer state and category, monthly revenue trend, monthly late-delivery rate, top 10 categories, and top 10 states. The two top 10 charts are intentionally disconnected from the slicer on their own field, because a slicer and a Top 10 filter on the same field override each other.

## Regional analysis (classic Excel formulas)

The main pipeline uses Power Query and DAX because the data has more than 110,000 rows. For the regional layer, the state-level summary (27 rows) was copied as values into a separate sheet (`Wilayah`) and analyzed with classic formulas.

| Task | Formulas used |
|---|---|
| Map each state to one of five Brazilian regions | `XLOOKUP`, `VLOOKUP`, and `INDEX` + `MATCH` side by side, with an `IF` + `AND` check that all three agree (27 of 27 match) |
| Handle states missing from the mapping | `IFERROR` returns "Belum terpetakan" (not mapped) instead of `#N/A` |
| Aggregate by region | `SUMIF`, `COUNTIF`, `SUMIFS` (revenue, orders, late orders, states per region, orders in states above 1,000) |
| Late rate and ranking | Division with the evaluated-order base, `RANK` by revenue |
| Flag states and regions | `IF` with `AND` for priority regions (late rate above the national 6.8% and at least 1,000 orders) and a three-level state flag |
| Quick lookup tool | Data Validation drop-down of the 27 states feeding `XLOOKUP` and `SUMIF` |
| Visual cues | Conditional Formatting (color scales and text rules) |

The region grouping follows the five official Brazilian regions. It is a manual grouping, not a column in the Olist data.

| Region | Revenue | Orders | Late rate |
|---|---|---|---|
| Southeast (SP, RJ, MG, ES) | R$8.65M | 66,200 | 6.1% |
| South (RS, PR, SC) | R$1.90M | 13,814 | 5.9% |
| Northeast (9 states) | R$1.50M | 9,044 | 12.7% |
| Central-West (DF, GO, MT, MS) | R$0.85M | 5,624 | 6.5% |
| North (7 states) | R$0.33M | 1,796 | 8.6% |

State flags: of the 27 states, 6 have a late rate above the national average with at least 1,000 orders, 9 are above average but with smaller volume, 3 have fewer than 100 orders (not interpreted), and 9 are normal.

![Regional analysis](images/wilayah.png)

### Which tool for which job

| Classic formula | What was used instead in the main dashboard | Why |
|---|---|---|
| VLOOKUP / XLOOKUP | Power Query merge (left outer join) | Joins 5 tables of 100K+ rows without slow lookup formulas |
| SUMIFS / COUNTIFS / AVERAGEIFS | PivotTables and DAX (`SUM`, `DISTINCTCOUNT`, `CALCULATE`) | Aggregates quickly and responds to slicers |
| IF / IFS | Power Query custom columns | Applied once at load time, not on every row at calculation time |

## Key findings

1. **Growth comes from order volume, not basket value.** Revenue from January to August 2018 was R$7.22M, up 141% from R$2.99M in the same months of 2017. Orders grew 140% (52,783 vs 21,998) while the average order value stayed near R$136.
2. **Peak in November 2017.** Revenue reached R$987,765 with 7,289 orders, 63% more orders than October. This is consistent with a Black Friday effect, but that was not tested. Since January 2018 monthly revenue has plateaued between about R$830k and R$980k.
3. **Revenue is spread across many categories.** The top 3 categories (health_beauty, watches_gifts, bed_bath_table) make up 25.9% of revenue and the top 10 make up 62.4%. No single category exceeds 9.3%.
4. **Revenue is geographically concentrated.** São Paulo (SP) contributes 38.3% of revenue and 42.0% of orders, and the top 3 states (SP, RJ, MG) contribute 63.4%. The average order value in SP (R$125) is below the national R$137.
5. **Delivery delays spike in specific months.** The late rate is mostly 3% to 5% in 2017, then jumps in November 2017 (12.4%), February 2018 (14.1%), and March 2018 (19.0%). March 2018 had about the same order volume as January 2018 (7,003 vs 7,069 orders) but 19.0% vs 5.7% late, so volume alone does not explain the spike.
6. **Delays differ by region.** The Northeast has 12.7% late orders, almost twice the national 6.8%. It holds about 9.4% of orders but about 17.6% of all late orders (1,150 of 6,534). The North is also above average (8.6%) but on small volume.
7. **Regional averages hide state differences.** The Southeast looks normal overall (6.1%), but it combines Rio de Janeiro (12.1%) and Espírito Santo (10.7%) with São Paulo (4.5%) and Minas Gerais (4.6%). The Southeast accounts for about 62% of all late orders mainly because of its volume.
8. **Rio de Janeiro matters most among the high-delay states.** It is the second-largest market (R$1.76M and 12,350 orders) with a late rate more than 2.5 times that of São Paulo. States with fewer than 100 orders (AC, AP, RR) were not interpreted.

## Limitations

- Only delivered orders are analyzed, so recent months may look better than reality because orders still in transit are missing.
- Revenue excludes freight. The state is the customer's location.
- The data shows where and when delays happen, not why. Possible causes (carrier, distance, how estimated dates are set) cannot be identified from these tables.
- The 3 months of 2016 (0.3% of revenue) are excluded from the trend charts because volumes are tiny.
- Similar categories (for example the several furniture categories) were not merged, to stay faithful to the source labels.
- The five-region grouping is manual, and regional rates can hide differences between states.

## Next steps

- Rebuild the dashboard in Power BI with a star-schema model and DAX time intelligence.
- Link delivery delays to review scores using the reviews table.
- Compare delays by seller and region to look for causes.

## Files

```
olist-analisis.xlsx      Workbook (Power Query, Data Model, Pivot, Wilayah and Dashboard sheets)
images/dashboard.png     Dashboard screenshot
images/wilayah.png       Regional analysis screenshot
README.md
```

To refresh the workbook, download the Olist CSV files from Kaggle, keep them in the folder the queries point to, and use Data > Refresh All.

---

Khaerun Nisa'Tri Safaati | [LinkedIn](https://www.linkedin.com/in/khaerun-nisa-ts) | [GitHub](https://github.com/khanists)
