# Olist E-Commerce Sales and Delivery Dashboard (Excel)

An end-to-end analysis of Brazilian e-commerce orders built in Excel: data import and cleaning with Power Query, a data model with DAX measures, and an interactive dashboard with slicers.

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

Excel 2021, Power Query, Data Model (PivotTables from the Data Model), DAX measures, PivotCharts, slicers.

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

## Key findings

1. **Growth comes from order volume, not basket value.** Revenue from January to August 2018 was R$7.22M, up 141% from R$2.99M in the same months of 2017. Orders grew 140% (52,783 vs 21,998) while the average order value stayed near R$136.
2. **Peak in November 2017.** Revenue reached R$987,765 with 7,289 orders, 63% more orders than October. This is consistent with a Black Friday effect, but that was not tested. Since January 2018 monthly revenue has plateaued between about R$830k and R$980k.
3. **Revenue is spread across many categories.** The top 3 categories (health_beauty, watches_gifts, bed_bath_table) make up 25.9% of revenue and the top 10 make up 62.4%. No single category exceeds 9.3%.
4. **Revenue is geographically concentrated.** São Paulo (SP) contributes 38.3% of revenue and 42.0% of orders, and the top 3 states (SP, RJ, MG) contribute 63.4%. The average order value in SP (R$125) is below the national R$137.
5. **Delivery delays spike in specific months.** The late rate is mostly 3% to 5% in 2017, then jumps in November 2017 (12.4%), February 2018 (14.1%), and March 2018 (19.0%). March 2018 had about the same order volume as January 2018 (7,003 vs 7,069 orders) but 19.0% vs 5.7% late, so volume alone does not explain the spike.
6. **Delays differ by region.** Rio de Janeiro, the second-largest market (R$1.76M), has 12.1% late orders, compared with 4.5% in SP, 4.6% in MG, and 4.0% in PR. All nine northeastern states are above the national 6.8% (9.3% to 21.4%). States with fewer than 100 orders (AC, AP, RR) were not interpreted.

## Limitations

- Only delivered orders are analyzed, so recent months may look better than reality because orders still in transit are missing.
- Revenue excludes freight. The state is the customer's location.
- The data shows where and when delays happen, not why. Possible causes (carrier, distance, how estimated dates are set) cannot be identified from these tables.
- The 3 months of 2016 (0.3% of revenue) are excluded from the trend charts because volumes are tiny.
- Similar categories (for example the several furniture categories) were not merged, to stay faithful to the source labels.

## Next steps

- Rebuild the dashboard in Power BI with a star-schema model and DAX time intelligence.
- Link delivery delays to review scores using the reviews table.
- Compare delays by seller and region to look for causes.

## Files

```
olist-analisis.xlsx      Workbook (Power Query, Data Model, Pivot sheet, Dashboard sheet)
images/dashboard.png     Dashboard screenshot
README.md
```

To refresh the workbook, download the Olist CSV files from Kaggle, keep them in the folder the queries point to, and use Data > Refresh All.

---

[Khaerun Nisa'Tri Safaati] | [www.linkedin.com/in/khaerun-nisa-ts] | [https://github.com/khanists]
