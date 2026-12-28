# Sales & Profitability Analysis | Power BI

**Created by Joyal Jose**

A 4-page interactive Power BI report that analyses **300 orders (Jan 2024 – Dec 2025)** across 4 regions, 11 cities, 4 salespeople and 3 product categories. It tracks sales, profit and margin, and shows where the business earns money and where it does not.

**Tools:** Power BI | DAX | Power Query | Microsoft Excel

**Headline numbers:** 35.24M total sales | 6.24M total profit | 4,572 units sold | 300 orders | 17.72% profit margin

![Executive dashboard](screenshots/04_page4_executive_dashboard.png)

---

## 1. Objective

Answer four business questions:
1. How much are we selling and earning overall, and is it growing?
2. Which categories, products, regions, cities and salespeople drive sales and profit?
3. Where is profit weak even when sales are strong?
4. Does discounting change profit?

## 2. Tools used

| Tool | Used for |
|---|---|
| Microsoft Excel | Source data (`ASSIGNMENT.xlsx`, sheet `Sheet2`) |
| Power BI Desktop | Data loading, modelling, DAX, dashboard design |
| Power Query | Loading the sheet, promoting headers, setting data types |
| DAX | KPI measures (5 measures, listed below) |

## 3. Dataset

- **File:** `data/sales_data.csv` (a CSV export of the `Sheet2` table used in the report; the original source is `ASSIGNMENT.xlsx`). Import steps for both are in section 4.
- **Size:** 300 rows, 18 columns, one row per order line
- **Period:** 3 Jan 2024 to 31 Dec 2025
- **Quality checks:** 0 missing values, 0 duplicate Order IDs

| Column | Type | Description |
|---|---|---|
| ID | Whole number | Row number |
| Order ID | Text | Unique order reference (ORD1001 …) |
| Order Date | Date | Date of the order |
| Customer ID / Customer Name | Text | Customer reference and name |
| Product ID / Product Name | Text | Product reference and name (48 products) |
| Category | Text | Technology, Furniture, Office Supplies |
| Sub-Category | Text | Computers, Phones, Tablets, Accessories, Monitors, Printers, Storage, Chairs, Paper |
| Region | Text | North, West, South, East |
| City | Text | 11 cities |
| Salesperson | Text | Amit, Neha, Raj, Sneha |
| Qty | Whole number | Units ordered |
| Unit Price | Whole number | Price per unit |
| Cost | Whole number | Cost per unit |
| Discount | Decimal | 0%, 5% or 10% |
| Sales | Decimal | Sales value of the order |
| Profit | Decimal | Profit on the order |

## 4. Data import and preparation (Power Query)

The report was built from an Excel workbook. The same table is saved in this repo as a CSV, so the import can be repeated either way.

### 4.1 Import from Excel (how the report was built)

1. Power BI Desktop → **Home → Get data → Excel workbook**.
2. Select `ASSIGNMENT.xlsx` and tick the sheet **Sheet2**.
3. Click **Transform Data** to open Power Query.
4. Promote the first row to headers and set the data types (see the table below).
5. **Home → Close & Apply** to load the table into the model.

Power Query (M) steps generated for this import:

```m
let
    Source = Excel.Workbook(File.Contents("<path>\ASSIGNMENT.xlsx"), null, true),
    Sheet2_Sheet = Source{[Item="Sheet2",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Sheet2_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{
        {"ID", Int64.Type}, {"Order ID", type text}, {"Order Date", type date},
        {"Customer ID", type text}, {"Customer Name", type text},
        {"Product ID", type text}, {"Product Name", type text},
        {"Category", type text}, {"Sub-Category", type text},
        {"Region", type text}, {"City", type text}, {"Salesperson", type text},
        {"Qty", Int64.Type}, {"Unit Price", Int64.Type}, {"Cost", Int64.Type},
        {"Discount", type number}, {"Sales", type number}, {"Profit", type number}})
in
    #"Changed Type"
```

### 4.2 Import from the CSV in this repo

1. **Home → Get data → Text/CSV**, then select `data/sales_data.csv`.
2. In the preview, check the delimiter is **Comma** and the file origin is **UTF-8**, then click **Transform Data**.
3. Promote the first row to headers if it is not already, and set the same data types as in the table below.
4. **Home → Close & Apply**.
5. Rename the table to `Sheet2` so the DAX measures in section 5 work as written.

Equivalent Power Query (M) steps:

```m
let
    Source = Csv.Document(File.Contents("<path>\data\sales_data.csv"),
        [Delimiter=",", Columns=18, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{
        {"ID", Int64.Type}, {"Order ID", type text}, {"Order Date", type date},
        {"Customer ID", type text}, {"Customer Name", type text},
        {"Product ID", type text}, {"Product Name", type text},
        {"Category", type text}, {"Sub-Category", type text},
        {"Region", type text}, {"City", type text}, {"Salesperson", type text},
        {"Qty", Int64.Type}, {"Unit Price", Int64.Type}, {"Cost", Int64.Type},
        {"Discount", type number}, {"Sales", type number}, {"Profit", type number}})
in
    #"Changed Type"
```

### 4.3 Data types applied

| Column | Type |
|---|---|
| ID, Qty, Unit Price, Cost | Whole number |
| Order Date | Date |
| Discount, Sales, Profit | Decimal number |
| Order ID, Customer ID, Customer Name, Product ID, Product Name, Category, Sub-Category, Region, City, Salesperson | Text |

### 4.4 Checks after import

| Check | Expected |
|---|---|
| Rows / columns | 300 / 18 |
| Missing values | 0 |
| Duplicate Order IDs | 0 |
| Date range | 3 Jan 2024 to 31 Dec 2025 |
| Sum of Sales | 35,235,732.50 |
| Sum of Profit | 6,243,812.50 |
| Sum of Qty | 4,572 |

No custom columns were added, so all analysis uses the source values.

## 5. DAX measures

All five measures live in the `Sheet2` table.

```DAX
Total Sales         = SUM(Sheet2[Sales])

Total Profit        = SUM(Sheet2[Profit])

Total Quantity Sold = SUM(Sheet2[Qty])

Unique Orders       = DISTINCTCOUNT(Sheet2[Order ID])

Profit Margin       = DIVIDE([Total Profit], [Total Sales], 0)
```

| Measure | What it does | Result |
|---|---|---|
| Total Sales | Adds up the Sales column | 35.24M |
| Total Profit | Adds up the Profit column | 6.24M |
| Total Quantity Sold | Adds up units ordered | 4,572 (shows as 4.57K on the card) |
| Unique Orders | Counts distinct Order IDs | 300 |
| Profit Margin | Profit divided by Sales; `DIVIDE` returns 0 instead of an error if Sales is 0. Formatted as a percentage | 17.72% |

**Why measures and not columns:** measures recalculate with every slicer, so the cards always match the filters you choose. Profit Margin is built from the other two measures, so one change updates everything.

## 6. Workings and checks

Each KPI was checked against the raw data outside Power BI.

| Check | Working | Result |
|---|---|---|
| Total Sales | Sum of Sales over 300 rows | 35,235,732.50 |
| Total Profit | Sum of Profit over 300 rows | 6,243,812.50 |
| Profit Margin | 6,243,812.50 ÷ 35,235,732.50 | 0.1772 = 17.72% |
| Units sold | Sum of Qty | 4,572 |
| Orders | Distinct Order IDs | 300 (no duplicates) |
| Technology share of sales | 26,039,255 ÷ 35,235,732.50 | 73.9% |
| Technology share of profit | 3,836,785 ÷ 6,243,812.50 | 61.4% |
| Technology margin | 3,836,785 ÷ 26,039,255 | 14.7% |
| Furniture margin | 1,339,715 ÷ 6,102,725 | 22.0% |
| Office Supplies margin | 1,067,312.50 ÷ 3,093,752.50 | 34.5% |

### A mistake I found and fixed
My first version stored Total Sales, Total Profit, Quantity and Orders as **calculated columns**. A column that sums the whole table repeats one value on all 300 rows, so a card that summed it multiplied the total by 300 (for example 35.24M × 300 = 10.57bn). I deleted those columns and rebuilt them as the DAX measures above, and the cards now match the raw data.

## 7. Dashboard pages

| Page | Contents | Screenshot |
|---|---|---|
| Page 1 | Profit and sales by product, sales and profit by salesperson, sales by sub-category, profit by discount, quantity by sales | `01_page1_products_salespeople_discount.png` |
| Page 2 | Sales by city, sales and profit by region, sales vs profit by product (scatter) | `02_page2_city_region_scatter.png` |
| Page 3 | Monthly sales and profit trend, sales and profit by category, sales by region, sales by product | `03_page3_trends_category_region.png` |
| Page 4 | Executive dashboard: 5 KPI cards, monthly chart, category donut, region chart, product chart, salesperson chart, category and sub-category matrix, and slicers for Order Date, Region, Category, Sub-Category, Salesperson and City | `04_page4_executive_dashboard.png` |

![Page 1](screenshots/01_page1_products_salespeople_discount.png)
![Page 2](screenshots/02_page2_city_region_scatter.png)
![Page 3](screenshots/03_page3_trends_category_region.png)

## 8. Key insights

1. **Technology drives the business but earns the least per sale.** It is 73.9% of sales and 61.4% of profit, with a 14.7% margin, against 22.0% for Furniture and 34.5% for Office Supplies.
2. **The biggest sellers are not the most profitable.** Gaming Laptop has the highest sales (2.31M) but only 148.5K profit (about 6.4% margin). Smartphone Pro earns more profit (332.5K) from lower sales (2.12M).
3. **Computers are the weakest sub-category on margin** at 9.6%, despite the highest sales (6.98M). Accessories (34.3%) and Paper (33.6%) have the strongest margins.
4. **Sales are growing and peak in December.** 2025 sales (23.78M) increased by approximately 107.5% compared with 2024 (11.46M), based on rounded annual totals. December is the highest month at 4.98M, more than double April's 2.05M.
5. **North is the biggest region (11.23M) with the lowest margin of all four regions (15.9%).** East is the smallest (5.36M) but has the highest margin (19.1%).
6. **Delhi is the top city** (7.58M), almost double the next city, Ahmedabad (3.82M).
7. **Salespeople perform closely.** Neha has the highest sales (9.03M) and Sneha the highest profit (1.69M); the gap between first and last in profit is about 15%.

### Discount analysis

The report includes a profit-by-discount visual to compare orders at 0%, 5% and 10% discounts. The documented results do not establish whether higher discounts increase or decrease profit; compare margins and order volumes across discount groups before drawing a conclusion.

## 9. Recommendations

- Review Technology pricing and discounts, particularly laptops and computers, where margin is lowest. Compare profit margins by discount level before changing discount policies.
- Promote high-margin lines (Accessories, Paper, Storage) alongside high-volume Technology orders.
- Prepare stock and staffing for the Q4 peak, especially December.
- Investigate why North earns a lower margin than East and South.

## 10. Limitations

- 300 orders over 2 years is a small sample, so findings are indicative rather than conclusive.
- Discount has only three values (0%, 5%, 10%), so the discount chart is limited.
- Profit values are taken from the source file as given; they were not recalculated in Power BI.

## 11. How to open

1. Install [Power BI Desktop](https://powerbi.microsoft.com/desktop/) (free, Windows).
2. Download `sales_profit_dashboard.pbix` and open it in Power BI Desktop.
3. If Power BI shows a data-source error, go to Home → Transform data → Data source settings and point it to `data/sales_data.csv` or your copy of the original Excel file. If you switch to the CSV, follow section 4.2 so the table is named `Sheet2`.

## 12. Repository structure

```
powerbi-sales-profit-dashboard/
├── README.md
├── sales_profit_dashboard.pbix
├── data/
│   └── sales_data.csv
└── screenshots/
    ├── 01_page1_products_salespeople_discount.png
    ├── 02_page2_city_region_scatter.png
    ├── 03_page3_trends_category_region.png
    └── 04_page4_executive_dashboard.png
```
