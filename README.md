# E-commerce Sales Analysis (Excel)

An end-to-end Excel analysis of 150 online orders, covering data cleaning, KPI analysis, PivotTable reporting, and an interactive dashboard with slicers.

## Dashboard Preview

![E-commerce Sales Dashboard](images_dashboard.png)

## Business Questions

- How does revenue change month by month, and when are the peaks and dips?
- Which products generate the most revenue?
- Which product categories contribute the most to revenue?
- How much order value does not become realised revenue, and which order statuses account for it?
- Which payment methods do customers use most, and how do order outcomes differ by payment method?
- How do the headline KPIs change by year, payment method and category?

## Dataset

Synthetic practice dataset of 150 orders placed between 7 January 2024 and 28 December 2025.

- **Order lines:** 450 (451 in the raw file; one duplicate removed)
- **Customers:** 34
- **Products:** 36 product IDs, 35 distinct product names
- **Raw input:** `sales_data.csv` (13 columns, loaded through Power Query before manual cleaning)
- **Related files:** `orders.csv`, `order_items.csv`, `products.csv`
- **Analysis workbook:** `ecommerce_sales_analysis.xlsx`
- **Calculated columns added in Excel:** `gross_sales`, `net_sales`, `order_count`

## Data Cleaning Log

| Issue | Rows affected | Action performed | Why |
|---|---|---|---|
| Trailing space in `order_status` (`Cancelled `) | 21 rows | Find & Replace: `Cancelled ` → `Cancelled` | A PivotTable treats the two spellings as separate statuses. |
| Trailing spaces in `category` (`Electronics `, `Fashion `) | 27 rows (15 Electronics, 12 Fashion) | Find & Replace in column J: `Electronics ` → `Electronics`, `Fashion ` → `Fashion` | Prevented the same category from appearing as separate groups in PivotTables. |
| "Unkown" spelling | 15 cells in `shipping_city`, 15 in `shipping_state`, 12 in `category` (raw-file counts) | Find & Replace: `Unkown` → `Unknown` in columns F, G and J | Corrected inconsistent spelling in location and category labels. |
| Blank `discount_rate` | 1 row: order 76 (Sunscreen SPF 50) | Typed `0` into the blank cell | The true discount was unknown, and the order was Cancelled. |
| Invalid `discount_rate` of 1.2 | 3 rows: orders 47, 94 and 141 (all Delivered) | Find & Replace: `1.2` → `0`, with Match entire cell contents. | A 120% discount is impossible, and the intended value was unknown. |
| Suspected duplicate row on order 4 | 1 row removed; table reduced from 451 to 450 rows | Deleted the second identical Noise Cancelling Headphones row (Delete → Table Rows). | The other 149 orders have exactly 3 lines each. Removing the row reduced gross sales by ₹11,998 and units by 2. |
| Zero quantity on order 77 | 1 row | Left unchanged | The true quantity is unknown, and the row adds zero net sales and zero units. |
| Wireless Mouse under two product IDs (1001 and 1035) | 25 sales rows; 2 product records | Left unchanged; analysis by `product_name` combines both IDs | Both IDs have identical attributes in `products.csv`, so they are treated as the same product for analysis. This gives 35 distinct products from 36 IDs. |
| Travel Pillow (ID 1034) missing category | 12 sales rows; 1 product record | Kept as `Unknown`. | The category is NULL in `products.csv` and cannot be recovered from the available data. |
| Trailing space in `payment_method` (`UPI `) | 60 rows in the raw file | Find & Replace in column E: `UPI ` → `UPI` | Prevented UPI from appearing as two separate payment methods. |

Earlier cleaning, done before this log was kept, covered inconsistent capitalisation in `order_status` and `category`, the spelling fixes "Stationary" → "Stationery" and "Sports and Fitness" → "Sports & Fitness", missing shipping city and state values, and state-name standardisation (for example UP → Uttar Pradesh).

### Calculated Columns Added

- **`gross_sales`:** `=[@quantity]*[@[unit_price]]` — Calculates sales before discount.
- **`net_sales`:** `=[@quantity]*[@unit_price]*(1-[@discount_rate])` — Calculates sales after discount.
- **`order_count`:** `=1/COUNTIFS([order_id],[@order_id])` — Assigns a fractional count to each order line so each order totals 1 in PivotTables.

## KPI Definitions

| KPI | Definition | Value |
|---|---|---|
| Realised Net Sales | Net sales from Delivered and Shipped orders only | ₹10,42,254.70 |
| Total Order Value | Net sales across all orders, regardless of status | ₹15,45,287.75 |
| Success Rate | Delivered and Shipped orders divided by total orders (104 of 150) | 69.33% |
| Failed Order Rate | Cancelled and Returned orders divided by total orders (24 of 150) | 16.00% |
| Avg Order Value (Realised) | Realised Net Sales divided by Delivered and Shipped orders | ₹10,022 |

### Notes

- **Counting orders:** The `order_count` column assigns each order line a fraction so that all lines belonging to one order add up to 1. This allows PivotTables to count orders correctly when slicers are used.
- **The two Average Order Values:** The dashboard uses realised net sales divided by successful orders. The `business_analysis` sheet also contains Gross Average Order Value: ₹10,449.85, calculated using gross sales across all 150 orders.
- **Repeat customers:** Not used as a KPI. Customers average 4.41 orders each, and none placed fewer than 4, so a repeat-customer rate would be 100% and would not distinguish customers.
- **How the cards update:** The cards read from a KPI PivotTable on `business_analysis` using `GETPIVOTDATA`, so they respond to the Year, Payment Method and Category slicers.

## Key Findings

### Order outcomes

- **About two-thirds of order value became realised sales.** In this dataset, Realised Net Sales (Delivered and Shipped orders only) were ₹10,42,254.70 out of ₹15,45,287.75 in total order value (67.45%).
- **Cancelled and Returned orders accounted for ₹2,65,964.90 (17.21%) of total order value.** Another ₹2,37,068.15 (15.34%) remained in Processing, so this value had not become realised sales.

### Sales trend

- **Sales were roughly flat year over year.** Comparing January–November, realised sales increased by 1.7% in 2025 versus the same months in 2024, while units sold declined by 5.3%.
- **Revenue per unit increased by about 7.4%.** It rose from ₹1,293.06 in Jan–Nov 2024 to ₹1,388.83 in Jan–Nov 2025, helping maintain similar sales despite fewer units sold.
- **November 2025 was the strongest month in the Realised view at ₹76,729.35, while July 2025 was the lowest at ₹11,304.05.** December 2025 had six orders worth ₹58,692.95, all in Processing, so they do not appear in the realised-sales trend.

### Products and categories

- **The top five products generated ₹4,48,646 in realised sales (43.05%).** Running Shoes led with ₹1,11,960, followed by Smartwatch Lite at ₹97,972.
- **The top three categories contributed 72.31% of realised sales.** Electronics led at 40.60%, followed by Fashion at 16.90% and Home & Kitchen at 14.81%.
- **Travel Pillow sold the most units in the Realised view (44) but generated only ₹30,756 in realised sales (2.95%).** It ranked 11th by realised revenue among the 35 distinct product names.

### Payment methods

- **UPI accounted for 73.32% of total order value (₹11,32,927.75).** It was the most-used payment method by both order value and units in this dataset.
- **Cash on delivery accounted for ₹2,61,409.40 (16.92% of total order value) and had no Delivered or Shipped orders in this dataset.** Processing accounted for 85% of its order value, with the remaining value in Cancelled and Returned orders.

### Customers

- **The 34 customers averaged 4.41 orders each.** The lowest customer order count was 4, so a repeat-customer rate would be 100% in this dataset.
- **The top five customers contributed 23.38% of realised sales, compared with 43.05% from the top five products.** Realised sales were therefore more concentrated among the leading products than among the leading customers.

## Limitations

- **Synthetic and limited dataset:** The analysis uses 150 orders from 34 customers. Every order contains exactly three line items, so the dataset may not reflect the variety and complexity of real-world sales. Monthly results can also fluctuate significantly because of the small sample size.

- **Data-cleaning judgement calls:** Some values could not be confirmed from the available data. Invalid and blank discount rates were set to zero, a suspected duplicate row was removed, zero quantity was retained, and two Wireless Mouse product IDs were grouped by product name. Travel Pillow's missing category remains Unknown. These decisions affect how the data is grouped and calculated.

- **Processing orders excluded from realised sales:** Realised Net Sales includes only Delivered and Shipped orders. Processing orders are excluded, although some date back to 2024 and most Cash on delivery order value is in Processing. The reason for these statuses is not available, so the realised figures may understate the value that could eventually become sales.

- **Incomplete December 2025 realised view:** Six December orders worth ₹58,692.95 were still Processing. As a result, December does not appear in the realised-sales trend, and the available data does not provide a complete picture of that month's sales outcomes.

- **Different revenue and AOV definitions:** Gross Sales, Total Order Value and Realised Net Sales measure different things. The workbook also contains Gross Average Order Value and Realised Average Order Value, which use different sales amounts and order populations. Comparing these figures without considering their definitions can lead to incorrect conclusions.

- **Slicer and reporting limitations:** The written findings remain fixed when dashboard slicers change. KPI cards update through the PivotTable, but rates can become approximate under the Category slicer because fractional `order_count` values are distributed across categories. This was observed when the Fashion filter produced 16.33333333 total orders.

- **Power Query refresh restriction:** The workbook's query loads the original `sales_data.csv`, while manual cleaning was performed after loading. Refreshing the query would reload the raw data and could undo the manual changes, affecting the analysis. The workbook should not be refreshed.

- **Excel version requirement:** The KPI worksheet uses `UNIQUE` and `FILTER`, which require Excel 365 or a compatible version. Older Excel versions may not calculate these formulas correctly.

- **Profitability not analysed:** Although `products.csv` includes a cost price column, profit and margin were not analysed. The project focuses on sales and order performance rather than product profitability.

## Tools and Skills

### Tools

- **Microsoft Excel:** Excel Tables, structured references, calculated columns, formulas (`SUMIFS`, `COUNTIFS`, `UNIQUE`, `FILTER`, `IFERROR`, `GETPIVOTDATA`), PivotTables, PivotCharts, slicers and dashboard formatting.
- **Power Query:** Used to load the raw `sales_data.csv` file into Excel.
- **VS Code:** Used to write and edit the project README.
- **GitHub Desktop:** Used for repository version control.
- **Markdown:** Used for project documentation.

### Skills Demonstrated

- **Data cleaning and validation:** Corrected inconsistent text, handled missing values and documented each cleaning decision, including rows left unchanged.
- **Data analysis:** Used formulas and PivotTables to analyse sales, order status, products, categories and payment methods.
- **KPI development:** Defined and calculated realised net sales, total order value, success rate, failed order rate and realised average order value.
- **Data reconciliation:** Compared PivotTable totals with KPI calculations (for example, ₹10,42,254.70 realised net sales).
- **Dashboard development:** Built an interactive Excel dashboard using PivotCharts and slicers.
- **Documentation:** Recorded cleaning decisions, KPI definitions, key findings and project limitations in a GitHub README.

## Repository Files

- `README.md`: Project documentation covering the analysis, cleaning process, KPI definitions, findings and limitations.
- `ecommerce_sales_analysis.xlsx`: Main analysis workbook containing cleaned data, the KPI sheet, six analysis sheets and the interactive dashboard.
- `sales_data.csv`: Raw combined sales data (451 lines before cleaning), loaded into Excel through Power Query.
- `orders.csv`: Source order data.
- `order_items.csv`: Source order line-item data, including order IDs, product IDs and quantities.
- `products.csv`: Source product data, including product details and cost prices.
- `images_dashboard.png`: Screenshot of the Excel sales dashboard.
- `.gitignore`: Excludes temporary Excel files, backup workbooks and the customer contact file.
- `.gitattributes`: Git settings file.

### How to Use the Workbook

Open `ecommerce_sales_analysis.xlsx` and start with the `dashboard` sheet to explore the interactive report. Do not refresh the data connection, as refreshing reloads the raw CSV and can undo the manual cleaning.

### Excluded File

The customer contact file was not included because it contains names, email addresses and phone numbers and was not used in the analysis.