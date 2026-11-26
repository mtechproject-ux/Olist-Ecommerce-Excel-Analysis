# Olist E-Commerce Sales & Operations Analysis
### Exploratory Data Analysis and KPI Dashboard | Microsoft Excel

![Microsoft Excel](https://img.shields.io/badge/Tool-Microsoft%20Excel-217346?style=flat&logo=microsoft-excel&logoColor=white)
![Project](https://img.shields.io/badge/Project-Data%20Analytics-blue?style=flat)
![Orders](https://img.shields.io/badge/Orders-99%2C441-success?style=flat)
![Period](https://img.shields.io/badge/Period-2016--2018-orange?style=flat)

---

## Project Overview

This project analyzes the **Brazilian E-Commerce Public Dataset by Olist (2016–2018)** using **Microsoft Excel**. The goal is to explore sales value, order trends, customer geography, payment behavior, delivery performance, and customer reviews, then summarize the findings in an Excel dashboard.

The uploaded workbook contains **8 source data tables** and **99,441 orders**, supported by calculated columns, formula-based KPIs, Pivot Table analysis, and PivotCharts. The workbook is organized into source-data worksheets and three analysis/reporting worksheets: `KPI_Summary`, `Pivot_Analysis`, and `Dashboard`.

## Dashboard Preview

![Olist E-Commerce Performance Dashboard](dashboard_preview.png)

> Add `dashboard_preview.png` to the repository root. If you do not include a separate dashboard screenshot, remove the image line above.

## KPI Snapshot

| KPI | Workbook Result |
|---|---:|
| Total Revenue* | **R$15,843,553.24** |
| Total Orders | **99,441** |
| Delivered Orders (order status) | **96,478** |
| Delivery Rate | **97.02%** |
| On-Time Deliveries | **88,649** |
| Late Deliveries | **7,827** |
| Average Delivery Time | **12.09 days** |
| Average Review Score | **4.09 / 5.00** |
| Review Records | **99,224** |

\*The workbook calculates `Total Revenue` as the sum of `Total_Value`, where `Total_Value = price + freight_value`. Therefore, this KPI includes freight charges as well as item prices.

---

## Workbook Structure

The workbook contains **11 worksheets**: 8 source-data worksheets and 3 analysis/reporting worksheets.

### Source Data

| Worksheet | Excel Table | Data Rows | Description |
|---|---|---:|---|
| `Orders` | `tbl_Orders` | 99,441 | Order IDs, customer IDs, order status, purchase/approval/delivery timestamps, estimated delivery dates, and calculated delivery fields. |
| `Customers` | `tbl_Customers` | 99,441 | Customer IDs, unique customer IDs, ZIP code prefixes, cities, and states. |
| `Order_Items` | `tbl_Order_Items` | 112,650 | Order item details, product and seller IDs, item prices, freight values, and calculated total values. |
| `Payments` | `tbl_Payments` | 103,886 | Payment type, installment count, and payment value for each payment record. |
| `Reviews` | `tbl_Reviews` | 99,224 | Review scores, review comments, and review timestamps. |
| `Products` | `tbl_Products` | 32,951 | Product categories, product text lengths, photo counts, and product dimensions/weight. |
| `Sellers` | `tbl_Sellers` | 3,095 | Seller IDs and seller ZIP code, city, and state details. |
| `Category_Translation` | `tbl_Category_Translation` | 71 | Portuguese-to-English product category mapping. |

### Analysis & Reporting Worksheets

| Worksheet | Purpose |
|---|---|
| `KPI_Summary` | Formula-based business KPIs and payment-type transaction/value summaries. |
| `Pivot_Analysis` | Pivot Table summaries for yearly order counts, customer records by state, and review-score distribution. |
| `Dashboard` | Executive dashboard with four KPI cards and four PivotCharts. |

> **Scope note:** The uploaded workbook contains the 8 source tables listed above. It does not contain a separate Geolocation worksheet/table; geolocation analysis is therefore not included in this workbook.

---

## Tools & Excel Techniques

### 1. Data Preparation

- Organized the source datasets as structured Excel Tables with named table references.
- Stored customer and seller ZIP code prefixes as text to preserve their values.
- Used Excel date/time values for order and delivery timestamps.
- Added calculated fields to support delivery and order-value analysis.

### 2. Lookup & Calculated Columns

**Product category translation — `XLOOKUP`**

The `Product_category_name_english` column in `tbl_Products` uses `XLOOKUP` to match Portuguese category names against `tbl_Category_Translation`. The formula returns `Others/Unknown` when a category is not found.

**Delivery days — `IF` and `INT`**

```excel
=IF([@[order_delivered_customer_date]]="","",INT([@[order_delivered_customer_date]]-[@[order_purchase_timestamp]]))
```

This calculates the number of days between purchase and customer delivery. It leaves the result blank when the actual delivery timestamp is missing.

**Delivery status — nested `IF`**

The `Delivery_Status` column classifies each order as:

- `Not Delivered` — no customer delivery timestamp is recorded.
- `On Time` — the actual delivery date is on or before the estimated delivery date.
- `Late` — the actual delivery date is after the estimated delivery date.

**Order item total — calculated column**

```excel
=[@[price]]+[@[freight_value]]
```

The `Total_Value` column adds item price and freight value for each order item.

### 3. KPI Formulas

The `KPI_Summary` worksheet uses the following Excel functions:

- `SUM` — total item value including freight and payment value totals.
- `COUNTA` — total order count.
- `COUNTIF` — delivered orders, on-time/late deliveries, and payment transaction counts.
- `SUMIF` — payment value by payment type.
- `AVERAGE` — average delivery days and average review score.

### 4. Pivot Tables & Dashboard

The `Pivot_Analysis` worksheet summarizes:

- Order count by year (2016, 2017, and 2018).
- Customer records by Brazilian state.
- Review count by review score.

The `Dashboard` worksheet contains four KPI cards:

- Total Revenue
- Total Orders
- Delivery Rate
- Average Review Score

It also contains four charts:

- Order Trend by Year
- Top States by Customers
- Customer Review Score Distribution
- Payment Type Distribution

---

## Key Business Insights

### 1. Order Trend

| Year | Orders |
|---|---:|
| 2016 | 329 |
| 2017 | 45,101 |
| 2018 | 54,011 |
| **Total** | **99,441** |

The Pivot Table shows that 2018 had the highest order volume in the workbook, followed by 2017. The counts describe the orders recorded for each calendar year in the dataset.

### 2. Sales Value

The workbook reports **R$15.84 million** in total revenue. This is calculated by summing `Total_Value` across order items, with each row's value defined as item price plus freight. The KPI should therefore be interpreted as **item value including freight**, rather than item price alone.

### 3. Customer Records by State

| State | Customer Records |
|---|---:|
| São Paulo (SP) | 41,746 |
| Rio de Janeiro (RJ) | 12,852 |
| Minas Gerais (MG) | 11,635 |

São Paulo has the largest number of customer records in the state Pivot Table. The Pivot Table uses **Count of `customer_id`**, not a distinct count of `customer_unique_id`; these figures should not be interpreted as unique individual customers.

### 4. Delivery Performance

| Delivery Metric | Result |
|---|---:|
| Delivered order status | 96,478 |
| Delivery rate | 97.02% |
| On Time (calculated status) | 88,649 |
| Late (calculated status) | 7,827 |
| Average delivery time | 12.09 days |

The workbook's delivery rate is calculated as delivered orders divided by total orders. The average delivery time is based on the `Delivery_days` calculated column.

### 5. Customer Review Distribution

| Review Score | Number of Reviews |
|---|---:|
| 1 Star | 11,424 |
| 2 Stars | 3,151 |
| 3 Stars | 8,179 |
| 4 Stars | 19,142 |
| 5 Stars | 57,328 |
| **Total** | **99,224** |

The average review score is **4.09 out of 5**. Five-star reviews account for approximately **57.8%** of the review records. The 1-star review count is higher than the 2-star and 3-star counts individually, making low-rated reviews a useful area for further investigation.

### 6. Payment Method Analysis

| Payment Type | Transactions | Payment Value |
|---|---:|---:|
| Credit Card | 76,795 | R$12,542,084.19 |
| Boleto | 19,784 | R$2,869,361.27 |
| Voucher | 5,775 | R$379,436.87 |
| Debit Card | 1,529 | R$217,989.79 |

Credit cards account for the largest transaction count and payment value among the four payment types summarized in `KPI_Summary`.

---

## Data Notes & Validation

A few details are important when interpreting the workbook's results:

1. **Delivery status classification:** The `Delivery_Status` formula is based on the customer delivery timestamp and estimated delivery date; it does not first filter on `order_status = delivered`. In the workbook, 8 records marked `delivered` have no customer delivery timestamp and are classified as `Not Delivered`. Conversely, 6 records marked `canceled` do have a customer delivery timestamp (5 are classified as `On Time` and 1 as `Late`). Therefore, the on-time and late counts are timestamp-based classifications and include those 6 canceled records. This explains why `On Time + Late` equals 96,476, while the status-based delivered-order KPI is 96,478.
2. **Payment types:** The Payments table contains 103,886 records. The four payment types shown in the KPI summary account for 103,883 records; the remaining 3 records have payment type `not_defined` and are not included in the four-type summary above.
3. **Customer counts:** State-level Pivot Table values are counts of `customer_id` records, not distinct counts of `customer_unique_id`.
4. **Revenue definition:** The workbook's `Total Revenue` KPI includes both item price and freight value through the `Total_Value` calculated column.

These notes preserve the definitions and classifications used in the uploaded workbook and help avoid overstating what the metrics represent.

---

## Repository Contents

```text
Olist-Ecommerce-Analysis/
│
├── Olist_Ecommerce_Analysis_v1.xlsx
├── dashboard_preview.png
└── README.md
```

| File | Description |
|---|---|
| `Olist_Ecommerce_Analysis_v1.xlsx` | Excel workbook containing the source tables, calculated columns, KPI summary, Pivot Table analysis, and dashboard. |
| `dashboard_preview.png` | Image preview of the Excel dashboard. |
| `README.md` | Project overview, workbook structure, Excel techniques, key findings, and data notes. |

---

## Skills Demonstrated

- Microsoft Excel for Data Analysis
- Data Preparation and Structured Tables
- `XLOOKUP` and logical formulas (`IF`, nested `IF`)
- Aggregation formulas (`SUM`, `COUNTA`, `COUNTIF`, `SUMIF`, `AVERAGE`)
- Calculated Columns and KPI Development
- Pivot Tables and PivotCharts
- Data Visualization and Dashboard Design
- Exploratory Data Analysis (EDA)
- Business Reporting and Insight Communication

---

## Conclusion

This project uses Microsoft Excel to organize and analyze Olist's e-commerce data across orders, customers, order items, payments, reviews, products, sellers, and product category translations. Formula-based calculations and Pivot Table summaries are used to examine sales value, order trends, customer geography, payment behavior, delivery performance, and customer reviews.

The final dashboard brings the main KPIs and supporting charts together in one view. The accompanying data notes also document important metric definitions and record-level differences found during workbook review.

**Project:** Olist E-Commerce Sales & Operations Analysis  
**Tool:** Microsoft Excel  
**Dataset Period:** 2016–2018  
**Workbook:** `Olist_Ecommerce_Analysis_v1.xlsx`
