# Amazon India Sales Dashboard

**Tool used:** Microsoft Excel  
**Student:** Sankhajyoti Roysamanta  
**Project type:** Sales, profitability and operational performance analysis

## 1. Project overview

This project presents an Excel management dashboard for Amazon India sales data. It is designed for a non-technical manager who needs to understand sales, profit, product and category performance, order outcomes, payment and fulfilment channels, and state-wise performance in one place.

The dashboard contains four sections: overall sales and profit, category and product performance, order status and revenue loss indicators, and payment, fulfilment and geographic performance. KPI cards and charts are connected to the workbook data through Excel formulas.

## 2. Dataset

- **Source file:** `data/Amazon_Sales_Data_India.xlsx` (original copy; preserved unchanged)
- **Records:** 10,000
- **Columns:** 13 original fields
- **Unique Order IDs:** 10,000
- **Date range:** 1 January 2024 to 30 August 2026
- **Categories:** 5
- **Products:** 25
- **States:** 10

### Source fields

`Order_ID`, `Order_Date`, `Category`, `Product`, `Quantity`, `Unit_Price_INR`, `Discount_Pct`, `Total_Sales_INR`, `Profit_INR`, `Payment_Method`, `Fulfillment`, `Order_Status`, and `Ship_State`.

The dataset contains order-level records with sales, profit, product, payment, fulfilment, status and shipping-state information.

## 3. Data preparation

The original dataset was not edited. A separate working copy is available at `data/Amazon_Sales_Data_India_Cleaned.xlsx`, and the dashboard workbook also contains a prepared `Data` sheet.

### Checks performed

| Check | Result |
|---|---:|
| Rows | 10,000 |
| Original columns | 13 |
| Missing values | 0 |
| Duplicate full rows | 0 |
| Duplicate Order_ID values | 0 |
| Invalid/unparseable dates | 0 |
| Unique Order_ID values | 10,000 |

### Data types and preparation

- `Order_Date` was stored as text in the supplied workbook. It was parsed into a real Excel date in the separate working copy.
- `Quantity` is an integer field.
- `Unit_Price_INR`, `Discount_Pct`, `Total_Sales_INR`, and `Profit_INR` are numeric fields.
- Order, product, category, payment, fulfilment, status and state fields are text/category fields.
- Added `Month_Start` and `Month_Year` to the cleaned copy for monthly trend analysis.
- No records were removed because no missing values or duplicate rows were found.
- No sales, profit or quantity values were imputed or recalculated.

### Cancelled and returned orders

The dashboard preserves the supplied `Total_Sales_INR` values in the gross recorded sales calculation for every status. It does **not** subtract cancelled or returned sales to manufacture a net revenue figure.

In the supplied data, all 500 cancelled records and all 485 returned records have `Profit_INR = 0`. The source does not contain refund amounts, reversal amounts, return reasons or settlement data. Therefore:

- Gross recorded sales are not presented as net revenue.
- Return and cancellation rates are order-count rates.
- Cancelled/returned sales are not described as confirmed revenue loss.
- Profit is the sum of the source `Profit_INR` field; it is not independently reconstructed.

## 4. KPI definitions and formulas

All KPIs use the selected filter criteria. The formulas below describe the calculation logic; the workbook uses `SUMIFS`, `COUNTIFS` and `IFERROR` formulas against the `Data` sheet.

| KPI | Definition |
|---|---|
| Total Gross Sales | `SUM(Total_Sales_INR)` for selected records |
| Total Profit | `SUM(Profit_INR)` for selected records |
| Total Orders | `COUNT(Order_ID)` for selected records; IDs are unique |
| Total Units Sold | `SUM(Quantity)` for selected records |
| Average Order Value | `Total Gross Sales / Total Orders` |
| Profit Margin % | `Total Profit / Total Gross Sales` |
| Delivered Orders | `COUNT(Order_ID)` where `Order_Status = "Delivered"` |
| Shipped Orders | `COUNT(Order_ID)` where `Order_Status = "Shipped"` |
| Returned Orders | `COUNT(Order_ID)` where `Order_Status = "Returned"` |
| Cancelled Orders | `COUNT(Order_ID)` where `Order_Status = "Cancelled"` |
| Return Rate % | `Returned Orders / Total Orders` |
| Cancellation Rate % | `Cancelled Orders / Total Orders` |
| Category returns/cancellations | Count of orders grouped by `Category` and `Order_Status` |
| Monthly Sales | Sum of `Total_Sales_INR` grouped by `Order_Date` month |
| Monthly Profit | Sum of `Profit_INR` grouped by `Order_Date` month |

**Important interpretation:** AOV and units sold use all selected order rows, including returned and cancelled orders, because the supplied dataset does not provide a separate delivered-only quantity or completed-order revenue measure. The dashboard labels sales as gross recorded sales.

## 5. Dashboard preview

![Amazon India Sales Dashboard](screenshots/dashboard.png)

The Excel dashboard includes:
- KPI cards for gross recorded sales, profit, orders, units, average order value and profit margin.
- Monthly sales and profit trend.
- Category sales, profit and units.
- Top 10 products by gross recorded sales.
- Order-status counts, return rate and cancellation rate.
- Category-wise returns and cancellations.
- Payment and fulfilment sales/profit.
- State-wise sales, profit and orders.

## 6. Key findings

The following findings are calculated from the supplied 10,000-row dataset with all filters set to **All**.

1. **Overall performance:** Gross recorded sales are **₹15.58 crore**, total recorded profit is **₹3.32 crore**, and the profit margin is **21.29%**.
2. **Category concentration:** Electronics & Mobiles contributes **₹12.36 crore**, or **79.32%** of total gross recorded sales.
3. **Payment preference:** UPI accounts for **₹7.85 crore**, or **50.40%** of gross recorded sales.
4. **Fulfilment contribution and leading state:** Amazon (FBA) accounts for **₹10.75 crore** (**69.02%**) of gross recorded sales. Maharashtra is the largest state by sales at **₹2.96 crore** across **1,840 orders**.
5. **Order outcomes:** **485 orders (4.85%)** are returned and **500 orders (5.00%)** are cancelled. **8,147 orders (81.47%)** are marked delivered.

These are descriptive findings from the supplied data. They do not establish why an order was returned/cancelled or whether a recorded sale was ultimately settled.

## 7. Recommendations

1. **Manage category concentration:** Electronics & Mobiles generates 79.32% of gross recorded sales. Monitor stock availability and profit by its leading products, while developing other categories to reduce reliance on one category.
2. **Investigate cancellations and returns:** Apparel & Fashion has a **5.74% cancellation rate** (148 of 2,580 orders). Review listing accuracy, inventory availability and pre-dispatch checks. The dataset does not contain cancellation reasons, so these should be investigated rather than assumed.
3. **Protect high-volume channels and markets:** UPI contributes 50.40% of sales and FBA contributes 69.02%. Monitor service quality and profitability in these channels, while using Maharashtra, Karnataka and Delhi as priority markets for further state-level review.

## 8. How to use the dashboard

Open `dashboard/Amazon_India_Dashboard.xlsx` in Excel and select the **Dashboard** sheet.

Five dropdown filters appear below the title:

- **Category**
- **State**
- **Payment**
- **Fulfilment**
- **Order Status**

Choose a specific value from a dropdown to filter the KPI cards and formula-driven charts. Choose **All** to restore the full dataset view. The workbook's filter lists are maintained on the hidden `ChartData` sheet.

The dashboard uses Excel data-validation dropdowns and formula-driven summaries/charts. Native PivotTables and native slicers were not generated. The dropdown filters are the working interactive alternative in this file. The five filter dimensions were tested by changing each selection, recalculating the workbook in LibreOffice, and comparing the resulting KPI totals to independent filtered calculations from the source dataset.

The `Data` sheet contains the working data table. `KPI Dictionary` documents KPI logic and treatment decisions. `ChartData` is hidden because it contains chart-support calculations.

## 9. Limitations

- The source does not include refund values, settlement values, return reasons, cancellation reasons, shipping costs, customer identifiers or product cost breakdowns.
- Net revenue and confirmed revenue loss cannot be calculated from the supplied fields.
- Returned and cancelled records retain their recorded `Total_Sales_INR` values; do not interpret these as completed revenue.
- Units sold and average order value include every selected order status because a separate fulfilled quantity/completed-order sales field is unavailable.
- Profit is taken directly from the supplied `Profit_INR` column.
- The dashboard is a descriptive analysis of the supplied data and does not forecast future sales.
- Native PivotTables and slicers are not included; formula-driven dropdown filters are used instead.
- The PDF and PNG are static exports. Use the Excel workbook for interactive filtering.

## Repository structure

```text
amazon-india-sales-dashboard/
├── README.md
├── data/
│   ├── Amazon_Sales_Data_India.xlsx
│   └── Amazon_Sales_Data_India_Cleaned.xlsx
├── dashboard/
│   └── Amazon_India_Dashboard.xlsx
└── screenshots/
    ├── dashboard.png
    └── dashboard.pdf
```
