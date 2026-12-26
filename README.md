# retail-sales-performance-dashboard
Retail sales analysis using Excel, Power Query and Power BI, with a three-page interactive dashboard (synthetic data).
# Retail Sales Performance Analysis & Interactive Dashboard

An end-to-end analysis of retail sales from 2022 to 2025, from raw Excel data to a three-page Power BI report.

> **Note:** The dataset is synthetic and was created for portfolio practice. It does not represent a real business.

## Objectives

- How are sales, profit and orders changing over time?
- Which regions, categories and products drive performance?
- How do discounts affect profit margin?
- Are sales representatives meeting their targets?

## Tools

Microsoft Excel, Power Query, XLOOKUP, Power BI Desktop and DAX

## Dataset

| Table | Rows | Description |
|---|---|---|
| Sales Data | 10,000 raw (9,980 after cleaning) | Transaction lines |
| Product Master | 125 | Products, categories and prices |
| Customer Master | 1,750 | Customer details |
| Sales Targets | 864 | Monthly target per representative |

## Process

### 1. Data cleaning in Power Query

- Removed 20 duplicate records, ignoring Row ID when comparing.
- Trimmed leading, trailing and double spaces.
- Standardised capitalisation and inconsistent values (state abbreviations, country names and segment labels).
- Set data types, keeping Postal Code as text.

### 2. Filling missing values with lookups

Missing customer names, cities and postal codes were recovered from Customer Master using Customer ID. For example:

```excel
=IF([@City]="", XLOOKUP([@[Customer ID]], CustomerMaster[Customer ID], CustomerMaster[City]), [@City])
```

Ship Mode is not held in either master table, so missing values were labelled `Unknown`.

### 3. Calculated columns

| Column | Logic |
|---|---|
| Gross Sales | Quantity × Unit Price |
| Discount Amount | Gross Sales × Discount |
| Net Sales | Gross Sales − Discount Amount |
| Total Cost | Quantity × Cost Price |
| Profit | Net Sales − Total Cost |

### 4. Data model in Power BI

The cleaned data was loaded into Power BI, with a `Calendar` table for time analysis and a `Reps` table to connect sales with targets.

- `Calendar` → sales (Order Date) and Sales Targets (Target Date)
- `Reps` → sales and Sales Targets (Sales Representative)

### 5. DAX measures

```dax
Total Sales = SUM(cleaned_sales[Net_Sales])

Total Profit = SUM(cleaned_sales[Profit])

Profit Margin = DIVIDE([Total Profit], [Total Sales])

Total Target = SUM('Sales Targets'[Monthly Sales Target])

Target Achievement = DIVIDE([Total Sales], [Total Target])

Sales LY = CALCULATE([Total Sales], SAMEPERIODLASTYEAR('Calendar'[Date]))

YoY Growth = DIVIDE([Total Sales] - [Sales LY], [Sales LY])
```

## Dashboard

### Sales Overview
Sales, profit and order trends by month, region and category.

![Sales Overview](images/sales-overview.png)

### Product & Discount Analysis
Product profitability and the effect of discounts on margin.

![Product and Discount Analysis](images/product-discount.png)

### Team & Target Performance
Representative performance against monthly sales targets.

![Team and Target Performance](images/team-target.png)

## Key Findings (2022–2025)

- **Overall:** $6.23M in net sales and $1.36M in profit, a 21.88% margin.
- **Discounts:** margin falls from 28.47% with no discount to -1.78% at a 30% discount.
- **Products:** Phones and Copiers generate about 44% of total profit.
- **Furniture:** Tables lead the category in sales but earn only a 16.88% margin.
- **Targets:** sales reached 104.66% of target, and 10 of 18 representatives met or beat theirs.
- **Seasonality:** November and December are the peak sales months.

## Recommendations

1. Review discounts above 20%, especially on low-margin products.
2. Protect stock and marketing support for Phones and Copiers.
3. Coach representatives who are below target.
4. Plan inventory and staffing early for the year-end peak.
