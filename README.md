# TrendyShoes sales analysis: trends, discounts and customers (Excel)

> **Sintesi in italiano:** analisi in Excel (tabelle pivot, medie mobili, deviazione standard) delle vendite 2011-2014 di un'azienda di calzature, su un dataset di 51.290 righe d'ordine. Risultato principale: le vendite crescono ogni anno (da 2,26 a 4,30 milioni), ma gli sconti oltre il 20% fanno perdere 814.682 di profitto in totale.

Course project, Data Analytics master at ProfessionAI. Built with Excel.

![Data overview](images/01_data_overview.png)

## Business question

TrendyShoes S.r.l. is a fictional Italian footwear company, online and with physical stores. Its management wants a data-driven way to plan sales and promotions. The workbook answers four questions:

1. How do sales change over time? Growth, seasonality, moving average and standard deviation of monthly sales.
2. Which regions, product categories and shipping modes bring sales and profit?
3. What is the effect of discounts on profit?
4. Which customers are the most profitable, and which ones lose money?

## Data

The workbook uses the **Global Superstore** dataset, a public sample dataset of a fictional retailer. The course brief points to Kaggle as the source.

| Item | Value |
|---|---|
| Rows | 51,290 order lines |
| Period | 1 January 2011 to 31 December 2014 |
| Coverage | 147 countries, 13 regions, 3 product categories, 17 sub-categories, 4 shipping modes |
| Customers | 795 names (1,590 customer IDs: the dataset has two IDs per name) |
| Total | 12.64 million of sales, 1.47 million of profit (profit margin 11.6%) |

The dataset is a third-party dataset and is **not mine**. It is included in the workbook (sheet `Data`) only because the pivot tables need it. I did not verify its licence, so check the terms of the original source before reusing it.

I added three columns to the original 24: `Order Month`, `Order year` and `Discount Band` (a nested `IF` formula that groups the discount into eight bands).

## Tools

Excel: pivot tables and pivot charts, calculated fields, `SUMIFS`, `EDATE`, `AVERAGE`, `STDEV.P`, nested `IF`, number formats, merged text cells for comments.

## Approach

1. **Prepare the data.** The `Data` sheet holds the 51,290 order lines. The month and year columns feed the monthly analysis, and `Discount Band` groups the 27 different discount values into 8 bands.
2. **Descriptive statistics.** Yearly average of monthly sales, month-over-month growth rate, standard deviation of monthly sales (`STDEV.P`, population) and a 3-month moving average calculated month by month with formulas.
3. **Pivot tables.** One for each question: month, region, category, shipping mode, discount band and customer. Profit margin is profit divided by sales (ratio of the totals).
4. **Comments.** Each analysis sheet has a written comment with the numbers and a suggested decision.

| Sheet | What it shows |
|---|---|
| Data | The dataset plus the three added columns |
| Data Overview | Annual average, growth rate and standard deviation of monthly sales; average sale per order line by month; written comments |
| Moving Average | Monthly sales with the 3-month moving average (formulas and chart) |
| Monthly Sales | Sales by month, 2011-2014 |
| Sales Analyses by Region | Sales, profit and profit margin by region, sorted by sales |
| Sales-Profits by Category | Sales and profit by product category |
| Sales-Profits by Ship Mode | Sales and profit by shipping mode |
| Analyses by Discount | Sales, profit, order lines and profit margin by discount band |
| Customers Level | The 10 most profitable customers and the customers with negative total profit |

## Key findings

All figures are for 2011-2014. Profit margin is profit divided by sales.

- **Growth.** Sales grew every year: 2.26 million in 2011, 2.68 million in 2012 (+18.5%), 3.41 million in 2013 (+27.2%) and 4.30 million in 2014 (+26.3%). The average value of an order line stayed between 244 and 251, so growth comes from more order lines (8,998 in 2011, 17,531 in 2014), not from higher prices.
- **Seasonality.** February is the weakest month in every year. November and December together bring 24.8% of total sales (the fourth quarter 34.0%).
- **Volatility.** The standard deviation of monthly sales grew in absolute terms (79,745 in 2011, 119,579 in 2014) because sales grew. Compared with the yearly average it did not grow: 42.4%, 34.8%, 30.3% and 33.4%. Monthly sales did not become more irregular.
- **Regions.** Central is the largest (22.3% of sales, 11.0% margin), then South (12.7%, 8.8%). Southeast Asia has 7.0% of sales but only a 2.0% margin, and 57.5% of its order lines have a discount above 20% (19.8% in the other regions). North, North Asia and Central Asia earn margins between 15.6% and 19.5%.
- **Categories.** Technology and Office Supplies bring 67.5% of sales and 80.6% of profit, with margins of 14.0% and 13.7%. Furniture earns a 6.9% margin.
- **Shipping.** Margin is almost the same in every shipping mode (11.4%-11.8%), so delivery speed does not change profitability. Standard Class is 59.9% of sales.
- **Discounts.** Lines without a discount are 56.6% of the total and earn a 25.3% margin. Discounts up to 20% stay profitable (17.2% and 9.9%); every band above 20% loses money, from -5.5% (20-30%) to -138.6% (over 60%). Lines with a discount above 20% are 22.1% of the order lines and 15.3% of sales; they lose 814,682 in total, while all the other lines earn 2,282,139.
- **Customers.** The top 10 customers generate 73,189 of profit (5.0% of total profit from 2.4% of sales, 24.5% margin). 67 of 795 customers (8.4%) have a negative total profit (-65,513 in total, 7.5% of sales). Most of them ordered recently (median last order: 15 December 2014), so they are active customers who lose money, not customers who left. 30.9% of their order lines have a discount above 20%, against 21.3% for the other customers.

Suggested decisions, written in each sheet: cap discounts at 20% or require approval above it; review prices and discounts in Southeast Asia and for Furniture; focus promotions on Technology and Office Supplies; review the discounts given to loss-making customers instead of offering them more promotions.

![Discount bands](images/07_discount_bands.png)

## Limitations

- Fictional company and sample data covering four years; the analysis describes the past and does not forecast.
- Discounts and losses appear together, but the workbook does not test cause and effect: discounts may also be given on products that are already less profitable.
- Customers are grouped by name, because the dataset has two IDs for each name.
- The brief mentions customers "at risk of leaving". The data have no churn information, so the workbook lists customers with negative total profit instead and says so in the sheet.
- Standard deviation is the population one (`STDEV.P`), on the 12 months of each year.
- A written comment is a reading of the table at the time of the analysis; if the pivot tables are filtered or the data change, the texts do not update.

## Repository structure

```text
images/                          screenshots of the analysis sheets
trendyshoes_sales_analysis.xlsx  the workbook (about 13 MB, includes the dataset)
README.md
```

To explore the pivot tables, open the workbook in Excel and use Data > Refresh all.

## More screenshots

![Comments](images/01b_data_overview_comments.png)
![Moving average](images/02_moving_average.png)
![Monthly sales](images/03_monthly_sales.png)
![Sales by region](images/04_sales_by_region.png)
![Sales and profit by category](images/05_sales_profit_by_category.png)
![Sales and profit by ship mode](images/06_sales_profit_by_ship_mode.png)
![Customers](images/08_customers.png)

## Author

Andrea Pinamonte - Junior Data Analyst - [GitHub profile](https://github.com/andreapinamonte)
