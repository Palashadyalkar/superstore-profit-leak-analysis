# Superstore Profit Leak Analysis

**Excel + Power BI | Retail sales and profitability analysis**

## About this project

A retail store can grow its sales every year and still earn little from them. This project looks at a retail sales dataset (the Superstore sample data) to find **where profit is being lost**.

The work is split into two parts:

1. **Excel** is used to check, clean and prepare the data, and to add the calculated columns the analysis needs.
2. **Power BI** is used to build an interactive dashboard on top of the prepared data.

## Business questions

The dashboard is built to answer these questions:

1. How do sales and profit change from year to year?
2. Which sub-categories make money and which lose money?
3. How does the discount level affect profit?
4. Which states are the weakest in profit?
5. Which customer segments contribute the most profit?
6. In which sub-categories do high discounts hurt the most?
7. Which customers contribute the most profit?

## Tools used

| Tool | What it was used for |
|---|---|
| Excel | Data checks, cleaning, Excel Table, formula columns, validation |
| Power BI | Data model, DAX measures, dashboard, slicers, conditional formatting |
| DAX | Margin, order count and row count measures, and a sort helper column |

## Part 1: Work done in Excel

### 1. Checking the raw data

Before changing anything, I checked the raw file for problems. The checks and what I found:

| Check | Finding |
|---|---|
| Blank cells and duplicate rows | None |
| Row ID | Unique for every row |
| File encoding | Not standard UTF-8, so the file needs the right encoding to open without broken characters |
| Date columns | Stored as text in month/day/year format |
| Postal Code | Leading zeros were already lost in the raw file (for example, a code starting with 0 appears with four digits) |
| Product Name | Some names had extra spaces at the start, end or middle |
| Product ID and Product Name | Some Product IDs are linked to more than one product name |

### 2. Cleaning and preparing

- **Dates:** converted the text dates into real date values. I compared the converted dates with the raw file to make sure day and month were not swapped. This matters because a wrong day/month order would not show an error but would put orders in the wrong month.
- **Sorting:** sorted the data by Order Date, then by Row ID, so rows with the same date keep a stable order.
- **Excel Table:** converted the range into an Excel Table, so formulas fill down automatically and column names can be used in formulas.
- **Columns left out:** Postal Code and Product Name were not kept in the analysis file. Postal Code had already lost its zeros, and Product Name had spacing and ID mapping issues. The analysis does not need them, because products are analysed by Product ID and Sub-Category, and locations by State.
- **Formatting:** applied currency, percentage and date formats. This changes only how values look, not the values themselves.

### 3. Formula columns

Five columns were added using formulas. They are **kept as formulas** and were not converted to pasted values, so the logic stays visible and can be checked.

| Column | Formula | Why it was added |
|---|---|---|
| Year | `=YEAR([@[Order Date]])` | Used for the yearly trend and the Year slicer |
| Month No | `=MONTH([@[Order Date]])` | Gives the month number for month-level analysis |
| Discount Band | `=IF([@Discount]=0,"0%",IF([@Discount]<=0.2,"1-20%",">20%"))` | Groups discounts into three levels, so the effect of discounting can be compared |
| Profit Margin | `=[@Profit]/[@Sales]` | Profit as a share of sales for each row |
| Ship Days | `=[@[Ship Date]]-[@[Order Date]]` | Days taken to ship an order |

Month No, Profit Margin and Ship Days are available in the data for further analysis. This dashboard does not use them in a chart.

**Why these discount bands?** A discount of exactly 20% still left the business with a profit, while discount levels above 20% were loss-making. So 20% was used as the cut-off between the second and third band.

### 4. Validation

After cleaning, I compared the cleaned file with the raw file:

- every row in the raw file is present in the cleaned file
- the values for Sales, Profit, Discount and Quantity are identical row by row
- the totals for Sales and Profit are the same as in the raw file
- the formula columns have no errors and no blank results

## Part 2: Work done in Power BI

### 1. Loading the data

The Excel Table was loaded into Power BI, and the data types were checked (dates as dates, amounts as decimal numbers, counts as whole numbers). The model uses one flat table. A separate date table was not added, because the analysis is at year level and the Year column already covers it.

### 2. DAX measures

| Measure | Definition | Why it is a measure |
|---|---|---|
| Profit Margin % | `DIVIDE(SUM(Table1[Profit]), SUM(Table1[Sales]))` | A margin must be calculated from total profit divided by total sales. Averaging the row-level margin column would give each small order the same weight as a large one, and summing it would be meaningless. |
| Total Orders | `DISTINCTCOUNT(Table1[Order ID])` | One order can have several products, so orders are counted by unique Order ID. |
| Order Lines | `COUNTROWS(Table1)` | Counts every product line. This is different from the number of orders. |

Total Sales and Total Profit are sums of the Sales and Profit columns.

Two more items support the dashboard:

- **Band Order:** a calculated column that gives each discount band a number (1, 2, 3). It is used to sort the bands in a logical order instead of alphabetical order, where ">20%" would come first.
- **Order Margin:** the Excel margin column, renamed in Power BI so it is not confused with the Profit Margin % measure. It describes a single order line, while the measure describes any group of order lines.

### 3. Dashboard design

The dashboard has two pages. The first page gives the overall picture. The second page goes into the detail of discounts, segments and customers.

#### Page 1: Overview

| Visual | Why it is there |
|---|---|
| **Cards** (Total Sales, Total Orders, Total Profit, Order Lines, Profit Margin %) | Show the headline numbers first. They update when a slicer or chart is used. |
| **Slicers** (Region, Category, Year) | Let the viewer narrow the whole page to one region, category or year. |
| **Yearly Sales vs Profit** (clustered column) | Shows how sales and profit move over time, side by side. |
| **Profit by Sub-Category** (bar, sorted) | Shows which sub-categories earn the most and which lose money. |
| **Profit by Discount Band** (column) | Shows how profit changes as the discount level goes up. This is the main chart for the discount question. The bars use one colour on purpose, because a band that shows a loss for all data can show a profit after a filter is applied. |
| **Bottom 10 States by Profit** (bar with a Bottom 10 filter) | Shows the states with the lowest profit. A bottom filter is used because the aim is to find weak areas. |

#### Page 2: Deep Dive

The same cards and slicers are repeated at the top of this page, so the headline numbers stay in view while looking at the detail.

| Visual | Why it is there |
|---|---|
| **Profit by Segment** (column) | Compares Consumer, Corporate and Home Office. |
| **Top 10 Customers by Profit** (bar with a Top 10 filter) | Shows which customers contribute the most profit. |
| **Discount Impact by Sub-Category** (matrix with colour scale) | Shows profit for every sub-category at each discount level. The colour follows the value of each cell: red for losses and green for profit. Because it is based on the value and not on a fixed column, it stays correct after a filter is applied. This makes the combinations where discounts hurt stand out. The above-20% column is placed first on purpose, so the losses are seen first. |

### 4. How to read the dashboard

The dashboard is interactive. Clicking a slicer, a bar or a table cell filters the other visuals, so the numbers change with every selection. For that reason this README does not quote fixed numbers.

- To see the overall picture, keep all slicers on **All** and do not select any bar.
- To clear a selection, click the same bar again, or choose **All** in the slicer.
- Titles on the dashboard describe what each page shows. They do not state conclusions, because a conclusion that is true for all data may not be true after a filter is applied.
- The Top 10 and Bottom 10 visuals rank within the current selection. The names in them can change when a filter is applied.

## What the analysis shows

These points describe the dashboard with **no filters applied**.

1. **Growth is not the main problem.** Between the first and the last year, both sales and profit grew.
2. **Discounts are where profit is lost.** Orders with no discount and with small discounts earn a profit. Orders with a discount above 20% lose money overall, and a large share of the loss-making order lines sit in that band.
3. **Some sub-categories lose money overall,** namely Tables, Bookcases and Supplies. In the Deep Dive matrix, the biggest losses sit in the above-20% discount column, especially for Binders, Tables and Machines.
4. **Category differences:** selecting the Furniture category in the slicer shows a much thinner margin than the other categories.
5. **Several states lose money.** Texas, Ohio and Pennsylvania are at the bottom of the state ranking.
6. **Consumer is the largest segment by profit.** Selecting a segment updates the cards, which lets the margins of the segments be compared.

## Recommendations

- Put a limit of 20% on discounts, and ask for approval for anything above it.
- Review the pricing and discount rules for the sub-categories that lose money overall (Tables, Bookcases, Supplies) and for those that lose heavily at high discounts (Binders, Machines).
- Look at the discount practice in the states at the bottom of the ranking.

## Limitations

- This is a sample dataset, so the results show patterns in this data, not proof for a real business.
- The data has no cost or product pricing history, so it cannot explain why a high discount was given.
- A link between high discounts and losses does not prove that discounts alone caused the losses. The 20% limit should be tested on a small scale before a full rollout.

## How to open the dashboard

1. Download `Superstore Profit Leak Analysis.pbix` from the `dashboard` folder.
2. Open it in Power BI Desktop, which is free to download from Microsoft.
3. The data is stored inside the file, so the dashboard opens without extra steps. If Power BI asks to refresh the data, point the source to `Superstore_Sales_Data.xlsx` in the `data` folder.

## Repository structure

```
data/            Superstore_Sales_Data.xlsx (cleaned data with formula columns)
dashboard/       Superstore Profit Leak Analysis.pbix
README.md
```

## Author

Palash Adyalkar, Data Analyst
[LinkedIn](https://linkedin.com/in/palashadyalkar)
