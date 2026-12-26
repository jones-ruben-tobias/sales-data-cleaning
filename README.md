# Why This Sales Report Was Wrong: Cleaning 9,800 Rows in Excel

*Personal project on a sample dataset. This is not client work.*

A date-based report counted only 37% of 2018 Sales because Excel misread the dates in the source file. No error was shown. This project finds and corrects the errors, checks the result, and summarizes the cleaned data in a one-page dashboard.

![Monthly Sales 2018, before and after cleaning](images/before_after.png)

| Sales 2018, same formula | Before cleaning | After cleaning |
|---|---|---|
| Total Sales counted | 266,553 (37%) | 722,052 (100%) |
| Best month | February | November |
| Weakest month | June | February |

## What Went Wrong

The source file uses day/month/year, but Excel read the dates as month/day.

- 16/06/2017 has no month 16. Therefore, it stayed as text and was skipped by the formula.
- 08/11/2017 was accepted, but it became 11 August 2017 instead of 8 November 2017. Therefore, the sale was counted in the wrong month.

## Files

| File | Content |
|---|---|
| `sales_data_cleaning.xlsx` | The full workbook. Begin with the Start Here sheet |
| `images/` | The images used on this page |

The workbook uses SUMIFS, FILTER, UNIQUE, PivotTables, slicers and charts. Excel 2021 or Microsoft 365 is required. Click **Enable Content** to use the dashboard filters. The only data connection is to the table inside the workbook.

## What Was Fixed

| Problem | Count | Action |
|---|---|---|
| Dates stored as text | 11,826 cells | Converted to real dates |
| Day and month swapped | 7,095 cells | Swapped back |
| Broken characters in customer names | 88 rows | Restored |
| Broken characters in product names | 273 rows | Restored |
| Blank postal codes | 11 rows | Filled with NA |

The dates are displayed as `yyyy-mm-dd`, because a format such as 08/11/2017 is read differently in different countries. The Cleaning Log sheet lists all 14 problems, with the count, decision and reason for each one. No row was deleted.

## How It Was Checked

- The row count (9,800), total Sales (2,261,536.78) and number of orders (4,922) did not change.
- Before cleaning, 2,451 rows had a shipping time outside 0 to 7 days. After cleaning, there are none.
- The broken Excel file was cleaned first. The original CSV was then used to verify the result, and all order and ship dates match. The CSV can be downloaded from the Kaggle page below, so the comparison can be repeated.

The Checks sheet contains 12 checks. Two of the formulas are shown below.

```
Dates stored as text
=SUMPRODUCT(--ISTEXT('Raw Data'!C2:D9801))

Unique orders
=ROWS(UNIQUE('Cleaned Data'!B2:B9801))
```

## Findings

![Dashboard](images/dashboard.png)

1. From 2015 to 2018, Sales increased by 50% and orders increased by 75%. However, sales per order decreased by 14%. A minimum order value for free shipping can be tested to raise it.
2. September, November and December contribute 43% of Sales. Furniture is the most seasonal category, so stock planning could start there.
3. Orders grew in all four regions. Sales in Central increased by 38%, or by 77% without orders above 5,000. Therefore, regions should also be compared by the number of orders.

## Limitations

- The dates were correct in the source CSV. If that file is available, importing it again with **Data > From Text/CSV** and the correct date format is the simplest solution.
- The dataset has no profit, discount or quantity data. Therefore, the cause of the lower sales per order is not known.
- The limit of 5,000 for large orders was chosen for this project. The ranking of the regions changes with other limits.
- Six questions cannot be answered from the data alone. They are listed in the Open Questions sheet.
- The text cleanup (spaces and quotes) and the NA label for blank postal codes were decided without a data owner. In client work, these changes should be confirmed first.

## Data Source and License

The data comes from the [Superstore Sales Dataset](https://www.kaggle.com/datasets/rohitsahoo/sales-forecasting) by rohitsahoo on Kaggle, licensed under GPL 2. The data was modified in 2026, and all changes are listed in the Cleaning Log. This repository is shared under the same license.
