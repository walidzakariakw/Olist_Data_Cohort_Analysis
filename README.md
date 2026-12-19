# Dynamic Cohort Analysis in Excel

Stop doing static cohort analysis. This repository accompanies a tutorial on building a fully dynamic cohort analysis in Excel using the Power stack—no macros and no manual updates.

## Please find the full Olist Brazilian E-Commerce project repository
[Olist_Brazillian_E-Commerce_Analysis_Project](https://github.com/walidzakariakw/Olist_Brazillian_E-Commerce_Analysis_Project)

## What you’ll learn

- Use **Power Query** to Implement data cleaning and transformation
- Use **Power Pivot** and **DAX** to model the data and create calculated measures
- Use **Pivot Tables** to create dynamic cohort tables ready for visualization
- Refresh once and update the entire analysis automatically

## Tech stack

- Microsoft Excel
- Power Query
- Power Pivot / DAX
- Pivot Tables

## Tutorial

Watch the full video: 
[![Watch the dynamic cohort analysis tutorial](Assets/youtube_thumbnail.png)](https://youtu.be/W4rgt4-cCe8)


## Description
### Step 1: Create the Excel File

Create a new Excel workbook and rename it to `Olist_Data_Cohort_analysis.xlsx`.

![Create new Excel file and rename it to Olist_Data_Cohort_analysis.xlsx](Assets/1_create_new_excel_file.jpg)

This workbook will be the main workspace for:
- Importing and transforming data in **Power Query**
- Building relationships and DAX measures in **Power Pivot**
- Creating the final dynamic cohort **Pivot Tables**

-----------------------------------------------------------------------------------------
### Step 2: Import the CSV data into Power Query

Navigate to **Data** → **Get Data** → **From File** → **From Text/CSV** to load your raw CSV dataset into Power Query.

![Import Data from CSV files in Excel Power Query](Assets/2_Import_data.jpg)

This connects your external data source so it can be automatically cleaned, transformed, and refreshed without manual copy-pasting.

-----------------------------------------------------------------------------------------
### Step 3: Configure Import Settings & Transform Data

Select `olist_customers_dataset.csv` and verify the preview settings:

- **File Origin:** `1252: Western European (Windows)` — ensures special characters are encoded correctly.
- **Delimiter:** `Comma`
- **Data Type Detection:** `Based on first 200 rows`

Click **Transform Data** rather than **Load** so you can clean and shape the dataset inside Power Query before loading it into the workbook.

![Configure CSV import settings and click Transform Data](Assets/3_Import_query_window.jpg)

> **Tip:** Always transform data first to set explicit data types, trim text, and remove duplicates before building relationships in Power Pivot.

-----------------------------------------------------------------------------------------
### Step 4: Import All Required Tables for Cohort Analysis

Load all tables required to build the cohort model into Power Query. The analysis requires three core fields:
- **`[Customer_ID]`** (from `olist_customers_dataset`)
- **`[Orders_Date]`** (from `olist_orders_dataset`)
- **`[Orders_Value]`** (from `olist_order_payments`)

In the `olist_customers_dataset` preview, notice the difference between `customer_id` (per-order identifier) and `customer_unique_id` (true unique customer identifier). For cohort retention, always base customer grouping on **`customer_unique_id`**.

![Load required tables in Power Query Editor](Assets/4_all_data_imported.jpg)

-----------------------------------------------------------------------------------------
### Step 5: Clean the Payments Table (Remove Extra Columns)

Open `olist_order_payments_dataset` in Power Query and keep only the fields required for cohort analysis:

- **`order_id`** — used to join with the orders table
- **`payment_value`** — used as the order value metric

Select the extra columns (such as `payment_sequential` and `payment_installments`), right-click the header, and choose **Remove Columns**.

> **Tip:** Removing unused columns keeps the data model lightweight and makes appending/merging data faster for periodic cohort analysis.

![Remove extra columns in Power Query](Assets/5_Remove_extra_columns.jpg)

-----------------------------------------------------------------------------------------
### Step 6: Verify Data in All Three Tables Before Merging

Once extra columns are removed, review the remaining columns and data types across all three queries to make sure they are clean and ready for merging:

| Table | Key Columns Verified |
| :--- | :--- |
| `olist_customers_dataset` | `customer_id`, `customer_unique_id` |
| `olist_order_payments_dataset` | `order_id`, `payment_value` |
| `olist_orders_dataset` | `order_id`, `customer_id`, `order_status`, `order_purchase_timestamp` |

![Check cleaned data across all three tables](Assets/6_Removed_columns.jpg)

-----------------------------------------------------------------------------------------
### Step 7: Verify Payment Grain (Multiple Payments per Order)

Before merging the payments table with the orders table, filter by a single `order_id` in Power Query to check whether an order can have multiple payment records or payment types.

![Filter specific order_id to check repeated payments](Assets/7_filter_for_multiple_order_id.jpg)

**Why check this?**
- A single order may be split across multiple payment methods (e.g., `voucher` + `credit_card`).
- Merging directly without handling this one-to-many relationship can duplicate order rows and inflate customer/order counts in your cohort table.

-----------------------------------------------------------------------------------------
### Step 8: Check for Multiple Payments per Order

Before merging, filter by a specific `order_id` in `olist_order_payments_dataset` to inspect the payment grain.

![One order containing multiple payment transactions](Assets/8_filtered_order_id.jpg)

In this example, `order_id` `fb4de3600d359f84927517e78ff9ba54` has **6 separate rows**.

**Important:**
- One order can contain multiple payment transactions.
- Counting rows later without **Summation (SUM)** per `order_id` will give the wrong count.
- Remove the temporary filter step, group by `order_id`, and sum `payment_value` to get one row per order before merging with `olist_orders_dataset`.

-----------------------------------------------------------------------------------------
### Step 9: Aggregate Payment Values per Order

To bring `olist_order_payments_dataset` to the order grain, use **Group By** in Power Query:

- **Group by:** `order_id`
- **New column name:** `Payment_value`
- **Operation:** `Sum`
- **Column:** `payment_value`

![Group by order_id and sum payment_value](Assets/9_group_by_order_id.jpg)

Click **OK** to collapse multiple payment transactions into a single summed `Payment_value` per `order_id`.

> **Note:** Using the **Basic** Group By option also removes the `payment_type` column, ensuring there is exactly one row per order before merging with `olist_orders_dataset`.

-----------------------------------------------------------------------------------------
### Step 10: Verify the Aggregated Payment Value

After grouping by `order_id`, the 6 separate payment rows for `fb4de3600d359f84927517e78ff9ba54` are collapsed into a single row with the total payment value:

![Verify total payment value per order after Group By](Assets/10_data_after_group_by.jpg)

- **Before grouping:** 6 rows (`0.01 + 20 + 9.69 + 0.2 + 20 + 20`)
- **After grouping:** 1 row with `Payment_value = 69.9`

> **⚠️ Cleanup before continuing:** Delete the temporary **Filtered Rows** step in *Applied Steps* so the full aggregated table loads into the data model.

-----------------------------------------------------------------------------------------
### Step 11: Filter Out Canceled & Unavailable Orders

In `olist_orders_dataset`, filter the `order_status` column to keep only valid, active orders:

- ✅ `delivered`
- ✅ `invoiced`
- ✅ `processing`
- ✅ `shipped`
- ❌ `canceled`
- ❌ `unavailable`

![Filter order_status for active and delivered orders](Assets/11_filter_for_active_orders.jpg)

> **Why this matters:** Including canceled or unavailable orders will skew order counts, cohort customer totals, and retention metrics. Also note that `order_purchase_timestamp` has been converted to a **Date** data type for cleaner monthly cohort grouping.

-----------------------------------------------------------------------------------------
### Step 12: Merge Orders with Aggregated Payments

Merge `olist_orders_dataset` with `olist_order_payments_dataset` to attach the total payment value to each order:

- **Top table:** `olist_orders_dataset`
- **Bottom table:** `olist_order_payments_dataset`
- **Join column:** `order_id`
- **Join Kind:** `Left Outer (all from first, matching from second)`

![Merge orders and payments tables using Left Outer join](Assets/12_merge_orders_with_payments.jpg)

> **Quality check:** The preview shows **98,206 of 98,207 rows** matched. After clicking **OK**, expand the `olist_order_payments_dataset` column and keep only `Payment_value`. The 1 unmatched order will return `null` and should be filtered out (or handled) so it doesn’t skew cohort metrics.

-----------------------------------------------------------------------------------------
### Step 13: Expand the Merged Payment Column

After the Left Outer merge, expand the `olist_order_payments_dataset` table column:

- ✅ Check **`Payment_value`**
- ❌ Uncheck **`order_id`** — already exists in the orders table and would create a duplicate column
- Keep **Use original column name as prefix** enabled (optional) or rename the resulting column to `Payment_value`

![Expand payment columns and exclude duplicate order_id](Assets/13_Expand_payment_columns.jpg)

Click **OK**. You now have a single table containing:
- `order_id`
- `customer_id`
- `order_status`
- `order_purchase_timestamp`
- `Payment_value`

-----------------------------------------------------------------------------------------
### Step 14: Merge Customers with Orders

Merge the customer table with the order/payment table to build the unified cohort dataset:

- **Top table:** `olist_customers_dataset` (`customer_id` selected)
- **Bottom table:** `olist_orders_dataset` (`customer_id` selected)
- **Join Kind:** `Left Outer (all from first, matching from second)`

![Merge customers and orders tables using Left Outer join](Assets/14_merge_customers_with_orders.jpg)

> **Row match check:** 98,207 of 99,441 rows matched. The unmatched rows correspond to customers whose orders were removed by the `order_status` filter in Step 11.

> **Note on keys:** The merge uses `customer_id` (the order-level key present in both tables), while `customer_unique_id` is preserved from the customers table so repeat buyers can be grouped into the correct cohort later.

-----------------------------------------------------------------------------------------
### Step 15: Expand Orders Columns (Exclude Duplicate `customer_id`)

Expand the merged `olist_orders_dataset` column in Power Query and select the fields needed for cohort analysis:

- ✅ `order_id`
- ✅ `order_status`
- ✅ `order_purchase_timestamp`
- ✅ `olist_order_payments_dataset.Payment_value`
- ❌ `customer_id` (uncheck to avoid repeated columns)

![Expand orders columns and exclude customer_id](Assets/15_expand_orders_columns.jpg)

At this point, the flattened table contains everything needed for cohort analysis:
`customer_id`, `customer_unique_id`, `order_id`, `order_status`, `order_purchase_timestamp`, and `Payment_value`.

-----------------------------------------------------------------------------------------
### Step 16: Change Timestamp to Date Data Type

In Power Query, select the `order_purchase_timestamp` column, open the **Data Type** dropdown, and change it from **Date/Time** to **Date**.

![Change order_purchase_timestamp to Date](Assets/16_change_data_type.jpg)

**Why convert to Date?**
- Cohort analysis only needs the **Year** and **Month** of the purchase.
- Strips out time-of-day values so dates match cleanly against a Power Pivot Date table.
- Avoids unnecessary time granularity when building relationships and DAX measures (such as Cohort Month and Order Month).

-----------------------------------------------------------------------------------------
### Step 17: Remove Null Timestamps

With the final cohort dataset assembled, open the filter dropdown on `order_purchase_timestamp` and uncheck **`(null)`**.

![Filter out null values in order_purchase_timestamp](Assets/17_filter_null_value.jpg)

**Final column layout verified:**
1. `customer_unique_id`
2. `order_id`
3. `order_status`
4. `Payment_value`
5. `order_purchase_timestamp`

> **Why this matters:** Null purchase dates cannot be grouped into Year/Month buckets or joined to the Power Pivot Date table. Filtering them out prevents blank rows and distorted cohort counts/retention percentages later.

-----------------------------------------------------------------------------------------
### Step 18: Verify the Final 5-Column Dataset

Before loading into Power Pivot, confirm the query has exactly the **5 required columns**:

| Column | Purpose |
| :--- | :--- |
| `customer_unique_id` | Groups repeat orders under the same real customer for cohort retention |
| `order_id` | Unique order key |
| `order_status` | Validates only active/delivered orders remain |
| `Payment_value` | Summed payment total per order (avoids duplicate payment rows) |
| `order_purchase_timestamp` | Purchase Date used to derive Cohort Month & Order Month |

![Final 5-column cohort dataset in Power Query](Assets/18_final_cleaned_data.jpg)

> **Next Step:** Rename the query to `Cohort_Data` (optional) and click **Close & Load To… → Only Create Connection** (and check **Add this data to the Data Model**) so it loads into Power Pivot for DAX modeling and Pivot Table creation.

-----------------------------------------------------------------------------------------
### Step 19: Load Data into the Power Pivot Data Model

When closing Power Query, choose how to load the query in the **Import Data** dialog:

- ✅ **Only Create Connection**
- ✅ **Add this data to the Data Model**

![Load data into Data Model with Only Create Connection](Assets/19_load_data_into_data_model.jpg)

> **Why Connection Only?** Loading as a connection avoids dumping raw rows into a worksheet table. The data is stored in Power Pivot’s in-memory model, where you can build relationships, write DAX measures, and create dynamic Pivot Tables for the cohort analysis.

-----------------------------------------------------------------------------------------
### Step 20: Calculate Customer First Purchase Date

In Power Pivot, go to the **Data** view (or **Design → Add Column**) and create a calculated column named `First_purchase_date`:

```dax
First_purchase_date = 
CALCULATE(
    MIN(olist_customers_dataset[order_purchase_timestamp]),
    ALLEXCEPT(olist_customers_dataset, olist_customers_dataset[customer_unique_id])
)
```
![Calculate Customer First Purchase Date](Assets/20_create_first_purchase_column.jpg)

### **Why this formula works:**

**MIN** returns the earliest order_purchase_timestamp.

**ALLEXCEPT** retains the filter only on customer_unique_id and ignores all other row/column filters, ensuring every order row for the same customer shows the exact same first purchase date.

-----------------------------------------------------------------------------------------
### Step 21: Format First_purchase_date to Month & Year

With `First_purchase_date` created, format the column so it displays only the month and year:

- Select the `First_purchase_date` column in Power Pivot
- In the **Format** dropdown, choose **March 2001** (`mmmm yyyy`)

![Format First_purchase_date as Month and Year](Assets/21_change_date_format.jpg)

**Why format it?**
- Turns full timestamps (`11/24/2017 12:00:00 AM`) into clean cohort labels (`November 2017`).
- Makes Pivot Table rows and columns much easier to read for monthly retention analysis.
- Keeps the underlying date intact for sorting chronologically, while displaying only Month and Year.

-----------------------------------------------------------------------------------------
### Step 22: Verify the First Purchase Date Calculation

Filter `olist_customers_dataset` on a single `customer_unique_id` to confirm the `first_purchase_date` column behaves as expected.

![Verify First_purchase_date DAX column](Assets/22_check_dax_first_purchase_validation.jpg)

**Validation example:**
- **Customer:** `8d50f5eadf50201ccdcedfb9e2ac8455`
- **Total orders shown:** 16
- **`order_purchase_timestamp` range:** May 2017 → August 2018
- **`First_purchase_date` result:** `May 2017` on **every row**

> **Why this matters:** Every transaction for this customer is now tied to their initial **May 2017** cohort. When you pivot by `First_purchase_date` (rows) vs. `order_purchase_timestamp` month (columns) in Power Pivot, this customer will properly show retention from Month 0 (May 2017) onward.

-----------------------------------------------------------------------------------------
### Step 23: Calculate the Cohort Month Offset

Create a new calculated column named `Cohort_month` to determine how many months have passed between a customer’s first purchase and each subsequent order:

```dax
Cohort_month = 
(YEAR(olist_customers_dataset[order_purchase_timestamp]) - YEAR([First_purchase_date])) * 12
+ MONTH(olist_customers_dataset[order_purchase_timestamp]) - MONTH([First_purchase_date])
```
![Calculate the Cohort Month Offset](Assets/23_create_cohort_month_column.jpg)

### **How it works:**

Year difference × 12: Converts full years into months.

Plus Month difference: Adds/subtracts remaining months.

Validation example (Row 1):

order_purchase_timestamp: June 2018

First_purchase_date: October 2016

Calculation: (2018 - 2016) * 12 + (6 - 10) = 24 - 4 = 2

-----------------------------------------------------------------------------------------
### Step 24: Create the Dynamic Cohort Retention Matrix

Insert a **PivotTable** using the Power Pivot Data Model and arrange the fields:

| Area | Field | Purpose |
| :--- | :--- | :--- |
| **Rows** | `First_purchase_date` (Year & Month) | Cohort acquisition period |
| **Columns** | `Cohort_month` | Months onward since first purchase (`0, 1, 2...`) |
| **Values** | Count of `customer_unique_id` | Active customers in each cohort month |

![Dynamic cohort retention Pivot Table](Assets/24_load_to_customer_retention_pivot_table_and_change_field.jpg)

**Reading the matrix:**
- **Column 0:** Initial customer count for each cohort (e.g., `2017 Jan` = 786 customers, `2017 Feb` = 1,715).
- **Columns 1–20:** Number of customers from that cohort still ordering after `N` months.
- **Grand Total:** 96,263 total customers across all cohorts.

-----------------------------------------------------------------------------------------
### Step 25: Use Distinct Count for Unique Customers

In the PivotTable, verify the field layout and change the aggregation method:

| PivotTable Area | Field |
| :--- | :--- |
| **Rows** | `First_purchase_date` → Grouped by **Year** and **Month** |
| **Columns** | `Cohort_month` |
| **Values** | `customer_unique_id` |

1. Click the dropdown next to **Values** → **Value Field Settings…**
2. Under **Summarize Values By**, select **Distinct Count**
3. Click **OK**

![Set Distinct Count for customer_unique_id](Assets/25_change_to_distinct_count.jpg)

> **Important Note:** Always use **Distinct Count** for `customer_unique_id`. Because the dataset contains one row per order, using standard `Count` would count orders instead of unique customers and overstate cohort sizes and retention.

> **Power Pivot advantage:** `Distinct Count` is only available in standard Excel PivotTables when the data is loaded into the **Data Model**—which is another reason the Power Pivot workflow is required here.

-----------------------------------------------------------------------------------------
### Step 26: Format the Cohort Matrix

After switching to **Distinct Count**, confirm the updated totals reflect unique customers rather than total order rows:

- **Grand Total:** `94,990` unique customers 
- **Row labels:** Cohort Year & Month (`First_purchase_date`)
- **Column labels:** `Cohort_month` (`0` to `20`)
- **Values:** Distinct Count of `customer_unique_id`

![Format final cohort analysis table](Assets/26_format_piovt_table.jpg)

**Formatting checklist:**
- Center-align column headers (`0, 1, 2, ... 20`).
- Adjust column widths and apply a clean PivotTable Style (e.g., blue header/banded style).
- Replace `Distinct Count` in cell A1 with a clearer label such as **Customer Retention Count**.

-----------------------------------------------------------------------------------------
### Step 27: Create the Revenue Retention Table

With the **Customer Retention** Pivot Table finished, copy it and paste a duplicate directly below to build the **Revenue Retention** table:

1. Select the Customer Retention Pivot Table and copy (`Ctrl + C`) → paste (`Ctrl + V`) below it.
2. Rename the top-left header from `Revenue Retention` to **Revenue Retention**.
3. In the new bottom Pivot Table, go to the **PivotTable Fields** pane:
   - Remove `customer_unique_id` from **Values**
   - Drag **`Payment_value`** into **Values**
   - Change the summary calculation to **Sum**
   - Rename the value field to **Revenue Retention**

![Duplicate customer retention table for revenue retention](Assets/27_copy_and_create_revenue_retention.jpg)

-----------------------------------------------------------------------------------------
### Step 28: Build the Revenue Retention Matrix

With the duplicated Pivot Table positioned below the Customer Retention table:

1. In **PivotTable Fields**, uncheck `customer_unique_id`.
2. Check **`Payment_value`** and drag it into **Values**.
3. Open **Value Field Settings** and choose **Sum**.
4. Rename the value field to **Revenue Retention**.
5. Select the table values and apply **Currency** formatting (`$`).

![Configure Revenue Retention table using Sum of Payment_value](Assets/28_use_sum_payment_and_change_to_currency.jpg)

**Final layout:**
- **Rows:** `First_purchase_date` (Year & Month)
- **Columns:** `Cohort_month` (`0` to `20`)
- **Values:** Sum of `Payment_value` (Currency)

> **What this shows:** For every acquisition cohort, column `0` displays the initial revenue generated in the first purchase month, while subsequent columns (`1, 2, ...`) show revenue from retained customers in later months. This complements the **Customer Retention** table above it.

-----------------------------------------------------------------------------------------
### Step 29: Create a Reusable Distinct Customer Count Measure

In the **PivotTable Fields** pane, right-click `olist_customers_dataset` → **Add Measure…** and define a reusable DAX measure:

- **Measure Name:** `Distinct customer count`
- **Formula:**
  ```dax
  Distinct customer count = DISTINCTCOUNT(olist_customers_dataset[customer_unique_id])
  ```
![Create a Reusable Distinct Customer Count Measure](Assets/29_create_distinct_customer_count_measure.jpg)


### **Why use an explicit measure?**
Unlike an implicit PivotTable aggregation, an explicit measure can be reused across multiple Pivot Tables and referenced inside other DAX formulas—for example, to calculate customer retention rates relative to Month 0.

-----------------------------------------------------------------------------------------
### Step 30: Create the Month 0 Baseline Customer Measure

To calculate retention rates, you need each cohort’s initial size (Month 0) as a fixed denominator. Create a new DAX measure on `olist_customers_dataset`:

- **Measure Name:** `Customer count month 0`
- **Formula:**
  ```dax
  Customer count month 0 = 
  CALCULATE(
      [Distinct customer count],
      olist_customers_dataset[Cohort_month] = 0
  )
  ```
  ![Create the Month 0 Baseline Customer Measure](Assets/30_create_customer_count_month_0_measure.jpg)

### **Why this works:**

The Pivot Table columns filter Cohort_month to 0, 1, 2, ...

CALCULATE replaces that column filter with Cohort_month = 0 for this measure only.

Outer row filters (such as First_purchase_date Year/Month) remain active, so each cohort row returns its own Month 0 baseline count.

-----------------------------------------------------------------------------------------
### Step 31: Create the Customer Retention Rate Measure

Create the final DAX measure needed to turn raw customer counts into cohort retention percentages:

- **Measure Name:** `Customer retention rate`
- **Formula:**
  ```dax
  Customer retention rate = 
  DIVIDE(
      [Distinct customer count],
      [Customer count month 0],
      0
  )
  ```
   ![Create the Customer Retention Rate Measure](Assets/31_create_customer_retention_rate_measure.jpg)

### **Why this works:**

Numerator ([Distinct customer count]): Unique customers active in the current Cohort_month (column).

Denominator ([Customer count month 0]): That same cohort’s initial size in Month 0.

DIVIDE(..., 0): Safely handles division by zero or blank values without throwing an error.

The Pivot Table row context (First_purchase_date Year/Month) ensures each cohort divides by its own Month 0 count.

Formatting tip: Select the Pivot Table cells using this measure and format them as Percentage (0.0%) to display retention rates cleanly (e.g., 100.0% in Month 0).

-----------------------------------------------------------------------------------------
### Step 32: Create Total Revenue Measure

Open **Add Measure…** on `olist_customers_dataset`:
- **Measure Name:** `Total Revenue`
- **Formula:**
```dax
Total Revenue = SUM(olist_customers_dataset[Payment_value]) 
```
![Create the Customer Retention Rate Measure](Assets/32_create_total_revenue_measure.jpg)

-----------------------------------------------------------------------------------------
### Step 33: Create the Month 0 Revenue Baseline Measure

To calculate revenue retention rates, create a measure that anchors revenue to each cohort's acquisition month (`Cohort_month = 0`):

- **Table:** `olist_customers_dataset`
- **Measure Name:** `Revenue for month 0`
- **Formula:**
  ```dax
  Revenue for month 0 = 
  CALCULATE(
      [Total Revenue],
      olist_customers_dataset[Cohort_month] = 0
  )
  ```
  ![Create the Month 0 Revenue Baseline Measure](Assets/34_create_revenue_month_0_measure.jpg)

### **Why this works:**

[Total Revenue] sums Payment_value for the current Pivot Table cell context.

CALCULATE replaces the column filter on Cohort_month with 0, returning only Month 0 revenue.

-----------------------------------------------------------------------------------------
### Step 34: Create the Revenue Retention Rate Measure

Create the final DAX measure to turn raw monthly revenue into cohort revenue retention percentages:

- **Table:** `olist_customers_dataset`
- **Measure Name:** `Revenue Retention Rate`
- **Formula:**
  ```dax
  Revenue Retention Rate = 
  DIVIDE(
      [Total Revenue],
      [Revenue for month 0],
      0
  )
  ```
    ![Create the Revenue Retention Rate Measure](Assets/35_create_revenue_retention_rate_measure.jpg)

### **How it works:**

[Total Revenue] sums payments in the current Cohort_month cell.

[Revenue for month 0] locks the denominator to the cohort's initial purchase month (Cohort_month = 0).

DIVIDE(..., 0) prevents division-by-zero errors.

-----------------------------------------------------------------------------------------
### Step 35: Build the Revenue Retention Rate Table

Configure the bottom Pivot Table to display revenue retention percentages:

1. In **PivotTable Fields**, remove the raw `Revenue Retention` value field.
2. Drag **`Revenue Retention Rate`** into the **Values** area.
3. Select the Pivot Table values and format as **Percentage** (`0.00%`).

![Final Revenue Retention Rate table formatted as percentage](Assets/36_use_revenue_retention_rate_and_change_to_percentage.jpg)

**Final cohort analysis outputs:**
- **Top Table (`Customer Retention Rate`):** % of unique customers retained from Month 0 across Months 1–20.
- **Bottom Table (`Revenue Retention Rate`):** % of initial cohort revenue retained from Month 0 across Months 1–20 (e.g., `2017 Jan` starts at `100.00%`, then `0.12%`, `0.08%`, `0.07%`, etc.).

> **Key takeaway:** Both tables are fully dynamic—if new orders are added to the source CSVs, a single **Refresh All** updates Power Query, Power Pivot, and both cohort matrices automatically.

-----------------------------------------------------------------------------------------
### Step 36: Create the Customer Churn Measure

Create a DAX measure that derives churn from the existing customer retention rate:

- **Table:** `olist_customers_dataset`
- **Measure Name:** `Customer churn`
- **Formula:**
  ```dax
  Customer churn = 1 - [customer retention rate]
  ```
 ![Create the Customer Churn Measure](Assets/37_create_customer_churn_measure.jpg) 

### **How it works:**

Month 0: Retention is 100% → Churn = 0.00%.

Month 1+: Churn = 1 - Retention Rate, representing the percentage of the original cohort that did not generate an order in that elapsed month.

Reuses [customer retention rate] dynamically, so any refresh or filter automatically updates churn as well.

-----------------------------------------------------------------------------------------
### Step 37: Build the Customer Churn Table

Create the final Pivot Table to track monthly cohort churn:

1. Copy and paste the Pivot Table below the Revenue Retention Rate table.
2. Rename the top-left header to **customer churn**.
3. In **PivotTable Fields**, remove the previous value field and drag **`customer churn`** into **Values**.
4. Format the values as **Percentage** (`0.00%`).

![Final Customer Churn Pivot Table formatted as percentage](Assets/38_use_customer_churn_measure.jpg)

**How to read the table:**
- **Month 0:** `0.00%` churn (the entire cohort is active at acquisition).
- **Months 1–20:** Percentage of the Month 0 cohort that did not retain in that month (`1 - [customer retention rate]`).
- **Grand Total row:** Overall churn progression across the dataset (`0.00%` in Month 0 up to `100.00%` in Month 20).

-----------------------------------------------------------------------------------------

## Final Project Summary

You now have a fully dynamic Excel cohort analysis workbook built without macros or manual range updates:

| Output Table | Metric Tracked | Key DAX Measure(s) |
| :--- | :--- | :--- |
| **Customer Retention** | Unique active customers per cohort month | `[Distinct customer count]`, `[Customer count month 0]` |
| **Customer Retention Rate** | % of cohort retained over time | `[customer retention rate]` |
| **Revenue Retention** | Total payment value per cohort month | `[Total Revenue]` |
| **Revenue Retention Rate** | % of Month 0 revenue retained | `[Revenue for month 0]`, `[Revenue Retention Rate]` |
| **Customer Churn** | % of cohort inactive in each period | `[Customer churn]` |

> **Refresh workflow:** Whenever new CSV data is added to the source folder, click **Data → Refresh All** to update Power Query, recalculate Power Pivot DAX measures, and refresh all cohort matrices automatically.

-----------------------------------------------------------------------------------------