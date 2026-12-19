
# UPI Transactions & Balance Analysis - Power BI

### Dashboard Link: https://app.powerbi.com/view?r=eyJrIjoiMTY4YjVkZmEtNmE4MS00M2ZlLTk0ZmYtNGYyYzRkM2QyMTIxIiwidCI6IjBmNjEyZWJkLTJhZWItNGI1MS1iMmU2LThiMzUxODQyZjI0MiJ9

## Problem Statement

This project focuses on analyzing digital payment transactions using Microsoft Power BI to understand transaction amounts, remaining balances, customer demographics, banking activity, payment preferences and merchant performance.

The primary objective is to provide an interactive analytical dashboard that enables users to analyze monthly transaction patterns and recorded balance values across different categories.

The project incorporates advanced Power BI features such as Bookmarks, Bookmark Navigator, synchronized slicers, conditional formatting and matrix visualization.

## Tools & Technologies Used

- **Microsoft Excel:** Source dataset.
- **Microsoft Power BI Desktop:** Data modeling and dashboard development.
- **Power Query Editor:** Data preparation and transformation.
- **DAX:** Analytical calculations and calculated columns.
- **Power BI Bookmarks:** Saving different visual states.
- **Bookmark Navigator:** Switching between different chart views.
- **Sync Slicers:** Synchronizing filters across report pages.
- **Conditional Formatting:** Highlighting values in matrix visuals.

## Dataset Description

The dataset contains 20,000 transaction records and 20 columns.

| Column | Description |
|---|---|
| TransactionID | Unique transaction identifier |
| TransactionDate | Transaction date |
| Amount | Recorded transaction amount |
| BankNameSent | Sending bank |
| BankNameReceived | Receiving bank |
| RemainingBalance | Recorded remaining balance |
| City | Transaction city |
| Gender | Customer gender |
| TransactionType | Payment or Transfer |
| Status | Success or Failed |
| TransactionTime | Transaction time |
| DeviceType | Device used for the transaction |
| PaymentMethod | Method used for payment |
| MerchantName | Merchant associated with the transaction |
| Purpose | Purpose of the transaction |
| CustomerAge | Customer age |
| PaymentMode | Instant or Scheduled |
| Currency | Transaction currency |
| CustomerAccountNumber | Customer account identifier |
| MerchantAccountNumber | Merchant account identifier |

### Dataset Overview

| Attribute | Value |
|---|---:|
| Total Transactions | 20,000 |
| Total Columns | 20 |
| Unique Transaction IDs | 20,000 |
| Missing Values | 0 |
| Exact Duplicate Records | 0 |
| Cities | 4 |
| Banks | 4 |
| Merchants | 5 |
| Currencies | 4 |
| Customer Age Range | 20–59 |
| Year | 2024 |

## Project Workflow

```text
UPI Transactions Excel Dataset
             |
             v
Power BI Data Preparation
             |
             v
Data Modeling & Customer Segmentation
             |
             v
DAX Calculations
             |
             v
Monthly Transaction & Balance Analysis
             |
             v
Bookmarks + Bookmark Navigator
             |
             v
Synchronized Slicers & Matrix Visualization
```

## Steps Followed

### Step 1: Data Import

The UPI Transactions Excel dataset was used as the source for Power BI reporting.

### Step 2: Data Quality Assessment

The dataset was inspected for missing values, duplicates and inconsistent data.

The following observations were identified:

- No missing values.
- No exact duplicate records.
- All transaction IDs are unique.
- No negative transaction amounts.
- No negative remaining balance values.
- Transactions are recorded in four different currencies.

### Step 3: Data Preparation

The following preparation steps can be used to reproduce the analysis:

- Verify column quality and distribution.
- Convert TransactionDate into Date format.
- Convert TransactionTime into Time format.
- Convert Amount and RemainingBalance into decimal numeric types.
- Convert CustomerAge into a whole number.
- Standardize categorical fields.
- Create or verify the Age Group field.

The original Power Query transformation sequence could not be independently verified from the report metadata.

### Step 4: Data Modeling

The analytical report uses a table named `UPI Transactions`.

An additional analytical field named `Age Group` is used for customer segmentation.

The report also uses the Month level of the TransactionDate date hierarchy.

## DAX Measures & Calculated Columns

The following two measures are explicit equivalents of the aggregations identified in the original Power BI visuals.

### 1. Total Transaction Amount

```dax
Total Transaction Amount =
SUM('UPI Transactions'[Amount])
```

**DAX Function Used:**

- SUM()

**Purpose:**

- Calculate the sum of recorded transaction amounts.
- Analyze monthly transaction values.
- Compare transaction amounts within the current filter context.

**Visuals Used:**

- Transactions by Month Line Chart
- Transactions by Month Column Chart
- Transaction Matrix

The measure includes recorded amounts for both successful and failed transactions unless additional filters are applied.

### 2. Total Remaining Balance

```dax
Total Remaining Balance =
SUM('UPI Transactions'[RemainingBalance])
```

**DAX Function Used:**

- SUM()

**Purpose:**

- Calculate the sum of recorded balance observations.
- Analyze monthly recorded balances.
- Compare balance values across different categories.

**Visuals Used:**

- Balance by Month Line Chart
- Balance by Month Column Chart
- Transaction Matrix

This calculation represents the sum of recorded balance observations, not the actual closing balance of all customer accounts.

### 3. Age Group

The following illustrative calculated column groups customers into age categories.

```dax
Age Group =
SWITCH(
    TRUE(),
    ISBLANK('UPI Transactions'[CustomerAge]), BLANK(),
    'UPI Transactions'[CustomerAge] < 30, "20-29",
    'UPI Transactions'[CustomerAge] < 40, "30-39",
    'UPI Transactions'[CustomerAge] < 50, "40-49",
    "50-59"
)
```

**DAX Functions Used:**

- SWITCH()
- TRUE()
- ISBLANK()
- BLANK()

**Purpose:**

- Perform demographic segmentation.
- Analyze transactions across different age categories.
- Enable age-based interactive filtering.

The original Age Group boundaries could not be verified. The above age categories are illustrative.

## Additional Recommended DAX Measures

The following measures are proposed enhancements to the existing report.

### 1. Transaction Count

```dax
Transaction Count =
DISTINCTCOUNT('UPI Transactions'[TransactionID])
```

### 2. Successful Transactions

```dax
Successful Transactions =
CALCULATE(
    [Transaction Count],
    KEEPFILTERS(
        'UPI Transactions'[Status] = "Success"
    )
)
```

### 3. Failed Transactions

```dax
Failed Transactions =
CALCULATE(
    [Transaction Count],
    KEEPFILTERS(
        'UPI Transactions'[Status] = "Failed"
    )
)
```

### 4. Transaction Success Rate

```dax
Transaction Success Rate =
DIVIDE(
    [Successful Transactions],
    [Transaction Count],
    0
)
```

The resulting measure should be formatted as a percentage.

### 5. Currency-Safe Transaction Amount

```dax
Transaction Amount (Single Currency) =
IF(
    HASONEVALUE('UPI Transactions'[Currency]),
    [Total Transaction Amount],
    BLANK()
)
```

This measure avoids displaying a combined monetary total when multiple currencies are present in the current filter context.

A single-select Currency slicer is recommended for consistent monetary comparisons across months.

# Dashboard Development

The Power BI report consists of two pages.

1. Monthly Transaction & Balance Analysis
2. Detailed Transaction Matrix

# Page 1: Monthly Transaction & Balance Analysis

The first page contains four charts that display monthly transaction amounts and remaining balance observations.

## 1. Transactions by Month - Line Chart

**Visual Type:** Line Chart

**X-Axis:**

- TransactionDate Month

**Y-Axis:**

- Sum of Amount

**DAX Measure:**

```dax
Total Transaction Amount =
SUM('UPI Transactions'[Amount])
```

**Purpose:**

- Analyze monthly transaction amounts.
- Visualize transaction patterns.
- Understand changes across months.

The visual uses a smooth line, markers and area fill.

<img width="899" height="490" alt="image" src="https://github.com/user-attachments/assets/bfa3b0c2-23af-45c9-aea6-e8825c030c7e" />

## 2. Transactions by Month - Column Chart

**Visual Type:** Column Chart

**X-Axis:**

- TransactionDate Month

**Y-Axis:**

- Sum of Amount

**Purpose:**

- Compare individual monthly transaction amounts.
- Provide an alternative representation of the transaction line chart.

<img width="892" height="491" alt="image" src="https://github.com/user-attachments/assets/2a2a7156-ecc3-4e6f-8a6c-7268506a92a2" />

## 3. Balance by Month - Line Chart

**Visual Type:** Line Chart

**X-Axis:**

- TransactionDate Month

**Y-Axis:**

- Sum of RemainingBalance

**DAX Measure:**

```dax
Total Remaining Balance =
SUM('UPI Transactions'[RemainingBalance])
```

**Purpose:**

- Visualize monthly patterns in recorded balance values.
- Compare balance observations over the reporting period.

<img width="886" height="492" alt="image" src="https://github.com/user-attachments/assets/4fe4a0a3-392f-4fa1-8a7e-c77d658efa33" />

## 4. Balance by Month - Column Chart

**Visual Type:** Column Chart

**X-Axis:**

- TransactionDate Month

**Y-Axis:**

- Sum of RemainingBalance

**Purpose:**

- Compare monthly balance totals.
- Provide an alternative visual representation of the balance line chart.

<img width="904" height="501" alt="image" src="https://github.com/user-attachments/assets/9fe5b181-06ff-4c92-affa-f07bdea219c4" />

## Bookmark Navigator

One of the key features of this project is the implementation of Power BI Bookmarks and Bookmark Navigator.

Four bookmarks were created:

| Bookmark | Visual Displayed |
|---|---|
| Line Chart Amount | Monthly Transaction Amount Line Chart |
| Column Chart Amount | Monthly Transaction Amount Column Chart |
| Line Chart Balance | Monthly Balance Line Chart |
| Column Chart Balance | Monthly Balance Column Chart |

### Bookmark Implementation

- Four charts were positioned within the same report canvas area.
- Separate bookmarks were created for each chart.
- Each bookmark displays its associated chart and hides the remaining three charts.
- Bookmark Navigator allows users to switch between the four chart views.

### Benefits

- Reduces dashboard clutter.
- Improves user interaction.
- Allows users to switch between chart types.
- Supports multiple analytical perspectives within a single report page.

### Bookmark Navigator Snapshot

<img width="322" height="47" alt="image" src="https://github.com/user-attachments/assets/5a2f25ca-a1a2-42bb-a8c9-5aa67e6cae7f" />

# Page 2: Detailed Transaction Matrix

The second page focuses on detailed transaction and recorded balance analysis.

## Matrix Visualization

**Visual Type:** Matrix

**Rows:**

- TransactionDate Month

**Columns:**

- City
- Currency

**Values:**

- Sum of Amount
- Sum of RemainingBalance

**DAX Measures Used:**

```dax
Total Transaction Amount =
SUM('UPI Transactions'[Amount])
```

```dax
Total Remaining Balance =
SUM('UPI Transactions'[RemainingBalance])
```

### Purpose

- Analyze monthly transaction amounts by city.
- Compare transaction values within each currency.
- Examine recorded balance observations.
- Provide detailed multidimensional analysis.

## Conditional Formatting

Conditional formatting was applied to the transaction amount values in the matrix.

A white-to-light-pink background color gradient was used to visually highlight higher transaction amounts.

Row and column subtotals were disabled in the saved matrix configuration.

### Benefits

- Improves data readability.
- Highlights higher recorded values.
- Supports easier comparison within the appropriate currency.

### Matrix Snapshot

<img width="897" height="503" alt="image" src="https://github.com/user-attachments/assets/853d4a24-1167-4363-85cf-5647dca5c091" />

## Interactive Slicers & Sync Slicers

Ten dropdown slicers were configured on both report pages.

| Slicer | Purpose |
|---|---|
| Sending Bank | Analyze transactions by sending bank |
| Receiving Bank | Analyze transactions by receiving bank |
| City | Analyze geographical transaction segments |
| Device Type | Analyze device preferences |
| Gender | Analyze demographic categories |
| Age Group | Filter customer age categories |
| Transaction Type | Analyze Payment and Transfer records |
| Purpose | Analyze transaction purposes |
| Payment Method | Analyze payment preferences |
| Merchant Name | Analyze merchant-specific transactions |

### Sync Slicers Implementation

The corresponding slicers on both report pages belong to matching synchronization groups, with field and filter synchronization enabled.

This enables users to apply filters consistently across both pages.

# Insights

The following insights were independently calculated from the original Excel dataset.

## 1. Transaction Status

| Status | Transactions | Percentage |
|---|---:|---:|
| Success | 16,000 | 80% |
| Failed | 4,000 | 20% |

The overall transaction success rate in the dataset is 80%.

## 2. Transaction Type Distribution

| Transaction Type | Transactions |
|---|---:|
| Payment | 10,000 |
| Transfer | 10,000 |

Both transaction types account for 50% of the dataset.

## 3. Currency-wise Transaction Analysis

| Currency | Transactions | Total Recorded Amount |
|---|---:|---:|
| INR | 5,000 | 5,052,564.92 |
| USD | 5,000 | 5,036,738.71 |
| EUR | 5,000 | 4,875,336.23 |
| GBP | 5,000 | 4,907,634.17 |

All four currencies have an equal number of transactions.

Amounts are reported separately because different currencies cannot be directly combined without exchange-rate conversion.

## 4. Currency-wise Remaining Balance

| Currency | Sum of Recorded Remaining Balances |
|---|---:|
| INR | 24,886,841.62 |
| USD | 25,310,127.78 |
| EUR | 24,909,190.41 |
| GBP | 25,304,657.61 |

These figures represent aggregated balance observations rather than closing account balances.

## 5. City-wise Transaction Distribution

| City | Transactions | Currency |
|---|---:|---|
| Delhi | 5,000 | USD |
| Mumbai | 5,000 | INR |
| Bangalore | 5,000 | EUR |
| Hyderabad | 5,000 | GBP |

Each city accounts for 25% of the source records.

The association between city and currency prevents direct monetary comparisons between cities without conversion.

## 6. Bank-wise Transaction Distribution

| Sending Bank | Transactions |
|---|---:|
| SBI Bank | 5,000 |
| ICICI Bank | 5,000 |
| Axis Bank | 5,000 |
| HDFC Bank | 5,000 |

Each sending bank has 4,000 successful and 1,000 failed transaction records.

## 7. Device Type Distribution

| Device Type | Transactions |
|---|---:|
| Tablet | 6,667 |
| Laptop | 6,667 |
| Mobile | 6,666 |

## 8. Merchant-wise Transaction Distribution

| Merchant | Transactions |
|---|---:|
| Amazon | 4,000 |
| Flipkart | 4,000 |
| Swiggy | 4,000 |
| Zomato | 4,000 |
| IRCTC | 4,000 |

All five merchant categories contribute equally to the dataset.

## 9. Gender Distribution

| Gender | Transactions | Percentage |
|---|---:|---:|
| Male | 10,000 | 50% |
| Female | 10,000 | 50% |

## 10. Payment Mode Distribution

| Payment Mode | Transactions |
|---|---:|
| Instant | 10,000 |
| Scheduled | 10,000 |

The highly balanced distributions reflect this particular project dataset and should not be generalized to actual UPI market usage.

## Skills Demonstrated

- Data Cleaning & Transformation
- Power BI Data Modeling
- DAX Measures
- Calculated Columns
- Filter Context
- Date Hierarchies
- Customer Segmentation
- Line & Column Chart Visualization
- Power BI Bookmarks
- Bookmark Navigator
- Selection Pane
- Sync Slicers
- Matrix Visualization
- Conditional Formatting
- Financial Transaction Analytics

## Project Structure

```text
UPI-Transactions-Analysis/
│
├── README.md
├── UPI+Transactions (1).xlsx
├── UPI Transactions Analysis and Reports.pbix
│
└── Screenshots/
    ├── Bookmark_Navigator.png
    ├── Monthly_Transactions.png
    └── Transaction_Matrix.png
```

## Conclusion

This project demonstrates the use of Microsoft Power BI for analyzing transaction amounts, recorded remaining balances, customer demographics and digital payment distributions.

The dashboard integrates multiple chart representations using Power BI Bookmarks and Bookmark Navigator. Synchronized slicers and conditional formatting further enhance the interactive reporting experience.

The project demonstrates practical skills in DAX calculations, data visualization, interactive dashboard development and advanced Power BI reporting techniques.

---

**Author:** Preetham Chinthakindi

**Tools Used:** Excel | Power BI | Power Query | DAX | Bookmarks | Sync Slicers
