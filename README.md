# Consumer Financing Performance Analysis

An interactive consumer financing performance dashboard developed using **Microsoft Excel** to analyze financing applications and payment records, evaluate business performance, and identify patterns across products, branches, and payment statuses.

## 1. Introduction

Consumer financing businesses generate application and payment data that can provide valuable insights into business performance, financing demand, and payment behavior.

This project focuses on analyzing synthetic consumer financing data through data cleaning, validation, data processing, feature engineering, and exploratory data analysis (EDA).

Using Microsoft Excel, the raw datasets were transformed into structured, analysis-ready data. Two interactive dashboards were then developed to monitor application and payment performance across different business dimensions.

## 2. Problem Statement

The analysis aims to answer several business questions:

- How many financing applications were submitted, approved, rejected, and pending?
- What is the overall financing application approval rate?
- Which financing products generate the highest approved financing value?
- Which branches record the highest number of approved applications?
- How are payment records distributed across different payment statuses?
- How can application and payment performance be monitored through interactive dashboards?

## 3. Skills Demonstrated

- Data Cleaning and Validation
- Data Processing and Transformation
- Feature Engineering
- Exploratory Data Analysis (EDA)
- Excel Formula Development
- Lookup and Reference Operations
- Conditional and Logical Calculations
- Conditional Aggregation
- PivotTable and PivotChart Development
- Interactive Dashboard Development
- Business Performance Analysis
- Business Insight Generation

## 4. Data Overview

The project uses a synthetic consumer financing dataset created for educational and portfolio purposes.

### Dataset Summary

| Attribute | Description |
|---|---:|
| Financing Applications | 1,500 |
| Payment Records | 5,120 |
| Customers | 500 |
| Branches | 15 |
| Financing Product Categories | 5 |

The dataset consists of two primary data tables:

### Application Dataset

Contains financing application information, including:

- Application ID and Contract ID
- Customer information
- Application date
- Financing product
- Branch information
- Financing amount
- Application status

### Payment Dataset

Contains payment transaction information, including:

- Payment ID and Contract ID
- Payment date
- Payment amount
- Due date
- Payment status
- Payment-related information

## 5. Data Preparation

Data preparation was conducted using Microsoft Excel to ensure the datasets were consistent and suitable for analysis.

The process included:

1. Reviewing the structure of the application and payment datasets.
2. Checking data completeness and validating records.
3. Identifying and handling duplicate records.
4. Standardizing data formats and ensuring consistency across tables.
5. Establishing relationships between application and payment records using Contract ID.
6. Processing relevant date and numerical fields.
7. Preparing analysis-ready datasets for dashboard development.

## 6. Excel Functions & Formulas

Various Excel functions were applied to retrieve, process, classify, and summarize financing data.

### 6.1 Lookup & Reference Functions

| Function | Application |
|---|---|
| `XLOOKUP` | Retrieving related information across datasets |
| `VLOOKUP` | Looking up product and reference information |

### 6.2 Logical Functions

| Function | Application |
|---|---|
| `IF` | Applying conditional calculations |
| `IFS` | Classifying records based on multiple conditions |
| `IFERROR` | Handling formula errors and lookup results |

### 6.3 Date & Time Functions

| Function | Application |
|---|---|
| `TEXT` | Formatting date-related information |
| `YEAR` | Extracting the year from date values |
| `EOMONTH` | Processing month-end dates and monthly periods |

### 6.4 Conditional Aggregation Functions

| Function | Application |
|---|---|
| `SUMIFS` | Calculating financing and payment values based on multiple criteria |
| `COUNTIFS` | Counting applications and payment records based on multiple conditions |
| `AVERAGEIFS` | Calculating average values based on specified criteria |

### 6.5 Statistical Functions

| Function | Application |
|---|---|
| `MAX` | Identifying maximum values |
| `MIN` | Identifying minimum values |

## 7. Excel Features & Data Analysis

Several Excel features were used to support data analysis and dashboard development.

| Feature | Purpose |
|---|---|
| PivotTables | Summarizing application and payment data |
| PivotCharts | Visualizing summarized performance metrics |
| Slicers | Creating interactive dashboard filters |
| Conditional Formatting | Highlighting relevant values and performance indicators |
| Data Validation | Supporting data consistency and validation |

## 8. Key Performance Indicators (KPIs)

The analysis focuses on financing application performance and payment performance.

### 8.1 Application Performance

| Application Status | Applications |
|---|---:|
| Approved | 1,024 |
| Rejected | 302 |
| Pending | 174 |
| **Total** | **1,500** |

**Overall Approval Rate: 68.27%**

The approval rate measures the proportion of approved applications relative to total financing applications.

### 8.2 Payment Performance

| Payment Status | Records |
|---|---:|
| Paid On Time | 3,204 |
| Paid Late | 927 |
| Unpaid | 605 |
| Partial | 384 |
| **Total** | **5,120** |

**Paid On Time Rate: 62.58%**

The payment analysis evaluates payment records based on their respective payment statuses.

## 9. Dashboard Analysis & Key Findings

The project includes two interactive dashboards.

### 9.1 Application Performance Dashboard

The dashboard analyzes financing application performance across products, branches, and application periods.
### Application Performance Dashboard
<img width="1012" height="592" alt="Application Performance Dashboard" src="https://github.com/user-attachments/assets/66901188-72e2-49a8-880e-ee233b76fbb1" />

**Key Findings:**

- A total of 1,500 financing applications were analyzed.
- 1,024 applications were approved, resulting in an approval rate of 68.27%.
- Motorcycle Financing recorded the highest approved financing value, reaching Rp5.206 billion.
- Surabaya recorded the highest number of approved applications, with 80 applications.

### 9.2 Payment Performance Dashboard

The dashboard evaluates payment records and monitors payment status distribution.
### Payment Performance Dashboard
<img width="1025" height="597" alt="Payment Performance Dahboard" src="https://github.com/user-attachments/assets/156e285a-4218-43a0-a3f5-80fe793ab308" />

**Key Findings:**

- A total of 5,120 payment records were analyzed.
- 3,204 payment records were categorized as Paid On Time.
- Paid On Time represented 62.58% of total payment records.
- The remaining records consisted of Paid Late, Unpaid, and Partial payments.

## 10. Dashboard Features

Both dashboards were developed using Excel PivotTables, PivotCharts, and Slicers.

**Application Performance Dashboard**
- Financing application overview
- Application status distribution
- Approval rate analysis
- Financing product performance
- Branch performance
- Interactive filtering using Slicers

**Payment Performance Dashboard**
- Payment record overview
- Payment status distribution
- Payment performance analysis
- Payment trends and comparisons
- Interactive filtering using Slicers

These dashboards enable users to explore different business dimensions and monitor financing performance dynamically.

## 11. Business Insights

Based on the analysis, several insights can be identified:

1. **Application Performance:** The overall approval rate reached 68.27%, with 1,024 approved applications out of 1,500 applications.
2. **Product Performance:** Motorcycle Financing generated the highest approved financing value, indicating its significant contribution to the financing portfolio.
3. **Branch Performance:** Surabaya recorded the highest number of approved applications, with 80 applications.
4. **Payment Performance:** Paid On Time records accounted for 62.58% of all payment records. The remaining payment statuses provide opportunities for further payment performance evaluation.

These findings provide an overview of application outcomes, product contributions, branch performance, and payment behavior.

## 12. Project Limitations

- The dataset is synthetic and does not represent actual consumer financing transactions.
- The analysis is based on the available application and payment records.
- Payment records represent the records included in this simulated dataset, not a complete real-world financing repayment history.
- The analysis focuses on descriptive business performance and does not establish causal relationships.

## 13. Conclusion

This project demonstrates the use of Microsoft Excel for transforming raw consumer financing data into structured information and meaningful business insights.

Through data preparation, Excel formula development, PivotTable analysis, and interactive dashboard creation, the project provides an overview of financing application and payment performance.

The project strengthened practical skills in data processing, formula development, exploratory data analysis, business performance monitoring, and interactive dashboard development using Microsoft Excel.

## 14. Project Contents

The repository contains the following project deliverables:

- `README.md` — Project documentation.
- `workbook/` — Excel workbook containing processed datasets, calculations, PivotTables, and interactive dashboards.
- `dashboard/` — Dashboard screenshots.
- `documentation/` — Detailed project report in PDF format.
- `dataset/` — Dataset documentation and information.

---

**Project Category:** Data Analytics & Business Intelligence  
**Tools:** Microsoft Excel  
**Dataset:** Synthetic Consumer Financing Dataset  
**Data Coverage:** 1,500 Applications and 5,120 Payment Records

*Note: This is an independent portfolio project using synthetic data for educational and demonstration purposes.*

## Project Deliverables
- Excel Workbook
- Project Report (PDF)
- Interactive Application Performance Dashboard
- Interactive Payment Performance Dashboard
