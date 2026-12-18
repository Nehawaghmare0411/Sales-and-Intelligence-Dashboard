## Amazon Sales Analysis & Interactive Dashboard – Excel

An interactive Excel dashboard built to analyze retail sales performance, order trends, delivery efficiency, and cancellation patterns using Excel formulas, Pivot Tables, Pivot Charts, and Slicers.

## 📌 Project Background

Retail businesses generate large amounts of transactional data every day. However, raw sales data does not always provide meaningful insights for business decision-making.

Imagine working as a Data Analyst for an online retail business. The management wants to understand:

- Which regions generate the highest revenue?
- Which product categories contribute the most to sales?
- How many orders are successfully delivered, cancelled, or pending?
- How efficiently are orders being delivered?
- How many orders are delivered within two days?
- What patterns can be identified in order cancellations?

The objective of this project was to transform raw sales transaction data into an interactive Excel dashboard that helps stakeholders monitor business performance and identify improvement opportunities.

## 🎯 Project Goal

To build a dynamic Excel dashboard that converts raw sales data into meaningful business insights and performance indicators.

The dashboard enables users to:

✔ Monitor overall sales and revenue performance.  
✔ Compare sales across different regions and product categories.  
✔ Analyze order delivery status and performance.  
✔ Identify cancelled orders and cancellation trends.  
✔ Track delivery efficiency.  
✔ Explore sales performance using interactive filters and slicers.

## 🗂 Dataset Overview

The project uses a simulated retail sales transaction dataset containing order, customer, product, payment, and delivery information.

**Key Dataset Columns:**

| Column | Description |
|---|---|
| Order ID | Unique order identifier |
| Customer ID | Unique customer identifier |
| Product ID | Unique product identifier |
| Region | Sales region |
| Product Category | Product classification |
| Quantity | Number of units purchased |
| Unit Price | Price per unit |
| Sales Amount | Total order sales value |
| Payment Method | Payment method used |
| Delivery Status | Current order status |
| Courier | Delivery service provider |
| Order Date | Date when the order was placed |
| Delivery Date | Date when the order was delivered |
| Cancel Date | Date when the order was cancelled |

Additional calculated columns were created to support delivery performance and cancellation analysis.

## 🔎 Analytical Approach

The project followed a structured data analytics workflow.

### 1️⃣ Data Cleaning & Preparation

Before performing analysis, the raw dataset was cleaned and prepared.

The cleaning activities included:

- Identifying and removing unnecessary spaces and blank values.
- Checking data consistency across columns.
- Standardizing Region, Payment Method, and Delivery Status.
- Converting date columns into proper Excel date formats.
- Identifying cancelled orders using Cancel Date and Delivery Status.
- Creating validation checks for cancellation dates.
- Reviewing calculated columns for errors and inconsistencies.

This ensured that the dataset was consistent and suitable for further analysis.

### 2️⃣ Data Transformation & Calculated Columns

Additional columns were created using Excel formulas to support business analysis.

**Delivery Performance**

Orders were categorized based on delivery time.

Formula:

`=IF(Delivery Date - Order Date <= 2,"Fast","Slow")`

- Fast: Orders delivered within 2 days.
- Slow: Orders delivered after 2 days.

Missing delivery dates and cancelled orders were handled separately to avoid incorrect delivery calculations.

**Cancellation Identification**

A cancellation flag was created to identify cancelled orders.

Formula:

`=IF([@[Delivery Status]]="Cancelled",1,0)`

**Effective Sales**

To calculate revenue from successfully delivered orders, an additional calculated column was created.

Formula:

`=IF([@[Delivery Status]]="Delivered",[@[Sales Amount]],0)`

This helped separate completed sales from cancelled and undelivered orders.

## 3️⃣ Data Lookup Using XLOOKUP

XLOOKUP was used to retrieve matching information from another worksheet using a common identifier.

Example formula:

`=XLOOKUP(Customer_ID,Customer_Master[Customer_ID],Customer_Master[Customer_Name])`

This simplified cross-sheet analysis by automatically matching Customer IDs with their corresponding customer information.

It also reduced manual searching and made the dataset more informative.

## 4️⃣ Delivery Performance Analysis

Delivery performance was analyzed to understand how efficiently orders were fulfilled.

The analysis included:

- Categorizing deliveries as Fast or Slow.
- Counting orders delivered within two days.
- Comparing delivery performance.
- Calculating delivery efficiency.
- Excluding cancelled and undelivered orders from completed-delivery calculations.

This helped identify potential delays
