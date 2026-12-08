# Indian UPI Payment Failure and Transaction Reliability Analysis

## Project Overview

An end-to-end data analytics project examining India's UPI payment performance and reliability using publicly available monthly bank-level performance data from the National Payments Corporation of India (NPCI).

The analysis covers April 2024 to March 2026, focusing on transaction approvals, business and technical declines, bank performance, debit reversals and data quality.

## Business Problem

Payment reliability is important to banks and digital payment stakeholders. Variations in approval rates, technical declines and debit reversal outcomes can affect the overall performance of the payment ecosystem.

This project examines monthly UPI performance to identify reliability patterns, compare participating banks and assess the quality and coverage of reported data.

## Project Solution

The project uses Python, SQL and Power BI to prepare, analyse and visualise monthly UPI performance data.

The analysis evaluates transaction reliability, bank-level technical performance, reversal outcomes and reporting completeness through an interactive five-page Power BI dashboard.

## Data Source

- Source: National Payments Corporation of India (NPCI)
- Reporting period: April 2024 – March 2026
- Coverage: 24 monthly reporting periods
- Data type: Aggregate remitter and beneficiary bank-level performance data

## Project Architecture

**NPCI Monthly Reports → Python Data Preparation and Analysis → SQL Analysis → Power BI Dashboard → Business Insights**

## Dashboard Overview

1. **Executive Overview:** UPI transaction volume, value and overall ecosystem performance.
2. **Transaction Reliability:** Approval rates, business declines, technical declines and monthly trends.
3. **Bank Performance:** Bank benchmarking, technical reliability rankings and technical decline contribution.
4. **Debit Reversal Analysis:** Reversal volumes, success rates and review observations.
5. **Data Quality & Coverage:** Reporting completeness, missing values, exceptions and source coverage.

## Dashboard Preview

### 1. Executive Overview
![Executive Overview](screenshots/01_executive_overview.png)

### 2. Transaction Reliability
![Transaction Reliability](screenshots/02_transaction_reliability.png)

### 3. Bank Performance
![Bank Performance](screenshots/03_bank_performance.png)

### 4. Debit Reversal Analysis
![Debit Reversal Analysis](screenshots/04_debit_reversal_analysis.png)

### 5. Data Quality & Coverage
![Data Quality and Coverage](screenshots/05_data_quality_coverage.png)

## Tools & Technologies

- Python
- SQL / MySQL
- Power BI Desktop
- Pandas
- NumPy

## Skills Demonstrated

- Data cleaning and transformation
- Exploratory data analysis
- SQL-based analytical queries
- KPI and performance analysis
- Statistical analysis
- Data visualisation
- Business reporting and insight communication

## Limitation

The analysis uses aggregate monthly bank-level reporting data. It does not contain individual customer or transaction-level records and cannot establish individual transaction failure reasons or actual customer-level financial impact.
