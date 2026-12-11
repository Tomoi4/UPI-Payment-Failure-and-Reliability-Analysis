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

## Analytical Scope

The analysis focuses on aggregate bank-level UPI performance metrics, including transaction approvals, business declines, technical declines, debit reversal outcomes, and data quality reporting. The project evaluates ecosystem reliability trends and benchmark performance across participating banks over a 24‑month reporting period.

## Key Outcomes

- Analysed 24 months of UPI transaction performance data.
- Evaluated approval rates, business declines, and technical failures.
- Compared reliability performance across participating banks.
- Analysed debit reversal trends and customer impact.
- Assessed reporting completeness and data quality.
- Built a five-page interactive Power BI dashboard for stakeholder reporting.

## Key Insights

- Approval rates remained consistently high across most reporting periods.
- Technical decline rates varied significantly between banks.
- Certain institutions contributed disproportionately to total technical failures.
- Debit reversal performance differed across participating banks.
- Data quality coverage varied across monthly reporting periods.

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

## Project Architecture

```mermaid
flowchart TB

A[NPCI Monthly UPI Reports]

A --> B[Python Data Cleaning & Validation]

B --> C[Data Transformation & KPI Creation]

C --> D[SQL Analysis]

D --> E[Power BI Data Model]

E --> F[Executive Overview]
E --> G[Transaction Reliability]
E --> H[Bank Performance]
E --> I[Debit Reversal Analysis]
E --> J[Data Quality & Coverage]

F --> K[UPI Reliability Insights]
G --> K
H --> K
I --> K
J --> K
```

## Limitation

The analysis uses aggregate monthly bank-level reporting data. It does not contain individual customer or transaction-level records and cannot establish individual transaction failure reasons or actual customer-level financial impact.

## References

- National Payments Corporation of India (NPCI): https://www.npci.org.in

- NPCI UPI Product Statistics and Reports: https://www.npci.org.in/what-we-do/upi/product-statistics

- Microsoft Power BI Documentation: https://learn.microsoft.com/power-bi/

- Python Documentation: https://docs.python.org/3/

- Pandas Documentation: https://pandas.pydata.org/docs/

- SQL Documentation: https://dev.mysql.com/doc/
