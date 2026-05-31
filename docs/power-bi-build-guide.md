# Power BI Report Guide

Use a single Power BI report with two pages. This is enough to demonstrate management reporting and operational drill-down without duplicating visuals.

## Data Model

Load the CSV files from `powerbi/data/`.

| Table | Role | Relationship |
| --- | --- | --- |
| `model_base` | Loan-level monthly snapshot | Central fact table |
| `branch_master` | Branch attributes | `branch_master[Branch_ID]` 1:* `model_base[Branch_ID]` |
| `exception_register` | Actionable loan subset | Detail table for exception page |
| `kyc_aml_cases` | Compliance case history | Use for case trend and status visuals |
| `collections_summary` | Loan-level collections summary | Optional drill-through detail |

Add the measures from `powerbi/measures.dax`.

## Page 1: Portfolio Health

Purpose: one-click branch management review.

- Cards: Total Outstanding, NPA Exposure, NPA Ratio, SMA Exposure, Provision Estimate
- Stacked bar: Outstanding by DPD Bucket and Branch Region
- Bar chart: Stressed exposure by Product
- Matrix: Branch, Total Outstanding, NPA Exposure, NPA Ratio, Provision Estimate
- Slicers: Branch Region, Branch ID, Product, DPD Bucket

## Page 2: Compliance & Exceptions

Purpose: focus operational follow-up.

- Cards: Exception Loans, Exception Exposure, Expired KYC Loans, Open AML Loans, High Risk Exceptions
- Column chart: Open compliance cases by Severity
- Line chart: Compliance cases by Case Date
- Bar chart: Exception exposure by Priority Action
- Table: Loan ID, Branch ID, Product, Outstanding, DPD, KYC Status, AML Open Count, LTV, Risk Score, Priority Action, Exception Reason
- Slicers: Priority Action, KYC Status, Case Type, Severity

## Formatting Notes

Use restrained status colors: green for current, amber for SMA, red for NPA or urgent exceptions, and slate for neutral categories. Keep the page background light and use Indian currency formatting for exposure measures.
