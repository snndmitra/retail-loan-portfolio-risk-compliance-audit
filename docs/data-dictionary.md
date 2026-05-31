# Data Dictionary

## Power BI Tables

| File | Grain | Main use |
| --- | --- | --- |
| `model_base.csv` | One row per loan account | Portfolio KPIs, DPD segmentation, provisions, and risk scoring |
| `exception_register.csv` | One row per flagged loan account | Operational action list |
| `branch_master.csv` | One row per branch | Branch and regional slicing |
| `kyc_aml_cases.csv` | One row per compliance case | AML/KYC workload and case trends |
| `collections_summary.csv` | One row per loan with collection activity | Bounce, partial payment, PTP, and efficiency analysis |

## Model Base Fields

| Field | Description |
| --- | --- |
| `DPD_Bucket` | Current, SMA-0, SMA-1, SMA-2, or NPA classification |
| `Simplified_Stage` | Demonstration staging derived from DPD |
| `KYC_Status` | Valid, due soon, expired, or missing |
| `LTV` | Outstanding principal divided by market value |
| `Provision_Rate` | Simplified rate mapped from DPD bucket |
| `Provision_Amount` | Outstanding principal multiplied by provision rate |
| `Risk_Score` | Weighted exception prioritization score |
| `Priority_Action` | First operational action based on the account rules |
| `Exception_Reason` | Concatenated reasons for review |

The source workbook contains additional raw and quality-control fields. The CSV layer excludes customer names and contact details because they are not required for the dashboard.
