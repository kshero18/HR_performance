# HR Workforce Insights Dashboard

An Excel reporting project using the IBM HR Analytics sample. The dashboard shows where employee records flagged for attrition are concentrated across departments and tenure groups. The reporting pack also documents KPI definitions, data quality issues and the source fields used in the analysis.

**[Download the reviewed Excel dashboard](HR_Workforce_Snapshot.xlsx)** · [Source macro-enabled workbook](HR_Dashboard.xlsm) · [Original report export](HR_Monthly_Report_2025_11_24.pdf)

## Findings

| Department | Employee records | Attrition flagged | Attrition share | Mean tenure |
| --- | ---: | ---: | ---: | ---: |
| Human Resources | 63 | 12 | 19.05% | 7.24 years |
| Research & Development | 961 | 133 | 13.84% | 6.86 years |
| Sales | 446 | 92 | 20.63% | 7.28 years |
| **Overall** | **1,470** | **237** | **16.12%** | **7.01 years** |

The under-one-year tenure group had the highest flagged share (16 of 44, or 36.36%). Its small group size matters when interpreting that figure. The dataset represents one extract with no reporting-period dimension. The attrition share uses all employee records as its denominator and supports a snapshot comparison.

## What changed in the reviewed dashboard

The original export included grand totals of 53.52% and 21.38 years because its pivot tables added departmental percentages and average tenures. The reviewed workbook calculates the overall share from the 237 flagged records and 1,470 employee records. Overall tenure comes from the source overview's employee-level mean.

The **Snapshot data** sheet includes counts and formulas behind the charts. The build checks that department, tenure and overtime counts reconcile to the overall figures. The source workbook retains the original issue log, data dictionary and KPI definitions. Its SQL and VBA workflows depend on a configured SQL Server and the referenced views.

## Rebuild the reviewed workbook

```sh
python -m pip install openpyxl xlsxwriter
python build_snapshot.py
```

The script reads cached aggregate values from the source workbook and produces a standalone dashboard that opens without macros or a SQL connection.

[IBM HR Analytics sample on Kaggle](https://www.kaggle.com/datasets/pavansubhasht/ibm-hr-analytics-attrition-dataset)
