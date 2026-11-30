# Sales & Operations MIS Reporting | Advanced Excel

An end-to-end **Sales & Operations Management Information System (MIS)** reporting project built in Microsoft Excel. The workbook demonstrates data cleaning, operational KPI tracking, daily/weekly/monthly reporting, employee productivity analysis, and lookup/date functions.

> **Dataset note:** This project uses a synthetic practice dataset. It does not contain real customer or company information.

## Project Objective

Convert raw order-level data into structured operational reports that help managers monitor:

- Order intake and completion
- Pending and in-progress workload
- Order value
- Weekly employee output
- Monthly order trends and completion rates
- Employee department information
- Order ageing and business-day processing concepts

## Tools & Excel Functions

- Microsoft Excel (Excel Tables, formulas, structured references)
- `COUNTIF` and `COUNTIFS`
- `SUMIF` and `SUMIFS`
- `IF` and `IFERROR`
- `XLOOKUP`
- `TODAY`
- `MONTH`, `YEAR`, `TEXT`, `EDATE`
- `NETWORKDAYS`
- Excel reporting sheets and reusable formula guides

## Workbook Contents

| Worksheet | Purpose |
|---|---|
| `Raw_Data` | Original source data, including deliberate duplicate records for cleaning practice |
| `Read_Me` | Workbook orientation and usage notes |
| `Cleaned_Data` | Cleaned order-level dataset, formatted as the Excel table `Orders` |
| `Employee_Master` | Employee ID and department reference table, named `Employees` |
| `Employee_Lookup` | XLOOKUP practice for returning an employee's department |
| `Daily_MIS` | Daily orders received, completion-date counts, open orders from each intake date, and order value received |
| `Weekly_MIS` | Weekly order volume, current status counts, and order value |
| `Weekly_Employee_Output` | Weekly employee-wise order volume, completed/open workload, and order value |
| `Monthly_MIS` | Monthly order intake, completed orders from each intake cohort, completions occurring in each calendar month, open intake cohort, order value, and completion rate |

## Reporting Logic

### Daily MIS
- **Orders Received:** counts orders by `Order Date`.
- **Orders Completed on Date:** counts records by `Completion Date`.
- **Open Orders Received:** counts Pending and In Progress orders from the selected intake date using their current status.
- **Order Value Received:** sums order value by intake date.

### Weekly MIS
- Uses the `Order Week` field in the source data.
- Reports orders received, current Completed status, current open status (Pending + In Progress), and order value.
- `Weekly_Employee_Output` breaks these measures down by employee.

### Monthly MIS
- Uses month-start dates and date boundaries to report each month.
- **Completed from Month Cohort:** orders received in that month that currently have Completed status.
- **Completed on Calendar Month:** orders whose completion date falls in that month.
- **Open Orders from Month Cohort:** orders received in that month that are currently Pending or In Progress.
- **Completion Rate:** completed-from-cohort divided by orders received in the cohort.

## Data Definitions & Assumptions

- The raw sheet contains 1,010 data rows, including 10 deliberate duplicate records for practice.
- The cleaned sheet contains 1,000 order records after duplicate removal.
- The cleaned Excel table is named `Orders`; the employee reference table is named `Employees`.
- Open orders are defined as **Pending + In Progress**.
- The workbook uses the dataset's existing `Order Week` field. Confirm its week-number convention before comparing it with another reporting system.
- The monthly completion rate is a cohort measure: current Completed status among orders received in that month divided by orders received in that month.
- The workbook contains order dates from 2025. `TODAY()`-based ageing/SLA calculations are dynamic and therefore show ageing relative to the date the workbook is opened, not a historical snapshot as of 2025.
- `NETWORKDAYS` excludes Saturdays and Sundays. Public holidays are excluded only if a holiday range is supplied.
- Current status fields do not preserve status-change history. Therefore, historical daily/weekly/monthly open-order snapshots cannot be reconstructed from this dataset; open-order counts represent current status grouped by original intake date/week/month.
- Missing Region/Remarks values are retained with explicit placeholder values where provided by the cleaned dataset; do not interpret `Unknown` as an actual geographic region.
- Currency values are displayed as order-value amounts from the synthetic dataset; they are not verified business revenue.

## How to Use

1. Download the Excel workbook from this repository.
2. Open it in Microsoft Excel (desktop or Excel for the web).
3. Start with `Read_Me` and `Formula_Guide`.
4. Review `Raw_Data` and `Cleaned_Data` to understand the data preparation.
5. Review `Daily_MIS`, `Weekly_MIS`, `Weekly_Employee_Output`, and `Monthly_MIS`.
6. Change sample dates or employee IDs in lookup/reporting areas only if you want to practise adapting the formulas.
7. If you append new records, add them to the `Orders` Excel table and extend the reporting date/week/month ranges as needed.
8. Use **Data → Refresh All** if you also add PivotTables or PivotCharts in your own version.

## Key Portfolio Skills Demonstrated

- Data quality checks and duplicate removal
- Structured Excel tables and references
- Daily, weekly, and monthly MIS reporting
- Multi-criteria counting and summation
- Employee master lookup
- Date-based reporting and business-day calculations
- Operational workload and completion-rate monitoring
- Translating raw data into management reporting outputs

## Suggested Future Enhancements

- Add a management dashboard with KPI cards and charts linked to report tables.
- Add formula-driven dropdown filters for Department, Region, Order Status, and Employee ID.
- Add Power Query steps to automate repeatable data cleaning.
- Add a holiday calendar to `NETWORKDAYS`.
- Add a historical status log to calculate true as-of-date backlog and SLA performance.
- Add exception reporting for overdue orders and missing/inconsistent fields.
- Rebuild the reporting model in Power BI and connect it to a refreshable data source.

## Repository Structure

```text
Sales-Operations-MIS-Reporting/
├── README.md
├── Sales_Operations_MIS_Daily_Weekly_Monthly_Reports.xlsx
└── .gitignore
```

## Disclaimer

This is an educational portfolio project built with synthetic data. It is not an official report, production MIS system, or representation of any employer's internal processes.
