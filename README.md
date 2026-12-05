# InvoiceFlow RPA

**V1.0.0 · December 2026**

A UiPath robotic process automation (RPA) proof of concept that validates invoice records, detects duplicates, applies management approval rules, and generates structured Excel reports with financial statistics and charts.

Built as a hands-on software engineering and business process automation project.

## Business problem

Finance teams often need to review invoice records for missing information, invalid amounts, duplicate invoice IDs and approval requirements. InvoiceFlow automates these repetitive checks and records the reason behind each classification so that staff can review the results in Excel. It does not execute payments or grant management approval.

## Features

- Excel invoice ingestion using DataTables and UiPath Workbook activities.
- Field validation for missing invoice IDs, missing suppliers, nonnumeric amounts, and zero or negative amounts.
- Case-insensitive, in-memory duplicate detection with a .NET `HashSet(Of String)`; leading and trailing whitespace is ignored.
- Configurable approval threshold (10,000 TRY in the demonstration).
- Three classifications: Validated, Approval Required and Rejected, with detailed reasons.
- Timestamped Excel reports with five worksheets: All Invoices, Validated, Approval Required, Rejected and Summary.
- Dynamic invoice counts, financial totals using LINQ, and validation/rejection rates.
- Automated Excel formatting, column and row sizing, and two charts: invoice classification (doughnut) and financial comparison (column).
- Execution logging and incremental Git version control.

## Project Demonstration
### Automated Excel Dashboard
![InvoiceFlow RPA Dashboard](Summary_Dashboard.png)

Automatically generated execution summary with invoice
classification, LINQ financial aggregation, financial
statistics and Excel charts.

## Workflow architecture

```mermaid
flowchart TD
    A[Read Excel invoices] --> B[Add Status and Reason columns]
    B --> C{Next invoice?}
    C -->|Yes| D{Fields valid?}
    D -->|No| E[Reject: field validation reason]
    D -->|Yes| F{New invoice ID?}
    F -->|No| G[Reject: duplicate ID]
    F -->|Yes| H{Amount above threshold?}
    H -->|Yes| I[Approval Required]
    H -->|No| J[Validated]
    E --> K[Store classification and reason]
    G --> K
    I --> K
    J --> K
    K --> C
    C -->|No| L[Filter categorized DataTables]
    L --> M[Calculate statistics and LINQ totals]
    M --> N[Export five Excel worksheets]
    N --> O[Apply Excel formatting and charts]
    O --> P[Log report completion]
```

The diagram represents the logical data flow rather than the exact placement of every Studio activity.

## Technology stack

| Technology | Role |
| --- | --- |
| UiPath Studio / Robot | Workflow development and execution |
| VB.NET expressions | Validation, conditions, conversions and data manipulation |
| .NET HashSet | Duplicate detection |
| System.Data.DataTable | In-memory tabular processing |
| LINQ | Financial aggregation with lambda expressions |
| Microsoft Excel | Workbook reporting, formatting and charts |
| Git | Version control and incremental development |

## Demonstration results

The fictional sample dataset contains ten invoice records, including a duplicate ID, a missing supplier, a negative amount, a zero amount and a boundary case at the approval threshold.

| Metric | Result |
| --- | ---: |
| Total records | 10 |
| Validated | 4 |
| Approval required | 2 |
| Rejected | 4 |
| Validated amount | 24,100 TRY |
| Amount awaiting approval | 37,000 TRY |
| Combined field-valid, unique amount | 61,100 TRY |
| Rejection rate | 40% |
| Field and duplicate validation pass rate | 60% |
| Report worksheets | 5 |
| Automatically generated charts | 2 |

The validation pass rate includes invoices that still require management approval. These are demonstration results, not a production benchmark.

## Report structure

| Worksheet | Content |
| --- | --- |
| All Invoices | Complete input records with classification and reason |
| Validated | Field-valid, unique invoices at or below the approval threshold |
| Approval Required | Field-valid, unique invoices above the threshold |
| Rejected | Invalid or duplicate invoices with rejection reasons |
| Summary | Counts, amounts, rates, approval threshold and charts |

## Local setup (for authorized evaluation)

### Requirements

- Windows with UiPath Studio and a working local Robot.
- Microsoft Excel desktop installed for the formatting and chart-generation stage.
- Project activity dependencies restored in Studio. Developed using UiPath Studio Community 2026.10.0 LTS, Windows compatibility and VB.NET expressions.

### Running the workflow

1. Open the project in UiPath Studio using its project file (`project.json` or the project entry offered by Studio).
2. Restore the activity dependencies declared by the project.
3. Place `Invoices.xlsx` in the project root. The worksheet must be named `Invoices`, with the headers `InvoiceID`, `Supplier` and `Amount` in row 1.
4. Create an `Output` directory in the project root if it does not exist. Generated reports are intended to remain outside version control.
5. Close any open report workbooks, open `Main.xaml`, and run the workflow. Dismiss the initialization message if shown.
6. Inspect Studio's Output panel and open the timestamped `Invoice_Report_*.xlsx` file in `Output`.

The original demonstration used a fixed input range of `A1:C11`. Check the Read Range Workbook activity before supplying a different-sized dataset. If that range remains set, records outside it are not processed. However, now the range is empty which allows reading the populated worksheet, but larger inputs must be tested before use.

## Engineering approach

The workflow was constructed manually with technical guidance, validated incrementally and tracked with Git. Development progressed from simple activities to conditional logic, collections, input validation, reporting, LINQ aggregation and automated Excel visualization.

## Scope and limitations

- V1 is a proof of concept, not a production-ready accounts payable system.
- Duplicate detection applies within a single run, only to records that pass field validation. Invoice IDs are assumed to be globally unique within that input.
- The first failed validation rule is recorded, rather than every possible error.
- The sample workbook schema and numeric parsing conventions are expected. Large workloads, empty categories, malformed files, cross-locale currency formats and comprehensive exception recovery have not been established through full testing.
- The workflow does not execute payments, verify supplier identities or replace human management approval.
- Generated reports are local outputs; no production deployment or performance guarantee is claimed.

## Author

Hazem Nemer · Computer Engineer

GitHub: [Justinian-I](https://github.com/Justinian-I)

## Copyright and permissions

Copyright © 2026 Hazem Nemer. All rights reserved.

InvoiceFlow RPA V1 is publicly available for portfolio demonstration and evaluation. Except as permitted by applicable law and GitHub's Terms of Service, no permission is granted to reproduce, modify, redistribute, commercially exploit or sell this software without prior written authorization from the copyright holder. Future editions may be distributed under separate terms.

InvoiceFlow RPA is an independent project and is not affiliated with or endorsed by UiPath. Third-party software and dependencies remain subject to their respective terms and licenses.
