# Finance ERP Analytics and Automation

This project simulates finance operations based on SAP ERP Financial Accounting and Procure-to-Pay (P2P) concepts. Synthetic supplier, purchase order, goods receipt, invoice, and payment data flow through Excel VBA controls into financial analytics, exception reports, and SLA/KPI results. It uses no live SAP connection.

## SAP and VBA in this project

**SAP** is enterprise resource planning (ERP) software used to connect business processes and records. In finance, SAP can manage supplier master data, purchase orders, goods receipts, invoices, and payments. This project uses SAP-inspired data structures and P2P controls to simulate that workflow with sample files.

**VBA** (Visual Basic for Applications) is the programming language built into Microsoft Excel. The workbook macros verify source tables, validate invoice references, detect duplicates, perform three-way matching, prepare exception reports, calculate finance metrics, and generate KPI summaries. VBA automates the Excel simulation; it does not operate SAP.

## Quick tutorial

1. Open `workbooks/Finance_Automation.xlsm` in desktop Excel and enable macros if prompted.
2. Review the `Suppliers`, `Purchase Orders`, `Goods Receipts`, `Raw Invoices`, and `Payments` sheets.
3. Run `CheckSourceData` to verify the required source tables.
4. Run `RunFullAutomation` to perform the checks and refresh the reports.
5. Review the `Validation Results`, `Duplicate Results`, `Matching Results`, `Exceptions`, `Finance Analytics`, and `KPI Summary` sheets.

The separate Python generator can create a small fictional CSV dataset: `python src/ingestion/generate_data.py --output-dir data/generated`. It refuses to overwrite existing files unless `--force` is supplied.

## Verified project results

These results are from the supplied workbook and dashboard design. All records are synthetic; figures are for the reporting date 30 November 2026.

### Data processing

- Processed 1,520 invoices, 1,500 purchase orders, 1,500 goods receipts, 1,244 payment transactions, and 100 supplier records.
- 1,420 invoices passed all financial controls; 100 require further investigation.
- Overall invoice control pass rate: **93.42%**.

### Invoice validation and exceptions

- 20 duplicate invoice groups involving 40 invoice records.
- 15 missing supplier references and 15 missing purchase order references.
- 15 quantity mismatches and 15 unit price mismatches identified through three-way matching.

### Financial analytics

- Posted invoice value: **LKR 612,225,593**.
- Payments: **LKR 467,467,990**.
- Outstanding accounts payable: **LKR 144,757,603**.
- Overdue balance: **LKR 95,935,593** across **190 overdue invoices**.
- Balance reconciliation difference: **LKR 0**.

### Operational performance

- Processed invoices: **1,311**; pending invoices: **109**.
- Fully paid: **1,001**; partially paid: **15**; unpaid posted: **295**.

### SLA and KPI analysis

- SLA-compliant completed invoices: **868**; completed invoices breaching SLA: **443**.
- SLA compliance: **66.21%**, against a **95%** target; variance: **-28.79 percentage points**.
- Average invoice processing time: **3.25 calendar days**.
- Q1 SLA baseline: **70.83%**.

Detailed figures are in [validation results](tests/validation_results.md).

## Power BI dashboard design

The supplied image is the Power BI dashboard design preview, showing summary finance KPIs, payment status, SLA compliance, control status, and invoice exceptions. Power BI report development is in progress; a native `.pbix` file is not included yet.

![Finance Operations and ERP Analytics Power BI dashboard preview](reports/screenshots/finance_dashboard_preview.png)

## Key features

- SAP ERP-inspired Procure-to-Pay process simulation.
- Supplier master data and purchase order validation.
- Automated duplicate invoice detection.
- Three-way matching of purchase orders, goods receipts, and supplier invoices.
- Consolidated financial exception reporting and accounts payable aging analysis.
- Financial balance reconciliation.
- SLA and operational KPI monitoring.
- Excel macro and VBA reporting automation with one-click pipeline execution.
- Power BI financial dashboard design and development.

## Technology stack

- Microsoft Excel, Excel Macros, and VBA.
- SAP ERP Financial Accounting and Procure-to-Pay concepts.
- Python for synthetic data generation.
- Power BI dashboard design, with Power Query and DAX for report modeling.
- Git and GitHub.

## Business value

- Reduces repetitive manual finance reporting through Excel VBA automation.
- Supports accurate reporting with invoice validation and reconciliation controls.
- Helps identify potential duplicate payments and invoice discrepancies.
- Improves visibility into supplier liabilities and overdue payments.
- Supports operational monitoring through SLA and KPI reporting.
- Demonstrates ERP finance concepts in a shared services analytics setting.

## Data privacy and project scope

The project uses synthetic financial datasets. It contains no confidential banking, customer, or organizational data. SAP Financial Accounting and P2P processes are simulated through Excel VBA and analytical workflows; the project does not connect to or execute transactions in a live SAP system.

## Repository structure

```text
finance-erp-analytics-automation/
|-- config/
|-- data/
|   `-- raw/
|       |-- Finance_Operations_Starter.xlsx
|       |-- suppliers.csv
|       |-- purchase_orders.csv
|       |-- goods_receipts.csv
|       |-- invoices.csv
|       `-- payments.csv
|-- docs/
|   |-- data_dictionary.md
|   `-- erp_workflow.md
|-- reports/
|   `-- screenshots/
|       `-- finance_dashboard_preview.png
|-- src/
|   |-- automation/
|   |   `-- FinanceAutomation.bas
|   |-- ingestion/
|   |   `-- generate_data.py
|   `-- transformations/
|-- tests/
|   `-- validation_results.md
|-- workbooks/
|   `-- Finance_Automation.xlsm
|-- .gitignore
`-- README.md
```
