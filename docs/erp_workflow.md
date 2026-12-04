# ERP Workflow Simulation

This project models an accounts payable workflow commonly supported by an ERP such as SAP. The data is synthetic and exchanged as Excel tables and CSV files; the project does not connect to SAP or execute SAP transactions.

## Simulated process

1. **Supplier master** - maintain supplier IDs, locations, categories, and payment terms.
2. **Purchase order** - record the approved supplier, requested quantity, unit price, department, and cost center.
3. **Goods receipt** - record the quantity received against the purchase order.
4. **Invoice receipt and processing** - capture the vendor invoice and its dates, amount, supplier, and purchase order reference.
5. **Invoice controls** - check required fields, duplicate supplier invoice references, and supplier/order consistency; perform a three-way match between the purchase order, receipt, and invoice.
6. **Payment and monitoring** - compare payments with invoice balances and review overdue items, processing times, SLA results, and finance KPIs.

## How SAP and VBA fit

SAP is the ERP process model represented by the tables and control logic. In a real organization, SAP may be the source of these records. Here, the supplied starter workbook provides sample records without SAP access. Excel VBA automates checks and report generation in the workbook. The separate Python generator creates a small, fictional CSV sample for practice.

## Run the workbook

Open `workbooks/Finance_Automation.xlsm` in desktop Excel, enable macros if prompted, and run `CheckSourceData` followed by `RunFullAutomation`. Review the `Validation Results`, `Duplicate Results`, `Matching Results`, `Exceptions`, `Finance Analytics`, and `KPI Summary` sheets. Run only on sample or otherwise authorized data.
