# Data Dictionary

The CSV files represent synthetic SAP-style accounts payable and purchasing data. Dates use ISO format (`YYYY-MM-DD`) in generated sample data. Amounts are in Sri Lankan rupees (LKR). The supplied Excel starter workbook contains the original sample data and should be treated as the source of truth for its included workbook analysis.

| File | Purpose | Main fields |
|---|---|---|
| `suppliers.csv` | Supplier master records | `SupplierID`, `SupplierName`, `SupplierCategory`, `SupplierLocation`, `PaymentTermDays`, `RegistrationDate` |
| `purchase_orders.csv` | Approved purchasing commitments | `PurchaseOrderID`, `SupplierID`, `OrderDate`, `Department`, `CostCenter`, `Quantity`, `UnitPrice`, `POAmount`, `Currency` |
| `goods_receipts.csv` | Goods or services received against purchase orders | `ReceiptID`, `PurchaseOrderID`, `ReceiptDate`, `ReceivedQuantity` |
| `invoices.csv` | Accounts payable invoice records | `InvoiceID`, `SupplierInvoiceNumber`, `SupplierID`, `PurchaseOrderID`, invoice and processing dates, quantity, unit price, amount, currency, department, cost center, assignee, and processing status |
| `payments.csv` | Payments made against invoices | `PaymentID`, `InvoiceID`, `PaymentDate`, `PaymentAmount`, `Currency`, `PaymentMethod` |

## Relationships

- `purchase_orders.SupplierID` refers to `suppliers.SupplierID`.
- `goods_receipts.PurchaseOrderID` refers to `purchase_orders.PurchaseOrderID`.
- `invoices.SupplierID` and `invoices.PurchaseOrderID` should refer to the supplier and order records.
- `payments.InvoiceID` refers to `invoices.InvoiceID`; an invoice can have multiple payment rows.

## Notes

The generated data includes a few deliberate exceptions for practicing duplicate checks and three-way matching. It is fictional and must not be interpreted as actual company or SAP data. The workbook's own tables may include additional exception records and reporting assumptions.
