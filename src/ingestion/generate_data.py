from __future__ import annotations

import argparse
import csv
import random
from datetime import date, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
DEFAULT_OUTPUT = ROOT / "data" / "raw"

COLUMNS = {
    "suppliers.csv": ["SupplierID", "SupplierName", "SupplierCategory", "SupplierLocation", "PaymentTermDays", "RegistrationDate"],
    "purchase_orders.csv": ["PurchaseOrderID", "SupplierID", "OrderDate", "Department", "CostCenter", "Quantity", "UnitPrice", "POAmount", "Currency"],
    "goods_receipts.csv": ["ReceiptID", "PurchaseOrderID", "ReceiptDate", "ReceivedQuantity"],
    "invoices.csv": ["InvoiceID", "SupplierInvoiceNumber", "SupplierID", "PurchaseOrderID", "InvoiceDate", "ReceivedDate", "ProcessedDate", "DueDate", "InvoicedQuantity", "InvoiceUnitPrice", "InvoiceAmount", "Currency", "Department", "CostCenter", "AssignedEmployee", "ProcessingStatus"],
    "payments.csv": ["PaymentID", "InvoiceID", "PaymentDate", "PaymentAmount", "Currency", "PaymentMethod"],
}


def write_csv(path: Path, columns: list[str], rows: list[dict[str, object]]) -> None:
    with path.open("w", newline="", encoding="utf-8-sig") as stream:
        writer = csv.DictWriter(stream, fieldnames=columns)
        writer.writeheader()
        writer.writerows(rows)


def build(output: Path, force: bool) -> None:
    output.mkdir(parents=True, exist_ok=True)
    targets = [output / name for name in COLUMNS]
    existing = [path.name for path in targets if path.exists()]
    if existing and not force:
        raise SystemExit("Refusing to overwrite existing files: " + ", ".join(existing) + ". Use --force to replace them.")

    rng = random.Random(2026)
    snapshot = date(2026, 11, 30)
    departments = [("Finance", "CC100"), ("Production", "CC200"), ("Operations", "CC300")]
    suppliers = []
    for i in range(1, 11):
        suppliers.append({
            "SupplierID": f"SUP{i:03}", "SupplierName": f"Fictional Supplier {i:03}",
            "SupplierCategory": ["Services", "Equipment", "Materials"][i % 3],
            "SupplierLocation": ["Colombo", "Kandy", "Galle"][i % 3],
            "PaymentTermDays": [15, 30, 45][i % 3], "RegistrationDate": date(2022, 1, 1) + timedelta(days=i * 31),
        })

    orders, receipts, invoices, payments = [], [], [], []
    for i in range(1, 31):
        supplier = suppliers[(i - 1) % len(suppliers)]
        department, cost_center = departments[(i - 1) % len(departments)]
        quantity = 2 + (i % 9)
        unit_price = 1250 + (i * 375)
        amount = quantity * unit_price
        order_id, invoice_id = f"PO{i:05}", f"INV{i:05}"
        order_date = snapshot - timedelta(days=90 - i)
        receipt_date = order_date + timedelta(days=3)
        invoice_date = receipt_date + timedelta(days=1)
        received_date = invoice_date + timedelta(days=1 + i % 4)
        pending = i in {14, 25, 29}
        processed_date = "" if pending else received_date + timedelta(days=1 + i % 7)
        due_date = invoice_date + timedelta(days=supplier["PaymentTermDays"])
        invoiced_quantity = quantity + (1 if i == 11 else 0)
        invoice_supplier = suppliers[(i % len(suppliers))] if i == 7 else supplier
        po_amount = amount

        orders.append({"PurchaseOrderID": order_id, "SupplierID": supplier["SupplierID"], "OrderDate": order_date,
                       "Department": department, "CostCenter": cost_center, "Quantity": quantity,
                       "UnitPrice": f"{unit_price:.2f}", "POAmount": f"{po_amount:.2f}", "Currency": "LKR"})
        receipts.append({"ReceiptID": f"GR{i:05}", "PurchaseOrderID": order_id, "ReceiptDate": receipt_date, "ReceivedQuantity": quantity})
        invoices.append({"InvoiceID": invoice_id, "SupplierInvoiceNumber": f"BILL-{i:05}" if i != 6 else "BILL-00005",
                         "SupplierID": invoice_supplier["SupplierID"], "PurchaseOrderID": order_id,
                         "InvoiceDate": invoice_date, "ReceivedDate": received_date, "ProcessedDate": processed_date,
                         "DueDate": due_date, "InvoicedQuantity": invoiced_quantity,
                         "InvoiceUnitPrice": f"{unit_price:.2f}", "InvoiceAmount": f"{invoiced_quantity * unit_price:.2f}",
                         "Currency": "LKR", "Department": department, "CostCenter": cost_center,
                         "AssignedEmployee": f"AP-{1 + i % 4:02}", "ProcessingStatus": "Pending" if pending else "Processed"})
        if i <= 24:
            paid = amount if i % 5 else round(amount * 0.6, 2)
            payments.append({"PaymentID": f"PAY{i:05}", "InvoiceID": invoice_id,
                             "PaymentDate": processed_date + timedelta(days=2) if processed_date else snapshot,
                             "PaymentAmount": f"{paid:.2f}", "Currency": "LKR",
                             "PaymentMethod": "Bank Transfer" if i % 2 else "Online Transfer"})

    for filename, rows in (("suppliers.csv", suppliers), ("purchase_orders.csv", orders),
                           ("goods_receipts.csv", receipts), ("invoices.csv", invoices), ("payments.csv", payments)):
        write_csv(output / filename, COLUMNS[filename], rows)
        print(f"Wrote {len(rows)} records to {output / filename}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate fictional finance ERP simulation CSVs.")
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT, help="Destination folder (default: data/raw).")
    parser.add_argument("--force", action="store_true", help="Overwrite any existing CSV outputs.")
    args = parser.parse_args()
    build(args.output_dir.resolve(), args.force)
