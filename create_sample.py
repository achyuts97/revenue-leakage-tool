"""
Sample Data Generator for Profit Intelligence Platform
Generates realistic Indian SME invoice data with intentional leakage patterns.
"""

import os
import random
from datetime import datetime, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

SAMPLE_PATH = os.path.join(
    os.path.dirname(__file__), "sample_data", "sample_invoices.xlsx"
)


def generate():
    """Generate sample invoice data with intentional leakage patterns."""
    random.seed(42)

    # ── Master data ────────────────────────────────────────────
    customers = [
        "Sharma Enterprises",
        "Patel Trading Co",
        "Gupta Industries",
        "Mehta Solutions",
        "Agarwal Pvt Ltd",
        "Reddy & Sons",
        "Joshi Distributors",
        "Kapoor Tech",
        "Singh Brothers",
        "Nair Exports",
    ]

    products = {
        "STEEL PIPES 2INCH":   {"base_price": 2500,  "unit": "pcs"},
        "COPPER WIRE 10MM":    {"base_price": 8500,  "unit": "kg"},
        "INDUSTRIAL PUMP A1":  {"base_price": 45000, "unit": "unit"},
        "SOLAR PANEL 400W":    {"base_price": 18000, "unit": "unit"},
        "CEMENT BAG 50KG":     {"base_price": 380,   "unit": "bag"},
        "LUBRICANT OIL 5L":    {"base_price": 1200,  "unit": "can"},
        "PAINT PRIMER 20L":    {"base_price": 3200,  "unit": "tin"},
        "VALVE GATE 3INCH":    {"base_price": 5500,  "unit": "pcs"},
    }

    salespersons = ["Rajesh Kumar", "Priya Sharma", "Amit Patel", "Sunita Verma", "Deepak Nair"]

    # ── Date range: last 3 months ──────────────────────────────
    today      = datetime(2026, 4, 9)
    start_date = today - timedelta(days=90)

    def rand_date(start, end):
        delta = (end - start).days
        return start + timedelta(days=random.randint(0, delta))

    def month_of(d):
        return (d.year, d.month)

    month_current = month_of(today)            # April 2026
    month_prev1   = month_of(today - timedelta(days=30))   # March
    month_prev2   = month_of(today - timedelta(days=60))   # February

    # ── Build invoice rows ─────────────────────────────────────
    rows      = []
    inv_start = 1001

    # ── Helper ────────────────────────────────────────────────
    def make_row(inv_no, date, customer, product, qty, unit_price,
                 discount_pct, salesperson):
        discounted_price = unit_price * (1 - discount_pct / 100)
        total            = round(discounted_price * qty, 2)
        return {
            "invoice_no":   f"INV-{inv_no}",
            "date":         date.strftime("%d-%m-%Y"),
            "customer_name": customer,
            "product":      product,
            "quantity":     qty,
            "unit_price":   unit_price,
            "discount_pct": discount_pct,
            "total_amount": total,
            "salesperson":  salesperson,
        }

    # ── 1. Normal transactions (months 1 & 2, all customers) ──
    for i in range(22):
        customer    = random.choice(customers)
        pname       = random.choice(list(products.keys()))
        pdata       = products[pname]
        qty         = random.randint(1, 20)
        price       = pdata["base_price"] * random.uniform(0.97, 1.03)
        price       = round(price, -1)
        discount    = random.uniform(2, 10)
        discount    = round(discount, 1)
        salesperson = random.choice(salespersons[:4])  # exclude Deepak for now
        date        = rand_date(start_date, today - timedelta(days=35))
        rows.append(make_row(inv_start + i, date, customer, pname, qty, price, discount, salesperson))

    # ── 2. Leakage Pattern A: Price Deviation ─────────────────
    # 4 invoices with price significantly below median
    price_dev_products = ["STEEL PIPES 2INCH", "COPPER WIRE 10MM", "SOLAR PANEL 400W", "VALVE GATE 3INCH"]
    for j, pname in enumerate(price_dev_products):
        pdata       = products[pname]
        base        = pdata["base_price"]
        qty         = random.randint(5, 15)
        low_price   = round(base * random.uniform(0.70, 0.82), -1)  # 18–30% below
        discount    = random.uniform(3, 8)
        salesperson = random.choice(salespersons[:3])
        customer    = random.choice(customers)
        date        = rand_date(start_date, today - timedelta(days=5))
        rows.append(make_row(inv_start + 30 + j, date, customer, pname,
                             qty, low_price, round(discount, 1), salesperson))

    # ── 3. Leakage Pattern B: Discount Abuse (Deepak Nair) ────
    # Deepak gives 28–40% discounts
    for k in range(5):
        pname       = random.choice(list(products.keys()))
        pdata       = products[pname]
        qty         = random.randint(3, 12)
        price       = round(pdata["base_price"] * random.uniform(0.98, 1.02), -1)
        discount    = random.uniform(28, 40)
        customer    = random.choice(customers)
        date        = rand_date(start_date, today - timedelta(days=10))
        rows.append(make_row(inv_start + 40 + k, date, customer, pname,
                             qty, price, round(discount, 1), "Deepak Nair"))

    # ── 4. Leakage Pattern C: Missed Billing ──────────────────
    # "Patel Trading Co" has invoices in months 1 & 2 but NOT in month 3
    for m in range(3):
        pname       = random.choice(list(products.keys()))
        pdata       = products[pname]
        qty         = random.randint(5, 20)
        price       = round(pdata["base_price"] * 1.0, -1)
        discount    = round(random.uniform(3, 8), 1)
        salesperson = "Rajesh Kumar"
        # Only months 1 & 2 — no April invoices
        date_obj    = rand_date(start_date, today - timedelta(days=35))
        rows.append(make_row(inv_start + 50 + m, date_obj, "Patel Trading Co",
                             pname, qty, price, discount, salesperson))

    # "Nair Exports" — same treatment
    for m in range(2):
        pname       = "CEMENT BAG 50KG"
        qty         = random.randint(50, 200)
        price       = round(products[pname]["base_price"] * random.uniform(0.98, 1.02), 0)
        discount    = round(random.uniform(2, 6), 1)
        date_obj    = rand_date(start_date, today - timedelta(days=35))
        rows.append(make_row(inv_start + 55 + m, date_obj, "Nair Exports",
                             "CEMENT BAG 50KG", qty, price, discount, "Priya Sharma"))

    # ── 5. Leakage Pattern D: Duplicate Transactions ──────────
    # Duplicate invoice_no with same amount
    dup_invoice_no = inv_start + 10
    original_row   = rows[10].copy()
    rows.append({**original_row})   # exact duplicate invoice

    # Another duplicate: same customer + product + date + amount (different invoice_no)
    combo_row = rows[5].copy()
    combo_row["invoice_no"] = f"INV-{inv_start + 60}"
    rows.append(combo_row)

    # ── 6. Leakage Pattern E: Consistent Underpricing (Margin Drop) ──
    # INDUSTRIAL PUMP A1 — all invoices below standard price
    for n in range(4):
        qty         = random.randint(1, 5)
        low_price   = round(45000 * random.uniform(0.72, 0.80), -2)  # 20–28% below
        discount    = round(random.uniform(3, 7), 1)
        customer    = random.choice(customers)
        salesperson = random.choice(salespersons[:3])
        date        = rand_date(start_date, today - timedelta(days=5))
        rows.append(make_row(inv_start + 65 + n, date, customer,
                             "INDUSTRIAL PUMP A1", qty, low_price, discount, salesperson))

    # ── 7. More normal rows to reach ~55 total ─────────────────
    while len(rows) < 55:
        i           = len(rows)
        customer    = random.choice(customers)
        pname       = random.choice(list(products.keys()))
        pdata       = products[pname]
        qty         = random.randint(2, 25)
        price       = round(pdata["base_price"] * random.uniform(0.97, 1.03), -1)
        discount    = round(random.uniform(3, 12), 1)
        salesperson = random.choice(salespersons[:4])
        date        = rand_date(start_date, today - timedelta(days=2))
        rows.append(make_row(inv_start + 80 + i, date, customer,
                             pname, qty, price, discount, salesperson))

    # ── Write to Excel ─────────────────────────────────────────
    wb  = openpyxl.Workbook()
    ws  = wb.active
    ws.title = "Invoices"

    headers = [
        "invoice_no", "date", "customer_name", "product",
        "quantity", "unit_price", "discount_pct", "total_amount", "salesperson"
    ]

    # Header row styles
    header_fill  = PatternFill("solid", fgColor="1A2744")
    header_font  = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
    header_align = Alignment(horizontal="center", vertical="center")
    thin_border  = Border(
        left=Side(style="thin", color="D0D7E8"),
        right=Side(style="thin", color="D0D7E8"),
        top=Side(style="thin", color="D0D7E8"),
        bottom=Side(style="thin", color="D0D7E8"),
    )

    ws.row_dimensions[1].height = 22

    for col_idx, header in enumerate(headers, 1):
        cell         = ws.cell(row=1, column=col_idx, value=header)
        cell.font    = header_font
        cell.fill    = header_fill
        cell.alignment = header_align
        cell.border  = thin_border

    # Column widths
    col_widths = [16, 14, 25, 28, 10, 14, 14, 16, 18]
    for idx, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = width

    # Data rows
    alt_fill  = PatternFill("solid", fgColor="EEF1F8")
    data_font = Font(name="Calibri", size=10)

    for row_idx, row_data in enumerate(rows, 2):
        fill = alt_fill if row_idx % 2 == 0 else PatternFill()
        for col_idx, key in enumerate(headers, 1):
            val  = row_data.get(key, "")
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font   = data_font
            cell.border = thin_border
            cell.fill   = fill
            if key in ("unit_price", "total_amount"):
                cell.number_format = '₹#,##0.00'
                cell.alignment     = Alignment(horizontal="right")
            elif key == "quantity":
                cell.alignment = Alignment(horizontal="center")
            elif key == "discount_pct":
                cell.number_format = '0.0"%"'
                cell.alignment     = Alignment(horizontal="center")
            else:
                cell.alignment = Alignment(horizontal="left")

    # Freeze header row
    ws.freeze_panes = "A2"

    # Auto-filter
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    # Save
    os.makedirs(os.path.dirname(SAMPLE_PATH), exist_ok=True)
    wb.save(SAMPLE_PATH)
    print(f"[OK] Sample data saved: {SAMPLE_PATH}  ({len(rows)} rows)")


if __name__ == "__main__":
    generate()
