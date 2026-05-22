"""
Multi-Source Sample Data Generator for Profit Intelligence Platform
Generates 5 realistic Indian SME invoice files (135 rows each)
with intentional leakage patterns, formatted to match real exports.

Files generated:
  sample_data/tally_export.xlsx   – Tally ERP 9 / TallyPrime format
  sample_data/zoho_export.xlsx    – Zoho Books format
  sample_data/busy_export.xlsx    – Busy Accounting format
  sample_data/excel_upload.xlsx   – Standard manual Excel format
  sample_data/crm_orders.csv      – CRM (Salesforce / Zoho CRM) format
"""

import os
import random
import csv
from datetime import date, timedelta

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Master data
# ---------------------------------------------------------------------------
CUSTOMERS = [
    "Patel Trading Co",
    "Singh Brothers",
    "Kapoor Tech",
    "Mehta Solutions",
    "Reddy & Sons",
    "Nair Exports",
    "Gupta Industries",
    "Joshi Distributors",
    "Sharma Enterprises",
    "Agarwal Pvt Ltd",
]

# Products with (min_price, max_price, median_price)
PRODUCTS = {
    "STEEL PIPES 2INCH":  (2400,  2600,  2500),
    "COPPER WIRE 10MM":   (8300,  8700,  8500),
    "INDUSTRIAL PUMP A1": (44000, 46500, 45000),
    "SOLAR PANEL 400W":   (17500, 18500, 18000),
    "CEMENT BAG 50KG":    (375,   400,   390),
    "LUBRICANT OIL 5L":   (1150,  1250,  1200),
    "PAINT PRIMER 20L":   (3100,  3300,  3200),
    "VALVE GATE 3INCH":   (5200,  5500,  5350),
    "ELECTRICAL PANEL":   (12000, 13500, 12800),
    "CONVEYOR BELT 5M":   (8500,  9200,  8800),
}

HSN_CODES = {
    "STEEL PIPES 2INCH":  "7304",
    "COPPER WIRE 10MM":   "8544",
    "INDUSTRIAL PUMP A1": "8413",
    "SOLAR PANEL 400W":   "8541",
    "CEMENT BAG 50KG":    "2523",
    "LUBRICANT OIL 5L":   "2710",
    "PAINT PRIMER 20L":   "3210",
    "VALVE GATE 3INCH":   "8481",
    "ELECTRICAL PANEL":   "8537",
    "CONVEYOR BELT 5M":   "8431",
}

UNITS = {
    "STEEL PIPES 2INCH":  "MTR",
    "COPPER WIRE 10MM":   "MTR",
    "INDUSTRIAL PUMP A1": "NOS",
    "SOLAR PANEL 400W":   "NOS",
    "CEMENT BAG 50KG":    "BAG",
    "LUBRICANT OIL 5L":   "LTR",
    "PAINT PRIMER 20L":   "LTR",
    "VALVE GATE 3INCH":   "NOS",
    "ELECTRICAL PANEL":   "NOS",
    "CONVEYOR BELT 5M":   "MTR",
}

# Large-quantity products get restricted qty range
QTY_RANGES = {
    "INDUSTRIAL PUMP A1": (1, 5),
    "SOLAR PANEL 400W":   (1, 5),
}

SALESPERSONS = [
    "Rajesh Kumar",
    "Priya Sharma",
    "Amit Patel",
    "Sunita Verma",
    "Deepak Nair",
    "Vikram Singh",
]
NORMAL_SALESPERSONS = [s for s in SALESPERSONS if s != "Deepak Nair"]

# Fake customer GSTINs (realistic format: 2-digit state + 10-char PAN + 1Z5)
CUSTOMER_GSTINS = {
    "Patel Trading Co":    "27AABCP1234A1Z5",
    "Singh Brothers":      "27AABCS5678B1Z3",
    "Kapoor Tech":         "27AABCK9012C1Z1",
    "Mehta Solutions":     "27AABCM3456D1Z7",
    "Reddy & Sons":        "27AABCR7890E1Z9",
    "Nair Exports":        "27AABCN2345F1Z2",
    "Gupta Industries":    "27AABCG6789G1Z4",
    "Joshi Distributors":  "27AABCJ1234H1Z6",
    "Sharma Enterprises":  "27AABCSH678I1Z8",
    "Agarwal Pvt Ltd":     "27AABCA9012J1Z0",
}

COMPANY_GSTIN = "27AABCP1234A1Z5"

# Date range: Jan 2026 – Mar 2026
DATE_START = date(2026, 1, 1)
DATE_END   = date(2026, 3, 31)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def rand_date() -> date:
    delta = (DATE_END - DATE_START).days
    return DATE_START + timedelta(days=random.randint(0, delta))


def normal_price(product: str) -> float:
    lo, hi, _ = PRODUCTS[product]
    return round(random.uniform(lo, hi), 2)


def low_price(product: str) -> float:
    """20-30% below median – price leakage pattern."""
    _, _, median = PRODUCTS[product]
    factor = random.uniform(0.70, 0.80)
    return round(median * factor, 2)


def calc_total(unit_price: float, qty: int, disc_pct: float) -> float:
    return round(unit_price * qty * (1 - disc_pct / 100), 2)


def rand_qty(product: str) -> int:
    lo, hi = QTY_RANGES.get(product, (1, 20))
    return random.randint(lo, hi)


# ---------------------------------------------------------------------------
# Source-specific leakage profiles
# Each source has its own: abusive salesperson, affected customers,
# price-deviation products, duplicate pattern, and discount band
# ---------------------------------------------------------------------------
SOURCE_PROFILES = {
    # Tally: Deepak Nair abusing discounts on INDUSTRIAL PUMP / ELECTRICAL PANEL
    # Price deviations in STEEL PIPES and COPPER WIRE for Kapoor Tech & Reddy & Sons
    "tally": {
        "seed": 42,
        "inv_prefix": "TLY",
        "inv_start": 1001,
        "abusive_salesperson": "Deepak Nair",
        "abusive_disc_range": (28, 40),
        "abusive_products": ["INDUSTRIAL PUMP A1", "ELECTRICAL PANEL"],
        "abusive_customers": ["Kapoor Tech", "Reddy & Sons"],
        "price_dev_products": ["STEEL PIPES 2INCH", "COPPER WIRE 10MM"],
        "price_dev_customers": ["Kapoor Tech", "Joshi Distributors"],
        "dup_inv_count": 3,
        "dup_combo_count": 2,
    },
    # Zoho: Vikram Singh giving high discounts on SOLAR PANEL / CONVEYOR BELT
    # Price deviations in PAINT PRIMER and VALVE GATE for Nair Exports & Gupta Industries
    "zoho": {
        "seed": 77,
        "inv_prefix": "ZOH",
        "inv_start": 2001,
        "abusive_salesperson": "Vikram Singh",
        "abusive_disc_range": (26, 38),
        "abusive_products": ["SOLAR PANEL 400W", "CONVEYOR BELT 5M"],
        "abusive_customers": ["Nair Exports", "Gupta Industries"],
        "price_dev_products": ["PAINT PRIMER 20L", "VALVE GATE 3INCH"],
        "price_dev_customers": ["Singh Brothers", "Agarwal Pvt Ltd"],
        "dup_inv_count": 2,
        "dup_combo_count": 3,
    },
    # Busy: Sunita Verma giving high discounts on CEMENT BAG / LUBRICANT OIL
    # Price deviations in INDUSTRIAL PUMP and CONVEYOR BELT for Sharma Enterprises & Mehta Solutions
    "busy": {
        "seed": 99,
        "inv_prefix": "BSY",
        "inv_start": 3001,
        "abusive_salesperson": "Sunita Verma",
        "abusive_disc_range": (27, 36),
        "abusive_products": ["CEMENT BAG 50KG", "LUBRICANT OIL 5L"],
        "abusive_customers": ["Sharma Enterprises", "Mehta Solutions"],
        "price_dev_products": ["INDUSTRIAL PUMP A1", "CONVEYOR BELT 5M"],
        "price_dev_customers": ["Patel Trading Co", "Singh Brothers"],
        "dup_inv_count": 4,
        "dup_combo_count": 1,
    },
    # Excel: Amit Patel giving high discounts on COPPER WIRE / PAINT PRIMER
    # Price deviations in SOLAR PANEL and ELECTRICAL PANEL for Reddy & Sons & Kapoor Tech
    "excel": {
        "seed": 55,
        "inv_prefix": "EXL",
        "inv_start": 4001,
        "abusive_salesperson": "Amit Patel",
        "abusive_disc_range": (29, 42),
        "abusive_products": ["COPPER WIRE 10MM", "PAINT PRIMER 20L"],
        "abusive_customers": ["Reddy & Sons", "Sharma Enterprises"],
        "price_dev_products": ["SOLAR PANEL 400W", "ELECTRICAL PANEL"],
        "price_dev_customers": ["Nair Exports", "Joshi Distributors"],
        "dup_inv_count": 2,
        "dup_combo_count": 2,
    },
    # CRM: Priya Sharma giving high discounts on VALVE GATE / STEEL PIPES
    # Price deviations in COPPER WIRE and LUBRICANT OIL for Gupta Industries & Agarwal Pvt Ltd
    "crm": {
        "seed": 33,
        "inv_prefix": "CRM",
        "inv_start": 6001,
        "abusive_salesperson": "Priya Sharma",
        "abusive_disc_range": (27, 39),
        "abusive_products": ["VALVE GATE 3INCH", "STEEL PIPES 2INCH"],
        "abusive_customers": ["Gupta Industries", "Patel Trading Co"],
        "price_dev_products": ["COPPER WIRE 10MM", "LUBRICANT OIL 5L"],
        "price_dev_customers": ["Agarwal Pvt Ltd", "Mehta Solutions"],
        "dup_inv_count": 3,
        "dup_combo_count": 2,
    },
}


# ---------------------------------------------------------------------------
# Core row builder – returns rows for a specific source profile
# ---------------------------------------------------------------------------
def build_rows(n_total: int = 135, source: str = "tally") -> list[dict]:
    """
    Build n_total canonical rows with leakage patterns specific to each source.
    Each source has a different abusive salesperson, affected customers, and
    deviation products so that leakage reports differ meaningfully.
    """
    profile = SOURCE_PROFILES[source]
    random.seed(profile["seed"])

    rows: list[dict] = []
    inv_counter = profile["inv_start"]
    prefix = profile["inv_prefix"]

    def new_inv():
        nonlocal inv_counter
        inv_counter += 1
        return f"{prefix}-{inv_counter}"

    # Salespersons excluding the abusive one for normal rows
    normal_sps = [s for s in SALESPERSONS if s != profile["abusive_salesperson"]]

    def normal_row(inv_no=None, d=None, customer=None, product=None, qty=None, salesperson=None):
        inv_no      = inv_no or new_inv()
        d           = d or rand_date()
        customer    = customer or random.choice(CUSTOMERS)
        product     = product or random.choice(list(PRODUCTS.keys()))
        qty         = qty or rand_qty(product)
        salesperson = salesperson or random.choice(normal_sps)
        disc        = round(random.uniform(2, 12), 1)
        price       = normal_price(product)
        return {
            "invoice_no":    inv_no,
            "date":          d,
            "customer_name": customer,
            "product":       product,
            "quantity":      qty,
            "unit_price":    price,
            "discount_pct":  disc,
            "total_amount":  calc_total(price, qty, disc),
            "salesperson":   salesperson,
        }

    PRICE_DEV_COUNT = max(1, round(n_total * 0.15))  # ~20 rows
    ABUSIVE_COUNT   = 12
    DUP_INV_COUNT   = profile["dup_inv_count"]
    DUP_COMBO_COUNT = profile["dup_combo_count"]

    normal_count = n_total - PRICE_DEV_COUNT - ABUSIVE_COUNT - DUP_INV_COUNT - DUP_COMBO_COUNT

    # ── Normal rows ──────────────────────────────────────────────────────────
    for _ in range(normal_count):
        rows.append(normal_row())

    # ── Price deviation rows (source-specific products & customers) ──────────
    for i in range(PRICE_DEV_COUNT):
        product  = profile["price_dev_products"][i % len(profile["price_dev_products"])]
        customer = profile["price_dev_customers"][i % len(profile["price_dev_customers"])]
        qty      = rand_qty(product)
        disc     = round(random.uniform(2, 12), 1)
        price    = low_price(product)
        rows.append({
            "invoice_no":    new_inv(),
            "date":          rand_date(),
            "customer_name": customer,
            "product":       product,
            "quantity":      qty,
            "unit_price":    price,
            "discount_pct":  disc,
            "total_amount":  calc_total(price, qty, disc),
            "salesperson":   random.choice(normal_sps),
        })

    # ── Abusive discount rows (source-specific salesperson, products, customers) ─
    d_lo, d_hi = profile["abusive_disc_range"]
    for i in range(ABUSIVE_COUNT):
        product  = profile["abusive_products"][i % len(profile["abusive_products"])]
        customer = profile["abusive_customers"][i % len(profile["abusive_customers"])]
        qty      = rand_qty(product)
        disc     = round(random.uniform(d_lo, d_hi), 1)
        price    = normal_price(product)
        rows.append({
            "invoice_no":    new_inv(),
            "date":          rand_date(),
            "customer_name": customer,
            "product":       product,
            "quantity":      qty,
            "unit_price":    price,
            "discount_pct":  disc,
            "total_amount":  calc_total(price, qty, disc),
            "salesperson":   profile["abusive_salesperson"],
        })

    # ── Duplicate invoice numbers (exact copies) ─────────────────────────────
    base_indices = random.sample(range(len(rows)), DUP_INV_COUNT)
    for idx in base_indices:
        rows.append(rows[idx].copy())

    # ── Duplicate combo (same customer+product+amount+date, diff invoice no) ──
    base_indices2 = random.sample(range(normal_count), DUP_COMBO_COUNT)
    for idx in base_indices2:
        dup = rows[idx].copy()
        dup["invoice_no"] = new_inv()
        rows.append(dup)

    random.shuffle(rows)
    return rows[:n_total]


# ---------------------------------------------------------------------------
# Style helpers
# ---------------------------------------------------------------------------
SAMPLE_DIR = os.path.join(os.path.dirname(__file__), "sample_data")


def _make_fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)


def _thin_border(color="000000") -> Border:
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)


def _set_col_widths(ws, widths: list[int]):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _fmt_number(ws, col_letter: str, start_row: int, end_row: int,
                fmt: str = "#,##0.00"):
    for row in range(start_row, end_row + 1):
        cell = ws[f"{col_letter}{row}"]
        cell.number_format = fmt
        cell.alignment = Alignment(horizontal="right")


# ---------------------------------------------------------------------------
# FILE 1 — Tally Export
# ---------------------------------------------------------------------------
def write_tally(rows: list[dict]):
    path = os.path.join(SAMPLE_DIR, "tally_export.xlsx")
    wb   = openpyxl.Workbook()
    ws   = wb.active
    ws.title = "Sales Register"

    N_COLS    = 18
    DATA_ROW  = 6     # actual data starts at row 6
    n_data    = len(rows)
    total_row = DATA_ROW + n_data

    # ── Row 1: Company name ──────────────────────────────────────────────────
    ws.merge_cells(f"A1:{get_column_letter(N_COLS)}1")
    c1 = ws["A1"]
    c1.value     = "Rajesh Traders Pvt Ltd"
    c1.font      = Font(name="Calibri", bold=True, size=14, color="FFFFFF")
    c1.fill      = _make_fill("1F3864")
    c1.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    # ── Row 2: Report title ──────────────────────────────────────────────────
    ws.merge_cells(f"A2:{get_column_letter(N_COLS)}2")
    c2 = ws["A2"]
    c2.value     = "Sales Register"
    c2.font      = Font(name="Calibri", bold=True, size=11)
    c2.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 18

    # ── Row 3: Period ────────────────────────────────────────────────────────
    ws.merge_cells(f"A3:{get_column_letter(N_COLS)}3")
    c3 = ws["A3"]
    c3.value     = "01-Jan-2026 to 31-Mar-2026"
    c3.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 16

    # ── Row 4: Blank ─────────────────────────────────────────────────────────
    ws.row_dimensions[4].height = 8

    # ── Row 5: Column headers ────────────────────────────────────────────────
    headers = [
        "Vch No.", "Date", "Voucher Type", "Party Name",
        "Item Name", "HSN/SAC", "Unit", "Qty",
        "Rate", "Disc %", "Taxable Amt",
        "CGST %", "CGST Amt", "SGST %", "SGST Amt",
        "Total Amt", "Salesperson", "Narration",
    ]
    hdr_fill   = _make_fill("BDD7EE")
    hdr_font   = Font(name="Calibri", bold=True, size=10)
    hdr_border = _thin_border("4472C4")
    hdr_align  = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[5].height = 30

    for col_idx, h in enumerate(headers, 1):
        cell          = ws.cell(row=5, column=col_idx, value=h)
        cell.font     = hdr_font
        cell.fill     = hdr_fill
        cell.border   = hdr_border
        cell.alignment = hdr_align

    # ── Data rows ─────────────────────────────────────────────────────────────
    fill_white = PatternFill()                   # no fill = white
    fill_grey  = _make_fill("F2F2F2")
    data_font  = Font(name="Calibri", size=10)
    data_border = _thin_border("BFBFBF")

    for i, r in enumerate(rows):
        row_num  = DATA_ROW + i
        bg_fill  = fill_grey if (i % 2 == 1) else fill_white
        d        = r["date"]
        tally_dt = d.strftime("%d-%b-%Y")
        total    = r["total_amount"]
        cgst     = round(total * 0.09, 2)
        sgst     = round(total * 0.09, 2)
        inv_total = round(total + cgst + sgst, 2)

        row_vals = [
            r["invoice_no"],            # Vch No.
            tally_dt,                   # Date
            "Sales",                    # Voucher Type
            r["customer_name"],         # Party Name
            r["product"],               # Item Name
            HSN_CODES[r["product"]],    # HSN/SAC
            UNITS[r["product"]],        # Unit
            r["quantity"],              # Qty
            r["unit_price"],            # Rate
            r["discount_pct"],          # Disc %
            total,                      # Taxable Amt
            9,                          # CGST %
            cgst,                       # CGST Amt
            9,                          # SGST %
            sgst,                       # SGST Amt
            inv_total,                  # Total Amt
            r["salesperson"],           # Salesperson
            "Being goods sold",         # Narration
        ]

        for col_idx, val in enumerate(row_vals, 1):
            cell          = ws.cell(row=row_num, column=col_idx, value=val)
            cell.font     = data_font
            cell.fill     = bg_fill
            cell.border   = data_border
            if col_idx in (8, 9, 10, 11, 13, 15, 16):
                cell.alignment = Alignment(horizontal="right")

    # ── Totals row ────────────────────────────────────────────────────────────
    tot_fill   = _make_fill("FFFF99")
    tot_font   = Font(name="Calibri", bold=True, size=10)
    tot_border = _thin_border("B8860B")

    sum_taxable   = round(sum(r["total_amount"] for r in rows), 2)
    sum_cgst      = round(sum_taxable * 0.09, 2)
    sum_sgst      = round(sum_taxable * 0.09, 2)
    sum_inv_total = round(sum_taxable + sum_cgst + sum_sgst, 2)

    totals_vals = ["", "", "", "Total", "", "", "", "",
                   "", "", sum_taxable,
                   "", sum_cgst, "", sum_sgst,
                   sum_inv_total, "", ""]

    for col_idx, val in enumerate(totals_vals, 1):
        cell          = ws.cell(row=total_row, column=col_idx, value=val)
        cell.font     = tot_font
        cell.fill     = tot_fill
        cell.border   = tot_border
        if col_idx in (11, 13, 15, 16):
            cell.alignment = Alignment(horizontal="right")

    # ── Column widths ─────────────────────────────────────────────────────────
    _set_col_widths(ws, [16, 14, 14, 25, 28, 10, 8, 8,
                         14, 8, 16, 8, 14, 8, 14, 16, 20, 22])

    # ── Number formats ────────────────────────────────────────────────────────
    amt_cols = {"K": 11, "M": 13, "O": 15, "P": 16}
    for letter in ["K", "M", "O", "P"]:
        _fmt_number(ws, letter, DATA_ROW, total_row)

    ws.freeze_panes = "A6"
    wb.save(path)
    print(f"[OK] {path}  ({len(rows)} data rows)")


# ---------------------------------------------------------------------------
# FILE 2 — Zoho Books Export
# ---------------------------------------------------------------------------
def write_zoho(rows: list[dict]):
    path = os.path.join(SAMPLE_DIR, "zoho_export.xlsx")
    wb   = openpyxl.Workbook()
    ws   = wb.active
    ws.title = "Invoice Report"

    N_COLS   = 22
    DATA_ROW = 7     # data starts at row 7

    random.seed(42)   # deterministic status assignment

    # ── Row 1: Report title ──────────────────────────────────────────────────
    ws.merge_cells(f"A1:{get_column_letter(N_COLS)}1")
    c1 = ws["A1"]
    c1.value     = "Invoice Report"
    c1.font      = Font(name="Calibri", bold=True, size=14, color="FFFFFF")
    c1.fill      = _make_fill("0E6655")
    c1.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # ── Rows 2-4: Metadata ────────────────────────────────────────────────────
    meta_fill = _make_fill("F2F2F2")
    meta_font = Font(name="Calibri", italic=True, size=10)
    meta_rows = [
        "Organization: Rajesh Traders Pvt Ltd",
        "Report Period: 01 Jan 2026 - 31 Mar 2026",
        "Generated on: 10 Apr 2026",
    ]
    for r_off, text in enumerate(meta_rows, 2):
        ws.merge_cells(f"A{r_off}:{get_column_letter(N_COLS)}{r_off}")
        cell          = ws[f"A{r_off}"]
        cell.value    = text
        cell.font     = meta_font
        cell.fill     = meta_fill
        cell.alignment = Alignment(horizontal="left", vertical="center",
                                   indent=1)
        ws.row_dimensions[r_off].height = 16

    # ── Row 5: Blank ──────────────────────────────────────────────────────────
    ws.row_dimensions[5].height = 8

    # ── Row 6: Column headers ─────────────────────────────────────────────────
    headers = [
        "Invoice Number", "Invoice Date", "Due Date", "Status",
        "Customer Name", "Customer GSTIN",
        "Item Name", "HSN/SAC Code", "Quantity", "Unit", "Unit Price",
        "Discount (%)", "Item Total (\u20b9)",
        "CGST (%)", "CGST (\u20b9)", "SGST (%)", "SGST (\u20b9)",
        "Invoice Total (\u20b9)", "Balance Due (\u20b9)",
        "Currency", "Sales Person Name", "Payment Terms",
    ]
    hdr_fill   = _make_fill("A9DFBF")
    hdr_font   = Font(name="Calibri", bold=True, size=10)
    hdr_border = _thin_border("27AE60")
    hdr_align  = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[6].height = 32

    for col_idx, h in enumerate(headers, 1):
        cell           = ws.cell(row=6, column=col_idx, value=h)
        cell.font      = hdr_font
        cell.fill      = hdr_fill
        cell.border    = hdr_border
        cell.alignment = hdr_align

    # ── Data rows ─────────────────────────────────────────────────────────────
    fill_white = PatternFill()
    fill_alt   = _make_fill("EBF5FB")
    data_font  = Font(name="Calibri", size=10)
    data_border = _thin_border("BFC9CA")
    font_paid   = Font(name="Calibri", size=10, color="1E8449")
    font_sent   = Font(name="Calibri", size=10, color="E67E22")

    # Pre-assign statuses deterministically
    statuses = ["Paid"] * int(len(rows) * 0.70) + ["Sent"] * (len(rows) - int(len(rows) * 0.70))
    random.shuffle(statuses)

    for i, r in enumerate(rows):
        row_num  = DATA_ROW + i
        bg_fill  = fill_alt if (i % 2 == 1) else fill_white
        d        = r["date"]
        due_date = d + timedelta(days=30)
        status   = statuses[i]
        total    = r["total_amount"]
        cgst     = round(total * 0.09, 2)
        sgst     = round(total * 0.09, 2)
        inv_total = round(total + cgst + sgst, 2)
        balance  = 0 if status == "Paid" else inv_total

        row_vals = [
            r["invoice_no"],
            d.strftime("%d %b %Y"),
            due_date.strftime("%d %b %Y"),
            status,
            r["customer_name"],
            CUSTOMER_GSTINS.get(r["customer_name"], "27AABCX0000A1Z0"),
            r["product"],
            HSN_CODES[r["product"]],
            r["quantity"],
            UNITS[r["product"]],
            r["unit_price"],
            r["discount_pct"],
            total,
            9,
            cgst,
            9,
            sgst,
            inv_total,
            balance,
            "INR",
            r["salesperson"],
            "Net 30",
        ]

        for col_idx, val in enumerate(row_vals, 1):
            cell          = ws.cell(row=row_num, column=col_idx, value=val)
            cell.fill     = bg_fill
            cell.border   = data_border
            if col_idx == 4:   # Status column
                cell.font = font_paid if status == "Paid" else font_sent
            else:
                cell.font = data_font
            if col_idx in (9, 11, 12, 13, 15, 17, 18, 19):
                cell.alignment = Alignment(horizontal="right")

    # ── Column widths ─────────────────────────────────────────────────────────
    _set_col_widths(ws, [18, 14, 14, 10, 25, 20,
                         28, 12, 9, 8, 14,
                         12, 18,
                         9, 14, 9, 14,
                         18, 16,
                         10, 22, 14])

    # ── Number formats ────────────────────────────────────────────────────────
    for col_letter in ["M", "O", "Q", "R", "S"]:
        _fmt_number(ws, col_letter, DATA_ROW, DATA_ROW + len(rows) - 1)

    ws.freeze_panes = "A7"
    wb.save(path)
    print(f"[OK] {path}  ({len(rows)} data rows)")


# ---------------------------------------------------------------------------
# FILE 3 — Busy Accounting Export
# ---------------------------------------------------------------------------
def write_busy(rows: list[dict]):
    path = os.path.join(SAMPLE_DIR, "busy_export.xlsx")
    wb   = openpyxl.Workbook()
    ws   = wb.active
    ws.title = "Sales Register"

    N_COLS   = 18
    DATA_ROW = 7
    n_data   = len(rows)
    total_row = DATA_ROW + n_data

    # ── Row 1: Company name ──────────────────────────────────────────────────
    ws.merge_cells(f"A1:{get_column_letter(N_COLS)}1")
    c1 = ws["A1"]
    c1.value     = "RAJESH TRADERS PVT LTD"
    c1.font      = Font(name="Calibri", bold=True, size=13, color="FFFFFF")
    c1.fill      = _make_fill("C00000")
    c1.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    # ── Row 2: GSTIN ──────────────────────────────────────────────────────────
    ws.merge_cells(f"A2:{get_column_letter(N_COLS)}2")
    c2 = ws["A2"]
    c2.value     = f"GSTIN: {COMPANY_GSTIN}"
    c2.font      = Font(name="Calibri", size=10)
    c2.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 16

    # ── Row 3: Report title ───────────────────────────────────────────────────
    ws.merge_cells(f"A3:{get_column_letter(N_COLS)}3")
    c3 = ws["A3"]
    c3.value     = "SALES REGISTER (DETAILED)"
    c3.font      = Font(name="Calibri", bold=True, size=11, underline="single")
    c3.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 18

    # ── Row 4: Period ─────────────────────────────────────────────────────────
    ws.merge_cells(f"A4:{get_column_letter(N_COLS)}4")
    c4 = ws["A4"]
    c4.value     = "Period: 01/01/26 to 31/03/26"
    c4.font      = Font(name="Calibri", size=10)
    c4.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 16

    # ── Row 5: Blank ──────────────────────────────────────────────────────────
    ws.row_dimensions[5].height = 8

    # ── Row 6: Column headers ─────────────────────────────────────────────────
    headers = [
        "Sr.No.", "Bill No.", "Bill Date", "Party Name",
        "State", "Item Name", "HSN", "Unit",
        "Qty.", "Rate", "Disc%", "Taxable Amt",
        "GST%", "CGST Amt", "SGST Amt", "Total Amt",
        "Agent", "Remarks",
    ]
    hdr_fill   = _make_fill("D9D9D9")
    hdr_font   = Font(name="Calibri", bold=True, size=10)
    hdr_border = _thin_border("7F7F7F")
    hdr_align  = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[6].height = 28

    for col_idx, h in enumerate(headers, 1):
        cell           = ws.cell(row=6, column=col_idx, value=h)
        cell.font      = hdr_font
        cell.fill      = hdr_fill
        cell.border    = hdr_border
        cell.alignment = hdr_align

    # ── Data rows ─────────────────────────────────────────────────────────────
    data_font   = Font(name="Calibri", size=10)
    data_border = _thin_border("BFBFBF")

    for i, r in enumerate(rows):
        row_num = DATA_ROW + i
        d       = r["date"]
        total   = r["total_amount"]
        cgst    = round(total * 0.09, 2)
        sgst    = round(total * 0.09, 2)
        inv_total = round(total + cgst + sgst, 2)

        row_vals = [
            i + 1,                          # Sr.No.
            r["invoice_no"],                # Bill No.
            d.strftime("%d/%m/%y"),         # Bill Date
            r["customer_name"],             # Party Name
            "Maharashtra",                  # State
            r["product"],                   # Item Name
            HSN_CODES[r["product"]],        # HSN
            UNITS[r["product"]],            # Unit
            r["quantity"],                  # Qty.
            r["unit_price"],                # Rate
            r["discount_pct"],              # Disc%
            total,                          # Taxable Amt
            18,                             # GST%
            cgst,                           # CGST Amt
            sgst,                           # SGST Amt
            inv_total,                      # Total Amt
            r["salesperson"],               # Agent
            "",                             # Remarks
        ]

        for col_idx, val in enumerate(row_vals, 1):
            cell          = ws.cell(row=row_num, column=col_idx, value=val)
            cell.font     = data_font
            cell.border   = data_border
            if col_idx in (9, 10, 11, 12, 14, 15, 16):
                cell.alignment = Alignment(horizontal="right")

    # ── Grand Total row ───────────────────────────────────────────────────────
    tot_font   = Font(name="Calibri", bold=True, size=10, underline="single")
    tot_border = _thin_border("7F7F7F")

    sum_taxable   = round(sum(r["total_amount"] for r in rows), 2)
    sum_cgst      = round(sum_taxable * 0.09, 2)
    sum_sgst      = round(sum_taxable * 0.09, 2)
    sum_inv_total = round(sum_taxable + sum_cgst + sum_sgst, 2)

    totals_vals = ["", "Grand Total", "", "", "", "", "", "",
                   "", "", "", sum_taxable,
                   "", sum_cgst, sum_sgst, sum_inv_total,
                   "", ""]

    for col_idx, val in enumerate(totals_vals, 1):
        cell          = ws.cell(row=total_row, column=col_idx, value=val)
        cell.font     = tot_font
        cell.border   = tot_border
        if col_idx in (12, 14, 15, 16):
            cell.alignment = Alignment(horizontal="right")

    # ── Column widths ─────────────────────────────────────────────────────────
    _set_col_widths(ws, [7, 16, 12, 25, 14, 28, 8, 8,
                         8, 14, 8, 16,
                         7, 14, 14, 16,
                         20, 12])

    # ── Number formats ────────────────────────────────────────────────────────
    for col_letter in ["L", "N", "O", "P"]:
        _fmt_number(ws, col_letter, DATA_ROW, total_row)

    ws.freeze_panes = "A7"
    wb.save(path)
    print(f"[OK] {path}  ({len(rows)} data rows)")


# ---------------------------------------------------------------------------
# FILE 4 — Manual Excel Upload
# ---------------------------------------------------------------------------
def write_excel(rows: list[dict]):
    path = os.path.join(SAMPLE_DIR, "excel_upload.xlsx")
    wb   = openpyxl.Workbook()
    ws   = wb.active
    ws.title = "Invoice Data"

    headers = [
        "invoice_no", "date", "customer_name", "product",
        "quantity", "unit_price", "discount_pct", "total_amount", "salesperson",
    ]

    # ── Header row ────────────────────────────────────────────────────────────
    hdr_fill   = _make_fill("2E75B6")
    hdr_font   = Font(name="Calibri", bold=True, size=10, color="FFFFFF")
    hdr_border = _thin_border("1F4E79")
    hdr_align  = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    for col_idx, h in enumerate(headers, 1):
        cell           = ws.cell(row=1, column=col_idx, value=h)
        cell.font      = hdr_font
        cell.fill      = hdr_fill
        cell.border    = hdr_border
        cell.alignment = hdr_align

    # ── Data rows ─────────────────────────────────────────────────────────────
    data_font   = Font(name="Calibri", size=10)
    data_border = _thin_border("D9D9D9")

    for i, r in enumerate(rows):
        row_num = i + 2
        row_vals = [
            r["invoice_no"],
            r["date"].strftime("%Y-%m-%d"),
            r["customer_name"],
            r["product"],
            r["quantity"],
            r["unit_price"],
            r["discount_pct"],
            r["total_amount"],
            r["salesperson"],
        ]
        for col_idx, val in enumerate(row_vals, 1):
            cell        = ws.cell(row=row_num, column=col_idx, value=val)
            cell.font   = data_font
            cell.border = data_border
            if col_idx in (5, 6, 7, 8):
                cell.alignment = Alignment(horizontal="right")

    # ── Column widths ─────────────────────────────────────────────────────────
    _set_col_widths(ws, [16, 14, 25, 28, 10, 14, 14, 16, 20])

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    # ── Number formats ────────────────────────────────────────────────────────
    for col_letter in ["F", "G", "H"]:
        _fmt_number(ws, col_letter, 2, len(rows) + 1)

    wb.save(path)
    print(f"[OK] {path}  ({len(rows)} data rows)")


# ---------------------------------------------------------------------------
# FILE 5 — CRM Orders CSV
# ---------------------------------------------------------------------------
def write_crm(rows: list[dict]):
    path = os.path.join(SAMPLE_DIR, "crm_orders.csv")

    random.seed(99)
    lead_sources = ["Inbound", "Referral", "Cold Call"]
    types_list   = ["New Business", "Renewal"]

    headers = [
        "Opportunity Name", "Account Name", "Stage",
        "Close Date", "Product Name", "Quantity",
        "Unit Price", "Discount (%)", "Total Price",
        "Owner", "Created Date", "Last Modified Date",
        "Lead Source", "Type", "Campaign",
    ]

    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        for r in rows:
            d          = r["date"]
            close_dt   = d.strftime("%m/%d/%Y")
            created_dt = (d - timedelta(days=5)).strftime("%m/%d/%Y")
            month_name = d.strftime("%b")
            opp_name   = f"Sale to {r['customer_name']} - {month_name} 2026"
            writer.writerow([
                opp_name,
                r["customer_name"],
                "Closed Won",
                close_dt,
                r["product"],
                r["quantity"],
                r["unit_price"],
                r["discount_pct"],
                r["total_amount"],
                r["salesperson"],
                created_dt,
                close_dt,
                random.choice(lead_sources),
                random.choice(types_list),
                "Q1 2026 Push",
            ])

    print(f"[OK] {path}  ({len(rows)} data rows)")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def _print_leakage_summary(source: str, rows: list[dict]):
    from collections import Counter
    profile   = SOURCE_PROFILES[source]
    abuse_sp  = profile["abusive_salesperson"]
    price_dev = sum(1 for r in rows if r["unit_price"] < PRODUCTS[r["product"]][2] * 0.85)
    abusive   = sum(1 for r in rows if r["salesperson"] == abuse_sp and r["discount_pct"] > 25)
    inv_dup   = sum(1 for v in Counter(r["invoice_no"] for r in rows).values() if v > 1)
    print(f"    Price deviation rows  : {price_dev}  (products: {profile['price_dev_products']})")
    print(f"    Discount abuse rows   : {abusive}  (by {abuse_sp}, range {profile['abusive_disc_range']})")
    print(f"    Duplicate invoice nos : {inv_dup}")


def generate_all(n_rows: int = 135):
    os.makedirs(SAMPLE_DIR, exist_ok=True)
    print(f"\nGenerating {n_rows} rows per file with source-specific leakage patterns ...\n")

    sources = ["tally", "zoho", "busy", "excel", "crm"]
    writers = [write_tally, write_zoho, write_busy, write_excel, write_crm]

    for source, writer in zip(sources, writers):
        rows = build_rows(n_total=n_rows, source=source)
        print(f"  [{source.upper()}]  seed={SOURCE_PROFILES[source]['seed']}")
        _print_leakage_summary(source, rows)
        writer(rows)
        print()

    print("All 5 sample files created successfully.")


if __name__ == "__main__":
    generate_all()
