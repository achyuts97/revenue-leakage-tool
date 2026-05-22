"""
Leakage Detection Engine
Implements 5 revenue leakage detection rules for Indian SMEs
"""

import pandas as pd
import numpy as np
from typing import Optional


REQUIRED_COLUMNS = [
    "invoice_no", "date", "customer_name", "product",
    "quantity", "unit_price", "discount_pct", "total_amount", "salesperson"
]


def _safe_float(val) -> float:
    """Convert value to float safely."""
    try:
        return float(val)
    except (TypeError, ValueError):
        return 0.0


def _severity(leakage: float) -> str:
    """Assign severity based on leakage amount in INR."""
    if leakage >= 50000:
        return "High"
    elif leakage >= 10000:
        return "Medium"
    return "Low"


# ---------------------------------------------------------------------------
# Rule 1: Price Deviation Detection
# ---------------------------------------------------------------------------
def detect_price_deviations(df: pd.DataFrame) -> list[dict]:
    """
    Flag invoices where unit_price deviates more than 10% below the median
    price for that product.
    """
    findings = []

    if "unit_price" not in df.columns or "product" not in df.columns:
        return findings

    median_price = df.groupby("product")["unit_price"].median().to_dict()

    for idx, row in df.iterrows():
        product = row.get("product", "")
        unit_price = _safe_float(row.get("unit_price", 0))
        quantity = _safe_float(row.get("quantity", 1))
        std_price = median_price.get(product, unit_price)

        if std_price <= 0:
            continue

        deviation_pct = (std_price - unit_price) / std_price * 100

        if deviation_pct > 10:
            discount_pct = _safe_float(row.get("discount_pct", 0))
            actual_total = _safe_float(row.get("total_amount", 0))
            # Apply the same discount to the standard price so the comparison is fair
            expected_amount = std_price * quantity * (1 - discount_pct / 100)
            leakage = expected_amount - actual_total

            findings.append({
                "rule": "Price Deviation",
                "description": (
                    f"Base price ₹{unit_price:,.2f} is {deviation_pct:.1f}% below the standard "
                    f"price ₹{std_price:,.2f} for this product (standard price is the median across "
                    f"all invoices for the same item). Invoice discount of {discount_pct:.1f}% is "
                    f"applied separately on top. Leakage = difference in base price × qty, "
                    f"after applying the same {discount_pct:.1f}% discount to both."
                ),
                "customer": str(row.get("customer_name", "")),
                "product": str(product),
                "invoice_no": str(row.get("invoice_no", "")),
                "amount": actual_total,
                "expected_amount": round(expected_amount, 2),
                "leakage_inr": round(leakage, 2),
                "severity": _severity(leakage),
                "salesperson": str(row.get("salesperson", "")),
                "date": str(row.get("date", ""))[:10] if pd.notna(row.get("date")) else "",
            })

    return findings


# ---------------------------------------------------------------------------
# Rule 2: Discount Abuse Detection
# ---------------------------------------------------------------------------
def detect_discount_abuse(df: pd.DataFrame) -> list[dict]:
    """
    Flag invoices where discount_pct > mean + 1.5*std for that salesperson
    OR > 25% overall.
    """
    findings = []

    if "discount_pct" not in df.columns or "salesperson" not in df.columns:
        return findings

    sp_stats = df.groupby("salesperson")["discount_pct"].agg(["mean", "std"]).reset_index()
    sp_stats["std"] = sp_stats["std"].fillna(0)
    sp_map = {
        row["salesperson"]: (row["mean"], row["std"])
        for _, row in sp_stats.iterrows()
    }

    for idx, row in df.iterrows():
        salesperson = str(row.get("salesperson", ""))
        discount = _safe_float(row.get("discount_pct", 0))
        total = _safe_float(row.get("total_amount", 0))

        mean_d, std_d = sp_map.get(salesperson, (0, 0))
        threshold = mean_d + 1.5 * std_d

        is_abusive = (discount > threshold and discount > 15) or (discount > 25)

        if is_abusive:
            used_threshold = min(threshold, 25.0)
            # Recover gross (pre-discount) amount from the invoice, then apply the threshold discount
            gross_amount = total / (1 - discount / 100) if discount < 100 else total
            expected_amount = gross_amount * (1 - used_threshold / 100)
            leakage = expected_amount - total

            findings.append({
                "rule": "Discount Abuse",
                "description": f"{salesperson} gave {discount:.1f}% discount (threshold: {used_threshold:.1f}%)",
                "customer": str(row.get("customer_name", "")),
                "product": str(row.get("product", "")),
                "invoice_no": str(row.get("invoice_no", "")),
                "amount": total,
                "expected_amount": round(expected_amount, 2),
                "leakage_inr": round(leakage, 2),
                "severity": _severity(leakage),
                "salesperson": salesperson,
                "date": str(row.get("date", ""))[:10] if pd.notna(row.get("date")) else "",
            })

    return findings


# ---------------------------------------------------------------------------
# Rule 3: Missed Billing Detection
# ---------------------------------------------------------------------------
def detect_missed_billing(df: pd.DataFrame) -> list[dict]:
    """
    Flag customers who had invoices in previous months but NO invoice
    in the most recent month.
    """
    findings = []

    if "date" not in df.columns or "customer_name" not in df.columns:
        return findings

    df_dated = df.dropna(subset=["date"]).copy()
    if df_dated.empty:
        return findings

    df_dated["year_month"] = df_dated["date"].dt.to_period("M")
    latest_month = df_dated["year_month"].max()
    previous_months = df_dated[df_dated["year_month"] < latest_month]["year_month"].unique()

    if len(previous_months) == 0:
        return findings

    customers_latest = set(
        df_dated[df_dated["year_month"] == latest_month]["customer_name"].unique()
    )
    customers_previous = set(
        df_dated[df_dated["year_month"] < latest_month]["customer_name"].unique()
    )

    missed_customers = customers_previous - customers_latest

    for customer in missed_customers:
        customer_df = df_dated[df_dated["customer_name"] == customer]
        months_active = customer_df["year_month"].nunique()

        if months_active < 1:
            continue

        # Use last active month's total as the expected amount —
        # more realistic than the mean, which is skewed by large one-off orders
        monthly_totals = customer_df.groupby("year_month")["total_amount"].sum().sort_index()
        last_active_month = monthly_totals.index[-1]
        last_month_total = _safe_float(monthly_totals.iloc[-1])

        last_invoice_row = customer_df.sort_values("date").iloc[-1]
        last_invoice_no = str(last_invoice_row.get("invoice_no", ""))
        last_invoice_date = str(last_invoice_row.get("date", ""))[:10]
        last_invoice_amt = _safe_float(last_invoice_row.get("total_amount", 0))

        # List all distinct products billed to this customer
        all_products = customer_df["product"].dropna().unique().tolist()
        product_summary = ", ".join(all_products[:3])
        if len(all_products) > 3:
            product_summary += f" +{len(all_products) - 3} more"

        last_salesperson = str(last_invoice_row.get("salesperson", ""))

        findings.append({
            "rule": "Missed Billing",
            "description": (
                f"No invoice in {latest_month}. "
                f"Last billed: {last_active_month} (₹{last_month_total:,.2f}). "
                f"Last invoice: {last_invoice_no} on {last_invoice_date} for ₹{last_invoice_amt:,.2f}."
            ),
            "customer": customer,
            "product": product_summary,
            "invoice_no": f"Last: {last_invoice_no}",
            "amount": 0,                                    # ₹0 billed in the missing month
            "expected_amount": round(last_month_total, 2),  # last month's total = realistic baseline
            "leakage_inr": round(last_month_total, 2),
            "severity": _severity(last_month_total),
            "salesperson": last_salesperson,
            "date": str(latest_month),
        })

    return findings


# ---------------------------------------------------------------------------
# Rule 4: Margin Drop Alerts
# ---------------------------------------------------------------------------
def detect_margin_drops(df: pd.DataFrame) -> list[dict]:
    """
    Flag products where actual revenue is >15% below expected revenue
    (quantity * median_price) across all invoices.
    """
    findings = []

    if "unit_price" not in df.columns or "product" not in df.columns:
        return findings

    median_price = df.groupby("product")["unit_price"].median().to_dict()

    product_summary = {}
    for idx, row in df.iterrows():
        product = row.get("product", "")
        quantity = _safe_float(row.get("quantity", 1))
        total = _safe_float(row.get("total_amount", 0))
        std_price = median_price.get(product, 0)

        if product not in product_summary:
            product_summary[product] = {"expected": 0, "actual": 0, "customers": set(), "invoices": []}

        product_summary[product]["expected"] += std_price * quantity
        product_summary[product]["actual"] += total
        product_summary[product]["customers"].add(str(row.get("customer_name", "")))
        product_summary[product]["invoices"].append(str(row.get("invoice_no", "")))

    for product, data in product_summary.items():
        expected = data["expected"]
        actual = data["actual"]

        if expected <= 0:
            continue

        drop_pct = (expected - actual) / expected * 100

        if drop_pct > 15:
            leakage = expected - actual
            customers_str = ", ".join(list(data["customers"])[:3])
            if len(data["customers"]) > 3:
                customers_str += f" +{len(data['customers'])-3} more"

            findings.append({
                "rule": "Margin Drop",
                "description": f"Actual revenue {drop_pct:.1f}% below expected for {product}. Affects {len(data['customers'])} customer(s).",
                "customer": customers_str,
                "product": product,
                "invoice_no": f"{len(data['invoices'])} invoices",
                "amount": round(actual, 2),
                "expected_amount": round(expected, 2),
                "leakage_inr": round(leakage, 2),
                "severity": _severity(leakage),
                "salesperson": "Multiple",
                "date": "Aggregated",
            })

    return findings


# ---------------------------------------------------------------------------
# Rule 5: Duplicate / Erroneous Transactions
# ---------------------------------------------------------------------------
def detect_duplicates(df: pd.DataFrame) -> list[dict]:
    """
    Flag:
    1. Same invoice_no appearing more than once with the same amount
    2. Same customer + product + amount + date appearing more than once
    """
    findings = []

    if "invoice_no" not in df.columns:
        return findings

    flagged_indices = set()

    # Pattern 1: Duplicate invoice_no + amount
    if "total_amount" in df.columns:
        dup_invoice = df[df.duplicated(subset=["invoice_no", "total_amount"], keep=False)]
        for idx, row in dup_invoice.iterrows():
            if idx in flagged_indices:
                continue
            flagged_indices.add(idx)
            leakage = _safe_float(row.get("total_amount", 0))
            findings.append({
                "rule": "Duplicate Transaction",
                "description": f"Invoice {row.get('invoice_no','')} appears multiple times with same amount ₹{leakage:,.2f}",
                "customer": str(row.get("customer_name", "")),
                "product": str(row.get("product", "")),
                "invoice_no": str(row.get("invoice_no", "")),
                "amount": leakage,
                "expected_amount": leakage,
                "leakage_inr": round(leakage, 2),
                "severity": _severity(leakage),
                "salesperson": str(row.get("salesperson", "")),
                "date": str(row.get("date", ""))[:10] if pd.notna(row.get("date")) else "",
            })

    # Pattern 2: Same customer + product + amount + date
    dup_combo_cols = ["customer_name", "product", "total_amount", "date"]
    available_cols = [c for c in dup_combo_cols if c in df.columns]
    if len(available_cols) == len(dup_combo_cols):
        dup_combo = df[df.duplicated(subset=available_cols, keep=False)]
        for idx, row in dup_combo.iterrows():
            if idx in flagged_indices:
                continue
            flagged_indices.add(idx)
            leakage = _safe_float(row.get("total_amount", 0))
            findings.append({
                "rule": "Duplicate Transaction",
                "description": f"Same customer+product+amount+date combination repeated for {row.get('customer_name','')}",
                "customer": str(row.get("customer_name", "")),
                "product": str(row.get("product", "")),
                "invoice_no": str(row.get("invoice_no", "")),
                "amount": leakage,
                "expected_amount": leakage,
                "leakage_inr": round(leakage, 2),
                "severity": _severity(leakage),
                "salesperson": str(row.get("salesperson", "")),
                "date": str(row.get("date", ""))[:10] if pd.notna(row.get("date")) else "",
            })

    return findings


# ---------------------------------------------------------------------------
# Master runner
# ---------------------------------------------------------------------------
def run_all_detections(df: pd.DataFrame) -> dict:
    """
    Run all 5 detection rules and return aggregated findings + summary.
    """
    all_findings = []
    rules_triggered = set()

    rule_functions = [
        detect_price_deviations,
        detect_discount_abuse,
        detect_margin_drops,
        detect_duplicates,
    ]

    for rule_fn in rule_functions:
        try:
            results = rule_fn(df)
            all_findings.extend(results)
            if results:
                rules_triggered.add(results[0]["rule"])
        except Exception as e:
            print(f"Error in {rule_fn.__name__}: {e}")

    # Sort by leakage descending
    all_findings.sort(key=lambda x: x.get("leakage_inr", 0), reverse=True)

    total_leakage = sum(f.get("leakage_inr", 0) for f in all_findings)
    high_count = sum(1 for f in all_findings if f.get("severity") == "High")
    medium_count = sum(1 for f in all_findings if f.get("severity") == "Medium")
    low_count = sum(1 for f in all_findings if f.get("severity") == "Low")

    summary = {
        "total_leakage": round(total_leakage, 2),
        "high_count": high_count,
        "medium_count": medium_count,
        "low_count": low_count,
        "rules_triggered": len(rules_triggered),
        "rules_triggered_names": sorted(list(rules_triggered)),
        "total_findings": len(all_findings),
    }

    return {
        "findings": all_findings,
        "summary": summary,
    }
