"""
Data Cleaning Module for Revenue Leakage Engine
Cleans and standardizes uploaded invoice data.
Supports auto-detection and normalization of 5 source formats:
  Tally ERP, Zoho Books, Busy Accounting, Manual Excel, CRM (Salesforce/Zoho CRM)
"""

import io
import os
import pandas as pd
import numpy as np
import re


# ---------------------------------------------------------------------------
# Column alias map  →  standard schema name
# ---------------------------------------------------------------------------
COLUMN_ALIASES: dict[str, list[str]] = {
    "invoice_no":    ["invoice_no", "invoice number", "vch no.", "bill no.", "order id"],
    "date":          ["date", "invoice date", "voucher date", "bill date", "close date"],
    "customer_name": ["customer_name", "customer name", "party name", "account name"],
    "product":       ["product", "item name", "product name"],
    "quantity":      ["quantity", "qty", "qty.", "units"],
    "unit_price":    ["unit_price", "unit price", "rate", "price", "list price"],
    "discount_pct":  ["discount_pct", "discount %", "discount (%)", "disc%", "disc %", "discount"],
    "total_amount":  ["total_amount", "amount", "item total (\u20b9)", "item total",
                      "net amount", "order value", "total price", "total amt"],
    "salesperson":   ["salesperson", "sales person", "sales person name",
                      "agent", "owner"],
}

# Source signatures — matched against lowercased column names
_SOURCE_SIGNATURES: dict[str, set[str]] = {
    "Tally": {
        "vch no.", "party name", "item name", "rate",
        "disc %", "taxable amt", "cgst amt", "sgst amt", "total amt",
    },
    "Zoho Books": {
        "invoice number", "invoice date", "customer name",
        "item name", "unit price", "item total (\u20b9)", "cgst (%)", "sgst (%)",
        "invoice total (\u20b9)", "sales person name",
    },
    "Busy": {
        "bill no.", "bill date", "party name",
        "taxable amt", "cgst amt", "sgst amt", "total amt", "agent",
    },
    "Excel": {
        "invoice_no", "date", "customer_name", "product",
        "quantity", "unit_price", "discount_pct", "total_amount", "salesperson",
    },
    "CRM": {
        "opportunity name", "account name", "stage",
        "close date", "product name", "total price", "owner", "campaign",
    },
}

STANDARD_COLUMNS = list(COLUMN_ALIASES.keys())

# Columns to DROP after mapping (source-specific extras)
_COLS_TO_DROP: dict[str, set[str]] = {
    "Tally": {
        "voucher type", "hsn/sac", "unit", "cgst %", "cgst amt",
        "sgst %", "sgst amt", "narration", "taxable amt",
    },
    "Zoho Books": {
        "due date", "status", "customer gstin", "hsn/sac code", "unit",
        "cgst (%)", "cgst (\u20b9)", "sgst (%)", "sgst (\u20b9)",
        "invoice total (\u20b9)", "balance due (\u20b9)", "currency", "payment terms",
    },
    "Busy": {
        "sr.no.", "state", "hsn", "unit", "gst%", "cgst amt", "sgst amt",
        "remarks", "taxable amt",
    },
    "CRM": {
        "opportunity name", "stage", "created date", "last modified date",
        "lead source", "type", "campaign",
    },
}


# ---------------------------------------------------------------------------
# read_file  — smart reader that handles metadata header rows
# ---------------------------------------------------------------------------
def read_file(filepath_or_bytes, filename: str) -> pd.DataFrame:
    """
    Read an uploaded file (path or bytes) and return a raw DataFrame.

    For .xlsx files with metadata rows at the top (Tally, Zoho, Busy),
    scans the first 10 rows to locate the real header row, then re-reads
    from that row onward.

    For .csv files, reads normally.

    Returns raw DataFrame ready for detect_and_normalize().
    """
    _, ext = os.path.splitext(filename.lower())

    if isinstance(filepath_or_bytes, (str, os.PathLike)):
        with open(filepath_or_bytes, "rb") as fh:
            raw_bytes = fh.read()
    elif hasattr(filepath_or_bytes, "read"):
        raw_bytes = filepath_or_bytes.read()
    else:
        raw_bytes = bytes(filepath_or_bytes)

    if ext == ".csv":
        return pd.read_csv(io.BytesIO(raw_bytes))

    # Build a flattened set of all known column aliases (lowercase)
    all_known_aliases: set[str] = set()
    for aliases in COLUMN_ALIASES.values():
        for a in aliases:
            all_known_aliases.add(a.strip().lower())
    # Also add the signature-column names from each source
    for sig in _SOURCE_SIGNATURES.values():
        all_known_aliases.update(sig)

    # Read first 10 rows without a header to probe for the real header row
    probe = pd.read_excel(io.BytesIO(raw_bytes), header=None, nrows=10)

    best_row  = 0
    best_score = 0

    for row_idx in range(len(probe)):
        row_vals = probe.iloc[row_idx].dropna().tolist()
        score = sum(
            1 for v in row_vals
            if isinstance(v, str) and v.strip().lower() in all_known_aliases
        )
        if score > best_score:
            best_score = score
            best_row   = row_idx

    # Re-read from the identified header row
    df = pd.read_excel(io.BytesIO(raw_bytes), header=best_row)

    # Drop rows where ALL values are NaN (blank separator rows)
    df = df.dropna(how="all").reset_index(drop=True)

    return df


# ---------------------------------------------------------------------------
# detect_and_normalize
# ---------------------------------------------------------------------------
def detect_and_normalize(df: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """
    Auto-detect the source format of a DataFrame and normalize it to the
    standard schema.

    Steps:
        1. Lowercase column names for matching.
        2. Score each known source by signature-column overlap.
        3. Rename matched columns to standard names.
        4. Drop source-specific columns not needed downstream.

    Returns:
        (normalized_df,  info_dict)
        info_dict keys:
            source_detected  – "Tally" | "Zoho Books" | "Busy" | "Excel" | "CRM" | "Unknown"
            columns_mapped   – {original_col: standard_col, ...}
    """
    df = df.copy()

    # Remove the totals/grand-total trailer rows that Tally/Busy append.
    # Identify by: invoice_no column contains "Total" or is blank while
    # most other columns are also blank (we do this after column rename below).

    # Build lookup: lowercased original col → original col name
    lowered_cols = {col.strip().lower(): col for col in df.columns}

    # ── Detect source ────────────────────────────────────────────────────────
    source_detected = "Unknown"
    best_score = 0
    for source, sig in _SOURCE_SIGNATURES.items():
        score = sum(1 for s in sig if s in lowered_cols)
        if score > best_score:
            best_score   = score
            source_detected = source

    # ── Build rename map ─────────────────────────────────────────────────────
    alias_to_standard: dict[str, str] = {}
    for std_name, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            alias_to_standard[alias.strip().lower()] = std_name

    rename_map:    dict[str, str] = {}
    columns_mapped: dict[str, str] = {}

    for lc_col, orig_col in lowered_cols.items():
        if lc_col in alias_to_standard:
            std = alias_to_standard[lc_col]
            rename_map[orig_col]    = std
            columns_mapped[orig_col] = std

    df = df.rename(columns=rename_map)

    # ── Drop source-specific extra columns ───────────────────────────────────
    drop_lc: set[str] = _COLS_TO_DROP.get(source_detected, set())
    # We compare against the current (post-rename) column names lowercased
    cols_to_drop = [
        c for c in df.columns
        if c.strip().lower() in drop_lc and c not in STANDARD_COLUMNS
    ]
    df = df.drop(columns=cols_to_drop, errors="ignore")

    # ── Keep only standard columns ────────────────────────────────────────────
    cols_to_keep = [c for c in df.columns if c in STANDARD_COLUMNS]
    df = df[cols_to_keep]

    # ── Remove trailer rows (Tally/Busy "Total" / "Grand Total" lines) ───────
    # These rows have "Total" or "Grand Total" in invoice_no OR customer_name,
    # with all numeric columns as sums (no real invoice_no).
    trailer_values = {"total", "grand total", "nan", ""}
    mask_total = pd.Series([False] * len(df), index=df.index)
    for check_col in ("invoice_no", "customer_name"):
        if check_col in df.columns:
            mask_total = mask_total | df[check_col].astype(str).str.strip().str.lower().isin(
                trailer_values
            )
    df = df[~mask_total].reset_index(drop=True)

    info = {
        "source_detected": source_detected,
        "columns_mapped":  columns_mapped,
    }
    return df, info


# ---------------------------------------------------------------------------
# clean_data  (main entry point – unchanged public signature)
# ---------------------------------------------------------------------------
def clean_data(df: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """
    Detect source format, normalize columns, then clean and standardize the
    invoice DataFrame.

    Returns:
        tuple: (cleaned_df, summary_dict)
    """
    summary = {
        "original_rows":       len(df),
        "source_detected":     "Unknown",
        "columns_mapped":      {},
        "duplicates_removed":  0,
        "columns_renamed":     [],
        "whitespace_stripped": 0,
        "date_columns_parsed": [],
        "null_values_found":   {},
        "final_rows":          0,
    }

    # ── Step 0: Detect source and normalize column names ────────────────────
    df, norm_info = detect_and_normalize(df)
    summary["source_detected"] = norm_info["source_detected"]
    summary["columns_mapped"]  = norm_info["columns_mapped"]
    summary["columns_renamed"] = [
        f"{orig} -> {std}" for orig, std in norm_info["columns_mapped"].items()
        if orig != std
    ]

    # ── Step 1: Strip whitespace from all string columns ────────────────────
    strip_count = 0
    for col in df.columns:
        if df[col].dtype == object:
            before = df[col].copy()
            df[col] = df[col].apply(lambda x: x.strip() if isinstance(x, str) else x)
            changed = (before != df[col]).sum()
            strip_count += int(changed)
    summary["whitespace_stripped"] = strip_count

    # ── Step 2: Remove exact duplicate rows ─────────────────────────────────
    before_dedup = len(df)
    df = df.drop_duplicates()
    summary["duplicates_removed"] = before_dedup - len(df)

    # ── Step 3: Normalize customer names (title case) ───────────────────────
    if "customer_name" in df.columns:
        df["customer_name"] = df["customer_name"].apply(
            lambda x: str(x).title().strip() if pd.notna(x) else x
        )

    # ── Step 4: Normalize product names (uppercase) ─────────────────────────
    if "product" in df.columns:
        df["product"] = df["product"].apply(
            lambda x: str(x).upper().strip() if pd.notna(x) else x
        )

    # ── Step 5: Parse date columns ───────────────────────────────────────────
    date_candidates = {"date", "invoice_date", "order_date", "bill_date"}
    for col in df.columns:
        if col in date_candidates or "date" in col:
            try:
                df[col] = pd.to_datetime(df[col], dayfirst=True, errors="coerce")
                summary["date_columns_parsed"].append(col)
            except Exception:
                pass

    # ── Step 6: Ensure numeric columns are numeric ───────────────────────────
    numeric_candidates = ["quantity", "unit_price", "discount_pct", "total_amount"]
    for col in numeric_candidates:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    # ── Step 7: Record null values ───────────────────────────────────────────
    null_report = {}
    for col in df.columns:
        null_count = int(df[col].isna().sum())
        if null_count > 0:
            null_report[col] = null_count
    summary["null_values_found"] = null_report

    # ── Step 8: Fill missing discount_pct with 0 ────────────────────────────
    if "discount_pct" in df.columns:
        df["discount_pct"] = df["discount_pct"].fillna(0)

    # ── Step 9: Reset index ──────────────────────────────────────────────────
    df = df.reset_index(drop=True)
    summary["final_rows"] = len(df)

    return df, summary
