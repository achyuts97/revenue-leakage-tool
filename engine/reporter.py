"""
Report Generator for Revenue Leakage Engine
Creates formatted Excel reports using xlsxwriter
"""

import io
import pandas as pd
from datetime import datetime


def generate_report(findings: list, summary: dict, original_df: pd.DataFrame) -> bytes:
    """
    Generate a formatted Excel report with 3 sheets:
    - Sheet 1: Executive Summary
    - Sheet 2: All Findings
    - Sheet 3: Raw Data

    Returns bytes of the Excel file.
    """
    output = io.BytesIO()

    workbook = _create_workbook(output)
    formats = _create_formats(workbook)

    _write_executive_summary(workbook, formats, findings, summary)
    _write_all_findings(workbook, formats, findings)
    _write_raw_data(workbook, formats, original_df)

    workbook.close()
    output.seek(0)
    return output.read()


def _create_workbook(output):
    import xlsxwriter
    workbook = xlsxwriter.Workbook(output, {"in_memory": True})
    return workbook


def _create_formats(workbook):
    formats = {}

    # Title format
    formats["title"] = workbook.add_format({
        "bold": True,
        "font_size": 18,
        "font_color": "#FFFFFF",
        "bg_color": "#1a2744",
        "align": "center",
        "valign": "vcenter",
        "border": 0,
    })

    # Subtitle format
    formats["subtitle"] = workbook.add_format({
        "bold": True,
        "font_size": 12,
        "font_color": "#1a2744",
        "bg_color": "#e8ecf5",
        "align": "left",
        "valign": "vcenter",
        "left": 2,
        "left_color": "#e53e3e",
    })

    # Header format
    formats["header"] = workbook.add_format({
        "bold": True,
        "font_size": 11,
        "font_color": "#FFFFFF",
        "bg_color": "#2d3a6b",
        "align": "center",
        "valign": "vcenter",
        "border": 1,
        "border_color": "#FFFFFF",
    })

    # Label format
    formats["label"] = workbook.add_format({
        "bold": True,
        "font_size": 11,
        "font_color": "#2d3a6b",
        "align": "left",
        "valign": "vcenter",
    })

    # Value format
    formats["value"] = workbook.add_format({
        "font_size": 11,
        "align": "left",
        "valign": "vcenter",
        "bg_color": "#f7f9fc",
        "border": 1,
        "border_color": "#d0d7e8",
    })

    # Big number format (red for leakage)
    formats["big_number_red"] = workbook.add_format({
        "bold": True,
        "font_size": 14,
        "font_color": "#e53e3e",
        "num_format": "\"₹\"#,##0.00",
        "align": "right",
        "valign": "vcenter",
        "bg_color": "#fff5f5",
        "border": 1,
        "border_color": "#e53e3e",
    })

    # Currency format
    formats["currency"] = workbook.add_format({
        "num_format": "\"₹\"#,##0.00",
        "align": "right",
        "font_size": 10,
        "border": 1,
        "border_color": "#d0d7e8",
    })

    # Number format
    formats["number"] = workbook.add_format({
        "num_format": "#,##0",
        "align": "center",
        "font_size": 10,
        "border": 1,
        "border_color": "#d0d7e8",
    })

    # Text format
    formats["text"] = workbook.add_format({
        "font_size": 10,
        "align": "left",
        "valign": "vcenter",
        "border": 1,
        "border_color": "#d0d7e8",
        "text_wrap": True,
    })

    # Center text
    formats["text_center"] = workbook.add_format({
        "font_size": 10,
        "align": "center",
        "valign": "vcenter",
        "border": 1,
        "border_color": "#d0d7e8",
    })

    # Severity - High
    formats["severity_high"] = workbook.add_format({
        "bold": True,
        "font_size": 10,
        "font_color": "#FFFFFF",
        "bg_color": "#e53e3e",
        "align": "center",
        "border": 1,
        "border_color": "#d0d7e8",
    })

    # Severity - Medium
    formats["severity_medium"] = workbook.add_format({
        "bold": True,
        "font_size": 10,
        "font_color": "#744210",
        "bg_color": "#f6e05e",
        "align": "center",
        "border": 1,
        "border_color": "#d0d7e8",
    })

    # Severity - Low
    formats["severity_low"] = workbook.add_format({
        "bold": True,
        "font_size": 10,
        "font_color": "#22543d",
        "bg_color": "#9ae6b4",
        "align": "center",
        "border": 1,
        "border_color": "#d0d7e8",
    })

    # Alternating row
    formats["alt_row"] = workbook.add_format({
        "font_size": 10,
        "bg_color": "#eef1f8",
        "border": 1,
        "border_color": "#d0d7e8",
        "text_wrap": True,
    })

    formats["alt_currency"] = workbook.add_format({
        "num_format": "\"₹\"#,##0.00",
        "align": "right",
        "font_size": 10,
        "bg_color": "#eef1f8",
        "border": 1,
        "border_color": "#d0d7e8",
    })

    # Footer
    formats["footer"] = workbook.add_format({
        "italic": True,
        "font_size": 9,
        "font_color": "#718096",
        "align": "center",
    })

    return formats


def _write_executive_summary(workbook, formats, findings, summary):
    ws = workbook.add_worksheet("Executive Summary")
    ws.set_tab_color("#e53e3e")

    ws.set_column("A:A", 35)
    ws.set_column("B:B", 30)
    ws.set_column("C:C", 20)

    # Title
    ws.merge_range("A1:C1", "PROFIT INTELLIGENCE PLATFORM", formats["title"])
    ws.set_row(0, 35)

    ws.merge_range("A2:C2", "Revenue Leakage Engine — Executive Summary", formats["subtitle"])
    ws.set_row(1, 25)

    ws.write("A3", f"Generated: {datetime.now().strftime('%d %B %Y, %I:%M %p')}", formats["footer"])
    ws.write_blank("B3", None, formats["footer"])
    ws.write_blank("C3", None, formats["footer"])

    # Summary KPIs
    row = 4
    ws.write(row, 0, "LEAKAGE SUMMARY", formats["label"])
    row += 1

    kpis = [
        ("Total Revenue Leakage Detected", summary.get("total_leakage", 0), "big_number_red"),
        ("Total Findings", summary.get("total_findings", 0), "number"),
        ("High Severity Issues", summary.get("high_count", 0), "number"),
        ("Medium Severity Issues", summary.get("medium_count", 0), "number"),
        ("Low Severity Issues", summary.get("low_count", 0), "number"),
        ("Rules Triggered", summary.get("rules_triggered", 0), "number"),
    ]

    for label, val, fmt_key in kpis:
        ws.write(row, 0, label, formats["label"])
        if fmt_key == "big_number_red":
            ws.write(row, 1, val, formats["big_number_red"])
        elif fmt_key == "number":
            ws.write(row, 1, val, formats["value"])
        else:
            ws.write(row, 1, val, formats["value"])
        row += 1

    row += 1

    # Rules triggered
    ws.write(row, 0, "Rules Triggered:", formats["label"])
    rules_names = ", ".join(summary.get("rules_triggered_names", []))
    ws.write(row, 1, rules_names, formats["value"])
    row += 2

    # Top 5 findings
    ws.write(row, 0, "TOP 5 HIGH-IMPACT FINDINGS", formats["label"])
    row += 1

    top5_headers = ["Rule", "Customer", "Product", "Invoice No", "Leakage (₹)", "Severity"]
    for col_idx, h in enumerate(top5_headers):
        ws.write(row, col_idx, h, formats["header"])
    row += 1

    top5 = findings[:5]
    for finding in top5:
        sev = finding.get("severity", "Low")
        sev_fmt = formats.get(f"severity_{sev.lower()}", formats["text_center"])

        ws.write(row, 0, finding.get("rule", ""), formats["text"])
        ws.write(row, 1, finding.get("customer", ""), formats["text"])
        ws.write(row, 2, finding.get("product", ""), formats["text"])
        ws.write(row, 3, finding.get("invoice_no", ""), formats["text_center"])
        ws.write(row, 4, finding.get("leakage_inr", 0), formats["currency"])
        ws.write(row, 5, sev, sev_fmt)
        row += 1

    row += 2
    ws.merge_range(row, 0, row, 2,
        "Built for Indian SMEs | Profit Intelligence Platform",
        formats["footer"])


def _write_all_findings(workbook, formats, findings):
    ws = workbook.add_worksheet("All Findings")
    ws.set_tab_color("#2d3a6b")

    ws.set_column("A:A", 22)
    ws.set_column("B:B", 35)
    ws.set_column("C:C", 28)
    ws.set_column("D:D", 22)
    ws.set_column("E:E", 18)
    ws.set_column("F:F", 16)
    ws.set_column("G:G", 16)
    ws.set_column("H:H", 16)
    ws.set_column("I:I", 12)
    ws.set_column("J:J", 18)

    ws.merge_range("A1:J1", "All Revenue Leakage Findings", formats["title"])
    ws.set_row(0, 30)

    headers = [
        "Rule", "Description", "Customer", "Product",
        "Invoice No", "Actual Amount (₹)", "Expected Amount (₹)",
        "Leakage (₹)", "Severity", "Salesperson"
    ]

    row = 1
    for col_idx, h in enumerate(headers):
        ws.write(row, col_idx, h, formats["header"])
    ws.set_row(row, 20)
    row += 1

    for i, finding in enumerate(findings):
        is_alt = (i % 2 == 0)
        base_fmt = formats["alt_row"] if is_alt else formats["text"]
        cur_fmt = formats["alt_currency"] if is_alt else formats["currency"]

        sev = finding.get("severity", "Low")
        sev_fmt = formats.get(f"severity_{sev.lower()}", formats["text_center"])

        ws.write(row, 0, finding.get("rule", ""), base_fmt)
        ws.write(row, 1, finding.get("description", ""), base_fmt)
        ws.write(row, 2, finding.get("customer", ""), base_fmt)
        ws.write(row, 3, finding.get("product", ""), base_fmt)
        ws.write(row, 4, finding.get("invoice_no", ""), formats["text_center"])
        ws.write(row, 5, finding.get("amount", 0), cur_fmt)
        ws.write(row, 6, finding.get("expected_amount", 0), cur_fmt)
        ws.write(row, 7, finding.get("leakage_inr", 0), cur_fmt)
        ws.write(row, 8, sev, sev_fmt)
        ws.write(row, 9, finding.get("salesperson", ""), base_fmt)
        ws.set_row(row, 18)
        row += 1

    # Auto-filter
    ws.autofilter(1, 0, row - 1, len(headers) - 1)


def _write_raw_data(workbook, formats, df):
    ws = workbook.add_worksheet("Raw Data")
    ws.set_tab_color("#38a169")

    if df.empty:
        ws.write(0, 0, "No data available", formats["text"])
        return

    ws.merge_range(0, 0, 0, len(df.columns) - 1, "Cleaned Raw Data", formats["title"])
    ws.set_row(0, 30)

    # Headers
    for col_idx, col_name in enumerate(df.columns):
        ws.write(1, col_idx, str(col_name).replace("_", " ").title(), formats["header"])
        # Set column width
        max_len = max(len(str(col_name)) + 2, 12)
        ws.set_column(col_idx, col_idx, min(max_len, 25))

    # Data rows
    for row_idx, (_, row) in enumerate(df.iterrows()):
        is_alt = (row_idx % 2 == 0)
        base_fmt = formats["alt_row"] if is_alt else formats["text"]

        for col_idx, col_name in enumerate(df.columns):
            val = row[col_name]
            if pd.isna(val):
                ws.write(row_idx + 2, col_idx, "", base_fmt)
            elif col_name in ("total_amount", "unit_price"):
                cur_fmt = formats["alt_currency"] if is_alt else formats["currency"]
                ws.write(row_idx + 2, col_idx, float(val), cur_fmt)
            elif hasattr(val, "strftime"):
                ws.write(row_idx + 2, col_idx, str(val)[:10], base_fmt)
            else:
                ws.write(row_idx + 2, col_idx, val, base_fmt)

    ws.autofilter(1, 0, len(df) + 1, len(df.columns) - 1)
