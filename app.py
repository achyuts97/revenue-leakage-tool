"""
Profit Intelligence Platform — Revenue Leakage Engine
Production Flask application  (Gated / Lead-capture build)

Flow:
  1. User uploads invoice file  → analysis runs normally
  2. /upload returns ONLY summary stats (total leakage, counts) — NO findings detail
  3. User sees teaser screen with blurred/locked details
  4. User fills in lead form (name, email, phone, company, designation)
  5. /capture-lead saves lead to Supabase → returns findings payload
  6. Frontend unlocks full detail view + report download
"""

import os
import io
import datetime
import traceback

import pandas as pd
from dotenv import load_dotenv
from flask import Flask, request, jsonify, render_template, send_file

from config import Config
from engine.cleaner import clean_data, read_file
from engine.detector import run_all_detections
from engine.reporter import generate_report

load_dotenv()

app = Flask(__name__)
app.config.from_object(Config)

# ---------------------------------------------------------------------------
# Security headers (applied to every response)
# ---------------------------------------------------------------------------
@app.after_request
def set_security_headers(response):
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["X-Frame-Options"] = "SAMEORIGIN"
    response.headers["X-XSS-Protection"] = "1; mode=block"
    response.headers["Referrer-Policy"] = "strict-origin-when-cross-origin"
    return response


# ---------------------------------------------------------------------------
# Supabase helpers
# ---------------------------------------------------------------------------
def _get_supabase():
    if not app.config["USE_SUPABASE"]:
        return None
    try:
        from supabase import create_client
        return create_client(app.config["SUPABASE_URL"], app.config["SUPABASE_KEY"])
    except Exception:
        return None


def _save_lead(payload: dict):
    """Save lead details to Supabase `leads` table. Silent on failure."""
    client = _get_supabase()
    if not client:
        return
    try:
        client.table("leads").insert(payload).execute()
    except Exception:
        pass


# ---------------------------------------------------------------------------
# In-memory scan cache  (findings stored server-side, keyed by scan_id)
# A visitor gets findings only after submitting the lead form.
# ---------------------------------------------------------------------------
import uuid, threading
_scan_cache: dict = {}
_cache_lock = threading.Lock()

def _store_scan(findings, summary, raw_data, source) -> str:
    scan_id = str(uuid.uuid4())
    with _cache_lock:
        _scan_cache[scan_id] = {
            "findings": findings,
            "summary":  summary,
            "raw_data": raw_data,
            "source":   source,
            "created":  datetime.datetime.utcnow(),
        }
        # Keep cache lean — drop entries older than 2 hours
        cutoff = datetime.datetime.utcnow() - datetime.timedelta(hours=2)
        expired = [k for k, v in _scan_cache.items() if v["created"] < cutoff]
        for k in expired:
            del _scan_cache[k]
    return scan_id


def _retrieve_scan(scan_id: str) -> dict | None:
    with _cache_lock:
        return _scan_cache.get(scan_id)


# ---------------------------------------------------------------------------
# Sample file routing  (one file per source, served by name)
# ---------------------------------------------------------------------------
SAMPLE_FILES = {
    "tally":  "tally_export.xlsx",
    "zoho":   "zoho_export.xlsx",
    "busy":   "busy_export.xlsx",
    "excel":  "excel_upload.xlsx",
    "crm":    "crm_orders.csv",
}
SAMPLE_DIR = os.path.join(os.path.dirname(__file__), "sample_data")


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------
@app.route("/")
def index():
    return render_template("index.html")


@app.route("/upload", methods=["POST"])
def upload():
    if "file" not in request.files:
        return jsonify({"error": "No file provided"}), 400

    file = request.files["file"]
    if not file.filename:
        return jsonify({"error": "No file selected"}), 400

    _, ext = os.path.splitext(file.filename.lower())
    if ext not in app.config["ALLOWED_EXTENSIONS"]:
        return jsonify({"error": f"Only {', '.join(app.config['ALLOWED_EXTENSIONS'])} files are accepted"}), 400

    try:
        file_bytes = file.read()

        # Extra guard: reject clearly oversized payloads (belt-and-suspenders
        # alongside Flask's MAX_CONTENT_LENGTH)
        if len(file_bytes) > app.config["MAX_CONTENT_LENGTH"]:
            return jsonify({"error": "File too large. Maximum size is 10 MB."}), 413

        df = read_file(io.BytesIO(file_bytes), file.filename)

        if df is None or df.empty:
            return jsonify({"error": "The uploaded file contains no data"}), 400

        cleaned_df, clean_summary = clean_data(df)

        required = ["invoice_no", "date", "customer_name", "product",
                    "quantity", "unit_price", "discount_pct", "total_amount", "salesperson"]
        missing = [c for c in required if c not in cleaned_df.columns]
        if missing:
            return jsonify({
                "error": f"Could not map columns: {', '.join(missing)}. "
                         f"Detected columns: {', '.join(cleaned_df.columns.tolist())}"
            }), 400

        results  = run_all_detections(cleaned_df)
        findings = results["findings"]
        summary  = results["summary"]

        # Serialise dates for JSON
        df_json = cleaned_df.copy()
        for col in df_json.columns:
            if pd.api.types.is_datetime64_any_dtype(df_json[col]):
                df_json[col] = df_json[col].dt.strftime("%Y-%m-%d")
        raw_data = df_json.to_dict(orient="records")

        source  = clean_summary.get("source_detected", "Unknown")

        # Store full findings server-side; return only a scan_id + summary to
        # the browser.  Findings are released only after lead form submission.
        scan_id = _store_scan(findings, summary, raw_data, source)

        # Build safe teaser: rule names + severity counts only — no customers,
        # invoice numbers, or amounts that would give away the detail.
        rules_hit = list({f["rule"] for f in findings})
        severity_counts = {
            "high":   summary.get("high_count", 0),
            "medium": summary.get("medium_count", 0),
            "low":    summary.get("low_count", 0),
        }

        return jsonify({
            "success":         True,
            "scan_id":         scan_id,           # needed to unlock after form
            "source_detected": source,
            "rows_analyzed":   len(cleaned_df),
            # Summary numbers — shown on the teaser screen
            "summary": {
                "total_leakage":   summary.get("total_leakage", 0),
                "total_findings":  summary.get("total_findings", 0),
                "rules_triggered": summary.get("rules_triggered", 0),
                "severity_counts": severity_counts,
                "rules_hit":       rules_hit,
            },
            # No findings, no raw_data — gated until lead form submitted
        })

    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": f"Processing error: {str(e)}"}), 500


@app.route("/download-report", methods=["POST"])
def download_report():
    try:
        body = request.get_json(silent=True)
        if not body:
            return jsonify({"error": "No JSON body"}), 400

        findings   = body.get("findings", [])
        summary    = body.get("summary", {})
        raw_data   = body.get("raw_data", [])
        original_df = pd.DataFrame(raw_data) if raw_data else pd.DataFrame()

        report_bytes = generate_report(findings, summary, original_df)
        timestamp    = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

        return send_file(
            io.BytesIO(report_bytes),
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=f"revenue_leakage_report_{timestamp}.xlsx",
        )

    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": f"Report generation error: {str(e)}"}), 500


@app.route("/capture-lead", methods=["POST"])
def capture_lead():
    """
    Accept lead form details + scan_id.
    1. Validate inputs
    2. Save lead to Supabase
    3. Return the full findings payload for that scan
    """
    body = request.get_json(silent=True)
    if not body:
        return jsonify({"error": "No data provided"}), 400

    # ── Validate required fields ─────────────────────────────────────────────
    required_fields = ["name", "email", "phone", "company", "scan_id"]
    missing = [f for f in required_fields if not body.get(f, "").strip()]
    if missing:
        return jsonify({"error": f"Please fill in: {', '.join(missing)}"}), 400

    # Basic email sanity check
    email = body["email"].strip()
    if "@" not in email or "." not in email.split("@")[-1]:
        return jsonify({"error": "Please enter a valid email address"}), 400

    scan_id = body["scan_id"].strip()
    scan    = _retrieve_scan(scan_id)
    if not scan:
        return jsonify({"error": "Scan session expired. Please re-upload your file."}), 404

    # ── Save lead ────────────────────────────────────────────────────────────
    _save_lead({
        "created_at":     datetime.datetime.utcnow().isoformat(),
        "name":           body["name"].strip(),
        "email":          email,
        "phone":          body.get("phone", "").strip(),
        "company":        body.get("company", "").strip(),
        "designation":    body.get("designation", "").strip(),
        "source":         scan["source"],
        "rows_analyzed":  len(scan["raw_data"]),
        "total_leakage":  scan["summary"].get("total_leakage", 0),
        "findings_count": scan["summary"].get("total_findings", 0),
    })

    # ── Return full findings ─────────────────────────────────────────────────
    return jsonify({
        "success":         True,
        "findings":        scan["findings"],
        "summary":         scan["summary"],
        "raw_data":        scan["raw_data"],
        "source_detected": scan["source"],
        "rows_analyzed":   len(scan["raw_data"]),
    })


@app.route("/sample/<source>")
def sample_download(source):
    """Serve a source-specific sample file, e.g. /sample/tally"""
    fname = SAMPLE_FILES.get(source.lower())
    if not fname:
        return jsonify({"error": f"Unknown source '{source}'. Choose from: {', '.join(SAMPLE_FILES)}"}), 404

    path = os.path.join(SAMPLE_DIR, fname)
    if not os.path.exists(path):
        return jsonify({"error": "Sample file not found on server"}), 404

    mime = "text/csv" if fname.endswith(".csv") else \
           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return send_file(path, mimetype=mime, as_attachment=True, download_name=fname)


# ---------------------------------------------------------------------------
# Error handlers
# ---------------------------------------------------------------------------
@app.errorhandler(413)
def too_large(_):
    return jsonify({"error": "File too large. Maximum upload size is 10 MB."}), 413

@app.errorhandler(404)
def not_found(_):
    return render_template("index.html"), 404

@app.errorhandler(500)
def server_error(_):
    return jsonify({"error": "Internal server error"}), 500


# ---------------------------------------------------------------------------
# Entry point (dev only — Gunicorn is used in production)
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    app.run(debug=False, host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
