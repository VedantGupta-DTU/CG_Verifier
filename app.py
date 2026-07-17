#!/usr/bin/env python3
"""
CG Verifier — web frontend.

Upload an .xlsx sheet with 'Roll No' and 'Aggregate CGPA' columns; the app
verifies each CGPA against resulthubdtu.com and returns a color-coded workbook
plus a live summary. Run:

    python3 app.py            # then open http://127.0.0.1:5000

The heavy lifting lives in verify_cgpa.py; this file is just the HTTP layer.

The verified workbook is returned inline as base64 in the /verify JSON
response (decoded client-side into a download) rather than stashed server-side
for a later /download request. This keeps the app fully stateless, which
matters on serverless platforms (e.g. Vercel) where consecutive requests from
the same browser can land on different, independent container instances —
anything held in memory (or on local disk) between requests would be
invisible to whichever instance handles the next one.
"""

import base64
import io

from flask import Flask, jsonify, render_template, request
from openpyxl import load_workbook

from verify_cgpa import verify_workbook

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024  # 25 MB upload cap


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/ping")
def ping():
    """Trivial, dependency-free health/warm-up endpoint.

    Deliberately does nothing besides return 200 — no file I/O, no network
    call to resulthubdtu.com — so it's cheap to hit on a schedule to reduce
    cold-start latency on serverless platforms. See README for how to wire it
    up to Vercel Cron (or an external pinger).
    """
    return jsonify(status="ok"), 200


@app.route("/verify", methods=["POST"])
def verify():
    file = request.files.get("file")
    if file is None or file.filename == "":
        return jsonify(error="No file was uploaded."), 400
    if not file.filename.lower().endswith((".xlsx", ".xlsm")):
        return jsonify(error="Please upload an .xlsx file."), 400

    refresh = request.form.get("refresh") == "true"

    cutoff = None
    cutoff_raw = (request.form.get("cutoff") or "").strip()
    if cutoff_raw:
        try:
            cutoff = float(cutoff_raw)
        except ValueError:
            return jsonify(error=f"'{cutoff_raw}' is not a valid CGPA "
                                 f"cutoff."), 400
        if not (0 <= cutoff <= 10):
            return jsonify(error="CGPA cutoff must be between 0 and 10."), 400

    try:
        wb = load_workbook(file.stream)
    except Exception:
        return jsonify(error="Could not read that file as an Excel "
                             "workbook. Is it a valid .xlsx?"), 400

    try:
        summary = verify_workbook(wb, refresh=refresh, cutoff=cutoff,
                                  log=lambda *a: None)
    except ValueError as exc:
        return jsonify(error=str(exc)), 400
    except Exception as exc:  # unexpected — surface a clean message
        return jsonify(error=f"Verification failed: {exc}"), 500

    # Serialize the color-coded workbook and hand the bytes straight back —
    # no server-side stash, no second request, no cross-instance state.
    buf = io.BytesIO()
    wb.save(buf)
    file_b64 = base64.b64encode(buf.getvalue()).decode("ascii")

    base = file.filename.rsplit(".", 1)[0]
    out_name = f"{base}_verified.xlsx"

    # Trim the results payload the browser previews: only flagged rows in
    # detail, plus the headline counts (full colored data is in the file).
    flagged = [r for r in summary["results"] if r["status"] != "exact"]
    payload = {
        "filename": out_name,
        "file_b64": file_b64,
        "counts": summary["counts"],
        "total": summary["total"],
        "years": summary["years"],
        "fetch_errors": summary["fetch_errors"],
        "cutoff": summary["cutoff"],
        "flagged": flagged,
    }
    return jsonify(payload)


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
