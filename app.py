"""
Spreadsheet Risk Linter API — hosted wrapper around risk_linter.py.

Different product from the downloadable risk_linter.py tool: that one's selling point is
"100% local, nothing leaves your machine." This one is the opposite tradeoff, for people who
want to call the same checks from a script, CI job, or automation (Zapier/Make/etc.) instead of
running a local file. Uploaded files are processed in memory/a temp file and deleted immediately
after the response is built — never stored, never logged, never kept beyond the single request.

Free tier: unauthenticated, rate-limited by PythonAnywhere's own free-tier CPU allowance.
"""

import os
import tempfile

from flask import Flask, jsonify, request

from risk_linter import lint_workbook

app = Flask(__name__)

MAX_CONTENT_LENGTH = 5 * 1024 * 1024  # 5 MB — generous for a spreadsheet, bounds abuse
app.config["MAX_CONTENT_LENGTH"] = MAX_CONTENT_LENGTH


@app.after_request
def add_cors_headers(response):
    """Allow browser callers from any origin.

    This endpoint is public and unauthenticated — no cookies, no credentials — so a wildcard
    origin grants a browser nothing that `curl` cannot already do. Without these headers no
    web page can call the API at all, which blocks both the browser demo page and any
    third-party front-end built against the public listing.
    """
    response.headers["Access-Control-Allow-Origin"] = "*"
    response.headers["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS"
    response.headers["Access-Control-Allow-Headers"] = "Content-Type"
    response.headers["Access-Control-Max-Age"] = "86400"
    return response


@app.errorhandler(413)
def too_large(_exc):
    return jsonify({"error": f"File too large. Maximum size is {MAX_CONTENT_LENGTH // (1024 * 1024)} MB."}), 413


@app.route("/", methods=["GET"])
def index():
    return jsonify(
        {
            "service": "Spreadsheet Risk Linter API",
            "usage": "POST an .xlsx file as multipart/form-data under the 'file' field to /lint",
            "privacy": "Uploaded files are processed and deleted immediately — never stored or logged.",
            "source": "https://github.com/krischuang/reconciliation-api",
        }
    )


@app.route("/lint", methods=["POST"])
def lint():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded. POST multipart/form-data with field name 'file'."}), 400

    uploaded = request.files["file"]
    if not uploaded.filename.lower().endswith(".xlsx"):
        return jsonify({"error": "Only .xlsx files are supported."}), 400

    tmp_path = None
    try:
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
            uploaded.save(tmp.name)
            tmp_path = tmp.name

        result = lint_workbook(tmp_path)
        findings = [
            {
                "sheet": f.sheet,
                "cell": f.cell,
                "kind": f.kind,
                "message": f.message,
                "severity": f.severity,
            }
            for f in result.findings
        ]
        return jsonify({"count": len(findings), "findings": findings})
    except Exception as exc:  # noqa: BLE001 — report a clean error to the caller, don't leak internals
        return jsonify({"error": f"Could not process file: {type(exc).__name__}"}), 422
    finally:
        if tmp_path and os.path.exists(tmp_path):
            os.remove(tmp_path)


if __name__ == "__main__":
    app.run(debug=False)
