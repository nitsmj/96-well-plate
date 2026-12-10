"""Flask application for the interactive Well Plate Layout & Assay Workbench."""

from __future__ import annotations

import os
import re
import socket
import sys
import threading
import webbrowser

from flask import Flask, Response, jsonify, render_template, request

from plate_logic import generate_plate_pdf, inspect_spreadsheet_bytes


def _resource_base_dir() -> str:
    """Return base directory for templates/static, supporting PyInstaller bundles."""
    return getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))


_BASE_DIR = _resource_base_dir()
app = Flask(
    __name__,
    template_folder=os.path.join(_BASE_DIR, "templates"),
    static_folder=os.path.join(_BASE_DIR, "static"),
)
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024  # 25 MB upload limit


@app.get("/")
def index() -> str:
    return render_template("index.html")


@app.get("/api/health")
def health() -> Response:
    return jsonify({"status": "ok"})


@app.post("/api/excel/inspect")
def api_excel_inspect() -> tuple[Response, int] | Response:
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded."}), 400
    uploaded = request.files["file"]
    filename = uploaded.filename or "upload.xlsx"
    file_bytes = uploaded.read()
    if not file_bytes:
        return jsonify({"error": "Uploaded file is empty."}), 400
    try:
        result = inspect_spreadsheet_bytes(file_bytes, filename)
        return jsonify(result)
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    except Exception as exc:
        return jsonify({"error": f"Failed to read spreadsheet: {exc}"}), 400


@app.post("/api/export/pdf")
def api_export_pdf() -> tuple[Response, int] | Response:
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict):
        return jsonify({"error": "Invalid plate payload."}), 400
    try:
        pdf_bytes = generate_plate_pdf(payload)
    except Exception as exc:
        return jsonify({"error": f"PDF generation failed: {exc}"}), 500

    raw_title = str(payload.get("title") or "well-plate-report").strip()
    safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", raw_title).strip("_") or "well-plate-report"
    return Response(
        pdf_bytes,
        mimetype="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{safe_name}.pdf"'},
    )


def _pick_port(host: str, preferred: int) -> int:
    """Return preferred port if free, otherwise request an open port from the OS."""
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        if sock.connect_ex((host, preferred)) != 0:
            return preferred
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind((host, 0))
        return int(sock.getsockname()[1])


if __name__ == "__main__":
    host = os.environ.get("WELL_PLATE_HOST", "127.0.0.1")
    requested_port = os.environ.get("WELL_PLATE_PORT")
    port = int(requested_port) if requested_port else _pick_port(host, 5050)
    should_open = (
        os.environ.get("WELL_PLATE_OPEN_BROWSER") == "1"
        or getattr(sys, "frozen", False)
    )
    if should_open:
        url = f"http://{host}:{port}"
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    print(f"WellPlate Studio running at http://{host}:{port}")
    app.run(host=host, port=port, debug=False)
