#!/usr/bin/env python3
"""Local web interface for the flight dynamic maintenance audit tool."""

from __future__ import annotations

import uuid
import socket
import sys
import threading
import webbrowser
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file
from werkzeug.utils import secure_filename

from flight_monitor_audit import build_findings, build_report_lines, build_visual_summary, load_sheet, write_output


def app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def resource_dir() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    return Path(__file__).resolve().parent


ROOT = app_dir()
RESOURCE_ROOT = resource_dir()
UPLOAD_DIR = ROOT / "web_uploads"
OUTPUT_DIR = ROOT / "web_outputs"
ALLOWED_EXTENSIONS = {".xls", ".xlsx", ".xlsm"}

app = Flask(
    __name__,
    template_folder=str(RESOURCE_ROOT / "templates"),
    static_folder=str(RESOURCE_ROOT / "static"),
)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024


def allowed_file(filename: str) -> bool:
    return Path(filename).suffix.lower() in ALLOWED_EXTENSIONS


def safe_name(filename: str) -> str:
    secured = secure_filename(filename)
    return secured or f"flight_dynamic{Path(filename).suffix.lower()}"


@app.get("/")
def index():
    return render_template("index.html")


@app.post("/api/audit")
def audit_file():
    upload = request.files.get("file")
    if upload is None or not upload.filename:
        return jsonify({"error": "请选择需要督查的 Excel 文件。"}), 400
    if not allowed_file(upload.filename):
        return jsonify({"error": "仅支持 .xls、.xlsx、.xlsm 文件。"}), 400

    job_id = uuid.uuid4().hex
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    original_name = upload.filename
    input_path = UPLOAD_DIR / f"{job_id}_{safe_name(original_name)}"
    upload.save(input_path)

    try:
        sheet = load_sheet(input_path)
        findings = build_findings(sheet)
        output_path = OUTPUT_DIR / f"{Path(original_name).stem}_督查结果_{job_id[:8]}.xlsx"
        write_output(findings, output_path)
    except Exception as exc:
        return jsonify({"error": f"检查失败：{exc}"}), 400

    report_lines = build_report_lines(findings)
    visual_summary = build_visual_summary(findings)

    return jsonify(
        {
            "jobId": job_id,
            "fileName": original_name,
            "downloadUrl": f"/download/{output_path.name}",
            "summary": [{"category": category, "count": len(rows)} for category, rows in findings.items()],
            "visualSummary": visual_summary,
            "total": sum(len(rows) for rows in findings.values()),
            "findings": findings,
            "reportLines": report_lines,
            "reportText": "\n".join(report_lines) if report_lines else "无问题航班",
        }
    )


@app.get("/download/<path:filename>")
def download(filename: str):
    output_path = OUTPUT_DIR / Path(filename).name
    if not output_path.exists():
        return jsonify({"error": "结果文件不存在或已被删除。"}), 404
    return send_file(output_path, as_attachment=True, download_name=output_path.name)


def find_port(preferred: int = 5000) -> int:
    for port in [preferred, 5001, 5002, 5003, 5004, 5005]:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            if sock.connect_ex(("127.0.0.1", port)) != 0:
                return port
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind(("127.0.0.1", 0))
        return int(sock.getsockname()[1])


def main() -> None:
    port = find_port()
    url = f"http://127.0.0.1:{port}/"
    threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    print(f"航班动态维护督查工具已启动：{url}")
    app.run(host="127.0.0.1", port=port, debug=False, use_reloader=False)


if __name__ == "__main__":
    main()
