"""
Web-based solver interface for the Course Scheduling MIP.

Install:  pip install flask
Run:      python app.py
Open:     http://127.0.0.1:5000
"""
from __future__ import annotations

import json
import queue
import sys
import threading
from pathlib import Path

import werkzeug.utils
from flask import Flask, Response, jsonify, render_template, request, send_file

import course_scheduler as cs

app = Flask(__name__)

_UPLOAD_DIR = Path(__file__).parent / "uploads"
_UPLOAD_DIR.mkdir(exist_ok=True)

_log_q: queue.Queue[str] = queue.Queue()
_result: dict | None = None
_running: bool = False


class _LineWriter:
    """Redirect stdout line-by-line into the SSE log queue."""

    def __init__(self, q: queue.Queue[str]) -> None:
        self._q = q
        self._buf = ""

    def write(self, s: str) -> None:
        self._buf += s
        while "\n" in self._buf:
            line, self._buf = self._buf.split("\n", 1)
            self._q.put(line)

    def flush(self) -> None:
        if self._buf:
            self._q.put(self._buf)
            self._buf = ""


@app.route("/")
def index() -> Response:
    resp = Response(render_template("index.html"), mimetype="text/html")
    resp.headers["Cache-Control"] = "no-store, no-cache, must-revalidate"
    resp.headers["Pragma"] = "no-cache"
    return resp


@app.route("/solve", methods=["POST"])
def solve() -> tuple[Response, int] | Response:
    global _log_q, _result, _running

    if _running:
        return jsonify({"error": "Solver is already running"}), 409

    def _float(key: str, default: float) -> float:
        try:
            return float(request.form.get(key, default))
        except (ValueError, TypeError):
            return default

    weights = {
        "W1": _float("W1", 4),
        "W2": _float("W2", 3),
        "W3": _float("W3", 3),
        "W4": _float("W4", 4),
        "W5": _float("W5", 2),
        "W6": _float("W6", 2),
        "W7": _float("W7", 1),
        "W8": _float("W8", -4),
    }
    time_limit = max(30, min(int(_float("time_limit", 300)), 86400))

    input_path = cs.INPUT_PATH
    f = request.files.get("excel_file")
    if f and f.filename:
        safe = werkzeug.utils.secure_filename(f.filename)
        saved = _UPLOAD_DIR / safe
        f.save(saved)
        input_path = saved

    _log_q = queue.Queue()
    _result = None
    _running = True

    def _run() -> None:
        global _result, _running
        old_out = sys.stdout
        sys.stdout = _LineWriter(_log_q)
        try:
            cs.W1_CONSEC_OVERLAP = weights["W1"]
            cs.W2_MON_LATE       = weights["W2"]
            cs.W3_FRI_LATE       = weights["W3"]
            cs.W4_PRAYER         = weights["W4"]
            cs.W5_BACK2BACK      = weights["W5"]
            cs.W6_SENIOR_DAY     = weights["W6"]
            cs.W7_INSTR_DAY      = weights["W7"]
            cs.W8_PREREQ_OVERLAP = weights["W8"]

            data  = cs.load_data(input_path)
            model = cs.CourseSchedulingMIP(data)
            model.build()
            sol = model.solve(time_limit=time_limit)

            if sol is None or sol["x"] is None:
                _result = {"error": "No feasible solution found."}
                return

            schedule = model.extract_schedule(sol["x"])
            cs.write_excel_output(
                schedule, data["courses"], input_path,
                cs.OUT_EXCEL, data["instructors"],
            )
            try:
                cs.write_pdf_output(
                    schedule, data["courses"], cs.OUT_PDF, data["instructors"]
                )
            except Exception as pdf_err:
                print(f"  PDF skipped: {pdf_err}")

            _result = {
                "schedule": schedule,
                "obj":      float(sol["obj"]),
                "status":   sol["message"],
                "courses":  data["courses"],
            }
        except Exception as exc:
            import traceback
            _result = {"error": f"{exc}\n{traceback.format_exc()}"}
        finally:
            sys.stdout.flush()
            sys.stdout = old_out
            _running = False
            _log_q.put("__DONE__")

    threading.Thread(target=_run, daemon=True).start()
    return jsonify({"status": "started"})


@app.route("/stream")
def stream() -> Response:
    def _gen():
        while True:
            try:
                msg = _log_q.get(timeout=60)
                if msg == "__DONE__":
                    yield "data: __DONE__\n\n"
                    break
                yield f"data: {json.dumps(msg)}\n\n"
            except queue.Empty:
                yield "data: \n\n"  # keepalive

    return Response(
        _gen(),
        mimetype="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
    )


@app.route("/result")
def result() -> Response:
    if _result is None:
        return jsonify({"pending": True})
    return jsonify(_result)


@app.route("/download/<name>")
def download(name: str) -> Response:
    if name == "excel" and cs.OUT_EXCEL.exists():
        return send_file(
            cs.OUT_EXCEL, as_attachment=True,
            download_name="Course_Schedule_Solved.xlsx",
        )
    if name == "pdf" and cs.OUT_PDF.exists():
        return send_file(
            cs.OUT_PDF, as_attachment=True,
            download_name="Schedule_Matrix.pdf",
        )
    return Response("File not found", status=404)


if __name__ == "__main__":
    import logging
    import webbrowser
    logging.getLogger("werkzeug").setLevel(logging.ERROR)
    threading.Timer(1.2, lambda: webbrowser.open("http://127.0.0.1:5000")).start()
    app.run(host="127.0.0.1", port=5000, debug=False, threaded=True)
