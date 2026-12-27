import os
import io
import re
import csv
import time
import uuid
import json
import hmac
import logging
import threading
import traceback
from datetime import datetime, timedelta
from collections import defaultdict
from functools import wraps

from dotenv import load_dotenv

# Load env before anything else
load_dotenv()

try:
    from openpyxl import Workbook
except ImportError:
    raise SystemExit(
        "openpyxl is required. Install with: pip install openpyxl==3.1.2"
    )

import pandas as pd
import requests
from flask import (
    Flask, request, session, redirect, url_for, render_template,
    jsonify, send_file, abort, make_response
)
from werkzeug.utils import secure_filename
from werkzeug.exceptions import HTTPException

# ---------------------------------------------------------------------------
# Paths & folders
# ---------------------------------------------------------------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATES_DIR = os.path.join(BASE_DIR, "templates")
UPLOADS_DIR = os.path.join(BASE_DIR, "uploads")
LOGS_DIR = os.path.join(BASE_DIR, "logs")
os.makedirs(UPLOADS_DIR, exist_ok=True)
os.makedirs(LOGS_DIR, exist_ok=True)

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------
from logging.handlers import RotatingFileHandler

LOG_FORMAT = "%(asctime)s [%(levelname)s] %(name)s: %(message)s"

def _configure_logging():
    root = logging.getLogger()
    root.setLevel(logging.INFO)
    # avoid duplicates on reload
    for h in list(root.handlers):
        root.removeHandler(h)

    fmt = logging.Formatter(LOG_FORMAT)
    fh = RotatingFileHandler(
        os.path.join(LOGS_DIR, "app.log"),
        maxBytes=10 * 1024 * 1024,
        backupCount=5,
        encoding="utf-8",
    )
    fh.setFormatter(fmt)
    root.addHandler(fh)

    sh = logging.StreamHandler()
    sh.setFormatter(fmt)
    root.addHandler(sh)

_configure_logging()
log = logging.getLogger("ots")

# ---------------------------------------------------------------------------
# Env config
# ---------------------------------------------------------------------------
APP_USERNAME = os.getenv("APP_USERNAME", "admin")
APP_PASSWORD = os.getenv("APP_PASSWORD", "")
WHATSAPP_TOKEN = os.getenv("WHATSAPP_TOKEN", "")
WHATSAPP_PHONE_NUMBER_ID = os.getenv("WHATSAPP_PHONE_NUMBER_ID", "")
WHATSAPP_API_VERSION = os.getenv("WHATSAPP_API_VERSION", "v20.0") or "v20.0"
SEND_DELAY_SECONDS = float(os.getenv("SEND_DELAY_SECONDS", "1") or "1")
FORCE_HTTPS = os.getenv("FORCE_HTTPS", "0") == "1"
FLASK_ENV = os.getenv("FLASK_ENV", "development") or "development"

SECRET_KEY = os.getenv("SECRET_KEY", "")
_PLACEHOLDER_KEYS = {"", "replace-with-random-hex-32", "changeme", "secret"}
if not SECRET_KEY or SECRET_KEY in _PLACEHOLDER_KEYS:
    SECRET_KEY = os.urandom(32).hex()
    log.warning(
        "SECRET_KEY missing or placeholder — generated a random one. "
        "Sessions will break on restart. Set SECRET_KEY in .env!"
    )

# ---------------------------------------------------------------------------
# Flask app
# ---------------------------------------------------------------------------
app = Flask(
    __name__,
    template_folder=TEMPLATES_DIR,
)
app.secret_key = SECRET_KEY

app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=FORCE_HTTPS,
    PERMANENT_SESSION_LIFETIME=timedelta(hours=8),
    MAX_CONTENT_LENGTH=16 * 1024 * 1024,
)

# ---------------------------------------------------------------------------
# Startup validation
# ---------------------------------------------------------------------------
def _validate_setup():
    ok = True
    if not os.path.isfile(os.path.join(TEMPLATES_DIR, "login.html")):
        log.warning("Template missing: templates/login.html")
        ok = False
    if not os.path.isfile(os.path.join(TEMPLATES_DIR, "index.html")):
        log.warning("Template missing: templates/index.html")
        ok = False
    if not APP_PASSWORD:
        log.warning("APP_PASSWORD not set in env — login will be impossible")
        ok = False
    if not WHATSAPP_TOKEN or not WHATSAPP_PHONE_NUMBER_ID:
        log.warning(
            "WHATSAPP_TOKEN / WHATSAPP_PHONE_NUMBER_ID not set — "
            "/send will fail until configured"
        )
    if ok:
        log.info("✓ Setup validated")
    return ok

_validate_setup()

# ---------------------------------------------------------------------------
# Global state
# ---------------------------------------------------------------------------
ROWS = []          # list of dict rows from uploaded Excel
COLUMNS = []       # list of column names
JOBS = {}          # job_id -> dict
JOB_LOCK = threading.Lock()
_RATE_LOCK = threading.Lock()
_RATE_BUCKETS = defaultdict(list)  # key -> [timestamps]

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def _is_api_request() -> bool:
    if request.path.startswith("/api/"):
        return True
    accept = request.headers.get("Accept", "")
    if "application/json" in accept:
        return True
    if request.is_json:
        return True
    # our own XHR endpoints
    api_paths = ("/upload", "/send", "/progress/", "/cancel/")
    return any(request.path.startswith(p) for p in api_paths)

def login_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not session.get("logged_in"):
            if _is_api_request():
                return jsonify({"error": "authentication required"}), 401
            return redirect(url_for("login"))
        return fn(*args, **kwargs)
    return wrapper

def _csrf_token() -> str:
    token = session.get("csrf_token")
    if not token:
        token = uuid.uuid4().hex
        session["csrf_token"] = token
    return token

def _verify_csrf() -> bool:
    expected = session.get("csrf_token")
    if not expected:
        return False
    provided = request.headers.get("X-CSRF-Token")
    if not provided:
        if request.is_json:
            data = request.get_json(silent=True) or {}
            provided = data.get("csrf_token")
        else:
            provided = request.form.get("csrf_token")
    if not provided:
        return False
    return hmac.compare_digest(str(expected), str(provided))

def _rate_limit_check(key: str, max_attempts: int, window_seconds: int) -> bool:
    """Return True if within limit (allowed), False if exceeded."""
    now = time.time()
    cutoff = now - window_seconds
    with _RATE_LOCK:
        bucket = _RATE_BUCKETS[key]
        # prune
        bucket[:] = [t for t in bucket if t > cutoff]
        if len(bucket) >= max_attempts:
            return False
        bucket.append(now)
        return True

# ---------------------------------------------------------------------------
# Placeholders
# ---------------------------------------------------------------------------
PLACEHOLDER_RE = re.compile(r"\{([a-zA-Z0-9_]+)\}")

def get_placeholders(template: str):
    seen = []
    for m in PLACEHOLDER_RE.finditer(template or ""):
        name = m.group(1)
        if name not in seen:
            seen.append(name)
    return seen

def render_message(template: str, row: dict) -> str:
    def repl(m):
        key = m.group(1)
        val = row.get(key, "")
        return "" if val is None else str(val)
    return PLACEHOLDER_RE.sub(repl, template or "")

# ---------------------------------------------------------------------------
# Phone normalization
# ---------------------------------------------------------------------------
PHONE_COLUMNS = ["phone", "number", "mobile", "whatsapp", "phone_number"]

def _detect_phone_column(columns):
    lower = {c.lower().strip(): c for c in columns}
    for cand in PHONE_COLUMNS:
        if cand in lower:
            return lower[cand]
    return None

def _normalize_phone(raw: str) -> str:
    digits = re.sub(r"\D", "", str(raw or ""))
    if len(digits) == 10:
        digits = "91" + digits
    elif len(digits) == 11 and digits.startswith("0"):
        digits = "91" + digits[1:]
    if len(digits) < 10:
        return ""
    return digits

# ---------------------------------------------------------------------------
# Meta Cloud API
# ---------------------------------------------------------------------------
def send_template_message(phone: str, template_name: str, language_code: str, params: list):
    if not WHATSAPP_TOKEN or not WHATSAPP_PHONE_NUMBER_ID:
        return False, "API credentials missing"
    url = (
        f"https://graph.facebook.com/{WHATSAPP_API_VERSION}/"
        f"{WHATSAPP_PHONE_NUMBER_ID}/messages"
    )
    headers = {
        "Authorization": f"Bearer {WHATSAPP_TOKEN}",
        "Content-Type": "application/json",
    }
    payload = {
        "messaging_product": "whatsapp",
        "to": phone,
        "type": "template",
        "template": {
            "name": template_name,
            "language": {"code": language_code},
            "components": [{
                "type": "body",
                "parameters": [
                    {"type": "text", "text": str(v)} for v in params
                ],
            }],
        },
    }
    try:
        resp = requests.post(url, headers=headers, json=payload, timeout=30)
    except requests.exceptions.Timeout:
        return False, "Request timeout"
    except requests.exceptions.RequestException as e:
        return False, f"Request error: {e}"
    if resp.status_code >= 400:
        body = resp.text[:500]
        return False, f"HTTP {resp.status_code}: {body}"
    return True, resp.text[:500]

# ---------------------------------------------------------------------------
# Background job
# ---------------------------------------------------------------------------
def _write_log_csv(job_id: str, logs: list):
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    fname = f"send_logs_{ts}_{job_id}.csv"
    path = os.path.join(LOGS_DIR, fname)
    try:
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(["row", "phone", "name", "ok", "message", "preview", "ts"])
            for item in logs:
                writer.writerow([
                    item.get("row", ""),
                    item.get("phone", ""),
                    item.get("name", ""),
                    item.get("ok", ""),
                    item.get("message", ""),
                    item.get("preview", ""),
                    item.get("ts", ""),
                ])
    except Exception as e:
        log.error("Failed writing log CSV: %s", e)
        return None
    return fname

def _run_job(job_id: str, rows: list, template_name: str,
             language_code: str, message_template: str, placeholders: list):
    job = JOBS[job_id]
    try:
        total = len(rows)
        delay = SEND_DELAY_SECONDS
        for idx, row in enumerate(rows, start=1):
            if job.get("cancel"):
                job["status"] = "cancelled"
                break

            phone = _normalize_phone(row.get("phone") or row.get("_phone") or "")
            # the phone value might be in a differently-named column; we
            # store normalized phone in row["_phone"] during upload
            if not phone:
                phone = _normalize_phone(row.get("_phone", ""))
            name = str(row.get("name", "") or "")

            job["current"] = idx
            job["current_name"] = name

            if not phone:
                entry = {
                    "row": idx,
                    "phone": "",
                    "name": name,
                    "preview": "",
                    "ok": False,
                    "message": "Missing/Invalid phone",
                    "ts": datetime.now().isoformat(timespec="seconds"),
                }
                job["logs"].append(entry)
                job["failed"] += 1
                continue

            params = [str(row.get(p, "") or "") for p in placeholders]
            preview = render_message(message_template, row)
            ok, message = send_template_message(
                phone, template_name, language_code, params
            )
            entry = {
                "row": idx,
                "phone": phone,
                "name": name,
                "preview": preview,
                "ok": bool(ok),
                "message": message,
                "ts": datetime.now().isoformat(timespec="seconds"),
            }
            job["logs"].append(entry)
            if ok:
                job["sent"] += 1
            else:
                job["failed"] += 1

            if delay > 0:
                time.sleep(delay)

        if job["status"] != "cancelled":
            job["status"] = "completed"
    except Exception as e:
        job["status"] = "failed"
        job["error"] = str(e)
        log.error("Job %s crashed: %s\n%s", job_id, e, traceback.format_exc())
    finally:
        job["finished_at"] = datetime.now().isoformat(timespec="seconds")
        job["log_file"] = _write_log_csv(job_id, job["logs"])

# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------
@app.route("/healthz")
def healthz():
    templates_ok = (
        os.path.isfile(os.path.join(TEMPLATES_DIR, "login.html"))
        and os.path.isfile(os.path.join(TEMPLATES_DIR, "index.html"))
    )
    return jsonify({
        "status": "ok",
        "env": FLASK_ENV,
        "templates_ok": templates_ok,
        "api_configured": bool(WHATSAPP_TOKEN and WHATSAPP_PHONE_NUMBER_ID),
        "auth_configured": bool(APP_PASSWORD),
    })

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "GET":
        if session.get("logged_in"):
            return redirect(url_for("index"))
        return render_template("login.html", csrf_token=_csrf_token())

    # POST
    ip = request.headers.get("X-Forwarded-For", request.remote_addr or "unknown").split(",")[0].strip()
    if not _rate_limit_check(f"login:{ip}", 5, 300):
        return render_template(
            "login.html",
            error="बहुत ज़्यादा प्रयास। 5 मिनट बाद कोशिश करें।",
            csrf_token=_csrf_token(),
        ), 429

    # CSRF
    form_token = request.form.get("csrf_token", "")
    expected = session.get("csrf_token", "")
    if not expected or not form_token or not hmac.compare_digest(str(expected), str(form_token)):
        return render_template(
            "login.html",
            error="Invalid CSRF token. Please reload the page.",
            csrf_token=_csrf_token(),
        ), 400

    username = request.form.get("username", "")
    password = request.form.get("password", "")

    user_ok = hmac.compare_digest(username, APP_USERNAME)
    pass_ok = bool(APP_PASSWORD) and hmac.compare_digest(password, APP_PASSWORD)

    if user_ok and pass_ok:
        session.clear()
        session["logged_in"] = True
        session["username"] = username
        session["csrf_token"] = uuid.uuid4().hex
        session.permanent = True
        return redirect(url_for("index"))

    return render_template(
        "login.html",
        error="गलत username या password",
        csrf_token=_csrf_token(),
    ), 401

@app.route("/logout", methods=["POST"])
@login_required
def logout():
    if not _verify_csrf():
        return jsonify({"error": "CSRF failed"}), 400
    session.clear()
    return redirect(url_for("login"))

@app.route("/")
@login_required
def index():
    return render_template(
        "index.html",
        username=session.get("username", "admin"),
        csrf_token=_csrf_token(),
    )

@app.route("/sample")
@login_required
def sample():
    wb = Workbook()
    ws = wb.active
    ws.title = "consumers"
    headers = ["phone", "name", "account_id", "outstanding", "interest", "total_payable"]
    ws.append(headers)
    rows = [
        ["9876543210", "राहुल शर्मा", "ACC001", "45000", "4500", "49500"],
        ["9876543211", "प्रिया वर्मा", "ACC002", "30000", "3000", "33000"],
        ["9876543212", "अमित कुमार", "ACC003", "60000", "6000", "66000"],
        ["9876543213", "सुनीता देवी", "ACC004", "25000", "2500", "27500"],
    ]
    for r in rows:
        ws.append(r)
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return send_file(
        bio,
        as_attachment=True,
        download_name="sample_consumers.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

@app.route("/upload", methods=["POST"])
@login_required
def upload():
    global ROWS, COLUMNS
    if not _verify_csrf():
        return jsonify({"error": "CSRF failed"}), 400

    if "file" not in request.files:
        return jsonify({"error": "No file provided"}), 400
    f = request.files["file"]
    if not f or not f.filename:
        return jsonify({"error": "Empty filename"}), 400

    ext = os.path.splitext(f.filename)[1].lower()
    if ext not in (".xlsx", ".xls", ".csv"):
        return jsonify({"error": "Only .xlsx, .xls, .csv allowed"}), 400

    safe = secure_filename(f.filename) or f"upload{ext}"
    dest = os.path.join(UPLOADS_DIR, f"{uuid.uuid4().hex[:8]}_{safe}")
    f.save(dest)

    try:
        if ext == ".csv":
            df = pd.read_csv(dest, dtype=str)
        else:
            df = pd.read_excel(dest, dtype=str)
    except Exception as e:
        log.error("Excel parse error: %s", e)
        return jsonify({"error": f"Could not parse file: {e}"}), 400

    df = df.fillna("")
    columns = list(df.columns)
    phone_col = _detect_phone_column(columns)
    if not phone_col:
        return jsonify({"error": "Excel में 'phone' कॉलम आवश्यक है"}), 400

    records = []
    for _, row in df.iterrows():
        d = {c: ("" if row[c] is None else str(row[c])) for c in columns}
        phone_norm = _normalize_phone(d.get(phone_col, ""))
        if not phone_norm:
            continue
        d["_phone"] = phone_norm
        records.append(d)

    if not records:
        return jsonify({
            "error": "कोई valid phone number नहीं मिला (कम से कम 10 digit चाहिए)"
        }), 400

    ROWS = records
    COLUMNS = columns
    log.info("Uploaded %s: %d rows, phone column=%s", safe, len(ROWS), phone_col)
    return jsonify({
        "filename": safe,
        "columns": columns,
        "rows": records[:50],
        "count": len(records),
    })

@app.route("/send", methods=["POST"])
@login_required
def send():
    if not _verify_csrf():
        return jsonify({"error": "CSRF failed"}), 400

    username = session.get("username", "admin")
    if not _rate_limit_check(f"send:{username}", 10, 3600):
        return jsonify({"error": "Rate limit: 10 broadcasts / hour"}), 429

    if not ROWS:
        return jsonify({"error": "पहले Excel अपलोड करें"}), 400

    data = request.get_json(silent=True) or {}
    template_name = (data.get("template_name") or "").strip()
    language_code = (data.get("language") or "hi").strip()
    message_template = (data.get("message_template") or "").strip()

    if not template_name:
        return jsonify({"error": "template_name required"}), 400
    if not message_template:
        return jsonify({"error": "message_template required"}), 400
    if len(template_name) > 512:
        return jsonify({"error": "template_name too long (max 512)"}), 400
    if len(message_template) > 4000:
        return jsonify({"error": "message_template too long (max 4000)"}), 400

    if not WHATSAPP_TOKEN or not WHATSAPP_PHONE_NUMBER_ID:
        return jsonify({"error": "WhatsApp API credentials missing in .env"}), 400

    with JOB_LOCK:
        for j in JOBS.values():
            if j.get("status") == "running":
                return jsonify({"error": "Another broadcast is running"}), 409
        job_id = uuid.uuid4().hex[:12]
        placeholders = get_placeholders(message_template)
        JOBS[job_id] = {
            "status": "running",
            "total": len(ROWS),
            "sent": 0,
            "failed": 0,
            "current": 0,
            "current_name": "",
            "logs": [],
            "cancel": False,
            "started_at": datetime.now().isoformat(timespec="seconds"),
            "finished_at": None,
            "log_file": None,
            "error": None,
            "placeholders": placeholders,
            "template_name": template_name,
            "language": language_code,
        }
        rows_snapshot = list(ROWS)

    t = threading.Thread(
        target=_run_job,
        args=(job_id, rows_snapshot, template_name, language_code,
              message_template, placeholders),
        daemon=True,
    )
    t.start()
    return jsonify({"job_id": job_id, "total": len(rows_snapshot)})

@app.route("/progress/<job_id>")
@login_required
def progress(job_id):
    job = JOBS.get(job_id)
    if not job:
        return jsonify({"error": "job not found"}), 404
    return jsonify({
        "status": job["status"],
        "total": job["total"],
        "sent": job["sent"],
        "failed": job["failed"],
        "current": job["current"],
        "current_name": job["current_name"],
        "finished_at": job["finished_at"],
        "log_file": job["log_file"],
        "error": job["error"],
        "logs": job["logs"][-200:],
    })

@app.route("/cancel/<job_id>", methods=["POST"])
@login_required
def cancel(job_id):
    if not _verify_csrf():
        return jsonify({"error": "CSRF failed"}), 400
    job = JOBS.get(job_id)
    if not job:
        return jsonify({"error": "job not found"}), 404
    job["cancel"] = True
    return jsonify({"ok": True})

@app.route("/download/<path:filename>")
@login_required
def download(filename):
    safe = secure_filename(filename)
    if not safe:
        abort(404)
    target = os.path.abspath(os.path.join(LOGS_DIR, safe))
    if not target.startswith(os.path.abspath(LOGS_DIR) + os.sep):
        abort(404)
    if not os.path.isfile(target):
        abort(404)
    return send_file(target, as_attachment=True, download_name=safe)

# ---------------------------------------------------------------------------
# Error handling + headers
# ---------------------------------------------------------------------------
@app.errorhandler(Exception)
def handle_exception(e):
    if isinstance(e, HTTPException):
        if _is_api_request():
            return jsonify({"error": e.description, "code": e.code}), e.code
        return e
    log.error("Unhandled exception: %s\n%s", e, traceback.format_exc())
    payload = {"error": "Internal server error"}
    if FLASK_ENV != "production":
        tb = traceback.format_exc().splitlines()[-20:]
        payload.update({
            "details": str(e),
            "type": type(e).__name__,
            "traceback": "\n".join(tb),
        })
    return jsonify(payload), 500

@app.after_request
def set_headers(resp):
    resp.headers["X-Content-Type-Options"] = "nosniff"
    resp.headers["X-Frame-Options"] = "DENY"
    resp.headers["Referrer-Policy"] = "strict-origin-when-cross-origin"
    resp.headers["Permissions-Policy"] = "geolocation=(), microphone=(), camera=()"
    return resp

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=(FLASK_ENV == "development"))