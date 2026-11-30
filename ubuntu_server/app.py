from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import re
import secrets
import threading
import time
from datetime import timedelta
from io import BytesIO
from pathlib import Path

from filelock import Timeout
from flask import Flask, jsonify, request, send_file, session
from werkzeug.exceptions import HTTPException
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.security import check_password_hash

from .storage import ApiError, PLANTS, Store, atomic_write, today_jalali

ROOT = Path(__file__).resolve().parent.parent
ASSETS = {"index.html", "app.js", "project-notes.js", "pdf-export.js", "server-access.js", "server-access.css", "style.css", "theme.css", "fonts/b-zar.ttf", "fonts/b-zar-bold.ttf"}


def create_app(config=None):
    app = Flask(__name__, static_folder=None)
    app.json.ensure_ascii = False
    app.config.update(
        DATA_DIR=os.environ.get("ATLAS_DATA_DIR", str(ROOT / "data")),
        PUBLIC_ORIGIN=os.environ.get("ATLAS_PUBLIC_ORIGIN", "").rstrip("/"),
        SESSION_COOKIE_NAME="atlas-session",
        SESSION_COOKIE_HTTPONLY=True,
        SESSION_COOKIE_SAMESITE="Lax",
        SESSION_COOKIE_SECURE=os.environ.get("ATLAS_COOKIE_SECURE", "true").lower() == "true",
        PERMANENT_SESSION_LIFETIME=timedelta(hours=8),
        MAX_CONTENT_LENGTH=100_000,
    )
    if config:
        app.config.update(config)
    store = Store(app.config["DATA_DIR"])
    app.extensions["atlas_store"] = store
    with store.lock:
        secret_file = store.folder / ".session-secret"
        if not secret_file.exists():
            atomic_write(secret_file, secrets.token_hex(32).encode())
        app.secret_key = secret_file.read_text().strip()
    if os.environ.get("ATLAS_BEHIND_PROXY") == "true":
        # This listener is only reachable from Caddy on the private container network.
        app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1)

    attempts = {}
    attempts_lock = threading.Lock()
    pdf_slot = threading.BoundedSemaphore(1)

    def throttle(group, limit, seconds):
        now = time.monotonic()
        key = (group, request.remote_addr)
        with attempts_lock:
            for expired in [item for item, value in attempts.items() if now - value[0] > 900]:
                attempts.pop(expired, None)
            start, count = attempts.get(key, (now, 0))
            if now - start >= seconds:
                start, count = now, 0
            if count >= limit:
                raise ApiError("تعداد درخواست‌ها زیاد است؛ چند دقیقه بعد دوباره تلاش کنید.", 429)
            attempts[key] = (start, count + 1)

    def password_hash():
        path = store.folder / ".admin-password.hash"
        return path.read_text().strip() if path.exists() else ""

    def password_stamp():
        value = password_hash()
        return hashlib.sha256(value.encode()).hexdigest() if value else ""

    def authenticated():
        stamp = password_stamp()
        return bool(stamp and hmac.compare_digest(str(session.get("admin", "")), stamp))

    def require_admin():
        if not authenticated():
            raise ApiError("برای ویرایش اطلاعات، ابتدا به‌عنوان مدیر وارد شوید.", 401)

    def session_payload():
        if "csrf" not in session:
            session["csrf"] = secrets.token_urlsafe(32)
        authorized = authenticated()
        return dict(hosted=True, canEdit=authorized, authenticated=authorized, csrfToken=session["csrf"], passwordConfigured=bool(password_hash()))

    @app.before_request
    def protect_writes():
        if request.method not in {"POST", "PUT", "PATCH", "DELETE"}:
            return
        if request.path == "/api/session" and app.config["SESSION_COOKIE_SECURE"] and not request.is_secure:
            raise ApiError("برای ورود مدیر از نشانی HTTPS داشبورد استفاده کنید.", 426)
        origin = request.headers.get("Origin", "")
        expected = app.config["PUBLIC_ORIGIN"] or request.host_url.rstrip("/")
        if origin != expected:
            raise ApiError("مبدأ درخواست معتبر نیست.", 403)
        token = request.headers.get("X-CSRF-Token", "")
        if not token or not hmac.compare_digest(token, str(session.get("csrf", ""))):
            raise ApiError("نشست مرورگر منقضی شده است؛ صفحه را تازه کنید.", 403)

    @app.after_request
    def headers(response):
        response.headers["Cache-Control"] = "no-store"
        response.headers["X-Content-Type-Options"] = "nosniff"
        response.headers["X-Frame-Options"] = "DENY"
        response.headers["Referrer-Policy"] = "same-origin"
        inline = re.findall(r"<script>(.*?)</script>", (ROOT / "index.html").read_text(encoding="utf-8"), re.S)
        hashes = " ".join("'sha256-" + base64.b64encode(hashlib.sha256(item.encode()).digest()).decode() + "'" for item in inline)
        response.headers["Content-Security-Policy"] = f"default-src 'self'; script-src 'self' {hashes}; style-src 'self' 'unsafe-inline'; font-src 'self'; img-src 'self' data:; connect-src 'self' blob:; frame-ancestors 'none'; base-uri 'self'; form-action 'self'"
        return response

    @app.errorhandler(ApiError)
    def api_error(error):
        return jsonify(error=str(error)), error.status

    @app.errorhandler(Timeout)
    def busy(_error):
        return jsonify(error="فایل‌های پروژه در حال ذخیره هستند؛ دوباره تلاش کنید."), 423

    @app.errorhandler(HTTPException)
    def http_error(error):
        return jsonify(error="درخواست یا نشانی معتبر نیست."), error.code

    @app.errorhandler(Exception)
    def unexpected(error):
        app.logger.exception("Dashboard request failed")
        return jsonify(error="عملیات کامل نشد؛ گزارش سرور را بررسی کنید. اطلاعات قبلی حفظ شده‌اند."), 500

    @app.get("/api/session")
    def get_session():
        return jsonify(session_payload())

    @app.post("/api/session")
    def login():
        throttle("login", 5, 900)
        body = request.get_json()
        if not isinstance(body, dict) or not isinstance(body.get("password"), str) or len(body["password"]) > 1000:
            raise ApiError("رمز ورود معتبر نیست.")
        hashed = password_hash()
        if not hashed:
            raise ApiError("رمز مدیر هنوز روی سرور تنظیم نشده است.", 503)
        if not check_password_hash(hashed, body["password"]):
            raise ApiError("رمز ورود نادرست است.", 401)
        session.clear()
        session["admin"] = password_stamp()
        session.permanent = True
        with attempts_lock:
            attempts.pop(("login", request.remote_addr), None)
        return jsonify(session_payload())

    @app.delete("/api/session")
    def logout():
        session.clear()
        return jsonify(session_payload())

    @app.get("/healthz")
    def health():
        ready = all(store.workbook_path(plant).is_file() for plant in PLANTS)
        return jsonify(ready=ready), 200 if ready else 503

    @app.get("/api/data")
    def data():
        return jsonify(store.snapshot())

    @app.get("/api/version")
    def version():
        return jsonify(version=store.snapshot()["version"])

    @app.post("/api/document")
    def document():
        require_admin()
        return jsonify(store.save_document(request.get_json()))

    @app.get("/api/notes")
    def notes():
        with store.lock:
            return jsonify(notes=store.notes()["notes"])

    @app.post("/api/notes")
    def save_note():
        require_admin()
        return jsonify(store.save_note(request.get_json()))

    @app.get("/api/workbooks/<plant_id>")
    def download_workbook(plant_id):
        require_admin()
        plant = next((item for item in PLANTS if item[0] == plant_id), None)
        if not plant:
            raise ApiError("نیروگاه پیدا نشد.", 404)
        with store.lock:
            content = store.workbook_path(plant).read_bytes()
        return send_file(BytesIO(content), mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", as_attachment=True, download_name=plant[2])

    @app.get("/api/report.pdf")
    def report():
        from .reporting import make_pdf
        throttle("pdf", 3, 60)
        if not pdf_slot.acquire(blocking=False):
            raise ApiError("گزارش دیگری در حال ساخت است؛ کمی بعد دوباره تلاش کنید.", 429)
        try:
            snapshot = store.snapshot()["data"]
            with store.lock:
                saved_notes = store.notes()["notes"]
            content = make_pdf(snapshot, saved_notes)
            return send_file(BytesIO(content), mimetype="application/pdf", as_attachment=True, download_name=f"solar-plants-report-{today_jalali().replace('/', '-')}.pdf")
        finally:
            pdf_slot.release()

    @app.get("/data.js")
    def bootstrap():
        value = store.snapshot()["data"]
        return app.response_class("window.MDL_DATA = " + json.dumps(value, ensure_ascii=False) + ";", mimetype="application/javascript")

    @app.get("/")
    def index():
        return send_file(ROOT / "index.html")

    @app.get("/<path:filename>")
    def asset(filename):
        if filename not in ASSETS:
            raise ApiError("فایل پیدا نشد.", 404)
        return send_file(ROOT / filename)

    return app


if __name__ == "__main__":
    create_app().run(host="127.0.0.1", port=int(os.environ.get("PORT", "18790")), threaded=True)
