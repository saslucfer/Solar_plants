import os
import shutil
import signal
import subprocess
import tempfile
from collections import Counter
from datetime import datetime, timedelta, timezone
from pathlib import Path

import jdatetime
from jinja2 import Environment, FileSystemLoader, select_autoescape

from .storage import ApiError, TEHRAN, TO_PERSIAN, normalize_date

ROOT = Path(__file__).resolve().parent.parent
LABELS = {"approved": "تأیید شده", "pending": "در انتظار تأیید", "revision": "در انتظار اصلاح", "not-sent": "ارسال نشده", "unknown": "نامشخص"}
KINDS = {"note": "یادداشت", "comment": "کامنت", "report": "گزارش"}


def gregorian_day(value):
    try:
        normalized = normalize_date(value)
        return jdatetime.date(*map(int, normalized.split("/"))).togregorian() if normalized else None
    except (ApiError, ValueError):
        return None


def timestamp(value):
    try:
        date = datetime.fromisoformat(value.replace("Z", "+00:00")).astimezone(TEHRAN)
        return (jdatetime.date.fromgregorian(date=date.date()).strftime("%Y/%m/%d") + date.strftime(" - %H:%M")).translate(TO_PERSIAN)
    except (ValueError, AttributeError):
        return value


def render_html(data, notes, now=None):
    now = now or datetime.now(timezone.utc)
    cutoff = now.astimezone(TEHRAN).date() - timedelta(days=7)
    overdue = {doc["id"] for doc in data["documents"] if doc["status"] != "approved" and (day := gregorian_day(doc["lastChange"])) is not None and day < cutoff}
    missing = sum(gregorian_day(doc["lastChange"]) is None for doc in data["documents"])
    projects = []
    for plant in data["plants"]:
        documents = sorted((doc for doc in data["documents"] if doc["plantId"] == plant["id"]), key=lambda doc: doc["sourceRow"])
        records = sorted((note for note in notes if note["plantId"] == plant["id"]), key=lambda note: note["createdAt"])
        counts = Counter(doc["status"] for doc in documents)
        groups = []
        for status in ("pending", "revision", "other"):
            items = [doc for doc in documents if doc["id"] in overdue and (doc["status"] == status or (status == "other" and doc["status"] not in {"pending", "revision"}))]
            if items or status != "other":
                groups.append(dict(label=LABELS.get(status, "سایر وضعیت‌های تأییدنشده"), documents=items))
        projects.append(dict(plant=plant, documents=documents, notes=records, counts=counts, groups=groups, overdue=sum(doc["id"] in overdue for doc in documents), rate=round(100 * counts["approved"] / len(documents)) if documents else 0))
    approved = sum(doc["status"] == "approved" for doc in data["documents"])
    rate = round(100 * approved / len(data["documents"])) if data["documents"] else 0
    environment = Environment(loader=FileSystemLoader(Path(__file__).parent / "templates"), autoescape=select_autoescape(["html"]))
    environment.filters["fa"] = lambda value: str(value).translate(TO_PERSIAN)
    environment.filters["stamp"] = timestamp
    return environment.get_template("report.html").render(data=data, notes=notes, projects=projects, now=now.isoformat(), missing=missing, overdue=len(overdue), approved=approved, rate=rate, labels=LABELS, kinds=KINDS)


def make_pdf(data, notes):
    browser = os.environ.get("ATLAS_CHROMIUM") or shutil.which("chromium") or shutil.which("chromium-browser") or shutil.which("google-chrome")
    if not browser:
        raise ApiError("مرورگر ساخت گزارش روی سرور نصب نیست.", 503)
    with tempfile.TemporaryDirectory(prefix="AtlasMdlReport-") as temporary:
        folder = Path(temporary)
        for name in ("b-nazanin.ttf", "b-nazanin-bold.ttf"):
            shutil.copyfile(ROOT / "fonts" / name, folder / name)
        shutil.copyfile(Path(__file__).parent / "templates" / "report.css", folder / "report.css")
        html = folder / "report.html"
        html.write_text(render_html(data, notes), encoding="utf-8")
        output = folder / "report.pdf"
        command = [browser, "--headless=new", "--disable-gpu", "--no-first-run", "--no-default-browser-check", "--disable-extensions", "--disable-background-networking", "--disable-dev-shm-usage", "--no-pdf-header-footer", "--timeout=20000", f"--user-data-dir={folder / 'profile'}", f"--print-to-pdf={output}", html.as_uri()]
        if os.environ.get("ATLAS_CHROMIUM_NO_SANDBOX") == "true":
            command.insert(1, "--no-sandbox")
        environment = os.environ.copy()
        environment.update(HOME=str(folder), XDG_CONFIG_HOME=str(folder / "config"), XDG_CACHE_HOME=str(folder / "cache"))
        with subprocess.Popen(command, stdout=subprocess.DEVNULL, stderr=subprocess.PIPE, env=environment, start_new_session=os.name != "nt") as process:
            try:
                process.communicate(timeout=60)
            except subprocess.TimeoutExpired:
                if os.name == "nt":
                    process.kill()
                else:
                    os.killpg(process.pid, signal.SIGKILL)
                process.communicate()
                raise ApiError("ساخت گزارش بیش از حد طول کشید؛ دوباره تلاش کنید.", 504) from None
        if not output.exists():
            raise ApiError("ساخت گزارش PDF انجام نشد؛ گزارش سرور را بررسی کنید.", 500)
        content = output.read_bytes()
        if not content.startswith(b"%PDF-"):
            raise ApiError("خروجی گزارش معتبر نیست.", 500)
        return content
