"""Read Excel packages and replace only the XML cells that actually change."""
from __future__ import annotations

import hashlib
import io
import json
import os
import posixpath
import re
import shutil
import tempfile
import uuid
import zipfile
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path
from zoneinfo import ZoneInfo

import jdatetime
from filelock import FileLock
from lxml import etree

TEHRAN = ZoneInfo("Asia/Tehran")
STATUSES = ("approved", "pending", "not-sent", "revision")
PLANTS = (
    ("ali-abad", "علی‌آباد", "Ali Abad MDL.xlsx", 0),
    ("damghan", "دامغان", "Damghan MDL.xlsx", 0),
    ("evaz", "اوز", "Evaz MDL.xlsx", 0),
    ("hosnije", "حسنیجه", "Hosnije MDL.xlsx", 0),
    ("lar", "لار", "Lar MDL.xlsx", 0),
    ("marave-tape", "مراوه‌تپه", "Marave Tape MDL.xlsx", 0),
    ("natanz", "نطنز", "Natanz MDL.xlsx", 1),
    ("safi-abad", "صفی‌آباد", "Safi Abad MDL.xlsx", 0),
    ("shahreza", "شهرضا", "Shahreza MDL.xlsx", 0),
)
PLANT_IDS = {plant[0] for plant in PLANTS}
SS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
TO_LATIN = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")
TO_PERSIAN = str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹")


class ApiError(Exception):
    def __init__(self, message, status=400):
        super().__init__(message)
        self.status = status


def utc_now():
    return datetime.now(timezone.utc).isoformat()


def today_jalali():
    return jdatetime.date.fromgregorian(date=datetime.now(TEHRAN).date()).strftime("%Y/%m/%d")


def normalize_date(value):
    if not isinstance(value, str):
        raise ApiError("تاریخ باید به صورت متن شمسی باشد.")
    value = value.strip().translate(TO_LATIN).replace("-", "/").replace(".", "/")
    if not value:
        return ""
    match = re.fullmatch(r"([0-9]{4})/([0-9]{1,2})/([0-9]{1,2})", value)
    if not match:
        raise ApiError("تاریخ شمسی معتبر نیست؛ قالب نمونه: ۱۴۰۵/۰۸/۱۰")
    year, month, day = map(int, match.groups())
    try:
        if not 1200 <= year <= 1600:
            raise ValueError()
        jdatetime.date(year, month, day)
    except ValueError:
        raise ApiError("تاریخ شمسی معتبر نیست.") from None
    return f"{year:04}/{month:02}/{day:02}"


def atomic_write(path: Path, content: bytes, backup=False):
    """The rename is atomic; readers see either the old file or the complete new file."""
    handle, temporary = tempfile.mkstemp(prefix=f".{path.name}.", dir=path.parent)
    try:
        with os.fdopen(handle, "wb") as stream:
            stream.write(content)
            stream.flush()
            os.fsync(stream.fileno())
        if backup and path.exists():
            shutil.copy2(path, path.with_name(path.name + ".bak"))
        os.replace(temporary, path)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)


def col_number(reference):
    value = 0
    for letter in re.match(r"[A-Z]+", reference).group():
        value = value * 26 + ord(letter) - 64
    return value


def col_name(value):
    letters = ""
    while value:
        value, remainder = divmod(value - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


class Workbook:
    def __init__(self, path: Path):
        self.path = path
        self.original = path.read_bytes()
        parser = etree.XMLParser(resolve_entities=False, no_network=True)
        with zipfile.ZipFile(io.BytesIO(self.original)) as archive:
            if sum(info.file_size for info in archive.infolist()) > 200_000_000:
                raise ApiError("حجم بازشدهٔ فایل اکسل بیش از حد مجاز است.")
            self.entries = [(info, archive.read(info.filename)) for info in archive.infolist()]
            self.archive_comment = archive.comment
        self.parts = {info.filename: content for info, content in self.entries}
        self.modified = {}
        self.shared = []
        if "xl/sharedStrings.xml" in self.parts:
            root = etree.fromstring(self.parts["xl/sharedStrings.xml"], parser)
            self.shared = ["".join(si.xpath("./s:t/text() | ./s:r/s:t/text()", namespaces={"s": SS})) for si in root]
        workbook = etree.fromstring(self.parts["xl/workbook.xml"], parser)
        relationships = etree.fromstring(self.parts["xl/_rels/workbook.xml.rels"], parser)
        targets = {item.get("Id"): item.get("Target") for item in relationships if item.get("TargetMode") != "External"}
        self.sheets = []
        for sheet in workbook.findall(f"{{{SS}}}sheets/{{{SS}}}sheet"):
            target = targets[sheet.get(f"{{{REL}}}id")]
            filename = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))
            root = etree.fromstring(self.parts[filename], parser)
            rows = {int(row.get("r")): row for row in root.findall(f"{{{SS}}}sheetData/{{{SS}}}row")}
            cells = {cell.get("r"): cell for row in rows.values() for cell in row if cell.tag == f"{{{SS}}}c"}
            self.sheets.append({"name": sheet.get("name"), "file": filename, "root": root, "rows": rows, "cells": cells})

    def text(self, sheet, row, column):
        cell = sheet["cells"].get(f"{col_name(column)}{row}")
        if cell is None:
            return ""
        kind = cell.get("t")
        if kind == "inlineStr":
            return "".join(cell.xpath("./s:is/s:t/text() | ./s:is/s:r/s:t/text()", namespaces={"s": SS})).strip()
        value = cell.findtext(f"{{{SS}}}v", "")
        if kind == "s":
            return self.shared[int(value)].strip() if value else ""
        return value.strip()

    def write(self, sheet, row, column, text):
        reference = f"{col_name(column)}{row}"
        cell = sheet["cells"].get(reference)
        if cell is None:
            target_row = sheet["rows"].get(row)
            if target_row is None:
                sheet_data = sheet["root"].find(f"{{{SS}}}sheetData")
                target_row = etree.Element(f"{{{SS}}}row", r=str(row))
                following = next((item for number, item in sorted(sheet["rows"].items()) if number > row), None)
                if following is None:
                    sheet_data.append(target_row)
                else:
                    sheet_data.insert(sheet_data.index(following), target_row)
                sheet["rows"][row] = target_row
            cell = etree.Element(f"{{{SS}}}c", r=reference)
            following = next((item for item in target_row if item.tag == f"{{{SS}}}c" and col_number(item.get("r")) > column), None)
            if following is None:
                target_row.append(cell)
            else:
                target_row.insert(target_row.index(following), cell)
            sheet["cells"][reference] = cell
        for child in list(cell):
            if child.tag in {f"{{{SS}}}v", f"{{{SS}}}f", f"{{{SS}}}is"}:
                cell.remove(child)
        cell.set("t", "inlineStr")
        string = etree.SubElement(cell, f"{{{SS}}}is")
        node = etree.SubElement(string, f"{{{SS}}}t")
        node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        node.text = text
        dimension = sheet["root"].find(f"{{{SS}}}dimension")
        if dimension is not None:
            max_col = max(map(col_number, sheet["cells"]))
            dimension.set("ref", f"A1:{col_name(max_col)}{max(sheet['rows'])}")
        self.modified[sheet["file"]] = sheet["root"]

    def save(self, backup_root):
        if not self.modified:
            return
        if self.path.read_bytes() != self.original:
            raise ApiError("فایل اکسل هم‌زمان تغییر کرده است؛ صفحه را تازه کنید.", 409)
        output = io.BytesIO()
        with zipfile.ZipFile(output, "w") as archive:
            archive.comment = self.archive_comment
            for info, content in self.entries:
                if info.filename in self.modified:
                    content = etree.tostring(self.modified[info.filename], encoding="UTF-8", xml_declaration=True, standalone=True)
                archive.writestr(info, content)
        folder = backup_root / datetime.now(timezone.utc).strftime("%Y%m%d-%H%M%S-%f")
        folder.mkdir(parents=True)
        shutil.copy2(self.path, folder / self.path.name)
        atomic_write(self.path, output.getvalue())


class Store:
    def __init__(self, folder):
        self.folder = Path(folder).resolve()
        self.folder.mkdir(parents=True, exist_ok=True)
        self.lock = FileLock(self.folder / ".atlas.lock", timeout=15)
        self.cached = None
        self.cached_version = ""
        self.header_day = ""

    def workbook_path(self, plant):
        return self.folder / plant[2]

    def version(self):
        digest = hashlib.sha256()
        for plant in PLANTS:
            path = self.workbook_path(plant)
            if not path.is_file():
                raise ApiError(f"فایل اکسل روی سرور موجود نیست: {plant[2]}", 503)
            digest.update(plant[2].encode())
            digest.update(path.read_bytes())
        return digest.hexdigest()

    def sync_headers(self):
        today = today_jalali()
        if self.header_day == today:
            return
        for plant in PLANTS:
            book = Workbook(self.workbook_path(plant))
            for sheet in book.sheets:
                column = 8 if book.text(sheet, 1, 3).casefold() == "document number" else 7
                if not book.text(sheet, 1, column):
                    book.write(sheet, 1, column, "آخرین تغییر وضعیت")
                label = "تاریخ امروز: " + today.translate(TO_PERSIAN)
                if book.text(sheet, 2, column) != label:
                    book.write(sheet, 2, column, label)
            book.save(self.folder / "workbook-backups")
        self.header_day = today

    def snapshot(self):
        with self.lock:
            current = self.version()  # validate every expected workbook before touching any header
            if current != self.cached_version:
                self.header_day = ""
            self.sync_headers()
            version = self.version()
            if self.cached is None or version != self.cached_version:
                documents, plants, seen = [], [], Counter()
                for plant_id, name, filename, sheet_index in PLANTS:
                    book = Workbook(self.folder / filename)
                    sheet = book.sheets[sheet_index]
                    start = 4 if book.text(sheet, 1, 3).casefold() == "document number" else 3
                    category, count, unmarked = "سایر مدارک", 0, 0
                    for row in sorted(sheet["rows"]):
                        index, title = book.text(sheet, row, 1), book.text(sheet, row, 2)
                        code = book.text(sheet, row, 3) if start == 4 else ""
                        marks = [offset for offset in range(4) if book.text(sheet, row, start + offset) == "*"]
                        if index and not title and not re.fullmatch(r"Row|\d+", index, re.I) and row > 2:
                            category = index
                            continue
                        if not title:
                            continue
                        if title.lower() in {"civil", "electrical", "general", "structure"} and not code and not marks:
                            category = title
                            continue
                        if (row <= 3 and title.lower().startswith("master document registration") and not marks) or (row <= 2 and not marks):
                            continue
                        status = STATUSES[marks[0]] if len(marks) == 1 else "unknown"
                        unmarked += status == "unknown"
                        key = f"{plant_id}|{code.lower()}|{title.lower()}"
                        seen[key] += 1
                        documents.append(dict(id=f"{key}|{seen[key]}", plantId=plant_id, category=category, title=title, code=code, status=status, lastChange=book.text(sheet, row, start + 4), sourceRow=row))
                        count += 1
                    plants.append(dict(id=plant_id, name=name, file=filename, sheet=sheet["name"], count=count, unmarked=unmarked))
                self.cached = dict(generatedAt=utc_now(), plants=plants, documents=documents)
                self.cached_version = version
            return dict(version=self.cached_version, data=self.cached)

    def save_document(self, request):
        if not isinstance(request, dict) or request.get("status") not in (*STATUSES, "unknown"):
            raise ApiError("شناسه یا وضعیت مدرک معتبر نیست.")
        if not {"id", "lastChange", "expectedStatus", "expectedLastChange"} <= request.keys():
            raise ApiError("داده‌های تغییر ناقص است.")
        new_date = normalize_date(request["lastChange"])
        with self.lock:
            data = self.snapshot()["data"]
            doc = next((record for record in data["documents"] if record["id"] == request["id"]), None)
            if doc is None:
                raise ApiError("مدرک پیدا نشد؛ صفحه را تازه کنید.", 404)
            plant = next(item for item in PLANTS if item[0] == doc["plantId"])
            book = Workbook(self.workbook_path(plant))
            sheet = book.sheets[plant[3]]
            row = doc["sourceRow"]
            start = 4 if book.text(sheet, 1, 3).casefold() == "document number" else 3
            if book.text(sheet, row, 2) != doc["title"] or (start == 4 and book.text(sheet, row, 3) != doc["code"]):
                raise ApiError("ردیف مدرک در اکسل جابه‌جا شده است؛ صفحه را تازه کنید.", 409)
            marks = [i for i in range(4) if book.text(sheet, row, start + i) == "*"]
            actual_status = STATUSES[marks[0]] if len(marks) == 1 else "unknown"
            actual_date = book.text(sheet, row, start + 4)
            if actual_status != request["expectedStatus"] or actual_date != request["expectedLastChange"]:
                raise ApiError("این مدرک در اکسل تغییر کرده است؛ صفحه را تازه کنید.", 409)
            if actual_status != request["status"]:
                new_date = today_jalali()
            for i, status in enumerate(STATUSES):
                book.write(sheet, row, start + i, "*" if status == request["status"] else "")
            book.write(sheet, row, start + 4, new_date.translate(TO_PERSIAN))
            book.save(self.folder / "workbook-backups")
            self.cached = None
            result = self.snapshot()
            updated = next(item for item in result["data"]["documents"] if item["id"] == doc["id"])
            return dict(document=updated, version=result["version"])

    def notes(self):
        path = self.folder / "project-notes.json"
        if not path.exists():
            return {"schemaVersion": 1, "notes": []}
        try:
            value = json.loads(path.read_text(encoding="utf-8-sig"))
            records = value["notes"]
            if value["schemaVersion"] != 1 or not isinstance(records, list):
                raise ValueError()
            ids = set()
            for record in records:
                if not isinstance(record, dict) or not isinstance(record.get("body"), str) or record.get("revision", 0) < 1 or record.get("id") in ids:
                    raise ValueError()
                ids.add(record["id"])
            return value
        except (ValueError, KeyError, TypeError):
            raise ApiError("فایل یادداشت‌ها قابل خواندن نیست؛ نسخه پشتیبان را بررسی کنید.", 500) from None

    def save_note(self, request):
        if not isinstance(request, dict) or request.get("plantId") not in PLANT_IDS or request.get("kind") not in {"note", "comment", "report"}:
            raise ApiError("نیروگاه یا نوع یادداشت معتبر نیست.")
        body, title = request.get("body"), request.get("title", "")
        if not isinstance(body, str) or not body.strip() or len(body) > 6000 or not isinstance(title, str) or len(title) > 140:
            raise ApiError("متن باید بین ۱ تا ۶۰۰۰ نویسه و عنوان حداکثر ۱۴۰ نویسه باشد.")
        with self.lock:
            store = self.notes()
            existing = next((note for note in store["notes"] if note["id"] == request.get("id")), None)
            if request.get("id"):
                if existing is None:
                    raise ApiError("یادداشت پیدا نشد؛ فهرست را تازه کنید.", 404)
                if existing["plantId"] != request["plantId"]:
                    raise ApiError("نیروگاه یادداشت قابل تغییر نیست.")
                if type(request.get("expectedRevision")) is not int or request["expectedRevision"] != existing["revision"]:
                    raise ApiError("این یادداشت در صفحه دیگری ویرایش شده است؛ متن شما حفظ شد. فهرست را تازه کنید.", 409)
            now = utc_now()
            record = dict(id=existing["id"] if existing else str(uuid.uuid4()), plantId=request["plantId"], kind=request["kind"], title=title.strip(), body=body.strip(), createdAt=existing["createdAt"] if existing else now, updatedAt=now, revision=existing["revision"] + 1 if existing else 1)
            store["notes"] = [record if note["id"] == record["id"] else note for note in store["notes"]] if existing else store["notes"] + [record]
            atomic_write(self.folder / "project-notes.json", json.dumps(store, ensure_ascii=False, indent=2).encode(), backup=True)
            return {"note": record}
