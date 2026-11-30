import json
import shutil
import tempfile
import unittest
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from unittest.mock import patch

from lxml import etree
from werkzeug.security import generate_password_hash

from ubuntu_server.app import create_app
from ubuntu_server.reporting import render_html
from ubuntu_server.storage import ApiError, PLANTS, SS, Store, Workbook, normalize_date, today_jalali, TO_PERSIAN


def fixture_book(path, named_columns=True, sheets=1):
    """Small MDL-shaped packages including shared strings, styles and unknown XML parts."""
    ns = {None: SS, "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006", "x14ac": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"}
    parts = {}
    workbook = etree.Element(f"{{{SS}}}workbook", nsmap={None: SS, "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"})
    sheet_list = etree.SubElement(workbook, f"{{{SS}}}sheets")
    relations = etree.Element("Relationships", nsmap={None: "http://schemas.openxmlformats.org/package/2006/relationships"})
    for i in range(sheets):
        etree.SubElement(sheet_list, f"{{{SS}}}sheet", name=f"Sheet{i+1}", sheetId=str(i+1), attrib={"{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id": f"rId{i+1}"})
        etree.SubElement(relations, "Relationship", Id=f"rId{i+1}", Target=f"worksheets/sheet{i+1}.xml", Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet")
        sheet = etree.Element(f"{{{SS}}}worksheet", nsmap=ns, attrib={"{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable": "x14ac"})
        etree.SubElement(sheet, f"{{{SS}}}dimension", ref="A1:H7")
        data = etree.SubElement(sheet, f"{{{SS}}}sheetData")
        rows = {}
        def cell(reference, value, shared=False):
            row = int(''.join(filter(str.isdigit, reference)))
            if row not in rows:
                rows[row] = etree.SubElement(data, f"{{{SS}}}row", r=str(row))
            node = etree.SubElement(rows[row], f"{{{SS}}}c", r=reference, t="s" if shared else "inlineStr", s="1")
            if shared:
                etree.SubElement(node, f"{{{SS}}}v").text = str(value)
            else:
                etree.SubElement(etree.SubElement(node, f"{{{SS}}}is"), f"{{{SS}}}t").text = value
        start = 4 if named_columns else 3
        date_col = "H" if named_columns else "G"
        cell("A1", "پروژه آزمایشی")
        cell("C1", "Document Number" if named_columns else "تأیید شده")
        cell(date_col + "1", "آخرین تغییر وضعیت")
        cell("A2", "Row"); cell("B2", "Master Document Registration"); cell(date_col + "2", "old header")
        cell("B3", "General")
        for row, title, code in [(4, f"Document Sheet{i+1}", "CODE-1"), (5, "مدرک فارسی", "CODE-2"), (7, f"Document Sheet{i+1}", "CODE-1")]:
            cell(f"A{row}", str(row)); cell(f"B{row}", title)
            if named_columns:
                cell(f"C{row}", code)
            column = chr(64 + start + (2 if row == 4 else 0))
            cell(f"{column}{row}", 0, shared=True)
            if row == 7:
                cell(f"{chr(64+start+1)}{row}", "*")
            cell(f"{date_col}{row}", "۱۴۰۵/۰۷/۰۱")
        parts[f"xl/worksheets/sheet{i+1}.xml"] = etree.tostring(sheet, encoding="UTF-8", xml_declaration=True)
    parts["xl/workbook.xml"] = etree.tostring(workbook)
    parts["xl/_rels/workbook.xml.rels"] = etree.tostring(relations)
    parts["xl/sharedStrings.xml"] = f'<sst xmlns="{SS}" count="1" uniqueCount="1"><si><t>*</t></si></sst>'.encode()
    parts["xl/styles.xml"] = f'<styleSheet xmlns="{SS}"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="49"/></cellXfs></styleSheet>'.encode()
    parts["customXml/sentinel.xml"] = b'<preserve original="yes">unrelated content</preserve>'
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


class BackendTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.folder = Path(self.temporary.name)
        for plant in PLANTS:
            fixture_book(self.folder / plant[2], named_columns=plant[0] not in {"natanz", "shahreza"}, sheets=2 if plant[0] == "natanz" else 1)
        self.store = Store(self.folder)
        self.app = create_app({"TESTING": True, "DATA_DIR": self.folder, "SESSION_COOKIE_SECURE": False, "PUBLIC_ORIGIN": "http://localhost"})
        self.client = self.app.test_client()
        self.password = "Synthetic test password 1234"
        (self.folder / ".admin-password.hash").write_text(generate_password_hash(self.password))

    def tearDown(self):
        self.temporary.cleanup()

    def request_headers(self):
        token = self.client.get("/api/session").json["csrfToken"]
        return {"Origin": "http://localhost", "X-CSRF-Token": token}

    def login(self):
        result = self.client.post("/api/session", json={"password": self.password}, headers=self.request_headers())
        self.assertEqual(result.status_code, 200)
        self.assertTrue(result.json["canEdit"])
        return {"Origin": "http://localhost", "X-CSRF-Token": result.json["csrfToken"]}

    def document_request(self, doc, **overrides):
        value = dict(id=doc["id"], status="pending", lastChange="", expectedStatus=doc["status"], expectedLastChange=doc["lastChange"])
        value.update(overrides)
        return value

    def test_reader_headers_and_duplicated_document_ids(self):
        data = self.store.snapshot()["data"]
        self.assertEqual(len(data["plants"]), 9)
        self.assertEqual(len(data["documents"]), 27)
        self.assertTrue(any(doc["id"].endswith("|2") for doc in data["documents"]))
        self.assertEqual(next(plant for plant in data["plants"] if plant["id"] == "natanz")["sheet"], "Sheet2")
        for plant in PLANTS:
            book = Workbook(self.folder / plant[2])
            for sheet in book.sheets:
                column = 8 if book.text(sheet, 1, 3) == "Document Number" else 7
                self.assertEqual(book.text(sheet, 2, column), "تاریخ امروز: " + today_jalali().translate(TO_PERSIAN))

    def test_document_write_preserves_package_and_updates_correct_cells(self):
        for project in ("ali-abad", "natanz"):
            doc = next(doc for doc in self.store.snapshot()["data"]["documents"] if doc["plantId"] == project)
            plant = next(item for item in PLANTS if item[0] == project)
            path = self.folder / plant[2]
            with zipfile.ZipFile(path) as archive:
                before = {name: archive.read(name) for name in archive.namelist()}
            sheet_file = f"xl/worksheets/sheet{plant[3]+1}.xml"
            original_styles = {cell.get("r"): cell.get("s") for cell in etree.fromstring(before[sheet_file]).findall(f".//{{{SS}}}c")}
            updated = self.store.save_document(self.document_request(doc))
            self.assertEqual(updated["document"]["lastChange"], today_jalali().translate(TO_PERSIAN))
            with zipfile.ZipFile(path) as archive:
                after = {name: archive.read(name) for name in archive.namelist()}
            changed = {name for name in before if before[name] != after[name]}
            self.assertEqual(changed, {f"xl/worksheets/sheet{plant[3]+1}.xml"})
            root = etree.fromstring(after[next(iter(changed))])
            self.assertIn("x14ac", root.nsmap)
            after_styles = {cell.get("r"): cell.get("s") for cell in root.findall(f".//{{{SS}}}c")}
            self.assertTrue(all(after_styles[reference] == style for reference, style in original_styles.items()))
            manual = self.store.save_document(self.document_request(updated["document"], status="pending", lastChange="1405/08/01"))
            self.assertEqual(manual["document"]["lastChange"], "۱۴۰۵/۰۸/۰۱")
            with self.assertRaises(ApiError) as error:
                self.store.save_document(self.document_request(doc))
            self.assertEqual(error.exception.status, 409)
        self.assertTrue(list((self.folder / "workbook-backups").glob("*/*.xlsx")))

    def test_guest_cannot_modify_and_admin_can_login_edit_logout(self):
        doc = self.client.get("/api/data").json["data"]["documents"][0]
        self.assertFalse(self.client.get("/api/session").json["canEdit"])
        self.assertEqual(self.client.post("/api/document", json=self.document_request(doc)).status_code, 403)
        self.assertEqual(self.client.post("/api/document", json=self.document_request(doc), headers=self.request_headers()).status_code, 401)
        headers = self.login()
        result = self.client.post("/api/document", json=self.document_request(doc), headers=headers)
        self.assertEqual(result.status_code, 200)
        self.assertEqual(result.json["document"]["status"], "pending")
        self.assertEqual(self.client.get("/api/workbooks/ali-abad").status_code, 200)
        self.assertEqual(self.client.delete("/api/session", headers=headers).status_code, 200)
        self.assertEqual(self.client.get("/api/workbooks/ali-abad").status_code, 401)

    def test_cross_origin_missing_csrf_and_changed_password_rejected(self):
        headers = self.login()
        value = dict(plantId="natanz", kind="note", body="توضیحات")
        self.assertEqual(self.client.post("/api/notes", json=value, headers={**headers, "Origin": "https://elsewhere.example"}).status_code, 403)
        self.assertEqual(self.client.post("/api/notes", json=value, headers={"Origin": "http://localhost"}).status_code, 403)
        (self.folder / ".admin-password.hash").write_text(generate_password_hash("Replacement test password"))
        self.assertFalse(self.client.get("/api/session").json["canEdit"])
        self.assertEqual(self.client.post("/api/notes", json=value, headers=headers).status_code, 401)

    def test_notes_existing_format_backup_conflicts_and_restart(self):
        headers = self.login()
        body = dict(plantId="ali-abad", kind="comment", title="هماهنگی", body="توضیحات فارسی\n<img src=x onerror=alert(1)>")
        first = self.client.post("/api/notes", json=body, headers=headers).json["note"]
        second = self.client.post("/api/notes", json={**body, "plantId": "natanz"}, headers=headers).json["note"]
        edited = self.client.post("/api/notes", json={**body, "id": first["id"], "expectedRevision": 1, "body": "ویرایش‌شده"}, headers=headers)
        self.assertEqual(edited.json["note"]["revision"], 2)
        conflict = self.client.post("/api/notes", json={**body, "id": first["id"], "expectedRevision": 1}, headers=headers)
        self.assertEqual(conflict.status_code, 409)
        fresh_app = create_app({"TESTING": True, "DATA_DIR": self.folder, "SESSION_COOKIE_SECURE": False, "PUBLIC_ORIGIN": "http://localhost"})
        self.assertEqual(len(fresh_app.test_client().get("/api/notes").json["notes"]), 2)
        self.assertTrue((self.folder / "project-notes.json.bak").exists())
        self.assertNotEqual(first["plantId"], second["plantId"])

    def test_corrupt_notes_do_not_get_overwritten(self):
        path = self.folder / "project-notes.json"
        path.write_text("not valid json")
        headers = self.login()
        result = self.client.post("/api/notes", json=dict(plantId="ali-abad", kind="note", body="متن"), headers=headers)
        self.assertEqual(result.status_code, 500)
        self.assertEqual(path.read_text(), "not valid json")

    def test_report_all_plants_safe_text_and_public_download(self):
        self.store.save_note(dict(plantId="shahreza", kind="report", body="END-REPORT <script>alert(1)</script>"))
        data = self.store.snapshot()["data"]
        html = render_html(data, self.store.notes()["notes"], datetime(2026, 11, 30, tzinfo=timezone.utc))
        parsed = etree.HTML(html)
        primary = parsed.xpath('//section[@class="project"]/table[1]//tr[@class="document-row"]')
        self.assertEqual(len(primary), 27)
        self.assertEqual(len(parsed.xpath('//article[@class="note"]')), 1)
        self.assertNotIn("<script>", html)
        self.assertIn("&lt;script&gt;", html)
        with patch("ubuntu_server.reporting.make_pdf", return_value=b"%PDF-1.7\nfixture"):
            response = self.client.get("/api/report.pdf")
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.mimetype, "application/pdf")

    def test_private_files_not_served_and_date_validation(self):
        for path in ("/.git/config", "/data/project-notes.json", "/project-notes.json", "/.session-secret", "/ubuntu_server/app.py"):
            self.assertEqual(self.client.get(path).status_code, 404)
        self.assertEqual(normalize_date("۱۴۰۵/۸/۹"), "1405/08/09")
        for value in ("1405/13/01", "1405/12/30", "1405/07/31", "not-a-date"):
            with self.assertRaises(ApiError):
                normalize_date(value)
        secure = create_app({"TESTING": True, "DATA_DIR": self.folder, "SESSION_COOKIE_SECURE": True, "PUBLIC_ORIGIN": "http://localhost"}).test_client()
        self.assertEqual(secure.post("/api/session", json={"password": self.password}).status_code, 426)


if __name__ == "__main__":
    unittest.main()
