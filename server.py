#!/usr/bin/env python3
import os
import re
import io
import json
import sqlite3
import subprocess
import zipfile
import urllib.parse
import xml.etree.ElementTree as ET
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

LIB_ROOT = os.path.expanduser("~/Desktop/Antigravity/data/English Legal Draft")
CATALOG_DIR = os.path.join(LIB_ROOT, "_CATALOG")
DB_PATH = os.path.join(CATALOG_DIR, "catalog.sqlite")
PROFILE_PATH = os.path.join(CATALOG_DIR, "practice_profile.json")
GUIDE_PATH = os.path.join(CATALOG_DIR, "jurisdiction_procedure_guide.md")
APP_DIR = os.path.dirname(os.path.abspath(__file__))

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W_P = f"{{{W_NS}}}p"
W_T = f"{{{W_NS}}}t"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

CROSSWALKS = {
    "crpc_to_bnss": [
        ("91", "94", "Summons to produce document or thing"),
        ("125", "144", "Maintenance of wives, children & parents"),
        ("127", "146", "Alteration in maintenance allowance"),
        ("145", "163", "Disputes concerning land/water"),
        ("154", "173", "FIR in cognizable cases"),
        ("156(3)", "175(3)", "Magistrate order for police investigation"),
        ("167", "187", "Remand & Default Bail (60/90 days)"),
        ("173", "193", "Police Report / Charge Sheet"),
        ("200", "223", "Private Complaint (note s.223(1) accused hearing proviso)"),
        ("202", "225", "Postponement of issue of process"),
        ("204", "227", "Issue of process"),
        ("256", "280", "Non-appearance or death of complainant"),
        ("311", "348", "Power to summon material witness"),
        ("313", "351", "Power to examine accused"),
        ("319", "352", "Proceed against other persons appearing guilty"),
        ("320", "359", "Compounding of offences"),
        ("357", "396", "Order to pay compensation"),
        ("374", "415", "Appeals from convictions"),
        ("389", "430", "Suspension of sentence pending appeal"),
        ("397", "438", "Calling for records (Revision)"),
        ("401", "442", "High Court powers of revision"),
        ("436", "478", "Bail in bailable offences"),
        ("437", "480", "Bail in non-bailable offences"),
        ("438", "482", "Anticipatory Bail (NOTE: 482 shifted from Quashing!)"),
        ("439", "483", "Special powers of HC/Sessions for Regular Bail"),
        ("451 / 457", "497 / 503", "Disposal/release of seized property (incl. bank freeze)"),
        ("482", "528", "Inherent powers of High Court (Quashing)"),
    ],
    "ipc_to_bns": [
        ("34", "3(5)", "Common intention"),
        ("143", "189(2)", "Member of unlawful assembly"),
        ("147 / 148", "191(2) / 191(3)", "Rioting / Rioting with deadly weapon"),
        ("149", "190", "Unlawful assembly common object"),
        ("279", "281", "Rash driving on public way"),
        ("302", "103(1)", "Murder"),
        ("304", "105", "Culpable homicide not amounting to murder"),
        ("304A", "106(1)", "Causing death by negligence"),
        ("307", "109", "Attempt to murder"),
        ("323", "115(2)", "Voluntarily causing hurt"),
        ("337", "125(a)", "Act endangering life/safety"),
        ("354", "74", "Outraging modesty of woman"),
        ("376", "64", "Rape"),
        ("379", "303(2)", "Theft"),
        ("392", "309(4)", "Robbery"),
        ("395", "310(2)", "Dacoity"),
        ("420", "318(4)", "Cheating & dishonestly inducing delivery"),
        ("468", "336(3)", "Forgery for cheating"),
        ("471", "340(2)", "Using forged document as genuine"),
        ("494", "82(1)", "Bigamy"),
        ("499", "356(1)", "Defamation"),
        ("506", "351(2)/(3)", "Criminal intimidation"),
    ],
    "iea_to_bsa": [
        ("8", "6", "Motive, preparation & conduct"),
        ("21", "19", "Admissions"),
        ("27", "23(2)", "Discovery of facts from accused in custody"),
        ("32", "26", "Dying declaration & hearsay exceptions"),
        ("45", "39(1)", "Opinions of experts (incl. digital)"),
        ("65B", "63(4)", "Electronic record certificate (Part A + Hash + Part B Expert)"),
        ("123 / 124", "129 / 130", "Affairs of State & Official communications"),
        ("145", "148", "Cross-examination on previous written statements"),
        ("157", "160", "Corroboration by former statements"),
    ],
    "labour_codes": [
        ("Minimum Wages Act 1948 / Payment of Wages 1936 / Bonus 1965 / Equal Remun. 1976", "Code on Wages, 2019", "w.e.f. 21.11.2025; Central Rules 08.05.2026; 50% allowance cap / uniform Wages definition"),
        ("Industrial Disputes Act 1947 / Standing Orders 1946 / Trade Unions 1926", "Industrial Relations Code, 2020", "w.e.f. 21.11.2025; 300-worker threshold for Standing Orders/retrenchment"),
        ("EPF 1952 / ESI 1948 / Gratuity 1972 / Maternity 1961 / Workmen Comp. 1923", "Code on Social Security, 2020", "w.e.f. 21.11.2025; covers gig & platform workers + fixed-term pro-rata gratuity"),
        ("Factories Act 1948 / Contract Labour 1970 / Inter-State Migrant 1979", "OSHWC Code, 2020", "w.e.f. 21.11.2025; unified registration, annual health checks, mandatory appointment letters"),
    ],
    "tax_updates": [
        ("Income-tax Act, 1961", "Income-tax Act, 2025 (w.e.f. 01.04.2026)", "Replaces Previous Year / Assessment Year with 'Tax Year' for FY 2026-27+; 1961 Act applies up to 31.03.2026"),
        ("GST Procedural Reforms (2025-26)", "GSTAT, IMS, DRC-03/03A, Sec. 16(5)/(6), Sec. 128A", "GSTAT operationalized; DRC-03A invoice-level ELR adjustment; Sec. 128A amnesty (SPL-01/02)"),
    ],
}

def register_all_namespaces(xml_bytes):
    for prefix, uri in re.findall(rb'xmlns:([a-zA-Z0-9_-]+)="([^"]+)"', xml_bytes[:4096]):
        try:
            ET.register_namespace(prefix.decode("utf-8"), uri.decode("utf-8"))
        except Exception:
            pass
    ET.register_namespace("w", W_NS)

def extract_docx_text(fp: str) -> str:
    with zipfile.ZipFile(fp, "r") as zin:
        if "word/document.xml" not in zin.namelist():
            return ""
        root = ET.fromstring(zin.read("word/document.xml"))
    paras = []
    for p in root.iter(W_P):
        t = "".join((n.text or "") for n in p.iter(W_T)).strip()
        if t:
            paras.append(t)
    return "\n\n".join(paras)

def fill_docx_bytes(fp: str, values: dict) -> bytes:
    with zipfile.ZipFile(fp, "r") as zin:
        xml_bytes = zin.read("word/document.xml")
        register_all_namespaces(xml_bytes)
        root = ET.fromstring(xml_bytes)

        def sub_text(s: str) -> str:
            for k, v in values.items():
                if v != "":
                    s = s.replace(f"[{k}]", v)
            return s

        for p in root.iter(W_P):
            t_nodes = list(p.iter(W_T))
            if not t_nodes:
                continue
            full_p = "".join(t.text or "" for t in t_nodes)
            new_p = sub_text(full_p)
            if new_p != full_p:
                per_node = "".join(sub_text(t.text or "") for t in t_nodes)
                if per_node == new_p:
                    for t in t_nodes:
                        if t.text:
                            t.text = sub_text(t.text)
                            t.set(XML_SPACE, "preserve")
                else:
                    t_nodes[0].text = new_p
                    t_nodes[0].set(XML_SPACE, "preserve")
                    for t in t_nodes[1:]:
                        t.text = ""

        new_xml = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "word/document.xml":
                    zout.writestr(item, new_xml)
                else:
                    zout.writestr(item, zin.read(item.filename))
        return buf.getvalue()

class WorkbenchHandler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        pass

    def _send_json(self, data, status=200):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        qs = urllib.parse.parse_qs(parsed.query)

        if path == "/" or path == "/index.html":
            with open(os.path.join(APP_DIR, "index.html"), "rb") as f:
                body = f.read()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return

        if path == "/api/stats":
            conn = sqlite3.connect(DB_PATH)
            total = conn.execute("SELECT COUNT(*) FROM drafts").fetchone()[0]
            gold = conn.execute("SELECT COUNT(*) FROM drafts_fts WHERE drafts_fts MATCH ?", ('"GOLD MASTER"',)).fetchone()[0]
            cats = [r[0] for r in conn.execute("SELECT DISTINCT top_category FROM drafts ORDER BY top_category").fetchall()]
            tracks = [r[0] for r in conn.execute("SELECT DISTINCT procedural_track FROM drafts WHERE procedural_track IS NOT NULL ORDER BY procedural_track").fetchall()]
            conn.close()
            self._send_json({"total": total, "gold_masters": gold, "top_categories": cats, "tracks": tracks})
            return

        if path == "/api/search":
            q = (qs.get("q", [""])[0]).strip()
            cat = (qs.get("category", [""])[0]).strip()
            track = (qs.get("track", [""])[0]).strip()
            gold_only = qs.get("gold_only", ["0"])[0] == "1"
            try:
                limit = max(1, min(int(qs.get("limit", ["50"])[0]), 100))
            except ValueError:
                limit = 50

            conn = sqlite3.connect(DB_PATH)
            conn.row_factory = sqlite3.Row
            where = []
            params = []
            if q:
                # Build safe FTS query
                tokens = [re.sub(r'[^a-zA-Z0-9_]', '', t) for t in q.split()]
                tokens = [t for t in tokens if t]
                if tokens:
                    fts_q = " ".join(f"{t}*" for t in tokens)
                    if gold_only:
                        fts_q = f'"GOLD MASTER" {fts_q}'
                    where.append("d.id IN (SELECT rowid FROM drafts_fts WHERE drafts_fts MATCH ?)")
                    params.append(fts_q)
            elif gold_only:
                where.append("d.id IN (SELECT rowid FROM drafts_fts WHERE drafts_fts MATCH ?)")
                params.append('"GOLD MASTER"')

            if cat:
                where.append("d.top_category = ?")
                params.append(cat)
            if track:
                where.append("d.procedural_track = ?")
                params.append(track)

            sql = """
                SELECT d.id, d.title, d.top_category, d.category, d.format, d.size_kb,
                       d.relative_path, d.statutes, d.needs_bns_bnss_bsa_review,
                       d.procedural_track, d.placeholder_count, d.preview
                FROM drafts d
            """
            if where:
                sql += " WHERE " + " AND ".join(where)
            sql += " ORDER BY CASE WHEN d.preview LIKE '%GOLD MASTER%' THEN 0 ELSE 1 END, d.id LIMIT ?"
            params.append(limit)

            rows = [dict(r) for r in conn.execute(sql, params).fetchall()]
            conn.close()
            self._send_json({"results": rows, "count": len(rows)})
            return

        if path.startswith("/api/doc/"):
            try:
                doc_id = int(path.split("/")[-1])
            except ValueError:
                self._send_json({"error": "Invalid document ID"}, 400)
                return
            conn = sqlite3.connect(DB_PATH)
            conn.row_factory = sqlite3.Row
            row = conn.execute("SELECT * FROM drafts WHERE id = ?", (doc_id,)).fetchone()
            fts = conn.execute("SELECT full_text FROM drafts_fts WHERE rowid = ?", (doc_id,)).fetchone()
            conn.close()
            if not row:
                self._send_json({"error": "Not found"}, 404)
                return
            rec = dict(row)
            fp = os.path.join(LIB_ROOT, rec["relative_path"])
            text = ""
            if rec["format"] == "docx" and os.path.exists(fp):
                try:
                    text = extract_docx_text(fp)
                except Exception:
                    text = fts["full_text"] if fts else ""
            else:
                text = fts["full_text"] if fts else rec.get("preview", "")

            # Ordered unique placeholders (excluding STATUTORY UPDATE NOTE / GOLD MASTER markers)
            seen = set()
            placeholders = []
            for m in re.findall(r"\[([A-Z0-9_]+)\]", text):
                if m.startswith("STATUTORY") or m.startswith("GOLD"):
                    continue
                if m in ("YEAR", "MONTH", "DAY", "DATE", "AGE", "AMOUNT", "FILL_IN") or "_" in m or m.isupper():
                    if m not in seen and len(m) <= 45:
                        seen.add(m)
                        placeholders.append(m)

            rec["full_text"] = text
            rec["placeholders"] = placeholders
            rec["abs_path"] = fp
            self._send_json(rec)
            return

        if path == "/api/crosswalks":
            self._send_json(CROSSWALKS)
            return

        if path == "/api/reference":
            profile = {}
            guide = ""
            if os.path.exists(PROFILE_PATH):
                with open(PROFILE_PATH, "r", encoding="utf-8") as f:
                    profile = json.load(f)
            if os.path.exists(GUIDE_PATH):
                with open(GUIDE_PATH, "r", encoding="utf-8") as f:
                    guide = f.read()
            self._send_json({"profile": profile, "guide": guide})
            return

        self._send_json({"error": "Unknown endpoint"}, 404)

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        if path.startswith("/api/export/"):
            try:
                doc_id = int(path.split("/")[-1])
            except ValueError:
                self._send_json({"error": "Invalid document ID"}, 400)
                return
            try:
                length = int(self.headers.get("Content-Length", "0"))
                payload = json.loads(self.rfile.read(length).decode("utf-8")) if length > 0 else {}
            except (ValueError, json.JSONDecodeError):
                self._send_json({"error": "Invalid JSON body"}, 400)
                return
            values = payload.get("values", {})
            if not isinstance(values, dict):
                self._send_json({"error": "Field 'values' must be an object"}, 400)
                return

            conn = sqlite3.connect(DB_PATH)
            row = conn.execute("SELECT title, format, relative_path FROM drafts WHERE id = ?", (doc_id,)).fetchone()
            conn.close()
            if not row or row[1] != "docx":
                self._send_json({"error": "DOCX template not found"}, 404)
                return

            fp = os.path.join(LIB_ROOT, row[2])
            if not os.path.exists(fp):
                self._send_json({"error": "Template file missing on disk"}, 404)
                return
            docx_bytes = fill_docx_bytes(fp, values)
            safe_name = re.sub(r"[^a-zA-Z0-9._-]+", "_", row[0])[:80] + "_FILLED.docx"

            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            self.send_header("Content-Disposition", f'attachment; filename="{safe_name}"')
            self.send_header("Content-Length", str(len(docx_bytes)))
            self.end_headers()
            self.wfile.write(docx_bytes)
            return

        if path.startswith("/api/reveal/"):
            try:
                doc_id = int(path.split("/")[-1])
            except ValueError:
                self._send_json({"error": "Invalid document ID"}, 400)
                return

            conn = sqlite3.connect(DB_PATH)
            row = conn.execute("SELECT relative_path FROM drafts WHERE id = ?", (doc_id,)).fetchone()
            conn.close()
            if not row:
                self._send_json({"error": "Document not found"}, 404)
                return

            lib_real = os.path.realpath(LIB_ROOT)
            fp = os.path.realpath(os.path.join(LIB_ROOT, row[0]))
            if not fp.startswith(lib_real + os.sep) or not os.path.exists(fp):
                self._send_json({"error": "Source file not found on disk"}, 404)
                return

            try:
                subprocess.Popen(["open", "-R", fp])
            except OSError as exc:
                self._send_json({"error": f"Failed to open Finder: {exc}"}, 500)
                return
            self._send_json({"ok": True, "path": fp})
            return

        self._send_json({"error": "Unknown endpoint"}, 404)

if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8765"))
    srv = ThreadingHTTPServer(("127.0.0.1", port), WorkbenchHandler)
    print(f"Indian Legal Workbench running at http://127.0.0.1:{port}")
    srv.serve_forever()
