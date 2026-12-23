import io
import json
import os
import threading
import unittest
import urllib.error
import urllib.request
import zipfile
from http.server import ThreadingHTTPServer

import server


class LegalWorkbenchTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.httpd = ThreadingHTTPServer(("127.0.0.1", 0), server.WorkbenchHandler)
        cls.port = cls.httpd.server_address[1]
        cls.base = f"http://127.0.0.1:{cls.port}"
        cls.thread = threading.Thread(target=cls.httpd.serve_forever, daemon=True)
        cls.thread.start()

    @classmethod
    def tearDownClass(cls):
        cls.httpd.shutdown()
        cls.httpd.server_close()

    def _get(self, path):
        try:
            with urllib.request.urlopen(f"{self.base}{path}") as r:
                return r.status, r.read()
        except urllib.error.HTTPError as e:
            return e.code, e.read()

    def _post(self, path, body=b"{}"):
        req = urllib.request.Request(
            f"{self.base}{path}",
            data=body,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(req) as r:
                return r.status, r.read()
        except urllib.error.HTTPError as e:
            return e.code, e.read()

    def test_index_serves(self):
        status, body = self._get("/")
        self.assertEqual(status, 200)
        self.assertIn(b"Indian Legal Workbench", body)

    def test_stats(self):
        status, body = self._get("/api/stats")
        self.assertEqual(status, 200)
        data = json.loads(body)
        self.assertEqual(data["total"], 5532)
        self.assertEqual(data["gold_masters"], 67)
        self.assertTrue(len(data["top_categories"]) > 0)

    def test_search_gold_masters_and_bad_limit(self):
        status, body = self._get("/api/search?q=writ&gold_only=1&limit=abc")
        self.assertEqual(status, 200)
        data = json.loads(body)
        self.assertGreater(data["count"], 0)

    def test_doc_and_placeholder_filtering(self):
        _, search_body = self._get("/api/search?q=writ&gold_only=1&limit=5")
        doc_id = json.loads(search_body)["results"][0]["id"]
        status, body = self._get(f"/api/doc/{doc_id}")
        self.assertEqual(status, 200)
        doc = json.loads(body)
        self.assertTrue(doc["full_text"])
        for ph in doc["placeholders"]:
            self.assertFalse(ph.startswith("STATUTORY"))
            self.assertFalse(ph.startswith("GOLD"))

    def test_invalid_ids_return_400(self):
        for method, path in [
            (self._get, "/api/doc/notanid"),
            (self._post, "/api/export/notanid"),
            (self._post, "/api/reveal/notanid"),
        ]:
            status, _ = method(path)
            self.assertEqual(status, 400)

    def test_export_bad_json_and_valid_docx(self):
        _, search_body = self._get("/api/search?q=writ&gold_only=1&limit=5")
        doc_id = json.loads(search_body)["results"][0]["id"]

        bad_status, _ = self._post(f"/api/export/{doc_id}", b"not-json")
        self.assertEqual(bad_status, 400)

        status, body = self._post(f"/api/export/{doc_id}", b'{"values": {"YEAR": "2026"}}')
        self.assertEqual(status, 200)
        self.assertTrue(body.startswith(b"PK"))
        with zipfile.ZipFile(io.BytesIO(body), "r") as zf:
            xml = zf.read("word/document.xml").decode("utf-8", errors="ignore")
            self.assertIn("2026", xml)


if __name__ == "__main__":
    unittest.main()
