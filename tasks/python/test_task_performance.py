"""Performance, HTTP/1.1 keep-alive, gzip, ETag/304, and cache-coherency tests for Tasks."""

from __future__ import annotations

import gzip
import http.client
import json
import sys
import tempfile
import threading
import time
import unittest
from http.server import ThreadingHTTPServer
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import task_server  # noqa: E402
from grocery_store import GroceryStore  # noqa: E402
from task_store import HEADERS, TaskStore, write_csv  # noqa: E402


class TasksPerformanceAndProtocolTest(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.data_dir = Path(self._tmp.name) / "data"
        self.data_dir.mkdir(parents=True, exist_ok=True)
        (self.data_dir / "environment.txt").write_text("personal", encoding="utf-8")

        self.scripts_root = Path(__file__).resolve().parents[2]
        self.store = task_server.get_store(self.data_dir, defer_exports=True)
        self.gstore = task_server.get_grocery_store(self.data_dir)

        proj = self.store.upsert_project({"title": "Perf Project", "filter": "personal"})["project"]
        self.project_id = proj["id"]
        task = self.store.upsert_task(
            {
                "title": "Benchmark HTTP/1.1",
                "project_id": self.project_id,
                "filter": "personal",
                "kind": "punctual",
            }
        )["task"]
        self.task_id = task["id"]

        gitem = self.gstore.upsert_item(
            {
                "store": "grocery_store",
                "recurrence": "weekly",
                "name": "Azeite Extra Virgem",
                "brands": [{"brand": "Andorinha", "price": "39.90", "health_score": "92", "health_domain": "food"}],
            }
        )["item"]
        self.gitem_id = gitem["id"]

        icon_dir = self.data_dir / "attachments" / "grocery-icons"
        icon_dir.mkdir(parents=True, exist_ok=True)
        # Write a small fake PNG payload (>512 B not required for PNG, tests binary cache & ETag)
        (icon_dir / f"{self.gitem_id}.png").write_bytes(b"\x89PNG\r\n\x1a\n" + b"0" * 1024)

        handler = task_server.make_handler(self.data_dir, self.scripts_root)
        self.httpd = ThreadingHTTPServer(("127.0.0.1", 0), handler)
        self.port = self.httpd.server_address[1]
        self.thread = threading.Thread(target=self.httpd.serve_forever, daemon=True)
        self.thread.start()

    def tearDown(self) -> None:
        self.store.flush_deferred_exports()
        self.httpd.shutdown()
        self.httpd.server_close()
        self._tmp.cleanup()

    def test_http11_keep_alive_gzip_and_etag_304(self) -> None:
        conn = http.client.HTTPConnection("127.0.0.1", self.port, timeout=5)
        try:
            # 1. GET / with gzip
            conn.request("GET", "/", headers={"Accept-Encoding": "gzip"})
            r1 = conn.getresponse()
            body1 = r1.read()
            self.assertEqual(r1.status, 200)
            self.assertEqual(r1.version, 11)
            self.assertEqual(r1.getheader("Content-Encoding"), "gzip")
            idx_etag = r1.getheader("ETag")
            self.assertTrue(idx_etag)
            html = gzip.decompress(body1).decode("utf-8")
            self.assertIn("<title>Tasks</title>", html)
            first_sock = conn.sock
            self.assertIsNotNone(first_sock)

            # 2. Reuse same socket for 304 Not Modified on /
            conn.request("GET", "/", headers={"Accept-Encoding": "gzip", "If-None-Match": idx_etag})
            r2 = conn.getresponse()
            self.assertEqual(r2.status, 304)
            self.assertEqual(r2.read(), b"")
            self.assertIs(conn.sock, first_sock)

            # 3. Reuse same socket for /api/state (gzipped) + 304
            conn.request("GET", "/api/state", headers={"Accept-Encoding": "gzip"})
            r3 = conn.getresponse()
            raw3 = r3.read()
            self.assertEqual(r3.status, 200)
            self.assertEqual(r3.getheader("Content-Encoding"), "gzip")
            state_etag = r3.getheader("ETag")
            self.assertTrue(state_etag)
            state_obj = json.loads(gzip.decompress(raw3).decode("utf-8"))
            self.assertTrue(state_obj["ok"])
            self.assertEqual(state_obj["environment"], "personal")
            self.assertIn(self.gitem_id, state_obj["groceries"]["icon_ids"])

            conn.request("GET", "/api/state", headers={"Accept-Encoding": "gzip", "If-None-Match": state_etag})
            r4 = conn.getresponse()
            self.assertEqual(r4.status, 304)
            self.assertEqual(r4.read(), b"")
            self.assertIs(conn.sock, first_sock)

            # 4. Reuse same socket for /api/groceries + 304
            conn.request("GET", "/api/groceries", headers={"Accept-Encoding": "gzip"})
            r5 = conn.getresponse()
            raw5 = r5.read()
            self.assertEqual(r5.status, 200)
            self.assertEqual(r5.getheader("Content-Encoding"), "gzip")
            groc_etag = r5.getheader("ETag")
            self.assertTrue(groc_etag)
            groc_obj = json.loads(gzip.decompress(raw5).decode("utf-8"))
            self.assertEqual(len(groc_obj["items"]), 1)

            conn.request("GET", "/api/groceries", headers={"If-None-Match": groc_etag})
            r6 = conn.getresponse()
            self.assertEqual(r6.status, 304)
            self.assertEqual(r6.read(), b"")
            self.assertIs(conn.sock, first_sock)

            # 5. Reuse same socket for attachment PNG + 304 + 86400 cache header
            icon_url = f"/data/attachments/grocery-icons/{self.gitem_id}.png?v=123"
            conn.request("GET", icon_url)
            r7 = conn.getresponse()
            icon_bytes = r7.read()
            self.assertEqual(r7.status, 200)
            self.assertEqual(len(icon_bytes), 1032)
            self.assertIn("max-age=86400", r7.getheader("Cache-Control") or "")
            icon_etag = r7.getheader("ETag")
            self.assertTrue(icon_etag)

            conn.request("GET", icon_url, headers={"If-None-Match": icon_etag})
            r8 = conn.getresponse()
            self.assertEqual(r8.status, 304)
            self.assertEqual(r8.read(), b"")
            self.assertIs(conn.sock, first_sock)
        finally:
            conn.close()

    def test_cache_invalidation_on_mutations_and_external_csv_edits(self) -> None:
        conn = http.client.HTTPConnection("127.0.0.1", self.port, timeout=5)
        try:
            conn.request("GET", "/api/state")
            r1 = conn.getresponse()
            s1 = json.loads(r1.read().decode("utf-8"))
            etag1 = r1.getheader("ETag")
            self.assertEqual(s1["tasks"][0]["emoji"], "🔲")

            # Mutate task emoji via HTTP POST
            payload = json.dumps({"key": "important"}).encode("utf-8")
            conn.request(
                "POST",
                f"/api/tasks/{self.task_id}/emoji",
                body=payload,
                headers={"Content-Type": "application/json"},
            )
            rm = conn.getresponse()
            rm.read()
            self.assertEqual(rm.status, 200)

            # Old ETag must NOT return 304 after mutation
            conn.request("GET", "/api/state", headers={"If-None-Match": etag1})
            r2 = conn.getresponse()
            s2 = json.loads(r2.read().decode("utf-8"))
            etag2 = r2.getheader("ETag")
            self.assertEqual(r2.status, 200)
            self.assertNotEqual(etag1, etag2)
            self.assertEqual(s2["tasks"][0]["emoji"], "⚡")

            # Simulate external CLI pack import rewriting tasks.csv directly on disk
            tasks_rows = self.store.load("tasks")
            tasks_rows[0]["title"] = "Externally Imported Title"
            time.sleep(0.01)
            write_csv(self.data_dir / "tasks.csv", HEADERS["tasks"], tasks_rows)

            conn.request("GET", "/api/state", headers={"If-None-Match": etag2})
            r3 = conn.getresponse()
            s3 = json.loads(r3.read().decode("utf-8"))
            self.assertEqual(r3.status, 200)
            self.assertEqual(s3["tasks"][0]["title"], "Externally Imported Title")
        finally:
            conn.close()

    def test_deferred_project_exports_coalesce_and_flush(self) -> None:
        for i in range(5):
            self.store.upsert_task(
                {
                    "title": f"Fast Task {i}",
                    "project_id": self.project_id,
                    "filter": "personal",
                    "kind": "punctual",
                }
            )
        self.store.flush_deferred_exports()
        exports = list(self.store.project_json_dir().glob(f"*__{self.project_id}.json"))
        self.assertEqual(len(exports), 1)
        doc = json.loads(exports[0].read_text(encoding="utf-8"))
        self.assertGreaterEqual(doc["counts"]["tasks"], 6)


if __name__ == "__main__":
    unittest.main()
