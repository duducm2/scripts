"""Tests for Groceries CSV store, GROCERY_PACK importer, and task_server routes."""

from __future__ import annotations

import json
import sys
import tempfile
import threading
import unittest
import urllib.request
from http.server import ThreadingHTTPServer
from pathlib import Path
from unittest import mock

PYTHON_DIR = Path(__file__).resolve().parent
SCRIPTS_ROOT = PYTHON_DIR.parents[1]
if str(PYTHON_DIR) not in sys.path:
    sys.path.insert(0, str(PYTHON_DIR))

from grocery_pack_import import commit_pack, exclude_rows, preview_labels, preview_pack  # noqa: E402
from grocery_store import (  # noqa: E402
    GROCERY_RECURRENCES,
    GROCERY_STORES,
    GroceryStore,
    normalize_price,
)
from task_server import make_handler  # noqa: E402


class GroceryStoreTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.store = GroceryStore(Path(self.tmp.name))

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_price_normalization(self) -> None:
        self.assertEqual(normalize_price("47.90"), "47.90")
        self.assertEqual(normalize_price("R$ 47,90"), "47.90")
        self.assertEqual(normalize_price("1.234,50"), "1234.50")
        self.assertEqual(normalize_price(""), "")
        with self.assertRaises(ValueError):
            normalize_price("abc")

    def test_item_brand_cart_crud_and_sync(self) -> None:
        res = self.store.upsert_item(
            {
                "store": "mercado_livre",
                "recurrence": "monthly",
                "name": "Peanut butter",
                "notes": "100% peanuts",
                "brands": [
                    {
                        "brand": "Maniforce",
                        "variant": "Crocante 1kg",
                        "price": "R$ 47,90",
                        "health_note": "100% amendoim",
                    }
                ],
            }
        )
        self.assertTrue(res["ok"])
        item = res["item"]
        brands = res["state"]["brands"]
        self.assertEqual(len(brands), 1)
        brand_id = brands[0]["id"]
        self.assertEqual(brands[0]["price"], "47.90")
        self.assertEqual(
            brands[0]["search_query"], "Peanut butter Maniforce Crocante 1kg"
        )

        # Add to cart, increment on second add
        c1 = self.store.add_or_update_cart(
            {"store": "mercado_livre", "item_id": item["id"], "brand_id": brand_id}
        )
        self.assertTrue(c1["ok"])
        self.assertEqual(c1["cart_row"]["qty"], "1")
        c2 = self.store.add_or_update_cart(
            {"store": "mercado_livre", "item_id": item["id"], "brand_id": brand_id}
        )
        self.assertEqual(c2["cart_row"]["qty"], "2")

        # Edit price from cart -> syncs back to catalog brand
        cid = c2["cart_row"]["id"]
        c3 = self.store.add_or_update_cart(
            {"id": cid, "price": "44,50", "copied": "1"}
        )
        self.assertTrue(c3["ok"])
        self.assertEqual(c3["cart_row"]["price"], "44.50")
        self.assertEqual(c3["cart_row"]["copied"], "1")
        self.assertEqual(
            self.store.find("grocery_brands", brand_id)["price"], "44.50"
        )

        # Partial update on brand keeps other fields intact and syncs cart
        b_upd = self.store.upsert_brand({"id": brand_id, "price": "42.00"})
        self.assertTrue(b_upd["ok"])
        self.assertEqual(b_upd["brand"]["brand"], "Maniforce")
        self.assertEqual(b_upd["state"]["cart"][0]["price"], "42.00")

        # Add grocery_store item to cart, clear only mercado_livre
        gs = self.store.upsert_item(
            {"store": "grocery_store", "recurrence": "weekly", "name": "Bananas"}
        )["item"]
        self.store.add_or_update_cart({"store": "grocery_store", "item_id": gs["id"]})
        cleared = self.store.clear_cart("mercado_livre")
        self.assertEqual(len(cleared["state"]["cart"]), 1)
        self.assertEqual(cleared["state"]["cart"][0]["store"], "grocery_store")

        # Deleting item cascades brands and cart
        d = self.store.delete_item(gs["id"])
        self.assertTrue(d["ok"])
        self.assertEqual(d["state"]["cart"], [])


class GroceryPackImportTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.data_dir = Path(self.tmp.name) / "data"
        self.store = GroceryStore(self.data_dir)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_preview_commit_upsert_price_update_and_delete(self) -> None:
        pack_file = Path(self.tmp.name) / "GROCERY_PACK.txt"
        pack_file.write_text(
            "===PREVIEW===\n2 items, 2 brands\n===END_PREVIEW===\n\n"
            "===FILE: GROCERY_ITEMS.csv===\n"
            "action,store,recurrence,name,notes\n"
            "upsert,mercado_livre,monthly,Peanut butter,Sugar-free\n"
            "upsert,grocery_store,weekly,Bananas,Fresh\n"
            "===END_FILE===\n\n"
            "===FILE: GROCERY_BRANDS.csv===\n"
            "action,store,item_name,brand,variant,price,unit_size,search_query,health_note\n"
            "upsert,mercado_livre,Peanut butter,Maniforce,Crocante 1kg,47.90,1kg,pasta de amendoim Maniforce 1kg,100% amendoim\n"
            "upsert,grocery_store,Bananas,Hortifruti,Prata 1kg,8.50,1kg,banana prata kg,Fresh\n"
            "===END_FILE===\n",
            encoding="utf-8",
        )
        prev = preview_pack(self.store, pack_path=pack_file)
        self.assertTrue(prev["ok"])
        labels = preview_labels(prev)
        self.assertTrue(any(l.startswith("[ITEM]") for l in labels))
        self.assertTrue(any(l.startswith("[BRAND]") for l in labels))

        res = commit_pack(self.store, prev)
        self.assertTrue(res["ok"])
        self.assertEqual(res["added"], {"items": 2, "brands": 2})

        # Second pack updates brand price without duplicating and deletes Bananas
        pack_file2 = Path(self.tmp.name) / "GROCERY_PACK_2.txt"
        pack_file2.write_text(
            "===PREVIEW===\nupdate + delete\n===END_PREVIEW===\n\n"
            "===FILE: GROCERY_ITEMS.csv===\n"
            "action,store,recurrence,name,notes\n"
            "delete,grocery_store,,Bananas,\n"
            "===END_FILE===\n\n"
            "===FILE: GROCERY_BRANDS.csv===\n"
            "action,store,item_name,brand,variant,price,unit_size,search_query,health_note\n"
            "upsert,mercado_livre,Peanut butter,Maniforce,,\"43,90\",,,,\n"
            "===END_FILE===\n",
            encoding="utf-8",
        )
        prev2 = preview_pack(self.store, pack_path=pack_file2)
        res2 = commit_pack(self.store, prev2)
        self.assertTrue(res2["ok"])
        self.assertEqual(res2["updated"]["brands"], 1)
        self.assertEqual(res2["deleted"]["items"], 1)
        st = self.store.state()
        self.assertEqual(len(st["items"]), 1)
        self.assertEqual(len(st["brands"]), 1)
        self.assertEqual(st["brands"][0]["price"], "43.90")

    def test_combined_pack_and_exclude_and_fix_file(self) -> None:
        pack_file = Path(self.tmp.name) / "GROCERY_PACK_COMBINED.txt"
        pack_file.write_text(
            "===FILE: GROCERY_PACK.csv===\n"
            "action,store,recurrence,item_name,notes,brand,variant,price,unit_size,search_query,health_note\n"
            "upsert,mercado_livre,yearly,Black tape,Utility,3M,Scotch 50m,29.90,50m,fita 3M preta,Durable\n"
            "upsert,mercado_livre,monthly,Oats,Rolled,Paita,1kg,11.00,1kg,aveia 1kg,Whole\n"
            "===END_FILE===\n",
            encoding="utf-8",
        )
        prev = preview_pack(self.store, pack_path=pack_file)
        self.assertTrue(prev["ok"])
        trimmed = exclude_rows(prev, {1, 3})  # drop Oats item (idx 1) and Oats brand (idx 3)
        res = commit_pack(self.store, trimmed)
        self.assertTrue(res["ok"])
        self.assertEqual(len(self.store.state()["items"]), 1)
        self.assertEqual(self.store.state()["items"][0]["name"], "Black tape")

        bad_pack = Path(self.tmp.name) / "BAD.txt"
        bad_pack.write_text(
            "===FILE: GROCERY_ITEMS.csv===\n"
            "action,store,recurrence,name,notes\n"
            "upsert,amazon,monthly,Foo,Bar\n"
            "===END_FILE===\n",
            encoding="utf-8",
        )
        prev_bad = preview_pack(self.store, pack_path=bad_pack)
        with (
            mock.patch("grocery_pack_import.desktop_dir", return_value=Path(self.tmp.name)),
            mock.patch("grocery_pack_import.tempfile.gettempdir", return_value=str(Path(self.tmp.name) / "nonmatching")),
        ):
            res_bad = commit_pack(self.store, prev_bad)
        self.assertFalse(res_bad["ok"])
        self.assertTrue((Path(self.tmp.name) / "GROCERY_AI_FIX.txt").is_file())


class GroceryServerHttpTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.data_dir = Path(self.tmp.name) / "data"
        self.data_dir.mkdir(parents=True, exist_ok=True)
        handler = make_handler(self.data_dir, SCRIPTS_ROOT)
        self.server = ThreadingHTTPServer(("127.0.0.1", 0), handler)
        self.port = self.server.server_address[1]
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()

    def tearDown(self) -> None:
        self.server.shutdown()
        self.server.server_close()
        self.tmp.cleanup()

    def _req(self, method: str, path: str, body: dict | None = None) -> dict:
        url = f"http://127.0.0.1:{self.port}{path}"
        data = json.dumps(body).encode("utf-8") if body is not None else None
        headers = {"Content-Type": "application/json"} if body is not None else {}
        req = urllib.request.Request(url, data=data, headers=headers, method=method)
        with urllib.request.urlopen(req, timeout=5) as resp:
            return json.loads(resp.read().decode("utf-8"))

    def test_routes_and_prompt_endpoint(self) -> None:
        health = self._req("GET", "/health")
        self.assertIn("groceries", health["features"])
        self.assertIn("groceries-prompt", health["features"])

        created = self._req(
            "POST",
            "/api/groceries/items",
            {
                "store": "mercado_livre",
                "recurrence": "monthly",
                "name": "Olive oil",
                "brands": [{"brand": "Gallo", "variant": "500ml", "price": "27.90"}],
            },
        )
        self.assertTrue(created["ok"])
        iid = created["item"]["id"]
        bid = created["state"]["brands"][0]["id"]

        cart_res = self._req(
            "POST",
            "/api/groceries/cart",
            {"store": "mercado_livre", "item_id": iid, "brand_id": bid},
        )
        self.assertTrue(cart_res["ok"])
        self.assertEqual(len(cart_res["state"]["cart"]), 1)

        st = self._req("GET", "/api/state")
        self.assertEqual(len(st["groceries"]["items"]), 1)
        self.assertEqual(len(st["groceries"]["cart"]), 1)

        prompt_res = self._req("GET", "/api/prompts/groceries")
        self.assertTrue(prompt_res["ok"])
        self.assertTrue(prompt_res["text"].startswith("DATA OUTPUT CONTRACT"))
        self.assertIn("Olive oil", prompt_res["text"])
        self.assertIn("Gallo", prompt_res["text"])

        cleared = self._req("POST", "/api/groceries/cart/clear", {"store": "mercado_livre"})
        self.assertEqual(cleared["state"]["cart"], [])

        deleted = self._req("DELETE", f"/api/groceries/items/{iid}")
        self.assertTrue(deleted["ok"])
        self.assertEqual(deleted["state"]["items"], [])


class SeededGroceriesIntegrityTest(unittest.TestCase):
    def test_seeded_catalog_is_valid_and_cart_starts_empty(self) -> None:
        real_data = SCRIPTS_ROOT / "tasks" / "data"
        gstore = GroceryStore(real_data)
        st = gstore.state()
        self.assertGreaterEqual(len(st["items"]), 50)
        self.assertGreaterEqual(len(st["brands"]), 80)
        self.assertEqual(len(st["cart"]), 0)
        item_ids = {i["id"] for i in st["items"]}
        for it in st["items"]:
            self.assertIn(it["store"], GROCERY_STORES)
            self.assertIn(it["recurrence"], GROCERY_RECURRENCES)
            self.assertTrue(it["name"].strip())
        for br in st["brands"]:
            self.assertIn(br["item_id"], item_ids)
            self.assertTrue(br["brand"].strip())
            self.assertTrue(br["search_query"].strip())
            if br["price"]:
                self.assertRegex(br["price"], r"^\d+\.\d{2}$")


if __name__ == "__main__":
    unittest.main()
