"""Tests for Groceries CSV store, GROCERY_PACK importer, and task_server routes."""

from __future__ import annotations

import base64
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

from grocery_pack_import import (  # noqa: E402
    commit_pack,
    exclude_rows,
    preview_labels,
    preview_pack,
    validate_pack,
)
from grocery_store import (  # noqa: E402
    GROCERY_CHEAPNESS_METHODOLOGY,
    GROCERY_HEALTH_DOMAINS,
    GROCERY_HEALTH_METHODOLOGY,
    GROCERY_RECURRENCES,
    GROCERY_STORES,
    GroceryStore,
    build_search_query,
    health_grade_for_score,
    normalize_health_domain,
    normalize_health_score,
    normalize_price,
)
from task_server import build_groceries_clipboard, make_handler  # noqa: E402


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

    def test_health_score_and_domain_normalization(self) -> None:
        self.assertEqual(normalize_health_score("94"), "94")
        self.assertEqual(normalize_health_score("94/100"), "94")
        self.assertEqual(normalize_health_score(88.6), "89")
        self.assertEqual(normalize_health_score(""), "")
        self.assertEqual(normalize_health_score(None), "")
        for bad in ("-1", "101", "abc", True):
            with self.assertRaises(ValueError):
                normalize_health_score(bad)

        self.assertEqual(normalize_health_domain("food"), "food")
        self.assertEqual(normalize_health_domain("Personal Care"), "personal_care")
        self.assertEqual(normalize_health_domain("cleaning"), "household_pet")
        self.assertEqual(normalize_health_domain(""), "")
        with self.assertRaises(ValueError):
            normalize_health_domain("unknown_domain")

        self.assertEqual(health_grade_for_score("95"), "A")
        self.assertEqual(health_grade_for_score("75"), "B")
        self.assertEqual(health_grade_for_score("60"), "C")
        self.assertEqual(health_grade_for_score("46"), "D")
        self.assertEqual(health_grade_for_score("34"), "E")
        self.assertEqual(health_grade_for_score(""), "")

    def test_build_search_query_includes_real_brand(self) -> None:
        # Missing real brand is appended; slash-separated takes primary brand
        self.assertEqual(
            build_search_query(
                "Dog pee pads",
                "Lung Pet",
                "Grande 80x60cm 30un",
                "tapete higienico cachorro 80x60 30 unidades",
            ),
            "tapete higienico cachorro 80x60 30 unidades Lung Pet",
        )
        self.assertEqual(
            build_search_query(
                "Bread & tortillas",
                "Wickbold / Pullman",
                "Pão 100% Integral",
                "pao de forma 100% integral",
            ),
            "pao de forma 100% integral Wickbold",
        )
        # Already present brands (exact, compact, compound, or parenthetical) are not duplicated
        self.assertEqual(
            build_search_query("Peanut butter", "Maniforce", "1kg", "pasta de amendoim Maniforce crocante 1kg"),
            "pasta de amendoim Maniforce crocante 1kg",
        )
        self.assertEqual(
            build_search_query("Bar soap", "Johnson's", "80g", "kit 12 sabonete barra Johnsons 80g"),
            "kit 12 sabonete barra Johnsons 80g",
        )
        self.assertEqual(
            build_search_query("Bread & tortillas", "Rap10", "10un", "pao tortilha Rap 10 integral"),
            "pao tortilha Rap 10 integral",
        )
        self.assertEqual(
            build_search_query("Nuts bars", "Agtal &Joy", "12un", "barra nuts banana nozes Agtal zero acucar 12un"),
            "barra nuts banana nozes Agtal zero acucar 12un",
        )
        self.assertEqual(
            build_search_query("Double-sided tape", "3M Scotch", "24mm", "fita dupla face 3M fixa forte 24mm"),
            "fita dupla face 3M fixa forte 24mm",
        )
        self.assertEqual(
            build_search_query("Dental floss", "Reach (J&J)", "100m", "fio dental Reach essencial 100m"),
            "fio dental Reach essencial 100m",
        )
        # Generic non-brand placeholders are not appended
        for generic, sq in (
            ("Granel", "farinha de aveia sem gluten 1kg"),
            ("Hortifruti", "banana prata kg"),
            ("Importada", "tamara sem caroco 500g"),
            ("Kit 10un", "kit 10 flanela microfibra multiuso"),
        ):
            self.assertEqual(build_search_query("Item", generic, "", sq), sq)

    def test_all_real_brands_in_catalog_have_brand_in_search_query(self) -> None:
        real_data = SCRIPTS_ROOT / "tasks" / "data"
        gstore = GroceryStore(real_data)
        st = gstore.state()
        items_by_id = {it["id"]: it for it in st["items"]}
        for br in st["brands"]:
            it = items_by_id.get(br["item_id"], {})
            expected = build_search_query(
                it.get("name", ""), br["brand"], br["variant"], br["search_query"]
            )
            self.assertEqual(
                br["search_query"],
                expected,
                f"Brand {br['id']} ({br['brand']}) missing brand in search_query",
            )
        brands_by_id = {br["id"]: br for br in st["brands"]}
        for cart_row in st["cart"]:
            br = brands_by_id.get(cart_row.get("brand_id") or "")
            if not br:
                continue
            expected = build_search_query(
                cart_row.get("item_name", ""),
                br["brand"],
                br["variant"],
                cart_row["search_query"],
            )
            self.assertEqual(
                cart_row["search_query"],
                expected,
                f"Cart row {cart_row['id']} ({br['brand']}) missing brand in search_query",
            )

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
                        "health_score": "94",
                        "health_domain": "food",
                        "health_reason": "Proc 25 · Sugar 25 · Fats/Add 24 · Nutrients 20 — 100% peanuts",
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
        self.assertEqual(brands[0]["health_score"], "94")
        self.assertEqual(brands[0]["health_domain"], "food")
        self.assertIn("100% peanuts", brands[0]["health_reason"])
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

        # Edit price from cart -> syncs back to catalog brand; qty update + delete work cleanly
        cid = c2["cart_row"]["id"]
        c_qty = self.store.add_or_update_cart({"id": cid, "qty": 3})
        self.assertTrue(c_qty["ok"])
        self.assertEqual(c_qty["cart_row"]["qty"], "3")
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
        self.assertEqual(b_upd["brand"]["health_score"], "94")
        self.assertEqual(b_upd["brand"]["health_domain"], "food")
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

    def test_temporary_custom_cart_item_does_not_mutate_catalog(self) -> None:
        res1 = self.store.add_or_update_cart(
            {
                "store": "mercado_livre",
                "item_name": "Lâmpada LED 9W",
                "price": "24,90",
                "qty": 2,
            }
        )
        self.assertTrue(res1["ok"])
        row1 = res1["cart_row"]
        self.assertTrue(row1["id"].startswith("GCART_"))
        self.assertEqual(row1["item_id"], "")
        self.assertEqual(row1["brand_id"], "")
        self.assertEqual(row1["item_name"], "Lâmpada LED 9W")
        self.assertEqual(row1["price"], "24.90")
        self.assertEqual(row1["qty"], "2")
        self.assertEqual(row1["search_query"], "Lâmpada LED 9W")
        self.assertEqual(res1["state"]["items"], [])
        self.assertEqual(res1["state"]["brands"], [])

        res2 = self.store.add_or_update_cart(
            {
                "store": "grocery_store",
                "item_name": "Pano de prato",
                "price": "12.50",
            }
        )
        self.assertTrue(res2["ok"])
        row2 = res2["cart_row"]
        self.assertNotEqual(row2["id"], row1["id"])
        self.assertEqual(len(res2["state"]["cart"]), 2)
        self.assertEqual(res2["state"]["items"], [])
        self.assertEqual(res2["state"]["brands"], [])

        upd = self.store.add_or_update_cart({"id": row1["id"], "price": "29.90"})
        self.assertTrue(upd["ok"])
        self.assertEqual(upd["cart_row"]["price"], "29.90")
        self.assertEqual(upd["state"]["brands"], [])

        del_res = self.store.delete_cart_item(row1["id"])
        self.assertTrue(del_res["ok"])
        self.assertEqual(len(del_res["state"]["cart"]), 1)
        self.assertEqual(del_res["state"]["cart"][0]["id"], row2["id"])

        clear_res = self.store.clear_cart("grocery_store")
        self.assertTrue(clear_res["ok"])
        self.assertEqual(clear_res["state"]["cart"], [])

    def test_highlighted_brand_persistence_resolution_and_delete_cleanup(self) -> None:
        res = self.store.upsert_item(
            {
                "store": "mercado_livre",
                "recurrence": "monthly",
                "name": "Olive oil",
                "brands": [
                    {"brand": "BasicBrand", "price": "30.00", "health_score": "65"},
                    {"brand": "CleanBrand", "price": "45.00", "health_score": "92"},
                ],
            }
        )
        self.assertTrue(res["ok"])
        item = res["item"]
        brands = res["state"]["brands"]
        b_basic = next(b for b in brands if b["brand"] == "BasicBrand")
        b_clean = next(b for b in brands if b["brand"] == "CleanBrand")

        # Without explicit highlighted_brand_id, adding without brand_id picks highest health_score
        c_auto = self.store.add_or_update_cart(
            {"store": "mercado_livre", "item_id": item["id"]}
        )
        self.assertTrue(c_auto["ok"])
        self.assertEqual(c_auto["cart_row"]["brand_id"], b_clean["id"])
        self.store.clear_cart("mercado_livre")

        # Setting explicit highlighted_brand_id persists and overrides default selection
        upd = self.store.upsert_item(
            {"id": item["id"], "highlighted_brand_id": b_basic["id"]}
        )
        self.assertTrue(upd["ok"])
        self.assertEqual(upd["item"]["highlighted_brand_id"], b_basic["id"])
        c_hl = self.store.add_or_update_cart(
            {"store": "mercado_livre", "item_id": item["id"]}
        )
        self.assertTrue(c_hl["ok"])
        self.assertEqual(c_hl["cart_row"]["brand_id"], b_basic["id"])

        # Reject invalid / other-item highlighted_brand_id
        bad = self.store.upsert_item(
            {"id": item["id"], "highlighted_brand_id": "GBRD_9999"}
        )
        self.assertFalse(bad["ok"])

        # Deleting highlighted brand clears highlighted_brand_id on owning item
        del_res = self.store.delete_brand(b_basic["id"])
        self.assertTrue(del_res["ok"])
        fresh_item = self.store.find("grocery_items", item["id"])
        self.assertIsNotNone(fresh_item)
        self.assertEqual(fresh_item["highlighted_brand_id"], "")

    def test_icon_ids_inventory_in_state(self) -> None:
        self.assertEqual(self.store.state()["icon_ids"], [])
        icon_dir = Path(self.tmp.name) / "attachments" / "grocery-icons"
        icon_dir.mkdir(parents=True, exist_ok=True)
        (icon_dir / "GROC_0002.png").write_bytes(b"png2")
        (icon_dir / "GROC_0001.PNG").write_bytes(b"png1")
        (icon_dir / "README.txt").write_text("ignore", encoding="utf-8")
        st = self.store.state()
        self.assertEqual(st["icon_ids"], ["GROC_0001", "GROC_0002"])
        (icon_dir / "GROC_0003.png").write_bytes(b"png3")
        # Force mtime bump or verify refresh works cleanly
        st2 = self.store.state()
        self.assertIn("GROC_0001", st2["icon_ids"])
        self.assertIn("GROC_0002", st2["icon_ids"])
        self.assertIn("GROC_0003", st2["icon_ids"])

    def test_brand_seal_toggle_and_brand_image_lifecycle(self) -> None:
        item_res = self.store.upsert_item(
            {
                "store": "mercado_livre",
                "recurrence": "quarterly",
                "name": "Vitamin C serum",
                "category": "skincare",
            }
        )
        self.assertTrue(item_res["ok"])
        item = item_res["item"]
        self.assertEqual(item["show_brand_seal"], "0")

        b1 = self.store.upsert_brand(
            {"item_id": item["id"], "brand": "Principia", "variant": "VC-10"}
        )["brand"]
        b2 = self.store.upsert_brand(
            {"item_id": item["id"], "brand": "La Roche-Posay", "variant": "C10"}
        )["brand"]

        # Toggle on
        toggled_on = self.store.upsert_item(
            {"id": item["id"], "show_brand_seal": True}
        )
        self.assertTrue(toggled_on["ok"])
        self.assertEqual(toggled_on["item"]["show_brand_seal"], "1")

        # Partial update without show_brand_seal preserves "1"
        patched = self.store.upsert_item({"id": item["id"], "notes": "AM routine"})
        self.assertTrue(patched["ok"])
        self.assertEqual(patched["item"]["show_brand_seal"], "1")

        # Save brand images and verify state inventory
        self.assertEqual(self.store.state()["brand_image_ids"], [])
        self.store.save_brand_image_bytes(b1["id"], b"\x89PNG\r\n\x1a\nBRAND1")
        self.store.save_brand_image_bytes(b2["id"], b"\x89PNG\r\n\x1a\nBRAND2")
        st = self.store.state()
        self.assertIn(b1["id"], st["brand_image_ids"])
        self.assertIn(b2["id"], st["brand_image_ids"])
        self.assertNotEqual(st["brand_image_version"], "0")

        # Deleting one brand removes its image file and updates state
        del_b1 = self.store.delete_brand(b1["id"])
        self.assertTrue(del_b1["ok"])
        self.assertNotIn(b1["id"], del_b1["state"]["brand_image_ids"])
        self.assertIn(b2["id"], del_b1["state"]["brand_image_ids"])

        # Toggle off
        toggled_off = self.store.upsert_item(
            {"id": item["id"], "show_brand_seal": "0"}
        )
        self.assertTrue(toggled_off["ok"])
        self.assertEqual(toggled_off["item"]["show_brand_seal"], "0")

        # Deleting owning item cleans up remaining brand image files
        del_item = self.store.delete_item(item["id"])
        self.assertTrue(del_item["ok"])
        self.assertNotIn(b2["id"], del_item["state"]["brand_image_ids"])
        self.assertFalse(
            (self.store.brand_images_dir() / f"{b2['id']}.png").exists()
        )

    def test_supermarket_crud_sorting_and_logo_inventory(self) -> None:
        s1 = self.store.upsert_supermarket(
            {
                "name": "São Vicente",
                "branch": "Nova Odessa",
                "min_order": "R$ 40,00",
                "delivery_fee": "4,50",
                "ifood_club": False,
                "delivery_note": "4,50 · 36-46m",
                "cheap_score": "72",
                "cheap_reason": "Shelf 15 · Bulk 16 · Deliv 20 · Min 21",
            }
        )
        self.assertTrue(s1["ok"])
        s2 = self.store.upsert_supermarket(
            {
                "name": "Assaí Atacadista",
                "branch": "Sumaré",
                "min_order": "70.00",
                "free_delivery_min": "R$ 150,00",
                "delivery_fee": "12,49",
                "ifood_club": "1",
                "delivery_note": "Grátis ≥ 150",
                "cheap_score": "90",
                "cheap_reason": "Shelf 25 · Bulk 25 · Deliv 23 · Min 17",
            }
        )
        self.assertTrue(s2["ok"])
        s3 = self.store.upsert_supermarket(
            {
                "name": "Pague Menos",
                "branch": "Nova Odessa",
                "min_order": "60,00",
                "free_delivery_min": "0",
                "ifood_club": "0",
                "cheap_score": "84",
            }
        )
        self.assertTrue(s3["ok"])

        ordered = self.store.state()["supermarkets"]
        self.assertEqual(
            [r["name"] for r in ordered],
            ["Assaí Atacadista", "Pague Menos", "São Vicente"],
        )
        self.assertEqual(ordered[0]["ifood_club"], "1")
        self.assertEqual(ordered[0]["delivery_fee"], "0.00")
        self.assertEqual(ordered[0]["favorite"], "0")
        self.assertEqual(ordered[0]["min_order"], "70.00")
        self.assertEqual(ordered[0]["free_delivery_min"], "150.00")
        self.assertEqual(ordered[1]["free_delivery_min"], "0.00")
        self.assertEqual(ordered[2]["min_order"], "40.00")
        self.assertEqual(ordered[2]["free_delivery_min"], "")
        self.assertEqual(ordered[2]["delivery_fee"], "4.50")

        # Pin lower-scoring São Vicente as favorite: rises above all non-favorites
        pin1 = self.store.upsert_supermarket(
            {"id": s1["supermarket"]["id"], "favorite": True}
        )
        self.assertTrue(pin1["ok"])
        self.assertEqual(pin1["supermarket"]["favorite"], "1")
        self.assertEqual(
            [r["name"] for r in pin1["state"]["supermarkets"]],
            ["São Vicente", "Assaí Atacadista", "Pague Menos"],
        )

        # Pin Pague Menos too: both favorites sit at top ordered cheapest-first (Pague Menos 84 > São Vicente 72)
        pin2 = self.store.upsert_supermarket(
            {"id": s3["supermarket"]["id"], "favorite": "1"}
        )
        self.assertTrue(pin2["ok"])
        self.assertEqual(
            [r["name"] for r in pin2["state"]["supermarkets"]],
            ["Pague Menos", "São Vicente", "Assaí Atacadista"],
        )

        # Partial update preserves favorite == "1", and unpinning restores normal cheapest-first order
        keep_pin = self.store.upsert_supermarket(
            {"id": s1["supermarket"]["id"], "min_order": "35,00"}
        )
        self.assertTrue(keep_pin["ok"])
        self.assertEqual(keep_pin["supermarket"]["favorite"], "1")
        self.store.upsert_supermarket({"id": s1["supermarket"]["id"], "favorite": False})
        self.store.upsert_supermarket({"id": s3["supermarket"]["id"], "favorite": "0"})
        self.assertEqual(
            [r["name"] for r in self.store.state()["supermarkets"]],
            ["Assaí Atacadista", "Pague Menos", "São Vicente"],
        )

        # Restore São Vicente min_order back to 40.00 before subsequent assertions
        self.store.upsert_supermarket({"id": s1["supermarket"]["id"], "min_order": "40.00"})

        # Partial update preserves free_delivery_min and delivery_fee and re-orders when score changes
        upd = self.store.upsert_supermarket(
            {"id": s2["supermarket"]["id"], "cheap_score": "92"}
        )
        self.assertTrue(upd["ok"])
        self.assertEqual(upd["supermarket"]["free_delivery_min"], "150.00")
        upd_cleared = self.store.upsert_supermarket(
            {"id": s2["supermarket"]["id"], "free_delivery_min": ""}
        )
        self.assertTrue(upd_cleared["ok"])
        self.assertEqual(upd_cleared["supermarket"]["free_delivery_min"], "")

        # Partial update on São Vicente preserves delivery_fee
        upd2 = self.store.upsert_supermarket(
            {"id": s1["supermarket"]["id"], "cheap_score": "95", "min_order": "35,00"}
        )
        self.assertTrue(upd2["ok"])
        self.assertEqual(upd2["supermarket"]["branch"], "Nova Odessa")
        self.assertEqual(upd2["supermarket"]["min_order"], "35.00")
        self.assertEqual(upd2["supermarket"]["delivery_fee"], "4.50")
        self.assertEqual(upd2["state"]["supermarkets"][0]["name"], "São Vicente")

        # Updating a non-club supermarket to ifood_club=True automatically zeros its delivery_fee
        club_on = self.store.upsert_supermarket(
            {"id": s1["supermarket"]["id"], "ifood_club": True, "delivery_fee": "9,90"}
        )
        self.assertTrue(club_on["ok"])
        self.assertEqual(club_on["supermarket"]["ifood_club"], "1")
        self.assertEqual(club_on["supermarket"]["delivery_fee"], "0.00")
        # Restore s1 back before next assertions
        self.store.upsert_supermarket(
            {"id": s1["supermarket"]["id"], "ifood_club": False, "delivery_fee": "4.50"}
        )

        # Save logo bytes and check snapshot + delete cleanup
        sid = s1["supermarket"]["id"]
        self.store.save_supermarket_logo_bytes(sid, b"\x89PNG\r\n\x1a\nFAKELG")
        self.assertIn(sid, self.store.state()["supermarket_logo_ids"])
        snap = self.store.supermarket_logos_dir() / "_catalog.json"
        self.assertTrue(snap.is_file())
        snap_data = json.loads(snap.read_text(encoding="utf-8"))
        self.assertTrue(all("favorite" in row for row in snap_data.get("supermarkets", [])))

        deleted = self.store.delete_supermarket(sid)
        self.assertTrue(deleted["ok"])
        self.assertEqual(len(deleted["state"]["supermarkets"]), 2)
        self.assertNotIn(sid, deleted["state"]["supermarket_logo_ids"])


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

    def test_brand_only_delta_pack_with_quoted_health_note(self) -> None:
        self.store.upsert_item(
            {
                "store": "mercado_livre",
                "recurrence": "bimonthly",
                "name": "Paper towels & napkins",
                "notes": "Bulk",
            }
        )
        pack_file = Path(self.tmp.name) / "GROCERY_PACK.txt"
        pack_file.write_text(
            "===PREVIEW===\n"
            "0 item(s) · 1 brand(s) · Added Elite Professional (Softys) 28g 20x200m (6 rolls) under Paper towels & napkins\n"
            "===END_PREVIEW===\n\n"
            "===FILE: GROCERY_BRANDS.csv===\n"
            "action,store,item_name,brand,variant,price,unit_size,search_query,health_note\n"
            'upsert,mercado_livre,Paper towels & napkins,Elite Professional,Bobina 20x200m 28g Ref 7235 Cx 6,149.59,6 rolos,papel toalha bobina Elite 7235 200m 6 rolos,"100% celulose virgem, 28g, FSC"\n'
            "===END_FILE===\n",
            encoding="utf-8",
        )
        prev = preview_pack(self.store, pack_path=pack_file)
        self.assertTrue(prev["ok"])
        self.assertEqual(prev["counts"], {"items": 0, "brands": 1})
        self.assertEqual(validate_pack(prev), [])

        res = commit_pack(self.store, prev)
        self.assertTrue(res["ok"])
        self.assertEqual(res["added"], {"items": 0, "brands": 1})
        self.assertEqual(res["errors"], [])
        brands = self.store.state()["brands"]
        self.assertEqual(len(brands), 1)
        self.assertEqual(brands[0]["brand"], "Elite Professional")
        self.assertEqual(brands[0]["health_note"], "100% celulose virgem, 28g, FSC")

    def test_pack_with_health_scoring_and_validation(self) -> None:
        pack_file = Path(self.tmp.name) / "GROCERY_PACK.txt"
        pack_file.write_text(
            "===PREVIEW===\n0 item(s) · 1 brand(s)\n===END_PREVIEW===\n\n"
            "===FILE: GROCERY_ITEMS.csv===\n"
            "action,store,recurrence,name,notes\n"
            "upsert,mercado_livre,monthly,Tahini,100% sesame\n"
            "===END_FILE===\n\n"
            "===FILE: GROCERY_BRANDS.csv===\n"
            "action,store,item_name,brand,variant,price,unit_size,search_query,health_note,health_score,health_domain,health_reason\n"
            'upsert,mercado_livre,Tahini,Istambul,Integral 200g,29.90,200g,tahini integral Istambul 200g,100% gergelim,95,food,"Proc 25 · Sugar 25 · Fats/Add 24 · Nutrients 21 — 100% sesame paste"\n'
            "===END_FILE===\n",
            encoding="utf-8",
        )
        prev = preview_pack(self.store, pack_path=pack_file)
        self.assertTrue(prev["ok"])
        self.assertEqual(validate_pack(prev), [])
        res = commit_pack(self.store, prev)
        self.assertTrue(res["ok"])
        br = self.store.state()["brands"][0]
        self.assertEqual(br["health_score"], "95")
        self.assertEqual(br["health_domain"], "food")
        self.assertIn("100% sesame paste", br["health_reason"])

        bad_pack = Path(self.tmp.name) / "BAD_HEALTH.txt"
        bad_pack.write_text(
            "===FILE: GROCERY_BRANDS.csv===\n"
            "action,store,item_name,brand,variant,price,unit_size,search_query,health_note,health_score,health_domain,health_reason\n"
            "upsert,mercado_livre,Tahini,Foo,200g,10.00,200g,tahini,Note,150,invalid_dom,Bad\n"
            "===END_FILE===\n",
            encoding="utf-8",
        )
        prev_bad = preview_pack(self.store, pack_path=bad_pack)
        errs = validate_pack(prev_bad)
        self.assertTrue(any("health_score" in e for e in errs))
        self.assertTrue(any("health_domain" in e for e in errs))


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
        self.assertIn("groceries-health", health["features"])

        groc = self._req("GET", "/api/groceries")
        self.assertTrue(groc["ok"])
        self.assertIn("health_methodology", groc)
        self.assertEqual(groc["health_methodology"]["max_score"], 100)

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

    def test_supermarket_http_routes(self) -> None:
        import base64

        health = self._req("GET", "/health")
        self.assertIn("groceries-supermarkets", health["features"])

        groc = self._req("GET", "/api/groceries")
        self.assertIn("cheapness_methodology", groc)
        self.assertEqual(groc["cheapness_methodology"]["max_score"], 100)
        self.assertEqual(len(groc["cheapness_methodology"]["pillars"]), 4)

        b64_logo = base64.b64encode(b"\x89PNG\r\n\x1a\nTESTSMKTLOGO").decode("ascii")
        sm1 = self._req(
            "POST",
            "/api/groceries/supermarkets",
            {
                "name": "São Vicente",
                "min_order": "40,00",
                "delivery_fee": "4,50",
                "ifood_club": "0",
                "cheap_score": "72",
                "logo_base64": f"data:image/png;base64,{b64_logo}",
            },
        )
        self.assertTrue(sm1["ok"])
        self.assertEqual(sm1["supermarket"]["delivery_fee"], "4.50")
        sid1 = sm1["supermarket"]["id"]
        self.assertIn(sid1, sm1["state"]["supermarket_logo_ids"])

        sm2 = self._req(
            "POST",
            "/api/groceries/supermarkets",
            {
                "name": "Assaí Atacadista",
                "min_order": "70.00",
                "free_delivery_min": "150,00",
                "ifood_club": True,
                "cheap_score": "90",
            },
        )
        self.assertTrue(sm2["ok"])
        self.assertEqual(sm2["supermarket"]["free_delivery_min"], "150.00")
        listed = self._req("GET", "/api/groceries/supermarkets")
        self.assertTrue(listed["ok"])
        self.assertEqual(
            [s["name"] for s in listed["supermarkets"]],
            ["Assaí Atacadista", "São Vicente"],
        )
        self.assertEqual(listed["supermarkets"][0]["free_delivery_min"], "150.00")

        cleared_logo = self._req(
            "POST",
            "/api/groceries/supermarkets",
            {"id": sid1, "clear_logo": True},
        )
        self.assertTrue(cleared_logo["ok"])
        self.assertNotIn(sid1, cleared_logo["state"]["supermarket_logo_ids"])

        rem = self._req("DELETE", f"/api/groceries/supermarkets/{sid1}")
        self.assertTrue(rem["ok"])
        self.assertEqual(len(rem["state"]["supermarkets"]), 1)

    def test_attachment_icon_http_caching(self) -> None:
        icon_dir = self.data_dir / "attachments" / "grocery-icons"
        icon_dir.mkdir(parents=True, exist_ok=True)
        icon_path = icon_dir / "GROC_0001.png"
        icon_bytes = b"\x89PNG\r\n\x1a\nTESTICON"
        icon_path.write_bytes(icon_bytes)

        url = f"http://127.0.0.1:{self.port}/data/attachments/grocery-icons/GROC_0001.png"
        with urllib.request.urlopen(url, timeout=5) as resp:
            self.assertEqual(resp.status, 200)
            self.assertEqual(resp.read(), icon_bytes)
            etag = resp.headers.get("ETag")
            cache_ctrl = resp.headers.get("Cache-Control")
            self.assertTrue(etag)
            self.assertIn("max-age=86400", cache_ctrl or "")

        req2 = urllib.request.Request(url, headers={"If-None-Match": etag})
        with self.assertRaises(urllib.error.HTTPError) as ctx:
            urllib.request.urlopen(req2, timeout=5)
        self.assertEqual(ctx.exception.code, 304)
        self.assertEqual(ctx.exception.headers.get("ETag"), etag)
        ctx.exception.close()

    def test_brand_image_http_routes(self) -> None:
        item_res = self._req(
            "POST",
            "/api/groceries/items",
            {
                "store": "mercado_livre",
                "recurrence": "quarterly",
                "name": "Produce bags 40x60",
                "show_brand_seal": "1",
            },
        )
        self.assertTrue(item_res["ok"])
        iid = item_res["item"]["id"]
        self.assertEqual(item_res["item"]["show_brand_seal"], "1")

        fake_png = b"\x89PNG\r\n\x1a\nBRANDHTTP"
        b64 = "data:image/png;base64," + base64.b64encode(fake_png).decode("ascii")
        b_res = self._req(
            "POST",
            "/api/groceries/brands",
            {
                "item_id": iid,
                "brand": "Bobina Picotada",
                "variant": "40x60cm",
                "image_base64": b64,
            },
        )
        self.assertTrue(b_res["ok"])
        bid = b_res["brand"]["id"]
        self.assertIn(bid, b_res["state"]["brand_image_ids"])

        url = f"http://127.0.0.1:{self.port}/data/attachments/grocery-brand-images/{bid}.png"
        with urllib.request.urlopen(url, timeout=5) as resp:
            self.assertEqual(resp.status, 200)
            self.assertEqual(resp.read(), fake_png)

        fake_png2 = b"\x89PNG\r\n\x1a\nBRANDHTTP2"
        b64_2 = base64.b64encode(fake_png2).decode("ascii")
        upd_img = self._req(
            "POST",
            f"/api/groceries/brands/{bid}/image",
            {"image_base64": b64_2},
        )
        self.assertTrue(upd_img["ok"])
        with urllib.request.urlopen(url, timeout=5) as resp:
            self.assertEqual(resp.status, 200)
            self.assertEqual(resp.read(), fake_png2)

        cleared = self._req(
            "POST",
            "/api/groceries/brands",
            {"id": bid, "clear_image": True},
        )
        self.assertTrue(cleared["ok"])
        self.assertNotIn(bid, cleared["state"]["brand_image_ids"])

        # Missing brand returns 404 on /image route
        with self.assertRaises(urllib.error.HTTPError) as ctx:
            self._req(
                "POST",
                "/api/groceries/brands/GBRD_9999/image",
                {"clear_image": True},
            )
        self.assertEqual(ctx.exception.code, 404)
        ctx.exception.close()


class GroceryPromptTests(unittest.TestCase):
    def test_clipboard_prompt_includes_schema_guards_and_examples(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            gstore = GroceryStore(Path(tmp))
            text = build_groceries_clipboard(SCRIPTS_ROOT, gstore)
        self.assertTrue(text.startswith("DATA OUTPUT CONTRACT"))
        self.assertIn("GROC_xxxx", text)
        self.assertIn("item_name", text)
        self.assertIn("mercado_livre", text)
        self.assertIn("Example A", text)
        self.assertIn("Example B", text)
        self.assertIn("Pre-send self-check", text)

    def test_clipboard_prompt_syncs_full_health_scoring_methodology(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            gstore = GroceryStore(Path(tmp))
            text = build_groceries_clipboard(SCRIPTS_ROOT, gstore)

        for domain_key in GROCERY_HEALTH_METHODOLOGY["domains"]:
            self.assertIn(domain_key, text)
        for tier in GROCERY_HEALTH_METHODOLOGY["grades"]:
            self.assertIn(f"{tier['min']}–{tier['max']}", text)
        for tag in (
            "Proc",
            "Sugar",
            "Fats/Add",
            "Nutrients",
            "Form",
            "Purity",
            "Carrier",
            "Evidence",
            "Safety",
            "Gentle",
            "Efficacy",
            "Exposure",
            "Tox",
            "Material",
            "Impact",
            "Env/Sec",
        ):
            self.assertIn(tag, text)
        self.assertIn("P1 + P2 + P3 + P4", text)
        # Scored examples A and B
        self.assertIn("86,household_pet,", text)
        self.assertIn("95,food,", text)


class SeededGroceriesIntegrityTest(unittest.TestCase):
    def test_seeded_catalog_is_valid_and_cart_starts_empty(self) -> None:
        real_data = SCRIPTS_ROOT / "tasks" / "data"
        gstore = GroceryStore(real_data)
        st = gstore.state()
        self.assertGreaterEqual(len(st["items"]), 50)
        self.assertGreaterEqual(len(st["brands"]), 80)
        for c in st["cart"]:
            self.assertIn(c["store"], GROCERY_STORES)
            self.assertTrue(c["item_name"].strip())
        item_ids = {i["id"] for i in st["items"]}
        scored_per_item = {iid: 0 for iid in item_ids}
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
            self.assertRegex(br["health_score"], r"^\d+$", f"{br['id']} missing integer health_score")
            score_val = int(br["health_score"])
            self.assertGreaterEqual(score_val, 0)
            self.assertLessEqual(score_val, 100)
            self.assertIn(br["health_domain"], GROCERY_HEALTH_DOMAINS, f"{br['id']} invalid domain")
            self.assertTrue(br["health_reason"].strip(), f"{br['id']} missing health_reason")
            scored_per_item[br["item_id"]] += 1
        for iid, cnt in scored_per_item.items():
            self.assertGreaterEqual(cnt, 1, f"Item {iid} has no scored brand")

    def test_seeded_supermarkets_and_logos_are_valid(self) -> None:
        import re

        real_data = SCRIPTS_ROOT / "tasks" / "data"
        gstore = GroceryStore(real_data)
        st = gstore.state()
        smkts = st["supermarkets"]
        self.assertEqual(len(smkts), 22)
        logo_ids = set(st["supermarket_logo_ids"])
        prev_fav: bool | None = None
        prev_score = 101
        scores_by_name: dict[str, int] = {}
        for sm in smkts:
            self.assertRegex(sm["id"], r"^SMKT_\d{4}$")
            self.assertIn(sm["id"], logo_ids, f"Missing logo PNG for {sm['id']} ({sm['name']})")
            self.assertRegex(sm["min_order"], r"^\d+\.\d{2}$")
            self.assertIn(sm["ifood_club"], {"0", "1"})
            is_fav = sm.get("favorite") == "1"
            if prev_fav is False:
                self.assertFalse(is_fav, "Favorites must precede non-favorite supermarkets")
            if prev_fav is not None and prev_fav != is_fav:
                prev_score = 101
            prev_fav = is_fav
            sc = int(sm["cheap_score"])
            self.assertGreaterEqual(sc, 0)
            self.assertLessEqual(sc, 100)
            self.assertLessEqual(sc, prev_score, "Supermarkets must be ordered cheapest-first")
            prev_score = sc
            pillars = [int(x) for x in re.findall(r"(?:Shelf|Bulk|Deliv|Min)\s+(\d+)", sm["cheap_reason"])]
            self.assertEqual(len(pillars), 4, f"Expected 4 pillars in {sm['name']}")
            self.assertEqual(sum(pillars), sc, f"Pillar sum mismatch for {sm['name']}")
            scores_by_name[sm["name"]] = sc
        self.assertEqual(GROCERY_CHEAPNESS_METHODOLOGY["max_score"], 100)
        self.assertGreater(scores_by_name["Assaí Atacadista"], scores_by_name["São Vicente"])
        by_name = {s["name"]: s for s in smkts}
        self.assertEqual(by_name["Assaí Atacadista"]["ifood_club"], "1")
        self.assertEqual(by_name["Assaí Atacadista"]["min_order"], "150.00")
        self.assertEqual(by_name["Assaí Atacadista"]["free_delivery_min"], "150.00")
        self.assertEqual(by_name["Pague Menos"]["min_order"], "60.00")
        self.assertEqual(by_name["Pague Menos"]["free_delivery_min"], "60.00")
        self.assertEqual(by_name["Oba Hortifruti"]["min_order"], "60.00")
        self.assertEqual(by_name["Oba Hortifruti"]["free_delivery_min"], "100.00")
        self.assertEqual(by_name["São Vicente"]["free_delivery_min"], "40.00")
        self.assertEqual(by_name["São Vicente"]["delivery_fee"], "4.50")
        self.assertEqual(by_name["Atacadão"]["delivery_fee"], "12.49")
        self.assertEqual(by_name["Savegnago"]["delivery_fee"], "14.99")
        self.assertEqual(by_name["Comercial Esperança"]["delivery_fee"], "16.99")
        self.assertEqual(by_name["Oxxo Express"]["delivery_fee"], "")


if __name__ == "__main__":
    unittest.main()
