"""CSV store for the Tasks Groceries view (items / brands / cart)."""

from __future__ import annotations

import re
import unicodedata
from pathlib import Path
from typing import Any

from task_store import (
    TASK_STORE_CACHE,
    next_id,
    next_sort,
    now_stamp,
    read_csv,
    write_csv,
)

GROCERY_STORES = ("mercado_livre", "grocery_store")
GROCERY_STORE_LABELS = {
    "mercado_livre": "Mercado Livre",
    "grocery_store": "Grocery Store",
}

GROCERY_RECURRENCES = (
    "weekly",
    "biweekly",
    "monthly",
    "bimonthly",
    "quarterly",
    "biannual",
    "yearly",
)
GROCERY_RECURRENCE_LABELS = {
    "weekly": "Weekly",
    "biweekly": "Every 2 weeks",
    "monthly": "Monthly",
    "bimonthly": "Every 2 months",
    "quarterly": "Quarterly",
    "biannual": "Every 6 months",
    "yearly": "Yearly",
}

GROCERY_HEADERS = {
    "grocery_items": [
        "id",
        "store",
        "recurrence",
        "name",
        "notes",
        "sort_order",
        "active",
        "created_at",
    ],
    "grocery_brands": [
        "id",
        "item_id",
        "brand",
        "variant",
        "price",
        "unit_size",
        "search_query",
        "health_note",
        "sort_order",
        "active",
    ],
    "grocery_cart": [
        "id",
        "store",
        "item_id",
        "brand_id",
        "item_name",
        "brand_label",
        "price",
        "search_query",
        "qty",
        "copied",
        "added_at",
    ],
}

_STORE_ALIASES = {
    "mercado_livre": "mercado_livre",
    "mercado livre": "mercado_livre",
    "mercado libre": "mercado_livre",
    "mercadolivre": "mercado_livre",
    "mercadolibre": "mercado_livre",
    "ml": "mercado_livre",
    "grocery_store": "grocery_store",
    "grocery store": "grocery_store",
    "grocery": "grocery_store",
    "supermarket": "grocery_store",
    "supermercado": "grocery_store",
    "mercado": "grocery_store",
}

_RECURRENCE_ALIASES = {
    "weekly": "weekly",
    "semanal": "weekly",
    "every week": "weekly",
    "biweekly": "biweekly",
    "every_2w": "biweekly",
    "every 2 weeks": "biweekly",
    "2w": "biweekly",
    "quinzenal": "biweekly",
    "monthly": "monthly",
    "mensal": "monthly",
    "every month": "monthly",
    "bimonthly": "bimonthly",
    "every_2m": "bimonthly",
    "every 2 months": "bimonthly",
    "2m": "bimonthly",
    "bimestral": "bimonthly",
    "quarterly": "quarterly",
    "trimestral": "quarterly",
    "every 3 months": "quarterly",
    "biannual": "biannual",
    "every_6m": "biannual",
    "every 6 months": "biannual",
    "bi-yearly": "biannual",
    "biyearly": "biannual",
    "semestral": "biannual",
    "yearly": "yearly",
    "annual": "yearly",
    "anual": "yearly",
    "every year": "yearly",
}


def normalize_store(raw: str) -> str:
    key = " ".join((raw or "").strip().lower().replace("-", "_").split())
    if key in _STORE_ALIASES:
        return _STORE_ALIASES[key]
    compact = key.replace("_", " ")
    return _STORE_ALIASES.get(compact, "")


def normalize_recurrence(raw: str) -> str:
    key = " ".join((raw or "").strip().lower().split())
    return _RECURRENCE_ALIASES.get(key, "")


def normalize_price(raw: Any) -> str:
    if raw is None:
        return ""
    if isinstance(raw, (int, float)):
        val = float(raw)
        if val < 0:
            raise ValueError("price cannot be negative")
        return f"{val:.2f}"
    text = str(raw).strip()
    if not text or text in {"-", "—", "N/A", "n/a"}:
        return ""
    cleaned = re.sub(r"(?i)r\$", "", text).strip().replace(" ", "")
    if not cleaned:
        return ""
    if "," in cleaned and "." in cleaned:
        # Assume Brazilian format 1.234,50 when comma follows dot; else US 1,234.50
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        cleaned = cleaned.replace(",", ".")
    elif cleaned.count(".") > 1:
        raise ValueError(f"invalid price: {raw}")
    try:
        val = float(cleaned)
    except ValueError as exc:
        raise ValueError(f"invalid price: {raw}") from exc
    if val < 0:
        raise ValueError("price cannot be negative")
    return f"{val:.2f}"


_GENERIC_BRAND_LABELS = {
    "granel",
    "hortifruti",
    "importada",
    "importado",
    "generico",
    "sem marca",
    "refil pet",
    "tira-pelo",
    "tira pelo",
    "liquido",
    "preto",
    "sem fragrancia",
    "bucha vegetal",
    "bobina picotada",
    "sal rosa",
    "caixa 400 folhas",
    "kit 10un",
    "compativel havaianas",
}


def _strip_diacritics(text: str) -> str:
    return unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode("ascii")


def _searchable_brand(brand: str) -> str:
    raw = " ".join((brand or "").split())
    if not raw:
        return ""
    primary = raw.split("/", 1)[0].strip()
    cleaned = re.sub(r"\s*\([^)]*\)", "", primary).strip()
    low = " ".join(re.sub(r"[^a-z0-9]+", " ", _strip_diacritics(cleaned).lower()).split())
    if not low or low in _GENERIC_BRAND_LABELS or low.startswith(("kit ", "compativel ")):
        return ""
    return cleaned


def _brand_in_query(query: str, brand_term: str) -> bool:
    q_low = _strip_diacritics(query or "").lower()
    b_low = _strip_diacritics(brand_term or "").lower()
    norm_q = " ".join(re.sub(r"[^a-z0-9]+", " ", q_low).split())
    norm_b = " ".join(re.sub(r"[^a-z0-9]+", " ", b_low).split())
    if norm_b and re.search(rf"(?<!\w){re.escape(norm_b)}(?!\w)", norm_q):
        return True
    comp_q = re.sub(r"[^a-z0-9]+", "", q_low)
    comp_b = re.sub(r"[^a-z0-9]+", "", b_low)
    if len(comp_b) >= 3 and comp_b in comp_q:
        return True
    if "&" in b_low or "+" in b_low:
        head_raw = re.split(r"[&+]", b_low, maxsplit=1)[0]
        head = " ".join(re.sub(r"[^a-z0-9]+", " ", head_raw).split())
        if len(head) >= 3 and re.search(rf"(?<!\w){re.escape(head)}(?!\w)", norm_q):
            return True
    first_tok = norm_b.split(" ", 1)[0] if norm_b else ""
    if len(first_tok) >= 2 and any(ch.isdigit() for ch in first_tok):
        if re.search(rf"(?<!\w){re.escape(first_tok)}(?!\w)", norm_q):
            return True
    return False


def build_search_query(
    item_name: str, brand: str = "", variant: str = "", explicit: str = ""
) -> str:
    exp = " ".join((explicit or "").split())
    if exp:
        bterm = _searchable_brand(brand)
        if bterm and not _brand_in_query(exp, bterm):
            return f"{exp} {bterm}"
        return exp
    parts = [p for p in (" ".join((item_name or "").split()), " ".join((brand or "").split()), " ".join((variant or "").split())) if p]
    return " ".join(parts)


def _brand_label(brand: str, variant: str = "", unit_size: str = "") -> str:
    parts = [p for p in ((brand or "").strip(), (variant or "").strip(), (unit_size or "").strip()) if p]
    return " · ".join(parts)


def _sort_key_row(row: dict[str, str]) -> tuple[int, str]:
    try:
        so = int(row.get("sort_order") or 0)
    except ValueError:
        so = 0
    return (so, (row.get("id") or ""))


class GroceryStore:
    def __init__(self, data_dir: Path):
        self.data_dir = Path(data_dir)
        self._row_cache: dict[str, list[dict[str, str]]] = {}
        self._by_id: dict[str, dict[str, dict[str, str]]] = {}
        self._mtime: dict[str, float] = {}
        self.ensure_files()

    def path(self, kind: str) -> Path:
        return self.data_dir / f"{kind}.csv"

    def ensure_files(self) -> None:
        self.data_dir.mkdir(parents=True, exist_ok=True)
        for kind, headers in GROCERY_HEADERS.items():
            p = self.path(kind)
            if not p.exists():
                write_csv(p, headers, [])

    def _remember(self, kind: str, rows: list[dict[str, str]]) -> None:
        self._row_cache[kind] = rows
        self._by_id[kind] = {
            str(r.get("id") or ""): r for r in rows if str(r.get("id") or "")
        }

    def load(self, kind: str) -> list[dict[str, str]]:
        path = self.path(kind)
        if not path.exists():
            write_csv(path, GROCERY_HEADERS[kind], [])
        if not TASK_STORE_CACHE:
            return read_csv(path)
        try:
            mt = path.stat().st_mtime if path.exists() else -1.0
        except OSError:
            mt = -1.0
        cached = self._row_cache.get(kind)
        if cached is not None and self._mtime.get(kind) == mt:
            return [dict(r) for r in cached]
        rows = read_csv(path)
        self._remember(kind, rows)
        self._mtime[kind] = mt
        return [dict(r) for r in rows]

    def save(self, kind: str, rows: list[dict[str, Any]]) -> None:
        headers = GROCERY_HEADERS[kind]
        path = self.path(kind)
        write_csv(path, headers, rows)
        copied = [{h: str(r.get(h, "") or "") for h in headers} for r in rows]
        if TASK_STORE_CACHE:
            self._remember(kind, copied)
            try:
                self._mtime[kind] = path.stat().st_mtime
            except OSError:
                self._mtime[kind] = 0.0

    def find(self, kind: str, rid: str) -> dict[str, str] | None:
        self.load(kind)
        hit = self._by_id.get(kind, {}).get(rid)
        return dict(hit) if hit else None

    def state(self) -> dict[str, Any]:
        items = [
            r
            for r in self.load("grocery_items")
            if (r.get("active") or "1") != "0"
        ]
        brands = [
            r
            for r in self.load("grocery_brands")
            if (r.get("active") or "1") != "0"
        ]
        cart = self.load("grocery_cart")
        items.sort(key=_sort_key_row)
        brands.sort(key=_sort_key_row)
        return {
            "items": items,
            "brands": brands,
            "cart": cart,
            "stores": dict(GROCERY_STORE_LABELS),
            "recurrences": [
                {"key": k, "label": GROCERY_RECURRENCE_LABELS[k]}
                for k in GROCERY_RECURRENCES
            ],
        }

    def upsert_item(self, payload: dict[str, Any]) -> dict[str, Any]:
        rows = self.load("grocery_items")
        rid = (payload.get("id") or "").strip()
        existing = next((r for r in rows if r.get("id") == rid), None) if rid else None

        if rid and not existing:
            return {"ok": False, "error": "item not found"}

        raw_store = payload.get("store") if "store" in payload else (existing.get("store") if existing else "")
        store = normalize_store(str(raw_store or ""))
        if not store:
            return {"ok": False, "error": "invalid store"}

        raw_rec = payload.get("recurrence") if "recurrence" in payload else (existing.get("recurrence") if existing else "monthly")
        rec = normalize_recurrence(str(raw_rec or ""))
        if not rec:
            return {"ok": False, "error": "invalid recurrence"}

        raw_name = payload.get("name") if "name" in payload else (existing.get("name") if existing else "")
        name = " ".join(str(raw_name or "").split())
        if not name:
            return {"ok": False, "error": "name required"}

        notes = str(payload.get("notes") if "notes" in payload else (existing.get("notes") if existing else "") or "").strip()
        active = str(payload.get("active") if "active" in payload else (existing.get("active") if existing else "1") or "1").strip()

        if existing:
            updated = {
                **existing,
                "store": store,
                "recurrence": rec,
                "name": name,
                "notes": notes,
                "active": active,
            }
            out = [updated if r.get("id") == rid else r for r in rows]
            self.save("grocery_items", out)
            item_row = updated
            self._sync_cart_for_item(item_row)
        else:
            item_row = {
                "id": next_id("GROC_", rows),
                "store": store,
                "recurrence": rec,
                "name": name,
                "notes": notes,
                "sort_order": next_sort(rows),
                "active": active,
                "created_at": now_stamp(),
            }
            rows.append(item_row)
            self.save("grocery_items", rows)

        initial_brands = payload.get("brands")
        if isinstance(initial_brands, list):
            for b in initial_brands:
                if not isinstance(b, dict):
                    continue
                b_name = " ".join(str(b.get("brand") or "").split())
                if not b_name:
                    continue
                b_payload = dict(b)
                b_payload["item_id"] = item_row["id"]
                res = self.upsert_brand(b_payload)
                if not res.get("ok"):
                    return res

        return {"ok": True, "item": item_row, "state": self.state()}

    def _sync_cart_for_item(self, item_row: dict[str, str]) -> None:
        cart = self.load("grocery_cart")
        changed = False
        brands_by_id = {b.get("id") or "": b for b in self.load("grocery_brands")}
        for c in cart:
            if c.get("item_id") != item_row.get("id"):
                continue
            if c.get("store") != item_row["store"] or c.get("item_name") != item_row["name"]:
                c["store"] = item_row["store"]
                c["item_name"] = item_row["name"]
                b = brands_by_id.get(c.get("brand_id") or "")
                if not b or not (c.get("search_query") or "").strip():
                    c["search_query"] = build_search_query(
                        item_row["name"],
                        b.get("brand", "") if b else "",
                        b.get("variant", "") if b else "",
                        b.get("search_query", "") if b else "",
                    )
                changed = True
        if changed:
            self.save("grocery_cart", cart)

    def delete_item(self, item_id: str) -> dict[str, Any]:
        iid = (item_id or "").strip()
        items = self.load("grocery_items")
        kept_items = [r for r in items if r.get("id") != iid]
        if len(kept_items) == len(items):
            return {"ok": False, "error": "item not found"}
        self.save("grocery_items", kept_items)

        brands = [r for r in self.load("grocery_brands") if r.get("item_id") != iid]
        self.save("grocery_brands", brands)

        cart = [r for r in self.load("grocery_cart") if r.get("item_id") != iid]
        self.save("grocery_cart", cart)
        return {"ok": True, "deleted": iid, "state": self.state()}

    def upsert_brand(self, payload: dict[str, Any]) -> dict[str, Any]:
        rows = self.load("grocery_brands")
        rid = (payload.get("id") or "").strip()
        existing = next((r for r in rows if r.get("id") == rid), None) if rid else None

        if rid and not existing:
            return {"ok": False, "error": "brand not found"}

        item_id = (payload.get("item_id") or (existing.get("item_id") if existing else "") or "").strip()
        item = self.find("grocery_items", item_id) if item_id else None
        if not item:
            return {"ok": False, "error": "item not found"}

        raw_brand = payload.get("brand") if "brand" in payload else (existing.get("brand") if existing else "")
        brand = " ".join(str(raw_brand or "").split())
        if not brand:
            return {"ok": False, "error": "brand required"}

        variant = " ".join(str(payload.get("variant") if "variant" in payload else (existing.get("variant") if existing else "") or "").split())
        unit_size = " ".join(str(payload.get("unit_size") if "unit_size" in payload else (existing.get("unit_size") if existing else "") or "").split())
        health_note = str(payload.get("health_note") if "health_note" in payload else (existing.get("health_note") if existing else "") or "").strip()
        active = str(payload.get("active") if "active" in payload else (existing.get("active") if existing else "1") or "1").strip()

        raw_price = payload.get("price") if "price" in payload else (existing.get("price") if existing else "")
        try:
            price = normalize_price(raw_price)
        except ValueError as exc:
            return {"ok": False, "error": str(exc)}

        if "search_query" in payload:
            explicit_sq = str(payload.get("search_query") or "").strip()
        elif existing:
            # Rebuild automatically only if old query matched the old auto-generated query
            old_auto = build_search_query(item.get("name", ""), existing.get("brand", ""), existing.get("variant", ""))
            cur_sq = (existing.get("search_query") or "").strip()
            explicit_sq = "" if (not cur_sq or cur_sq == old_auto) else cur_sq
        else:
            explicit_sq = ""
        search_query = build_search_query(item.get("name", ""), brand, variant, explicit_sq)

        if existing:
            updated = {
                **existing,
                "item_id": item_id,
                "brand": brand,
                "variant": variant,
                "price": price,
                "unit_size": unit_size,
                "search_query": search_query,
                "health_note": health_note,
                "active": active,
            }
            out = [updated if r.get("id") == rid else r for r in rows]
            self.save("grocery_brands", out)
            brand_row = updated
        else:
            brand_row = {
                "id": next_id("GBRD_", rows),
                "item_id": item_id,
                "brand": brand,
                "variant": variant,
                "price": price,
                "unit_size": unit_size,
                "search_query": search_query,
                "health_note": health_note,
                "sort_order": next_sort(rows),
                "active": active,
            }
            rows.append(brand_row)
            self.save("grocery_brands", rows)

        self._sync_cart_for_brand(item, brand_row)
        return {"ok": True, "brand": brand_row, "state": self.state()}

    def _sync_cart_for_brand(self, item_row: dict[str, str], brand_row: dict[str, str]) -> None:
        cart = self.load("grocery_cart")
        changed = False
        label = _brand_label(
            brand_row.get("brand", ""),
            brand_row.get("variant", ""),
            brand_row.get("unit_size", ""),
        )
        for c in cart:
            if c.get("brand_id") != brand_row.get("id"):
                continue
            c["item_name"] = item_row.get("name", c.get("item_name", ""))
            c["store"] = item_row.get("store", c.get("store", ""))
            c["brand_label"] = label
            c["price"] = brand_row.get("price", "")
            c["search_query"] = brand_row.get("search_query", "")
            changed = True
        if changed:
            self.save("grocery_cart", cart)

    def delete_brand(self, brand_id: str) -> dict[str, Any]:
        bid = (brand_id or "").strip()
        brands = self.load("grocery_brands")
        kept = [r for r in brands if r.get("id") != bid]
        if len(kept) == len(brands):
            return {"ok": False, "error": "brand not found"}
        self.save("grocery_brands", kept)

        cart = [r for r in self.load("grocery_cart") if r.get("brand_id") != bid]
        self.save("grocery_cart", cart)
        return {"ok": True, "deleted": bid, "state": self.state()}

    def add_or_update_cart(self, payload: dict[str, Any]) -> dict[str, Any]:
        cart = self.load("grocery_cart")
        cid = (payload.get("id") or "").strip()

        if cid:
            existing = next((r for r in cart if r.get("id") == cid), None)
            if not existing:
                return {"ok": False, "error": "cart item not found"}
            if "qty" in payload:
                try:
                    qty = int(payload.get("qty") or 0)
                except (TypeError, ValueError):
                    return {"ok": False, "error": "invalid qty"}
                if qty <= 0:
                    cart = [r for r in cart if r.get("id") != cid]
                    self.save("grocery_cart", cart)
                    return {"ok": True, "cart_row": None, "deleted": cid, "state": self.state()}
                existing["qty"] = str(qty)
            if "copied" in payload:
                val = str(payload.get("copied") or "").strip().lower()
                existing["copied"] = "1" if val in {"1", "true", "yes"} else "0"
            if "price" in payload:
                try:
                    price = normalize_price(payload.get("price"))
                except ValueError as exc:
                    return {"ok": False, "error": str(exc)}
                existing["price"] = price
                bid = (existing.get("brand_id") or "").strip()
                if bid and self.find("grocery_brands", bid):
                    # Sync price back to catalog brand
                    self.save("grocery_cart", cart)
                    self.upsert_brand({"id": bid, "price": price})
                    updated_row = next((r for r in self.load("grocery_cart") if r.get("id") == cid), existing)
                    return {"ok": True, "cart_row": updated_row, "state": self.state()}
            self.save("grocery_cart", cart)
            return {"ok": True, "cart_row": existing, "state": self.state()}

        # Add mode
        item_id = (payload.get("item_id") or "").strip()
        brand_id = (payload.get("brand_id") or "").strip()
        item = self.find("grocery_items", item_id) if item_id else None
        if item_id and not item:
            return {"ok": False, "error": "item not found"}

        brand = self.find("grocery_brands", brand_id) if brand_id else None
        if brand_id and not brand:
            return {"ok": False, "error": "brand not found"}
        if item and not brand:
            item_brands = [
                b
                for b in self.load("grocery_brands")
                if b.get("item_id") == item["id"] and (b.get("active") or "1") != "0"
            ]
            item_brands.sort(key=_sort_key_row)
            if item_brands:
                brand = item_brands[0]
                brand_id = brand["id"]

        raw_store = payload.get("store") or (item.get("store") if item else "")
        store = normalize_store(str(raw_store or ""))
        if not store:
            return {"ok": False, "error": "invalid store"}

        item_name = " ".join(str(payload.get("item_name") or (item.get("name") if item else "") or "").split())
        if not item_name:
            return {"ok": False, "error": "item_name required"}

        brand_label = (
            _brand_label(brand.get("brand", ""), brand.get("variant", ""), brand.get("unit_size", ""))
            if brand
            else " ".join(str(payload.get("brand_label") or "").split())
        )
        if "price" in payload:
            try:
                price = normalize_price(payload.get("price"))
            except ValueError as exc:
                return {"ok": False, "error": str(exc)}
        else:
            price = brand.get("price", "") if brand else ""

        search_query = build_search_query(
            item_name,
            brand.get("brand", "") if brand else "",
            brand.get("variant", "") if brand else "",
            str(payload.get("search_query") or (brand.get("search_query", "") if brand else "")),
        )

        try:
            add_qty = max(1, int(payload.get("qty") or 1))
        except (TypeError, ValueError):
            add_qty = 1

        if item_id:
            match = next(
                (
                    c
                    for c in cart
                    if c.get("store") == store
                    and c.get("item_id") == item_id
                    and (c.get("brand_id") or "") == brand_id
                ),
                None,
            )
            if match:
                try:
                    cur = int(match.get("qty") or 1)
                except ValueError:
                    cur = 1
                match["qty"] = str(cur + add_qty)
                match["copied"] = "0"
                self.save("grocery_cart", cart)
                return {"ok": True, "cart_row": match, "state": self.state()}

        row = {
            "id": next_id("GCART_", cart),
            "store": store,
            "item_id": item_id,
            "brand_id": brand_id,
            "item_name": item_name,
            "brand_label": brand_label,
            "price": price,
            "search_query": search_query,
            "qty": str(add_qty),
            "copied": "0",
            "added_at": now_stamp(),
        }
        cart.append(row)
        self.save("grocery_cart", cart)
        return {"ok": True, "cart_row": row, "state": self.state()}

    def delete_cart_item(self, cart_id: str) -> dict[str, Any]:
        cid = (cart_id or "").strip()
        cart = self.load("grocery_cart")
        kept = [r for r in cart if r.get("id") != cid]
        if len(kept) == len(cart):
            return {"ok": False, "error": "cart item not found"}
        self.save("grocery_cart", kept)
        return {"ok": True, "deleted": cid, "state": self.state()}

    def clear_cart(self, store: str = "") -> dict[str, Any]:
        raw = (store or "").strip()
        if not raw:
            self.save("grocery_cart", [])
            return {"ok": True, "state": self.state()}
        norm = normalize_store(raw)
        if not norm:
            return {"ok": False, "error": "invalid store"}
        kept = [r for r in self.load("grocery_cart") if r.get("store") != norm]
        self.save("grocery_cart", kept)
        return {"ok": True, "state": self.state()}
