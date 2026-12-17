"""Import GROCERY_PACK from Desktop into tasks/data/grocery_*.csv."""

from __future__ import annotations

import json
import shutil
import sys
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Any

from grocery_store import (
    GROCERY_RECURRENCES,
    GROCERY_STORES,
    GroceryStore,
    normalize_health_domain,
    normalize_health_score,
    normalize_price,
    normalize_recurrence,
    normalize_store,
)
from task_pack_import import (
    desktop_dir,
    extract_section,
    newest_match,
    parse_csv_body,
    parse_exclude_indexes,
)


def normalize_pack(src: Path) -> Path:
    dest = desktop_dir() / "GROCERY_PACK.txt"
    if src.resolve() != dest.resolve():
        shutil.copy2(src, dest)
    return dest


def write_fix_file(error: str, extra: str = "", fix_dir: Path | None = None) -> str:
    target_dir = fix_dir if fix_dir is not None else desktop_dir()
    desk = target_dir / "GROCERY_AI_FIX.txt"
    body = (
        "The Desktop Groceries importer rejected my last GROCERY_PACK.txt. Fix and re-deliver.\r\n\r\n"
        f"IMPORT ERROR\r\n{error}\r\n\r\n"
    )
    if extra.strip():
        body += f"EXTRA NOTES\r\n{extra.strip()}\r\n\r\n"
    body += (
        "WHAT YOU MUST DO\r\n"
        "- Read the IMPORT ERROR above and reframe as one complete, valid GROCERY_PACK.\r\n"
        "- store must be mercado_livre or grocery_store.\r\n"
        "- recurrence must be one of: every_3d, weekly, biweekly, monthly, bimonthly, quarterly, biannual, yearly.\r\n"
        "- price must be a decimal number (e.g. 47.90 or R$ 47,90) or empty.\r\n"
        "- health_score must be an integer 0-100 equal to the sum of the 4 domain pillars (0-25 pts each).\r\n"
        "- health_domain must be one of: food, supplement, personal_care, household_pet.\r\n"
        "- health_reason must use '<P1> <n> · <P2> <n> · <P3> <n> · <P4> <n> — <rationale>' with the domain's 4 canonical tags.\r\n"
        "- Prefer download chip; else one marked fence. Never claim a disk save.\r\n\r\n"
        "DELIVERY RULES (mandatory)\r\n"
        "- Deliver one complete GROCERY_PACK.txt.\r\n"
        "- Include ===PREVIEW=== and FILE sections for GROCERY_ITEMS.csv / GROCERY_BRANDS.csv (or GROCERY_PACK.csv).\r\n"
    )
    desk.write_text(body, encoding="utf-8")
    return str(desk)


def _split_combined_rows(combined: list[dict[str, str]]) -> tuple[list[dict[str, str]], list[dict[str, str]]]:
    items: list[dict[str, str]] = []
    brands: list[dict[str, str]] = []
    seen_items: set[tuple[str, str, str]] = set()
    for r in combined:
        action = (r.get("action") or "upsert").strip().lower() or "upsert"
        store = (r.get("store") or "").strip()
        rec = (r.get("recurrence") or "").strip()
        item_name = (r.get("item_name") or r.get("name") or "").strip()
        notes = (r.get("notes") or "").strip()
        brand = (r.get("brand") or "").strip()
        if item_name:
            key = (action, store.lower(), item_name.lower())
            if not brand or (rec and key not in seen_items):
                seen_items.add(key)
                items.append(
                    {
                        "action": "delete" if (action == "delete" and not brand) else "upsert",
                        "store": store,
                        "recurrence": rec or "monthly",
                        "name": item_name,
                        "notes": notes,
                        "category": (r.get("category") or "").strip(),
                    }
                )
        if brand:
            brands.append(
                {
                    "action": action,
                    "store": store,
                    "item_name": item_name,
                    "brand": brand,
                    "variant": (r.get("variant") or "").strip(),
                    "price": (r.get("price") or "").strip(),
                    "unit_size": (r.get("unit_size") or "").strip(),
                    "search_query": (r.get("search_query") or "").strip(),
                    "health_note": (r.get("health_note") or "").strip(),
                    "health_score": (r.get("health_score") or "").strip(),
                    "health_domain": (r.get("health_domain") or "").strip(),
                    "health_reason": (r.get("health_reason") or "").strip(),
                    "recurrence": rec,
                }
            )
    return items, brands


def preview_pack(
    store: GroceryStore, pack_path: Path | None = None, fix_dir: Path | None = None
) -> dict[str, Any]:
    if pack_path is not None:
        if not pack_path.is_file():
            write_fix_file(f"GROCERY_PACK file not found: {pack_path}", fix_dir=fix_dir)
            return {"ok": False, "error": f"GROCERY_PACK file not found: {pack_path}"}
        path = pack_path
    else:
        src = newest_match(["GROCERY_PACK*.txt", "GROCERY_PACK*.csv", "gemini-code*.txt"])
        if not src:
            write_fix_file("No GROCERY_PACK file on Desktop", fix_dir=fix_dir)
            return {"ok": False, "error": "No GROCERY_PACK file on Desktop"}
        path = normalize_pack(src)

    text = path.read_text(encoding="utf-8", errors="replace")
    if not text.strip():
        write_fix_file("GROCERY_PACK is empty", fix_dir=fix_dir)
        return {"ok": False, "error": "GROCERY_PACK is empty"}

    items = parse_csv_body(extract_section(text, "GROCERY_ITEMS.csv"))
    brands = parse_csv_body(extract_section(text, "GROCERY_BRANDS.csv"))
    if not items and not brands:
        combined = parse_csv_body(extract_section(text, "GROCERY_PACK.csv"))
        if combined:
            items, brands = _split_combined_rows(combined)

    if not items and not brands:
        write_fix_file("No usable rows in GROCERY_PACK", fix_dir=fix_dir)
        return {"ok": False, "error": "No usable rows in GROCERY_PACK"}

    return {
        "ok": True,
        "path": str(path),
        "counts": {"items": len(items), "brands": len(brands)},
        "items": items,
        "brands": brands,
    }


def validate_pack(pack: dict[str, Any]) -> list[str]:
    errors: list[str] = []
    for r in pack.get("items") or []:
        action = (r.get("action") or "upsert").strip().lower() or "upsert"
        name = (r.get("name") or r.get("item_name") or "").strip()
        raw_store = (r.get("store") or "").strip()
        raw_rec = (r.get("recurrence") or "").strip()
        if action not in {"upsert", "delete"}:
            errors.append(f"ITEM invalid action ({action}): {name or '?'}")
            continue
        if not name:
            errors.append("ITEM: missing name")
            continue
        if not normalize_store(raw_store):
            errors.append(f"ITEM invalid store ({raw_store}): {name}")
        if action == "upsert" and raw_rec and not normalize_recurrence(raw_rec):
            errors.append(f"ITEM invalid recurrence ({raw_rec}): {name}")

    for r in pack.get("brands") or []:
        action = (r.get("action") or "upsert").strip().lower() or "upsert"
        item_name = (r.get("item_name") or "").strip()
        brand = (r.get("brand") or "").strip()
        raw_store = (r.get("store") or "").strip()
        raw_price = (r.get("price") or "").strip()
        if action not in {"upsert", "delete"}:
            errors.append(f"BRAND invalid action ({action}): {brand or '?'}")
            continue
        if not item_name:
            errors.append(f"BRAND missing item_name: {brand or '?'}")
            continue
        if not brand:
            errors.append(f"BRAND missing brand for item: {item_name}")
            continue
        if raw_store and not normalize_store(raw_store):
            errors.append(f"BRAND invalid store ({raw_store}): {item_name} / {brand}")
        if action == "upsert" and raw_price:
            try:
                normalize_price(raw_price)
            except ValueError:
                errors.append(f"BRAND invalid price ({raw_price}): {item_name} / {brand}")
        raw_score = (r.get("health_score") or "").strip()
        if action == "upsert" and raw_score:
            try:
                normalize_health_score(raw_score)
            except ValueError:
                errors.append(f"BRAND invalid health_score ({raw_score}): {item_name} / {brand}")
        raw_domain = (r.get("health_domain") or "").strip()
        if action == "upsert" and raw_domain:
            try:
                normalize_health_domain(raw_domain)
            except ValueError:
                errors.append(f"BRAND invalid health_domain ({raw_domain}): {item_name} / {brand}")
    return errors


def exclude_rows(pack: dict[str, Any], indexes: set[int]) -> dict[str, Any]:
    if not indexes:
        return pack
    items = list(pack.get("items") or [])
    brands = list(pack.get("brands") or [])
    n_items = len(items)
    kept_items = [r for i, r in enumerate(items) if i not in indexes]
    kept_brands = [r for j, r in enumerate(brands) if (n_items + j) not in indexes]
    out = dict(pack)
    out["items"] = kept_items
    out["brands"] = kept_brands
    out["counts"] = {"items": len(kept_items), "brands": len(kept_brands)}
    return out


def _find_existing_item(
    items: list[dict[str, str]], store_key: str, name: str
) -> dict[str, str] | None:
    nl = name.strip().lower()
    if store_key:
        for it in items:
            if (
                (it.get("store") or "") == store_key
                and (it.get("name") or "").strip().lower() == nl
                and (it.get("active") or "1") != "0"
            ):
                return it
        return None
    matches = [
        it
        for it in items
        if (it.get("name") or "").strip().lower() == nl
        and (it.get("active") or "1") != "0"
    ]
    if len(matches) == 1:
        return matches[0]
    return None


def _find_existing_brand(
    brands: list[dict[str, str]], item_id: str, brand: str, variant: str
) -> dict[str, str] | None:
    bl = brand.strip().lower()
    vl = variant.strip().lower()
    same_brand = [
        b
        for b in brands
        if b.get("item_id") == item_id
        and (b.get("brand") or "").strip().lower() == bl
        and (b.get("active") or "1") != "0"
    ]
    for b in same_brand:
        if (b.get("variant") or "").strip().lower() == vl:
            return b
    if not vl and len(same_brand) == 1:
        return same_brand[0]
    return None


def commit_pack(store: GroceryStore, pack: dict[str, Any] | None = None) -> dict[str, Any]:
    if pack is None:
        prev = preview_pack(store)
        if not prev.get("ok"):
            return prev
        pack = prev

    errors: list[str] = []
    added_items = 0
    updated_items = 0
    deleted_items = 0
    added_brands = 0
    updated_brands = 0
    deleted_brands = 0

    for r in pack.get("items") or []:
        action = (r.get("action") or "upsert").strip().lower() or "upsert"
        name = " ".join((r.get("name") or r.get("item_name") or "").split())
        raw_store = (r.get("store") or "").strip()
        store_key = normalize_store(raw_store)
        if action not in {"upsert", "delete"}:
            errors.append(f"ITEM invalid action ({action}): {name or '?'}")
            continue
        if not name:
            errors.append("ITEM: missing name")
            continue
        if not store_key:
            errors.append(f"ITEM invalid store ({raw_store}): {name}")
            continue

        cur_items = store.load("grocery_items")
        existing = _find_existing_item(cur_items, store_key, name)
        if action == "delete":
            if not existing:
                errors.append(f"ITEM delete target not found ({store_key}): {name}")
                continue
            res = store.delete_item(existing["id"])
            if not res.get("ok"):
                errors.append(f"ITEM delete failed ({name}): {res.get('error')}")
            else:
                deleted_items += 1
            continue

        raw_rec = (r.get("recurrence") or "").strip()
        rec = normalize_recurrence(raw_rec) if raw_rec else (existing.get("recurrence") if existing else "monthly")
        if not rec:
            errors.append(f"ITEM invalid recurrence ({raw_rec}): {name}")
            continue
        notes = (r.get("notes") or "").strip()
        category = (r.get("category") or "").strip()
        payload: dict[str, Any] = {
            "store": store_key,
            "recurrence": rec,
            "name": name,
        }
        if existing:
            payload["id"] = existing["id"]
            payload["notes"] = notes if "notes" in r and notes != "" else existing.get("notes", "")
            payload["category"] = category if category != "" else existing.get("category", "")
        else:
            payload["notes"] = notes
            if category:
                payload["category"] = category
        res = store.upsert_item(payload)
        if not res.get("ok"):
            errors.append(f"ITEM failed ({name}): {res.get('error')}")
        elif existing:
            updated_items += 1
        else:
            added_items += 1

    for r in pack.get("brands") or []:
        action = (r.get("action") or "upsert").strip().lower() or "upsert"
        item_name = " ".join((r.get("item_name") or "").split())
        brand = " ".join((r.get("brand") or "").split())
        variant = " ".join((r.get("variant") or "").split())
        raw_store = (r.get("store") or "").strip()
        store_key = normalize_store(raw_store) if raw_store else ""

        if action not in {"upsert", "delete"}:
            errors.append(f"BRAND invalid action ({action}): {brand or '?'}")
            continue
        if not item_name:
            errors.append(f"BRAND missing item_name: {brand or '?'}")
            continue
        if not brand:
            errors.append(f"BRAND missing brand for item: {item_name}")
            continue
        if raw_store and not store_key:
            errors.append(f"BRAND invalid store ({raw_store}): {item_name} / {brand}")
            continue

        cur_items = store.load("grocery_items")
        parent = _find_existing_item(cur_items, store_key, item_name)
        if not parent and action == "upsert" and store_key:
            raw_rec = (r.get("recurrence") or "").strip()
            rec = normalize_recurrence(raw_rec) if raw_rec else "monthly"
            if not rec:
                errors.append(f"BRAND parent item invalid recurrence ({raw_rec}): {item_name}")
                continue
            created = store.upsert_item(
                {"store": store_key, "recurrence": rec, "name": item_name, "notes": ""}
            )
            if not created.get("ok"):
                errors.append(f"BRAND auto-item failed ({item_name}): {created.get('error')}")
                continue
            parent = created["item"]
            added_items += 1

        if not parent:
            errors.append(f"BRAND parent item not found: {item_name}")
            continue

        cur_brands = store.load("grocery_brands")
        existing_b = _find_existing_brand(cur_brands, parent["id"], brand, variant)
        if action == "delete":
            if not existing_b:
                errors.append(f"BRAND delete target not found: {item_name} / {brand}")
                continue
            res = store.delete_brand(existing_b["id"])
            if not res.get("ok"):
                errors.append(f"BRAND delete failed ({brand}): {res.get('error')}")
            else:
                deleted_brands += 1
            continue

        payload = {"item_id": parent["id"], "brand": brand}
        if existing_b:
            payload["id"] = existing_b["id"]
        if variant or not existing_b:
            payload["variant"] = variant
        if (r.get("unit_size") or "").strip() or not existing_b:
            payload["unit_size"] = (r.get("unit_size") or "").strip()
        if (r.get("search_query") or "").strip():
            payload["search_query"] = (r.get("search_query") or "").strip()
        if (r.get("health_note") or "").strip() or not existing_b:
            payload["health_note"] = (r.get("health_note") or "").strip()
        if (r.get("health_score") or "").strip() or not existing_b:
            payload["health_score"] = (r.get("health_score") or "").strip()
        if (r.get("health_domain") or "").strip() or not existing_b:
            payload["health_domain"] = (r.get("health_domain") or "").strip()
        if (r.get("health_reason") or "").strip() or not existing_b:
            payload["health_reason"] = (r.get("health_reason") or "").strip()
        if (r.get("price") or "").strip() or not existing_b:
            payload["price"] = (r.get("price") or "").strip()

        res = store.upsert_brand(payload)
        if not res.get("ok"):
            errors.append(f"BRAND failed ({item_name} / {brand}): {res.get('error')}")
        elif existing_b:
            updated_brands += 1
        else:
            added_brands += 1

    total_changes = (
        added_items
        + updated_items
        + deleted_items
        + added_brands
        + updated_brands
        + deleted_brands
    )

    path = Path(pack.get("path") or desktop_dir() / "GROCERY_PACK.txt")
    is_temp_pack = False
    try:
        is_temp_pack = path.resolve().is_relative_to(Path(tempfile.gettempdir()).resolve())
    except OSError:
        is_temp_pack = False

    if total_changes == 0 and errors:
        errors = list(dict.fromkeys(errors))
        fix_dir = Path(tempfile.gettempdir()) if is_temp_pack else None
        write_fix_file("Grocery import produced no changes", "\n".join(errors), fix_dir=fix_dir)
        return {"ok": False, "error": "Grocery import produced no changes", "errors": errors}

    if path.is_file() and not is_temp_pack:
        imported_dir = store.data_dir / "imported"
        imported_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        dest = imported_dir / f"GROCERY_PACK-{stamp}.txt"
        try:
            shutil.move(str(path), str(dest))
        except OSError:
            try:
                shutil.copy2(path, dest)
                path.unlink()
            except OSError:
                pass

    errors = list(dict.fromkeys(errors))
    if errors:
        fix_dir = Path(tempfile.gettempdir()) if is_temp_pack else None
        write_fix_file("Partial grocery import — some rows failed", "\n".join(errors), fix_dir=fix_dir)

    return {
        "ok": True,
        "added": {"items": added_items, "brands": added_brands},
        "updated": {"items": updated_items, "brands": updated_brands},
        "deleted": {"items": deleted_items, "brands": deleted_brands},
        "errors": errors,
    }


def preview_labels(pack: dict[str, Any]) -> list[str]:
    labels: list[str] = []
    counts = pack.get("counts") or {}
    labels.append(
        f"--- Counts: {counts.get('items', 0)} item(s) · {counts.get('brands', 0)} brand(s) ---"
    )
    items = pack.get("items") or []
    if items:
        labels.append(f"--- Items ({len(items)}) ---")
        for r in items:
            act = (r.get("action") or "upsert").strip().lower() or "upsert"
            tag = "DEL" if act == "delete" else "+"
            st = (r.get("store") or "?").strip()
            rec = (r.get("recurrence") or "monthly").strip()
            name = (r.get("name") or r.get("item_name") or "").strip()
            labels.append(f"[ITEM] {tag} {st} · {rec} · {name}")
    brands = pack.get("brands") or []
    if brands:
        labels.append(f"--- Brands ({len(brands)}) ---")
        for r in brands:
            act = (r.get("action") or "upsert").strip().lower() or "upsert"
            tag = "DEL" if act == "delete" else "+"
            item_name = (r.get("item_name") or "").strip()
            brand = (r.get("brand") or "").strip()
            variant = (r.get("variant") or "").strip()
            price = (r.get("price") or "").strip()
            health = (r.get("health_note") or "").strip()
            score = (r.get("health_score") or "").strip()
            line = f"[BRAND] {tag} {item_name} → {brand}"
            if variant:
                line += f" ({variant})"
            if price:
                line += f" · R$ {price}"
            if score:
                line += f" · {score}/100"
            if health:
                line += f" [{health}]"
            labels.append(line)
    return labels


def _cli_main(argv: list[str] | None = None) -> int:
    import argparse

    parser = argparse.ArgumentParser(
        description="GROCERY_PACK preview / commit for Import Management"
    )
    parser.add_argument("--data-dir", required=True, help="Path to tasks/data")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_prev = sub.add_parser("preview", help="Discover GROCERY_PACK and write preview files")
    p_prev.add_argument("--pack", default="", help="Optional explicit GROCERY_PACK path")
    p_prev.add_argument("--fix-dir", default="", help="Optional directory for GROCERY_AI_FIX.txt")
    p_prev.add_argument("--json-out", required=True, help="Write full preview JSON here")
    p_prev.add_argument("--labels-out", required=True, help="Write one label per line for AHK ListView")

    p_commit = sub.add_parser("commit", help="Commit a preview JSON pack into tasks/data")
    p_commit.add_argument("--pack-json", required=True, help="Preview JSON from preview --json-out")
    p_commit.add_argument("--exclude", default="", help="Comma-separated row indexes to skip")

    args = parser.parse_args(argv)
    store = GroceryStore(Path(args.data_dir))

    if args.cmd == "preview":
        pack_arg = Path(args.pack) if getattr(args, "pack", "") else None
        fix_arg = Path(args.fix_dir) if getattr(args, "fix_dir", "") else None
        result = preview_pack(store, pack_path=pack_arg, fix_dir=fix_arg)
        json_path = Path(args.json_out)
        labels_path = Path(args.labels_out)
        json_path.write_text(
            json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        if result.get("ok"):
            labels = preview_labels(result)
            labels_path.write_text(
                "\n".join(labels) + ("\n" if labels else ""), encoding="utf-8"
            )
            counts = result.get("counts") or {}
            print(f"OK {counts.get('items', 0)} items {counts.get('brands', 0)} brands")
            return 0
        labels_path.write_text("", encoding="utf-8")
        print(result.get("error") or "preview failed", file=sys.stderr)
        return 1

    if args.cmd == "commit":
        pack_path = Path(args.pack_json)
        if not pack_path.is_file():
            print(f"pack-json missing: {pack_path}", file=sys.stderr)
            return 1
        pack = json.loads(pack_path.read_text(encoding="utf-8"))
        if not pack.get("ok"):
            print(pack.get("error") or "invalid pack json", file=sys.stderr)
            return 1
        pack = exclude_rows(pack, parse_exclude_indexes(args.exclude))
        result = commit_pack(store, pack)
        Path(args.pack_json).with_suffix(".commit.json").write_text(
            json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        if not result.get("ok"):
            print(result.get("error") or "commit failed", file=sys.stderr)
            return 1
        added = result.get("added") or {}
        updated = result.get("updated") or {}
        deleted = result.get("deleted") or {}
        print(
            f"OK +{added.get('items', 0)}/{added.get('brands', 0)} "
            f"~{updated.get('items', 0)}/{updated.get('brands', 0)} "
            f"-{deleted.get('items', 0)}/{deleted.get('brands', 0)}"
        )
        if result.get("errors"):
            return 2
        return 0

    return 1


if __name__ == "__main__":
    raise SystemExit(_cli_main())
