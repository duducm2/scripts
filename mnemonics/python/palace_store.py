"""CSV store for the Memory Palace web app."""

from __future__ import annotations

import json
import os
import re
import shutil
import stat
import sys
import threading
import time
from copy import deepcopy
from pathlib import Path
from typing import Any

from data_aggregator import load_all
from beast_thumb_base import decorate_beast_thumbs
from plan_csv import load_plan_tables, next_id, save_plan_tables
from schemas import (
    ATOMS_HEADERS,
    normalize_atom_keywords,
    BEASTS_HEADERS,
    ENTERTAINMENT_HEADERS,
    PALACE_IMAGES_HEADERS,
    PALACES_HEADERS,
    PLAN_ITEMS_HEADERS,
    PLAN_RESOURCES_HEADERS,
    PLANS_HEADERS,
    STUDIES_HEADERS,
    STUDY_IMAGES_HEADERS,
    collapse_beast_atoms,
    ensure_data_dir,
    validate_atom_mnemonics,
    validate_beast_atoms,
)
import csv as _csv
from study_plan_parser import slug_filename
from study_practice_md import write_study
from study_plans_md import sync_one_plan

PALACE_DEFER_MD_SYNC = os.environ.get("PALACE_DEFER_MD_SYNC", "").strip().lower() in (
    "1",
    "true",
    "yes",
)


CACHE_KINDS = (
    "studies",
    "palaces",
    "palace_images",
    "study_images",
    "beasts",
    "atoms",
    "plans",
    "plan_items",
    "plan_resources",
    "entertainment",
)
PLAN_KINDS = ("plans", "plan_items", "plan_resources")

ENTITY_PREFIX = {
    "studies": "STUDY_",
    "palaces": "PALACE_",
    "palace_images": "PALIMG_",
    "study_images": "STIMG_",
    "beasts": "BEAST_",
    "atoms": "ATOM_",
    "plans": "PLAN_",
    "plan_items": "PITEM_",
    "plan_resources": "PRES_",
    "entertainment": "ENT_",
}

ENTITY_HEADERS = {
    "studies": STUDIES_HEADERS,
    "palaces": PALACES_HEADERS,
    "palace_images": PALACE_IMAGES_HEADERS,
    "study_images": STUDY_IMAGES_HEADERS,
    "beasts": BEASTS_HEADERS,
    "atoms": ATOMS_HEADERS,
    "plans": PLANS_HEADERS,
    "plan_items": PLAN_ITEMS_HEADERS,
    "plan_resources": PLAN_RESOURCES_HEADERS,
    "entertainment": ENTERTAINMENT_HEADERS,
}


def _read_entertainment(data_dir: Path) -> list[dict[str, str]]:
    path = data_dir / "entertainment.csv"
    if not path.is_file():
        return []
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = _csv.DictReader(f)
        rows: list[dict[str, str]] = []
        for row in reader:
            rows.append(
                {
                    h: (row.get(h) if row.get(h) is not None else "")
                    for h in ENTERTAINMENT_HEADERS
                }
            )
        return rows


def entertainment_drop_ids(rows: list[dict[str, str]], root_id: str) -> set[str]:
    """Root plus every descendant, so deleting a topic removes what is inside it."""
    drop = {root_id}
    changed = True
    while changed:
        changed = False
        for row in rows:
            rid = row.get("id") or ""
            parent = row.get("parent_id") or ""
            if rid and parent in drop and rid not in drop:
                drop.add(rid)
                changed = True
    return drop


def _next_sort(rows: list[dict[str, str]], key: str = "sort_order") -> str:
    mx = 0
    for r in rows:
        try:
            mx = max(mx, int(r.get(key) or 0))
        except ValueError:
            pass
    return str(mx + 1)


def _next_palace_number(palaces: list[dict[str, str]], study_id: str) -> str:
    mx = 0
    for p in palaces:
        if p.get("study_id") != study_id:
            continue
        try:
            mx = max(mx, int(p.get("palace_number") or 0))
        except ValueError:
            pass
    return str(mx + 1)


class PalaceStore:
    def __init__(
        self,
        data_dir: Path,
        output_dir: Path | None = None,
        studies_root: Path | None = None,
        *,
        defer_md_sync: bool | None = None,
    ):
        self.data_dir = data_dir
        self.output_dir = output_dir or (data_dir.parent / "output")
        self.studies_root = studies_root
        self._defer_md_sync = (
            PALACE_DEFER_MD_SYNC if defer_md_sync is None else bool(defer_md_sync)
        )
        ensure_data_dir(data_dir)
        self._lock = threading.RLock()
        self._cache_tree: dict[str, list[dict[str, str]]] | None = None
        self._cache_stamp: float = -1.0
        self._cache_sig: tuple[tuple[int, int], ...] | None = None
        self._last_stat_mono: float = 0.0
        self._decorated_beasts: list[dict[str, Any]] | None = None
        self._serialized_cache: dict[str, bytes] = {}
        self._gzip_cache: dict[str, tuple[bytes, str]] = {}
        self._pending_practice: set[str] = set()
        self._pending_plans: set[str] = set()
        self._sync_lock = threading.Lock()
        self._sync_timer: threading.Timer | None = None

    def _disk_signature(self) -> tuple[float, tuple[tuple[int, int], ...]]:
        mx = 0.0
        sig: list[tuple[int, int]] = []
        paths = [self.data_dir / f"{kind}.csv" for kind in CACHE_KINDS]
        # Membership lives here, not in the CSVs. A Quick Recall rewrite must
        # change the version the page uses to decide whether to reload.
        paths.append(self.data_dir / "quick_recall.json")
        for path in paths:
            try:
                st = path.stat()
            except OSError:
                sig.append((0, 0))
                continue
            if stat.S_ISREG(st.st_mode):
                if st.st_mtime > mx:
                    mx = st.st_mtime
                sig.append((st.st_mtime_ns, st.st_size))
            else:
                sig.append((0, 0))
        return mx, tuple(sig)

    def _csv_stamp(self, *, force_stat: bool = True) -> float:
        if (
            not force_stat
            and self._cache_sig is not None
            and (time.monotonic() - self._last_stat_mono) < 0.05
        ):
            return self._cache_stamp
        mx, _ = self._disk_signature()
        return mx

    def invalidate_cache(self) -> None:
        """Force a full reload from disk on the next access."""
        with self._lock:
            self._invalidate_cache()

    def _invalidate_cache(self) -> None:
        self._cache_tree = None
        self._cache_stamp = -1.0
        self._cache_sig = None
        self._last_stat_mono = 0.0
        self._decorated_beasts = None
        self._serialized_cache.clear()
        self._gzip_cache.clear()

    def _load_tree(
        self, *, mutable: bool = False, force_stat: bool = False
    ) -> dict[str, list[dict[str, str]]]:
        """Return the CSV tree. Reads share the cache; writers pass mutable=True."""
        with self._lock:
            now = time.monotonic()
            need_stat = (
                mutable
                or force_stat
                or self._cache_tree is None
                or self._cache_sig is None
                or (now - self._last_stat_mono) >= 0.05
            )
            if need_stat:
                stamp, sig = self._disk_signature()
                self._last_stat_mono = now
                if self._cache_tree is None or sig != self._cache_sig:
                    data = load_all(self.data_dir)
                    plans = load_plan_tables(self.data_dir)
                    data["plans"] = plans["plans"]
                    data["plan_items"] = plans["plan_items"]
                    data["plan_resources"] = plans["plan_resources"]
                    data["entertainment"] = _read_entertainment(self.data_dir)
                    self._cache_tree = data
                    self._cache_stamp = stamp
                    self._cache_sig = sig
                    self._decorated_beasts = None
                    self._serialized_cache.clear()
                    self._gzip_cache.clear()
            if mutable:
                return deepcopy(self._cache_tree)  # type: ignore[arg-type]
            return self._cache_tree  # type: ignore[return-value]

    def _write_kind(
        self, kind: str, headers: list[str], rows: list[dict[str, str]]
    ) -> None:
        path = self.data_dir / f"{kind}.csv"
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("w", encoding="utf-8", newline="") as f:
            w = _csv.DictWriter(
                f, fieldnames=headers, extrasaction="ignore", lineterminator="\n"
            )
            w.writeheader()
            for row in rows:
                w.writerow({h: row.get(h, "") for h in headers})

    def _save_tree(
        self,
        data: dict[str, list[dict[str, str]]],
        kinds: list[str] | None = None,
    ) -> None:
        with self._lock:
            # Defense: if the CSV files were modified by another process (AHK import,
            # another process, or a manual edit) after we cached them, refuse to write
            # so we do not overwrite fresher data with our stale cache.
            _, cur_sig = self._disk_signature()
            if self._cache_sig is not None and cur_sig != self._cache_sig:
                self._invalidate_cache()
                raise RuntimeError(
                    "CSV files changed on disk since loaded; cache invalidated, retry"
                )

            write_all = kinds is None
            kinds_set = set(kinds or [])
            if write_all or "studies" in kinds_set:
                self._write_kind("studies", STUDIES_HEADERS, data.get("studies", []))
            if write_all or "palaces" in kinds_set:
                self._write_kind("palaces", PALACES_HEADERS, data.get("palaces", []))
            if write_all or "palace_images" in kinds_set:
                self._write_kind(
                    "palace_images",
                    PALACE_IMAGES_HEADERS,
                    data.get("palace_images", []),
                )
            if write_all or "study_images" in kinds_set:
                self._write_kind(
                    "study_images", STUDY_IMAGES_HEADERS, data.get("study_images", [])
                )
            if write_all or "beasts" in kinds_set:
                self._write_kind("beasts", BEASTS_HEADERS, data.get("beasts", []))
            if write_all or "atoms" in kinds_set:
                self._write_kind("atoms", ATOMS_HEADERS, data.get("atoms", []))
            if write_all or "entertainment" in kinds_set:
                self._write_kind(
                    "entertainment",
                    ENTERTAINMENT_HEADERS,
                    data.get("entertainment", []),
                )
            if write_all or kinds_set.intersection(PLAN_KINDS):
                save_plan_tables(
                    self.data_dir,
                    data.get("plans", []),
                    data.get("plan_items", []),
                    data.get("plan_resources", []),
                )
            self._cache_tree = deepcopy(data)
            stamp, sig = self._disk_signature()
            self._cache_stamp = stamp
            self._cache_sig = sig
            self._last_stat_mono = time.monotonic()
            self._decorated_beasts = None
            self._serialized_cache.clear()
            self._gzip_cache.clear()

    def _arm_sync_timer(self) -> None:
        if self._sync_timer is not None:
            self._sync_timer.cancel()
        self._sync_timer = threading.Timer(0.5, self._flush_deferred_sync)
        self._sync_timer.daemon = True
        self._sync_timer.start()

    def _flush_deferred_sync(self) -> None:
        with self._sync_lock:
            practice_ids = list(self._pending_practice)
            plan_ids = list(self._pending_plans)
            self._pending_practice.clear()
            self._pending_plans.clear()
            self._sync_timer = None
        for study_id in practice_ids:
            self._sync_practice_now(study_id)
        for study_id in plan_ids:
            self._sync_plans_now(study_id)

    def flush_deferred_sync(self) -> None:
        with self._sync_lock:
            if self._sync_timer is not None:
                self._sync_timer.cancel()
                self._sync_timer = None
        self._flush_deferred_sync()

    def schedule_sync_practice(self, study_id: str) -> None:
        self._schedule_sync_practice(study_id)

    def schedule_sync_plans(self, study_id: str) -> None:
        self._schedule_sync_plans(study_id)

    def _schedule_sync_practice(self, study_id: str) -> None:
        if not study_id:
            return
        if not self._defer_md_sync:
            self._sync_practice_now(study_id)
            return
        with self._sync_lock:
            self._pending_practice.add(study_id)
            self._arm_sync_timer()

    def _schedule_sync_plans(self, study_id: str) -> None:
        if not study_id:
            return
        if not self._defer_md_sync:
            self._sync_plans_now(study_id)
            return
        with self._sync_lock:
            self._pending_plans.add(study_id)
            self._arm_sync_timer()

    def _sync_practice_now(self, study_id: str) -> None:
        if not study_id:
            return
        try:
            write_study(study_id, self.data_dir, self.output_dir, self.studies_root)
        except Exception as e:
            print(
                f"palace_store: practice sync failed for {study_id}: {e}",
                file=sys.stderr,
            )

    def _sync_plans_now(
        self,
        study_id: str,
        studies: list[dict[str, str]] | None = None,
    ) -> None:
        """Export plan MD via study_plans_md (CSV → output/plans/{slug}.md)."""
        if not study_id:
            return
        try:
            if studies is None:
                studies = self._load_tree().get("studies", [])
            study = next(
                (s for s in studies if s.get("id") == study_id),
                None,
            )
            slug = ((study or {}).get("notes_rel_path") or "").strip()
            if not slug:
                return
            sync_one_plan(
                None,
                slug,
                self.output_dir,
                data_dir=self.data_dir,
                study_id=study_id,
            )
        except Exception as e:
            print(
                f"palace_store: plan sync failed for {study_id}: {e}",
                file=sys.stderr,
            )

    def _sync_practice(self, study_id: str) -> None:
        self._schedule_sync_practice(study_id)

    def collapse_merged_atoms(self) -> dict[str, int]:
        """Fold every extra atom into beast_notes and rewrite practice Markdown."""
        data = self._load_tree(mutable=True)
        before = len(data.get("atoms") or [])
        beasts, atoms = collapse_beast_atoms(
            data.get("beasts") or [], data.get("atoms") or []
        )
        data["beasts"] = beasts
        data["atoms"] = atoms
        self._save_tree(data, ["beasts", "atoms"])
        for study in data.get("studies") or []:
            self._sync_practice_now(str(study.get("id") or ""))
        return {"atoms_before": before, "atoms_after": len(atoms)}

    def _sync_plans(self, study_id: str) -> None:
        self._schedule_sync_plans(study_id)

    def _quick_recall_included_ids(self, palaces: list[dict[str, str]]) -> list[str]:
        qr_path = self.data_dir / "quick_recall.json"
        included: list[str] = []
        if qr_path.exists():
            try:
                raw = json.loads(qr_path.read_text(encoding="utf-8"))
                included = [
                    str(x).strip()
                    for x in (raw.get("included_palace_ids") or [])
                    if str(x).strip()
                ]
            except (OSError, json.JSONDecodeError, TypeError):
                included = []
        palace_by_id = {p.get("id"): p for p in palaces if p.get("id")}
        included = [pid for pid in included if pid in palace_by_id]
        if included:
            return included
        # Match study_quick_recall_md seed when JSON missing/empty
        seed_specs = (("STUDY_DATAANALYST", 7), ("STUDY_PIANO", 4))
        by_study: dict[str, list[dict[str, str]]] = {}
        for p in palaces:
            sid = (p.get("study_id") or "").strip()
            if sid:
                by_study.setdefault(sid, []).append(p)
        out: list[str] = []
        seen: set[str] = set()
        for study_id, count in seed_specs:
            rows = sorted(
                by_study.get(study_id, []),
                key=lambda r: int(r.get("palace_number") or 0),
                reverse=True,
            )[:count]
            for p in rows:
                pid = p.get("id") or ""
                if pid and pid not in seen:
                    seen.add(pid)
                    out.append(pid)
        return out

    def _get_decorated_beasts(
        self, data: dict[str, list[dict[str, str]]]
    ) -> list[dict[str, Any]]:
        with self._lock:
            if self._decorated_beasts is None:
                self._decorated_beasts = decorate_beast_thumbs(data["beasts"])
            return self._decorated_beasts

    def bootstrap(self) -> dict[str, Any]:
        """Slim payload for study picker + Quick Recall only (no full engines)."""
        with self._lock:
            data = self._load_tree()
            studies = [s for s in data.get("studies", []) if s.get("active", "1") != "0"]
            included = self._quick_recall_included_ids(data.get("palaces", []))
            included_set = set(included)
            palaces = [p for p in data.get("palaces", []) if p.get("id") in included_set]
            palace_ids = {p.get("id") for p in palaces}
            all_decorated = self._get_decorated_beasts(data)
            beasts = [b for b in all_decorated if b.get("palace_id") in palace_ids]
            beast_ids = {b.get("id") for b in beasts}
            atoms = [a for a in data.get("atoms", []) if a.get("beast_id") in beast_ids]
            return {
                "ok": True,
                "bootstrap": True,
                "studies": studies,
                "palaces": palaces,
                "palace_images": [],
                "study_images": [],
                "beasts": beasts,
                "atoms": atoms,
                "plans": [],
                "plan_items": [],
                "plan_resources": [],
                "quick_recall": {"included_palace_ids": included},
                "meta": {
                    "practice_github": "https://github.com/duducm2/scripts/tree/main/mnemonics/output/practice",
                    "plans_github": "https://github.com/duducm2/scripts/tree/main/mnemonics/output/plans",
                    "server_port": 8767,
                },
            }

    def bootstrap_json_bytes(self) -> bytes:
        with self._lock:
            self._load_tree()
            raw = self._serialized_cache.get("bootstrap")
            if raw is None:
                raw = json.dumps(self.bootstrap(), ensure_ascii=False).encode("utf-8")
                self._serialized_cache["bootstrap"] = raw
            return raw

    def bootstrap_json_bundle(self) -> tuple[bytes, bytes, str]:
        import gzip as _gzip

        with self._lock:
            raw = self.bootstrap_json_bytes()
            pair = self._gzip_cache.get("bootstrap")
            if pair is None:
                gz = _gzip.compress(raw, compresslevel=5)
                etag = f'"bs-{int(self._cache_stamp * 1_000_000):x}-{len(raw):x}"'
                pair = (gz, etag)
                self._gzip_cache["bootstrap"] = pair
            return raw, pair[0], pair[1]

    def data_version(self) -> dict[str, Any]:
        with self._lock:
            self._load_tree()
            return {"ok": True, "version": self._cache_stamp}

    def entertainment_payload(self) -> dict[str, Any]:
        with self._lock:
            data = self._load_tree()
            return {"ok": True, "entertainment": data.get("entertainment", [])}

    def state(self, include_all: bool = False) -> dict[str, Any]:
        with self._lock:
            data = self._load_tree()
            included = self._quick_recall_included_ids(data.get("palaces", []))
            heavy = include_all
            return {
                "ok": True,
                "bootstrap": False,
                "version": self._cache_stamp,
                "studies": data["studies"],
                "palaces": data["palaces"],
                "palace_images": data.get("palace_images", []),
                "study_images": data.get("study_images", []),
                "beasts": self._get_decorated_beasts(data),
                "atoms": data["atoms"],
                "plans": data["plans"],
                "plan_items": data["plan_items"] if heavy else [],
                "plan_resources": data["plan_resources"] if heavy else [],
                "entertainment": data.get("entertainment", []) if heavy else [],
                "heavy_omitted": not heavy,
                "quick_recall": {"included_palace_ids": included},
                "meta": {
                    "practice_github": "https://github.com/duducm2/scripts/tree/main/mnemonics/output/practice",
                    "plans_github": "https://github.com/duducm2/scripts/tree/main/mnemonics/output/plans",
                    "server_port": 8767,
                },
            }

    def state_json_bytes(self, include_all: bool = False) -> bytes:
        key = "state_all" if include_all else "state_light"
        with self._lock:
            self._load_tree()
            raw = self._serialized_cache.get(key)
            if raw is None:
                raw = json.dumps(
                    self.state(include_all=include_all), ensure_ascii=False
                ).encode("utf-8")
                self._serialized_cache[key] = raw
            return raw

    def state_json_bundle(self, include_all: bool = False) -> tuple[bytes, bytes, str]:
        import gzip as _gzip

        key = "state_all" if include_all else "state_light"
        with self._lock:
            raw = self.state_json_bytes(include_all=include_all)
            pair = self._gzip_cache.get(key)
            if pair is None:
                gz = _gzip.compress(raw, compresslevel=5)
                etag = f'"{key}-{int(self._cache_stamp * 1_000_000):x}-{len(raw):x}"'
                pair = (gz, etag)
                self._gzip_cache[key] = pair
            return raw, pair[0], pair[1]

    def upsert(self, entity: str, payload: dict[str, Any]) -> dict[str, Any]:
        if entity not in ENTITY_HEADERS:
            return {"ok": False, "error": f"unknown entity {entity}"}
        data = self._load_tree(mutable=True)
        rows = list(data.get(entity, []))
        headers = ENTITY_HEADERS[entity]
        rid = str(payload.get("id") or "").strip()
        existing = next((r for r in rows if r.get("id") == rid), None) if rid else None

        if entity == "studies":
            return self._upsert_study(data, rows, payload, existing)
        if entity == "palaces":
            return self._upsert_palace(data, rows, payload, existing)
        if entity == "beasts":
            return self._upsert_beast(data, rows, payload, existing)
        if entity == "atoms":
            return self._upsert_atom(data, rows, payload, existing)
        if entity == "plans":
            return self._upsert_plan(data, rows, payload, existing)
        if entity == "plan_items":
            return self._upsert_plan_item(data, rows, payload, existing)

        if entity == "entertainment":
            if "title" in payload:
                title = str(payload.get("title") or "").strip()
            else:
                title = str((existing or {}).get("title") or "").strip()
            if not title:
                return {"ok": False, "error": "title required"}
            payload = dict(payload)
            payload["title"] = title
            if "score" in payload:
                raw = str(payload.get("score") or "").strip()
                if raw == "":
                    payload["score"] = ""
                else:
                    try:
                        n = int(raw)
                    except ValueError:
                        n = 0
                    if 1 <= n <= 10:
                        payload["score"] = str(n)
                    else:
                        payload["score"] = str((existing or {}).get("score") or "")

        # generic
        row = {
            h: str(payload.get(h, existing.get(h, "") if existing else ""))
            for h in headers
        }
        if not rid:
            ids = {r.get("id") or "" for r in rows}
            rid = next_id(ENTITY_PREFIX[entity], ids)
            row["id"] = rid
            if "sort_order" in headers and not row.get("sort_order"):
                row["sort_order"] = _next_sort(rows)
            rows.append(row)
        else:
            rows = [row if r.get("id") == rid else r for r in rows]
            if not existing:
                rows.append(row)
        data[entity] = rows
        self._save_tree(data, [entity])
        return {"ok": True, "id": rid, "row": row}

    def _upsert_study(
        self,
        data: dict[str, list[dict[str, str]]],
        rows: list[dict[str, str]],
        payload: dict[str, Any],
        existing: dict[str, str] | None,
    ) -> dict[str, Any]:
        title = str(payload.get("title") or (existing or {}).get("title") or "").strip()
        if not title:
            return {"ok": False, "error": "title required"}
        rid = str(payload.get("id") or "").strip()
        if not rid:
            slug = re.sub(r"[^A-Za-z0-9]+", "", title.upper())[:12] or "STUDY"
            rid = f"STUDY_{slug}" if not slug.startswith("STUDY") else slug
            if not rid.startswith("STUDY_"):
                rid = f"STUDY_{rid}"
            base = rid
            n = 2
            ids = {r.get("id") for r in rows}
            while rid in ids:
                rid = f"{base}_{n}"
                n += 1
        notes = str(
            payload.get("notes_rel_path")
            or (existing or {}).get("notes_rel_path")
            or slug_filename(title)
        ).strip()
        row = {
            "id": rid,
            "title": title,
            "notes_rel_path": notes,
            "sort_order": str(
                payload.get("sort_order")
                or (existing or {}).get("sort_order")
                or _next_sort(rows)
            ),
            "active": str(payload.get("active", (existing or {}).get("active", "1"))),
        }
        if existing:
            data["studies"] = [row if r.get("id") == rid else r for r in rows]
        else:
            rows.append(row)
            data["studies"] = rows
        self._save_tree(data, ["studies"])
        return {"ok": True, "id": rid, "row": row}

    def _upsert_palace(
        self,
        data: dict[str, list[dict[str, str]]],
        rows: list[dict[str, str]],
        payload: dict[str, Any],
        existing: dict[str, str] | None,
    ) -> dict[str, Any]:
        study_id = str(
            payload.get("study_id") or (existing or {}).get("study_id") or ""
        ).strip()
        if not study_id:
            return {"ok": False, "error": "study_id required"}
        title = str(payload.get("title") or (existing or {}).get("title") or "").strip()
        if not title:
            return {"ok": False, "error": "title required"}
        rid = str(payload.get("id") or "").strip()
        if not rid:
            ids = {r.get("id") or "" for r in rows}
            rid = next_id("PALACE_", ids)
            num = _next_palace_number(rows, study_id)
        else:
            num = str(
                payload.get("palace_number")
                or (existing or {}).get("palace_number")
                or _next_palace_number(rows, study_id)
            )
        row = {
            "id": rid,
            "study_id": study_id,
            "palace_number": (
                num
                if not existing
                else str(
                    payload.get("palace_number")
                    or (existing or {}).get("palace_number")
                    or num
                )
            ),
            "title": title,
            "mnemonic_name": str(
                payload.get(
                    "mnemonic_name", (existing or {}).get("mnemonic_name", "")
                )
            ).strip(),
            "character_name": str(
                payload.get("character_name")
                or (existing or {}).get("character_name")
                or "(unassigned)"
            ),
            "image_rel_path": str(
                payload.get(
                    "image_rel_path",
                    (existing or {}).get("image_rel_path", ""),
                )
            ),
            "depth_slots_used": str(
                payload.get(
                    "depth_slots_used",
                    (existing or {}).get("depth_slots_used", "0"),
                )
            ),
            "image_prompt": str(
                payload.get("image_prompt", (existing or {}).get("image_prompt", ""))
            ),
            "palace_notes": str(
                payload.get("palace_notes", (existing or {}).get("palace_notes", ""))
            ),
        }
        if existing:
            data["palaces"] = [row if r.get("id") == rid else r for r in rows]
        else:
            if not payload.get("palace_number"):
                row["palace_number"] = _next_palace_number(rows, study_id)
            rows.append(row)
            data["palaces"] = rows
        self._save_tree(data, ["palaces"])
        self._sync_practice(study_id)
        return {"ok": True, "id": rid, "row": row}

    def _upsert_beast(
        self,
        data: dict[str, list[dict[str, str]]],
        rows: list[dict[str, str]],
        payload: dict[str, Any],
        existing: dict[str, str] | None,
    ) -> dict[str, Any]:
        palace_id = str(
            payload.get("palace_id") or (existing or {}).get("palace_id") or ""
        ).strip()
        if not palace_id:
            return {"ok": False, "error": "palace_id required"}
        siblings = [
            r
            for r in rows
            if r.get("palace_id") == palace_id
            and (not existing or r.get("id") != existing.get("id"))
        ]
        if not existing and len(siblings) >= 5:
            return {"ok": False, "error": "Palace may have at most 5 beasts"}
        peg = str(
            payload.get("peg_code") or (existing or {}).get("peg_code") or ""
        ).strip()
        if peg.isdigit():
            return {"ok": False, "error": "peg_code must not be numeric"}
        rid = str(payload.get("id") or "").strip()
        if not rid:
            ids = {r.get("id") or "" for r in rows}
            rid = next_id("BEAST_", ids)
        row = {
            "id": rid,
            "palace_id": palace_id,
            "peg_code": peg,
            "beast_name": str(
                payload.get("beast_name") or (existing or {}).get("beast_name") or ""
            ),
            "beast_source": str(
                payload.get("beast_source")
                or (existing or {}).get("beast_source")
                or ""
            ),
            "sensory_channel": str(
                payload.get("sensory_channel")
                or (existing or {}).get("sensory_channel")
                or ""
            ),
            "is_smashed": "0",
            "sort_order": str(
                payload.get("sort_order")
                or (existing or {}).get("sort_order")
                or _next_sort(siblings)
            ),
            "beast_notes": (
                str(payload.get("beast_notes") or "")
                if "beast_notes" in payload
                else str((existing or {}).get("beast_notes") or "")
            ),
        }
        if existing:
            data["beasts"] = [row if r.get("id") == rid else r for r in rows]
        else:
            rows.append(row)
            data["beasts"] = rows
        palace = next((p for p in data["palaces"] if p.get("id") == palace_id), None)
        self._save_tree(data, ["beasts"])
        if palace:
            self._sync_practice(palace.get("study_id") or "")
        return {"ok": True, "id": rid, "row": row}

    def _upsert_atom(
        self,
        data: dict[str, list[dict[str, str]]],
        rows: list[dict[str, str]],
        payload: dict[str, Any],
        existing: dict[str, str] | None,
    ) -> dict[str, Any]:
        beast_id = str(
            payload.get("beast_id") or (existing or {}).get("beast_id") or ""
        ).strip()
        if not beast_id:
            return {"ok": False, "error": "beast_id required"}
        rid = str(payload.get("id") or "").strip()
        if not rid:
            ids = {r.get("id") or "" for r in rows}
            rid = next_id("ATOM_", ids)
        if any(
            r.get("beast_id") == beast_id and (r.get("id") or "") != rid for r in rows
        ):
            return {"ok": False, "error": "Beast may carry only one Knowledge Atom."}
        requested_kind = str(payload.get("kind") or "single").strip().lower()
        if requested_kind in ("zoned", "subtopic"):
            return {
                "ok": False,
                "error": "Beast cannot carry a zoned Knowledge Atom.",
            }
        kind = "single"
        concept = str(payload.get("concept", (existing or {}).get("concept", "")))
        raw_keywords = str(
            payload.get("keywords", (existing or {}).get("keywords", ""))
        )
        mnemonic_content_changed = not existing or (
            concept != str(existing.get("concept", ""))
            or raw_keywords != str(existing.get("keywords", ""))
        )
        if mnemonic_content_changed:
            mnemonic_error = validate_atom_mnemonics(concept, raw_keywords)
            if mnemonic_error:
                return {"ok": False, "error": mnemonic_error}
            keywords = normalize_atom_keywords(raw_keywords)
        else:
            # Editing unrelated fields must not rewrite or reject a legacy atom.
            keywords = str(existing.get("keywords", ""))
        row = {
            "id": rid,
            "beast_id": beast_id,
            "kind": kind,
            "zone": "",
            "zone_label": "",
            "concept": concept,
            "keywords": keywords,
            "note": str(payload.get("note", (existing or {}).get("note", ""))),
            "story": str(payload.get("story", (existing or {}).get("story", ""))),
            "ipa": str(payload.get("ipa", (existing or {}).get("ipa", ""))),
            "sort_order": str(
                payload.get("sort_order")
                or (existing or {}).get("sort_order")
                or _next_sort([r for r in rows if r.get("beast_id") == beast_id])
            ),
            "character": str(payload.get("character", (existing or {}).get("character", ""))),
            "justification": str(payload.get("justification", (existing or {}).get("justification", ""))),
        }
        trial = [
            row if r.get("id") == rid else r
            for r in rows
            if r.get("beast_id") == beast_id or r.get("id") == rid
        ]
        if not existing:
            trial = [r for r in rows if r.get("beast_id") == beast_id] + [row]
        else:
            trial = [
                row if r.get("id") == rid else r
                for r in rows
                if r.get("beast_id") == beast_id
            ]
        err = validate_beast_atoms(trial)
        if err:
            return {"ok": False, "error": err}
        if existing:
            data["atoms"] = [row if r.get("id") == rid else r for r in rows]
        else:
            rows.append(row)
            data["atoms"] = rows
        beast = next((b for b in data["beasts"] if b.get("id") == beast_id), None)
        palace = None
        if beast:
            palace = next(
                (p for p in data["palaces"] if p.get("id") == beast.get("palace_id")),
                None,
            )
        self._save_tree(data, ["atoms"])
        if palace:
            self._sync_practice(palace.get("study_id") or "")
        return {
            "ok": True,
            "id": rid,
            "row": row,
        }

    def _upsert_plan(
        self,
        data: dict[str, list[dict[str, str]]],
        rows: list[dict[str, str]],
        payload: dict[str, Any],
        existing: dict[str, str] | None,
    ) -> dict[str, Any]:
        study_id = str(
            payload.get("study_id") or (existing or {}).get("study_id") or ""
        ).strip()
        if not study_id:
            return {"ok": False, "error": "study_id required"}
        if not existing:
            active = [
                r
                for r in rows
                if r.get("study_id") == study_id and r.get("active", "1") != "0"
            ]
            if active:
                return {"ok": False, "error": "Study already has an active plan"}
        rid = str(payload.get("id") or "").strip()
        if not rid:
            ids = {r.get("id") or "" for r in rows}
            rid = next_id("PLAN_", ids)
        row = {
            "id": rid,
            "study_id": study_id,
            "title": str(
                payload.get("title") or (existing or {}).get("title") or "Study Plan"
            ),
            "sort_order": str(
                payload.get("sort_order") or (existing or {}).get("sort_order") or "1"
            ),
            "active": str(payload.get("active", (existing or {}).get("active", "1"))),
        }
        if existing:
            data["plans"] = [row if r.get("id") == rid else r for r in rows]
        else:
            rows.append(row)
            data["plans"] = rows
        self._save_tree(data, ["plans"])
        self._sync_plans(study_id)
        return {"ok": True, "id": rid, "row": row}

    def _upsert_plan_item(
        self,
        data: dict[str, list[dict[str, str]]],
        rows: list[dict[str, str]],
        payload: dict[str, Any],
        existing: dict[str, str] | None,
    ) -> dict[str, Any]:
        plan_id = str(
            payload.get("plan_id") or (existing or {}).get("plan_id") or ""
        ).strip()
        if not plan_id:
            return {"ok": False, "error": "plan_id required"}
        rid = str(payload.get("id") or "").strip()
        if not rid:
            ids = {r.get("id") or "" for r in rows}
            rid = next_id("PITEM_", ids)
        row = {
            "id": rid,
            "plan_id": plan_id,
            "section_path": str(
                payload.get("section_path")
                or (existing or {}).get("section_path")
                or "Backlog"
            ),
            "text": str(payload.get("text") or (existing or {}).get("text") or ""),
            "checked": str(
                payload.get("checked", (existing or {}).get("checked", "0"))
            ),
            "sort_order": str(
                payload.get("sort_order")
                or (existing or {}).get("sort_order")
                or _next_sort([r for r in rows if r.get("plan_id") == plan_id])
            ),
        }
        if existing:
            data["plan_items"] = [row if r.get("id") == rid else r for r in rows]
        else:
            rows.append(row)
            data["plan_items"] = rows
        plan = next((p for p in data["plans"] if p.get("id") == plan_id), None)
        self._save_tree(data, ["plan_items"])
        if plan:
            self._sync_plans(plan.get("study_id") or "")
        return {"ok": True, "id": rid, "row": row}

    def delete(self, entity: str, entity_id: str) -> dict[str, Any]:
        entity_id = (entity_id or "").strip()
        if not entity_id or entity not in ENTITY_HEADERS:
            return {"ok": False, "error": "invalid delete"}
        data = self._load_tree(mutable=True)
        study_id = ""

        if entity == "studies":
            study_id = entity_id
            palace_ids = {
                p["id"]
                for p in data["palaces"]
                if p.get("study_id") == entity_id and p.get("id")
            }
            beast_ids = {
                b["id"]
                for b in data["beasts"]
                if b.get("palace_id") in palace_ids and b.get("id")
            }
            plan_ids = {
                p["id"]
                for p in data["plans"]
                if p.get("study_id") == entity_id and p.get("id")
            }
            data["studies"] = [r for r in data["studies"] if r.get("id") != entity_id]
            data["palaces"] = [
                r for r in data["palaces"] if r.get("id") not in palace_ids
            ]
            data["palace_images"] = [
                r
                for r in data.get("palace_images", [])
                if r.get("palace_id") not in palace_ids
            ]
            data["study_images"] = [
                r
                for r in data.get("study_images", [])
                if r.get("study_id") != entity_id
            ]
            data["beasts"] = [r for r in data["beasts"] if r.get("id") not in beast_ids]
            data["atoms"] = [
                r for r in data["atoms"] if r.get("beast_id") not in beast_ids
            ]
            data["plans"] = [r for r in data["plans"] if r.get("id") not in plan_ids]
            data["plan_items"] = [
                r for r in data["plan_items"] if r.get("plan_id") not in plan_ids
            ]
            data["plan_resources"] = [
                r for r in data["plan_resources"] if r.get("plan_id") not in plan_ids
            ]
        elif entity == "palaces":
            palace = next(
                (p for p in data["palaces"] if p.get("id") == entity_id), None
            )
            study_id = (palace or {}).get("study_id") or ""
            beast_ids = {
                b["id"]
                for b in data["beasts"]
                if b.get("palace_id") == entity_id and b.get("id")
            }
            data["palaces"] = [r for r in data["palaces"] if r.get("id") != entity_id]
            data["palace_images"] = [
                r
                for r in data.get("palace_images", [])
                if r.get("palace_id") != entity_id
            ]
            data["beasts"] = [r for r in data["beasts"] if r.get("id") not in beast_ids]
            data["atoms"] = [
                r for r in data["atoms"] if r.get("beast_id") not in beast_ids
            ]
        elif entity == "beasts":
            beast = next((b for b in data["beasts"] if b.get("id") == entity_id), None)
            palace = None
            if beast:
                palace = next(
                    (
                        p
                        for p in data["palaces"]
                        if p.get("id") == beast.get("palace_id")
                    ),
                    None,
                )
            study_id = (palace or {}).get("study_id") or ""
            data["beasts"] = [r for r in data["beasts"] if r.get("id") != entity_id]
            data["atoms"] = [r for r in data["atoms"] if r.get("beast_id") != entity_id]
        elif entity == "atoms":
            atom = next((a for a in data["atoms"] if a.get("id") == entity_id), None)
            beast = None
            if atom:
                beast = next(
                    (b for b in data["beasts"] if b.get("id") == atom.get("beast_id")),
                    None,
                )
            palace = None
            if beast:
                palace = next(
                    (
                        p
                        for p in data["palaces"]
                        if p.get("id") == beast.get("palace_id")
                    ),
                    None,
                )
            study_id = (palace or {}).get("study_id") or ""
            data["atoms"] = [r for r in data["atoms"] if r.get("id") != entity_id]
        elif entity == "plans":
            plan = next((p for p in data["plans"] if p.get("id") == entity_id), None)
            study_id = (plan or {}).get("study_id") or ""
            data["plans"] = [r for r in data["plans"] if r.get("id") != entity_id]
            data["plan_items"] = [
                r for r in data["plan_items"] if r.get("plan_id") != entity_id
            ]
            data["plan_resources"] = [
                r for r in data["plan_resources"] if r.get("plan_id") != entity_id
            ]
        elif entity == "plan_items":
            item = next(
                (r for r in data["plan_items"] if r.get("id") == entity_id), None
            )
            plan = None
            if item:
                plan = next(
                    (p for p in data["plans"] if p.get("id") == item.get("plan_id")),
                    None,
                )
            study_id = (plan or {}).get("study_id") or ""
            data["plan_items"] = [
                r for r in data["plan_items"] if r.get("id") != entity_id
            ]
        elif entity == "entertainment":
            drop = entertainment_drop_ids(data.get("entertainment", []), entity_id)
            data["entertainment"] = [
                r
                for r in data.get("entertainment", [])
                if (r.get("id") or "") not in drop
            ]
        else:
            data[entity] = [r for r in data.get(entity, []) if r.get("id") != entity_id]

        if entity == "entertainment":
            self._save_tree(data, ["entertainment"])
        else:
            self._save_tree(data)
        if entity in ("studies", "palaces", "beasts", "atoms"):
            self._sync_practice(study_id)
        if entity in ("studies", "plans", "plan_items"):
            self._sync_plans(study_id)
        return {"ok": True, "id": entity_id}

    def quick_image(
        self, palace_id: str, desktop: Path | None = None
    ) -> dict[str, Any]:
        palace_id = (palace_id or "").strip()
        data = self._load_tree(mutable=True)
        palace = next((p for p in data["palaces"] if p.get("id") == palace_id), None)
        if not palace:
            return {"ok": False, "error": "unknown palace_id"}
        desk = desktop or Path.home() / "OneDrive" / "Desktop"
        if not desk.is_dir():
            desk = Path.home() / "Desktop"
        candidates: list[Path] = []
        for pat in ("*.png", "*.jpg", "*.jpeg", "*.webp"):
            candidates.extend(desk.glob(pat))
        if not candidates:
            return {"ok": False, "error": "no image on Desktop"}
        newest = max(candidates, key=lambda p: p.stat().st_mtime)
        study = next(
            (s for s in data["studies"] if s.get("id") == palace.get("study_id")),
            None,
        )
        slug = slug_filename(
            (study or {}).get("notes_rel_path") or palace.get("study_id") or "study"
        )
        num = palace.get("palace_number") or "1"
        ext = newest.suffix.lower() or ".png"
        dest_dir = self.output_dir / "practice" / "images" / slug
        dest_dir.mkdir(parents=True, exist_ok=True)
        dest = dest_dir / f"{num}{ext}"
        shutil.copy2(newest, dest)
        rel = f"practice/images/{slug}/{num}{ext}"
        new_palaces = []
        for p in data["palaces"]:
            if p.get("id") == palace_id:
                pp = dict(p)
                pp["image_rel_path"] = rel
                new_palaces.append(pp)
            else:
                new_palaces.append(p)
        data["palaces"] = new_palaces
        self._save_tree(data, ["palaces"])
        self._sync_practice(palace.get("study_id") or "")
        return {
            "ok": True,
            "palace_id": palace_id,
            "image_rel_path": rel,
            "source": str(newest),
        }

    def regen_all(self) -> dict[str, Any]:
        import subprocess
        import sys

        py_dir = Path(__file__).resolve().parent
        results = []
        for script, args in (
            (
                "study_practice_md.py",
                [
                    "--data-dir",
                    str(self.data_dir),
                    "--output-dir",
                    str(self.output_dir),
                    "--sync-all",
                ],
            ),
            (
                "study_plans_md.py",
                [
                    "--data-dir",
                    str(self.data_dir),
                    "--output-dir",
                    str(self.output_dir),
                    "--studies-root",
                    str(self.studies_root or self.data_dir.parent / "studies"),
                    "--sync-all",
                ],
            ),
        ):
            cmd = [sys.executable, str(py_dir / script), *args]
            try:
                r = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
                results.append(
                    {
                        "script": script,
                        "ok": r.returncode == 0,
                        "stdout": (r.stdout or "")[-500:],
                        "stderr": (r.stderr or "")[-500:],
                    }
                )
            except Exception as e:
                results.append({"script": script, "ok": False, "error": str(e)})
        return {"ok": all(x.get("ok") for x in results), "results": results}
