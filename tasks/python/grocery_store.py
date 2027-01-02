"""CSV store for the Tasks Groceries view (items / brands / cart)."""

from __future__ import annotations

import json
import os
import re
import threading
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
    "every_3d",
    "weekly",
    "biweekly",
    "monthly",
    "bimonthly",
    "quarterly",
    "biannual",
    "yearly",
)
GROCERY_RECURRENCE_LABELS = {
    "every_3d": "Every 3 days",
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
        "highlighted_brand_id",
        "category",
        "show_brand_seal",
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
        "health_score",
        "health_domain",
        "health_reason",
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
    "grocery_supermarkets": [
        "id",
        "name",
        "branch",
        "min_order",
        "free_delivery_min",
        "delivery_fee",
        "ifood_club",
        "delivery_note",
        "cheap_score",
        "cheap_reason",
        "logo_url",
        "favorite",
        "sort_order",
        "active",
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
    "every_3d": "every_3d",
    "every 3 days": "every_3d",
    "3 days": "every_3d",
    "3d": "every_3d",
    "a cada 3 dias": "every_3d",
    "3 dias": "every_3d",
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


GROCERY_HEALTH_DOMAINS = (
    "food",
    "supplement",
    "personal_care",
    "household_pet",
)

GROCERY_HEALTH_METHODOLOGY: dict[str, Any] = {
    "version": "1.0",
    "title": "Standardized Grocery Health & Safety Score (0–100)",
    "summary": (
        "Every brand option is scored 0–100 across 4 domain-specific pillars "
        "(0–25 pts each). Higher scores always mean cleaner ingredients, lower "
        "processing/additive load, and lower human, pet, or household exposure risk."
    ),
    "max_score": 100,
    "pillar_max": 25,
    "grades": [
        {"grade": "A", "min": 85, "max": 100, "label": "Optimal / Cleanest choice"},
        {"grade": "B", "min": 70, "max": 84, "label": "Good everyday choice"},
        {"grade": "C", "min": 55, "max": 69, "label": "Moderate trade-offs"},
        {"grade": "D", "min": 40, "max": 54, "label": "Caution / ultra-processed or harsher"},
        {"grade": "E", "min": 0, "max": 39, "label": "Avoid / high toxicity or exposure hazard"},
    ],
    "domains": {
        "food": {
            "label": "Food & Beverages",
            "applies_to": "Pantry, fresh produce, spreads, snacks, drinks, condiments",
            "pillars": [
                {
                    "name": "Processing Level (NOVA)",
                    "max_points": 25,
                    "criteria": "Whole / single-ingredient foods (23–25) vs culinary extracts (15–20) vs ultra-processed / reconstituted blends (0–14).",
                },
                {
                    "name": "Sugar, Sweeteners & Glycemic Load",
                    "max_points": 25,
                    "criteria": "Zero added sugar & whole-food matrix (22–25); natural polyols / stevia (16–20); added sugar, maltodextrin, or sucralose (0–15).",
                },
                {
                    "name": "Fats, Sodium & Additives",
                    "max_points": 25,
                    "criteria": "Cold-pressed / virgin oils, low sodium, zero synthetic additives (21–25); palm fat, TBHQ, carrageenan, artificial dyes, or high sodium (0–18).",
                },
                {
                    "name": "Nutrient Density & Functional Value",
                    "max_points": 25,
                    "criteria": "Fiber, polyphenols, healthy fats, micronutrients, or fermentation benefits (18–25) vs empty starch / low micronutrient value (5–15).",
                },
            ],
        },
        "supplement": {
            "label": "Dietary Supplements",
            "applies_to": "Omega-3, vitamins, botanical & pre-workout powders",
            "pillars": [
                {
                    "name": "Active Form & Bioavailability",
                    "max_points": 25,
                    "criteria": "Superior bioavailable forms (e.g. TG-form DHA, D3 + K2 MK-7 in oil) (21–25) vs basic or poorly absorbed forms (10–18).",
                },
                {
                    "name": "Purity & Third-Party Testing",
                    "max_points": 25,
                    "criteria": "Independent purity/potency seals (e.g. IFOS, GMP) or 100% single-ingredient botanical (21–25).",
                },
                {
                    "name": "Excipients & Carrier Quality",
                    "max_points": 25,
                    "criteria": "Clean lipid carrier (extra-virgin olive oil) and zero artificial dyes/sweeteners (20–25) vs unnecessary fillers (10–18).",
                },
                {
                    "name": "Clinical Evidence & Safety Margin",
                    "max_points": 25,
                    "criteria": "Evidence-backed dosing within safe daily upper limits (20–25).",
                },
            ],
        },
        "personal_care": {
            "label": "Personal, Oral & Skin Care",
            "applies_to": "Skincare, sunscreen, deodorant, toothpaste, mouthwash, soap, hair & oral care",
            "pillars": [
                {
                    "name": "Ingredient Safety & Tox Profile",
                    "max_points": 25,
                    "criteria": "Modern UV filters, mild syndets, or non-irritating actives (20–25) vs harsh surfactants (SLES/SLS), cocamide DEA, or older UV filters (8–18).",
                },
                {
                    "name": "Fragrance, Irritants & Barrier Gentleness",
                    "max_points": 25,
                    "criteria": "Fragrance-free, alcohol-free, pH-balanced, or soft bristles (20–25) vs heavy fragrance, high RDA charcoal abrasion, or isothiazolinone preservatives (8–18).",
                },
                {
                    "name": "Clinical Efficacy & Proven Actives",
                    "max_points": 25,
                    "criteria": "Proven dermatological actives (niacinamide, ceramides, zinc PCA, CPC, fluoride, broad-spectrum SPF) (19–25).",
                },
                {
                    "name": "Exposure Load & Usage Safety",
                    "max_points": 25,
                    "criteria": "Leave-on dermal safety, rinse-off brevity, or mechanical safety (18–25).",
                },
            ],
        },
        "household_pet": {
            "label": "Household, Pet & Utility",
            "applies_to": "Cleaning, laundry, paper goods, food wrap, water filters, pet food/care, hardware",
            "pillars": [
                {
                    "name": "Human & Pet Toxicity / Exposure Risk",
                    "max_points": 25,
                    "criteria": "Non-toxic / water filtration (22–25) vs mild surfactants (15–20) vs BHA/BHT, pesticides, PVC plasticizers, VOC solvents, or corrosive bleach (0–13).",
                },
                {
                    "name": "Composition & Material Quality",
                    "max_points": 25,
                    "criteria": "Plant-based RSPO surfactants, pure cellulose, food-grade materials (19–25) vs petrochemical LAS, heavy metals, or synthetic antioxidants (6–17).",
                },
                {
                    "name": "Health, Hygiene & Utility Impact",
                    "max_points": 25,
                    "criteria": "Direct health protection (clean water, sanitation, vet prevention, first aid) (18–25).",
                },
                {
                    "name": "Environmental & Secondary Exposure Safety",
                    "max_points": 25,
                    "criteria": "Biodegradable, fragrance-free, low-VOC, low residue on food/skin/pets (18–25) vs persistent vapors or runoff (5–15).",
                },
            ],
        },
    },
}

GROCERY_CHEAPNESS_METHODOLOGY: dict[str, Any] = {
    "version": "1.0",
    "title": "Supermarket Cheapness & Delivery Value Score (0–100)",
    "summary": (
        "Each iFood supermarket or local store is scored 0–100 across 4 pillars "
        "(0–25 pts each) calibrated for the Nova Odessa / Sumaré / Americana region. "
        "Higher scores mean lower everyday shelf prices and better delivery economics — "
        "supermarkets are ordered cheapest-first."
    ),
    "max_score": 100,
    "pillar_max": 25,
    "grades": [
        {"grade": "A", "min": 85, "max": 100, "label": "Ultra-cheap / Atacarejo wholesale"},
        {"grade": "B", "min": 70, "max": 84, "label": "Competitive everyday supermarket"},
        {"grade": "C", "min": 55, "max": 69, "label": "Mid-range / Niche or neighborhood"},
        {"grade": "D", "min": 40, "max": 54, "label": "Pricier convenience / Gourmet"},
        {"grade": "E", "min": 0, "max": 39, "label": "Heavy convenience or 24h markup"},
    ],
    "pillars": [
        {
            "tag": "Shelf",
            "name": "Everyday Shelf Price Level",
            "max_points": 25,
            "criteria": (
                "Observed staple unit prices in iFood & RMC benchmarks: cash-and-carry "
                "atacarejos (22–25), competitive regional supermarkets (16–21), "
                "specialty/mid-upper (10–15), convenience/24h markup (0–9)."
            ),
        },
        {
            "tag": "Bulk",
            "name": "Wholesale, Loyalty & Promo Depth",
            "max_points": 25,
            "criteria": (
                "Two-tier atacado pack discounts, store loyalty apps (Meu Assaí, "
                "Meu Atacadão, Clube Arena/São Vicente, Cliente Pague Menos), and "
                "weekly feirão depth (18–25) vs fixed convenience pricing (4–12)."
            ),
        },
        {
            "tag": "Deliv",
            "name": "Delivery Fee & Clube iFood Economics",
            "max_points": 25,
            "criteria": (
                "Free scheduled delivery or Clube iFood free-shipping benefit (21–25), "
                "low local fee R$ 4–8 (17–20), moderate R$ 12–15 fee (12–16), "
                "or steep R$ 17–22+ fee (6–11)."
            ),
        },
        {
            "tag": "Min",
            "name": "Minimum Order Flexibility",
            "max_points": 25,
            "criteria": (
                "Low minimum order R$ 20–30 (23–25) or R$ 40–60 (18–22) allowing "
                "small top-ups without overspending vs R$ 70–90 (14–17) or "
                "R$ 150+ warehouse threshold (10–12)."
            ),
        },
    ],
}

_HEALTH_DOMAIN_ALIASES = {
    "food": "food",
    "foods": "food",
    "beverage": "food",
    "beverages": "food",
    "food_beverage": "food",
    "supplement": "supplement",
    "supplements": "supplement",
    "dietary_supplement": "supplement",
    "personal_care": "personal_care",
    "personal care": "personal_care",
    "skincare": "personal_care",
    "oral_care": "personal_care",
    "hygiene": "personal_care",
    "cosmetic": "personal_care",
    "household_pet": "household_pet",
    "household": "household_pet",
    "cleaning": "household_pet",
    "pet": "household_pet",
    "utility": "household_pet",
}


def normalize_health_score(raw: Any) -> str:
    if raw is None:
        return ""
    if isinstance(raw, bool):
        raise ValueError("invalid health_score")
    if isinstance(raw, (int, float)):
        val = float(raw)
    else:
        text = str(raw).strip()
        if not text or text in {"-", "—", "N/A", "n/a"}:
            return ""
        m = re.fullmatch(r"(\d+(?:[.,]\d+)?)\s*(?:/\s*100)?", text)
        if not m:
            raise ValueError(f"invalid health_score: {raw}")
        val = float(m.group(1).replace(",", "."))
    if val < 0 or val > 100:
        raise ValueError(f"health_score out of range (0-100): {raw}")
    return str(int(round(val)))


def normalize_health_domain(raw: Any) -> str:
    text = " ".join(str(raw or "").strip().lower().replace("-", "_").split())
    if not text or text in {"-", "—", "n/a"}:
        return ""
    if text in _HEALTH_DOMAIN_ALIASES:
        return _HEALTH_DOMAIN_ALIASES[text]
    compact = text.replace("_", " ")
    if compact in _HEALTH_DOMAIN_ALIASES:
        return _HEALTH_DOMAIN_ALIASES[compact]
    raise ValueError(f"invalid health_domain: {raw}")


def health_grade_for_score(raw: Any) -> str:
    norm = normalize_health_score(raw)
    if not norm:
        return ""
    score = int(norm)
    for tier in GROCERY_HEALTH_METHODOLOGY["grades"]:
        if score >= tier["min"]:
            return str(tier["grade"])
    return "E"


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
    "emporio",
    "puro",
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


def _sort_key_supermarket(row: dict[str, str]) -> tuple[int, int, int, float, int, str]:
    fav_rank = 0 if (row.get("favorite") or "0") == "1" else 1
    raw_score = (row.get("cheap_score") or "").strip()
    try:
        norm_score = normalize_health_score(raw_score)
    except ValueError:
        norm_score = ""
    has_score = 0 if norm_score else 1
    neg_score = -int(norm_score) if norm_score else 0
    raw_min = (row.get("min_order") or "").strip()
    try:
        min_val = float(raw_min) if raw_min else 999999.0
    except ValueError:
        min_val = 999999.0
    try:
        so = int(row.get("sort_order") or 0)
    except ValueError:
        so = 0
    return (fav_rank, has_score, neg_score, min_val, so, (row.get("name") or "").lower())


def resolve_highlighted_brand(
    item: dict[str, str] | None, item_brands: list[dict[str, str]]
) -> dict[str, str] | None:
    """Pick the explicit highlighted brand, else highest health_score, else first by sort order."""
    active = [b for b in (item_brands or []) if (b.get("active") or "1") != "0"]
    if not active:
        return None
    active.sort(key=_sort_key_row)
    hl_id = ((item or {}).get("highlighted_brand_id") or "").strip()
    if hl_id:
        for b in active:
            if (b.get("id") or "").strip() == hl_id:
                return b
    best: dict[str, str] | None = None
    best_score = -1
    for b in active:
        try:
            norm = normalize_health_score(b.get("health_score"))
        except ValueError:
            norm = ""
        if not norm:
            continue
        score = int(norm)
        if score > best_score:
            best_score = score
            best = b
    return best if best is not None else active[0]


def _scan_png_dir(dir_path: Path) -> tuple[list[str], str]:
    entries: list[tuple[str, int]] = []
    try:
        with os.scandir(dir_path) as it:
            for entry in it:
                name = entry.name
                if len(name) > 4 and name[-4:].lower() == ".png":
                    try:
                        if not entry.is_file():
                            continue
                        mt_ns = entry.stat().st_mtime_ns
                    except OSError:
                        continue
                    entries.append((name[:-4], mt_ns))
    except OSError:
        return ([], "0")
    entries.sort(key=lambda x: x[0])
    ids = [stem for stem, _ in entries]
    max_mtime = max((mt for _, mt in entries), default=0)
    ver = f"{len(ids)}-{max_mtime}" if ids else "0"
    return (ids, ver)


class GroceryStore:
    def __init__(self, data_dir: Path):
        self.data_dir = Path(data_dir)
        self._lock = threading.RLock()
        self._row_cache: dict[str, list[dict[str, str]]] = {}
        self._by_id: dict[str, dict[str, dict[str, str]]] = {}
        self._sig: dict[str, tuple[int, int]] = {}
        self._state_cache_sig: tuple | None = None
        self._state_cache_val: dict[str, Any] | None = None
        self._icon_ids_cache: list[str] | None = None
        self._icon_ver_cache: str = "0"
        self._icon_dir_mtime: int = -1
        self._smkt_logo_ids_cache: list[str] | None = None
        self._smkt_logo_ver_cache: str = "0"
        self._smkt_logo_dir_mtime: int = -1
        self._brand_img_ids_cache: list[str] | None = None
        self._brand_img_ver_cache: str = "0"
        self._brand_img_dir_mtime: int = -1
        self.ensure_files()

    @staticmethod
    def _file_sig(path: Path) -> tuple[int, int]:
        try:
            st = os.stat(path)
            return (st.st_mtime_ns, st.st_size)
        except OSError:
            return (-1, -1)

    @staticmethod
    def _dir_mtime_ns(path: Path) -> int:
        try:
            return os.stat(path).st_mtime_ns
        except OSError:
            return -1

    def disk_signature(self) -> tuple:
        csv_sigs = tuple(self._file_sig(self.path(k)) for k in GROCERY_HEADERS)
        icon_mt = self._dir_mtime_ns(self.data_dir / "attachments" / "grocery-icons")
        logo_mt = self._dir_mtime_ns(self.supermarket_logos_dir())
        brand_img_mt = self._dir_mtime_ns(self.brand_images_dir())
        return (*csv_sigs, icon_mt, logo_mt, brand_img_mt)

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
        with self._lock:
            path = self.path(kind)
            if not path.exists():
                write_csv(path, GROCERY_HEADERS[kind], [])
            if not TASK_STORE_CACHE:
                return read_csv(path)
            sig = self._file_sig(path)
            cached = self._row_cache.get(kind)
            if cached is not None and self._sig.get(kind) == sig:
                return [dict(r) for r in cached]
            rows = read_csv(path)
            self._remember(kind, rows)
            self._sig[kind] = sig
            self._state_cache_sig = None
            return [dict(r) for r in rows]

    def save(self, kind: str, rows: list[dict[str, Any]]) -> None:
        with self._lock:
            headers = GROCERY_HEADERS[kind]
            path = self.path(kind)
            write_csv(path, headers, rows)
            copied = [{h: str(r.get(h, "") or "") for h in headers} for r in rows]
            self._state_cache_sig = None
            if TASK_STORE_CACHE:
                self._remember(kind, copied)
                self._sig[kind] = self._file_sig(path)

    def find(self, kind: str, rid: str) -> dict[str, str] | None:
        with self._lock:
            self.load(kind)
            hit = self._by_id.get(kind, {}).get(rid)
            return dict(hit) if hit else None

    def _refresh_icon_cache(self) -> None:
        with self._lock:
            icon_dir = self.data_dir / "attachments" / "grocery-icons"
            mt = self._dir_mtime_ns(icon_dir)
            if mt < 0:
                self._icon_ids_cache = []
                self._icon_ver_cache = "0"
                self._icon_dir_mtime = -1
                return
            if self._icon_ids_cache is not None and self._icon_dir_mtime == mt:
                return
            ids, ver = _scan_png_dir(icon_dir)
            self._icon_ids_cache = ids
            self._icon_ver_cache = ver
            self._icon_dir_mtime = mt
            self._state_cache_sig = None

    def icon_ids(self) -> list[str]:
        self._refresh_icon_cache()
        return list(self._icon_ids_cache or [])

    def icon_version(self) -> str:
        self._refresh_icon_cache()
        return self._icon_ver_cache

    def supermarket_logos_dir(self) -> Path:
        return self.data_dir / "attachments" / "supermarket-logos"

    def _refresh_supermarket_logo_cache(self) -> None:
        with self._lock:
            logo_dir = self.supermarket_logos_dir()
            mt = self._dir_mtime_ns(logo_dir)
            if mt < 0:
                self._smkt_logo_ids_cache = []
                self._smkt_logo_ver_cache = "0"
                self._smkt_logo_dir_mtime = -1
                return
            if self._smkt_logo_ids_cache is not None and self._smkt_logo_dir_mtime == mt:
                return
            ids, ver = _scan_png_dir(logo_dir)
            self._smkt_logo_ids_cache = ids
            self._smkt_logo_ver_cache = ver
            self._smkt_logo_dir_mtime = mt
            self._state_cache_sig = None

    def supermarket_logo_ids(self) -> list[str]:
        self._refresh_supermarket_logo_cache()
        return list(self._smkt_logo_ids_cache or [])

    def supermarket_logo_version(self) -> str:
        self._refresh_supermarket_logo_cache()
        return self._smkt_logo_ver_cache

    def brand_images_dir(self) -> Path:
        return self.data_dir / "attachments" / "grocery-brand-images"

    def _refresh_brand_image_cache(self) -> None:
        with self._lock:
            img_dir = self.brand_images_dir()
            mt = self._dir_mtime_ns(img_dir)
            if mt < 0:
                self._brand_img_ids_cache = []
                self._brand_img_ver_cache = "0"
                self._brand_img_dir_mtime = -1
                return
            if self._brand_img_ids_cache is not None and self._brand_img_dir_mtime == mt:
                return
            ids, ver = _scan_png_dir(img_dir)
            self._brand_img_ids_cache = ids
            self._brand_img_ver_cache = ver
            self._brand_img_dir_mtime = mt
            self._state_cache_sig = None

    def brand_image_ids(self) -> list[str]:
        self._refresh_brand_image_cache()
        return list(self._brand_img_ids_cache or [])

    def brand_image_version(self) -> str:
        self._refresh_brand_image_cache()
        return self._brand_img_ver_cache

    def save_brand_image_bytes(self, brand_id: str, raw_bytes: bytes) -> Path:
        bid = (brand_id or "").strip()
        if not bid:
            raise ValueError("brand id required")
        img_dir = self.brand_images_dir()
        img_dir.mkdir(parents=True, exist_ok=True)
        out_path = img_dir / f"{bid}.png"
        try:
            import io as _io
            from PIL import Image as _Image

            im = _Image.open(_io.BytesIO(raw_bytes)).convert("RGBA")
            im.thumbnail((256, 256), _Image.Resampling.LANCZOS)
            im.save(out_path, format="PNG")
        except Exception:
            out_path.write_bytes(raw_bytes)
        self._brand_img_dir_mtime = -1
        self._state_cache_sig = None
        return out_path

    def delete_brand_image(self, brand_id: str) -> bool:
        bid = (brand_id or "").strip()
        if not bid:
            return False
        img_path = self.brand_images_dir() / f"{bid}.png"
        removed = False
        if img_path.is_file():
            try:
                img_path.unlink()
                removed = True
            except OSError:
                pass
        if removed:
            self._brand_img_dir_mtime = -1
            self._state_cache_sig = None
        return removed

    def _sorted_supermarkets(self) -> list[dict[str, str]]:
        rows = [
            r
            for r in self.load("grocery_supermarkets")
            if (r.get("active") or "1") != "0"
        ]
        rows.sort(key=_sort_key_supermarket)
        return rows

    def sync_supermarket_catalog_snapshot(self) -> None:
        logo_dir = self.supermarket_logos_dir()
        try:
            logo_dir.mkdir(parents=True, exist_ok=True)
            snap = {
                "supermarkets": self._sorted_supermarkets(),
                "supermarket_logo_ids": self.supermarket_logo_ids(),
                "supermarket_logo_version": self.supermarket_logo_version(),
                "cheapness_methodology": GROCERY_CHEAPNESS_METHODOLOGY,
            }
            (logo_dir / "_catalog.json").write_text(
                json.dumps(snap, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        except OSError:
            pass

    def save_supermarket_logo_bytes(self, smkt_id: str, raw_bytes: bytes) -> Path:
        sid = (smkt_id or "").strip()
        if not sid:
            raise ValueError("supermarket id required")
        logo_dir = self.supermarket_logos_dir()
        logo_dir.mkdir(parents=True, exist_ok=True)
        out_path = logo_dir / f"{sid}.png"
        try:
            import io as _io
            from PIL import Image as _Image

            im = _Image.open(_io.BytesIO(raw_bytes)).convert("RGBA")
            im.thumbnail((256, 256), _Image.Resampling.LANCZOS)
            canvas = _Image.new("RGBA", (256, 256), (0, 0, 0, 0))
            ox = (256 - im.width) // 2
            oy = (256 - im.height) // 2
            canvas.paste(im, (ox, oy), im)
            canvas.save(out_path, format="PNG")
        except Exception:
            out_path.write_bytes(raw_bytes)
        self._smkt_logo_dir_mtime = -1
        self._state_cache_sig = None
        self.sync_supermarket_catalog_snapshot()
        return out_path

    def state_readonly(self) -> tuple[tuple, dict[str, Any]]:
        """Return (disk_signature, cached_state_dict) without copying/sorting on cache hit."""
        with self._lock:
            if not TASK_STORE_CACHE:
                return ((), self.state())
            sig = self.disk_signature()
            if self._state_cache_val is not None and self._state_cache_sig == sig:
                return (sig, self._state_cache_val)
            val = self.state()
            new_sig = self.disk_signature()
            self._state_cache_sig = new_sig
            self._state_cache_val = val
            return (new_sig, val)

    def state(self) -> dict[str, Any]:
        with self._lock:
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
        supermarkets = self._sorted_supermarkets()
        items.sort(key=_sort_key_row)
        brands.sort(key=_sort_key_row)
        return {
            "items": items,
            "brands": brands,
            "cart": cart,
            "supermarkets": supermarkets,
            "icon_ids": self.icon_ids(),
            "icon_version": self.icon_version(),
            "brand_image_ids": self.brand_image_ids(),
            "brand_image_version": self.brand_image_version(),
            "supermarket_logo_ids": self.supermarket_logo_ids(),
            "supermarket_logo_version": self.supermarket_logo_version(),
            "stores": dict(GROCERY_STORE_LABELS),
            "recurrences": [
                {"key": k, "label": GROCERY_RECURRENCE_LABELS[k]}
                for k in GROCERY_RECURRENCES
            ],
            "health_methodology": GROCERY_HEALTH_METHODOLOGY,
            "cheapness_methodology": GROCERY_CHEAPNESS_METHODOLOGY,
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
        highlighted_brand_id = str(
            payload.get("highlighted_brand_id")
            if "highlighted_brand_id" in payload
            else (existing.get("highlighted_brand_id") if existing else "") or ""
        ).strip()
        category = str(
            payload.get("category")
            if "category" in payload
            else (existing.get("category") if existing else "") or ""
        ).strip()
        if "show_brand_seal" in payload:
            raw_seal = payload.get("show_brand_seal")
            if isinstance(raw_seal, bool):
                show_brand_seal = "1" if raw_seal else "0"
            else:
                show_brand_seal = (
                    "1"
                    if str(raw_seal or "").strip().lower() in {"1", "true", "yes"}
                    else "0"
                )
        else:
            show_brand_seal = (
                "1"
                if existing and str(existing.get("show_brand_seal") or "").strip() == "1"
                else "0"
            )

        if existing and highlighted_brand_id:
            hl_brand = self.find("grocery_brands", highlighted_brand_id)
            if (
                not hl_brand
                or (hl_brand.get("item_id") or "").strip() != rid
                or (hl_brand.get("active") or "1") == "0"
            ):
                return {"ok": False, "error": "highlighted brand not found for item"}

        if existing:
            updated = {
                **existing,
                "store": store,
                "recurrence": rec,
                "name": name,
                "notes": notes,
                "active": active,
                "highlighted_brand_id": highlighted_brand_id,
                "category": category,
                "show_brand_seal": show_brand_seal,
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
                "highlighted_brand_id": highlighted_brand_id,
                "category": category,
                "show_brand_seal": show_brand_seal,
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

        all_brands = self.load("grocery_brands")
        removed_brand_ids = [
            (r.get("id") or "").strip()
            for r in all_brands
            if r.get("item_id") == iid
        ]
        brands = [r for r in all_brands if r.get("item_id") != iid]
        self.save("grocery_brands", brands)
        for bid in removed_brand_ids:
            self.delete_brand_image(bid)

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
        raw_health_score = payload.get("health_score") if "health_score" in payload else (existing.get("health_score") if existing else "")
        try:
            health_score = normalize_health_score(raw_health_score)
        except ValueError as exc:
            return {"ok": False, "error": str(exc)}
        raw_health_domain = payload.get("health_domain") if "health_domain" in payload else (existing.get("health_domain") if existing else "")
        try:
            health_domain = normalize_health_domain(raw_health_domain)
        except ValueError as exc:
            return {"ok": False, "error": str(exc)}
        health_reason = " ".join(str(payload.get("health_reason") if "health_reason" in payload else (existing.get("health_reason") if existing else "") or "").split())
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
                "health_score": health_score,
                "health_domain": health_domain,
                "health_reason": health_reason,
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
                "health_score": health_score,
                "health_domain": health_domain,
                "health_reason": health_reason,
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
        self.delete_brand_image(bid)

        items = self.load("grocery_items")
        items_changed = False
        for it in items:
            if (it.get("highlighted_brand_id") or "").strip() == bid:
                it["highlighted_brand_id"] = ""
                items_changed = True
        if items_changed:
            self.save("grocery_items", items)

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
            brand = resolve_highlighted_brand(item, item_brands)
            if brand:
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

    def upsert_supermarket(self, payload: dict[str, Any]) -> dict[str, Any]:
        rows = self.load("grocery_supermarkets")
        rid = (payload.get("id") or "").strip()
        existing = next((r for r in rows if r.get("id") == rid), None) if rid else None

        if rid and not existing:
            return {"ok": False, "error": "supermarket not found"}

        raw_name = payload.get("name") if "name" in payload else (existing.get("name") if existing else "")
        name = " ".join(str(raw_name or "").split())
        if not name:
            return {"ok": False, "error": "name required"}

        branch = " ".join(
            str(
                payload.get("branch")
                if "branch" in payload
                else (existing.get("branch") if existing else "") or ""
            ).split()
        )

        raw_min = payload.get("min_order") if "min_order" in payload else (existing.get("min_order") if existing else "")
        try:
            min_order = normalize_price(raw_min)
        except ValueError as exc:
            return {"ok": False, "error": f"invalid min_order: {exc}"}

        raw_free = (
            payload.get("free_delivery_min")
            if "free_delivery_min" in payload
            else (existing.get("free_delivery_min") if existing else "")
        )
        try:
            free_delivery_min = normalize_price(raw_free)
        except ValueError as exc:
            return {"ok": False, "error": f"invalid free_delivery_min: {exc}"}

        raw_fee = (
            payload.get("delivery_fee")
            if "delivery_fee" in payload
            else (existing.get("delivery_fee") if existing else "")
        )
        try:
            delivery_fee = normalize_price(raw_fee)
        except ValueError as exc:
            return {"ok": False, "error": f"invalid delivery_fee: {exc}"}

        if "ifood_club" in payload:
            raw_club = payload.get("ifood_club")
            if isinstance(raw_club, bool):
                ifood_club = "1" if raw_club else "0"
            else:
                ifood_club = "1" if str(raw_club or "").strip().lower() in {"1", "true", "yes", "sim"} else "0"
        else:
            ifood_club = "1" if (existing and (existing.get("ifood_club") or "0") == "1") else "0"

        if ifood_club == "1":
            delivery_fee = "0.00"

        delivery_note = " ".join(
            str(
                payload.get("delivery_note")
                if "delivery_note" in payload
                else (existing.get("delivery_note") if existing else "") or ""
            ).split()
        )

        raw_score = payload.get("cheap_score") if "cheap_score" in payload else (existing.get("cheap_score") if existing else "")
        try:
            cheap_score = normalize_health_score(raw_score)
        except ValueError as exc:
            return {"ok": False, "error": f"invalid cheap_score: {exc}"}

        cheap_reason = " ".join(
            str(
                payload.get("cheap_reason")
                if "cheap_reason" in payload
                else (existing.get("cheap_reason") if existing else "") or ""
            ).split()
        )

        logo_url = str(
            payload.get("logo_url")
            if "logo_url" in payload
            else (existing.get("logo_url") if existing else "") or ""
        ).strip()

        if "favorite" in payload:
            raw_fav = payload.get("favorite")
            if isinstance(raw_fav, bool):
                favorite = "1" if raw_fav else "0"
            else:
                favorite = (
                    "1"
                    if str(raw_fav or "").strip().lower() in {"1", "true", "yes", "sim"}
                    else "0"
                )
        else:
            favorite = "1" if (existing and (existing.get("favorite") or "0") == "1") else "0"

        active = str(
            payload.get("active")
            if "active" in payload
            else (existing.get("active") if existing else "1") or "1"
        ).strip()

        if existing:
            updated = {
                **existing,
                "name": name,
                "branch": branch,
                "min_order": min_order,
                "free_delivery_min": free_delivery_min,
                "delivery_fee": delivery_fee,
                "ifood_club": ifood_club,
                "delivery_note": delivery_note,
                "cheap_score": cheap_score,
                "cheap_reason": cheap_reason,
                "logo_url": logo_url,
                "favorite": favorite,
                "active": active,
            }
            out = [updated if r.get("id") == rid else r for r in rows]
            self.save("grocery_supermarkets", out)
            smkt_row = updated
        else:
            smkt_row = {
                "id": next_id("SMKT_", rows),
                "name": name,
                "branch": branch,
                "min_order": min_order,
                "free_delivery_min": free_delivery_min,
                "delivery_fee": delivery_fee,
                "ifood_club": ifood_club,
                "delivery_note": delivery_note,
                "cheap_score": cheap_score,
                "cheap_reason": cheap_reason,
                "logo_url": logo_url,
                "favorite": favorite,
                "sort_order": next_sort(rows),
                "active": active,
            }
            rows.append(smkt_row)
            self.save("grocery_supermarkets", rows)

        self.sync_supermarket_catalog_snapshot()
        return {"ok": True, "supermarket": smkt_row, "state": self.state()}

    def delete_supermarket(self, smkt_id: str) -> dict[str, Any]:
        sid = (smkt_id or "").strip()
        rows = self.load("grocery_supermarkets")
        kept = [r for r in rows if r.get("id") != sid]
        if len(kept) == len(rows):
            return {"ok": False, "error": "supermarket not found"}
        self.save("grocery_supermarkets", kept)
        logo_file = self.supermarket_logos_dir() / f"{sid}.png"
        if logo_file.is_file():
            try:
                logo_file.unlink()
                self._smkt_logo_dir_mtime = -1
                self._state_cache_sig = None
            except OSError:
                pass
        self.sync_supermarket_catalog_snapshot()
        return {"ok": True, "deleted": sid, "state": self.state()}
