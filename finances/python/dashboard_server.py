"""Local finance cockpit server: static output/ + PATCH budgets.csv + notes."""

from __future__ import annotations

import argparse
import copy
import csv
import json
import os
import re
import sys
import threading
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse

sys.path.insert(0, str(Path(__file__).resolve().parent))
from data_aggregator import configure_paths, parse_decimal  # noqa: E402
import data_aggregator as _agg  # noqa: E402

PORT = 8765
BUDGET_HEADERS = ["year_month", "category_id", "planned_amount", "spent_amount"]
YEAR_MONTH_RE = re.compile(r"^\d{4}-\d{2}$")
NOTES_FILENAME = "general_notes.txt"
NOTES_MAX_BYTES = 200_000
PORTFOLIO_FILENAME = "portfolio_allocation.json"
FINANCE_SERVER_CACHE = os.environ.get("FINANCE_SERVER_CACHE", "1").strip().lower() not in (
    "0",
    "false",
    "no",
)
_CACHE_LOCK = threading.Lock()
_FILE_CACHE: dict[tuple[str, str], tuple[int, int, object]] = {}


def _cache_get(kind: str, path: Path):
    if not FINANCE_SERVER_CACHE:
        return False, None
    key = (kind, str(path.resolve()))
    try:
        st = path.stat()
    except OSError:
        with _CACHE_LOCK:
            _FILE_CACHE.pop(key, None)
        return False, None
    sig = (st.st_mtime_ns, st.st_size)
    with _CACHE_LOCK:
        ent = _FILE_CACHE.get(key)
        if ent is not None and ent[0] == sig[0] and ent[1] == sig[1]:
            return True, copy.deepcopy(ent[2])
    return False, None


def _cache_put(kind: str, path: Path, value: object) -> None:
    if not FINANCE_SERVER_CACHE:
        return
    key = (kind, str(path.resolve()))
    try:
        st = path.stat()
    except OSError:
        with _CACHE_LOCK:
            _FILE_CACHE.pop(key, None)
        return
    with _CACHE_LOCK:
        _FILE_CACHE[key] = (st.st_mtime_ns, st.st_size, copy.deepcopy(value))


def invalidate_finance_cache() -> None:
    with _CACHE_LOCK:
        _FILE_CACHE.clear()
PORTFOLIO_CATEGORIES = [
    {
        "id": "brl_sovereign_bank",
        "name": "BRL Sovereign & Bank Debt",
        "target_pct": 70,
        "color": "#3498db",
        "hint": "Tesouro Selic/IPCA+, CDBs (FGC)",
    },
    {
        "id": "usd_conservative",
        "name": "USD Conservative Assets",
        "target_pct": 20,
        "color": "#2ecc71",
        "hint": "T-Bills, SGOV ETF (BRL eq.)",
    },
    {
        "id": "brl_corporate",
        "name": "BRL Corporate Debt",
        "target_pct": 10,
        "color": "#f39c12",
        "hint": "Debêntures",
    },
]


def format_csv_decimal(num: float) -> str:
    return f"{float(num):.2f}".replace(".", ",")


def load_budgets(path: Path) -> list[dict]:
    hit, cached = _cache_get("budgets", path)
    if hit:
        return cached  # type: ignore[return-value]
    if not path.exists():
        return []
    with path.open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    _cache_put("budgets", path, rows)
    return copy.deepcopy(rows)


def save_budgets(path: Path, rows: list[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(
            f,
            fieldnames=BUDGET_HEADERS,
            quoting=csv.QUOTE_MINIMAL,
            lineterminator="\n",
        )
        w.writeheader()
        for r in rows:
            w.writerow({h: r.get(h, "") for h in BUDGET_HEADERS})
    _cache_put("budgets", path, rows)


def patch_budget(year_month: str, category_id: str, planned_raw) -> dict:
    if not YEAR_MONTH_RE.match(year_month or ""):
        return {"ok": False, "error": "year_month must be YYYY-MM", "status": 400}
    category_id = (category_id or "").strip()
    if not category_id:
        return {"ok": False, "error": "category_id required", "status": 400}

    planned = parse_decimal(planned_raw)
    if planned < 0:
        return {"ok": False, "error": "planned_amount must be >= 0", "status": 400}

    path = _agg.DATA / "budgets.csv"
    rows = load_budgets(path)
    found = False
    planned_fmt = format_csv_decimal(planned)
    for row in rows:
        if (
            row.get("year_month") == year_month
            and row.get("category_id") == category_id
        ):
            row["planned_amount"] = planned_fmt
            found = True
            break
    if not found:
        return {
            "ok": False,
            "error": f"No budget for {year_month} / {category_id}",
            "status": 404,
        }

    save_budgets(path, rows)
    return {"ok": True, "planned_amount": planned_fmt, "status": 200}


def load_cards() -> list[dict]:
    path = _agg.DATA / "credit_cards.csv"
    hit, cached = _cache_get("cards", path)
    if hit:
        return cached  # type: ignore[return-value]
    if not path.exists():
        return []
    with path.open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    out = []
    for c in rows:
        cid = (c.get("id") or "").strip()
        if not cid:
            continue
        out.append(
            {
                "id": cid,
                "name": c.get("name") or cid,
                "limit": c.get("limit") or "",
                "current_spent": c.get("current_spent") or "",
                "closing_day": str(c.get("closing_day") or "1").strip() or "1",
                "due_day": str(c.get("due_day") or "").strip(),
            }
        )
    _cache_put("cards", path, out)
    return copy.deepcopy(out)


def notes_path() -> Path:
    return _agg.DATA / NOTES_FILENAME


def load_notes() -> str:
    path = notes_path()
    hit, cached = _cache_get("notes", path)
    if hit:
        return str(cached)
    if not path.exists():
        return ""
    try:
        txt = path.read_text(encoding="utf-8")
    except OSError:
        return ""
    _cache_put("notes", path, txt)
    return txt


def save_notes(text) -> dict:
    if text is None:
        text = ""
    if not isinstance(text, str):
        text = str(text)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    if len(text.encode("utf-8")) > NOTES_MAX_BYTES:
        return {"ok": False, "error": "Notes too large", "status": 400}
    path = notes_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8", newline="\n")
    _cache_put("notes", path, text)
    return {"ok": True, "status": 200}


def portfolio_path() -> Path:
    return _agg.DATA / PORTFOLIO_FILENAME


def _build_portfolio_payload(raw_amounts: dict | None = None) -> dict:
    amounts = raw_amounts if isinstance(raw_amounts, dict) else {}
    categories = []
    for cat in PORTFOLIO_CATEGORIES:
        cid = cat["id"]
        val = parse_decimal(amounts.get(cid, 0))
        if val < 0:
            val = 0.0
        categories.append(
            {
                "id": cid,
                "name": cat["name"],
                "target_pct": cat["target_pct"],
                "color": cat["color"],
                "hint": cat["hint"],
                "amount": round(val, 2),
            }
        )
    return {"categories": categories}


def load_portfolio() -> dict:
    path = portfolio_path()
    hit, cached = _cache_get("portfolio", path)
    if hit:
        return cached  # type: ignore[return-value]
    if not path.exists():
        return _build_portfolio_payload({})
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return _build_portfolio_payload({})
    if isinstance(data, dict) and isinstance(data.get("amounts"), dict):
        res = _build_portfolio_payload(data["amounts"])
    elif isinstance(data, dict) and isinstance(data.get("categories"), list):
        mapped = {
            c.get("id"): c.get("amount", 0)
            for c in data["categories"]
            if isinstance(c, dict) and c.get("id")
        }
        res = _build_portfolio_payload(mapped)
    else:
        res = _build_portfolio_payload({})
    _cache_put("portfolio", path, res)
    return copy.deepcopy(res)


def save_portfolio(raw_amounts) -> dict:
    if not isinstance(raw_amounts, dict):
        return {"ok": False, "error": "amounts object required", "status": 400}
    cleaned: dict[str, float] = {}
    for cat in PORTFOLIO_CATEGORIES:
        cid = cat["id"]
        raw_val = raw_amounts.get(cid, 0)
        val = parse_decimal(raw_val)
        if val < 0:
            return {
                "ok": False,
                "error": f"{cat['name']} amount must be >= 0",
                "status": 400,
            }
        cleaned[cid] = round(val, 2)
    path = portfolio_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps({"amounts": cleaned}, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
        newline="\n",
    )
    payload = _build_portfolio_payload(cleaned)
    _cache_put("portfolio", path, payload)
    return {"ok": True, "portfolio": copy.deepcopy(payload), "status": 200}


class DashboardHandler(SimpleHTTPRequestHandler):
    def __init__(self, *args, directory: str | None = None, **kwargs):
        super().__init__(*args, directory=directory, **kwargs)

    def end_headers(self):
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def do_GET(self):
        parsed = urlparse(self.path)
        # /health matches Tasks/Palace; /api/health kept for older clients.
        if parsed.path in ("/health", "/api/health"):
            self._json(200, {"ok": True})
            return
        if parsed.path == "/api/budgets":
            path = _agg.DATA / "budgets.csv"
            self._json(200, {"ok": True, "budgets": load_budgets(path)})
            return
        if parsed.path == "/api/cards":
            self._json(200, {"ok": True, "cards": load_cards()})
            return
        if parsed.path == "/api/notes":
            self._json(200, {"ok": True, "text": load_notes()})
            return
        if parsed.path == "/api/portfolio":
            self._json(200, {"ok": True, "portfolio": load_portfolio()})
            return
        super().do_GET()

    def do_OPTIONS(self):
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, PUT, PATCH, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.end_headers()

    def do_PUT(self):
        parsed = urlparse(self.path)
        if parsed.path not in ("/api/notes", "/api/portfolio"):
            self._json(404, {"ok": False, "error": "Not found"})
            return
        length = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(length) if length else b"{}"
        try:
            body = json.loads(raw.decode("utf-8") or "{}")
        except json.JSONDecodeError:
            self._json(400, {"ok": False, "error": "Invalid JSON"})
            return
        if parsed.path == "/api/portfolio":
            result = save_portfolio(body.get("amounts"))
        else:
            result = save_notes(body.get("text", ""))
        status = int(result.pop("status", 200))
        self._json(status, result)

    def do_PATCH(self):
        parsed = urlparse(self.path)
        if parsed.path != "/api/budgets":
            self._json(404, {"ok": False, "error": "Not found"})
            return
        length = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(length) if length else b"{}"
        try:
            body = json.loads(raw.decode("utf-8") or "{}")
        except json.JSONDecodeError:
            self._json(400, {"ok": False, "error": "Invalid JSON"})
            return
        result = patch_budget(
            str(body.get("year_month", "")),
            str(body.get("category_id", "")),
            body.get("planned_amount"),
        )
        status = int(result.pop("status", 200))
        self._json(status, result)

    def _json(self, status: int, payload: dict):
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, fmt: str, *args):
        raw_path = getattr(self, "path", "") or ""
        if raw_path.startswith(("/health", "/api/health")):
            return
        sys.stderr.write("%s - %s\n" % (self.address_string(), fmt % args))


def _install_resident_debug(handler_cls: type, name: str) -> None:
    infra = Path(__file__).resolve().parents[2] / "infra" / "python"
    if str(infra) not in sys.path:
        sys.path.insert(0, str(infra))
    from resident_debug import install

    install(handler_cls, name)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Serve finance cockpit + budget API")
    parser.add_argument("--data-dir", default="", help="Absolute path to finances/data")
    parser.add_argument(
        "--output-dir", default="", help="Absolute path to finances/output"
    )
    parser.add_argument("--port", type=int, default=PORT)
    args = parser.parse_args(argv)
    if args.data_dir or args.output_dir:
        configure_paths(
            data_dir=args.data_dir or None,
            output_dir=args.output_dir or None,
        )
    out_dir = _agg.OUTPUT
    out_dir.mkdir(parents=True, exist_ok=True)

    _install_resident_debug(DashboardHandler, "finance")

    def factory(*a, **kw):
        return DashboardHandler(*a, directory=str(out_dir), **kw)

    try:
        httpd = ThreadingHTTPServer(("127.0.0.1", args.port), factory)
    except OSError:
        print(f"already running on 127.0.0.1:{args.port}", flush=True)
        return 0

    print(
        f"serving {out_dir} on http://127.0.0.1:{args.port}/ " f"(data={_agg.DATA})",
        flush=True,
    )
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        httpd.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
