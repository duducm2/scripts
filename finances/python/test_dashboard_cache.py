"""Unit tests for Finance dashboard_server mtime cache coherence and quiet /health logs."""

from __future__ import annotations

import importlib.util
import json
import sys
import threading
import urllib.request
from pathlib import Path
from unittest import mock

_FIN_DIR = Path(__file__).resolve().parent


def _load_finance_modules():
    """Load finance data_aggregator + dashboard_server without polluting sys.modules['data_aggregator']
    for mnemonics/python tests that also import their own data_aggregator module."""
    prev_agg = sys.modules.get("data_aggregator")
    prev_ds = sys.modules.get("dashboard_server")
    sys.path.insert(0, str(_FIN_DIR))
    try:
        agg_spec = importlib.util.spec_from_file_location(
            "data_aggregator", _FIN_DIR / "data_aggregator.py"
        )
        assert agg_spec and agg_spec.loader
        agg_mod = importlib.util.module_from_spec(agg_spec)
        sys.modules["data_aggregator"] = agg_mod
        agg_spec.loader.exec_module(agg_mod)

        ds_spec = importlib.util.spec_from_file_location(
            "finance_dashboard_server", _FIN_DIR / "dashboard_server.py"
        )
        assert ds_spec and ds_spec.loader
        ds_mod = importlib.util.module_from_spec(ds_spec)
        ds_spec.loader.exec_module(ds_mod)
        return ds_mod, agg_mod
    finally:
        if sys.path and sys.path[0] == str(_FIN_DIR):
            sys.path.pop(0)
        if prev_agg is None:
            sys.modules.pop("data_aggregator", None)
        else:
            sys.modules["data_aggregator"] = prev_agg
        if prev_ds is not None:
            sys.modules["dashboard_server"] = prev_ds


ds, agg = _load_finance_modules()


def test_dashboard_file_cache_coherence_and_mutation_isolation(tmp_path: Path):
    data_dir = tmp_path / "data"
    out_dir = tmp_path / "output"
    data_dir.mkdir(parents=True)
    out_dir.mkdir(parents=True)
    agg.configure_paths(data_dir=data_dir, output_dir=out_dir)
    ds.invalidate_finance_cache()

    budgets_csv = data_dir / "budgets.csv"
    budgets_csv.write_text(
        'year_month,category_id,planned_amount,spent_amount\n2026-12,food,"1200,00","350,00"\n',
        encoding="utf-8",
    )

    r1 = ds.load_budgets(budgets_csv)
    assert len(r1) == 1 and r1[0]["planned_amount"] == "1200,00"

    # Mutating returned list/dict must NEVER corrupt the in-memory cache
    r1[0]["planned_amount"] = "CORRUPTED"
    r2 = ds.load_budgets(budgets_csv)
    assert r2[0]["planned_amount"] == "1200,00"

    # Patching budget updates both disk and cache immediately
    patch_res = ds.patch_budget("2026-12", "food", "1500,50")
    assert patch_res["ok"] is True
    assert ds.load_budgets(budgets_csv)[0]["planned_amount"] == "1500,50"

    # External edit (changing size/mtime) invalidates cache automatically
    budgets_csv.write_text(
        'year_month,category_id,planned_amount,spent_amount\n2026-12,food,"999,99","350,00"\n2026-12,rent,"2000,00","2000,00"\n',
        encoding="utf-8",
    )
    r3 = ds.load_budgets(budgets_csv)
    assert len(r3) == 2 and r3[0]["planned_amount"] == "999,99"

    # Notes & Portfolio round-trip coherence
    assert ds.save_notes("line 1\r\nline 2")["ok"] is True
    assert ds.load_notes() == "line 1\nline 2"
    port_res = ds.save_portfolio({"brl_sovereign_bank": "5000,00"})
    assert port_res["ok"] is True
    loaded_port = ds.load_portfolio()
    by_id = {c["id"]: c["amount"] for c in loaded_port["categories"]}
    assert by_id["brl_sovereign_bank"] == 5000.0


def test_dashboard_health_endpoint_does_not_spam_stderr(tmp_path: Path):
    data_dir = tmp_path / "data"
    out_dir = tmp_path / "output"
    data_dir.mkdir(parents=True)
    out_dir.mkdir(parents=True)
    agg.configure_paths(data_dir=data_dir, output_dir=out_dir)

    def factory(*a, **kw):
        return ds.DashboardHandler(*a, directory=str(out_dir), **kw)

    httpd = ds.ThreadingHTTPServer(("127.0.0.1", 0), factory)
    port = httpd.server_address[1]
    t = threading.Thread(target=httpd.serve_forever, daemon=True)
    t.start()
    try:
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        with mock.patch.object(sys.stderr, "write") as stderr_mock:
            with opener.open(f"http://127.0.0.1:{port}/health", timeout=3) as r1:
                assert json.loads(r1.read().decode("utf-8")) == {"ok": True}
            with opener.open(f"http://127.0.0.1:{port}/api/health", timeout=3) as r2:
                assert json.loads(r2.read().decode("utf-8")) == {"ok": True}
            stderr_mock.assert_not_called()
    finally:
        httpd.shutdown()
        httpd.server_close()
