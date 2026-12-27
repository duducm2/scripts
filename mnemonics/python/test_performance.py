"""Regression and performance tests for Memory Palace caching, gzip/ETag, and sync."""

from __future__ import annotations

import csv
import gzip
import json
import re
import sys
import threading
import urllib.error
import urllib.request
from http.server import ThreadingHTTPServer
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from palace_save import save_notes  # noqa: E402
from palace_server import PalaceHandler  # noqa: E402
from palace_store import PalaceStore  # noqa: E402
from schemas import (  # noqa: E402
    ATOMS_HEADERS,
    BEASTS_HEADERS,
    PALACES_HEADERS,
    STUDIES_HEADERS,
    _apply_span_replacements,
    _keyword_chip_md,
    _top_level_group_spans,
    embed_keyword_mnemonics,
    iter_keyword_pairs,
    split_concept_note,
)

MNEMONICS_DIR = Path(__file__).resolve().parent.parent


def _reference_regex_embed(text: str, keywords: str | None) -> str:
    """Original regex implementation used to verify 100% bit-for-bit parity."""
    if not text:
        return text
    pairs = iter_keyword_pairs(keywords)
    if not pairs:
        return text
    core, note = split_concept_note(text)
    spans = _top_level_group_spans(core)

    def _rx_search(s: str, term: str):
        if len(term) < 2:
            return None
        return re.search(rf"(?i)(?<![A-Za-z0-9]){re.escape(term)}(?![A-Za-z0-9])", s)

    aligned = (
        spans is not None
        and len(spans) == len(pairs)
        and all(
            _rx_search(core[start + 1 : end], term) is not None
            for (start, end), (_mnemonic, term) in zip(spans, pairs)
        )
    )
    reps: list[tuple[int, int, str]] = []
    if aligned and spans is not None:
        for index, ((start, end), (mnemonic, term)) in enumerate(zip(spans, pairs)):
            inner = core[start + 1 : end]
            match = _rx_search(inner, term)
            if match is None:
                continue
            lead = len(inner) - len(inner.lstrip())
            trail_end = len(inner.rstrip())
            chip = _keyword_chip_md(match.group(0), mnemonic, lead=index == 0)
            if match.start() == lead and match.end() == trail_end:
                reps.append((start, end + 1, chip))
            else:
                reps.append((start + 1 + match.start(), start + 1 + match.end(), chip))
    else:
        claimed: list[tuple[int, int]] = []
        lead_chip = True
        for mnemonic, term in pairs:
            if len(term) < 2:
                continue
            pat = rf"(?i)(?<![A-Za-z0-9]){re.escape(term)}(?![A-Za-z0-9])"
            for match in re.finditer(pat, core):
                if any(match.start() < end and match.end() > start for start, end in claimed):
                    continue
                claimed.append((match.start(), match.end()))
                reps.append(
                    (
                        match.start(),
                        match.end(),
                        _keyword_chip_md(match.group(0), mnemonic, lead=lead_chip),
                    )
                )
                lead_chip = False
                break
    return _apply_span_replacements(core, reps) + note


def test_embed_keyword_mnemonics_parity_across_all_real_atoms_and_unicode() -> None:
    atoms_csv = MNEMONICS_DIR / "data" / "atoms.csv"
    if atoms_csv.is_file():
        with atoms_csv.open(encoding="utf-8-sig", newline="") as f:
            rows = list(csv.DictReader(f))
        for row in rows:
            concept = row.get("concept") or ""
            keywords = row.get("keywords") or ""
            assert embed_keyword_mnemonics(concept, keywords) == _reference_regex_embed(
                concept, keywords
            )

    # German eszett / umlauts / punctuation boundaries
    german_cases = [
        (
            "[I use die Straße to cross] [große Plätze] [über Brücken] [in München.]",
            "road | die Straße || walk | cross || square | Plätze || bridge | Brücken || beer | München",
        ),
        (
            "Straße und Übung mit C++ / SQL-92 tokens",
            "road | Straße || drill | Übung || plus | C++ || query | SQL-92",
        ),
    ]
    for concept, keywords in german_cases:
        assert embed_keyword_mnemonics(concept, keywords) == _reference_regex_embed(
            concept, keywords
        )


def _write_csv(path: Path, headers: list[str], rows: list[dict[str, str]]) -> None:
    with path.open("w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=headers)
        w.writeheader()
        for r in rows:
            w.writerow(r)


def test_targeted_save_notes_does_not_rewrite_other_csvs(tmp_path: Path) -> None:
    data_dir = tmp_path / "data"
    out_dir = tmp_path / "output"
    data_dir.mkdir()
    out_dir.mkdir()

    _write_csv(
        data_dir / "studies.csv",
        STUDIES_HEADERS,
        [{"id": "STUDY_DEMO", "title": "Demo", "notes_rel_path": "demo", "sort_order": "1", "active": "1"}],
    )
    _write_csv(
        data_dir / "palaces.csv",
        PALACES_HEADERS,
        [
            {
                "id": "PALACE_DEMO_01",
                "study_id": "STUDY_DEMO",
                "palace_number": "1",
                "title": "Topic",
                "mnemonic_name": "Topic Summary",
                "character_name": "",
                "image_rel_path": "",
                "depth_slots_used": "1",
                "image_prompt": "",
                "palace_notes": "before",
            }
        ],
    )
    atoms_path = data_dir / "atoms.csv"
    beasts_path = data_dir / "beasts.csv"
    _write_csv(beasts_path, BEASTS_HEADERS, [])
    _write_csv(atoms_path, ATOMS_HEADERS, [])

    atoms_mtime_before = atoms_path.stat().st_mtime_ns
    beasts_mtime_before = beasts_path.stat().st_mtime_ns

    res = save_notes(
        "PALACE_DEMO_01",
        "updated note",
        data_dir,
        out_dir,
        None,
        skip_md_sync=True,
    )
    assert res["ok"] is True
    assert atoms_path.stat().st_mtime_ns == atoms_mtime_before
    assert beasts_path.stat().st_mtime_ns == beasts_mtime_before


def test_server_singleton_store_gzip_and_etag(tmp_path: Path) -> None:
    data_dir = tmp_path / "data"
    out_dir = tmp_path / "output"
    studies_dir = tmp_path / "studies"
    data_dir.mkdir()
    out_dir.mkdir()
    studies_dir.mkdir()

    _write_csv(
        data_dir / "studies.csv",
        STUDIES_HEADERS,
        [{"id": "STUDY_DEMO", "title": "Demo Study", "notes_rel_path": "demo", "sort_order": "1", "active": "1"}],
    )
    _write_csv(
        data_dir / "palaces.csv",
        PALACES_HEADERS,
        [
            {
                "id": f"PALACE_DEMO_{i:02d}",
                "study_id": "STUDY_DEMO",
                "palace_number": str(i),
                "title": f"Palace Title {i} " + ("x" * 60),
                "mnemonic_name": f"Palace Concepts {i}",
                "character_name": "",
                "image_rel_path": "",
                "depth_slots_used": "0",
                "image_prompt": "",
                "palace_notes": "",
            }
            for i in range(1, 25)
        ],
    )

    class TestHandler(PalaceHandler):
        def log_message(self, format: str, *args) -> None:
            pass

    TestHandler.data_dir = data_dir
    TestHandler.output_dir = out_dir
    TestHandler.studies_root = studies_dir
    TestHandler.scripts_root = tmp_path
    shared = PalaceStore(data_dir, out_dir, studies_dir, defer_md_sync=True)
    TestHandler._shared_store = shared
    TestHandler._shared_store_key = (str(data_dir), str(out_dir), str(studies_dir))

    srv = ThreadingHTTPServer(("127.0.0.1", 0), TestHandler)
    port = srv.server_address[1]
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    try:
        # 1. Gzip response on /api/state
        req = urllib.request.Request(
            f"http://127.0.0.1:{port}/api/state",
            headers={"Accept-Encoding": "gzip"},
        )
        with urllib.request.urlopen(req, timeout=3) as resp:
            assert resp.headers.get("Content-Encoding") == "gzip"
            raw_gz = resp.read()
            decoded = json.loads(gzip.decompress(raw_gz).decode("utf-8"))
            assert decoded["ok"] is True
            assert len(decoded["palaces"]) == 24

        # 2. Static asset ETag -> 304 Not Modified
        req_css = urllib.request.Request(
            f"http://127.0.0.1:{port}/dashboard.css",
            headers={"Accept-Encoding": "gzip"},
        )
        with urllib.request.urlopen(req_css, timeout=3) as resp_css:
            etag = resp_css.headers.get("ETag")
            assert etag
            assert resp_css.headers.get("Content-Encoding") == "gzip"

        req_304 = urllib.request.Request(
            f"http://127.0.0.1:{port}/dashboard.css",
            headers={"If-None-Match": etag},
        )
        try:
            urllib.request.urlopen(req_304, timeout=3)
            raise AssertionError("Expected 304 Not Modified")
        except urllib.error.HTTPError as e:
            assert e.code == 304

        # 3. Notes save invalidates singleton cache immediately
        post_req = urllib.request.Request(
            f"http://127.0.0.1:{port}/api/palace/notes",
            data=json.dumps({"palace_id": "PALACE_DEMO_01", "notes": "hello fast"}).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(post_req, timeout=3) as post_resp:
            assert json.loads(post_resp.read().decode("utf-8"))["ok"] is True

        with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/state", timeout=3) as resp2:
            st2 = json.loads(resp2.read().decode("utf-8"))
            p1 = next(p for p in st2["palaces"] if p["id"] == "PALACE_DEMO_01")
            assert p1["palace_notes"] == "hello fast"
    finally:
        shared.flush_deferred_sync()
        srv.shutdown()
        srv.server_close()
