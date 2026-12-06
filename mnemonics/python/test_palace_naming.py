"""Tests for the descriptive Memory Palace naming rule across prompts, UI, renderer, and CSV."""

from __future__ import annotations

import csv
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent))

from palace_practice_render import render_palace_section_md  # noqa: E402


REPO_ROOT = Path(__file__).resolve().parent.parent.parent
MNEMONICS_DIR = Path(__file__).resolve().parent.parent

LEGACY_HOOK_MARKERS = (
    "Mariah Carey",
    "Gossipers",
    "sticky hook",
    "spoken scene",
    "taboo",
    "A vivid scene that still says the topic",
)


def test_prompts_and_docs_use_descriptive_palace_naming():
    targets = [
        MNEMONICS_DIR / "technique" / "prompts" / "story-prompt.txt",
        MNEMONICS_DIR / "technique" / "prompts" / "story-reduction-prompt.txt",
        MNEMONICS_DIR / "technique" / "README.md",
        REPO_ROOT / "example.md",
    ]
    for path in targets:
        assert path.exists(), f"Missing file: {path}"
        text = path.read_text(encoding="utf-8")
        for marker in LEGACY_HOOK_MARKERS:
            assert marker.lower() not in text.lower(), (
                f"Legacy palace naming marker {marker!r} found in {path}"
            )
        assert "mnemonic_name" in text
        assert "underlying" in text.lower()


def test_web_ui_uses_descriptive_placeholder():
    index_html = MNEMONICS_DIR / "web" / "index.html"
    text = index_html.read_text(encoding="utf-8")
    assert "A vivid scene that still says the topic" not in text
    assert "Concise words describing this palace's underlying concepts" in text


def test_render_palace_section_deduplicates_matching_title():
    palace_same = {
        "number": "40",
        "title": "Databricks Cloud Storage Bucket",
        "mnemonic_name": "Databricks Cloud Storage Bucket",
        "character": "",
        "beast_count": 1,
        "atom_count": 1,
        "atoms": [],
    }
    md_same = "\n".join(render_palace_section_md(palace_same, ""))
    assert (
        "<summary><strong>Memory Palace 40: Databricks Cloud Storage Bucket</strong>"
        in md_same
    )

    palace_diff = {
        "number": "34",
        "title": "Semantic Layer and Visual Layout Patterns",
        "mnemonic_name": "Semantic Layer, F-Pattern, Z-Pattern, and Gestalt Layout",
        "character": "",
        "beast_count": 4,
        "atom_count": 4,
        "atoms": [],
    }
    md_diff = "\n".join(render_palace_section_md(palace_diff, ""))
    assert (
        "<summary><strong>Semantic Layer, F-Pattern, Z-Pattern, and Gestalt Layout</strong>"
        " · Memory Palace 34: Semantic Layer and Visual Layout Patterns"
        in md_diff
    )


def test_all_palaces_have_descriptive_mnemonic_name():
    palaces_csv = MNEMONICS_DIR / "data" / "palaces.csv"
    with palaces_csv.open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    palaces = [r for r in rows if (r.get("id") or "").startswith("PALACE_")]
    assert len(palaces) >= 122
    for row in palaces:
        pid = row["id"]
        name = (row.get("mnemonic_name") or "").strip()
        assert name, f"{pid} has empty mnemonic_name"
        for marker in ("Mariah Carey", "Gossipers", "Gordon Ramsay", "Joey Chestnut", "Lady Gaga"):
            assert marker.lower() not in name.lower(), (
                f"{pid} still contains legacy hook {marker!r}: {name!r}"
            )
