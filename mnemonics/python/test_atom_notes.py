"""Tests for the Knowledge Atom note field replacing quote and inline concept notes."""

from __future__ import annotations

import csv
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent))

from palace_practice_render import render_atom_block_md  # noqa: E402
from schemas import ATOMS_HEADERS  # noqa: E402


REPO_ROOT = Path(__file__).resolve().parent.parent.parent
MNEMONICS_DIR = Path(__file__).resolve().parent.parent


def test_atoms_schema_has_note_not_quote():
    assert "note" in ATOMS_HEADERS
    assert "quote" not in ATOMS_HEADERS


def test_atoms_csv_has_note_not_quote_and_no_inline_concept_notes():
    atoms_csv = MNEMONICS_DIR / "data" / "atoms.csv"
    with atoms_csv.open(encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        headers = reader.fieldnames or []
        assert "note" in headers
        assert "quote" not in headers
        rows = list(reader)
    assert len(rows) >= 453
    for row in rows:
        concept = row.get("concept") or ""
        for sep in (" — Note:", " – Note:", " - Note:"):
            assert sep not in concept, (
                f"{row.get('id')} still has inline {sep!r} in concept: {concept!r}"
            )


def test_prompts_and_docs_use_note_instead_of_quote_field():
    for path in (
        MNEMONICS_DIR / "technique" / "prompts" / "story-prompt.txt",
        MNEMONICS_DIR / "technique" / "prompts" / "story-reduction-prompt.txt",
        MNEMONICS_DIR / "technique" / "README.md",
        REPO_ROOT / "example.md",
    ):
        text = path.read_text(encoding="utf-8")
        if path.name == "example.md":
            text = text.split("# Databricks and GitHub Integration with Git Folders", 1)[0]
        assert "| Quote:" not in text, f"Stale '| Quote:' found in {path}"
        assert "keywords,quote," not in text, f"Stale 'keywords,quote,' found in {path}"
        assert "Note" in text or "note" in text


def test_render_atom_block_renders_note_not_quote():
    rendered = "\n".join(
        render_atom_block_md(
            {
                "concept": "[I use A to do] [one] [two] [three.]",
                "keywords": "a | A || d | do || o | one || t | two || th | three",
                "note": "Helpful nuance.",
            }
        )
    )
    assert "**Note**" in rendered
    assert "Helpful nuance." in rendered
    assert "**Quote**" not in rendered
