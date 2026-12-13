"""Tests for per-item textual notes on Study Plan items."""

from __future__ import annotations

import csv
import tempfile
from pathlib import Path

from plan_csv import load_plan_tables, plan_row_to_payload, render_plan_markdown, save_plan_tables
from schemas import STUDIES_HEADERS
from study_plans_save import save_payload


def _seed_workspace(root: Path) -> tuple[Path, Path, Path]:
    data_dir = root / "data"
    studies_root = root / "studies"
    output_dir = root / "output"
    data_dir.mkdir(parents=True, exist_ok=True)
    studies_root.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    with (data_dir / "studies.csv").open("w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=STUDIES_HEADERS)
        w.writeheader()
        w.writerow(
            {
                "id": "STUDY_DEMO",
                "title": "Demo Study",
                "notes_rel_path": "DEMO",
                "sort_order": "1",
                "active": "1",
            }
        )

    plans = [
        {
            "id": "PLAN_0001",
            "study_id": "STUDY_DEMO",
            "title": "Demo Plan",
            "sort_order": "1",
            "active": "1",
        }
    ]
    items = [
        {
            "id": "PITEM_0001",
            "plan_id": "PLAN_0001",
            "section_path": "Backlog",
            "text": "Backlog topic",
            "checked": "0",
            "sort_order": "1",
            "notes": "",
        },
        {
            "id": "PITEM_0002",
            "plan_id": "PLAN_0001",
            "section_path": "Phase 1: Core > Subtopic",
            "text": "Study item with notes",
            "checked": "0",
            "sort_order": "2",
            "notes": "",
        },
    ]
    save_plan_tables(data_dir, plans, items, [])
    return data_dir, studies_root, output_dir


def test_edit_item_notes_persists_roundtrip_and_clears() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        data_dir, studies_root, output_dir = _seed_workspace(Path(tmp))
        note_body = "Line 1: key formula\nLine 2: remember edge case\n\nExtra detail"

        res = save_payload(
            {
                "action": "edit_item_notes",
                "study_id": "STUDY_DEMO",
                "item_id": "PITEM_0002",
                "notes": f"  {note_body.replace(chr(10), chr(13) + chr(10))}  ",
            },
            data_dir,
            studies_root,
            output_dir,
        )
        assert res["ok"] is True
        assert res["notes"] == note_body
        assert res["plan"] is not None

        tables = load_plan_tables(data_dir)
        payload = plan_row_to_payload(
            tables["plans"][0], tables["plan_items"], tables["plan_resources"], "DEMO"
        )
        sec_todo = payload["sections"][0]["children"][0]["todos"][0]
        assert sec_todo["id"] == "PITEM_0002"
        assert sec_todo["notes"] == note_body

        md = render_plan_markdown(payload)
        assert "- [ ] Study item with notes" in md
        assert "  > Line 1: key formula" in md
        assert "  > Line 2: remember edge case" in md
        assert "  >\n  > Extra detail" in md

        cleared = save_payload(
            {
                "action": "edit_item_notes",
                "study_id": "STUDY_DEMO",
                "item_id": "PITEM_0002",
                "notes": "   ",
            },
            data_dir,
            studies_root,
            output_dir,
        )
        assert cleared["ok"] is True
        assert cleared["notes"] == ""

        tables2 = load_plan_tables(data_dir)
        payload2 = plan_row_to_payload(
            tables2["plans"][0], tables2["plan_items"], tables2["plan_resources"], "DEMO"
        )
        assert payload2["sections"][0]["children"][0]["todos"][0]["notes"] == ""
        assert "  > Line 1" not in render_plan_markdown(payload2)


def test_edit_item_notes_backlog_and_unknown_item() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        data_dir, studies_root, output_dir = _seed_workspace(Path(tmp))

        res = save_payload(
            {
                "action": "edit_item_notes",
                "study_id": "STUDY_DEMO",
                "item_id": "PITEM_0001",
                "notes": "Quick backlog reminder",
            },
            data_dir,
            studies_root,
            output_dir,
        )
        assert res["ok"] is True
        assert res["plan"]["backlog"][0]["notes"] == "Quick backlog reminder"

        missing = save_payload(
            {
                "action": "edit_item_notes",
                "study_id": "STUDY_DEMO",
                "item_id": "PITEM_9999",
                "notes": "Should fail",
            },
            data_dir,
            studies_root,
            output_dir,
        )
        assert missing["ok"] is False
        assert missing["error"] == "item not found"
