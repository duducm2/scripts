"""Tests for hands-on study projects and live Study Plan coverage resolution."""

from __future__ import annotations

import csv
import json
from pathlib import Path

from study_projects import (
    build_projects_view,
    load_projects_raw,
    save_projects_raw,
    set_step_done,
    validate_projects,
)

REAL_DATA_DIR = Path(__file__).resolve().parent.parent / "data"


def _seed_mini_data(tmp: Path) -> None:
    (tmp / "studies.csv").write_text(
        "id,title,notes_rel_path,sort_order,active\n"
        "STUDY_DEMO,Demo Study,demo/notes.md,1,1\n"
        "STUDY_EMPTY,Empty Study,empty/notes.md,2,1\n",
        encoding="utf-8",
    )
    (tmp / "plans.csv").write_text(
        "id,study_id,title,sort_order,active\n"
        "PLAN_DEMO,STUDY_DEMO,Demo Plan,1,1\n",
        encoding="utf-8",
    )
    (tmp / "plan_items.csv").write_text(
        "id,plan_id,section_path,text,checked,sort_order,notes\n"
        "PITEM_1,PLAN_DEMO,Backlog,Build a capstone project,0,1,\n"
        "PITEM_2,PLAN_DEMO,Phase 1: SQL > 1. Joins,Write LEFT JOIN queries,1,2,\n"
        "PITEM_3,PLAN_DEMO,Phase 1: SQL > 2. Windows,Use ROW_NUMBER windows,1,3,\n"
        "PITEM_4,PLAN_DEMO,Phase 2: BI > 1. DAX,Write CALCULATE measures,2,4,\n",
        encoding="utf-8",
    )
    (tmp / "plan_resources.csv").write_text(
        "id,plan_id,section_path,line,sort_order\n",
        encoding="utf-8",
    )
    save_projects_raw(
        tmp,
        {
            "schema_version": 1,
            "projects": [
                {
                    "id": "PROJ_1",
                    "study_id": "STUDY_DEMO",
                    "order": 1,
                    "title": "Mini SQL Project",
                    "tagline": "Practice joins and windows.",
                    "estimated_time": "2 hours",
                    "stack": ["SQL"],
                    "business_goal": "Check unmatched orders.",
                    "dataset": {
                        "name": "Orders",
                        "source": "Local CSV",
                        "how_to_get": "Generate locally.",
                    },
                    "deliverables": ["EDA report"],
                    "backlog_item_ids": ["PITEM_1"],
                    "stages": [
                        {
                            "id": "st_1",
                            "title": "Querying",
                            "summary": "Core SQL steps",
                            "steps": [
                                {
                                    "id": "step_1",
                                    "title": "Join orders",
                                    "tool": "PostgreSQL",
                                    "actions": ["Run LEFT JOIN"],
                                    "practicing": "Unmatched row checks",
                                    "done_check": "NULL count printed",
                                    "done": False,
                                    "plan_item_ids": ["PITEM_2"],
                                },
                                {
                                    "id": "step_2",
                                    "title": "Rank categories",
                                    "tool": "PostgreSQL",
                                    "actions": ["Run ROW_NUMBER()"],
                                    "practicing": "Window ranking",
                                    "done_check": "Top 3 returned",
                                    "done": False,
                                    "plan_item_ids": ["PITEM_2", "PITEM_3"],
                                },
                            ],
                        }
                    ],
                }
            ],
        },
    )


def test_empty_study_returns_no_projects(tmp_path: Path) -> None:
    _seed_mini_data(tmp_path)
    view = build_projects_view(tmp_path, "STUDY_EMPTY")
    assert view["ok"] is True
    assert view["study_id"] == "STUDY_EMPTY"
    assert view["projects"] == []
    assert view["count"] == 0


def test_coverage_resolves_phases_subsections_and_step_refs(tmp_path: Path) -> None:
    _seed_mini_data(tmp_path)
    view = build_projects_view(tmp_path, "STUDY_DEMO")
    assert view["ok"] is True
    assert view["count"] == 1
    proj = view["projects"][0]
    assert proj["total_steps"] == 2
    assert proj["done_steps"] == 0
    assert proj["pct"] == 0
    cov = proj["coverage"]
    assert cov["phase_count"] == 1
    assert cov["task_count"] == 2
    assert len(cov["backlog_items"]) == 1
    assert cov["backlog_items"][0]["id"] == "PITEM_1"
    phase = cov["phases"][0]
    assert phase["phase"] == "Phase 1: SQL"
    assert phase["task_count"] == 2
    join_item = phase["subsections"][0]["items"][0]
    assert join_item["id"] == "PITEM_2"
    assert join_item["state"] == "done"
    assert [r["step_number"] for r in join_item["step_refs"]] == ["1.1", "1.2"]


def test_set_step_done_persists_to_disk(tmp_path: Path) -> None:
    _seed_mini_data(tmp_path)
    res = set_step_done(tmp_path, "PROJ_1", "step_1", True)
    assert res["ok"] is True
    assert res["done_steps"] == 1
    assert res["total_steps"] == 2
    assert res["pct"] == 50

    reloaded = build_projects_view(tmp_path, "STUDY_DEMO")["projects"][0]
    assert reloaded["done_steps"] == 1
    assert reloaded["stages"][0]["done_steps"] == 1
    assert reloaded["stages"][0]["steps"][0]["done"] is True
    assert reloaded["stages"][0]["steps"][1]["done"] is False

    missing = set_step_done(tmp_path, "PROJ_1", "nope", True)
    assert missing["ok"] is False


def test_real_data_analyst_projects_integrity() -> None:
    issues = validate_projects(REAL_DATA_DIR)
    assert issues == [], f"projects.json validation failed: {issues}"

    doc = load_projects_raw(REAL_DATA_DIR)
    projects = doc["projects"]
    assert len(projects) == 3
    assert all(p["study_id"] == "STUDY_DATAANALYST" for p in projects)

    with (REAL_DATA_DIR / "plan_items.csv").open(encoding="utf-8-sig", newline="") as f:
        plan_rows = [r for r in csv.DictReader(f) if r["plan_id"] == "PLAN_0007"]

    done_ids = {r["id"] for r in plan_rows if (r["checked"] or "0") == "1"}
    non_done_ids = {r["id"] for r in plan_rows if (r["checked"] or "0") != "1"}

    covered_ids: set[str] = set()
    for p in projects:
        for stage in p["stages"]:
            for step in stage["steps"]:
                covered_ids.update(step["plan_item_ids"])

    assert covered_ids == done_ids, (
        f"missing={sorted(done_ids - covered_ids)} extra={sorted(covered_ids - done_ids)}"
    )
    assert not (covered_ids & non_done_ids)

    # Other studies should have zero projects for now.
    assert build_projects_view(REAL_DATA_DIR, "STUDY_ENGLISH")["projects"] == []
    assert build_projects_view(REAL_DATA_DIR, "STUDY_PIANO")["projects"] == []

    # Verify JSON view resolves cleanly with all 6 completed phases.
    view = build_projects_view(REAL_DATA_DIR, "STUDY_DATAANALYST")
    assert view["ok"] is True
    assert view["count"] == 3
    seen_phases = set()
    for p in view["projects"]:
        for ph in p["coverage"]["phases"]:
            seen_phases.add(ph["phase"])
    assert len(seen_phases) == 6
