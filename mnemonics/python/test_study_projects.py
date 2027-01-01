"""Tests for hands-on study projects and live Study Plan coverage resolution."""

from __future__ import annotations

import csv
import json
import re
from pathlib import Path

from study_projects import (
    build_projects_view,
    delete_project_artifact,
    load_projects_raw,
    resolve_project_artifact_file,
    save_project_artifact,
    save_projects_raw,
    set_action_done,
    set_project_repo_path,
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
    assert reloaded["stages"][0]["steps"][0]["action_items"][0]["done"] is True
    assert reloaded["stages"][0]["steps"][1]["done"] is False
    assert reloaded["stages"][0]["steps"][1]["action_items"][0]["number"] == "1.2.1"

    missing = set_step_done(tmp_path, "PROJ_1", "nope", True)
    assert missing["ok"] is False


def test_set_action_done_syncs_parent_step_and_persists(tmp_path: Path) -> None:
    _seed_mini_data(tmp_path)
    # Give step_1 two actions so we can test partial vs full completion.
    doc = load_projects_raw(tmp_path)
    doc["projects"][0]["stages"][0]["steps"][0]["actions"] = [
        "Run LEFT JOIN",
        "Check NULL rows",
    ]
    save_projects_raw(tmp_path, doc)

    view = build_projects_view(tmp_path, "STUDY_DEMO")
    acts = view["projects"][0]["stages"][0]["steps"][0]["action_items"]
    assert [a["number"] for a in acts] == ["1.1.1", "1.1.2"]
    assert all(not a["done"] for a in acts)

    # Check first sub-activity -> parent remains incomplete.
    r1 = set_action_done(tmp_path, "PROJ_1", "step_1", 0, True)
    assert r1["ok"] is True
    assert r1["step_done"] is False
    assert r1["actions_done"] == [True, False]
    assert r1["done_actions"] == 1
    assert r1["total_actions"] == 3

    # Check second sub-activity -> parent auto-completes.
    r2 = set_action_done(tmp_path, "PROJ_1", "step_1", 1, True)
    assert r2["ok"] is True
    assert r2["step_done"] is True
    assert r2["actions_done"] == [True, True]
    assert r2["done_steps"] == 1

    # Uncheck first sub-activity -> parent reverts to incomplete.
    r3 = set_action_done(tmp_path, "PROJ_1", "step_1", 0, False)
    assert r3["ok"] is True
    assert r3["step_done"] is False
    assert r3["done_steps"] == 0

    # Invalid index rejected cleanly.
    bad = set_action_done(tmp_path, "PROJ_1", "step_1", 9, True)
    assert bad["ok"] is False

    # Validate passes with actions_done present.
    assert validate_projects(tmp_path) == []


def test_real_data_analyst_projects_integrity() -> None:
    issues = validate_projects(REAL_DATA_DIR)
    assert issues == [], f"projects.json validation failed: {issues}"

    doc = load_projects_raw(REAL_DATA_DIR)
    projects = doc["projects"]
    assert len(projects) == 4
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
    assert view["count"] == 4
    src = Path(view["source_file"])
    assert src.name == "projects.json"
    assert src.is_file()
    seen_phases = set()
    for p in view["projects"]:
        for ph in p["coverage"]["phases"]:
            seen_phases.add(ph["phase"])
    assert len(seen_phases) == 6


def test_real_data_analyst_projects_hyperlinks() -> None:
    doc = load_projects_raw(REAL_DATA_DIR)
    md_link_re = re.compile(r"\[([^\]]*)\]\(([^)]+)\)")
    raw_url_re = re.compile(r"https?://", re.IGNORECASE)
    backtick_re = re.compile(r"`([^`]+)`")
    bold_re = re.compile(r"\*\*([^*]+)\*\*")

    def iter_non_dataset_prose_fields(proj: dict):
        yield proj.get("tagline", "")
        yield proj.get("business_goal", "")
        for d in proj.get("deliverables") or []:
            yield d
        for stage in proj.get("stages") or []:
            yield stage.get("summary", "")
            for step in stage.get("steps") or []:
                for act in step.get("actions") or []:
                    if isinstance(act, dict):
                        yield act.get("text", "")
                        for det in act.get("details") or []:
                            yield det.get("text", "") if isinstance(det, dict) else det
                    else:
                        yield act
                yield step.get("practicing", "")
                yield step.get("done_check", "")

    for proj in doc["projects"]:
        assert proj["study_id"] == "STUDY_DATAANALYST"
        ds = proj.get("dataset") or {}
        for k in ("name", "source", "how_to_get"):
            val = ds.get(k, "")
            assert "](http" not in val and not raw_url_re.search(val), (
                f"Dataset overview field {k} must not contain links in {proj['id']}: {val}"
            )

        action_link_count = 0
        for stage in proj.get("stages") or []:
            for step in stage.get("steps") or []:
                for act in step.get("actions") or []:
                    if isinstance(act, dict):
                        action_link_count += len(md_link_re.findall(act.get("text", "")))
                        for det in act.get("details") or []:
                            d_text = det.get("text", "") if isinstance(det, dict) else det
                            action_link_count += len(md_link_re.findall(d_text))
                    else:
                        action_link_count += len(md_link_re.findall(act))

        for text in iter_non_dataset_prose_fields(proj):
            # Ensure no markdown links are nested inside backticks or bold markers.
            for m in backtick_re.finditer(text):
                assert "](http" not in m.group(1), (
                    f"Link inside backticks in {proj['id']}: {m.group(0)}"
                )
            for m in bold_re.finditer(text):
                assert "](http" not in m.group(1), (
                    f"Link inside bold markers in {proj['id']}: {m.group(0)}"
                )
            for m in md_link_re.finditer(text):
                label, url = m.group(1), m.group(2)
                assert label.strip(), f"Empty link label in {proj['id']}: {m.group(0)}"
                assert url.startswith("https://"), (
                    f"Link must use https:// in {proj['id']}: {url}"
                )
                assert not any(ch.isspace() for ch in url), (
                    f"Whitespace in URL in {proj['id']}: {url!r}"
                )
        assert action_link_count >= 5, (
            f"Expected multiple hyperlinks in step actions for {proj['id']}, found {action_link_count}"
        )


def test_send_ask_prompt_draft_flag(tmp_path: Path, monkeypatch) -> None:
    import palace_server

    prompt_file = tmp_path / "memory_palace_ask_prompt.txt"
    image_flag = tmp_path / palace_server.ASK_IMAGE_FLAG_NAME
    draft_flag = tmp_path / palace_server.ASK_DRAFT_FLAG_NAME
    observed: list[dict[str, object]] = []

    monkeypatch.setattr(palace_server, "_ask_prompt_path", lambda: prompt_file)
    monkeypatch.setattr(palace_server, "_clipboard_set", lambda _text: True)
    monkeypatch.setattr(palace_server, "_companion_owner_hwnd", lambda: 1234)
    monkeypatch.setattr(palace_server.os, "name", "nt")

    def fake_post(_hwnd: int) -> bool:
        observed.append(
            {
                "prompt": prompt_file.read_text(encoding="utf-8") if prompt_file.exists() else "",
                "has_image_flag": image_flag.exists(),
                "has_draft_flag": draft_flag.exists(),
            }
        )
        prompt_file.unlink(missing_ok=True)
        image_flag.unlink(missing_ok=True)
        draft_flag.unlink(missing_ok=True)
        return True

    monkeypatch.setattr(palace_server, "_post_ask_message", fake_post)

    # Pre-seed stale image flag to ensure draft mode clears it.
    image_flag.write_text("1", encoding="utf-8")
    res_draft = palace_server.send_ask_prompt("hello draft", submit=False)
    assert res_draft["ok"] is True
    assert res_draft["copied"] is True
    assert res_draft["message"] == "Pasted to AI companion — type your question"
    assert observed[-1] == {
        "prompt": "hello draft",
        "has_image_flag": False,
        "has_draft_flag": True,
    }

    # Pre-seed stale draft flag to ensure default submit=True clears it.
    draft_flag.write_text("1", encoding="utf-8")
    res_send = palace_server.send_ask_prompt("hello send", submit=True)
    assert res_send["ok"] is True
    assert res_send["copied"] is True
    assert res_send["message"] == "Sending to the AI companion"
    assert observed[-1] == {
        "prompt": "hello send",
        "has_image_flag": False,
        "has_draft_flag": False,
    }

    # Empty prompt clears both flags.
    image_flag.write_text("1", encoding="utf-8")
    draft_flag.write_text("1", encoding="utf-8")
    res_empty = palace_server.send_ask_prompt("   ", submit=False)
    assert res_empty["ok"] is False
    assert not image_flag.exists()
    assert not draft_flag.exists()


def test_action_categories_parsing_and_legend(tmp_path: Path) -> None:
    _seed_mini_data(tmp_path)
    doc = load_projects_raw(tmp_path)
    doc["projects"][0]["stages"][0]["steps"][0]["actions"] = [
        "⚙ Open workspace without VS16",
        "🛠 Build query without VS16",
        "📸 Take a screenshot",
        "🎥 Record a quick demo",
        "Run LEFT JOIN",
    ]
    save_projects_raw(tmp_path, doc)

    view = build_projects_view(tmp_path, "STUDY_DEMO")
    cats = view["action_categories"]
    assert [c["id"] for c in cats] == [
        "setup",
        "build",
        "validate",
        "doc",
        "screenshot",
        "record",
    ]

    proj = view["projects"][0]
    assert proj["category_counts"] == {
        "setup": 1,
        "build": 1,
        "validate": 0,
        "doc": 0,
        "screenshot": 1,
        "record": 1,
    }
    items = proj["stages"][0]["steps"][0]["action_items"]
    assert (items[0]["category"], items[0]["category_emoji"], items[0]["display_text"]) == (
        "setup",
        "⚙️",
        "Open workspace without VS16",
    )
    assert (items[1]["category"], items[1]["category_emoji"], items[1]["display_text"]) == (
        "build",
        "🛠️",
        "Build query without VS16",
    )
    assert (items[2]["category"], items[2]["category_emoji"], items[2]["display_text"]) == (
        "screenshot",
        "📸",
        "Take a screenshot",
    )
    assert (items[3]["category"], items[3]["category_emoji"], items[3]["display_text"]) == (
        "record",
        "🎥",
        "Record a quick demo",
    )
    # Uncategorized action stays intact with empty category metadata.
    assert items[4]["category"] == ""
    assert items[4]["category_emoji"] == ""
    assert items[4]["category_label"] == ""
    assert items[4]["display_text"] == "Run LEFT JOIN"
    # Raw text preserved for backwards compatibility and AI prompts.
    assert items[2]["text"] == "📸 Take a screenshot"


def test_real_projects_all_actions_categorized() -> None:
    view = build_projects_view(REAL_DATA_DIR, "STUDY_DATAANALYST")
    valid_ids = {c["id"] for c in view["action_categories"]}
    assert valid_ids == {"setup", "build", "validate", "doc", "screenshot", "record"}

    for proj in view["projects"]:
        counts = proj["category_counts"]
        assert counts["screenshot"] >= 1, f"{proj['id']} missing screenshot action"
        assert counts["record"] >= 1, f"{proj['id']} missing record action"
        for stage in proj["stages"]:
            for step in stage["steps"]:
                for act in step["action_items"]:
                    assert act["category"] in valid_ids, (
                        f"Uncategorized action in {proj['id']} {step['id']}: {act['text']}"
                    )
                    assert not act["display_text"].startswith(act["category_emoji"]), (
                        f"Duplicate emoji prefix in {proj['id']} {step['id']}: {act['display_text']}"
                    )
                    assert "Portfolio Capture:" not in act["display_text"], (
                        f"Redundant label left in {proj['id']} {step['id']}: {act['display_text']}"
                    )
                    for det in act.get("details") or []:
                        assert "Portfolio Capture:" not in det["text"], (
                            f"Redundant label left in {proj['id']} {step['id']} detail {det['number']}: {det['text']}"
                        )


def test_action_details_enrichment_validation_and_persistence(tmp_path: Path) -> None:
    _seed_mini_data(tmp_path)
    doc = load_projects_raw(tmp_path)
    doc["schema_version"] = 2
    doc["projects"][0]["stages"][0]["steps"][0]["actions"] = [
        "⚙️ Run LEFT JOIN",
        {
            "text": "🛠️ Check NULL rows",
            "details": [
                "Open Query Tool and select database `olist_analytics`.",
                "Run `WHERE right_table.id IS NULL` and note the count.",
            ],
        },
    ]
    save_projects_raw(tmp_path, doc)

    assert validate_projects(tmp_path) == []

    view = build_projects_view(tmp_path, "STUDY_DEMO")
    proj = view["projects"][0]
    step = proj["stages"][0]["steps"][0]
    assert proj["total_details"] == 2
    assert step["total_details"] == 2
    assert step["actions"] == ["⚙️ Run LEFT JOIN", "🛠️ Check NULL rows"]

    a0, a1 = step["action_items"]
    assert a0["category"] == "setup"
    assert a0["details"] == []
    assert a0["detail_count"] == 0
    assert a1["category"] == "build"
    assert a1["detail_count"] == 2
    assert [d["number"] for d in a1["details"]] == ["1.1.2.1", "1.1.2.2"]
    assert a1["details"][0]["id"] == "step_1__a2__d1"

    # Completion persistence preserves nested details intact.
    assert set_action_done(tmp_path, "PROJ_1", "step_1", 1, True)["ok"] is True
    assert set_step_done(tmp_path, "PROJ_1", "step_1", True)["ok"] is True
    reloaded_step = build_projects_view(tmp_path, "STUDY_DEMO")["projects"][0]["stages"][0]["steps"][0]
    assert len(reloaded_step["action_items"][1]["details"]) == 2
    assert reloaded_step["action_items"][1]["details"][1]["text"].startswith("Run `WHERE")

    # Validation catches bad action dicts cleanly.
    bad = load_projects_raw(tmp_path)
    bad["projects"][0]["stages"][0]["steps"][0]["actions"] = [
        {"text": "   ", "details": ["ok"]},
        {"text": "Valid", "details": "not-a-list"},
        {"text": "Valid 2", "details": ["ok", "  "]},
    ]
    save_projects_raw(tmp_path, bad)
    issues = validate_projects(tmp_path)
    assert any("non-empty text string" in i for i in issues)
    assert any("list of non-empty strings" in i for i in issues)


def test_real_projects_all_actions_have_details() -> None:
    doc = load_projects_raw(REAL_DATA_DIR)
    assert doc["schema_version"] == 2

    view = build_projects_view(REAL_DATA_DIR, "STUDY_DATAANALYST")
    for proj in view["projects"]:
        assert proj["total_details"] >= proj["total_actions"] * 2
        for stage in proj["stages"]:
            for step in stage["steps"]:
                for act in step["action_items"]:
                    assert act["detail_count"] >= 2, (
                        f"Expected >= 2 details for {proj['id']} {act['number']}"
                    )
                    expected_nums = [
                        f"{act['number']}.{d_idx}"
                        for d_idx in range(1, act["detail_count"] + 1)
                    ]
                    assert [d["number"] for d in act["details"]] == expected_nums

    # Confirm PROJ_DA_02 da02_s1_1 action 1.1.2 has concrete UI paths.
    da02 = next(p for p in view["projects"] if p["id"] == "PROJ_DA_02")
    s1_1 = da02["stages"][0]["steps"][0]
    assert s1_1["id"] == "da02_s1_1"
    joined_1_1_2 = " ".join(d["text"] for d in s1_1["action_items"][1]["details"])
    for needle in ("SQL Editor", "Catalog", "Create schema", "Create volume", "workspace"):
        assert needle in joined_1_1_2, f"Missing {needle!r} in PROJ_DA_02 1.1.2 details"


def test_project_artifacts_upload_naming_serve_and_delete(tmp_path: Path) -> None:
    _seed_mini_data(tmp_path)
    repo_dir = tmp_path / "demo_repo"
    repo_dir.mkdir()

    # Check real projects.json repo_path + expected_artifacts wiring.
    real_view = build_projects_view(REAL_DATA_DIR, "STUDY_DATAANALYST")
    da02 = next(p for p in real_view["projects"] if p["id"] == "PROJ_DA_02")
    assert da02["artifacts_root_is_repo"] is True
    assert "Core-Medallion-Lakehouse-Pipeline" in da02["artifacts_root"]
    a116 = da02["stages"][0]["steps"][0]["action_items"][5]
    assert a116["accepts_artifacts"] is True
    assert a116["expected_artifacts"] == ["docs/images/01_unity_catalog_git.png"]

    da02b = next(p for p in real_view["projects"] if p["id"] == "PROJ_DA_02B")
    assert da02b["artifacts_root_is_repo"] is True
    assert "Core-Medallion-Lakehouse-Pipeline" in da02b["artifacts_root"]

    # Configure repo_path on mini project.
    doc = load_projects_raw(tmp_path)
    doc["schema_version"] = 2
    doc["projects"][0]["stages"][0]["steps"][0]["actions"] = [
        {
            "text": "📸 Screenshot result as `docs/images/01_join_audit.png`.",
            "details": ["Save cleanly without secrets."],
        }
    ]
    save_projects_raw(tmp_path, doc)

    # Reject non-existent directory cleanly.
    bad_repo = set_project_repo_path(tmp_path, "PROJ_1", str(tmp_path / "missing_dir"))
    assert bad_repo["ok"] is False

    # Set valid repo_path.
    ok_repo = set_project_repo_path(tmp_path, "PROJ_1", str(repo_dir))
    assert ok_repo["ok"] is True
    assert ok_repo["artifacts_root_is_repo"] is True

    # Upload PNG with generic filename -> auto-named to expected docs/images/01_join_audit.png.
    png_bytes = b"\x89PNG\r\n\x1a\n" + b"0" * 64
    up_png = save_project_artifact(tmp_path, "PROJ_1", "step_1", 0, "Screenshot 1.png", png_bytes)
    assert up_png["ok"] is True
    assert up_png["artifact"]["rel_path"] == "docs/images/01_join_audit.png"
    assert up_png["artifact"]["kind"] == "image"
    saved_png = repo_dir / "docs" / "images" / "01_join_audit.png"
    assert saved_png.is_file()
    assert saved_png.read_bytes() == png_bytes

    # Resolve file returns exact path & MIME type.
    resolved, mime, err = resolve_project_artifact_file(
        tmp_path, "PROJ_1", "docs/images/01_join_audit.png"
    )
    assert err == ""
    assert resolved == saved_png.resolve()
    assert mime == "image/png"

    # Upload second artifact as video -> keeps .mp4 extension and does not overwrite PNG.
    mp4_bytes = b"\x00\x00\x00\x18ftypmp42" + b"1" * 128
    up_mp4 = save_project_artifact(tmp_path, "PROJ_1", "step_1", 0, "walkthrough.mp4", mp4_bytes)
    assert up_mp4["ok"] is True
    assert up_mp4["artifact"]["kind"] == "video"
    assert up_mp4["artifact"]["rel_path"].endswith(".mp4")
    assert saved_png.is_file()
    assert up_mp4["total_artifacts"] == 2

    # Reject path traversal and unsupported extension.
    assert resolve_project_artifact_file(tmp_path, "PROJ_1", "../evil.png")[0] is None
    assert save_project_artifact(tmp_path, "PROJ_1", "step_1", 0, "malware.exe", b"mz")["ok"] is False

    # Validate passes and completion toggles preserve artifacts.
    assert validate_projects(tmp_path) == []
    assert set_action_done(tmp_path, "PROJ_1", "step_1", 0, True)["ok"] is True
    assert set_step_done(tmp_path, "PROJ_1", "step_1", True)["ok"] is True
    reloaded = build_projects_view(tmp_path, "STUDY_DEMO")["projects"][0]
    assert reloaded["total_artifacts"] == 2

    # Delete removes both metadata and file on disk.
    del_res = delete_project_artifact(
        tmp_path, "PROJ_1", "step_1", 0, up_png["artifact"]["id"], delete_file=True
    )
    assert del_res["ok"] is True
    assert del_res["total_artifacts"] == 1
    assert not saved_png.exists()


def test_detail_snippets_enrichment_validation_and_persistence(tmp_path: Path) -> None:
    _seed_mini_data(tmp_path)
    repo_dir = tmp_path / "repo_snip"
    repo_dir.mkdir()
    doc = load_projects_raw(tmp_path)
    doc["schema_version"] = 2
    doc["projects"][0]["repo_path"] = str(repo_dir)
    doc["projects"][0]["stages"][0]["steps"][0]["actions"] = [
        {
            "text": "📝 Write architecture diagram in `README.md`",
            "details": [
                "Open `README.md` in edit mode.",
                {
                    "text": "Paste the 4-box ASCII diagram:",
                    "snippet": {
                        "lang": "markdown",
                        "label": "ASCII diagram",
                        "code": "[A] -> [B] -> [C] -> [D]",
                    },
                },
            ],
        }
    ]
    save_projects_raw(tmp_path, doc)

    assert validate_projects(tmp_path) == []

    view = build_projects_view(tmp_path, "STUDY_DEMO")
    act = view["projects"][0]["stages"][0]["steps"][0]["action_items"][0]
    assert act["detail_snippet_count"] == 1
    assert "snippet" not in act["details"][0]
    assert act["details"][1]["snippet"]["code"] == "[A] -> [B] -> [C] -> [D]"
    assert act["details"][1]["snippet"]["label"] == "ASCII diagram"

    # Completion toggles and artifact upload preserve detail snippets intact.
    assert set_action_done(tmp_path, "PROJ_1", "step_1", 0, True)["ok"] is True
    assert set_step_done(tmp_path, "PROJ_1", "step_1", True)["ok"] is True
    png_bytes = b"\x89PNG\r\n\x1a\n" + b"0" * 32
    assert save_project_artifact(tmp_path, "PROJ_1", "step_1", 0, "arch.png", png_bytes)["ok"] is True

    reloaded_act = build_projects_view(tmp_path, "STUDY_DEMO")["projects"][0]["stages"][0]["steps"][0]["action_items"][0]
    assert reloaded_act["detail_snippet_count"] == 1
    assert reloaded_act["details"][1]["snippet"]["code"] == "[A] -> [B] -> [C] -> [D]"

    # Validation catches malformed detail dicts & snippets.
    bad = load_projects_raw(tmp_path)
    bad["projects"][0]["stages"][0]["steps"][0]["actions"][0]["details"] = [
        {"text": "   "},
        {"text": "Valid", "snippet": "not-a-dict"},
        {"text": "Valid 2", "snippet": {"lang": "sql", "code": "   "}},
    ]
    save_projects_raw(tmp_path, bad)
    issues = validate_projects(tmp_path)
    assert any("non-empty text string" in i for i in issues)
    assert any("snippet must be an object" in i for i in issues)
    assert any("snippet code must be a non-empty string" in i for i in issues)


def test_real_projects_have_copyable_detail_snippets() -> None:
    view = build_projects_view(REAL_DATA_DIR, "STUDY_DATAANALYST")
    for proj in view["projects"]:
        snip_count = sum(
            act["detail_snippet_count"]
            for stg in proj["stages"]
            for st in stg["steps"]
            for act in st["action_items"]
        )
        assert snip_count >= 3, f"Expected >= 3 detail snippets in {proj['id']}, found {snip_count}"

    da02 = next(p for p in view["projects"] if p["id"] == "PROJ_DA_02")
    d_1153 = da02["stages"][0]["steps"][0]["action_items"][4]["details"][2]
    assert d_1153["number"] == "1.1.5.3"
    assert "snippet" in d_1153
    code = d_1153["snippet"]["code"]
    for word in ("Storage", "Compute", "Unity Catalog", "Workspace"):
        assert word in code, f"Missing {word!r} in PROJ_DA_02 1.1.5.3 snippet"

    # Regression guard: zero detached step-level snippets remain across all real projects.
    for proj in view["projects"]:
        for stg in proj["stages"]:
            for st in stg["steps"]:
                assert not st.get("snippet"), (
                    f"Detached step-level snippet found on {proj['id']} {st['id']}"
                )

    # Regression guard: Azure cloud wiring stays scoped to PROJ_DA_02B, not PROJ_DA_02.
    da02_text = json.dumps(da02)
    for forbidden in ("ADLS Gen2", "Entra ID", "Part 2"):
        assert forbidden not in da02_text, (
            f"Unexpected Azure/Part 2 reference {forbidden!r} left in PROJ_DA_02"
        )

