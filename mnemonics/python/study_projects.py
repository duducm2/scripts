"""Hands-on study projects: schema, live Study Plan coverage resolution, and step state."""

from __future__ import annotations

import csv
import json
from pathlib import Path
from typing import Any

from plan_csv import _item_state, load_plan_tables

PROJECTS_FILENAME = "projects.json"

ACTION_CATEGORIES: tuple[dict[str, str], ...] = (
    {
        "id": "setup",
        "emoji": "⚙️",
        "label": "Setup",
        "description": "Workspace, repo, credentials, or data download/upload",
    },
    {
        "id": "build",
        "emoji": "🛠️",
        "label": "Build",
        "description": "Code, SQL, DAX, transforms, pipelines, or dashboards",
    },
    {
        "id": "validate",
        "emoji": "🧪",
        "label": "Validate",
        "description": "Checks, audits, constraints, recovery, or testing",
    },
    {
        "id": "doc",
        "emoji": "📝",
        "label": "Document & Ship",
        "description": "README, logbook, narrative, commit/PR, or publish",
    },
    {
        "id": "screenshot",
        "emoji": "📸",
        "label": "Screenshot",
        "description": "Take a print screen or export visual for portfolio",
    },
    {
        "id": "record",
        "emoji": "🎥",
        "label": "Record",
        "description": "Record a short demo clip or GIF walkthrough",
    },
)


def _parse_action_category(text: str) -> tuple[str, str, str, str]:
    stripped = (text or "").lstrip()
    for cat in ACTION_CATEGORIES:
        emoji = cat["emoji"]
        base = emoji.replace("\ufe0f", "")
        for prefix in (emoji, base):
            if stripped.startswith(prefix):
                rest = stripped[len(prefix) :]
                if rest.startswith("\ufe0f"):
                    rest = rest[1:]
                return cat["id"], emoji, cat["label"], rest.lstrip()
    return "", "", "", text


def projects_path(data_dir: Path) -> Path:
    return Path(data_dir) / PROJECTS_FILENAME


def load_projects_raw(data_dir: Path) -> dict[str, Any]:
    path = projects_path(data_dir)
    if not path.is_file():
        return {"schema_version": 1, "projects": []}
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {"schema_version": 1, "projects": []}
    if not isinstance(raw, dict):
        return {"schema_version": 1, "projects": []}
    projects = raw.get("projects")
    if not isinstance(projects, list):
        projects = []
    return {
        "schema_version": int(raw.get("schema_version") or 1),
        "projects": projects,
    }


def save_projects_raw(data_dir: Path, doc: dict[str, Any]) -> None:
    path = projects_path(data_dir)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(doc, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )


def _split_section_path(section_path: str) -> tuple[str, str]:
    text = (section_path or "").strip()
    if not text:
        return "Backlog", ""
    parts = [p.strip() for p in text.split(" > ") if p.strip()]
    if not parts:
        return "Backlog", ""
    if len(parts) == 1:
        return parts[0], ""
    return parts[0], " > ".join(parts[1:])


def _plan_item_index(data_dir: Path, study_id: str) -> dict[str, dict[str, Any]]:
    tables = load_plan_tables(Path(data_dir))
    plan_ids = {
        (p.get("id") or "").strip()
        for p in tables["plans"]
        if (p.get("study_id") or "").strip() == study_id and (p.get("id") or "").strip()
    }
    index: dict[str, dict[str, Any]] = {}
    for row in tables["plan_items"]:
        pid = (row.get("plan_id") or "").strip()
        if plan_ids and pid not in plan_ids:
            continue
        iid = (row.get("id") or "").strip()
        if not iid:
            continue
        sp = (row.get("section_path") or "").strip()
        phase, subsection = _split_section_path(sp)
        st = _item_state(row.get("checked") or "")
        try:
            sort_order = int(row.get("sort_order") or "0")
        except ValueError:
            sort_order = 0
        index[iid] = {
            "id": iid,
            "plan_id": pid,
            "section_path": sp,
            "phase": phase,
            "subsection": subsection,
            "text": (row.get("text") or "").strip(),
            "state": st,
            "checked": st == "done",
            "sort_order": sort_order,
        }
    return index


def _normalize_action(raw_action: Any) -> tuple[str, list[str]]:
    if isinstance(raw_action, dict):
        text = str(raw_action.get("text") or "")
        raw_details = raw_action.get("details")
        if isinstance(raw_details, list):
            return text, [str(d) for d in raw_details]
        return text, []
    return str(raw_action or ""), []


def _resolve_actions_done(raw_step: dict[str, Any], count: int) -> list[bool]:
    fallback = bool(raw_step.get("done"))
    raw_done = raw_step.get("actions_done")
    if not isinstance(raw_done, list):
        return [fallback] * count
    out = [bool(x) for x in raw_done[:count]]
    if len(out) < count:
        out.extend([fallback] * (count - len(out)))
    return out


def _enrich_project(
    proj: dict[str, Any], item_index: dict[str, dict[str, Any]]
) -> dict[str, Any]:
    raw_stages = proj.get("stages") or []
    stages: list[dict[str, Any]] = []
    total_steps = 0
    done_steps = 0
    total_actions = 0
    done_actions = 0
    total_details = 0
    category_counts: dict[str, int] = {c["id"]: 0 for c in ACTION_CATEGORIES}
    step_refs_by_item: dict[str, list[dict[str, str]]] = {}

    for s_idx, raw_stage in enumerate(raw_stages, start=1):
        raw_steps = raw_stage.get("steps") or []
        steps: list[dict[str, Any]] = []
        stage_done = 0
        for t_idx, raw_step in enumerate(raw_steps, start=1):
            step_number = f"{s_idx}.{t_idx}"
            step_id = str(raw_step.get("id") or "").strip()
            step_title = str(raw_step.get("title") or "").strip()
            is_done = bool(raw_step.get("done"))
            total_steps += 1
            if is_done:
                done_steps += 1
                stage_done += 1

            plan_item_ids: list[str] = []
            seen_ids: set[str] = set()
            for raw_id in raw_step.get("plan_item_ids") or []:
                iid = str(raw_id or "").strip()
                if iid and iid not in seen_ids:
                    seen_ids.add(iid)
                    plan_item_ids.append(iid)

            practiced_items: list[dict[str, Any]] = []
            for iid in plan_item_ids:
                meta = item_index.get(iid)
                if meta:
                    practiced_items.append(
                        {
                            "id": meta["id"],
                            "phase": meta["phase"],
                            "subsection": meta["subsection"],
                            "text": meta["text"],
                            "state": meta["state"],
                        }
                    )
                else:
                    practiced_items.append(
                        {
                            "id": iid,
                            "phase": "Unknown",
                            "subsection": "",
                            "text": iid,
                            "state": "todo",
                        }
                    )
                step_refs_by_item.setdefault(iid, []).append(
                    {
                        "step_id": step_id,
                        "step_number": step_number,
                        "title": step_title,
                    }
                )

            normalized_actions = [
                _normalize_action(a) for a in (raw_step.get("actions") or [])
            ]
            raw_actions = [text for text, _details in normalized_actions]
            actions_done = _resolve_actions_done(raw_step, len(normalized_actions))
            action_items = []
            step_total_details = 0
            for a_idx, (text, details) in enumerate(normalized_actions):
                cat_id, cat_emoji, cat_label, display_text = _parse_action_category(text)
                if cat_id:
                    category_counts[cat_id] += 1
                detail_items = [
                    {
                        "index": d_idx,
                        "id": f"{step_id}__a{a_idx + 1}__d{d_idx + 1}",
                        "number": f"{step_number}.{a_idx + 1}.{d_idx + 1}",
                        "text": d_text,
                    }
                    for d_idx, d_text in enumerate(details)
                ]
                step_total_details += len(detail_items)
                action_items.append(
                    {
                        "index": a_idx,
                        "id": f"{step_id}__a{a_idx + 1}",
                        "number": f"{step_number}.{a_idx + 1}",
                        "text": text,
                        "display_text": display_text,
                        "category": cat_id,
                        "category_emoji": cat_emoji,
                        "category_label": cat_label,
                        "done": actions_done[a_idx],
                        "details": detail_items,
                        "detail_count": len(detail_items),
                    }
                )
            step_done_actions = sum(1 for d in actions_done if d)
            step_total_actions = len(actions_done)
            total_actions += step_total_actions
            done_actions += step_done_actions
            total_details += step_total_details

            step_out: dict[str, Any] = {
                "id": step_id,
                "step_number": step_number,
                "title": step_title,
                "tool": str(raw_step.get("tool") or "").strip(),
                "actions": raw_actions,
                "action_items": action_items,
                "done_actions": step_done_actions,
                "total_actions": step_total_actions,
                "total_details": step_total_details,
                "practicing": str(raw_step.get("practicing") or "").strip(),
                "done_check": str(raw_step.get("done_check") or "").strip(),
                "done": is_done,
                "plan_item_ids": plan_item_ids,
                "practiced_items": practiced_items,
            }
            if raw_step.get("snippet"):
                step_out["snippet"] = raw_step["snippet"]
            steps.append(step_out)

        stages.append(
            {
                "id": str(raw_stage.get("id") or f"stage_{s_idx}").strip(),
                "stage_number": s_idx,
                "title": str(raw_stage.get("title") or "").strip(),
                "summary": str(raw_stage.get("summary") or "").strip(),
                "done_steps": stage_done,
                "total_steps": len(steps),
                "steps": steps,
            }
        )

    # Build ordered coverage tree grouped by Phase -> Subsection -> Items.
    unique_items: list[tuple[int, str, dict[str, Any]]] = []
    for iid in step_refs_by_item:
        meta = item_index.get(iid)
        if meta:
            unique_items.append((meta["sort_order"], iid, meta))
        else:
            unique_items.append(
                (
                    10**9,
                    iid,
                    {
                        "id": iid,
                        "phase": "Unlinked",
                        "subsection": "",
                        "text": iid,
                        "state": "todo",
                        "sort_order": 10**9,
                    },
                )
            )
    unique_items.sort(key=lambda t: (t[0], t[1]))

    phase_map: dict[str, dict[str, Any]] = {}
    phase_order: list[str] = []
    for _sort_order, iid, meta in unique_items:
        ph = meta["phase"]
        sub = meta["subsection"]
        if ph not in phase_map:
            phase_order.append(ph)
            phase_map[ph] = {"phase": ph, "task_count": 0, "_subs": {}, "_sub_order": []}
        p_entry = phase_map[ph]
        p_entry["task_count"] += 1
        if sub not in p_entry["_subs"]:
            p_entry["_sub_order"].append(sub)
            p_entry["_subs"][sub] = []
        p_entry["_subs"][sub].append(
            {
                "id": iid,
                "text": meta["text"],
                "state": meta["state"],
                "step_refs": step_refs_by_item.get(iid, []),
            }
        )

    phases: list[dict[str, Any]] = []
    for ph in phase_order:
        p_entry = phase_map[ph]
        subs = [
            {"title": sub, "items": p_entry["_subs"][sub]}
            for sub in p_entry["_sub_order"]
        ]
        phases.append(
            {
                "phase": ph,
                "task_count": p_entry["task_count"],
                "subsections": subs,
            }
        )

    backlog_items: list[dict[str, Any]] = []
    for raw_bid in proj.get("backlog_item_ids") or []:
        bid = str(raw_bid or "").strip()
        if not bid:
            continue
        meta = item_index.get(bid)
        if meta:
            backlog_items.append(
                {
                    "id": meta["id"],
                    "text": meta["text"],
                    "state": meta["state"],
                }
            )
        else:
            backlog_items.append({"id": bid, "text": bid, "state": "todo"})

    pct = round(done_steps / total_steps * 100) if total_steps else 0
    return {
        "id": str(proj.get("id") or "").strip(),
        "study_id": str(proj.get("study_id") or "").strip(),
        "order": int(proj.get("order") or 0),
        "title": str(proj.get("title") or "").strip(),
        "tagline": str(proj.get("tagline") or "").strip(),
        "estimated_time": str(proj.get("estimated_time") or "").strip(),
        "stack": [str(s) for s in (proj.get("stack") or [])],
        "business_goal": str(proj.get("business_goal") or "").strip(),
        "dataset": dict(proj.get("dataset") or {}),
        "deliverables": [str(d) for d in (proj.get("deliverables") or [])],
        "backlog_item_ids": [str(b) for b in (proj.get("backlog_item_ids") or [])],
        "total_steps": total_steps,
        "done_steps": done_steps,
        "total_actions": total_actions,
        "done_actions": done_actions,
        "total_details": total_details,
        "category_counts": category_counts,
        "pct": pct,
        "stages": stages,
        "coverage": {
            "phase_count": len(phases),
            "task_count": len(unique_items),
            "phases": phases,
            "backlog_items": backlog_items,
        },
    }


def build_projects_view(data_dir: Path, study_id: str) -> dict[str, Any]:
    data_dir = Path(data_dir)
    study_id = (study_id or "").strip()
    doc = load_projects_raw(data_dir)
    raw_projects = [
        p
        for p in doc.get("projects") or []
        if isinstance(p, dict) and str(p.get("study_id") or "").strip() == study_id
    ]
    raw_projects.sort(
        key=lambda p: (int(p.get("order") or 0), str(p.get("id") or ""))
    )
    item_index = _plan_item_index(data_dir, study_id) if raw_projects else {}
    enriched = [_enrich_project(p, item_index) for p in raw_projects]
    return {
        "ok": True,
        "study_id": study_id,
        "source_file": str(projects_path(data_dir).resolve()),
        "projects": enriched,
        "count": len(enriched),
        "action_categories": [dict(c) for c in ACTION_CATEGORIES],
    }


def set_step_done(
    data_dir: Path, project_id: str, step_id: str, done: bool
) -> dict[str, Any]:
    data_dir = Path(data_dir)
    project_id = (project_id or "").strip()
    step_id = (step_id or "").strip()
    if not project_id or not step_id:
        return {"ok": False, "error": "project_id and step_id are required."}
    doc = load_projects_raw(data_dir)
    target_proj = None
    target_step = None
    for proj in doc.get("projects") or []:
        if not isinstance(proj, dict):
            continue
        if str(proj.get("id") or "").strip() != project_id:
            continue
        target_proj = proj
        for stage in proj.get("stages") or []:
            if not isinstance(stage, dict):
                continue
            for step in stage.get("steps") or []:
                if not isinstance(step, dict):
                    continue
                if str(step.get("id") or "").strip() == step_id:
                    target_step = step
                    break
            if target_step is not None:
                break
        break
    if target_proj is None:
        return {"ok": False, "error": f"Project {project_id} not found."}
    if target_step is None:
        return {
            "ok": False,
            "error": f"Step {step_id} not found in project {project_id}.",
        }
    raw_actions = target_step.get("actions") or []
    actions_done = [bool(done)] * len(raw_actions)
    target_step["done"] = bool(done)
    target_step["actions_done"] = actions_done
    save_projects_raw(data_dir, doc)

    total_steps = 0
    done_steps = 0
    total_actions = 0
    done_actions = 0
    for stage in target_proj.get("stages") or []:
        for step in (stage.get("steps") or []) if isinstance(stage, dict) else []:
            total_steps += 1
            if step.get("done"):
                done_steps += 1
            s_actions = step.get("actions") or []
            s_done = _resolve_actions_done(step, len(s_actions))
            total_actions += len(s_done)
            done_actions += sum(1 for d in s_done if d)
    pct = round(done_steps / total_steps * 100) if total_steps else 0
    return {
        "ok": True,
        "project_id": project_id,
        "step_id": step_id,
        "done": bool(done),
        "actions_done": actions_done,
        "done_steps": done_steps,
        "total_steps": total_steps,
        "done_actions": done_actions,
        "total_actions": total_actions,
        "pct": pct,
    }


def set_action_done(
    data_dir: Path,
    project_id: str,
    step_id: str,
    action_index: int,
    done: bool,
) -> dict[str, Any]:
    data_dir = Path(data_dir)
    project_id = (project_id or "").strip()
    step_id = (step_id or "").strip()
    if not project_id or not step_id:
        return {"ok": False, "error": "project_id and step_id are required."}
    if isinstance(action_index, bool) or not isinstance(action_index, int):
        return {"ok": False, "error": "action_index must be an integer."}
    doc = load_projects_raw(data_dir)
    target_proj = None
    target_step = None
    for proj in doc.get("projects") or []:
        if not isinstance(proj, dict):
            continue
        if str(proj.get("id") or "").strip() != project_id:
            continue
        target_proj = proj
        for stage in proj.get("stages") or []:
            if not isinstance(stage, dict):
                continue
            for step in stage.get("steps") or []:
                if not isinstance(step, dict):
                    continue
                if str(step.get("id") or "").strip() == step_id:
                    target_step = step
                    break
            if target_step is not None:
                break
        break
    if target_proj is None:
        return {"ok": False, "error": f"Project {project_id} not found."}
    if target_step is None:
        return {
            "ok": False,
            "error": f"Step {step_id} not found in project {project_id}.",
        }
    raw_actions = target_step.get("actions") or []
    if action_index < 0 or action_index >= len(raw_actions):
        return {
            "ok": False,
            "error": f"action_index {action_index} out of range (0..{len(raw_actions) - 1}).",
        }
    actions_done = _resolve_actions_done(target_step, len(raw_actions))
    actions_done[action_index] = bool(done)
    target_step["actions_done"] = actions_done
    target_step["done"] = bool(actions_done) and all(actions_done)
    save_projects_raw(data_dir, doc)

    total_steps = 0
    done_steps = 0
    total_actions = 0
    done_actions = 0
    for stage in target_proj.get("stages") or []:
        for step in (stage.get("steps") or []) if isinstance(stage, dict) else []:
            total_steps += 1
            if step.get("done"):
                done_steps += 1
            s_actions = step.get("actions") or []
            s_done = _resolve_actions_done(step, len(s_actions))
            total_actions += len(s_done)
            done_actions += sum(1 for d in s_done if d)
    pct = round(done_steps / total_steps * 100) if total_steps else 0
    return {
        "ok": True,
        "project_id": project_id,
        "step_id": step_id,
        "action_index": action_index,
        "action_done": bool(done),
        "step_done": target_step["done"],
        "actions_done": actions_done,
        "done_steps": done_steps,
        "total_steps": total_steps,
        "done_actions": done_actions,
        "total_actions": total_actions,
        "pct": pct,
    }


def _read_ids(csv_path: Path, key: str = "id") -> set[str]:
    if not csv_path.is_file():
        return set()
    with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
        return {
            (row.get(key) or "").strip()
            for row in csv.DictReader(f)
            if (row.get(key) or "").strip()
        }


def validate_projects(data_dir: Path) -> list[str]:
    data_dir = Path(data_dir)
    issues: list[str] = []
    doc = load_projects_raw(data_dir)
    projects = doc.get("projects") or []

    studies_csv = data_dir / "studies.csv"
    known_studies = _read_ids(studies_csv) if studies_csv.is_file() else set()
    plan_items_csv = data_dir / "plan_items.csv"
    known_items = _read_ids(plan_items_csv) if plan_items_csv.is_file() else set()

    seen_proj_ids: set[str] = set()
    seen_step_ids: set[str] = set()

    for p_idx, proj in enumerate(projects, start=1):
        if not isinstance(proj, dict):
            issues.append(f"Project #{p_idx} is not an object.")
            continue
        pid = str(proj.get("id") or "").strip()
        if not pid:
            issues.append(f"Project #{p_idx} is missing id.")
            continue
        if pid in seen_proj_ids:
            issues.append(f"Duplicate project id: {pid}")
        seen_proj_ids.add(pid)

        sid = str(proj.get("study_id") or "").strip()
        if not sid:
            issues.append(f"Project {pid} is missing study_id.")
        elif known_studies and sid not in known_studies:
            issues.append(f"Project {pid} has unknown study_id: {sid}")

        for field in ("title", "tagline", "business_goal"):
            if not str(proj.get(field) or "").strip():
                issues.append(f"Project {pid} is missing {field}.")

        dataset = proj.get("dataset")
        if not isinstance(dataset, dict):
            issues.append(f"Project {pid} is missing dataset object.")
        else:
            for d_field in ("name", "source", "how_to_get"):
                if not str(dataset.get(d_field) or "").strip():
                    issues.append(f"Project {pid} dataset is missing {d_field}.")

        deliverables = proj.get("deliverables")
        if not isinstance(deliverables, list) or not deliverables:
            issues.append(f"Project {pid} must have at least one deliverable.")

        for bid in proj.get("backlog_item_ids") or []:
            bid_s = str(bid or "").strip()
            if known_items and bid_s not in known_items:
                issues.append(f"Project {pid} references unknown backlog item: {bid_s}")

        stages = proj.get("stages")
        if not isinstance(stages, list) or not stages:
            issues.append(f"Project {pid} must have at least one stage.")
            continue

        seen_stage_ids: set[str] = set()
        for s_idx, stage in enumerate(stages, start=1):
            if not isinstance(stage, dict):
                issues.append(f"Project {pid} stage #{s_idx} is not an object.")
                continue
            st_id = str(stage.get("id") or "").strip()
            if not st_id:
                issues.append(f"Project {pid} stage #{s_idx} is missing id.")
            elif st_id in seen_stage_ids:
                issues.append(f"Project {pid} has duplicate stage id: {st_id}")
            seen_stage_ids.add(st_id)
            if not str(stage.get("title") or "").strip():
                issues.append(f"Project {pid} stage {st_id or s_idx} is missing title.")
            steps = stage.get("steps")
            if not isinstance(steps, list) or not steps:
                issues.append(
                    f"Project {pid} stage {st_id or s_idx} must have at least one step."
                )
                continue
            for t_idx, step in enumerate(steps, start=1):
                if not isinstance(step, dict):
                    issues.append(
                        f"Project {pid} stage {st_id} step #{t_idx} is not an object."
                    )
                    continue
                step_id = str(step.get("id") or "").strip()
                if not step_id:
                    issues.append(
                        f"Project {pid} stage {st_id} step #{t_idx} is missing id."
                    )
                elif step_id in seen_step_ids:
                    issues.append(f"Duplicate step id: {step_id}")
                seen_step_ids.add(step_id)
                for req in ("title", "tool", "practicing", "done_check"):
                    if not str(step.get(req) or "").strip():
                        issues.append(f"Step {step_id or t_idx} is missing {req}.")
                actions = step.get("actions")
                if not isinstance(actions, list) or not actions:
                    issues.append(
                        f"Step {step_id or t_idx} actions must be a non-empty list."
                    )
                else:
                    for a_idx, act in enumerate(actions, start=1):
                        if isinstance(act, str):
                            if not act.strip():
                                issues.append(
                                    f"Step {step_id or t_idx} action #{a_idx} string must be non-empty."
                                )
                        elif isinstance(act, dict):
                            act_text = act.get("text")
                            if not isinstance(act_text, str) or not act_text.strip():
                                issues.append(
                                    f"Step {step_id or t_idx} action #{a_idx} dict must have a non-empty text string."
                                )
                            if "details" in act:
                                dets = act.get("details")
                                if not isinstance(dets, list) or not all(
                                    isinstance(d, str) and d.strip() for d in dets
                                ):
                                    issues.append(
                                        f"Step {step_id or t_idx} action #{a_idx} details must be a list of non-empty strings."
                                    )
                        else:
                            issues.append(
                                f"Step {step_id or t_idx} action #{a_idx} must be a non-empty string or object with text."
                            )
                if "actions_done" in step:
                    ad = step.get("actions_done")
                    if (
                        not isinstance(ad, list)
                        or not all(isinstance(x, bool) for x in ad)
                        or (isinstance(actions, list) and len(ad) > len(actions))
                    ):
                        issues.append(
                            f"Step {step_id or t_idx} actions_done must be a list of booleans with length <= len(actions)."
                        )
                plan_ids = step.get("plan_item_ids")
                if not isinstance(plan_ids, list):
                    issues.append(
                        f"Step {step_id or t_idx} plan_item_ids must be a list."
                    )
                else:
                    for raw_iid in plan_ids:
                        iid = str(raw_iid or "").strip()
                        if known_items and iid not in known_items:
                            issues.append(
                                f"Step {step_id or t_idx} references unknown plan item: {iid}"
                            )
    return issues
