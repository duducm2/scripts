"""Hands-on study projects: schema, live Study Plan coverage resolution, and step state."""

from __future__ import annotations

import csv
import json
import re
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
from urllib.parse import quote

from plan_csv import _item_state, load_plan_tables

PROJECTS_FILENAME = "projects.json"

ALLOWED_IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".svg"}
ALLOWED_VIDEO_EXTS = {".mp4", ".webm", ".mov", ".mkv"}
ALLOWED_ARTIFACT_EXTS = ALLOWED_IMAGE_EXTS | ALLOWED_VIDEO_EXTS
MAX_ARTIFACT_BYTES = 150 * 1024 * 1024  # 150 MB

ARTIFACT_MIME_TYPES: dict[str, str] = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".webp": "image/webp",
    ".gif": "image/gif",
    ".svg": "image/svg+xml",
    ".mp4": "video/mp4",
    ".webm": "video/webm",
    ".mov": "video/quicktime",
    ".mkv": "video/x-matroska",
}

_EXPECTED_ARTIFACT_RE = re.compile(
    r"`((?:[A-Za-z0-9_.-]+/)*[A-Za-z0-9_.-]+\.(?:png|jpe?g|webp|gif|mp4|webm|mov))`",
    re.IGNORECASE,
)
_GENERIC_UPLOAD_STEMS = {
    "clipboard",
    "image",
    "pasted",
    "blob",
    "screenshot",
    "recording",
    "capture",
}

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


def _normalize_detail(raw_detail: Any) -> tuple[str, dict[str, str] | None]:
    if isinstance(raw_detail, dict):
        text = str(raw_detail.get("text") or "")
        raw_snip = raw_detail.get("snippet")
        snip: dict[str, str] | None = None
        if isinstance(raw_snip, dict) and str(raw_snip.get("code") or "").strip():
            snip = {
                "lang": str(raw_snip.get("lang") or "").strip(),
                "label": str(raw_snip.get("label") or "").strip(),
                "code": str(raw_snip.get("code") or ""),
            }
        return text, snip
    return str(raw_detail or ""), None


def _normalize_action_details(
    raw_action: Any,
) -> tuple[str, list[tuple[str, dict[str, str] | None]]]:
    if isinstance(raw_action, dict):
        text = str(raw_action.get("text") or "")
        raw_details = raw_action.get("details")
        if isinstance(raw_details, list):
            return text, [_normalize_detail(d) for d in raw_details]
        return text, []
    return str(raw_action or ""), []


def _normalize_action(raw_action: Any) -> tuple[str, list[str]]:
    text, detail_pairs = _normalize_action_details(raw_action)
    return text, [d_text for d_text, _snip in detail_pairs]


def _extract_raw_artifacts(raw_action: Any) -> list[dict[str, Any]]:
    if not isinstance(raw_action, dict):
        return []
    raw_arts = raw_action.get("artifacts")
    if not isinstance(raw_arts, list):
        return []
    return [a for a in raw_arts if isinstance(a, dict)]


def _artifact_kind(ext: str) -> str:
    return "video" if (ext or "").lower() in ALLOWED_VIDEO_EXTS else "image"


def project_artifacts_root(data_dir: Path, proj: dict[str, Any]) -> tuple[Path, bool]:
    repo_raw = str(proj.get("repo_path") or "").strip()
    if repo_raw:
        return Path(repo_raw).expanduser(), True
    pid = _sanitize_stem(str(proj.get("id") or "project"))
    return Path(data_dir).parent / "output" / "project_artifacts" / pid, False


def _sanitize_stem(name: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9_-]+", "_", (name or "").strip())
    cleaned = re.sub(r"_+", "_", cleaned).strip("._-")
    return cleaned or "artifact"


def _extract_expected_artifacts(text: str, details: list[str]) -> list[str]:
    found: list[str] = []
    seen: set[str] = set()
    for chunk in [text, *details]:
        for match in _EXPECTED_ARTIFACT_RE.finditer(chunk or ""):
            raw = match.group(1).replace("\\", "/").strip()
            if not raw or raw.startswith("/") or "*" in raw:
                continue
            parts = [p for p in raw.split("/") if p]
            if any(p in (".", "..") for p in parts):
                continue
            if len(parts) == 1:
                norm = f"docs/images/{parts[0]}"
            else:
                norm = "/".join(parts)
            key = norm.lower()
            if key not in seen:
                seen.add(key)
                found.append(norm)
    return found


def _safe_rel_path(rel_path: str) -> str | None:
    norm = (rel_path or "").replace("\\", "/").strip()
    if not norm or norm.startswith("/") or ":" in norm:
        return None
    parts = [p for p in norm.split("/") if p]
    if not parts or any(p in (".", "..") for p in parts):
        return None
    return "/".join(parts)


def _dedupe_rel_path(folder: str, stem: str, ext: str, existing: set[str]) -> str:
    candidate = f"{folder}/{stem}{ext}"
    if candidate.lower() not in existing:
        return candidate
    n = 2
    while True:
        cand = f"{folder}/{stem}_{n}{ext}"
        if cand.lower() not in existing:
            return cand
        n += 1


def _choose_artifact_rel_path(
    step_id: str,
    action_index: int,
    original_filename: str,
    ext: str,
    expected_paths: list[str],
    existing_rel_paths: list[str],
) -> str:
    ext = ext.lower()
    kind = _artifact_kind(ext)
    is_gif = ext == ".gif"
    existing_lower = {p.lower() for p in existing_rel_paths}
    existing_stems_by_kind: set[tuple[str, str]] = set()
    for p in existing_rel_paths:
        pp = Path(p)
        existing_stems_by_kind.add((pp.parent.as_posix().lower(), pp.stem.lower(), _artifact_kind(pp.suffix)))

    def _matches_kind(exp_path: str) -> bool:
        if is_gif:
            return True
        return _artifact_kind(Path(exp_path).suffix) == kind

    matching_expected = [e for e in expected_paths if _matches_kind(e)]
    for exp in matching_expected:
        ep = Path(exp)
        folder = ep.parent.as_posix() if ep.parent.as_posix() != "." else "docs/images"
        key = (folder.lower(), ep.stem.lower(), kind)
        if key not in existing_stems_by_kind and f"{folder}/{ep.stem}{ext}".lower() not in existing_lower:
            return f"{folder}/{ep.stem}{ext}"

    orig_stem = Path(original_filename or "").stem.strip().lower()
    is_generic = (not orig_stem) or orig_stem in _GENERIC_UPLOAD_STEMS or orig_stem.startswith("screenshot") or orig_stem.startswith("pasted")
    if is_generic:
        if matching_expected:
            ep = Path(matching_expected[0])
            folder = ep.parent.as_posix() if ep.parent.as_posix() != "." else "docs/images"
            return _dedupe_rel_path(folder, ep.stem, ext, existing_lower)
        safe_step = _sanitize_stem(step_id or "step")
        return _dedupe_rel_path("docs/images", f"{safe_step}_a{action_index + 1}", ext, existing_lower)

    return _dedupe_rel_path("docs/images", _sanitize_stem(Path(original_filename).stem), ext, existing_lower)


def _enrich_artifact(
    raw_art: dict[str, Any], project_id: str, artifacts_root: Path
) -> dict[str, Any]:
    rel_path = _safe_rel_path(str(raw_art.get("rel_path") or "")) or str(raw_art.get("rel_path") or "")
    filename = str(raw_art.get("filename") or (Path(rel_path).name if rel_path else "")).strip()
    ext = Path(filename or rel_path).suffix.lower()
    kind = str(raw_art.get("kind") or _artifact_kind(ext)).strip().lower()
    if kind not in ("image", "video"):
        kind = _artifact_kind(ext)
    exists = False
    abs_path = ""
    mtime_int = 0
    size_bytes = int(raw_art.get("size_bytes") or 0)
    if rel_path:
        try:
            root_res = artifacts_root.resolve()
            candidate = (artifacts_root / rel_path).resolve()
            candidate.relative_to(root_res)
            abs_path = str(candidate)
            if candidate.is_file():
                exists = True
                st = candidate.stat()
                mtime_int = int(st.st_mtime)
                size_bytes = int(st.st_size)
        except (OSError, ValueError):
            exists = False
    url = (
        f"/api/projects/artifact/file?project_id={quote(project_id)}"
        f"&rel_path={quote(rel_path)}&v={mtime_int}"
        if rel_path
        else ""
    )
    return {
        "id": str(raw_art.get("id") or "").strip(),
        "rel_path": rel_path,
        "filename": filename,
        "kind": kind,
        "size_bytes": size_bytes,
        "uploaded_at": str(raw_art.get("uploaded_at") or "").strip(),
        "abs_path": abs_path,
        "exists": exists,
        "url": url,
    }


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
    proj: dict[str, Any],
    item_index: dict[str, dict[str, Any]],
    data_dir: Path | None = None,
) -> dict[str, Any]:
    proj_id = str(proj.get("id") or "").strip()
    repo_path = str(proj.get("repo_path") or "").strip()
    if data_dir is not None:
        artifacts_root, artifacts_root_is_repo = project_artifacts_root(data_dir, proj)
    elif repo_path:
        artifacts_root, artifacts_root_is_repo = Path(repo_path).expanduser(), True
    else:
        artifacts_root, artifacts_root_is_repo = (
            Path("project_artifacts") / _sanitize_stem(proj_id or "project"),
            False,
        )
    raw_stages = proj.get("stages") or []
    stages: list[dict[str, Any]] = []
    total_steps = 0
    done_steps = 0
    total_actions = 0
    done_actions = 0
    total_details = 0
    total_artifacts = 0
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

            raw_action_list = raw_step.get("actions") or []
            normalized_action_details = [
                _normalize_action_details(a) for a in raw_action_list
            ]
            raw_actions = [text for text, _details in normalized_action_details]
            actions_done = _resolve_actions_done(raw_step, len(normalized_action_details))
            action_items = []
            step_total_details = 0
            for a_idx, (text, detail_pairs) in enumerate(normalized_action_details):
                cat_id, cat_emoji, cat_label, display_text = _parse_action_category(text)
                if cat_id:
                    category_counts[cat_id] += 1
                detail_items = []
                detail_snippet_count = 0
                for d_idx, (d_text, d_snip) in enumerate(detail_pairs):
                    detail_entry: dict[str, Any] = {
                        "index": d_idx,
                        "id": f"{step_id}__a{a_idx + 1}__d{d_idx + 1}",
                        "number": f"{step_number}.{a_idx + 1}.{d_idx + 1}",
                        "text": d_text,
                    }
                    if d_snip:
                        detail_entry["snippet"] = d_snip
                        detail_snippet_count += 1
                    detail_items.append(detail_entry)
                details = [d_text for d_text, _d_snip in detail_pairs]
                step_total_details += len(detail_items)
                expected_artifacts = _extract_expected_artifacts(text, details)
                enriched_artifacts = [
                    _enrich_artifact(raw_art, proj_id, artifacts_root)
                    for raw_art in _extract_raw_artifacts(raw_action_list[a_idx])
                ]
                total_artifacts += len(enriched_artifacts)
                accepts_artifacts = cat_id in ("screenshot", "record") or bool(enriched_artifacts)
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
                        "detail_snippet_count": detail_snippet_count,
                        "artifacts": enriched_artifacts,
                        "expected_artifacts": expected_artifacts,
                        "accepts_artifacts": accepts_artifacts,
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
        "id": proj_id,
        "study_id": str(proj.get("study_id") or "").strip(),
        "order": int(proj.get("order") or 0),
        "title": str(proj.get("title") or "").strip(),
        "tagline": str(proj.get("tagline") or "").strip(),
        "estimated_time": str(proj.get("estimated_time") or "").strip(),
        "repo_path": repo_path,
        "artifacts_root": str(artifacts_root),
        "artifacts_root_is_repo": artifacts_root_is_repo,
        "artifacts_dir": str(artifacts_root / "docs" / "images"),
        "total_artifacts": total_artifacts,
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
    enriched = [_enrich_project(p, item_index, data_dir=data_dir) for p in raw_projects]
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


def _find_proj_step(
    doc: dict[str, Any], project_id: str, step_id: str
) -> tuple[dict[str, Any] | None, dict[str, Any] | None]:
    for proj in doc.get("projects") or []:
        if not isinstance(proj, dict):
            continue
        if str(proj.get("id") or "").strip() != project_id:
            continue
        for stage in proj.get("stages") or []:
            if not isinstance(stage, dict):
                continue
            for step in stage.get("steps") or []:
                if not isinstance(step, dict):
                    continue
                if str(step.get("id") or "").strip() == step_id:
                    return proj, step
        return proj, None
    return None, None


def _count_project_artifacts(proj: dict[str, Any]) -> int:
    total = 0
    for stage in proj.get("stages") or []:
        if not isinstance(stage, dict):
            continue
        for step in stage.get("steps") or []:
            if not isinstance(step, dict):
                continue
            for act in step.get("actions") or []:
                total += len(_extract_raw_artifacts(act))
    return total


def save_project_artifact(
    data_dir: Path,
    project_id: str,
    step_id: str,
    action_index: int,
    filename: str,
    content: bytes,
) -> dict[str, Any]:
    data_dir = Path(data_dir)
    project_id = (project_id or "").strip()
    step_id = (step_id or "").strip()
    if not project_id or not step_id:
        return {"ok": False, "error": "project_id and step_id are required."}
    if isinstance(action_index, bool) or not isinstance(action_index, int):
        return {"ok": False, "error": "action_index must be an integer."}
    if not content:
        return {"ok": False, "error": "Uploaded file is empty."}
    if len(content) > MAX_ARTIFACT_BYTES:
        return {
            "ok": False,
            "error": f"File exceeds max size of {MAX_ARTIFACT_BYTES // (1024 * 1024)} MB.",
        }

    orig_name = (filename or "").replace("\\", "/").strip()
    if ".." in orig_name.split("/"):
        return {"ok": False, "error": "Invalid filename."}
    base_name = Path(orig_name).name
    ext = Path(base_name).suffix.lower()
    if ext not in ALLOWED_ARTIFACT_EXTS:
        return {
            "ok": False,
            "error": f"Unsupported file type '{ext or '(none)'}'. Allowed: images & videos.",
        }

    doc = load_projects_raw(data_dir)
    target_proj, target_step = _find_proj_step(doc, project_id, step_id)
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

    act_obj = raw_actions[action_index]
    if not isinstance(act_obj, dict):
        act_obj = {"text": str(act_obj or ""), "details": []}
        raw_actions[action_index] = act_obj
    text, details = _normalize_action(act_obj)
    expected_paths = _extract_expected_artifacts(text, details)
    artifacts_list = act_obj.setdefault("artifacts", [])
    if not isinstance(artifacts_list, list):
        artifacts_list = []
        act_obj["artifacts"] = artifacts_list
    existing_rel_paths = [
        str(a.get("rel_path") or "") for a in artifacts_list if isinstance(a, dict)
    ]

    artifacts_root, is_repo = project_artifacts_root(data_dir, target_proj)
    rel_path = _choose_artifact_rel_path(
        step_id, action_index, base_name, ext, expected_paths, existing_rel_paths
    )
    safe_rel = _safe_rel_path(rel_path)
    if not safe_rel:
        return {"ok": False, "error": "Invalid artifact path."}
    root_res = artifacts_root.resolve()
    dest = (artifacts_root / safe_rel).resolve()
    try:
        dest.relative_to(root_res)
    except ValueError:
        return {"ok": False, "error": "Artifact path escapes target root."}

    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_bytes(content)

    art_id = f"art_{uuid.uuid4().hex[:10]}"
    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    new_record = {
        "id": art_id,
        "rel_path": safe_rel,
        "filename": dest.name,
        "kind": _artifact_kind(ext),
        "size_bytes": len(content),
        "uploaded_at": now_iso,
    }
    replaced = False
    for idx, existing in enumerate(artifacts_list):
        if isinstance(existing, dict) and str(existing.get("rel_path") or "").lower() == safe_rel.lower():
            artifacts_list[idx] = new_record
            replaced = True
            break
    if not replaced:
        artifacts_list.append(new_record)

    save_projects_raw(data_dir, doc)
    enriched_all = [
        _enrich_artifact(a, project_id, artifacts_root)
        for a in artifacts_list
        if isinstance(a, dict)
    ]
    enriched_new = next(
        (a for a in enriched_all if a["id"] == art_id),
        _enrich_artifact(new_record, project_id, artifacts_root),
    )
    return {
        "ok": True,
        "artifact": enriched_new,
        "artifacts": enriched_all,
        "total_artifacts": _count_project_artifacts(target_proj),
        "artifacts_root": str(artifacts_root),
        "artifacts_root_is_repo": is_repo,
    }


def delete_project_artifact(
    data_dir: Path,
    project_id: str,
    step_id: str,
    action_index: int,
    artifact_id: str,
    delete_file: bool = True,
) -> dict[str, Any]:
    data_dir = Path(data_dir)
    project_id = (project_id or "").strip()
    step_id = (step_id or "").strip()
    artifact_id = (artifact_id or "").strip()
    if not project_id or not step_id or not artifact_id:
        return {"ok": False, "error": "project_id, step_id, and artifact_id are required."}
    if isinstance(action_index, bool) or not isinstance(action_index, int):
        return {"ok": False, "error": "action_index must be an integer."}

    doc = load_projects_raw(data_dir)
    target_proj, target_step = _find_proj_step(doc, project_id, step_id)
    if target_proj is None:
        return {"ok": False, "error": f"Project {project_id} not found."}
    if target_step is None:
        return {"ok": False, "error": f"Step {step_id} not found in project {project_id}."}
    raw_actions = target_step.get("actions") or []
    if action_index < 0 or action_index >= len(raw_actions):
        return {"ok": False, "error": f"action_index {action_index} out of range."}

    act_obj = raw_actions[action_index]
    if not isinstance(act_obj, dict) or not isinstance(act_obj.get("artifacts"), list):
        return {"ok": False, "error": f"Artifact {artifact_id} not found."}

    artifacts_list = act_obj["artifacts"]
    removed = None
    remaining: list[dict[str, Any]] = []
    for item in artifacts_list:
        if isinstance(item, dict) and str(item.get("id") or "").strip() == artifact_id:
            removed = item
        elif isinstance(item, dict):
            remaining.append(item)
    if removed is None:
        return {"ok": False, "error": f"Artifact {artifact_id} not found."}

    artifacts_root, _is_repo = project_artifacts_root(data_dir, target_proj)
    if delete_file:
        safe_rel = _safe_rel_path(str(removed.get("rel_path") or ""))
        if safe_rel:
            try:
                root_res = artifacts_root.resolve()
                target_file = (artifacts_root / safe_rel).resolve()
                target_file.relative_to(root_res)
                if target_file.is_file():
                    target_file.unlink()
            except (OSError, ValueError):
                pass

    if remaining:
        act_obj["artifacts"] = remaining
    else:
        act_obj.pop("artifacts", None)

    save_projects_raw(data_dir, doc)
    enriched_remaining = [
        _enrich_artifact(a, project_id, artifacts_root) for a in remaining
    ]
    return {
        "ok": True,
        "deleted_id": artifact_id,
        "artifacts": enriched_remaining,
        "total_artifacts": _count_project_artifacts(target_proj),
    }


def resolve_project_artifact_file(
    data_dir: Path, project_id: str, rel_path: str
) -> tuple[Path | None, str, str]:
    data_dir = Path(data_dir)
    project_id = (project_id or "").strip()
    safe_rel = _safe_rel_path(rel_path)
    if not project_id or not safe_rel:
        return None, "", "Invalid project_id or rel_path."
    doc = load_projects_raw(data_dir)
    target_proj = next(
        (
            p
            for p in doc.get("projects") or []
            if isinstance(p, dict) and str(p.get("id") or "").strip() == project_id
        ),
        None,
    )
    if target_proj is None:
        return None, "", f"Project {project_id} not found."
    artifacts_root, _is_repo = project_artifacts_root(data_dir, target_proj)
    try:
        root_res = artifacts_root.resolve()
        candidate = (artifacts_root / safe_rel).resolve()
        candidate.relative_to(root_res)
    except (OSError, ValueError):
        return None, "", "Forbidden path."
    ext = candidate.suffix.lower()
    if ext not in ALLOWED_ARTIFACT_EXTS:
        return None, "", "Unsupported artifact type."
    if not candidate.is_file():
        return None, "", "Artifact file not found."
    return candidate, ARTIFACT_MIME_TYPES.get(ext, "application/octet-stream"), ""


def set_project_repo_path(
    data_dir: Path, project_id: str, repo_path: str
) -> dict[str, Any]:
    data_dir = Path(data_dir)
    project_id = (project_id or "").strip()
    cleaned = (repo_path or "").strip().strip('"').strip("'")
    if not project_id:
        return {"ok": False, "error": "project_id is required."}
    if cleaned:
        p = Path(cleaned).expanduser()
        if not p.is_dir():
            return {"ok": False, "error": f"Directory does not exist: {cleaned}"}
        cleaned = str(p)
    doc = load_projects_raw(data_dir)
    target_proj = next(
        (
            p
            for p in doc.get("projects") or []
            if isinstance(p, dict) and str(p.get("id") or "").strip() == project_id
        ),
        None,
    )
    if target_proj is None:
        return {"ok": False, "error": f"Project {project_id} not found."}
    if cleaned:
        target_proj["repo_path"] = cleaned
    else:
        target_proj.pop("repo_path", None)
    save_projects_raw(data_dir, doc)
    root, is_repo = project_artifacts_root(data_dir, target_proj)
    return {
        "ok": True,
        "project_id": project_id,
        "repo_path": cleaned,
        "artifacts_root": str(root),
        "artifacts_root_is_repo": is_repo,
        "artifacts_dir": str(root / "docs" / "images"),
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

        if "repo_path" in proj and not isinstance(proj.get("repo_path"), str):
            issues.append(f"Project {pid} repo_path must be a string.")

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
                                if not isinstance(dets, list):
                                    issues.append(
                                        f"Step {step_id or t_idx} action #{a_idx} details must be a list of non-empty strings or objects with text."
                                    )
                                else:
                                    for d_idx, det in enumerate(dets, start=1):
                                        if isinstance(det, str):
                                            if not det.strip():
                                                issues.append(
                                                    f"Step {step_id or t_idx} action #{a_idx} details item #{d_idx} string must be non-empty."
                                                )
                                        elif isinstance(det, dict):
                                            det_text = det.get("text")
                                            if not isinstance(det_text, str) or not det_text.strip():
                                                issues.append(
                                                    f"Step {step_id or t_idx} action #{a_idx} details item #{d_idx} dict must have a non-empty text string."
                                                )
                                            if "snippet" in det:
                                                snip = det.get("snippet")
                                                if not isinstance(snip, dict):
                                                    issues.append(
                                                        f"Step {step_id or t_idx} action #{a_idx} details item #{d_idx} snippet must be an object."
                                                    )
                                                else:
                                                    snip_code = snip.get("code")
                                                    if not isinstance(snip_code, str) or not snip_code.strip():
                                                        issues.append(
                                                            f"Step {step_id or t_idx} action #{a_idx} details item #{d_idx} snippet code must be a non-empty string."
                                                        )
                                                    for opt_k in ("label", "lang"):
                                                        if opt_k in snip and not isinstance(snip.get(opt_k), str):
                                                            issues.append(
                                                                f"Step {step_id or t_idx} action #{a_idx} details item #{d_idx} snippet {opt_k} must be a string."
                                                            )
                                        else:
                                            issues.append(
                                                f"Step {step_id or t_idx} action #{a_idx} details item #{d_idx} must be a non-empty string or object with text."
                                            )
                            if "artifacts" in act:
                                arts = act.get("artifacts")
                                if not isinstance(arts, list):
                                    issues.append(
                                        f"Step {step_id or t_idx} action #{a_idx} artifacts must be a list."
                                    )
                                else:
                                    for art_idx, art in enumerate(arts, start=1):
                                        if not isinstance(art, dict):
                                            issues.append(
                                                f"Step {step_id or t_idx} action #{a_idx} artifact #{art_idx} must be an object."
                                            )
                                            continue
                                        for req_k in ("id", "rel_path", "filename"):
                                            if not str(art.get(req_k) or "").strip():
                                                issues.append(
                                                    f"Step {step_id or t_idx} action #{a_idx} artifact #{art_idx} missing {req_k}."
                                                )
                                        if str(art.get("kind") or "").strip().lower() not in ("image", "video"):
                                            issues.append(
                                                f"Step {step_id or t_idx} action #{a_idx} artifact #{art_idx} kind must be 'image' or 'video'."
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
