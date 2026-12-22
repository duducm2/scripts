"""Import TASK_PACK from Desktop into tasks data (Python port of task_import.ahk)."""

from __future__ import annotations

import csv
import io
import re
import shutil
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Any

from task_store import (
    INBOX_TITLES,
    VALID_FILTERS,
    VALID_KINDS,
    VALID_RECURRENCE,
    resolve_status_emoji,
    TaskStore,
    next_id,
    next_sort,
    now_stamp,
)

FILE_MARKERS = [
    ("TASK_PROJECTS.csv", "TASK_PROJECTS"),
    ("TASK_TASKS.csv", "TASK_TASKS"),
    ("TASK_INFO.csv", "TASK_INFO"),
    ("TASK_HABIT_CATEGORIES.csv", "TASK_HABIT_CATEGORIES"),
]

_HCAT_UPSERT_ACTIONS = {"", "upsert", "add", "update"}
_HCAT_VALID_ACTIONS = _HCAT_UPSERT_ACTIONS | {"delete"}

# Rollback: set False to restore per-row find_or_create_section disk writes.
TASK_IMPORT_BATCH_SECTIONS = True


def desktop_dir() -> Path:
    """Resolve the real Windows Desktop (OneDrive-aware).

    AHK uses A_Desktop, which points at OneDrive\\Desktop when folder redirection
    is on. Path.home()/Desktop is a separate folder and misses TASK_PACK.txt.
    """
    home = Path.home()
    for candidate in (home / "OneDrive" / "Desktop", home / "Desktop"):
        if candidate.is_dir():
            return candidate
    return home / "Desktop"


def newest_match(patterns: list[str]) -> Path | None:
    """Prefer the newest file among patterns, scanning patterns in order of priority.

    Within each pattern group, pick by mtime. Prefer a hit from an earlier pattern
    group over a later one (e.g. TASK_PACK* before gemini-code*), even if the later
    file is newer — named packs must not be shadowed by unrelated companion dumps.
    """
    desk = desktop_dir()
    for pat in patterns:
        best: Path | None = None
        best_mtime = 0.0
        for p in desk.glob(pat):
            if not p.is_file():
                continue
            m = p.stat().st_mtime
            if m > best_mtime:
                best_mtime = m
                best = p
        if best is not None:
            return best
    return None


def normalize_pack(src: Path) -> Path:
    dest = desktop_dir() / "TASK_PACK.txt"
    if src.resolve() != dest.resolve():
        shutil.copy2(src, dest)
        # remove variant if different name
        try:
            if src.name.lower() != "task_pack.txt" and src.parent == desktop_dir():
                # keep gemini dumps; still overwrite canonical
                pass
        except OSError:
            pass
    return dest


def extract_section(text: str, file_name: str) -> str:
    names = [file_name]
    if file_name.lower().endswith(".csv"):
        names.append(file_name[:-4])
    else:
        names.append(file_name + ".csv")
    for name in names:
        for style in ("===", "---"):
            needle = f"{style}FILE: {name}{style}"
            end_needle = f"{style}END_FILE{style}"
            pos = text.find(needle)
            if pos < 0:
                continue
            rest = text[pos + len(needle) :]
            end = rest.find(end_needle)
            if end >= 0:
                return rest[:end].strip("\r\n \t")
            # until next FILE
            next_pos = -1
            for style2 in ("===", "---"):
                n2 = rest.find(f"\n{style2}FILE:")
                if n2 >= 0 and (next_pos < 0 or n2 < next_pos):
                    next_pos = n2
            if next_pos >= 0:
                return rest[:next_pos].strip("\r\n \t")
            return rest.strip("\r\n \t")
    return ""


def parse_csv_body(body: str) -> list[dict[str, str]]:
    body = body.strip()
    if body.startswith("```"):
        nl = body.find("\n")
        body = body[nl + 1 :] if nl >= 0 else ""
        if body.rstrip().endswith("```"):
            body = body.rstrip()[:-3]
    body = body.strip()
    if not body:
        return []
    reader = csv.DictReader(io.StringIO(body))
    rows = []
    for r in reader:
        row = {k: (v or "").strip() if v is not None else "" for k, v in r.items() if k}
        # skip duplicate headers
        if row.get("title", "").lower() == "title":
            continue
        if row.get("project_title", "").lower() == "project_title":
            continue
        if row.get("attach_to", "").lower() == "attach_to":
            continue
        if row.get("action", "").lower() == "action":
            continue
        rows.append(row)
    return rows


def write_fix_file(error: str, extra: str = "", fix_dir: Path | None = None) -> str:
    target_dir = fix_dir if fix_dir is not None else desktop_dir()
    desk = target_dir / "TASK_AI_FIX.txt"
    body = (
        "The Desktop Tasks importer rejected my last TASK_PACK.txt. Fix and re-deliver.\r\n\r\n"
        f"IMPORT ERROR\r\n{error}\r\n\r\n"
    )
    if extra.strip():
        body += f"EXTRA NOTES\r\n{extra.strip()}\r\n\r\n"
    body += (
        "WHAT YOU MUST DO\r\n"
        "- Read the IMPORT ERROR above and reframe as one complete, valid TASK_PACK.\r\n"
        "- Prefer download chip; else one marked fence. Never claim a disk save.\r\n\r\n"
        "DELIVERY RULES (mandatory)\r\n"
        "- Deliver one complete TASK_PACK.txt.\r\n"
        "- Include ===PREVIEW=== and FILE sections for TASK_PROJECTS / TASK_TASKS / TASK_INFO (and optional TASK_HABIT_CATEGORIES).\r\n"
    )
    desk.write_text(body, encoding="utf-8")
    return str(desk)


def preview_pack(
    store: TaskStore, pack_path: Path | None = None, fix_dir: Path | None = None
) -> dict[str, Any]:
    if pack_path is not None:
        if not pack_path.is_file():
            write_fix_file(f"TASK_PACK file not found: {pack_path}", fix_dir=fix_dir)
            return {"ok": False, "error": f"TASK_PACK file not found: {pack_path}"}
        path = pack_path
    else:
        src = newest_match(["TASK_PACK*.txt", "TASK_PACK*.csv", "gemini-code*.txt"])
        if not src:
            write_fix_file("No TASK_PACK file on Desktop", fix_dir=fix_dir)
            return {"ok": False, "error": "No TASK_PACK file on Desktop"}
        path = normalize_pack(src)
    text = path.read_text(encoding="utf-8", errors="replace")
    if not text.strip():
        write_fix_file("TASK_PACK is empty", fix_dir=fix_dir)
        return {"ok": False, "error": "TASK_PACK is empty"}
    projects = parse_csv_body(extract_section(text, "TASK_PROJECTS.csv"))
    tasks = parse_csv_body(extract_section(text, "TASK_TASKS.csv"))
    infos = parse_csv_body(extract_section(text, "TASK_INFO.csv"))
    habit_categories = parse_csv_body(
        extract_section(text, "TASK_HABIT_CATEGORIES.csv")
    )
    if not projects and not tasks and not infos and not habit_categories:
        write_fix_file("No usable rows in TASK_PACK", fix_dir=fix_dir)
        return {"ok": False, "error": "No usable rows in TASK_PACK"}
    return {
        "ok": True,
        "path": str(path),
        "counts": {
            "projects": len(projects),
            "tasks": len(tasks),
            "info": len(infos),
            "habit_categories": len(habit_categories),
        },
        "projects": projects,
        "tasks": tasks,
        "info": infos,
        "habit_categories": habit_categories,
        "catalog_clone": pack_echoes_catalog(store, tasks),
    }


def pack_echoes_catalog(store: TaskStore, task_rows: list[dict]) -> bool:
    """True when every titled task row already exists for that filter."""
    titled = [r for r in task_rows if (r.get("title") or "").strip()]
    if not titled:
        return False
    existing = {
        f"{(t.get('filter') or '').strip().lower()}|{(t.get('title') or '').strip().lower()}"
        for t in store.load("tasks")
        if (t.get("title") or "").strip()
    }
    for r in titled:
        filt = (r.get("filter") or "work").strip().lower()
        title = (r.get("title") or "").strip().lower()
        if f"{filt}|{title}" not in existing:
            return False
    return True


def validate_pack(pack: dict) -> list[str]:
    """Collect row validation errors before any disk write (structural only)."""
    errors: list[str] = []
    for r in pack.get("projects") or []:
        title = (r.get("title") or "").strip()
        filt = (r.get("filter") or "work").strip().lower()
        if not title:
            errors.append("PROJECT: missing title")
            continue
        if filt not in VALID_FILTERS:
            errors.append(f"PROJECT invalid filter: {title}")
    for r in pack.get("tasks") or []:
        title = (r.get("title") or "").strip()
        filt = (r.get("filter") or "work").strip().lower()
        kind = (r.get("kind") or "punctual").strip().lower()
        recurrence = (r.get("recurrence") or "").strip().lower()
        if not title:
            errors.append("TASK: missing title")
            continue
        if filt not in VALID_FILTERS:
            errors.append(f"TASK invalid filter: {title}")
            continue
        if kind not in VALID_KINDS:
            errors.append(f"TASK invalid kind: {title}")
            continue
        if recurrence not in VALID_RECURRENCE:
            errors.append(f"TASK invalid recurrence ({recurrence}): {title}")
    for r in pack.get("info") or []:
        title = (r.get("title") or "").strip()
        filt = (r.get("filter") or "work").strip().lower()
        if not title:
            errors.append("INFO: missing title")
            continue
        if filt not in VALID_FILTERS:
            errors.append(f"INFO invalid filter: {title}")
    for r in pack.get("habit_categories") or []:
        action = (r.get("action") or "upsert").strip().lower()
        title = (r.get("title") or "").strip()
        new_title = (r.get("new_title") or "").strip()
        if action not in _HCAT_VALID_ACTIONS:
            errors.append(f"HABIT_CATEGORY invalid action ({action}): {title}")
            continue
        if not title:
            errors.append("HABIT_CATEGORY: missing title")
            continue
        if action == "delete" and title.lower() == "general":
            errors.append("HABIT_CATEGORY cannot delete General")
            continue
        if action in _HCAT_UPSERT_ACTIONS and new_title:
            if title.lower() == "general" and new_title.lower() != "general":
                errors.append("HABIT_CATEGORY cannot rename General")
            elif title.lower() != "general" and new_title.lower() == "general":
                errors.append(f"HABIT_CATEGORY cannot rename to General: {title}")
    return errors


def commit_pack(store: TaskStore, pack: dict | None = None) -> dict[str, Any]:
    if pack is None:
        prev = preview_pack(store)
        if not prev.get("ok"):
            return prev
        pack = prev
    errors: list[str] = list(validate_pack(pack))
    # Process habit category mutations BEFORE loading projects/sections/tasks
    # because rename/delete cascade into sections.csv and tasks.csv.
    changed_hcats = 0
    for r in pack.get("habit_categories") or []:
        action = (r.get("action") or "upsert").strip().lower()
        title = (r.get("title") or "").strip()
        emoji = (r.get("emoji") or "").strip()
        new_title = (r.get("new_title") or "").strip()
        if not title or action not in _HCAT_VALID_ACTIONS:
            continue
        existing = next(
            (
                c
                for c in store.list_habit_categories()
                if (c.get("title") or "").strip().lower() == title.lower()
            ),
            None,
        )
        if action == "delete":
            if title.lower() == "general":
                continue
            if not existing:
                errors.append(f"HABIT_CATEGORY not found: {title}")
                continue
            res = store.delete_habit_category(existing["id"])
            if res.get("ok"):
                changed_hcats += 1
            else:
                errors.append(f"HABIT_CATEGORY delete failed ({title}): {res.get('error')}")
            continue
        if new_title:
            if title.lower() == "general" and new_title.lower() != "general":
                continue
            if title.lower() != "general" and new_title.lower() == "general":
                continue
        if existing:
            payload: dict[str, Any] = {
                "id": existing["id"],
                "title": new_title or existing.get("title") or title,
                "emoji": emoji if emoji else (existing.get("emoji") or ""),
            }
        else:
            payload = {"title": new_title or title, "emoji": emoji}
        res = store.upsert_habit_category(payload)
        if res.get("ok"):
            changed_hcats += 1
        else:
            errors.append(f"HABIT_CATEGORY upsert failed ({title}): {res.get('error')}")

    projects = store.load("projects")
    tasks = store.load("tasks")
    infos = store.load("info_points")
    sections = store.load("sections")
    sections_dirty = False
    staged: dict[str, str] = {}
    new_projects: list[dict] = []
    new_tasks: list[dict] = []
    new_infos: list[dict] = []

    def ensure_project(title: str, filt: str) -> str:
        nonlocal sections_dirty
        title = (title or "").strip() or INBOX_TITLES.get(filt, "Inbox")
        key = f"{filt}|{title.lower()}"
        if key in staged:
            return staged[key]
        for p in projects:
            if (
                p.get("filter") == filt
                and (p.get("title") or "").strip().lower() == title.lower()
            ):
                staged[key] = p["id"]
                if TASK_IMPORT_BATCH_SECTIONS:
                    store.ensure_general_section(p["id"], sections)
                    sections_dirty = True
                else:
                    store.ensure_general_section(p["id"])
                return p["id"]
        row = {
            "id": next_id("PROJ_", projects + new_projects),
            "title": title,
            "filter": filt,
            "section_path": "",
            "sort_order": next_sort(projects + new_projects),
            "active": "1",
            "created_at": now_stamp(),
        }
        new_projects.append(row)
        projects.append(row)
        staged[key] = row["id"]
        if TASK_IMPORT_BATCH_SECTIONS:
            store.ensure_general_section(row["id"], sections)
            sections_dirty = True
        else:
            store.ensure_general_section(row["id"])
        return row["id"]

    def ensure_section(project_id: str, name: str) -> tuple[str, str]:
        """section_path column = section display name; return (section_id, mirrored path)."""
        nonlocal sections_dirty
        name = (name or "").strip()
        title = name or "General"
        if TASK_IMPORT_BATCH_SECTIONS:
            for s in sections:
                if (
                    s.get("project_id") == project_id
                    and (s.get("title") or "").strip().lower() == title.lower()
                ):
                    return s["id"], store._section_path_for(s)
            if title.lower() == "general":
                row = store.ensure_general_section(project_id, sections)
            else:
                row = {
                    "id": next_id("SEC_", sections),
                    "project_id": project_id,
                    "title": title,
                    "sort_order": next_sort(
                        [s for s in sections if s.get("project_id") == project_id]
                    ),
                }
                sections.append(row)
            sections_dirty = True
            return row["id"], store._section_path_for(row)
        sec = store.find_or_create_section(project_id, title or "General")
        path = store._section_path_for(sec)
        return sec["id"], path

    for r in pack.get("projects") or []:
        title = (r.get("title") or "").strip()
        filt = (r.get("filter") or "work").strip().lower()
        if not title:
            errors.append("PROJECT: missing title")
            continue
        if filt not in VALID_FILTERS:
            errors.append(f"PROJECT invalid filter: {title}")
            continue
        ensure_project(title, filt)
        # apply section_path if new
        for p in projects:
            if p["id"] == staged[f"{filt}|{title.lower()}"]:
                if (r.get("section_path") or "").strip() and not p.get("section_path"):
                    p["section_path"] = r["section_path"].strip()

    task_parents: list[dict] = [
        t
        for t in tasks
        if (t.get("title") or "").strip() and (t.get("filter") or "").strip()
    ]

    def project_title_of(project_id: str) -> str:
        for p in projects:
            if p.get("id") == project_id:
                return (p.get("title") or "").strip()
        return ""

    def resolve_task_parent(filt: str, parent_title: str, project_title: str) -> str:
        title_l = parent_title.strip().lower()
        proj_l = project_title.strip().lower()
        matches = []
        for t in task_parents:
            if (t.get("filter") or "").strip().lower() != filt:
                continue
            if (t.get("title") or "").strip().lower() != title_l:
                continue
            if proj_l and project_title_of(t.get("project_id") or "").lower() != proj_l:
                continue
            matches.append(t)
        if len(matches) == 1:
            return matches[0].get("id") or ""
        if not matches:
            errors.append(f"INFO parent task not found: {parent_title}")
            return ""
        errors.append(f"INFO ambiguous parent task: {parent_title}")
        return ""

    import_batch = "IMP-" + datetime.now().strftime("%Y%m%d-%H%M%S")
    hint_filter_counts: dict[str, int] = {}
    hint_project_counts: dict[str, int] = {}

    for r in pack.get("tasks") or []:
        title = (r.get("title") or "").strip()
        filt = (r.get("filter") or "work").strip().lower()
        kind = (r.get("kind") or "punctual").strip().lower()
        recurrence = (r.get("recurrence") or "").strip().lower()
        if not title:
            errors.append("TASK: missing title")
            continue
        if filt not in VALID_FILTERS:
            errors.append(f"TASK invalid filter: {title}")
            continue
        if kind not in VALID_KINDS:
            errors.append(f"TASK invalid kind: {title}")
            continue
        if recurrence not in VALID_RECURRENCE:
            errors.append(f"TASK invalid recurrence ({recurrence}): {title}")
            continue
        if kind == "punctual":
            recurrence = ""
        emoji = resolve_status_emoji(r.get("emoji") or "")
        proj_title = (r.get("project_title") or "").strip()
        proj_id = ensure_project(proj_title, filt)
        section_id, section_path = ensure_section(proj_id, r.get("section_path") or "")
        tid = next_id("TASK_", tasks + new_tasks)
        row = {
            "id": tid,
            "project_id": proj_id,
            "section_id": section_id,
            "title": title,
            "emoji": emoji,
            "kind": kind,
            "recurrence": recurrence,
            "due_date": (r.get("due_date") or "").strip(),
            "next_due": (r.get("next_due") or "").strip(),
            "section_path": section_path,
            "filter": filt,
            "sort_order": next_sort(tasks + new_tasks),
            "completed_at": "",
            "created_at": now_stamp(),
            "active": "1",
            "import_batch": import_batch,
        }
        new_tasks.append(row)
        tasks.append(row)
        task_parents.append(row)
        hint_filter_counts[filt] = hint_filter_counts.get(filt, 0) + 1
        display_proj = proj_title or INBOX_TITLES.get(filt, "Inbox")
        hint_project_counts[display_proj] = hint_project_counts.get(display_proj, 0) + 1

    for r in pack.get("info") or []:
        attach_to = (r.get("attach_to") or "task").strip().lower()
        parent_title = (r.get("parent_title") or "").strip()
        filt = (r.get("filter") or "work").strip().lower()
        title = (r.get("title") or "").strip()
        if not title:
            errors.append("INFO: missing title")
            continue
        if filt not in VALID_FILTERS:
            errors.append(f"INFO invalid filter: {title}")
            continue
        if attach_to == "project":
            parent_id = ensure_project(parent_title or INBOX_TITLES.get(filt, ""), filt)
            parent_type = "project"
        else:
            parent_id = resolve_task_parent(
                filt, parent_title, (r.get("project_title") or "").strip()
            )
            if not parent_id:
                continue
            parent_type = "task"
        row = {
            "id": next_id("INFO_", infos + new_infos),
            "parent_type": parent_type,
            "parent_id": parent_id,
            "title": title,
            "body": (r.get("body") or "").strip(),
            "emoji": "ℹ️",
            "section_path": (r.get("section_path") or "").strip(),
            "sort_order": next_sort(infos + new_infos),
            "created_at": now_stamp(),
        }
        new_infos.append(row)
        infos.append(row)

    if not new_projects and not new_tasks and not new_infos and not changed_hcats and errors:
        errors = list(dict.fromkeys(errors))
        write_fix_file("Import produced no rows", "\n".join(errors))
        return {"ok": False, "error": "Import produced no rows", "errors": errors}

    if TASK_IMPORT_BATCH_SECTIONS and sections_dirty:
        store.save("sections", sections)
    store.save("projects", projects)
    store.save("tasks", tasks)
    store.save("info_points", infos)
    store.migrate_sections()

    # archive pack (skip temp-staged packs)
    path = Path(pack.get("path") or desktop_dir() / "TASK_PACK.txt")
    is_temp_pack = False
    try:
        is_temp_pack = path.resolve().is_relative_to(Path(tempfile.gettempdir()).resolve())
    except OSError:
        is_temp_pack = False
    if path.is_file() and not is_temp_pack:
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        dest = store.imported_dir / f"TASK_PACK-{stamp}.txt"
        try:
            shutil.move(str(path), str(dest))
        except OSError:
            try:
                shutil.copy2(path, dest)
                path.unlink()
            except OSError:
                pass

    errors = list(dict.fromkeys(errors))
    if errors:
        fix_dir = Path(tempfile.gettempdir()) if is_temp_pack else None
        write_fix_file("Partial import — some rows failed", "\n".join(errors), fix_dir=fix_dir)
    hint_filter = ""
    hint_project = ""
    if hint_filter_counts:
        hint_filter = max(hint_filter_counts.items(), key=lambda x: x[1])[0]
    elif changed_hcats > 0:
        hint_filter = "habits"
    if hint_project_counts:
        hint_project = max(hint_project_counts.items(), key=lambda x: x[1])[0]
    return {
        "ok": True,
        "added": {
            "projects": len(new_projects),
            "tasks": len(new_tasks),
            "info": len(new_infos),
            "habit_categories": changed_hcats,
        },
        "import_batch": import_batch if new_tasks else "",
        "hint": {
            "filter": hint_filter,
            "project": hint_project,
        },
        "errors": errors,
    }


def exclude_tasks(pack: dict[str, Any], indexes: set[int]) -> dict[str, Any]:
    """Drop preview tasks by index, and info points that belong only to those tasks."""
    tasks = list(pack.get("tasks") or [])
    if not indexes:
        return pack
    dropped: list[dict] = []
    kept: list[dict] = []
    for i, row in enumerate(tasks):
        if i in indexes:
            dropped.append(row)
        else:
            kept.append(row)
    if not dropped:
        return pack

    def norm(value: object) -> str:
        return str(value or "").strip().lower()

    def is_parent(task: dict, info: dict) -> bool:
        if norm(task.get("title")) != norm(info.get("parent_title")):
            return False
        filt = norm(info.get("filter"))
        if filt and norm(task.get("filter")) != filt:
            return False
        proj = norm(info.get("project_title"))
        task_proj = norm(task.get("project_title"))
        if proj and task_proj and proj != task_proj:
            return False
        return True

    infos: list[dict] = []
    for info in pack.get("info") or []:
        if norm(info.get("attach_to") or "task") != "task":
            infos.append(info)
            continue
        if any(is_parent(task, info) for task in dropped) and not any(
            is_parent(task, info) for task in kept
        ):
            continue
        infos.append(info)

    out = dict(pack)
    out["tasks"] = kept
    out["info"] = infos
    counts = dict(out.get("counts") or {})
    counts["tasks"] = len(kept)
    counts["info"] = len(infos)
    out["counts"] = counts
    return out


def parse_exclude_indexes(raw: str) -> set[int]:
    indexes: set[int] = set()
    for part in (raw or "").split(","):
        part = part.strip()
        if not part:
            continue
        try:
            indexes.add(int(part))
        except ValueError:
            continue
    return indexes


def preview_labels(pack: dict[str, Any]) -> list[str]:
    """Palace-style one-line labels for AHK confirm ListView."""
    labels: list[str] = []
    counts = pack.get("counts") or {}
    hcat_n = counts.get("habit_categories", 0)
    hcat_part = f" · {hcat_n} habit cat(s)" if hcat_n else ""
    labels.append(
        f"--- Counts: {counts.get('projects', 0)} project(s) · "
        f"{counts.get('tasks', 0)} task(s) · {counts.get('info', 0)} info{hcat_part} ---"
    )
    if pack.get("catalog_clone"):
        labels.append(
            "--- Every task title in this pack already exists (catalog clone) ---"
        )
    hcats = pack.get("habit_categories") or []
    if hcats:
        labels.append(f"--- Habit Categories ({len(hcats)}) ---")
        for r in hcats:
            action = (r.get("action") or "upsert").strip().lower()
            title = (r.get("title") or "").strip()
            emoji = (r.get("emoji") or "").strip()
            new_title = (r.get("new_title") or "").strip()
            if action == "delete":
                labels.append(f"[HCAT] DEL {title}")
            elif new_title:
                prefix = f"{emoji} " if emoji else ""
                labels.append(f"[HCAT] {prefix}{title} → {new_title}")
            else:
                prefix = f"{emoji} " if emoji else ""
                labels.append(f"[HCAT] {prefix}{title}")
    projects = pack.get("projects") or []
    if projects:
        labels.append(f"--- Projects ({len(projects)}) ---")
        for r in projects:
            filt = (r.get("filter") or "?").strip()
            title = (r.get("title") or "").strip()
            sec = (r.get("section_path") or "").strip()
            line = f"[PROJ] {filt} · {title}"
            if sec:
                line += f" · {sec}"
            labels.append(line)
    tasks = pack.get("tasks") or []
    if tasks:
        labels.append(f"--- Tasks ({len(tasks)}) ---")
        for r in tasks:
            filt = (r.get("filter") or "?").strip()
            title = (r.get("title") or "").strip()
            kind = (r.get("kind") or "punctual").strip()
            proj = (r.get("project_title") or "").strip()
            emoji = resolve_status_emoji(r.get("emoji") or "")
            line = f"[TASK] {emoji} {filt} · {title} ({kind})"
            if proj:
                line += f" @ {proj}"
            labels.append(line)
    infos = pack.get("info") or []
    if infos:
        labels.append(f"--- Info ({len(infos)}) ---")
        for r in infos:
            title = (r.get("title") or "").strip()
            parent = (r.get("parent_title") or "").strip()
            attach = (r.get("attach_to") or "task").strip()
            proj = (r.get("project_title") or "").strip()
            line = f"[INFO] → {parent or '?'} ({attach}) · {title}"
            if proj:
                line += f" @ {proj}"
            labels.append(line)
    return labels


def _cli_main(argv: list[str] | None = None) -> int:
    import argparse
    import json
    import sys

    parser = argparse.ArgumentParser(
        description="TASK_PACK preview / commit for Import Management"
    )
    parser.add_argument("--data-dir", required=True, help="Path to tasks/data")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_prev = sub.add_parser(
        "preview", help="Discover Desktop TASK_PACK and write preview files"
    )
    p_prev.add_argument(
        "--pack", default="", help="Optional explicit TASK_PACK path (e.g. A_Temp)"
    )
    p_prev.add_argument(
        "--fix-dir", default="", help="Optional directory for TASK_AI_FIX.txt"
    )
    p_prev.add_argument(
        "--json-out", required=True, help="Write full preview JSON here"
    )
    p_prev.add_argument(
        "--labels-out", required=True, help="Write one label per line for AHK ListView"
    )

    p_commit = sub.add_parser(
        "commit", help="Commit a preview JSON pack into tasks/data"
    )
    p_commit.add_argument(
        "--pack-json", required=True, help="Preview JSON from preview --json-out"
    )
    p_commit.add_argument(
        "--exclude",
        default="",
        help="Comma-separated task indexes to skip, from the confirm list",
    )

    args = parser.parse_args(argv)
    store = TaskStore(Path(args.data_dir))

    if args.cmd == "preview":
        pack_arg = Path(args.pack) if getattr(args, "pack", "") else None
        fix_arg = Path(args.fix_dir) if getattr(args, "fix_dir", "") else None
        result = preview_pack(store, pack_path=pack_arg, fix_dir=fix_arg)
        json_path = Path(args.json_out)
        labels_path = Path(args.labels_out)
        json_path.write_text(
            json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        if result.get("ok"):
            labels = preview_labels(result)
            labels_path.write_text(
                "\n".join(labels) + ("\n" if labels else ""), encoding="utf-8"
            )
            counts = result.get("counts") or {}
            hcat_part = (
                f" {counts.get('habit_categories', 0)} habit_cats"
                if counts.get("habit_categories", 0)
                else ""
            )
            print(
                f"OK {counts.get('projects', 0)} projects "
                f"{counts.get('tasks', 0)} tasks {counts.get('info', 0)} info{hcat_part}"
            )
            return 0
        labels_path.write_text("", encoding="utf-8")
        err = result.get("error") or "preview failed"
        print(err, file=sys.stderr)
        return 1

    if args.cmd == "commit":
        pack_path = Path(args.pack_json)
        if not pack_path.is_file():
            print(f"pack-json missing: {pack_path}", file=sys.stderr)
            return 1
        pack = json.loads(pack_path.read_text(encoding="utf-8"))
        if not pack.get("ok"):
            print(pack.get("error") or "invalid pack json", file=sys.stderr)
            return 1
        pack = exclude_tasks(pack, parse_exclude_indexes(args.exclude))
        result = commit_pack(store, pack)
        Path(args.pack_json).with_suffix(".commit.json").write_text(
            json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        if not result.get("ok"):
            print(result.get("error") or "commit failed", file=sys.stderr)
            return 1
        added = result.get("added") or {}
        hcat_part = (
            f" {added.get('habit_categories', 0)} habit_cats"
            if added.get("habit_categories", 0)
            else ""
        )
        print(
            f"OK added {added.get('projects', 0)} projects "
            f"{added.get('tasks', 0)} tasks {added.get('info', 0)} info{hcat_part}"
        )
        # Partial row errors still ok=True but fix file may exist
        if result.get("errors"):
            return 2
        return 0

    return 1


if __name__ == "__main__":
    raise SystemExit(_cli_main())
