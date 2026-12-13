"""Apply dashboard plan checkbox progress / backlog mutations to CSV, then export MD."""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parent))

from data_aggregator import load_all  # noqa: E402
from plan_csv import (  # noqa: E402
    BACKLOG_SECTION_PATH,
    load_plan_tables,
    next_id,
    save_plan_tables,
)
from plan_resources import build_resource_line  # noqa: E402
from study_plan_parser import (  # noqa: E402
    default_studies_root,
    enrich_plan,
    load_study_plan,
    slug_filename,
    strip_backlog_decor,
    strip_plan_topic_emoji,
)
from study_plans_md import sync_one_plan  # noqa: E402


def _plan_for_study(
    tables: dict[str, list[dict[str, str]]], study_id: str
) -> dict[str, str] | None:
    return next(
        (
            r
            for r in tables["plans"]
            if r.get("study_id") == study_id and r.get("active", "1") != "0"
        ),
        None,
    )


def _state_to_csv_value(val: Any) -> str:
    if isinstance(val, str):
        v = val.strip().lower()
        if v in ("1", "done", "true"):
            return "1"
        if v in ("2", "later", "clock"):
            return "later"
        return "0"
    return "1" if val else "0"


def apply_progress_to_csv(
    data_dir: Path,
    study_id: str,
    progress: dict[str, Any],
) -> tuple[int, dict[str, str] | None]:
    tables = load_plan_tables(data_dir)
    plan = _plan_for_study(tables, study_id)
    if not plan:
        return 0, None
    plan_id = plan["id"]
    changed = 0
    new_items: list[dict[str, str]] = []
    for row in tables["plan_items"]:
        if row.get("plan_id") != plan_id:
            new_items.append(row)
            continue
        iid = row.get("id") or ""
        if iid not in progress:
            new_items.append(row)
            continue
        want = _state_to_csv_value(progress[iid])
        if (row.get("checked") or "0") != want:
            row = dict(row)
            row["checked"] = want
            changed += 1
        new_items.append(row)
    if changed:
        save_plan_tables(data_dir, tables["plans"], new_items, tables["plan_resources"])
    return changed, plan


def add_backlog_item_csv(
    data_dir: Path, study_id: str, item_text: str
) -> dict[str, Any]:
    display = strip_backlog_decor(strip_plan_topic_emoji(item_text))
    if not display:
        return {"ok": False, "error": "empty backlog text", "study_id": study_id}

    tables = load_plan_tables(data_dir)
    plan = _plan_for_study(tables, study_id)
    if not plan:
        return {"ok": False, "error": "plan not found", "study_id": study_id}

    item_ids = {r.get("id") for r in tables["plan_items"] if r.get("id")}
    iid = next_id("PITEM_", item_ids)
    max_sort = 0
    for r in tables["plan_items"]:
        if r.get("plan_id") != plan["id"]:
            continue
        if (r.get("section_path") or "") != BACKLOG_SECTION_PATH:
            continue
        try:
            max_sort = max(max_sort, int(r.get("sort_order") or "0"))
        except ValueError:
            pass
    tables["plan_items"].append(
        {
            "id": iid,
            "plan_id": plan["id"],
            "section_path": BACKLOG_SECTION_PATH,
            "text": display,
            "checked": "0",
            "sort_order": str(max_sort + 1),
        }
    )
    save_plan_tables(
        data_dir, tables["plans"], tables["plan_items"], tables["plan_resources"]
    )
    return {"ok": True, "study_id": study_id, "item_id": iid}


PHASE_TITLE_RE = re.compile(
    r"^Phase\s+(\d+)(\s*:\s*|\s+)?(.*)$",
    re.IGNORECASE,
)


def phase_title_parts(title: str) -> tuple[int, str, str] | None:
    match = PHASE_TITLE_RE.match((title or "").strip())
    if not match:
        return None
    number = int(match.group(1))
    sep = match.group(2) or ""
    rest = (match.group(3) or "").strip()
    if ":" in sep:
        sep = ": "
    elif rest:
        sep = " "
    else:
        sep = ""
    return number, sep, rest


def format_phase_title(number: int, sep: str, rest: str) -> str:
    if rest:
        return f"Phase {number}{sep}{rest}"
    return f"Phase {number}"


def _top_section(path: str) -> str:
    parts = [part.strip() for part in (path or "").split(">") if part.strip()]
    return parts[0] if parts else "Backlog"


def _replace_top_section(path: str, old: str, new: str) -> str:
    if path == old:
        return new
    prefix = old + " > "
    if path.startswith(prefix):
        return new + path[len(old) :]
    return path


def _sort_num(row: dict[str, str]) -> int:
    try:
        return int(row.get("sort_order") or "0")
    except ValueError:
        return 0


def apply_phase_move(
    items: list[dict[str, str]],
    resources: list[dict[str, str]],
    plan_id: str,
    phase_title: str,
    direction: str,
) -> str | None:
    """Reorder one phase among the phase slots and renumber Phase N titles.

    Non-phase sections stay in place. Item ids and checked flags stay put.
    Returns an error string, or None when the rows were updated.
    """
    direction = (direction or "").strip().lower()
    if direction not in ("up", "down"):
        return "direction must be up or down"
    phase_title = (phase_title or "").strip()
    if not phase_title:
        return "phase_title required"

    plan_items = [row for row in items if row.get("plan_id") == plan_id]
    plan_resources = [row for row in resources if row.get("plan_id") == plan_id]
    blocks: list[dict[str, Any]] = []
    by_title: dict[str, dict[str, Any]] = {}
    for row in sorted(plan_items, key=_sort_num):
        title = _top_section(row.get("section_path") or "")
        block = by_title.get(title)
        if block is None:
            block = {"title": title, "items": [], "resources": []}
            by_title[title] = block
            blocks.append(block)
        block["items"].append(row)
    for row in sorted(plan_resources, key=_sort_num):
        title = _top_section(row.get("section_path") or "")
        block = by_title.get(title)
        if block is None:
            block = {"title": title, "items": [], "resources": []}
            by_title[title] = block
            blocks.append(block)
        block["resources"].append(row)

    phase_slots = [
        index for index, block in enumerate(blocks) if phase_title_parts(block["title"])
    ]
    phase_titles = [blocks[index]["title"] for index in phase_slots]
    if phase_title not in phase_titles:
        return "phase not found"
    current = phase_titles.index(phase_title)
    step = -1 if direction == "up" else 1
    neighbor = current + step
    if neighbor < 0 or neighbor >= len(phase_slots):
        return "already at edge"

    start = min(phase_title_parts(blocks[index]["title"])[0] for index in phase_slots)
    left, right = phase_slots[current], phase_slots[neighbor]
    blocks[left], blocks[right] = blocks[right], blocks[left]

    for offset, index in enumerate(phase_slots):
        number, sep, rest = phase_title_parts(blocks[index]["title"])
        blocks[index]["new_title"] = format_phase_title(start + offset, sep, rest)
        del number

    order = 0
    for block in blocks:
        old = block["title"]
        new = block.get("new_title") or old
        for row in block["items"]:
            order += 1
            row["section_path"] = _replace_top_section(
                row.get("section_path") or "", old, new
            )
            row["sort_order"] = str(order)
        for row in block["resources"]:
            row["section_path"] = _replace_top_section(
                row.get("section_path") or "", old, new
            )
    return None


def move_phase_csv(
    data_dir: Path, study_id: str, phase_title: str, direction: str
) -> dict[str, Any]:
    tables = load_plan_tables(data_dir)
    plan = _plan_for_study(tables, study_id)
    if not plan:
        return {"ok": False, "error": "plan not found", "study_id": study_id}
    error = apply_phase_move(
        tables["plan_items"],
        tables["plan_resources"],
        plan["id"],
        phase_title,
        direction,
    )
    if error:
        return {"ok": False, "error": error, "study_id": study_id}
    save_plan_tables(
        data_dir, tables["plans"], tables["plan_items"], tables["plan_resources"]
    )
    return {"ok": True, "study_id": study_id, "phase_title": phase_title, "dir": direction}


def remove_backlog_item_csv(
    data_dir: Path, study_id: str, todo_id: str
) -> dict[str, Any]:
    tables = load_plan_tables(data_dir)
    plan = _plan_for_study(tables, study_id)
    if not plan:
        return {"ok": False, "error": "plan not found", "study_id": study_id}
    before = len(tables["plan_items"])
    tables["plan_items"] = [
        r
        for r in tables["plan_items"]
        if not (
            r.get("id") == todo_id
            and r.get("plan_id") == plan["id"]
            and (r.get("section_path") or "") == BACKLOG_SECTION_PATH
        )
    ]
    if len(tables["plan_items"]) == before:
        return {"ok": False, "error": "backlog item not found", "study_id": study_id}
    save_plan_tables(
        data_dir, tables["plans"], tables["plan_items"], tables["plan_resources"]
    )
    return {"ok": True, "study_id": study_id}


def edit_item_notes_csv(
    data_dir: Path, study_id: str, item_id: str, notes: str
) -> dict[str, Any]:
    if not item_id:
        return {"ok": False, "error": "item_id required", "study_id": study_id}

    tables = load_plan_tables(data_dir)
    plan = _plan_for_study(tables, study_id)
    if not plan:
        return {"ok": False, "error": "plan not found", "study_id": study_id}

    clean_notes = (notes or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    target = None
    for row in tables["plan_items"]:
        if row.get("id") == item_id and row.get("plan_id") == plan["id"]:
            target = row
            break
    if target is None:
        return {"ok": False, "error": "item not found", "study_id": study_id}

    target["notes"] = clean_notes
    save_plan_tables(
        data_dir, tables["plans"], tables["plan_items"], tables["plan_resources"]
    )
    return {"ok": True, "study_id": study_id, "item_id": item_id, "notes": clean_notes}


def add_resource_csv(
    data_dir: Path,
    study_id: str,
    section_path: str,
    title: str,
    url: str,
) -> dict[str, Any]:
    title = (title or "").strip()
    url = (url or "").strip()
    section_path = (section_path or "").strip()
    if not section_path:
        return {"ok": False, "error": "section_path required", "study_id": study_id}
    if not title or not url:
        return {"ok": False, "error": "title and url required", "study_id": study_id}

    tables = load_plan_tables(data_dir)
    plan = _plan_for_study(tables, study_id)
    if not plan:
        return {"ok": False, "error": "plan not found", "study_id": study_id}

    res_ids = {r.get("id") for r in tables["plan_resources"] if r.get("id")}
    rid = next_id("PRES_", res_ids)
    max_sort = 0
    for r in tables["plan_resources"]:
        if r.get("plan_id") != plan["id"]:
            continue
        if (r.get("section_path") or "") != section_path:
            continue
        try:
            max_sort = max(max_sort, int(r.get("sort_order") or "0"))
        except ValueError:
            pass
    tables["plan_resources"].append(
        {
            "id": rid,
            "plan_id": plan["id"],
            "section_path": section_path,
            "line": build_resource_line(title, url),
            "sort_order": str(max_sort + 1),
        }
    )
    save_plan_tables(
        data_dir, tables["plans"], tables["plan_items"], tables["plan_resources"]
    )
    return {"ok": True, "study_id": study_id, "resource_id": rid}


def edit_resource_csv(
    data_dir: Path,
    study_id: str,
    resource_id: str,
    title: str,
    url: str,
) -> dict[str, Any]:
    title = (title or "").strip()
    url = (url or "").strip()
    if not resource_id:
        return {"ok": False, "error": "resource_id required", "study_id": study_id}
    if not title or not url:
        return {"ok": False, "error": "title and url required", "study_id": study_id}

    tables = load_plan_tables(data_dir)
    plan = _plan_for_study(tables, study_id)
    if not plan:
        return {"ok": False, "error": "plan not found", "study_id": study_id}

    found = False
    new_resources: list[dict[str, str]] = []
    for r in tables["plan_resources"]:
        if r.get("id") == resource_id and r.get("plan_id") == plan["id"]:
            r = dict(r)
            r["line"] = build_resource_line(title, url)
            found = True
        new_resources.append(r)
    if not found:
        return {"ok": False, "error": "resource not found", "study_id": study_id}
    save_plan_tables(
        data_dir, tables["plans"], tables["plan_items"], new_resources
    )
    return {"ok": True, "study_id": study_id, "resource_id": resource_id}


def remove_resource_csv(
    data_dir: Path, study_id: str, resource_id: str
) -> dict[str, Any]:
    if not resource_id:
        return {"ok": False, "error": "resource_id required", "study_id": study_id}

    tables = load_plan_tables(data_dir)
    plan = _plan_for_study(tables, study_id)
    if not plan:
        return {"ok": False, "error": "plan not found", "study_id": study_id}

    before = len(tables["plan_resources"])
    tables["plan_resources"] = [
        r
        for r in tables["plan_resources"]
        if not (r.get("id") == resource_id and r.get("plan_id") == plan["id"])
    ]
    if len(tables["plan_resources"]) == before:
        return {"ok": False, "error": "resource not found", "study_id": study_id}
    save_plan_tables(
        data_dir, tables["plans"], tables["plan_items"], tables["plan_resources"]
    )
    return {"ok": True, "study_id": study_id}


def edit_item_notes_csv(
    data_dir: Path, study_id: str, item_id: str, notes: str
) -> dict[str, Any]:
    if not item_id:
        return {"ok": False, "error": "item_id required", "study_id": study_id}

    tables = load_plan_tables(data_dir)
    plan = _plan_for_study(tables, study_id)
    if not plan:
        return {"ok": False, "error": "plan not found", "study_id": study_id}

    clean_notes = (notes or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    target = None
    for row in tables["plan_items"]:
        if row.get("id") == item_id and row.get("plan_id") == plan["id"]:
            target = row
            break
    if target is None:
        return {"ok": False, "error": "item not found", "study_id": study_id}

    target["notes"] = clean_notes
    save_plan_tables(
        data_dir, tables["plans"], tables["plan_items"], tables["plan_resources"]
    )
    return {"ok": True, "study_id": study_id, "item_id": item_id, "notes": clean_notes}


def refresh_plan_payload(
    study_id: str,
    studies_root: Path,
    data_dir: Path,
) -> dict[str, Any] | None:
    data = load_all(data_dir)
    study = next((s for s in data["studies"] if s["id"] == study_id), None)
    if not study:
        return None
    slug = (study.get("notes_rel_path") or "").strip()
    if not slug:
        return None
    plan = load_study_plan(studies_root, slug, data_dir=data_dir)
    if not plan:
        return None
    plan["study_id"] = study_id
    plan["study_title"] = study.get("title") or study_id
    return enrich_plan(plan)


def _sync_study_md(
    study_id: str, data_dir: Path, studies_root: Path, output_dir: Path
) -> None:
    data = load_all(data_dir)
    study = next((s for s in data["studies"] if s["id"] == study_id), None)
    if not study:
        return
    slug = slug_filename(study.get("notes_rel_path") or "")
    sync_one_plan(
        None, slug, output_dir, dry_run=False, data_dir=data_dir, study_id=study_id
    )


def save_study_progress(
    study_id: str,
    todos: list[dict[str, Any]],
    data_dir: Path,
    studies_root: Path,
    output_dir: Path,
    dry_run: bool = False,
) -> dict[str, Any]:
    progress = {
        str(t["id"]): (t.get("state") if t.get("state") is not None else bool(t.get("checked")))
        for t in todos
        if t.get("id")
    }
    if dry_run:
        return {"study_id": study_id, "ok": True, "changed": 0, "dry_run": True}
    changed, plan = apply_progress_to_csv(data_dir, study_id, progress)
    if not plan:
        return {"study_id": study_id, "ok": False, "error": "plan not found"}
    _sync_study_md(study_id, data_dir, studies_root, output_dir)
    return {
        "study_id": study_id,
        "ok": True,
        "changed": changed,
        "slug": plan.get("id"),
    }


def add_backlog_item(
    study_id: str,
    item_text: str,
    data_dir: Path,
    studies_root: Path,
    output_dir: Path,
    dry_run: bool = False,
) -> dict[str, Any]:
    if dry_run:
        return {"ok": True, "dry_run": True, "study_id": study_id}
    result = add_backlog_item_csv(data_dir, study_id, item_text)
    if not result.get("ok"):
        return result
    _sync_study_md(study_id, data_dir, studies_root, output_dir)
    plan = refresh_plan_payload(study_id, studies_root, data_dir)
    result["plan"] = plan
    return result


def remove_backlog_item(
    study_id: str,
    todo_id: str,
    data_dir: Path,
    studies_root: Path,
    output_dir: Path,
    dry_run: bool = False,
) -> dict[str, Any]:
    if dry_run:
        return {"ok": True, "dry_run": True, "study_id": study_id}
    result = remove_backlog_item_csv(data_dir, study_id, todo_id)
    if not result.get("ok"):
        return result
    _sync_study_md(study_id, data_dir, studies_root, output_dir)
    plan = refresh_plan_payload(study_id, studies_root, data_dir)
    result["plan"] = plan
    return result


def move_phase(
    study_id: str,
    phase_title: str,
    direction: str,
    data_dir: Path,
    studies_root: Path,
    output_dir: Path,
    dry_run: bool = False,
) -> dict[str, Any]:
    if dry_run:
        return {"ok": True, "dry_run": True, "study_id": study_id}
    result = move_phase_csv(data_dir, study_id, phase_title, direction)
    if not result.get("ok"):
        return result
    _sync_study_md(study_id, data_dir, studies_root, output_dir)
    plan = refresh_plan_payload(study_id, studies_root, data_dir)
    result["plan"] = plan
    return result


def add_resource(
    study_id: str,
    section_path: str,
    title: str,
    url: str,
    data_dir: Path,
    studies_root: Path,
    output_dir: Path,
    dry_run: bool = False,
) -> dict[str, Any]:
    if dry_run:
        return {"ok": True, "dry_run": True, "study_id": study_id}
    result = add_resource_csv(data_dir, study_id, section_path, title, url)
    if not result.get("ok"):
        return result
    _sync_study_md(study_id, data_dir, studies_root, output_dir)
    plan = refresh_plan_payload(study_id, studies_root, data_dir)
    result["plan"] = plan
    return result


def edit_resource(
    study_id: str,
    resource_id: str,
    title: str,
    url: str,
    data_dir: Path,
    studies_root: Path,
    output_dir: Path,
    dry_run: bool = False,
) -> dict[str, Any]:
    if dry_run:
        return {"ok": True, "dry_run": True, "study_id": study_id}
    result = edit_resource_csv(data_dir, study_id, resource_id, title, url)
    if not result.get("ok"):
        return result
    _sync_study_md(study_id, data_dir, studies_root, output_dir)
    plan = refresh_plan_payload(study_id, studies_root, data_dir)
    result["plan"] = plan
    return result


def remove_resource(
    study_id: str,
    resource_id: str,
    data_dir: Path,
    studies_root: Path,
    output_dir: Path,
    dry_run: bool = False,
) -> dict[str, Any]:
    if dry_run:
        return {"ok": True, "dry_run": True, "study_id": study_id}
    result = remove_resource_csv(data_dir, study_id, resource_id)
    if not result.get("ok"):
        return result
    _sync_study_md(study_id, data_dir, studies_root, output_dir)
    plan = refresh_plan_payload(study_id, studies_root, data_dir)
    result["plan"] = plan
    return result


def edit_item_notes(
    study_id: str,
    item_id: str,
    notes: str,
    data_dir: Path,
    studies_root: Path,
    output_dir: Path,
    dry_run: bool = False,
) -> dict[str, Any]:
    if dry_run:
        return {"ok": True, "dry_run": True, "study_id": study_id}
    result = edit_item_notes_csv(data_dir, study_id, item_id, notes)
    if not result.get("ok"):
        return result
    _sync_study_md(study_id, data_dir, studies_root, output_dir)
    plan = refresh_plan_payload(study_id, studies_root, data_dir)
    result["plan"] = plan
    return result


def save_payload(
    payload: dict[str, Any],
    data_dir: Path,
    studies_root: Path,
    output_dir: Path,
    dry_run: bool = False,
) -> dict[str, Any]:
    if payload.get("action") == "add_backlog":
        return add_backlog_item(
            str(payload.get("study_id") or ""),
            str(payload.get("text") or ""),
            data_dir,
            studies_root,
            output_dir,
            dry_run=dry_run,
        )
    if payload.get("action") == "remove_backlog":
        return remove_backlog_item(
            str(payload.get("study_id") or ""),
            str(payload.get("todo_id") or ""),
            data_dir,
            studies_root,
            output_dir,
            dry_run=dry_run,
        )
    if payload.get("action") == "move_phase":
        return move_phase(
            str(payload.get("study_id") or ""),
            str(payload.get("phase_title") or ""),
            str(payload.get("dir") or ""),
            data_dir,
            studies_root,
            output_dir,
            dry_run=dry_run,
        )
    if payload.get("action") == "add_resource":
        return add_resource(
            str(payload.get("study_id") or ""),
            str(payload.get("section_path") or ""),
            str(payload.get("title") or ""),
            str(payload.get("url") or ""),
            data_dir,
            studies_root,
            output_dir,
            dry_run=dry_run,
        )
    if payload.get("action") == "edit_resource":
        return edit_resource(
            str(payload.get("study_id") or ""),
            str(payload.get("resource_id") or ""),
            str(payload.get("title") or ""),
            str(payload.get("url") or ""),
            data_dir,
            studies_root,
            output_dir,
            dry_run=dry_run,
        )
    if payload.get("action") == "remove_resource":
        return remove_resource(
            str(payload.get("study_id") or ""),
            str(payload.get("resource_id") or ""),
            data_dir,
            studies_root,
            output_dir,
            dry_run=dry_run,
        )
    if payload.get("action") == "edit_item_notes":
        return edit_item_notes(
            str(payload.get("study_id") or ""),
            str(payload.get("item_id") or ""),
            str(payload.get("notes") if payload.get("notes") is not None else ""),
            data_dir,
            studies_root,
            output_dir,
            dry_run=dry_run,
        )

    results: list[dict[str, Any]] = []
    plans = payload.get("plans")
    if isinstance(plans, dict):
        for study_id, entry in plans.items():
            todos = entry.get("todos") if isinstance(entry, dict) else None
            if not todos:
                continue
            results.append(
                save_study_progress(
                    study_id,
                    todos,
                    data_dir,
                    studies_root,
                    output_dir,
                    dry_run=dry_run,
                )
            )
    elif payload.get("study_id") and payload.get("todos"):
        results.append(
            save_study_progress(
                str(payload["study_id"]),
                payload["todos"],
                data_dir,
                studies_root,
                output_dir,
                dry_run=dry_run,
            )
        )

    ok = all(r.get("ok") for r in results) if results else False
    total_changed = sum(int(r.get("changed") or 0) for r in results)
    return {"ok": ok, "results": results, "total_changed": total_changed}


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Save plan progress to CSV + export MD")
    p.add_argument("--data-dir", type=Path, required=True)
    p.add_argument("--output-dir", type=Path, required=True)
    p.add_argument("--studies-root", type=Path, default=None)
    p.add_argument("--payload-file", type=Path, default=None)
    p.add_argument("--dry-run", action="store_true")
    args = p.parse_args(argv)

    studies_root = (
        args.studies_root.resolve() if args.studies_root else default_studies_root()
    )
    data_dir = args.data_dir.resolve()
    output_dir = args.output_dir.resolve()

    if args.payload_file:
        payload = json.loads(args.payload_file.read_text(encoding="utf-8"))
    else:
        payload = json.loads(sys.stdin.read())

    result = save_payload(payload, data_dir, studies_root, output_dir, dry_run=args.dry_run)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result.get("ok") else 1


if __name__ == "__main__":
    raise SystemExit(main())
