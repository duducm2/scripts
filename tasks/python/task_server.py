"""Local HTTP server for the Tasks web app (port 8766)."""

from __future__ import annotations

import argparse
import base64
import json
import os
import subprocess
import sys
import traceback
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, unquote, urlparse

sys.path.insert(0, str(Path(__file__).resolve().parent))

from grocery_store import GroceryStore  # noqa: E402
from task_store import TaskStore  # noqa: E402
import icon_commons  # noqa: E402

DEFAULT_PORT = 8766
WEB_DIR = Path(__file__).resolve().parent.parent / "web"
_STORE: TaskStore | None = None
_GROCERY_STORE: GroceryStore | None = None
_CONVERT_TO_TASK_NAME = "convert-to-task.txt"
_GROCERIES_PROMPT_NAME = "groceries-pack.txt"
_TASK_FILTERS = ("work", "personal", "habits")
# Same preamble Prompt Manager prepends when ExpectsDataOutput=1 and DataOutputFormat=code.
_DATA_OUTPUT_CONTRACT_CODE = (
    "DATA OUTPUT CONTRACT (mandatory — from prompt manager):\n"
    "This prompt expects structured data. Deliver as exactly ONE fenced text (or unlabeled) code block "
    "whose entire body is the pack (use the pack markers from the prompt body). "
    "Extension convention is .txt when the human saves it. "
    "Do not claim a disk/Desktop/Downloads save. "
    "Do not use a download chip as the primary deliverable for this turn.\n\n"
)


def _one_line(value: str) -> str:
    return " ".join((value or "").split())


def read_environment_focus(env_path: Path, default: str = "work") -> str:
    """Column to open on this PC. AHK writes environment.txt as UTF-8 with a BOM."""
    try:
        raw = env_path.read_text(encoding="utf-8-sig")
    except OSError:
        return default
    env = raw.strip().lower().lstrip("\ufeff")
    if env in {"work", "personal", "habits"}:
        return env
    return default


def prompt_asset_path(scripts_root: Path, filename: str) -> Path:
    root = Path(scripts_root)
    candidates = [
        root / "assets" / "prompt" / filename,
        root.parent / "assets" / "prompt" / filename,
    ]
    for path in candidates:
        if path.is_file():
            return path.resolve()
    return candidates[0]


def convert_to_task_prompt_path(scripts_root: Path) -> Path:
    return prompt_asset_path(scripts_root, _CONVERT_TO_TASK_NAME)


def groceries_prompt_path(scripts_root: Path) -> Path:
    return prompt_asset_path(scripts_root, _GROCERIES_PROMPT_NAME)


def format_target_project(
    title: str,
    filt: str,
    section: str = "",
    habit_categories: list[dict] | None = None,
) -> str:
    name = _one_line(title)
    if not name:
        raise ValueError("project title required")
    kind = (filt or "").strip().lower()
    if kind not in _TASK_FILTERS:
        kind = "work"
    lines = [
        "TARGET PROJECT (from the Tasks app — mandatory for this turn)",
        "The human already chose the existing project. Use the Convert to Task pack as usual, and put the new rows there.",
        f"- project_title: {name}",
        f"- filter: {kind}",
    ]
    sec = _one_line(section)
    if sec and sec.lower() != "general":
        lines.append(f"- section_path: {sec}")
        lines.append(
            "Every TASK_TASKS row uses that project_title, filter, and section_path "
            "unless the notes explicitly name a different section."
        )
    else:
        lines.append(
            "Every TASK_TASKS row uses that project_title and filter. "
            "If the notes name a section, use that section_path; otherwise leave section_path empty."
        )
    lines.append(
        "Every TASK_INFO row on a task repeats the same project_title and filter."
    )
    lines.append(
        "Do not add a TASK_PROJECTS row for this project. "
        "Do not leave project_title empty. Do not pick a different project from the catalog."
    )
    lines.append(
        "WHAT TO INSERT: the human pastes the material after this prompt and says how it should land in this project. Follow that. Do not invent a different shape."
    )
    lines.append(
        "- Several tasks: one TASK_TASKS row per action they want tracked. If they name no status, emoji is general."
    )
    lines.append(
        "- One activity full of info points: a meeting note, or they say one task, info points, don't split, or no emoji. "
        "Emit exactly one TASK_TASKS row. When they want it clear of emoji (no emoji, no status glyph, a plain note), "
        "the emoji cell is general. "
        "Every bullet, decision, fact, and quote is a TASK_INFO row on that single parent. "
        "Do not create a task per bullet."
    )
    lines.append(
        "- Notes on a task they already name: no new TASK_TASKS row. TASK_INFO rows only, "
        "parent_title = that task, project_title = this project."
    )
    if kind == "habits":
        lines.append("")
        lines.append("PREDEFINED HABIT CATEGORIES (Habits only — mandatory convention)")
        if habit_categories:
            for c in habit_categories:
                ct = _one_line(str(c.get("title") or ""))
                ce = str(c.get("emoji") or "").strip()
                if not ct:
                    continue
                lines.append(f"- {ce} {ct}".strip() if ce else f"- {ct}")
        lines.append(
            "- Use one of the predefined category titles in section_path on TASK_TASKS.csv rows "
            "(leave empty or General for General)."
        )
        lines.append(
            "- Do NOT put category/topic emojis inside habit task titles or in the emoji column; "
            "use status words (general/waiting/important/doubt) only. Emojis live on the predefined categories."
        )
        lines.append(
            "- To add, rename, update emoji, or delete predefined habit categories, emit "
            "===FILE: TASK_HABIT_CATEGORIES.csv=== with columns action,title,emoji,new_title "
            "(action: upsert or delete)."
        )
    return "\n".join(lines)


def resolve_target_section(store: TaskStore, project_id: str, section: str) -> str:
    want = _one_line(section).lower()
    if not want or want == "general":
        return ""
    for row in store.load("sections"):
        if (row.get("project_id") or "") != project_id:
            continue
        title = _one_line(row.get("title") or "")
        if title.lower() == want and title.lower() != "general":
            return title
    return ""


def build_convert_to_task_clipboard(
    scripts_root: Path,
    *,
    title: str,
    filt: str,
    section: str = "",
    habit_categories: list[dict] | None = None,
) -> str:
    path = convert_to_task_prompt_path(scripts_root)
    if not path.is_file():
        raise FileNotFoundError(str(path))
    body = path.read_text(encoding="utf-8-sig").strip()
    if not body:
        raise FileNotFoundError(str(path))
    target = format_target_project(
        title, filt, section, habit_categories=habit_categories
    )
    return _DATA_OUTPUT_CONTRACT_CODE + target + "\n\n" + body + "\n\n" + target


def build_groceries_clipboard(scripts_root: Path, gstore: GroceryStore) -> str:
    path = groceries_prompt_path(scripts_root)
    if not path.is_file():
        raise FileNotFoundError(str(path))
    body = path.read_text(encoding="utf-8-sig").strip()
    if not body:
        raise FileNotFoundError(str(path))
    items_csv = gstore.path("grocery_items").read_text(encoding="utf-8-sig").strip()
    brands_csv = gstore.path("grocery_brands").read_text(encoding="utf-8-sig").strip()
    context_block = (
        "CURRENT GROCERIES CONTEXT (from tasks/data — do NOT echo unchanged rows):\n\n"
        "--- grocery_items.csv ---\n"
        f"{items_csv}\n\n"
        "--- grocery_brands.csv ---\n"
        f"{brands_csv}"
    )
    return _DATA_OUTPUT_CONTRACT_CODE + body + "\n\n" + context_block


def get_store(data_dir: Path) -> TaskStore:
    global _STORE
    resolved = data_dir.resolve()
    if _STORE is None or _STORE.data_dir.resolve() != resolved:
        _STORE = TaskStore(resolved)
    return _STORE


def get_grocery_store(data_dir: Path) -> GroceryStore:
    global _GROCERY_STORE
    resolved = data_dir.resolve()
    if _GROCERY_STORE is None or _GROCERY_STORE.data_dir.resolve() != resolved:
        _GROCERY_STORE = GroceryStore(resolved)
    return _GROCERY_STORE


def open_user_target(raw: str) -> dict[str, Any]:
    """Open an http(s) URL or a local file/folder with the OS handler."""
    target = (raw or "").strip().strip('"').strip("'")
    if not target or "\n" in target or "\r" in target:
        return {"ok": False, "error": "invalid target"}
    lower = target.lower()
    if lower.startswith(("javascript:", "vbscript:", "data:")):
        return {"ok": False, "error": "unsupported target"}
    if lower.startswith(("http://", "https://")):
        parsed = urlparse(target)
        if parsed.scheme not in ("http", "https") or not parsed.netloc:
            return {"ok": False, "error": "invalid url"}
        _os_open(target)
        return {"ok": True, "opened": target}
    path = target
    if lower.startswith("file:"):
        parsed = urlparse(target)
        path = unquote(parsed.path or "")
        if parsed.netloc and parsed.netloc.lower() not in (
            "",
            "localhost",
            "127.0.0.1",
        ):
            path = "\\\\" + parsed.netloc + path.replace("/", "\\")
        elif os.name == "nt" and len(path) >= 3 and path[0] == "/" and path[2] == ":":
            path = path[1:]
        path = path.replace("/", "\\") if os.name == "nt" else path
    p = Path(path)
    try:
        resolved = p.expanduser()
        if not resolved.exists():
            return {"ok": False, "error": "file not found"}
        _os_open(str(resolved))
        return {"ok": True, "opened": str(resolved)}
    except OSError as e:
        return {"ok": False, "error": str(e)}


def _os_open(target: str) -> None:
    if os.name == "nt":
        os.startfile(target)  # type: ignore[attr-defined]
        return
    opener = "open" if sys.platform == "darwin" else "xdg-open"
    subprocess.Popen(
        [opener, target], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
    )


class TaskHandler(BaseHTTPRequestHandler):
    data_dir: Path
    scripts_root: Path

    def log_message(self, format: str, *args: Any) -> None:
        sys.stderr.write("[task_server] " + (format % args) + "\n")

    def _cors(self) -> None:
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, DELETE, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")

    def _json(self, code: int, payload: dict[str, Any]) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self._cors()
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _bytes(
        self,
        code: int,
        data: bytes,
        content_type: str,
        extra_headers: dict[str, str] | None = None,
    ) -> None:
        self.send_response(code)
        self.send_header("Content-Type", content_type)
        self._cors()
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _read_json(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length", "0") or 0)
        raw = self.rfile.read(length) if length else b"{}"
        if not raw:
            return {}
        return json.loads(raw.decode("utf-8"))

    def do_OPTIONS(self) -> None:
        self.send_response(204)
        self._cors()
        self.end_headers()

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = unquote(parsed.path)

        if path.rstrip("/") == "/health":
            self._json(
                200,
                {
                    "ok": True,
                    "service": "task_server",
                    "port": DEFAULT_PORT,
                    "features": [
                        "state",
                        "crud",
                        "attachments",
                        "import",
                        "open",
                        "icons",
                        "project-export",
                        "task-export",
                        "convert-to-task-prompt",
                        "groceries",
                        "groceries-prompt",
                        "groceries-health",
                        "groceries-short-view",
                        "groceries-supermarkets",
                        "habit-categories",
                    ],
                },
            )
            return

        if path == "/api/icons/search":
            qs = parse_qs(parsed.query or "")
            q = (qs.get("q") or [""])[0]
            try:
                limit = int((qs.get("limit") or ["20"])[0])
            except ValueError:
                limit = 20
            results = icon_commons.search_with_style_preference(q, limit=limit)
            self._json(200, {"ok": True, "query": q, "results": results})
            return

        if path == "/api/icons/suggest":
            qs = parse_qs(parsed.query or "")
            project_id = (qs.get("project_id") or [""])[0].strip()
            try:
                limit = int((qs.get("limit") or ["5"])[0])
            except ValueError:
                limit = 5
            store = get_store(self.data_dir)
            project = store.find("projects", project_id)
            if not project:
                self._json(404, {"ok": False, "error": "project not found"})
                return
            sections = [
                s for s in store.load("sections") if s.get("project_id") == project_id
            ]
            tasks = [
                t for t in store.load("tasks") if t.get("project_id") == project_id
            ]
            task_ids = {t.get("id") for t in tasks}
            infos = [
                i
                for i in store.load("info_points")
                if (
                    i.get("parent_type") == "project"
                    and i.get("parent_id") == project_id
                )
                or (i.get("parent_type") == "task" and i.get("parent_id") in task_ids)
            ]
            self._json(
                200,
                icon_commons.suggest_for_project(
                    project, sections, infos, tasks, limit=limit
                ),
            )
            return

        if path == "/api/prompts/groceries":
            gstore = get_grocery_store(self.data_dir)
            try:
                text = build_groceries_clipboard(self.scripts_root, gstore)
            except FileNotFoundError:
                self._json(
                    500,
                    {"ok": False, "error": "Groceries prompt not found"},
                )
                return
            self._json(200, {"ok": True, "text": text})
            return

        if path == "/api/groceries":
            gstore = get_grocery_store(self.data_dir)
            self._json(200, {"ok": True, **gstore.state()})
            return

        if path == "/api/groceries/supermarkets":
            gstore = get_grocery_store(self.data_dir)
            st = gstore.state()
            self._json(
                200,
                {
                    "ok": True,
                    "supermarkets": st["supermarkets"],
                    "supermarket_logo_ids": st["supermarket_logo_ids"],
                    "supermarket_logo_version": st["supermarket_logo_version"],
                    "cheapness_methodology": st["cheapness_methodology"],
                },
            )
            return

        if path == "/api/habit-categories":
            store = get_store(self.data_dir)
            self._json(
                200,
                {"ok": True, "habit_categories": store.list_habit_categories()},
            )
            return

        if path == "/api/prompts/convert-to-task":
            qs = parse_qs(parsed.query or "")
            project_id = (qs.get("project_id") or [""])[0].strip()
            section = (qs.get("section") or [""])[0].strip()
            store = get_store(self.data_dir)
            project = store.find("projects", project_id)
            if not project or (project.get("active") or "") == "0":
                self._json(404, {"ok": False, "error": "project not found"})
                return
            title = _one_line(project.get("title") or "")
            filt = (project.get("filter") or "").strip().lower()
            section_title = resolve_target_section(store, project_id, section)
            try:
                hcats = store.list_habit_categories() if filt == "habits" else None
                text = build_convert_to_task_clipboard(
                    self.scripts_root,
                    title=title,
                    filt=filt,
                    section=section_title,
                    habit_categories=hcats,
                )
            except FileNotFoundError:
                self._json(
                    500,
                    {"ok": False, "error": "Convert to Task prompt not found"},
                )
                return
            except ValueError as e:
                self._json(400, {"ok": False, "error": str(e)})
                return
            self._json(
                200,
                {
                    "ok": True,
                    "text": text,
                    "project_title": title,
                    "filter": filt if filt in _TASK_FILTERS else "work",
                    "section": section_title,
                },
            )
            return

        if path in ("/", "/index.html"):
            index = WEB_DIR / "index.html"
            if not index.is_file():
                self._json(500, {"ok": False, "error": "index.html missing"})
                return
            html = index.read_text(encoding="utf-8")
            # document title for Chrome HWND matching
            if "<title>Tasks</title>" not in html:
                html = html.replace("<title>", "<title>Tasks — ", 1)
            self._bytes(200, html.encode("utf-8"), "text/html; charset=utf-8")
            return

        if path.startswith("/data/attachments/"):
            rel = path[len("/data/") :]
            file_path = (self.data_dir / rel.replace("/", "\\")).resolve()
            attach_root = (self.data_dir / "attachments").resolve()
            try:
                file_path.relative_to(attach_root)
            except ValueError:
                self._json(403, {"ok": False, "error": "forbidden"})
                return
            if not file_path.is_file():
                self._json(404, {"ok": False, "error": "not found"})
                return
            try:
                st = file_path.stat()
                etag = f'W/"{st.st_mtime_ns}-{st.st_size}"'
            except OSError:
                etag = ""
            cache_ctrl = "public, max-age=86400"
            if etag and self.headers.get("If-None-Match", "").strip() == etag:
                self.send_response(304)
                self._cors()
                self.send_header("ETag", etag)
                self.send_header("Cache-Control", cache_ctrl)
                self.end_headers()
                return
            data = file_path.read_bytes()
            ctype = "image/png"
            if file_path.suffix.lower() in {".jpg", ".jpeg"}:
                ctype = "image/jpeg"
            elif file_path.suffix.lower() == ".webp":
                ctype = "image/webp"
            elif file_path.suffix.lower() == ".gif":
                ctype = "image/gif"
            elif file_path.suffix.lower() == ".svg":
                ctype = "image/svg+xml"
            elif file_path.suffix.lower() == ".json":
                ctype = "application/json; charset=utf-8"
            extra = {"Cache-Control": cache_ctrl}
            if etag:
                extra["ETag"] = etag
            self._bytes(200, data, ctype, extra_headers=extra)
            return

        export_suffix = "/export.json"
        export_prefix = "/api/projects/"
        if path.startswith(export_prefix) and path.endswith(export_suffix):
            pid = path[len(export_prefix) : -len(export_suffix)].strip("/")
            store = get_store(self.data_dir)
            result = store.export_project(pid)
            if not result.get("ok"):
                self._json(404, result)
                return
            try:
                store.write_project_json(pid)
            except OSError:
                pass
            body = json.dumps(result["document"], ensure_ascii=False, indent=2).encode(
                "utf-8"
            )
            filename = result.get("filename") or "project.json"
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self._cors()
            self.send_header(
                "Content-Disposition", f'attachment; filename="{filename}"'
            )
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return

        task_export_prefix = "/api/tasks/"
        if path.startswith(task_export_prefix) and path.endswith(export_suffix):
            tid = path[len(task_export_prefix) : -len(export_suffix)].strip("/")
            store = get_store(self.data_dir)
            result = store.export_task(tid)
            if not result.get("ok"):
                self._json(404, result)
                return
            body = json.dumps(result["document"], ensure_ascii=False, indent=2).encode(
                "utf-8"
            )
            filename = result.get("filename") or "task.json"
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self._cors()
            self.send_header(
                "Content-Disposition", f'attachment; filename="{filename}"'
            )
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return

        section_export_prefix = "/api/sections/"
        if path.startswith(section_export_prefix) and path.endswith(export_suffix):
            sid = path[len(section_export_prefix) : -len(export_suffix)].strip("/")
            store = get_store(self.data_dir)
            result = store.export_section(sid)
            if not result.get("ok"):
                self._json(404, result)
                return
            body = json.dumps(result["document"], ensure_ascii=False, indent=2).encode(
                "utf-8"
            )
            filename = result.get("filename") or "section.json"
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self._cors()
            self.send_header(
                "Content-Disposition", f'attachment; filename="{filename}"'
            )
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return

        if path == "/api/state":
            store = get_store(self.data_dir)
            gstore = get_grocery_store(self.data_dir)
            payload = store.state()
            payload["groceries"] = gstore.state()
            env = read_environment_focus(self.data_dir / "environment.txt")
            payload["environment"] = env
            payload["default_focus"] = env
            self._json(200, payload)
            return

        self._json(404, {"ok": False, "error": "not found"})

    def do_DELETE(self) -> None:
        parsed = urlparse(self.path)
        path = unquote(parsed.path)
        store = get_store(self.data_dir)
        try:
            if path.startswith("/api/groceries/items/"):
                gid = path[len("/api/groceries/items/") :].strip("/")
                gstore = get_grocery_store(self.data_dir)
                self._json(200, gstore.delete_item(gid))
                return
            if path.startswith("/api/groceries/brands/"):
                bid = path[len("/api/groceries/brands/") :].strip("/")
                gstore = get_grocery_store(self.data_dir)
                self._json(200, gstore.delete_brand(bid))
                return
            if path.startswith("/api/groceries/cart/"):
                cid = path[len("/api/groceries/cart/") :].strip("/")
                gstore = get_grocery_store(self.data_dir)
                self._json(200, gstore.delete_cart_item(cid))
                return
            if path.startswith("/api/groceries/supermarkets/"):
                sid = path[len("/api/groceries/supermarkets/") :].strip("/")
                gstore = get_grocery_store(self.data_dir)
                self._json(200, gstore.delete_supermarket(sid))
                return
            if path.startswith("/api/projects/") and path.endswith("/icon"):
                pid = path[len("/api/projects/") : -len("/icon")]
                self._json(200, store.clear_project_icon(pid))
                return
            if path.startswith("/api/projects/"):
                self._json(200, store.delete_project(path.split("/")[-1]))
                return
            if path.startswith("/api/sections/"):
                self._json(200, store.delete_section(path.split("/")[-1]))
                return
            if path.startswith("/api/habit-categories/"):
                cid = path[len("/api/habit-categories/") :].strip("/")
                self._json(200, store.delete_habit_category(cid))
                return
            if path.startswith("/api/tasks/"):
                self._json(200, store.delete_task(path.split("/")[-1]))
                return
            if path.startswith("/api/info/"):
                self._json(200, store.delete_info(path.split("/")[-1]))
                return
            if path.startswith("/api/attachments/"):
                self._json(200, store.delete_attachment(path.split("/")[-1]))
                return
            self._json(404, {"ok": False, "error": "not found"})
        except Exception as e:
            self._json(
                500, {"ok": False, "error": str(e), "trace": traceback.format_exc()}
            )

    def do_PATCH(self) -> None:
        parsed = urlparse(self.path)
        path = unquote(parsed.path)
        store = get_store(self.data_dir)
        try:
            payload = self._read_json()
        except json.JSONDecodeError:
            self._json(400, {"ok": False, "error": "invalid JSON"})
            return
        try:
            if path.startswith("/api/projects/") and path.endswith("/icon-color"):
                pid = path[len("/api/projects/") : -len("/icon-color")]
                color = payload["color"] if "color" in payload else None
                tint = payload["tint"] if "tint" in payload else None
                self._json(
                    200,
                    store.set_project_icon_color(
                        pid,
                        color=None if color is None else str(color),
                        tint=tint,
                    ),
                )
                return
            self._json(404, {"ok": False, "error": "not found"})
        except Exception as e:
            self._json(
                500, {"ok": False, "error": str(e), "trace": traceback.format_exc()}
            )

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        path = unquote(parsed.path)
        store = get_store(self.data_dir)
        try:
            payload = self._read_json()
        except json.JSONDecodeError:
            self._json(400, {"ok": False, "error": "invalid JSON"})
            return
        try:
            if path == "/api/projects":
                self._json(200, store.upsert_project(payload))
                return
            if path.startswith("/api/projects/") and path.endswith("/icon"):
                pid = path[len("/api/projects/") : -len("/icon")]
                try:
                    data, ext = icon_commons.download_image(
                        url=str(payload.get("url") or ""),
                        commons_title=str(
                            payload.get("commons_title") or payload.get("title") or ""
                        ),
                    )
                except Exception as e:
                    self._json(400, {"ok": False, "error": str(e)})
                    return
                self._json(200, store.set_project_icon(pid, data, ext))
                return
            if path.startswith("/api/projects/") and path.endswith("/move"):
                pid = path[len("/api/projects/") : -len("/move")]
                direction = payload.get("dir")
                if direction is None:
                    direction = payload.get("direction")
                self._json(200, store.move_project(pid, direction))
                return
            if path.startswith("/api/projects/") and path.endswith("/status"):
                pid = path[len("/api/projects/") : -len("/status")]
                self._json(
                    200,
                    store.set_project_status(pid, payload.get("status") or ""),
                )
                return
            if path == "/api/sections":
                self._json(200, store.upsert_section(payload))
                return
            if path == "/api/habit-categories":
                self._json(200, store.upsert_habit_category(payload))
                return
            if path.startswith("/api/habit-categories/") and path.endswith("/move"):
                cid = path[len("/api/habit-categories/") : -len("/move")].strip("/")
                direction = payload.get("dir")
                if direction is None:
                    direction = payload.get("direction")
                self._json(200, store.move_habit_category(cid, direction))
                return
            if path.startswith("/api/sections/") and path.endswith("/move"):
                sid = path[len("/api/sections/") : -len("/move")]
                direction = payload.get("dir")
                if direction is None:
                    direction = payload.get("direction")
                self._json(200, store.move_section(sid, direction))
                return
            if path.startswith("/api/sections/") and path.endswith("/status"):
                sid = path[len("/api/sections/") : -len("/status")]
                self._json(
                    200,
                    store.set_section_status(sid, payload.get("status") or ""),
                )
                return
            if path == "/api/tasks":
                self._json(200, store.upsert_task(payload))
                return
            if path.startswith("/api/tasks/") and path.endswith("/move"):
                tid = path[len("/api/tasks/") : -len("/move")]
                direction = payload.get("dir")
                if direction is None:
                    direction = payload.get("direction")
                self._json(200, store.move_task(tid, direction))
                return
            if path.startswith("/api/tasks/") and path.endswith("/emoji"):
                tid = path[len("/api/tasks/") : -len("/emoji")]
                key = payload.get("key") or payload.get("emoji") or ""
                self._json(200, store.set_task_emoji(tid, key))
                return
            if path == "/api/tasks/clear-import-batches":
                self._json(200, store.clear_all_import_batches())
                return
            if path.startswith("/api/tasks/") and path.endswith("/clear-import-batch"):
                tid = path[len("/api/tasks/") : -len("/clear-import-batch")]
                self._json(200, store.clear_task_import_batch(tid))
                return
            if path.startswith("/api/tasks/") and path.endswith("/to-personal"):
                tid = path[len("/api/tasks/") : -len("/to-personal")]
                self._json(200, store.spawn_personal_from_habit(tid))
                return
            if path == "/api/info":
                self._json(200, store.upsert_info(payload))
                return
            if path.startswith("/api/info/") and path.endswith("/move"):
                iid = path[len("/api/info/") : -len("/move")]
                direction = payload.get("dir")
                if direction is None:
                    d = str(payload.get("direction") or "").strip().lower()
                    if d in ("up", "-1"):
                        direction = -1
                    elif d in ("down", "1"):
                        direction = 1
                self._json(200, store.move_info(iid, direction))
                return
            if path == "/api/groceries/items":
                gstore = get_grocery_store(self.data_dir)
                self._json(200, gstore.upsert_item(payload))
                return
            if path == "/api/groceries/brands":
                gstore = get_grocery_store(self.data_dir)
                self._json(200, gstore.upsert_brand(payload))
                return
            if path == "/api/groceries/cart":
                gstore = get_grocery_store(self.data_dir)
                self._json(200, gstore.add_or_update_cart(payload))
                return
            if path == "/api/groceries/cart/clear":
                gstore = get_grocery_store(self.data_dir)
                self._json(200, gstore.clear_cart(str(payload.get("store") or "")))
                return
            if path == "/api/groceries/supermarkets":
                gstore = get_grocery_store(self.data_dir)
                res = gstore.upsert_supermarket(payload)
                if res.get("ok") and res.get("supermarket"):
                    sid = res["supermarket"]["id"]
                    if payload.get("clear_logo"):
                        logo_p = gstore.supermarket_logos_dir() / f"{sid}.png"
                        if logo_p.is_file():
                            try:
                                logo_p.unlink()
                            except OSError:
                                pass
                        gstore._smkt_logo_dir_mtime = -1
                        gstore.sync_supermarket_catalog_snapshot()
                        res["state"] = gstore.state()
                    elif payload.get("logo_base64"):
                        raw_b64 = str(payload.get("logo_base64") or "").strip()
                        if "," in raw_b64 and raw_b64.startswith("data:"):
                            raw_b64 = raw_b64.split(",", 1)[1]
                        raw = base64.b64decode(raw_b64)
                        gstore.save_supermarket_logo_bytes(sid, raw)
                        res["state"] = gstore.state()
                    elif payload.get("fetch_logo_url"):
                        fetch_u = str(payload.get("fetch_logo_url") or "").strip()
                        if fetch_u.startswith(("http://", "https://")):
                            try:
                                data, _ = icon_commons.download_image(url=fetch_u)
                                gstore.save_supermarket_logo_bytes(sid, data)
                                res["state"] = gstore.state()
                            except Exception as logo_exc:
                                res["logo_warning"] = str(logo_exc)
                self._json(200, res)
                return
            if path == "/api/open":
                self._json(200, open_user_target(str(payload.get("target") or "")))
                return
            if path == "/api/attachments":
                parent_type = payload.get("parent_type") or ""
                parent_id = payload.get("parent_id") or ""
                kind = payload.get("kind") or "image"
                if kind == "image" and payload.get("data_base64"):
                    raw = base64.b64decode(payload["data_base64"])
                    self._json(
                        200,
                        store.save_image_bytes(
                            parent_type,
                            parent_id,
                            raw,
                            payload.get("filename") or "image.png",
                            payload.get("description") or "",
                        ),
                    )
                    return
                self._json(
                    200,
                    store.add_attachment(
                        parent_type,
                        parent_id,
                        kind,
                        payload.get("ref") or "",
                        payload.get("description") or "",
                    ),
                )
                return
            self._json(404, {"ok": False, "error": "not found"})
        except Exception as e:
            self._json(
                500, {"ok": False, "error": str(e), "trace": traceback.format_exc()}
            )


def make_handler(data_dir: Path, scripts_root: Path) -> type[TaskHandler]:
    class Handler(TaskHandler):
        pass

    Handler.data_dir = data_dir
    Handler.scripts_root = scripts_root
    return Handler


def _install_resident_debug(handler_cls: type, name: str) -> None:
    infra = Path(__file__).resolve().parents[2] / "infra" / "python"
    if str(infra) not in sys.path:
        sys.path.insert(0, str(infra))
    from resident_debug import install

    install(handler_cls, name)


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Tasks web HTTP server")
    p.add_argument("--data-dir", type=Path, required=True)
    p.add_argument("--scripts-root", type=Path, required=True)
    p.add_argument("--host", default="127.0.0.1")
    p.add_argument("--port", type=int, default=DEFAULT_PORT)
    args = p.parse_args(argv)

    data_dir = args.data_dir.resolve()
    data_dir.mkdir(parents=True, exist_ok=True)
    (data_dir / "attachments").mkdir(exist_ok=True)
    (data_dir / "attachments" / "icons").mkdir(exist_ok=True)

    handler = make_handler(data_dir, args.scripts_root.resolve())
    _install_resident_debug(handler, "tasks")
    store = get_store(data_dir)
    store.migrate_sections()
    folder = store.project_json_dir()
    has_project_json = any(p.name != "projects.json" for p in folder.glob("*.json"))
    if not has_project_json:
        store.sync_project_json_files()
    server = ThreadingHTTPServer((args.host, args.port), handler)
    print(f"Tasks server listening on http://{args.host}:{args.port}", file=sys.stderr)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.shutdown()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
