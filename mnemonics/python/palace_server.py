"""Local HTTP server for the Memory Palace web app (port 8767)."""

from __future__ import annotations

import argparse
import atexit
import csv
import gzip
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import traceback
import urllib.error
import urllib.parse
import urllib.request
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import unquote, urlparse

sys.path.insert(0, str(Path(__file__).resolve().parent))

from collectibles import (
    load_items,
    persist_item,
    prepare_prompt,
    remove_item,
    set_equipped,
)  # noqa: E402
from palace_save import (  # noqa: E402
    save_images,
    save_mnemonic_name,
    save_notes,
    save_study_images,
)
from palace_store import PalaceStore  # noqa: E402
from study_plan_parser import default_studies_root  # noqa: E402
from study_plans_save import save_payload  # noqa: E402
from study_projects import (  # noqa: E402
    MAX_ARTIFACT_BYTES,
    build_projects_view,
    delete_project_artifact,
    resolve_project_artifact_file,
    save_project_artifact,
    set_action_done,
    set_project_repo_path,
    set_step_done,
)

DEFAULT_PORT = 8767
WEB_DIR = Path(__file__).resolve().parent.parent / "web"
MNEMONICS_ROOT = Path(__file__).resolve().parent.parent

STUDY_LINKS_API = (
    "https://script.google.com/macros/s/"
    "AKfycbzKDLbmzGF8iduyNpaUymONEkERi089rBjW0jrYUX4a8K9ornfGwYIOsgQP1K_dfaj5/exec"
)
LINK_KEYS = {
    "video": "subtopic",
    "article": "subtopic_article",
    "favorite": "subtopic_favorite",
    "practice": "subtopic_practice",
}

GLOSSARY = [
    {"term": "Study", "def": "Domain owning Memory Palaces (CSV study_id)."},
    {
        "term": "Memory Palace",
        "def": "Location / former street; one character; up to 5 beasts.",
    },
    {"term": "Character", "def": "Exactly one canon character per palace."},
    {"term": "Beast", "def": "Bestiary peg that carries one Knowledge Atom."},
    {"term": "Knowledge Atom", "def": "Concept + Keywords + Quote on a beast."},
    {"term": "Peg", "def": "Letter code from bestiary (never numeric)."},
    {"term": "Plan", "def": "Study checklist (plans / plan_items / plan_resources)."},
    {
        "term": "Projects",
        "def": "Hands-on practice projects with step-by-step guides and live Study Plan coverage links (projects.json).",
    },
    {
        "term": "Image backlog",
        "def": "Ordered study snapshots (study_images); open with I.",
    },
]


def _os_open(target: str) -> None:
    if os.name == "nt":
        os.startfile(target)  # type: ignore[attr-defined]
        return
    opener = "open" if sys.platform == "darwin" else "xdg-open"
    subprocess.Popen(
        [opener, target], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
    )


def _chrome_exe() -> str | None:
    """Resolve Google Chrome like AHK ``chrome.exe`` / common install paths."""
    which = shutil.which("chrome") or shutil.which("chrome.exe")
    if which:
        return which
    if os.name != "nt":
        return shutil.which("google-chrome") or shutil.which("chromium")
    candidates = [
        Path(os.environ.get("PROGRAMFILES", r"C:\Program Files"))
        / "Google"
        / "Chrome"
        / "Application"
        / "chrome.exe",
        Path(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)"))
        / "Google"
        / "Chrome"
        / "Application"
        / "chrome.exe",
        Path(os.environ.get("LOCALAPPDATA", ""))
        / "Google"
        / "Chrome"
        / "Application"
        / "chrome.exe",
    ]
    for p in candidates:
        if p.is_file():
            return str(p)
    return None


def open_url_in_chrome(raw: str, *, new_window: bool = True) -> dict[str, Any]:
    """Open http(s) in Chrome (avoids Windows handing YouTube URLs to the app)."""
    target = (raw or "").strip().strip('"').strip("'")
    if not target or "\n" in target or "\r" in target:
        return {"ok": False, "error": "invalid target"}
    lower = target.lower()
    if lower.startswith(("javascript:", "vbscript:", "data:")):
        return {"ok": False, "error": "unsupported target"}
    if not lower.startswith(("http://", "https://")):
        return {"ok": False, "error": "expected http(s) url"}
    parsed = urlparse(target)
    if parsed.scheme not in ("http", "https") or not parsed.netloc:
        return {"ok": False, "error": "invalid url"}
    chrome = _chrome_exe()
    if not chrome:
        return {"ok": False, "error": "chrome not found"}
    cmd = [chrome]
    if new_window:
        cmd.append("--new-window")
    cmd.append(target)
    try:
        subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        return {"ok": True, "opened": target, "via": "chrome"}
    except OSError as e:
        return {"ok": False, "error": str(e)}


def open_user_target(raw: str) -> dict[str, Any]:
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
        # Prefer Chrome for http(s) so protocol handlers (e.g. YouTube app) do not steal.
        chrome_result = open_url_in_chrome(target, new_window=True)
        if chrome_result.get("ok"):
            return chrome_result
        _os_open(target)
        return {"ok": True, "opened": target, "via": "os"}
    p = Path(target)
    try:
        resolved = p.expanduser()
        if not resolved.exists():
            return {"ok": False, "error": "file not found"}
        _os_open(str(resolved))
        return {"ok": True, "opened": str(resolved)}
    except OSError as e:
        return {"ok": False, "error": str(e)}


def study_link_get(key: str) -> dict[str, Any]:
    url = f"{STUDY_LINKS_API}?key={urllib.parse.quote(key)}"
    try:
        with urllib.request.urlopen(url, timeout=20) as resp:
            text = resp.read().decode("utf-8", errors="replace")
        return {"ok": True, "key": key, "raw": text, "url": _parse_link_url(text)}
    except Exception as e:
        return {"ok": False, "error": str(e), "key": key}


def study_link_set(key: str, link_url: str) -> dict[str, Any]:
    body = urllib.parse.urlencode({"key": key, "url": link_url}).encode("utf-8")
    req = urllib.request.Request(
        STUDY_LINKS_API,
        data=body,
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            text = resp.read().decode("utf-8", errors="replace")
        return {"ok": True, "key": key, "raw": text}
    except Exception as e:
        return {"ok": False, "error": str(e), "key": key}


def _parse_link_url(raw: str) -> str:
    """Extract URL from Study Link API body (AHK-compatible form encoding).

    Apps Script returns a single line like ``key=subtopic&url=https://…``.
    ``url`` is always the last field and may itself contain ``&`` (e.g. ``&t=``),
    so we take everything after the first ``url=`` and URL-decode it.
    """
    text = (raw or "").replace("\r", "").strip()
    if not text:
        return ""
    lower = text.lower()
    if lower.startswith("http://") or lower.startswith("https://"):
        return text
    # Prefer last ``url=`` in case of duplicates; value may include ``&``.
    idx = lower.rfind("url=")
    if idx >= 0:
        return urllib.parse.unquote(text[idx + 4 :].strip())
    for part in text.split("\n"):
        part = part.strip()
        if part.lower().startswith("url="):
            return urllib.parse.unquote(part[4:].strip())
    return ""


def _is_valid_http_url(raw: str) -> bool:
    target = (raw or "").strip()
    lower = target.lower()
    if not lower.startswith(("http://", "https://")):
        return False
    parsed = urlparse(target)
    return parsed.scheme in ("http", "https") and bool(parsed.netloc)


ASK_SEND_MESSAGE = "MEMORY_PALACE_ASK_SEND"
ASK_PROMPT_NAME = "memory_palace_ask_prompt.txt"
ASK_IMAGE_FLAG_NAME = "memory_palace_ask_attach_image.flag"
ASK_DRAFT_FLAG_NAME = "memory_palace_ask_draft_only.flag"


def _ask_prompt_path() -> Path:
    return (
        Path(os.environ.get("TEMP") or os.environ.get("TMP") or ".") / ASK_PROMPT_NAME
    )


def _ask_image_flag_path() -> Path:
    return _ask_prompt_path().with_name(ASK_IMAGE_FLAG_NAME)


def _ask_draft_flag_path() -> Path:
    return _ask_prompt_path().with_name(ASK_DRAFT_FLAG_NAME)


def _win_ptr(value: int):
    """Window and memory handles are pointer-sized. A plain int overflows past 32 bits."""
    import ctypes

    bits = ctypes.sizeof(ctypes.c_void_p) * 8
    return ctypes.c_void_p(int(value) & ((1 << bits) - 1))


def _user32():
    import ctypes

    user32 = ctypes.windll.user32
    ptr = ctypes.c_void_p
    user32.GetClassNameW.argtypes = [ptr, ctypes.c_wchar_p, ctypes.c_int]
    user32.GetClassNameW.restype = ctypes.c_int
    user32.GetWindowTextLengthW.argtypes = [ptr]
    user32.GetWindowTextLengthW.restype = ctypes.c_int
    user32.GetWindowTextW.argtypes = [ptr, ctypes.c_wchar_p, ctypes.c_int]
    user32.GetWindowTextW.restype = ctypes.c_int
    user32.SetClipboardData.argtypes = [ctypes.c_uint, ptr]
    user32.SetClipboardData.restype = ptr
    user32.GetClipboardData.restype = ptr
    return user32


def _clipboard_set(text: str) -> bool:
    if os.name != "nt":
        return False
    import ctypes

    CF_UNICODETEXT = 13
    GMEM_MOVEABLE = 0x0002
    user32 = _user32()
    kernel32 = ctypes.windll.kernel32
    kernel32.GlobalAlloc.restype = ctypes.c_void_p
    kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalFree.argtypes = [ctypes.c_void_p]
    raw = ctypes.create_unicode_buffer(text)
    size = ctypes.sizeof(raw)
    if not user32.OpenClipboard(0):
        return False
    try:
        if not user32.EmptyClipboard():
            return False
        handle = kernel32.GlobalAlloc(GMEM_MOVEABLE, size)
        if not handle:
            return False
        handle = _win_ptr(handle)
        locked = kernel32.GlobalLock(handle)
        if not locked:
            kernel32.GlobalFree(handle)
            return False
        try:
            ctypes.memmove(locked, raw, size)
        finally:
            kernel32.GlobalUnlock(handle)
        if not user32.SetClipboardData(CF_UNICODETEXT, handle):
            kernel32.GlobalFree(handle)
            return False
        return True
    finally:
        user32.CloseClipboard()


def _companion_owner_hwnd() -> int:
    """AppLaunchers owns the companion paste path. A standalone Utils.ahk is the fallback."""
    if os.name != "nt":
        return 0
    import ctypes

    user32 = _user32()
    owners: list[int] = []
    fallback: list[int] = []

    @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    def _enum(hwnd, _lparam):
        window = _win_ptr(hwnd)
        class_name = ctypes.create_unicode_buffer(64)
        user32.GetClassNameW(window, class_name, 64)
        if class_name.value != "AutoHotkey":
            return True
        length = user32.GetWindowTextLengthW(window)
        if length <= 0:
            return True
        title = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(window, title, length + 1)
        name = title.value.replace("/", "\\").lower()
        stored = int(window.value or 0)
        if "\\applaunchers.ahk" in name:
            owners.append(stored)
        elif "\\utils.ahk" in name:
            fallback.append(stored)
        return True

    user32.EnumWindows(_enum, 0)
    if owners:
        return owners[0]
    if fallback:
        return fallback[0]
    return 0


def send_ask_prompt(
    text: str,
    *,
    failure_message: str = "Reload AppLaunchers, then generate again",
    attach_desktop_image: bool = False,
    submit: bool = True,
) -> dict[str, Any]:
    """Copy the prompt and ask Utils to paste it into the open AI companion (optionally without sending)."""
    body = (text or "").strip()
    flag = _ask_image_flag_path()
    draft_flag = _ask_draft_flag_path()
    if not body:
        flag.unlink(missing_ok=True)
        draft_flag.unlink(missing_ok=True)
        return {"ok": False, "error": "Prompt is empty"}
    path = _ask_prompt_path()
    path.write_text(body, encoding="utf-8")
    if attach_desktop_image:
        flag.write_text("1", encoding="utf-8")
    else:
        flag.unlink(missing_ok=True)
    if not submit:
        draft_flag.write_text("1", encoding="utf-8")
    else:
        draft_flag.unlink(missing_ok=True)
    copied = _clipboard_set(body)
    if os.name != "nt":
        return {
            "ok": False,
            "error": "Companion send is only available on Windows",
            "copied": copied,
        }
    import time

    # AppLaunchers can still be starting when its window already exists.
    # A single post during that window is discarded, so keep posting until the file is taken.
    deadline = time.monotonic() + 8
    while time.monotonic() < deadline:
        hwnd = _companion_owner_hwnd()
        if hwnd:
            _post_ask_message(hwnd)
        time.sleep(0.2)
        if not path.exists():
            return {
                "ok": True,
                "copied": True,
                "message": (
                    "Sending to the AI companion"
                    if submit
                    else "Pasted to AI companion — type your question"
                ),
            }
    return {
        "ok": False,
        "error": failure_message,
        "copied": copied,
    }


def _post_ask_message(hwnd: int) -> bool:
    import ctypes

    user32 = _user32()
    user32.RegisterWindowMessageW.argtypes = [ctypes.c_wchar_p]
    user32.RegisterWindowMessageW.restype = ctypes.c_uint
    user32.PostMessageW.argtypes = [
        ctypes.c_void_p,
        ctypes.c_uint,
        ctypes.c_size_t,
        ctypes.c_ssize_t,
    ]
    user32.PostMessageW.restype = ctypes.c_int
    msg = user32.RegisterWindowMessageW(ASK_SEND_MESSAGE)
    return bool(msg and user32.PostMessageW(_win_ptr(hwnd), msg, 0, 0))


def _clipboard_get() -> str:
    if os.name != "nt":
        return ""
    import ctypes

    CF_UNICODETEXT = 13
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    if not user32.OpenClipboard(0):
        return ""
    try:
        handle = user32.GetClipboardData(CF_UNICODETEXT)
        if not handle:
            return ""
        data = kernel32.GlobalLock(handle)
        if not data:
            return ""
        try:
            return ctypes.wstring_at(data).strip()
        finally:
            kernel32.GlobalUnlock(handle)
    finally:
        user32.CloseClipboard()


def _normalize_clipboard_url(raw: str) -> str:
    text = (raw or "").strip()
    if _is_valid_http_url(text):
        return text
    m = re.search(r"\((https?://[^)\s]+)\)", text)
    if m and _is_valid_http_url(m.group(1)):
        return m.group(1).strip()
    for line in text.splitlines():
        line = line.strip()
        if _is_valid_http_url(line):
            return line
        m2 = re.search(r"\((https?://[^)\s]+)\)", line)
        if m2 and _is_valid_http_url(m2.group(1)):
            return m2.group(1).strip()
    return ""


def read_clipboard_url() -> dict[str, Any]:
    """Return http(s) URL from the OS clipboard (no Chrome / address-bar capture)."""
    url = _normalize_clipboard_url(_clipboard_get())
    if not url:
        return {
            "ok": False,
            "error": "Clipboard has no valid http(s) URL",
        }
    return {"ok": True, "url": url}


def study_link_clipboard_and_set(key: str) -> dict[str, Any]:
    captured = read_clipboard_url()
    if not captured.get("ok"):
        return captured
    url = str(captured.get("url") or "")
    saved = study_link_set(key, url)
    if not saved.get("ok"):
        return saved
    return {"ok": True, "url": url, "key": key}


_DETAILS_BLOCK_RE = re.compile(
    r"<details\b[^>]*>.*?</details>",
    re.IGNORECASE | re.DOTALL,
)
_PALACE_NUM_IN_SUMMARY_RE = re.compile(
    r"Memory Palace\s+(\d+)\s*:",
    re.IGNORECASE,
)


def filter_practice_md_before_palace(md: str, before_n: int) -> str:
    """Keep study MD header + Memory Palace sections with number < before_n."""
    if before_n <= 1:
        # Nothing prior — keep title/header only (strip all palace details).
        first = _DETAILS_BLOCK_RE.search(md)
        if first:
            return md[: first.start()].rstrip() + "\n"
        return md

    kept: list[str] = []
    pos = 0
    header_end = None
    for m in _DETAILS_BLOCK_RE.finditer(md):
        if header_end is None:
            header_end = m.start()
            kept.append(md[:header_end])
        block = m.group(0)
        num_m = _PALACE_NUM_IN_SUMMARY_RE.search(block)
        if num_m and int(num_m.group(1)) < before_n:
            kept.append(block)
        pos = m.end()
    if header_end is None:
        return md
    trailing = md[pos:].strip()
    body = "".join(kept).rstrip()
    if trailing and not _DETAILS_BLOCK_RE.search(trailing):
        # ignore leftover non-details noise after last block
        pass
    return body + "\n"


def _study_palaces(data: dict[str, Any], study_id: str) -> list[dict[str, str]]:
    palaces = [p for p in data.get("palaces", []) if p.get("study_id") == study_id]
    palaces.sort(key=lambda p: int(p.get("palace_number") or 0))
    return palaces


def _beasts_for_palace(data: dict[str, Any], palace_id: str) -> list[dict[str, str]]:
    blist = [b for b in data.get("beasts", []) if b.get("palace_id") == palace_id]
    blist.sort(key=lambda b: int(b.get("sort_order") or 0))
    return blist


def _atoms_for_beast(data: dict[str, Any], beast_id: str) -> list[dict[str, str]]:
    al = [a for a in data.get("atoms", []) if a.get("beast_id") == beast_id]
    al.sort(key=lambda a: int(a.get("sort_order") or 0))
    return al


def synthesize_bridge_tip(
    store: PalaceStore, study_id: str, before_n: int
) -> tuple[str, str]:
    """One settled palace before the reduction scope — peg continuity tip only."""
    data = store._load_tree()
    palaces = [
        p
        for p in _study_palaces(data, study_id)
        if int(p.get("palace_number") or 0) < before_n
    ]
    if not palaces:
        return (
            f"Bridge: none (reduction starts at palace {before_n}; no prior peg tip).\n",
            "",
        )
    p = palaces[-1]
    blist = _beasts_for_palace(data, p.get("id") or "")
    last_peg = ""
    beast_lines: list[str] = []
    for b in blist:
        peg = (b.get("peg_code") or "").strip()
        if peg:
            last_peg = peg
        beast_lines.append(
            f"  - [{peg or '?'}] {b.get('beast_name') or ''} · "
            f"{len(_atoms_for_beast(data, b.get('id') or ''))} atom(s)"
        )
    lines = [
        "Bridge palace (last settled before scope · do NOT re-emit in pack):",
        f"Memory Palace {p.get('palace_number')}: {p.get('title') or ''}",
        f"Character: {p.get('character_name') or '(none)'}",
        f"Last peg (continue after this): [{last_peg or '?'}]",
        f"Beasts ({len(blist)}):",
        *(beast_lines or ["  (none)"]),
    ]
    return "\n".join(lines) + "\n", last_peg


def synthesize_inscope_inventory(
    store: PalaceStore, study_id: str, lo: int, hi: int
) -> str:
    """Full atom inventory for the reduction working set (palace_number lo..hi)."""
    data = store._load_tree()
    palaces = [
        p
        for p in _study_palaces(data, study_id)
        if lo <= int(p.get("palace_number") or 0) <= hi
    ]
    lines = [
        f"Palace inventory (palaces {lo}–{hi}) — ids, concepts, keywords, and notes. "
        "Edit only what the instruction names; pull a later beast forward only when packing needs it:",
        "",
    ]
    if not palaces:
        lines.append("_No in-scope palaces found._")
        return "\n".join(lines) + "\n"
    for p in palaces:
        blist = _beasts_for_palace(data, p.get("id") or "")
        lines.append(
            f"## Memory Palace {p.get('palace_number')}: {p.get('title') or ''} "
            f"[{p.get('id')}]"
        )
        lines.append(f"Character: {p.get('character_name') or '(none)'}")
        for b in blist:
            peg = b.get("peg_code") or "?"
            lines.append(
                f"### [{peg}] {b.get('beast_name') or ''} · beast_id={b.get('id')}"
            )
            for a in _atoms_for_beast(data, b.get("id") or ""):
                lines.append(f"- Knowledge Atom id={a.get('id') or '?'}")
                lines.append(f"  Concept: {(a.get('concept') or '').strip() or '—'}")
                lines.append(f"  Keywords: {(a.get('keywords') or '').strip() or '—'}")
                lines.append(f"  Note: {(a.get('note') or '').strip() or '—'}")
                lines.append(f"  Character: {(a.get('character') or '').strip() or '(none)'}")
                lines.append(f"  Justification: {(a.get('justification') or '').strip() or '(none)'}")
        lines.append("")
    return "\n".join(lines)


def load_bestiary_slice(technique_dir: Path, after_code: str, limit: int = 40) -> str:
    """Compact bestiary window starting after the bridge peg (for re-pegging)."""
    path = technique_dir / "bestiary.json"
    if not path.is_file():
        return "(missing bestiary.json)\n"
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as e:
        return f"(invalid bestiary.json: {e})\n"
    items = payload.get("items") or []
    if not isinstance(items, list):
        return "(bestiary items missing)\n"
    start = 0
    code = (after_code or "").strip()
    if code:
        for i, it in enumerate(items):
            if str(it.get("code") or "").strip() == code:
                start = i + 1
                break
    window = items[start : start + max(1, limit)]
    lines = [
        f"Bestiary slice (continue after [{code or 'start'}] · {len(window)} entries):",
    ]
    for it in window:
        lines.append(f"- [{it.get('code')}] {it.get('name')} (order {it.get('order')})")
    if not window:
        lines.append("(no further bestiary entries)")
    return "\n".join(lines) + "\n"


def characters_used_for_range(
    store: PalaceStore, study_id: str, lo: int, hi: int, before_n: int
) -> str:
    data = store._load_tree()
    names: list[str] = []
    seen: set[str] = set()
    window_lo = max(1, min(lo, before_n) - 6)
    window_hi = max(hi, before_n) + 6
    for p in _study_palaces(data, study_id):
        n = int(p.get("palace_number") or 0)
        if window_lo <= n <= window_hi:
            legacy_name = (p.get("character_name") or "").strip()
            if legacy_name and legacy_name not in seen:
                seen.add(legacy_name)
                names.append(legacy_name)
            for b in _beasts_for_palace(data, p.get("id") or ""):
                for a in _atoms_for_beast(data, b.get("id") or ""):
                    char_name = (a.get("character") or "").strip()
                    if char_name and char_name not in seen:
                        seen.add(char_name)
                        names.append(char_name)
    if not names:
        return "Characters in ±6 palaces / in-scope: (none assigned)\n"
    return (
        "Characters in ±6 palaces / in-scope (names only):\n"
        + "\n".join(f"- {n}" for n in names)
        + "\n"
    )


def synthesize_prior_palace_inventory(
    store: PalaceStore, study_id: str, before_n: int
) -> str:
    """Legacy full prior list (kept for fallbacks). Prefer bridge tip + in-scope."""
    data = store._load_tree()
    lines = [f"# Prior palaces for {study_id} (palace_number < {before_n})", ""]
    palaces = [
        p
        for p in _study_palaces(data, study_id)
        if int(p.get("palace_number") or 0) < before_n
    ]
    if not palaces:
        lines.append("_No prior Memory Palaces._")
        return "\n".join(lines) + "\n"
    for p in palaces:
        blist = _beasts_for_palace(data, p.get("id") or "")
        lines.append(
            f"## Memory Palace {p.get('palace_number')}: {p.get('title') or ''}"
        )
        lines.append(f"Character: {p.get('character_name') or '(none)'}")
        for b in blist:
            peg = b.get("peg_code") or ""
            name = b.get("beast_name") or ""
            al = _atoms_for_beast(data, b.get("id") or "")
            lines.append(f"- [{peg}] {name} · {len(al)} atom(s)")
        lines.append("")
    return "\n".join(lines)


_GZIP_COMPRESSIBLE_PREFIXES = (
    "text/",
    "application/json",
    "application/javascript",
    "image/svg+xml",
)


class PalaceHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    disable_nagle_algorithm = True
    data_dir: Path
    output_dir: Path
    studies_root: Path
    scripts_root: Path
    _shared_store: PalaceStore | None = None
    _shared_store_key: tuple[str, str, str] | None = None
    _shared_store_lock = threading.Lock()
    _static_cache: dict[str, tuple[int, int, bytes, bytes | None, str]] = {}
    _static_cache_lock = threading.Lock()
    _chars_cache: tuple[int, int, list[dict[str, str]]] | None = None
    _chars_cache_lock = threading.Lock()
    # Drop stalled clients so worker threads cannot pile up forever.
    timeout = 60

    def log_message(self, format: str, *args: Any) -> None:
        sys.stderr.write("[palace_server] " + (format % args) + "\n")

    def handle_one_request(self) -> None:
        try:
            super().handle_one_request()
        except (ConnectionResetError, BrokenPipeError, TimeoutError, OSError) as e:
            sys.stderr.write(f"[palace_server] client connection dropped: {e}\n")
        except Exception:
            sys.stderr.write("[palace_server] request handler crashed:\n")
            traceback.print_exc(file=sys.stderr)

    def _cors(self) -> None:
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, DELETE, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")

    def _accepts_gzip(self) -> bool:
        enc = self.headers.get("Accept-Encoding") or ""
        return "gzip" in enc.lower()

    def _is_compressible(self, content_type: str) -> bool:
        ct = (content_type or "").lower()
        return ct.startswith(_GZIP_COMPRESSIBLE_PREFIXES)

    def _json(self, code: int, payload: dict[str, Any]) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self._bytes(code, body, "application/json; charset=utf-8")

    def _bytes(
        self,
        code: int,
        data: bytes,
        content_type: str,
        cache: str = "",
        *,
        etag: str = "",
        precompressed_gzip: bytes | None = None,
    ) -> None:
        if etag:
            inm = (self.headers.get("If-None-Match") or "").strip()
            if inm and (inm == etag or etag in [t.strip() for t in inm.split(",")]):
                self.send_response(304)
                self._cors()
                self.send_header("ETag", etag)
                if cache:
                    self.send_header("Cache-Control", cache)
                self.end_headers()
                return

        use_gzip = (
            len(data) >= 1024
            and self._is_compressible(content_type)
            and self._accepts_gzip()
        )
        out = data
        if use_gzip:
            out = (
                precompressed_gzip
                if precompressed_gzip is not None
                else gzip.compress(data, compresslevel=5)
            )

        self.send_response(code)
        self.send_header("Content-Type", content_type)
        self._cors()
        if cache:
            self.send_header("Cache-Control", cache)
        if etag:
            self.send_header("ETag", etag)
        if use_gzip:
            self.send_header("Content-Encoding", "gzip")
            self.send_header("Vary", "Accept-Encoding")
        self.send_header("Content-Length", str(len(out)))
        self.end_headers()
        self.wfile.write(out)

    def _serve_cached_file(
        self,
        file_path: Path,
        content_type: str,
        cache: str,
        *,
        transform_html_title: bool = False,
    ) -> bool:
        try:
            st = file_path.stat()
        except OSError:
            return False
        key = str(file_path)
        mtime_ns = st.st_mtime_ns
        size = st.st_size
        cls = type(self)
        entry = None
        with cls._static_cache_lock:
            cached = cls._static_cache.get(key)
            if cached is not None and cached[0] == mtime_ns and cached[1] == size:
                entry = cached
        if entry is None:
            try:
                raw = file_path.read_bytes()
            except OSError:
                return False
            if transform_html_title:
                html = raw.decode("utf-8", errors="replace")
                if "<title>Memory Palace</title>" not in html:
                    html = html.replace("<title>", "<title>Memory Palace — ", 1)
                    raw = html.encode("utf-8")
            gz = (
                gzip.compress(raw, compresslevel=5)
                if len(raw) >= 1024 and self._is_compressible(content_type)
                else None
            )
            etag = f'"{mtime_ns:x}-{size:x}"'
            entry = (mtime_ns, size, raw, gz, etag)
            # Cap static cache to text/JSON/CSS/HTML and small assets (< 4 MB) so gallery blobs don't bloat RAM.
            if len(raw) <= 4 * 1024 * 1024:
                with cls._static_cache_lock:
                    if len(cls._static_cache) > 256:
                        cls._static_cache.clear()
                    cls._static_cache[key] = entry
        _, _, raw_bytes, gz_bytes, etag_val = entry
        self._bytes(
            200,
            raw_bytes,
            content_type,
            cache,
            etag=etag_val,
            precompressed_gzip=gz_bytes,
        )
        return True

    def _read_json(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length", "0") or 0)
        raw = self.rfile.read(length) if length else b"{}"
        if not raw:
            return {}
        return json.loads(raw.decode("utf-8"))

    def _store(self) -> PalaceStore:
        cls = type(self)
        key = (
            str(self.data_dir),
            str(self.output_dir),
            str(self.studies_root),
        )
        store = cls._shared_store
        if store is not None and cls._shared_store_key == key:
            return store
        with cls._shared_store_lock:
            if cls._shared_store is None or cls._shared_store_key != key:
                cls._shared_store = PalaceStore(
                    self.data_dir,
                    self.output_dir,
                    self.studies_root,
                    defer_md_sync=True,
                )
                cls._shared_store_key = key
            return cls._shared_store

    def _characters_csv_path(self) -> Path:
        return self.data_dir / "pao_characters.csv"

    def _desktop_characters_csv_path(self) -> Path | None:
        user_home = Path.home()
        onedrive_desktop = user_home / "OneDrive" / "Desktop" / "pao_characters.csv"
        if onedrive_desktop.parent.is_dir():
            return onedrive_desktop
        plain_desktop = user_home / "Desktop" / "pao_characters.csv"
        if plain_desktop.parent.is_dir():
            return plain_desktop
        return None

    def _load_characters(self) -> list[dict[str, str]]:
        csv_file = self._characters_csv_path()
        try:
            st = csv_file.stat()
        except OSError:
            return []
        cls = type(self)
        with cls._chars_cache_lock:
            cached = cls._chars_cache
            if (
                cached is not None
                and cached[0] == st.st_mtime_ns
                and cached[1] == st.st_size
            ):
                return [dict(c) for c in cached[2]]
        items: list[dict[str, str]] = []
        try:
            with csv_file.open("r", encoding="utf-8-sig") as f:
                reader = csv.DictReader(f, delimiter=";")
                for row in reader:
                    if not row:
                        continue
                    name = (row.get("name") or "").strip()
                    if not name:
                        continue
                    items.append({
                        "category": (row.get("category") or "Outros").strip(),
                        "name": name,
                        "characteristics": (row.get("characteristics") or "").strip(),
                        "action": (row.get("action") or "").strip(),
                        "object": (row.get("object") or "").strip(),
                    })
            with cls._chars_cache_lock:
                cls._chars_cache = (st.st_mtime_ns, st.st_size, items)
        except Exception as e:
            sys.stderr.write(f"Error loading characters: {e}\n")
        return [dict(c) for c in items]

    def _save_characters(self, characters: list[dict[str, str]]) -> bool:
        csv_file = self._characters_csv_path()
        header = ["category", "name", "characteristics", "action", "object"]
        try:
            with csv_file.open("w", encoding="utf-8-sig", newline="") as f:
                writer = csv.DictWriter(f, fieldnames=header, delimiter=";")
                writer.writeheader()
                for c in characters:
                    writer.writerow({
                        "category": c.get("category", ""),
                        "name": c.get("name", ""),
                        "characteristics": c.get("characteristics", ""),
                        "action": c.get("action", ""),
                        "object": c.get("object", ""),
                    })
            with type(self)._chars_cache_lock:
                type(self)._chars_cache = None
            desk = self._desktop_characters_csv_path()
            if desk:
                try:
                    shutil.copy2(csv_file, desk)
                except Exception as de:
                    sys.stderr.write(f"Warning: could not sync characters to desktop: {de}\n")
            return True
        except Exception as e:
            sys.stderr.write(f"Error saving characters: {e}\n")
            return False

    def _upsert_character(self, payload: dict[str, Any]) -> dict[str, Any]:
        name = str(payload.get("name") or "").strip()
        if not name:
            return {"ok": False, "error": "name is required"}
        category = str(payload.get("category") or "Outros").strip()
        characteristics = str(payload.get("characteristics") or "").strip()
        action = str(payload.get("action") or "").strip()
        obj = str(payload.get("object") or "").strip()
        original_name = str(payload.get("original_name") or "").strip()

        characters = self._load_characters()
        found = False
        target_name = (original_name or name).lower()
        for c in characters:
            if c["name"].lower() == target_name:
                c["category"] = category
                c["name"] = name
                c["characteristics"] = characteristics
                c["action"] = action
                c["object"] = obj
                found = True
                break
        if not found:
            characters.append({
                "category": category,
                "name": name,
                "characteristics": characteristics,
                "action": action,
                "object": obj,
            })
        saved = self._save_characters(characters)
        if not saved:
            return {"ok": False, "error": "could not save characters CSV"}
        return {
            "ok": True,
            "character": {
                "category": category,
                "name": name,
                "characteristics": characteristics,
                "action": action,
                "object": obj,
            },
            "count": len(characters),
        }

    def _delete_character(self, name: str) -> dict[str, Any]:
        clean_name = (name or "").strip()
        if not clean_name:
            return {"ok": False, "error": "name is required"}
        characters = self._load_characters()
        initial_len = len(characters)
        characters = [c for c in characters if c["name"].lower() != clean_name.lower()]
        if len(characters) == initial_len:
            return {"ok": False, "error": f"character '{clean_name}' not found"}
        saved = self._save_characters(characters)
        if not saved:
            return {"ok": False, "error": "could not save characters CSV"}
        return {"ok": True, "deleted": clean_name, "count": len(characters)}

    def _reduction_context(self, parsed: urllib.parse.ParseResult) -> dict[str, Any]:
        from technique_renderer import default_technique_dir  # noqa: E402

        qs = urllib.parse.parse_qs(parsed.query)
        study_id = (qs.get("study_id") or [""])[0].strip()
        before_raw = (qs.get("before_palace_number") or [""])[0].strip()
        through_raw = (qs.get("through_palace_number") or [""])[0].strip()
        if not study_id:
            return {"ok": False, "error": "study_id required"}
        try:
            before_n = int(before_raw)
        except ValueError:
            return {"ok": False, "error": "before_palace_number must be an integer"}
        if before_n < 1:
            return {"ok": False, "error": "before_palace_number must be >= 1"}
        try:
            through_n = int(through_raw) if through_raw else before_n
        except ValueError:
            return {"ok": False, "error": "through_palace_number must be an integer"}
        if through_n < before_n:
            through_n = before_n

        technique_dir = default_technique_dir(Path(__file__).resolve().parent)
        if not technique_dir.is_dir():
            technique_dir = MNEMONICS_ROOT / "technique"

        store = self._store()
        bridge, last_peg = synthesize_bridge_tip(store, study_id, before_n)
        inscope = synthesize_inscope_inventory(store, study_id, before_n, through_n)

        # Enough pegs for survivors + smash compression headroom.
        data = store._load_tree()
        inscope_beast_n = 0
        for p in _study_palaces(data, study_id):
            n = int(p.get("palace_number") or 0)
            if before_n <= n <= through_n:
                inscope_beast_n += len(_beasts_for_palace(data, p.get("id") or ""))
        slice_n = max(24, inscope_beast_n + 12)
        bestiary = load_bestiary_slice(technique_dir, last_peg, slice_n)
        characters = characters_used_for_range(
            store, study_id, before_n, through_n, before_n
        )

        return {
            "ok": True,
            "lean": True,
            "study_id": study_id,
            "before_palace_number": before_n,
            "through_palace_number": through_n,
            "last_out_of_scope_peg": last_peg,
            "bridge": bridge,
            "inscope": inscope,
            "bestiary_slice": bestiary,
            "characters_used": characters,
            # Keep empty legacy keys so older clients don't crash if any linger.
            "readme": "",
            "characters": "",
            "bestiary": "",
            "study": "",
        }

    def do_OPTIONS(self) -> None:
        self.send_response(204)
        self._cors()
        self.send_header("Content-Length", "0")
        self.end_headers()

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = unquote(parsed.path)

        if path.rstrip("/") == "/health":
            self._json(
                200,
                {
                    "ok": True,
                    "service": "palace_server",
                    "port": DEFAULT_PORT,
                    "features": [
                        "state",
                        "crud",
                        "plans",
                        "notes",
                        "images",
                        "regen",
                        "quick-image",
                        "links",
                        "method",
                    ],
                },
            )
            return

        if path in ("/", "/index.html"):
            index = WEB_DIR / "index.html"
            if not self._serve_cached_file(
                index,
                "text/html; charset=utf-8",
                "no-cache",
                transform_html_title=True,
            ):
                self._json(500, {"ok": False, "error": "index.html missing"})
            return

        # Static assets next to the SPA (dashboard.css, /assets/…, etc.)
        if path.startswith("/") and ".." not in path and not path.startswith("/api"):
            rel = path.lstrip("/").replace("\\", "/")
            if rel and not rel.startswith("api/"):
                # Root files (dashboard.css) or nested under assets/
                if "/" not in rel or rel.startswith("assets/"):
                    asset = (WEB_DIR / rel).resolve()
                    try:
                        asset.relative_to(WEB_DIR.resolve())
                    except ValueError:
                        pass
                    else:
                        if asset.is_file():
                            ctype = "application/octet-stream"
                            suf = asset.suffix.lower()
                            if suf == ".css":
                                ctype = "text/css; charset=utf-8"
                            elif suf == ".js":
                                ctype = "application/javascript; charset=utf-8"
                            elif suf == ".html":
                                ctype = "text/html; charset=utf-8"
                            elif suf == ".svg":
                                ctype = "image/svg+xml"
                            elif suf == ".json":
                                ctype = "application/json; charset=utf-8"
                            elif suf == ".png":
                                ctype = "image/png"
                            elif suf in (".jpg", ".jpeg"):
                                ctype = "image/jpeg"
                            elif suf == ".webp":
                                ctype = "image/webp"
                            elif suf == ".gif":
                                ctype = "image/gif"
                            if rel in (
                                "assets/beast-thumb-manifest.json",
                                "assets/bestiary-thumb-map.json",
                            ) or suf in (".css", ".js", ".html"):
                                cache_header = "no-cache"
                            else:
                                cache_header = "public, max-age=3600"
                            if self._serve_cached_file(asset, ctype, cache_header):
                                return

        if path == "/api/bootstrap":
            raw_b, gz_b, etag_b = self._store().bootstrap_json_bundle()
            self._bytes(
                200,
                raw_b,
                "application/json; charset=utf-8",
                "no-cache",
                etag=etag_b,
                precompressed_gzip=gz_b,
            )
            return

        if path == "/api/version":
            self._json(200, self._store().data_version())
            return

        if path == "/api/entertainment":
            self._json(200, self._store().entertainment_payload())
            return

        if path == "/api/state":
            qs = urllib.parse.parse_qs(parsed.query)
            include = (qs.get("include") or [""])[0].strip().lower()
            raw_s, gz_s, etag_s = self._store().state_json_bundle(
                include_all=include == "all"
            )
            self._bytes(
                200,
                raw_s,
                "application/json; charset=utf-8",
                "no-cache",
                etag=etag_s,
                precompressed_gzip=gz_s,
            )
            return

        if path == "/api/characters":
            chars = self._load_characters()
            self._json(200, {"ok": True, "characters": chars, "count": len(chars)})
            return

        if path == "/api/collectibles":
            self._json(200, {"ok": True, "items": load_items(self.data_dir)})
            return

        if path == "/api/projects/view":
            qs = urllib.parse.parse_qs(parsed.query)
            study_id = (qs.get("study_id") or [""])[0].strip()
            if not study_id:
                self._json(400, {"ok": False, "error": "study_id required"})
                return
            self._json(200, build_projects_view(self.data_dir, study_id))
            return

        if path == "/api/projects/artifact/file":
            qs = urllib.parse.parse_qs(parsed.query)
            project_id = (qs.get("project_id") or [""])[0].strip()
            rel_path = (qs.get("rel_path") or [""])[0].strip()
            file_path, ctype, err = resolve_project_artifact_file(
                self.data_dir, project_id, rel_path
            )
            if not file_path:
                self._json(404, {"ok": False, "error": err or "not found"})
                return
            total = file_path.stat().st_size
            range_hdr = (self.headers.get("Range") or "").strip()
            if range_hdr.startswith("bytes="):
                spec = range_hdr[len("bytes=") :].split(",")[0].strip()
                if "-" in spec:
                    s_part, e_part = spec.split("-", 1)
                    try:
                        if s_part == "" and e_part != "":
                            suffix_len = int(e_part)
                            start = max(0, total - suffix_len)
                            end = total - 1
                        else:
                            start = int(s_part) if s_part else 0
                            end = int(e_part) if e_part else total - 1
                    except ValueError:
                        start, end = 0, total - 1
                    if start < 0 or start >= total or end < start:
                        self.send_response(416)
                        self.send_header("Content-Range", f"bytes */{total}")
                        self.send_header("Content-Length", "0")
                        self.end_headers()
                        return
                    end = min(end, total - 1)
                    chunk_len = end - start + 1
                    with file_path.open("rb") as fh:
                        fh.seek(start)
                        chunk = fh.read(chunk_len)
                    self.send_response(206)
                    self.send_header("Content-Type", ctype)
                    self.send_header("Content-Range", f"bytes {start}-{end}/{total}")
                    self.send_header("Accept-Ranges", "bytes")
                    self.send_header("Content-Length", str(len(chunk)))
                    self.send_header("Cache-Control", "no-cache")
                    self.end_headers()
                    self.wfile.write(chunk)
                    return
            data = file_path.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            self.send_header("Accept-Ranges", "bytes")
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "no-cache")
            self.end_headers()
            self.wfile.write(data)
            return

        if path == "/api/plans/view":
            from plan_csv import load_plan_tables, plan_row_to_payload  # noqa: E402
            from study_plan_parser import enrich_plan, slug_filename  # noqa: E402

            qs = urllib.parse.parse_qs(parsed.query)
            study_id = (qs.get("study_id") or [""])[0].strip()
            if not study_id:
                self._json(400, {"ok": False, "error": "study_id required"})
                return
            store = self._store()
            data = store._load_tree()
            study = next(
                (s for s in data.get("studies", []) if s.get("id") == study_id),
                None,
            )
            if not study:
                self._json(404, {"ok": False, "error": "study not found"})
                return
            plan = next(
                (
                    p
                    for p in data.get("plans", [])
                    if p.get("study_id") == study_id and p.get("active", "1") != "0"
                ),
                None,
            )
            if not plan:
                plan = next(
                    (p for p in data.get("plans", []) if p.get("study_id") == study_id),
                    None,
                )
            if not plan:
                meta = store.state().get("meta", {})
                self._json(
                    200,
                    {
                        "ok": True,
                        "study_id": study_id,
                        "plan": None,
                        "github_url": meta.get("plans_github", ""),
                    },
                )
                return
            slug = slug_filename(study.get("notes_rel_path") or study_id)
            payload = enrich_plan(
                plan_row_to_payload(
                    plan,
                    data.get("plan_items", []),
                    data.get("plan_resources", []),
                    slug,
                )
            )
            self._json(
                200,
                {
                    "ok": True,
                    "study_id": study_id,
                    "plan": payload,
                    "github_url": "https://github.com/duducm2/scripts/tree/main/mnemonics/output/plans",
                },
            )
            return

        if path == "/api/glossary":
            self._json(200, {"ok": True, "items": GLOSSARY})
            return

        if path == "/api/reduction/prompt":
            from technique_renderer import default_technique_dir  # noqa: E402

            technique_dir = default_technique_dir(Path(__file__).resolve().parent)
            if not technique_dir.is_dir():
                technique_dir = MNEMONICS_ROOT / "technique"
            prompt_path = technique_dir / "prompts" / "story-reduction-prompt.txt"
            if not prompt_path.is_file():
                self._json(
                    404, {"ok": False, "error": "story-reduction-prompt.txt not found"}
                )
                return
            self._json(
                200,
                {"ok": True, "text": prompt_path.read_text(encoding="utf-8")},
            )
            return

        if path == "/api/image-compose/bundle":
            from technique_renderer import default_technique_dir  # noqa: E402

            technique_dir = default_technique_dir(Path(__file__).resolve().parent)
            if not technique_dir.is_dir():
                technique_dir = MNEMONICS_ROOT / "technique"
            preserve_path = (
                technique_dir / "prompts" / "image-background-preservation-prompt.txt"
            )
            readme_path = technique_dir / "README.md"
            if not preserve_path.is_file():
                self._json(
                    404,
                    {
                        "ok": False,
                        "error": "image-background-preservation-prompt.txt not found",
                    },
                )
                return
            if not readme_path.is_file():
                self._json(404, {"ok": False, "error": "technique README.md not found"})
                return
            self._json(
                200,
                {
                    "ok": True,
                    "preserve_prompt": preserve_path.read_text(encoding="utf-8"),
                    "readme": readme_path.read_text(encoding="utf-8"),
                },
            )
            return

        if path == "/api/reduction/context":
            self._json(200, self._reduction_context(parsed))
            return

        if path == "/api/method":
            from technique_renderer import (  # noqa: E402
                build_method_panel,
                default_technique_dir,
            )

            technique_dir = default_technique_dir(Path(__file__).resolve().parent)
            if not technique_dir.is_dir():
                technique_dir = MNEMONICS_ROOT / "technique"
            html_body, canon = build_method_panel(technique_dir)
            self._json(
                200,
                {
                    "ok": True,
                    "html": html_body,
                    "canon": canon,
                    "technique_dir": str(technique_dir),
                },
            )
            return

        if path.startswith("/media/"):
            rel = path[len("/media/") :]
            # serve practice images from output/
            file_path = (self.output_dir / rel.replace("\\", "/")).resolve()
            root = self.output_dir.resolve()
            try:
                file_path.relative_to(root)
            except ValueError:
                self._json(403, {"ok": False, "error": "forbidden"})
                return
            if not file_path.is_file():
                self._json(404, {"ok": False, "error": "not found"})
                return
            data = file_path.read_bytes()
            ctype = "application/octet-stream"
            suf = file_path.suffix.lower()
            if suf in {".png"}:
                ctype = "image/png"
            elif suf in {".jpg", ".jpeg"}:
                ctype = "image/jpeg"
            elif suf == ".webp":
                ctype = "image/webp"
            elif suf == ".gif":
                ctype = "image/gif"
            elif suf == ".md":
                ctype = "text/markdown; charset=utf-8"
            self._bytes(200, data, ctype)
            return

        if path.startswith("/api/links/"):
            kind = path.split("/")[-1]
            key = LINK_KEYS.get(kind)
            if not key:
                self._json(404, {"ok": False, "error": "unknown link kind"})
                return
            self._json(200, study_link_get(key))
            return

        self._json(404, {"ok": False, "error": "not found"})

    def do_DELETE(self) -> None:
        parsed = urlparse(self.path)
        path = unquote(parsed.path)
        if path.startswith("/api/characters"):
            parts = [p for p in path.split("/") if p]
            name = ""
            if len(parts) >= 3:
                name = parts[2]
            else:
                qs = urllib.parse.parse_qs(parsed.query)
                name = (qs.get("name") or [""])[0]
            result = self._delete_character(name)
            self._json(200 if result.get("ok") else 400, result)
            return

        store = self._store()
        try:
            parts = [p for p in path.split("/") if p]
            # /api/{entity}/{id}
            if len(parts) == 3 and parts[0] == "api":
                entity, eid = parts[1], parts[2]
                self._json(200, store.delete(entity, eid))
                return
            self._json(404, {"ok": False, "error": "not found"})
        except Exception as e:
            self._json(
                500,
                {"ok": False, "error": str(e), "trace": traceback.format_exc()[-800:]},
            )

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        path = unquote(parsed.path).rstrip("/")
        if path == "/api/projects/artifact/upload":
            qs = urllib.parse.parse_qs(parsed.query)
            project_id = (qs.get("project_id") or [""])[0].strip()
            step_id = (qs.get("step_id") or [""])[0].strip()
            raw_idx = (qs.get("action_index") or [""])[0].strip()
            filename = (qs.get("filename") or [""])[0].strip()
            try:
                action_index = int(raw_idx)
            except ValueError:
                self._json(
                    400, {"ok": False, "error": "action_index must be an integer"}
                )
                return
            try:
                length = int(self.headers.get("Content-Length", "0") or 0)
            except ValueError:
                length = 0
            if length <= 0:
                self._json(400, {"ok": False, "error": "empty upload body"})
                return
            if length > MAX_ARTIFACT_BYTES:
                self._json(
                    413,
                    {
                        "ok": False,
                        "error": f"file exceeds {MAX_ARTIFACT_BYTES // (1024 * 1024)} MB limit",
                    },
                )
                return
            chunks: list[bytes] = []
            remaining = length
            while remaining > 0:
                piece = self.rfile.read(min(remaining, 1024 * 1024))
                if not piece:
                    break
                chunks.append(piece)
                remaining -= len(piece)
            raw_bytes = b"".join(chunks)
            result = save_project_artifact(
                self.data_dir, project_id, step_id, action_index, filename, raw_bytes
            )
            self._json(200 if result.get("ok") else 400, result)
            return

        try:
            payload = self._read_json()
        except json.JSONDecodeError:
            self._json(400, {"ok": False, "error": "invalid JSON"})
            return

        try:
            if path == "/api/characters":
                if str(payload.get("action_type") or "").lower() == "delete":
                    result = self._delete_character(str(payload.get("name") or ""))
                else:
                    result = self._upsert_character(payload)
                self._json(200 if result.get("ok") else 400, result)
                return

            if path == "/api/open":
                self._json(200, open_user_target(str(payload.get("target") or "")))
                return

            if path == "/api/ask/send":
                result = send_ask_prompt(
                    str(payload.get("text") or ""),
                    attach_desktop_image=bool(payload.get("attachDesktopImage")),
                    submit=bool(payload.get("submit", True)),
                )
                self._json(200 if result.get("ok") else 400, result)
                return

            if path == "/api/regen":
                self._json(200, self._store().regen_all())
                return

            if path == "/api/reload":
                self._store().invalidate_cache()
                self._json(200, {"ok": True, "message": "cache invalidated"})
                return

            if path == "/api/collectibles/prompt":
                result = prepare_prompt(
                    self.data_dir, str(payload.get("palace_id") or "")
                )
                prompt = str(result.pop("prompt", "") or "")
                if result.get("ok") and prompt:
                    sent = send_ask_prompt(
                        prompt,
                        failure_message="Reload AppLaunchers, then find the relic again",
                    )
                    result["copied"] = bool(sent.get("copied"))
                    if sent.get("ok"):
                        result["queued"] = True
                        result["gemini_open"] = True
                        result["message"] = "Sending the relic prompt"
                    else:
                        result["ok"] = False
                        result["error"] = (
                            sent.get("error") or "Could not send the relic prompt"
                        )
                self._json(200 if result.get("ok") else 400, result)
                return

            if path == "/api/collectibles/equip":
                result = set_equipped(
                    self.data_dir,
                    str(payload.get("id") or ""),
                    bool(payload.get("equipped")),
                )
                self._json(200 if result.get("ok") else 400, result)
                return

            if path == "/api/collectibles/save":
                result = persist_item(self.data_dir, str(payload.get("id") or ""))
                self._json(200 if result.get("ok") else 400, result)
                return

            if path == "/api/collectibles/remove":
                result = remove_item(self.data_dir, str(payload.get("id") or ""))
                self._json(200 if result.get("ok") else 400, result)
                return

            if path == "/api/projects/step":
                result = set_step_done(
                    self.data_dir,
                    str(payload.get("project_id") or ""),
                    str(payload.get("step_id") or ""),
                    bool(payload.get("done")),
                )
                self._json(200 if result.get("ok") else 400, result)
                return

            if path == "/api/projects/action":
                raw_idx = payload.get("action_index")
                if isinstance(raw_idx, bool) or not isinstance(raw_idx, int):
                    try:
                        action_index = int(str(raw_idx))
                    except (TypeError, ValueError):
                        self._json(
                            400,
                            {"ok": False, "error": "action_index must be an integer"},
                        )
                        return
                else:
                    action_index = raw_idx
                result = set_action_done(
                    self.data_dir,
                    str(payload.get("project_id") or ""),
                    str(payload.get("step_id") or ""),
                    action_index,
                    bool(payload.get("done")),
                )
                self._json(200 if result.get("ok") else 400, result)
                return

            if path == "/api/projects/artifact/delete":
                raw_idx = payload.get("action_index")
                if isinstance(raw_idx, bool) or not isinstance(raw_idx, int):
                    try:
                        action_index = int(str(raw_idx))
                    except (TypeError, ValueError):
                        self._json(
                            400,
                            {"ok": False, "error": "action_index must be an integer"},
                        )
                        return
                else:
                    action_index = raw_idx
                result = delete_project_artifact(
                    self.data_dir,
                    str(payload.get("project_id") or ""),
                    str(payload.get("step_id") or ""),
                    action_index,
                    str(payload.get("artifact_id") or ""),
                    delete_file=bool(payload.get("delete_file", True)),
                )
                self._json(200 if result.get("ok") else 400, result)
                return

            if path == "/api/projects/repo":
                result = set_project_repo_path(
                    self.data_dir,
                    str(payload.get("project_id") or ""),
                    str(payload.get("repo_path") or ""),
                )
                self._json(200 if result.get("ok") else 400, result)
                return

            if path == "/api/quick-image":
                desk = payload.get("desktop")
                desktop = Path(desk) if desk else None
                self._json(
                    200,
                    self._store().quick_image(
                        str(payload.get("palace_id") or ""), desktop
                    ),
                )
                return

            if path in ("/api/plans/save", "/save"):
                store = self._store()
                result = save_payload(
                    payload,
                    self.data_dir,
                    self.studies_root,
                    self.output_dir,
                    skip_md_sync=True,
                )
                if result.get("ok"):
                    store.invalidate_cache()
                    sid = str(payload.get("study_id") or "").strip()
                    if sid:
                        store.schedule_sync_plans(sid)
                    elif isinstance(payload.get("plans"), dict):
                        for k in payload["plans"]:
                            store.schedule_sync_plans(str(k))
                self._json(200 if result.get("ok") else 400, result)
                return

            if path in ("/api/palace/notes", "/palace/notes"):
                store = self._store()
                result = save_notes(
                    str(payload.get("palace_id") or ""),
                    str(
                        payload.get("notes") if payload.get("notes") is not None else ""
                    ),
                    self.data_dir,
                    self.output_dir,
                    self.studies_root,
                    skip_md_sync=True,
                )
                if result.get("ok"):
                    store.invalidate_cache()
                    store.schedule_sync_practice(str(result.get("study_id") or ""))
                self._json(200 if result.get("ok") else 400, result)
                return

            if path in ("/api/palace/name", "/palace/name"):
                store = self._store()
                result = save_mnemonic_name(
                    str(payload.get("palace_id") or ""),
                    str(
                        payload.get("mnemonic_name")
                        if payload.get("mnemonic_name") is not None
                        else ""
                    ),
                    self.data_dir,
                    self.output_dir,
                    self.studies_root,
                    skip_md_sync=True,
                )
                if result.get("ok"):
                    store.invalidate_cache()
                    store.schedule_sync_practice(str(result.get("study_id") or ""))
                self._json(200 if result.get("ok") else 400, result)
                return

            if path in ("/api/palace/images", "/palace/images"):
                store = self._store()
                result = save_images(
                    payload,
                    self.data_dir,
                    self.output_dir,
                    self.studies_root,
                    skip_md_sync=True,
                )
                if result.get("ok"):
                    store.invalidate_cache()
                    store.schedule_sync_practice(str(result.get("study_id") or ""))
                self._json(200 if result.get("ok") else 400, result)
                return

            if path in ("/api/study/images", "/study/images"):
                store = self._store()
                result = save_study_images(
                    payload, self.data_dir, self.output_dir, self.studies_root
                )
                if result.get("ok"):
                    store.invalidate_cache()
                self._json(200 if result.get("ok") else 400, result)
                return

            if path.startswith("/api/links/"):
                kind = path.split("/")[-1]
                key = LINK_KEYS.get(kind)
                if not key:
                    self._json(404, {"ok": False, "error": "unknown link kind"})
                    return
                action = str(payload.get("action") or "set").lower()
                if action == "open":
                    # Prefer URL already fetched by the SPA (avoids a second Apps Script round-trip).
                    url = str(payload.get("url") or "").strip()
                    got: dict[str, Any] = {"ok": True, "key": key}
                    if not url:
                        got = study_link_get(key)
                        url = str(got.get("url") or "")
                    if not url:
                        self._json(400, {"ok": False, "error": "no url stored", **got})
                        return
                    opened = open_url_in_chrome(url, new_window=True)
                    self._json(
                        200 if opened.get("ok") else 400,
                        {**got, "url": url, **opened},
                    )
                    return
                if action in ("capture", "clipboard"):
                    result = study_link_clipboard_and_set(key)
                    self._json(200 if result.get("ok") else 400, result)
                    return
                link_url = str(payload.get("url") or "").strip()
                if not link_url:
                    self._json(400, {"ok": False, "error": "url required"})
                    return
                self._json(200, study_link_set(key, link_url))
                return

            # /api/{entity} upsert
            parts = [p for p in path.split("/") if p]
            if len(parts) == 2 and parts[0] == "api":
                entity = parts[1]
                result = self._store().upsert(entity, payload)
                self._json(200 if result.get("ok") else 400, result)
                return

            self._json(404, {"ok": False, "error": "not found"})
        except Exception as e:
            self._json(
                500,
                {
                    "ok": False,
                    "error": str(e),
                    "trace": traceback.format_exc()[-800:],
                },
            )


def _install_resident_debug(handler_cls: type, name: str) -> None:
    infra = Path(__file__).resolve().parents[2] / "infra" / "python"
    if str(infra) not in sys.path:
        sys.path.insert(0, str(infra))
    from resident_debug import install

    install(handler_cls, name)


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Memory Palace web server")
    p.add_argument("--data-dir", type=Path, required=True)
    p.add_argument("--output-dir", type=Path, default=None)
    p.add_argument("--studies-root", type=Path, default=None)
    p.add_argument("--scripts-root", type=Path, default=None)
    p.add_argument("--host", default="127.0.0.1")
    p.add_argument("--port", type=int, default=DEFAULT_PORT)
    args = p.parse_args(argv)

    data_dir = args.data_dir.resolve()
    output_dir = (
        args.output_dir.resolve()
        if args.output_dir
        else (data_dir.parent / "output").resolve()
    )
    studies_root = (
        args.studies_root.resolve() if args.studies_root else default_studies_root()
    )
    scripts_root = (
        args.scripts_root.resolve()
        if args.scripts_root
        else Path(__file__).resolve().parents[2]
    )

    class Handler(PalaceHandler):
        pass

    Handler.data_dir = data_dir
    Handler.output_dir = output_dir
    Handler.studies_root = studies_root
    Handler.scripts_root = scripts_root
    shared_store = PalaceStore(
        data_dir, output_dir, studies_root, defer_md_sync=True
    )
    Handler._shared_store = shared_store
    Handler._shared_store_key = (str(data_dir), str(output_dir), str(studies_root))
    atexit.register(shared_store.flush_deferred_sync)
    _install_resident_debug(Handler, "palace")

    # Pre-warm CSV cache + precompressed /api/state gzip bundle in background so first open is <2ms.
    threading.Thread(
        target=lambda: shared_store.state_json_bundle(False),
        name="palace-cache-warmup",
        daemon=True,
    ).start()

    class PalaceHTTPServer(ThreadingHTTPServer):
        allow_reuse_address = True
        daemon_threads = True

        def handle_error(self, request: Any, client_address: Any) -> None:
            sys.stderr.write(f"[palace_server] handle_error {client_address}:\n")
            traceback.print_exc(file=sys.stderr)

    server = PalaceHTTPServer((args.host, args.port), Handler)
    pid_path = data_dir / "palace_server.pid"
    try:
        pid_path.write_text(str(os.getpid()), encoding="utf-8")
    except OSError as e:
        sys.stderr.write(f"[palace_server] could not write pid file: {e}\n")

    def _clear_pid() -> None:
        try:
            if pid_path.is_file() and pid_path.read_text(
                encoding="utf-8"
            ).strip() == str(os.getpid()):
                pid_path.unlink(missing_ok=True)
        except OSError:
            pass

    atexit.register(_clear_pid)

    sys.stderr.write(
        f"[palace_server] listening on http://{args.host}:{args.port} "
        f"pid={os.getpid()} data={data_dir}\n"
    )
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        try:
            server.server_close()
        except OSError:
            pass
        _clear_pid()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
