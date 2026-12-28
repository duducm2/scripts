"""Static & compiler invariants across AutoHotkey v2 scripts for zero-regression safety."""

from __future__ import annotations

import os
import re
import subprocess
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parents[3]

ENTRY_SCRIPTS = [
    "Act.ahk",
    "Shift keys.ahk",
    "Utils.ahk",
    "WindowManagement.ahk",
    "AppLaunchers.ahk",
    "Gemini.ahk",
    "Outlook.ahk",
    "Microsoft Teams.ahk",
    "Spotify.ahk",
    "mousemaster.ahk",
    r"Utils\web_servers_warmup.ahk",
]


def _find_ahk_v2_exe() -> Path | None:
    local_app = os.environ.get("LOCALAPPDATA", "")
    prog_files = os.environ.get("ProgramFiles", r"C:\Program Files")
    candidates = [
        Path(local_app) / "Programs" / "AutoHotkey" / "v2" / "AutoHotkey64.exe",
        Path(prog_files) / "AutoHotkey" / "v2" / "AutoHotkey64.exe",
    ]
    for c in candidates:
        if c.is_file():
            return c
    return None


def test_all_entry_ahk_scripts_pass_compiler_validate():
    ahk = _find_ahk_v2_exe()
    if ahk is None:
        pytest.skip("AutoHotkey v2 executable not installed on this host")

    failures: list[str] = []
    for rel in ENTRY_SCRIPTS:
        script = REPO_ROOT / rel
        assert script.is_file(), f"Missing entry script: {rel}"
        proc = subprocess.run(
            [str(ahk), "/ErrorStdOut", "/Validate", str(script)],
            cwd=str(REPO_ROOT),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=20,
        )
        if proc.returncode != 0:
            detail = (proc.stdout or "") + (proc.stderr or "")
            failures.append(f"{rel} (exit {proc.returncode}): {detail.strip()}")

    assert not failures, "AHK /Validate failures:\n" + "\n".join(failures)


def test_all_eff_flags_used_in_ahk_are_declared_in_efficiency_flags():
    flags_file = REPO_ROOT / "Utils" / "efficiency_flags.ahk"
    assert flags_file.is_file(), "Utils/efficiency_flags.ahk must exist"
    flags_text = flags_file.read_text(encoding="utf-8", errors="replace")
    declared = set(re.findall(r"\bglobal\s+(EFF_[A-Z0-9_]+)\s*:=", flags_text))
    assert declared, "Expected at least one EFF_* flag in Utils/efficiency_flags.ahk"

    used: set[str] = set()
    for ahk in REPO_ROOT.rglob("*.ahk"):
        parts_lower = {p.lower() for p in ahk.parts}
        if "vendor" in parts_lower or "scratch" in parts_lower:
            continue
        txt = ahk.read_text(encoding="utf-8", errors="replace")
        for m in re.findall(r"\bEFF_[A-Z0-9_]+\b", txt):
            used.add(m)

    undeclared = sorted(used - declared)
    assert not undeclared, f"Undeclared EFF_* flags referenced in AHK files: {undeclared}"


def test_utils_submodules_do_not_leave_dangling_hotif_context():
    """Every #HotIf <predicate> inside Utils/*.ahk must close with a bare #HotIf in the same file."""
    leaking: list[str] = []
    for ahk in sorted((REPO_ROOT / "Utils").glob("*.ahk")):
        in_hotif = False
        for raw_line in ahk.read_text(encoding="utf-8", errors="replace").splitlines():
            line = raw_line.strip()
            if not line or line.startswith(";"):
                continue
            if re.match(r"^#HotIf\b", line, flags=re.IGNORECASE):
                rest = re.sub(r"^#HotIf\b", "", line, flags=re.IGNORECASE).strip()
                # Strip inline comment
                rest = re.sub(r"\s+;.*$", "", rest).strip()
                in_hotif = bool(rest)
        if in_hotif:
            leaking.append(ahk.name)

    assert not leaking, f"Utils modules leaving open #HotIf context at EOF: {leaking}"


def test_yesno_msgbox_calls_use_msgbox_yesno_helper():
    """All Yes/No MsgBox calls must go through MsgBoxYesNo() to guarantee English &Yes/&No buttons."""
    violations: list[str] = []
    yesno_flag_re = re.compile(r"\b(?:YesNoCancel|YesNo|YNC|YN|Y/N/C|Y/N)\b", re.IGNORECASE)
    yesno_cmp_re = re.compile(r'(?:=|!=|==)\s*["\'](?:Yes|No)["\']', re.IGNORECASE)
    msgopts_yesno_re = re.compile(r"\bmsgOpts\s*:=\s*[\"'][^\"']*\bYesNo", re.IGNORECASE)

    for ahk in sorted(REPO_ROOT.rglob("*.ahk")):
        parts_lower = {p.lower() for p in ahk.parts}
        if "vendor" in parts_lower or "scratch" in parts_lower:
            continue
        rel = ahk.relative_to(REPO_ROOT).as_posix()
        if rel == "Utils/confirm_yes_no.ahk":
            continue

        raw_lines = ahk.read_text(encoding="utf-8", errors="replace").splitlines()
        cleaned_lines = [
            "" if line.lstrip().startswith(";") else line for line in raw_lines
        ]
        cleaned_text = "\n".join(cleaned_lines)
        has_msgopts_yesno = bool(msgopts_yesno_re.search(cleaned_text))

        for m in re.finditer(r"(?<!\w)MsgBox\b", cleaned_text, flags=re.IGNORECASE):
            start = m.start()
            lineno = cleaned_text.count("\n", 0, start) + 1
            # Extract full call statement up to matching ')' for parenthesized calls, else current line.
            after = cleaned_text[m.end():]
            if after.startswith("("):
                depth = 0
                end_offset = len(after)
                in_str = None
                for i, ch in enumerate(after):
                    if in_str:
                        if ch == in_str:
                            in_str = None
                        continue
                    if ch in ('"', "'"):
                        in_str = ch
                    elif ch == "(":
                        depth += 1
                    elif ch == ")":
                        depth -= 1
                        if depth == 0:
                            end_offset = i + 1
                            break
                line_end = cleaned_text.find("\n", m.end() + end_offset)
                if line_end == -1:
                    line_end = len(cleaned_text)
                stmt = cleaned_text[start:line_end]
            else:
                line_end = cleaned_text.find("\n", start)
                if line_end == -1:
                    line_end = len(cleaned_text)
                stmt = cleaned_text[start:line_end]

            is_yesno = bool(yesno_flag_re.search(stmt) or yesno_cmp_re.search(stmt))
            if not is_yesno and has_msgopts_yesno and re.search(r"\bmsgOpts\b", stmt):
                is_yesno = True
            if is_yesno:
                preview = " ".join(stmt.split())[:140]
                violations.append(f"{rel}:{lineno}: {preview}")

    assert not violations, (
        "Raw Yes/No MsgBox() calls found (use MsgBoxYesNo() instead):\n" + "\n".join(violations)
    )
