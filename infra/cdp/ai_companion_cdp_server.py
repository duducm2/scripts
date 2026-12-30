"""
Persistent localhost CDP bridge for AI Companions (Consumer Gemini + Gemini Enterprise).
Runs on 127.0.0.1:8768, keeps a warm Playwright CDP connection to Chrome on 127.0.0.1:9222,
and executes all companion actions in the background without stealing OS focus, mouse, or clipboard.
"""

from __future__ import annotations

import ctypes
from http.server import BaseHTTPRequestHandler, HTTPServer, ThreadingHTTPServer
import json
import os
from pathlib import Path
import queue
import re
import shutil
import struct
import subprocess
import sys
import threading
import time
import unicodedata
import urllib.request
import weakref
import winreg

from playwright.sync_api import sync_playwright

HOST = "127.0.0.1"
PORT = 8768
CDP_URL = "http://127.0.0.1:9222"
CONSUMER_URL = "https://gemini.google.com/app"
ENTERPRISE_URL = "https://vertexaisearch.cloud.google.com/u/1/eu/home/cid/bcb383f1-26d8-41fd-9a55-623f7e93de92?pli=1"

COMPOSER_SEL = (
    '#agent-search-prosemirror-editor .ProseMirror[contenteditable="true"], '
    '#agent-search-prosemirror-editor [contenteditable="true"], '
    '.ProseMirror[contenteditable="true"], '
    'div.ql-editor[contenteditable="true"], '
    'rich-textarea [contenteditable="true"], '
    '[role="textbox"][contenteditable="true"], '
    "textarea[aria-label], "
    "textarea"
)

TAB_TRACKER_INIT_JS = """
(() => {
    if (!window.__agyLastActiveAt) {
        window.__agyLastActiveAt = (document.visibilityState === 'visible') ? Date.now() : 0;
    }
    if (window.__agyTabTrackerInstalled) return;
    window.__agyTabTrackerInstalled = true;
    const bump = () => { window.__agyLastActiveAt = Date.now(); };
    document.addEventListener('visibilitychange', () => {
        if (document.visibilityState === 'visible') bump();
    }, true);
    window.addEventListener('focus', bump, true);
    document.addEventListener('pointerdown', bump, true);
    document.addEventListener('keydown', bump, true);
})();
"""

CONSUMER_FULL_WIDTH_CSS = """
:root,
chat-window,
chat-window-content,
.enable-luminous-content-width-update {
    --bard-chat-window-content-width-default: 100% !important;
    --bard-chat-window-max-width-default: 100% !important;
}
.conversation-container:not(#_#_):not(.side-by-side) {
    max-width: none !important;
    width: 100% !important;
    padding-inline: clamp(12px, 2vw, 24px) !important;
    box-sizing: border-box !important;
}
.conversation-container.side-by-side:not(#_#_) {
    max-width: none !important;
    width: 100% !important;
    padding-inline: clamp(10px, 1.5vw, 20px) !important;
    box-sizing: border-box !important;
}
user-query:not(#_#_),
model-response:not(#_#_),
.response-container:not(#_#_),
.response-container-header:not(#_#_),
.response-container-footer:not(#_#_),
.response-footer:not(#_#_),
model-response-disclaimers:not(#_#_),
model-thoughts:not(#_#_),
.thoughts-container:not(#_#_),
.thoughts-header:not(#_#_),
.thoughts-content:not(#_#_),
.bot-name:not(#_#_),
user-notice:not(#_#_),
.chat-gems-deprecation-banner:not(#_#_),
.turn-navigation-skeleton-inner:not(#_#_) {
    max-width: none !important;
    width: 100% !important;
    margin-inline: 0 !important;
    box-sizing: border-box !important;
}
.md-content > :not(#_#_):not(.hero-overlay-container):not(img):not(svg):not(video),
.markdown > :not(#_#_):not(.hero-overlay-container):not(img):not(svg):not(video) {
    max-width: none !important;
    width: 100% !important;
    margin-inline: 0 !important;
    box-sizing: border-box !important;
}
.table-block:not(#_#_),
.table-block.new-table-style:not(#_#_),
.table-block .table-content-wrapper:not(#_#_) {
    max-width: none !important;
    width: 100% !important;
    margin-inline: 0 !important;
}
.table-block .table-content:not(#_#_) {
    max-width: none !important;
    width: 100% !important;
    padding-inline: 0 !important;
    margin-inline: 0 !important;
    overflow-x: auto !important;
    box-sizing: border-box !important;
}
.table-block table:not(#_#_),
.table-block.new-table-style table:not(#_#_) {
    max-width: none !important;
    min-width: 100% !important;
    width: 100% !important;
    margin-inline: 0 !important;
}
.table-block th:not(#_#_),
.table-block td:not(#_#_) {
    max-width: none !important;
}
code-block:not(#_#_),
.code-block:not(#_#_),
.markdown pre:not(#_#_) {
    max-width: none !important;
    width: 100% !important;
    margin-inline: 0 !important;
    box-sizing: border-box !important;
}
input-container .input-area-container:not(#_#_),
.lm-input-redesign .input-area-container:not(#_#_),
.initial-input-area-container:not(#_#_),
prompt-flow-bar:not(#_#_),
.in-conv-flow-bar:not(#_#_),
condensed-tos-disclaimer:not(#_#_),
resque-banner:not(#_#_),
.zero-state-container:not(#_#_) {
    max-width: calc(100% - clamp(24px, 4vw, 48px)) !important;
    width: 100% !important;
    box-sizing: border-box !important;
}
infinite-scroller.chat-history:not(#_#_) {
    overflow-x: hidden !important;
}
"""

ENTERPRISE_LIGHT_CSS = """
#main-panel:not(#_#_),
.ucs-standalone-container:not(#_#_) {
    max-width: none !important;
    box-sizing: border-box !important;
}
main:not(#_#_),
[role="main"]:not(#_#_),
.chat-mode-scroller:not(#_#_),
.tile-content:not(#_#_),
.turn:not(#_#_),
.summary-container:not(#_#_),
.omnibar:not(#_#_),
.prosemirror-editor:not(#_#_),
ucs-conversation:not(#_#_),
ucs-summary:not(#_#_),
ucs-markdown:not(#_#_),
ucs-response-markdown:not(#_#_),
ucs-search-bar:not(#_#_),
#agent-search-prosemirror-editor:not(#_#_),
.conversation-container:not(#_#_),
.chat-container:not(#_#_),
.response-container:not(#_#_) {
    max-width: none !important;
    width: 100% !important;
    box-sizing: border-box !important;
}
"""

ENTERPRISE_SHADOW_CSS = """
:host {
    max-width: none !important;
}
.ucs-standalone-container,
#main-panel {
    max-width: none !important;
    box-sizing: border-box !important;
}
main,
[role="main"] {
    max-width: none !important;
    width: 100% !important;
    box-sizing: border-box !important;
}
.chat-mode-scroller,
.tile-content,
[role="region"][aria-label*="Conversation" i],
[role="region"][aria-label*="Conversa" i] {
    max-width: none !important;
    width: 100% !important;
    padding-inline: clamp(12px, 2vw, 24px) !important;
    box-sizing: border-box !important;
}
.chat-mode-scroller > :not(button):not([role="button"]):not(nav):not(aside),
.tile-content > :not(button):not([role="button"]):not(nav):not(aside) {
    max-width: none !important;
    width: 100% !important;
    margin-inline: 0 !important;
    box-sizing: border-box !important;
}
.turn {
    max-width: none !important;
    width: 100% !important;
    margin-inline: 0 !important;
    box-sizing: border-box !important;
}
.turn > :not(button):not([role="button"]) {
    max-width: none !important;
}
.summary-container,
.summary-container > :not(button):not([role="button"]):not(.answer-footer):not(.suggestions-list) {
    max-width: none !important;
    width: 100% !important;
    margin-inline: 0 !important;
    box-sizing: border-box !important;
}
.omnibar,
[role="search"] {
    max-width: calc(100% - clamp(24px, 4vw, 48px)) !important;
    width: 100% !important;
    margin-inline: auto !important;
    box-sizing: border-box !important;
}
.prosemirror-editor,
#agent-search-prosemirror-editor,
.ProseMirror {
    max-width: none !important;
    width: 100% !important;
    box-sizing: border-box !important;
}
.conversation-container:not(button):not([role="button"]):not(nav):not(aside):not([role="dialog"]):not([role="menu"]),
.chat-container:not(button):not([role="button"]):not(nav):not(aside):not([role="dialog"]):not([role="menu"]),
.messages-container:not(button):not([role="button"]):not(nav):not(aside):not([role="dialog"]):not([role="menu"]),
.turns-container:not(button):not([role="button"]):not(nav):not(aside):not([role="dialog"]):not([role="menu"]),
.turn-container:not(button):not([role="button"]):not(nav):not(aside):not([role="dialog"]):not([role="menu"]),
.response-container:not(button):not([role="button"]):not(nav):not(aside):not([role="dialog"]):not([role="menu"]),
.answer-container:not(button):not([role="button"]):not(nav):not(aside):not([role="dialog"]):not([role="menu"]),
.markdown-content:not(button):not([role="button"]):not(nav):not(aside):not([role="dialog"]):not([role="menu"]),
.markdown:not(button):not([role="button"]):not(nav):not(aside):not([role="dialog"]):not([role="menu"]),
ucs-conversation,
ucs-summary,
ucs-markdown,
ucs-response-markdown,
ucs-search-bar,
.input-container:not(button):not([role="button"]),
.composer-container:not(button):not([role="button"]),
.search-bar-container:not(button):not([role="button"]),
[class*="conversation" i]:not(button):not([role="button"]):not(nav):not(aside):not([role="dialog"]):not([role="menu"]),
[class*="response" i]:not(button):not([role="button"]):not(nav):not(aside):not([role="dialog"]):not([role="menu"]),
[class*="summary" i]:not(button):not([role="button"]):not(nav):not(aside):not([role="dialog"]):not([role="menu"]),
[class*="markdown" i]:not(button):not([role="button"]):not(nav):not(aside):not([role="dialog"]):not([role="menu"]) {
    max-width: none !important;
    width: 100% !important;
    margin-inline: 0 !important;
    box-sizing: border-box !important;
}
p, ul, ol, h1, h2, h3, h4, blockquote {
    max-width: none !important;
}
table {
    width: 100% !important;
    max-width: 100% !important;
}
pre, code-block, .code-block {
    max-width: none !important;
    width: 100% !important;
    box-sizing: border-box !important;
}
"""

FULL_WIDTH_APPLY_FN_JS = f"""(opts) => {{
    const host = (location && location.hostname ? location.hostname : '').toLowerCase();
    const forceMode = (opts && typeof opts.forceMode === 'string') ? opts.forceMode : '';
    const mode = forceMode || (
        host === 'gemini.google.com' ? 'consumer' :
        host.includes('vertexaisearch.cloud.google.com') ? 'enterprise' : ''
    );
    if (!mode) return false;

    const consumerCss = {json.dumps(CONSUMER_FULL_WIDTH_CSS)};
    const enterpriseLightCss = {json.dumps(ENTERPRISE_LIGHT_CSS)};
    const enterpriseShadowCss = {json.dumps(ENTERPRISE_SHADOW_CSS)};
    const cssText = (mode === 'enterprise') ? enterpriseLightCss : consumerCss;

    const mountStyle = () => {{
        const target = document.head || document.documentElement;
        if (!target) return false;
        let styleEl = document.getElementById('agy-full-width-style');
        if (!styleEl) {{
            styleEl = document.createElement('style');
            styleEl.id = 'agy-full-width-style';
            styleEl.textContent = cssText;
            target.appendChild(styleEl);
        }} else if (styleEl.textContent !== cssText) {{
            styleEl.textContent = cssText;
        }}
        return true;
    }};

    if (!mountStyle()) {{
        document.addEventListener('DOMContentLoaded', () => {{ mountStyle(); }}, {{ once: true }});
    }}

    if (mode === 'enterprise') {{
        const excludedTags = new Set([
            'MD-DIALOG', 'MD-MENU', 'MD-MENU-ITEM', 'MD-ICON', 'MD-ICON-BUTTON',
            'MD-FILLED-BUTTON', 'MD-OUTLINED-BUTTON', 'MD-TEXT-BUTTON', 'MD-RIPPLE',
            'MD-FOCUS-RING', 'MD-ELEVATION', 'MD-CHIP', 'MD-ASSIST-CHIP',
            'MD-FILTER-CHIP', 'MD-INPUT-CHIP', 'MD-SUGGESTION-CHIP',
            'UCS-NAV-PANEL', 'UCS-CONVERSATION-LIST', 'UCS-SIDEBAR',
            'UCS-HEADER', 'UCS-TOP-BAR', 'UCS-STANDALONE-HEADER', 'UCS-NAV-DRAWER'
        ]);
        const shouldAdoptHost = (hostEl) => {{
            const tag = (hostEl && hostEl.tagName ? hostEl.tagName : '').toUpperCase();
            return !excludedTags.has(tag);
        }};
        if (!window.__agyEnterpriseSheet && typeof CSSStyleSheet === 'function') {{
            const sheet = new CSSStyleSheet();
            sheet.replaceSync(enterpriseShadowCss);
            window.__agyEnterpriseSheet = sheet;
        }}
        if (!window.__agyAdoptedSetterPatched && typeof ShadowRoot === 'function') {{
            try {{
                const desc = Object.getOwnPropertyDescriptor(ShadowRoot.prototype, 'adoptedStyleSheets');
                if (desc && desc.set && desc.get && desc.configurable) {{
                    window.__agyAdoptedSetterPatched = true;
                    Object.defineProperty(ShadowRoot.prototype, 'adoptedStyleSheets', {{
                        configurable: true,
                        enumerable: desc.enumerable,
                        get() {{
                            return desc.get.call(this);
                        }},
                        set(val) {{
                            try {{
                                if (window.__agyEnterpriseSheet && shouldAdoptHost(this.host)) {{
                                    const arr = Array.from(val || []).filter(s => s !== window.__agyEnterpriseSheet);
                                    arr.push(window.__agyEnterpriseSheet);
                                    return desc.set.call(this, arr);
                                }}
                            }} catch (_) {{}}
                            return desc.set.call(this, val);
                        }}
                    }});
                }}
            }} catch (_) {{}}
        }}
        const adoptToShadow = (hostEl, sr) => {{
            if (!sr || !window.__agyEnterpriseSheet || !shouldAdoptHost(hostEl)) return;
            try {{
                const cur = Array.from(sr.adoptedStyleSheets || []);
                if (cur.length === 0 || cur[cur.length - 1] !== window.__agyEnterpriseSheet) {{
                    sr.adoptedStyleSheets = [...cur.filter(s => s !== window.__agyEnterpriseSheet), window.__agyEnterpriseSheet];
                }}
            }} catch (_) {{}}
        }};
        const getParentAcrossShadow = (el) => {{
            if (!el) return null;
            if (el.parentElement) return el.parentElement;
            const root = el.getRootNode ? el.getRootNode() : null;
            if (root && root.host) return root.host;
            return null;
        }};
        const isExcludedAncestor = (el) => {{
            if (!el || el.nodeType !== 1) return true;
            const tag = (el.tagName || '').toUpperCase();
            if (tag === 'HTML' || tag === 'BODY' || tag === 'NAV' || tag === 'ASIDE' || tag === 'HEADER' || tag === 'BUTTON') return true;
            if (excludedTags.has(tag)) return true;
            const role = (el.getAttribute && el.getAttribute('role')) || '';
            if (role === 'navigation' || role === 'dialog' || role === 'menu' || role === 'button' || role === 'banner') return true;
            if (el.matches && el.matches('.ucs-standalone-header, .answer-button, .suggestion-button, .copy-button')) return true;
            return false;
        }};
        const queryAllDeep = (root, sel, out) => {{
            if (!root) return;
            try {{
                for (const el of root.querySelectorAll(sel)) out.push(el);
            }} catch (_) {{}}
            try {{
                for (const el of root.querySelectorAll('*')) {{
                    if (el.shadowRoot) queryAllDeep(el.shadowRoot, sel, out);
                }}
            }} catch (_) {{}}
        }};
        const unclampEnterpriseAncestors = () => {{
            if (!document.documentElement) return;
            const anchors = [];
            queryAllDeep(
                document,
                '.summary-container, .turn, .chat-mode-scroller, .tile-content, .omnibar, ucs-summary, ucs-markdown, ucs-response-markdown',
                anchors
            );
            const visited = new Set();
            for (const anchor of anchors) {{
                let cur = anchor;
                for (let depth = 0; cur && depth < 12; depth++) {{
                    if (cur === document.body || cur === document.documentElement) break;
                    if (!visited.has(cur)) {{
                        visited.add(cur);
                        if (!isExcludedAncestor(cur)) {{
                            try {{
                                const cs = getComputedStyle(cur);
                                const curRect = cur.getBoundingClientRect();
                                const mw = cs.maxWidth || '';
                                if (mw.endsWith('px')) {{
                                    const mwVal = parseFloat(mw);
                                    if (mwVal >= 300 && mwVal <= 1400) {{
                                        cur.style.setProperty('max-width', 'none', 'important');
                                    }}
                                }}
                                const parent = getParentAcrossShadow(cur);
                                if (parent && curRect.width >= 300 && cs.display !== 'inline' && !cur.matches('.user-query, [class*="user" i]')) {{
                                    const pRect = parent.getBoundingClientRect();
                                    if (pRect.width - curRect.width > 80) {{
                                        cur.style.setProperty('width', '100%', 'important');
                                    }}
                                }}
                                const pl = parseFloat(cs.paddingLeft) || 0;
                                const pr = parseFloat(cs.paddingRight) || 0;
                                if (pl > 48 && pr > 48) {{
                                    cur.style.setProperty('padding-inline', 'clamp(12px, 2vw, 24px)', 'important');
                                }}
                            }} catch (_) {{}}
                        }}
                    }}
                    if (cur.id === 'main-panel') break;
                    cur = getParentAcrossShadow(cur);
                }}
            }}
        }};
        let unclampTimer = 0;
        const scheduleUnclamp = () => {{
            if (unclampTimer) clearTimeout(unclampTimer);
            unclampTimer = setTimeout(() => {{
                unclampTimer = 0;
                unclampEnterpriseAncestors();
            }}, 250);
        }};
        if (!window.__agyShadowPatchInstalled && Element.prototype && Element.prototype.attachShadow) {{
            window.__agyShadowPatchInstalled = true;
            const origAttach = Element.prototype.attachShadow;
            Element.prototype.attachShadow = function(init) {{
                const sr = origAttach.call(this, init);
                adoptToShadow(this, sr);
                const tag = (this && this.tagName ? this.tagName : '').toUpperCase();
                if (/UCS-(CONVERSATION|SUMMARY|CHAT|STANDALONE|AGENT|SEARCH|OMNIBAR|RESPONSE|MARKDOWN)/.test(tag)) {{
                    scheduleUnclamp();
                }}
                return sr;
            }};
        }}
        const walkShadows = (root) => {{
            if (!root) return;
            try {{
                for (const el of root.querySelectorAll('*')) {{
                    if (el.shadowRoot) {{
                        adoptToShadow(el, el.shadowRoot);
                        walkShadows(el.shadowRoot);
                    }}
                }}
            }} catch (_) {{}}
        }};
        if (document.documentElement) {{
            walkShadows(document);
            unclampEnterpriseAncestors();
            window.addEventListener('load', () => {{
                walkShadows(document);
                unclampEnterpriseAncestors();
            }}, {{ once: true }});
        }} else {{
            document.addEventListener('DOMContentLoaded', () => {{
                walkShadows(document);
                unclampEnterpriseAncestors();
            }}, {{ once: true }});
            window.addEventListener('load', () => {{
                walkShadows(document);
                unclampEnterpriseAncestors();
            }}, {{ once: true }});
        }}
    }}
    return true;
}}"""

FULL_WIDTH_INIT_JS = f"""(() => {{
    try {{
        ({FULL_WIDTH_APPLY_FN_JS})({{}});
    }} catch (_) {{}}
}})();"""


_PAGE_TARGET_IDS: weakref.WeakKeyDictionary = weakref.WeakKeyDictionary()


class CDPBridge:
    def __init__(self) -> None:
        self._pw = None
        self._browser = None
        self._active_pages: dict[str, object] = {}
        self._cdp_pids: set[int] = set()
        self._connect_lock = threading.Lock()
        self._last_launch_ts: float = 0.0

    def _is_cdp_up(self) -> bool:
        try:
            if (
                self._browser is not None
                and self._browser.is_connected()
                and self._query_cdp_port_pid(9222) > 0
            ):
                return True
            opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
            with opener.open(f"{CDP_URL}/json/version", timeout=1.2) as resp:
                return resp.status == 200
        except Exception:
            return False

    @staticmethod
    def _find_chrome_exe() -> str:
        found = shutil.which("chrome.exe")
        if found:
            return found
        candidates = [
            os.path.join(os.environ.get("PROGRAMFILES", r"C:\Program Files"), "Google", "Chrome", "Application", "chrome.exe"),
            os.path.join(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)"), "Google", "Chrome", "Application", "chrome.exe"),
            os.path.join(os.environ.get("LOCALAPPDATA", ""), "Google", "Chrome", "Application", "chrome.exe"),
        ]
        for path in candidates:
            if path and os.path.isfile(path):
                return path
        for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                with winreg.OpenKey(root, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe") as key:
                    val, _ = winreg.QueryValueEx(key, "")
                    if val and os.path.isfile(val):
                        return val
            except Exception:
                pass
        return "chrome.exe"

    def _has_cdp_chrome_process(self) -> bool:
        try:
            return bool(self._query_cdp_chrome_pids())
        except Exception:
            return False

    def _launch_cdp_chrome(self, target_url: str, minimized: bool = True, force_restart: bool = False) -> bool:
        local_app = os.environ.get("LOCALAPPDATA", "")
        profile_dir = str(Path(local_app) / "GeminiCDP") if local_app else "GeminiCDP"

        # Never terminate a live CDP Chrome instance that is already responding on port 9222,
        # unless force_restart=True was explicitly requested for a confirmed zombie browser.
        if not force_restart and self._is_cdp_up():
            return True

        # Never spawn a second chrome.exe against GeminiCDP while a GeminiCDP Chrome process
        # is already running or starting up (Chrome's ProcessSingleton would open a 2nd window).
        if not force_restart and self._has_cdp_chrome_process():
            wait_deadline = time.time() + 10.0
            while time.time() < wait_deadline:
                if self._is_cdp_up():
                    return True
                time.sleep(0.25)
            return False

        if force_restart:
            try:
                subprocess.run(
                    ["powershell.exe", "-NoProfile", "-Command",
                     "Get-CimInstance Win32_Process -Filter \"Name='chrome.exe'\" | Where-Object { $_.CommandLine -match 'GeminiCDP' } | Invoke-CimMethod -MethodName Terminate"],
                    shell=False,
                    timeout=6.0,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000),
                )
                time.sleep(0.5)
            except Exception:
                pass

        chrome_exe = self._find_chrome_exe()
        args = [
            chrome_exe,
            f"--user-data-dir={profile_dir}",
            "--remote-debugging-port=9222",
            "--disable-features=CalculateNativeWindowOcclusion",
            "--disable-backgrounding-occluded-windows",
        ]
        if minimized:
            args.append("--start-minimized")
        args.append(target_url)
        try:
            creation_flags = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
            si = subprocess.STARTUPINFO()
            si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            # Prevent Chrome from inheriting SW_HIDE when the bridge itself was launched hidden.
            si.wShowWindow = 7 if minimized else 1
            subprocess.Popen(args, shell=False, creationflags=creation_flags, startupinfo=si)
            self._last_launch_ts = time.time()
        except Exception:
            return False
        deadline = time.time() + 25.0
        while time.time() < deadline:
            if self._is_cdp_up():
                return True
            time.sleep(0.3)
        return False

    def _reset_connection(self) -> None:
        self._active_pages.clear()
        self._cdp_pids.clear()
        if self._browser is not None:
            try:
                self._browser.close()
            except Exception:
                pass
            self._browser = None
        if self._pw is not None:
            try:
                self._pw.stop()
            except Exception:
                pass
            self._pw = None

    def _connect(self, launch_if_down: bool = False, target_url: str = CONSUMER_URL, minimized: bool = True):
        with self._connect_lock:
            if self._browser is not None:
                try:
                    # Trust CDP port 9222 + live Playwright context; never kill an open CDP Chrome
                    # just because Win32 HWND enumeration missed a minimized/occluded window.
                    if self._is_cdp_up() and self._browser.is_connected() and self._browser.contexts:
                        _ = len(self._browser.contexts[0].pages)
                        return self._browser
                except Exception:
                    pass
                self._reset_connection()

            last_exc = None
            for attempt in range(1, 4):
                if not self._is_cdp_up():
                    # Brief grace poll in case CDP Chrome is currently starting up.
                    grace_s = 0.25 if (attempt == 1 and launch_if_down) else (1.5 if attempt == 1 else 0.5)
                    grace_deadline = time.time() + grace_s
                    while time.time() < grace_deadline and not self._is_cdp_up():
                        time.sleep(0.15)

                if not self._is_cdp_up():
                    self._reset_connection()
                    if not launch_if_down:
                        raise RuntimeError("CDP_NOT_RUNNING")
                    if not self._launch_cdp_chrome(target_url, minimized=minimized, force_restart=False):
                        last_exc = RuntimeError("CDP_LAUNCH_FAILED")
                        time.sleep(0.4)
                        continue

                if self._pw is None:
                    try:
                        self._pw = sync_playwright().start()
                    except Exception as exc:
                        last_exc = exc
                        self._reset_connection()
                        time.sleep(0.3)
                        continue

                deadline = time.time() + 5.0
                while time.time() < deadline:
                    try:
                        browser = self._pw.chromium.connect_over_cdp(CDP_URL)
                        if browser.contexts:
                            # Playwright's connect_over_cdp sets Browser.setDownloadBehavior to
                            # "allow" with a temp path, which saves manual downloads as UUIDs
                            # without extensions; restore Chrome's default download handling.
                            try:
                                cdp = browser.new_browser_cdp_session()
                                try:
                                    cdp.send("Browser.setDownloadBehavior", {"behavior": "default"})
                                finally:
                                    cdp.detach()
                            except Exception:
                                pass
                            self._browser = browser
                            self._cdp_pids = self._query_cdp_chrome_pids()
                            self._install_context_tab_trackers(browser.contexts[0])
                            return self._browser
                    except Exception as exc:
                        last_exc = exc
                    time.sleep(0.25)

                # Connection attempt failed; reset Playwright before next attempt.
                self._reset_connection()
                # If port 9222 responds but Playwright still cannot connect on attempt 2,
                # treat it as a broken/zombie Chrome and force-restart once before attempt 3.
                if attempt == 2 and launch_if_down:
                    self._launch_cdp_chrome(target_url, minimized=minimized, force_restart=True)
                time.sleep(0.35)

            if last_exc is not None:
                raise last_exc
            raise RuntimeError("NO_BROWSER_CONTEXT")

    @staticmethod
    def _companion_meta(companion: str) -> tuple[str, str]:
        comp = (companion or "gemini").strip().lower()
        if comp in ("enterprise", "geminienterprise"):
            return "vertexaisearch.cloud.google.com", ENTERPRISE_URL
        if comp in ("whatsapp", "wa"):
            return "web.whatsapp.com", "https://web.whatsapp.com"
        if comp in ("teams", "msteams"):
            return "teams.microsoft.com", "https://teams.microsoft.com"
        return "gemini.google.com", CONSUMER_URL

    @staticmethod
    def _get_hwnd_title(hwnd: int) -> str:
        if not hwnd:
            return ""
        user32 = ctypes.windll.user32
        length = user32.GetWindowTextLengthW(hwnd)
        if length <= 0:
            return ""
        buf = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(hwnd, buf, length + 1)
        return buf.value

    @staticmethod
    def _get_mru_target_ids() -> list[str]:
        try:
            opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
            with opener.open(f"{CDP_URL}/json/list", timeout=1.0) as resp:
                items = json.loads(resp.read().decode("utf-8"))
            return [
                str(item["id"])
                for item in items
                if item.get("type") == "page" and item.get("id")
            ]
        except Exception:
            return []

    @staticmethod
    def _cdp_has_matching_tab(needle: str) -> bool:
        needle_low = (needle or "").strip().lower()
        if not needle_low:
            return False
        try:
            opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
            with opener.open(f"{CDP_URL}/json/list", timeout=1.0) as resp:
                items = json.loads(resp.read().decode("utf-8"))
            return any(
                item.get("type") == "page" and needle_low in str(item.get("url") or "").lower()
                for item in items
            )
        except Exception:
            return False

    @staticmethod
    def _get_page_target_id(page) -> str:
        try:
            cached = _PAGE_TARGET_IDS.get(page, "")
            if cached:
                return cached
        except TypeError:
            pass
        cdp = None
        try:
            cdp = page.context.new_cdp_session(page)
            info = cdp.send("Target.getTargetInfo")
            tid = str(info.get("targetInfo", {}).get("targetId", ""))
            if tid:
                try:
                    _PAGE_TARGET_IDS[page] = tid
                except TypeError:
                    pass
            return tid
        except Exception:
            return ""
        finally:
            if cdp is not None:
                try:
                    cdp.detach()
                except Exception:
                    pass

    def _find_page_by_target_id(self, context, target_id: str):
        tid = (target_id or "").strip()
        if not tid:
            return None
        for page in list(context.pages):
            try:
                if page.is_closed():
                    continue
                if self._get_page_target_id(page) == tid:
                    return page
            except Exception:
                continue
        return None

    @staticmethod
    def _strip_chrome_title_suffix(title: str) -> str:
        t = (title or "").strip()
        for suffix in (" - Google Chrome", " - Chromium"):
            idx = t.rfind(suffix)
            if idx != -1:
                tail = t[idx + len(suffix) :]
                if tail == "" or tail.startswith(" - ") or tail.startswith(" ("):
                    return t[:idx].strip()
        return t

    @staticmethod
    def _page_has_focus(page) -> bool:
        try:
            return bool(page.evaluate("() => document.hasFocus()"))
        except Exception:
            return False

    @staticmethod
    def _page_is_visible(page) -> bool:
        try:
            return bool(page.evaluate("() => document.visibilityState === 'visible'"))
        except Exception:
            return False

    @staticmethod
    def _ensure_full_width(page, force_mode: str = "") -> bool:
        try:
            if not force_mode:
                u = (page.url or "").lower()
                if "gemini.google.com" not in u and "vertexaisearch.cloud.google.com" not in u:
                    return False
            return bool(page.evaluate(FULL_WIDTH_APPLY_FN_JS, {"forceMode": force_mode}))
        except Exception:
            return False

    def _install_context_tab_trackers(self, context) -> None:
        try:
            context.add_init_script(TAB_TRACKER_INIT_JS)
        except Exception:
            pass
        try:
            context.add_init_script(FULL_WIDTH_INIT_JS)
        except Exception:
            pass
        try:
            for p in context.pages:
                self._ensure_tab_tracker(p, stamp_now=False)
                self._ensure_full_width(p)
        except Exception:
            pass
        try:
            def _on_page(page):
                self._ensure_tab_tracker(page, stamp_now=True)
                self._ensure_full_width(page)
            context.on("page", _on_page)
        except Exception:
            pass

    @staticmethod
    def _ensure_tab_tracker(page, stamp_now: bool = False) -> None:
        try:
            page.evaluate(
                """(stampNow) => {
                    if (stampNow || !window.__agyLastActiveAt) {
                        if (stampNow || document.visibilityState === 'visible') {
                            window.__agyLastActiveAt = Date.now();
                        } else {
                            window.__agyLastActiveAt = window.__agyLastActiveAt || 0;
                        }
                    }
                    if (window.__agyTabTrackerInstalled) return;
                    window.__agyTabTrackerInstalled = true;
                    const bump = () => { window.__agyLastActiveAt = Date.now(); };
                    document.addEventListener('visibilitychange', () => {
                        if (document.visibilityState === 'visible') bump();
                    }, true);
                    window.addEventListener('focus', bump, true);
                    document.addEventListener('pointerdown', bump, true);
                    document.addEventListener('keydown', bump, true);
                }""",
                bool(stamp_now),
            )
        except Exception:
            pass

    @staticmethod
    def _get_page_last_active_at(page) -> int:
        try:
            return int(page.evaluate("() => window.__agyLastActiveAt || 0"))
        except Exception:
            return 0

    def _is_cdp_chrome_foreground(self) -> bool:
        try:
            fg = ctypes.windll.user32.GetForegroundWindow()
            if not fg:
                return False
            win_pid = ctypes.c_ulong(0)
            ctypes.windll.user32.GetWindowThreadProcessId(fg, ctypes.byref(win_pid))
            if not self._cdp_pids:
                self._cdp_pids = self._query_cdp_chrome_pids()
            return win_pid.value in self._cdp_pids
        except Exception:
            return False

    def _order_pages_by_cdp_mru(self, pages: list) -> list:
        if len(pages) <= 1:
            return list(pages)
        mru_ids = self._get_mru_target_ids()
        if not mru_ids:
            return list(pages)
        rank = {tid: idx for idx, tid in enumerate(mru_ids)}
        indexed = []
        for orig_idx, p in enumerate(pages):
            tid = self._get_page_target_id(p)
            r = rank.get(tid, len(mru_ids) + orig_idx)
            indexed.append((r, orig_idx, p))
        indexed.sort(key=lambda item: (item[0], item[1]))
        return [item[2] for item in indexed]

    def _match_title_pages(self, pages: list, win_title: str) -> list:
        if not win_title:
            return []
        exact = []
        prefix = []
        for p in pages:
            try:
                t = (p.title() or "").strip()
                if not t:
                    continue
                if t == win_title:
                    exact.append(p)
                elif win_title.startswith(t):
                    prefix.append(p)
            except Exception:
                pass
        return exact if exact else prefix

    def _pick_most_recent_page(self, comp: str, candidates: list) -> object:
        # 1. In-page activation timestamp (updated on visibilitychange/focus/pointer/key and new_tab).
        best_ts = -1
        best_page = None
        for p in candidates:
            ts = self._get_page_last_active_at(p)
            if ts > best_ts:
                best_ts = ts
                best_page = p
        if best_page is not None and best_ts > 0:
            self._active_pages[comp] = best_page
            return best_page

        # 2. Remembered active page for this companion (e.g., active before Chrome was minimized).
        tracked = self._active_pages.get(comp)
        if tracked in candidates:
            return tracked

        # 3. Last resort: most recently opened matching tab (avoid trusting /json/list order,
        # which frequently puts Tab 1 first even when Tab 2 was active).
        self._active_pages[comp] = candidates[-1]
        return candidates[-1]

    def _pick_current_page(self, comp: str, matching_pages: list, active_title: str = "") -> object:
        ordered_pages = self._order_pages_by_cdp_mru(matching_pages)
        for p in ordered_pages:
            self._ensure_tab_tracker(p, stamp_now=False)

        if len(ordered_pages) == 1:
            self._active_pages[comp] = ordered_pages[0]
            return ordered_pages[0]

        win_title = self._strip_chrome_title_suffix(active_title)
        cdp_hwnd_title = ""
        if self._is_cdp_chrome_foreground():
            cdp_hwnd_title = self._strip_chrome_title_suffix(
                self._get_hwnd_title(ctypes.windll.user32.GetForegroundWindow())
            )
        if not cdp_hwnd_title:
            cdp_hwnd_title = self._strip_chrome_title_suffix(
                self._get_hwnd_title(self._find_cdp_chrome_hwnd())
            )
        if not win_title:
            win_title = cdp_hwnd_title

        def _match_with_fallback(candidates: list) -> list:
            matches = self._match_title_pages(candidates, win_title)
            if not matches and cdp_hwnd_title and cdp_hwnd_title != win_title:
                matches = self._match_title_pages(candidates, cdp_hwnd_title)
            return matches

        # 1. When CDP Chrome is not minimized/occluded, only the selected tab has visibilityState === 'visible'.
        visible_pages = [p for p in ordered_pages if self._page_is_visible(p)]
        if len(visible_pages) == 1:
            self._ensure_tab_tracker(visible_pages[0], stamp_now=True)
            self._active_pages[comp] = visible_pages[0]
            return visible_pages[0]
        if len(visible_pages) > 1:
            if self._is_cdp_chrome_foreground():
                for p in visible_pages:
                    if self._page_has_focus(p):
                        self._ensure_tab_tracker(p, stamp_now=True)
                        self._active_pages[comp] = p
                        return p
            title_matches = _match_with_fallback(visible_pages)
            if len(title_matches) == 1:
                self._ensure_tab_tracker(title_matches[0], stamp_now=True)
                self._active_pages[comp] = title_matches[0]
                return title_matches[0]
            return self._pick_most_recent_page(comp, title_matches if title_matches else visible_pages)

        # 2. Minimized/occluded fallback: narrow by CDP Chrome window title, then pick most recently active tab.
        title_matches = _match_with_fallback(ordered_pages)
        if len(title_matches) == 1:
            self._active_pages[comp] = title_matches[0]
            return title_matches[0]
        return self._pick_most_recent_page(comp, title_matches if title_matches else ordered_pages)

    def _find_existing_page(self, companion: str, active_title: str = "", target_id: str = ""):
        comp = (companion or "gemini").strip().lower()
        needle, _ = self._companion_meta(companion)
        is_consumer = (needle == "gemini.google.com")
        reconnected = False

        for _attempt in range(2):
            browser = self._connect(launch_if_down=False)
            if not browser.contexts:
                raise RuntimeError("NO_BROWSER_CONTEXT")
            context = browser.contexts[0]

            if target_id:
                pinned = self._find_page_by_target_id(context, target_id)
                if pinned is not None:
                    self._active_pages[comp] = pinned
                    _ = pinned.url
                    return pinned

            matching_pages = []
            for page in list(context.pages):
                try:
                    if page.is_closed():
                        continue
                    u = (page.url or "").strip().lower()
                except Exception:
                    continue
                if needle not in u:
                    continue
                if not is_consumer or "/app" in u or "/gem/" in u:
                    matching_pages.append(page)

            if matching_pages:
                picked = self._pick_current_page(comp, matching_pages, active_title=active_title)
                _ = picked.url
                return picked

            if not reconnected and self._cdp_has_matching_tab(needle):
                reconnected = True
                self._reset_connection()
                continue
            break

        return None

    def _find_or_open_page(self, companion: str, launch_if_down: bool = False, new_tab: bool = False, minimized: bool = True, active_title: str = "", target_id: str = ""):
        comp = (companion or "gemini").strip().lower()
        needle, target_url = self._companion_meta(companion)
        last_exc = None
        reconnected_for_tab = False

        for attempt in range(1, 4):
            try:
                browser = self._connect(launch_if_down=launch_if_down, target_url=target_url, minimized=minimized)
                if not browser.contexts:
                    raise RuntimeError("NO_BROWSER_CONTEXT")
                context = browser.contexts[0]

                if not new_tab:
                    if target_id:
                        pinned = self._find_page_by_target_id(context, target_id)
                        if pinned is not None:
                            self._active_pages[comp] = pinned
                            _ = pinned.url
                            return pinned

                    def _scan_pages():
                        matched = []
                        fallback = None
                        blank = None
                        is_consumer = (needle == "gemini.google.com")
                        for page in list(context.pages):
                            try:
                                if page.is_closed():
                                    continue
                                u = (page.url or "").strip().lower()
                            except Exception:
                                continue
                            if u in ("", "about:blank", "chrome://newtab/", "chrome://newtab"):
                                if blank is None:
                                    blank = page
                                continue
                            if needle not in u:
                                continue
                            if not is_consumer or "/app" in u or "/gem/" in u:
                                matched.append(page)
                            elif fallback is None:
                                fallback = page
                        return matched, fallback, blank

                    matching_pages, fallback_page, blank_page = _scan_pages()

                    # After a cold Chrome launch or while an initial blank tab is still committing its
                    # startup URL / restored session, wait briefly before opening a new tab.
                    if not matching_pages and fallback_page is None and (
                        (time.time() - self._last_launch_ts) < 5.0 or blank_page is not None
                    ):
                        wait_deadline = time.time() + 2.0
                        while time.time() < wait_deadline and not matching_pages and fallback_page is None:
                            time.sleep(0.15)
                            matching_pages, fallback_page, blank_page = _scan_pages()

                    if matching_pages:
                        picked = self._pick_current_page(comp, matching_pages, active_title=active_title)
                        _ = picked.url
                        return picked
                    if fallback_page is None and not reconnected_for_tab and self._cdp_has_matching_tab(needle):
                        if comp == "whatsapp":
                            self._wa_debug_log("_find_or_open_page: playwright missed open tab; resetting connection")
                        reconnected_for_tab = True
                        self._reset_connection()
                        continue
                    if fallback_page is not None:
                        fallback_page.goto(target_url, wait_until="domcontentloaded", timeout=35000)
                        self._active_pages[comp] = fallback_page
                        return fallback_page
                    if blank_page is not None:
                        blank_page.goto(target_url, wait_until="domcontentloaded", timeout=35000)
                        try:
                            blank_page.bring_to_front()
                        except Exception:
                            pass
                        self._ensure_tab_tracker(blank_page, stamp_now=True)
                        self._active_pages[comp] = blank_page
                        return blank_page

                page = context.new_page()
                page.goto(target_url, wait_until="domcontentloaded", timeout=35000)
                try:
                    page.bring_to_front()
                except Exception:
                    pass
                self._ensure_tab_tracker(page, stamp_now=True)
                self._active_pages[comp] = page
                return page
            except Exception as exc:
                last_exc = exc
                self._reset_connection()
                if not launch_if_down and str(exc) == "CDP_NOT_RUNNING":
                    raise
                time.sleep(0.35)

        if last_exc is not None:
            raise last_exc
        raise RuntimeError("NO_BROWSER_CONTEXT")

    @staticmethod
    def _find_composer(page, timeout_s: float = 12.0):
        deadline = time.time() + timeout_s
        while time.time() < deadline:
            try:
                loc = page.locator(COMPOSER_SEL).locator("visible=true").first
                if loc.count() > 0:
                    return loc
            except Exception:
                pass
            for frame in page.frames:
                if frame == page.main_frame:
                    continue
                try:
                    loc = frame.locator(COMPOSER_SEL).locator("visible=true").first
                    if loc.count() > 0:
                        return loc
                except Exception:
                    pass
            time.sleep(0.1)
        return None

    @staticmethod
    def _is_auth_page(page) -> bool:
        try:
            url = (page.url or "").lower()
            if any(k in url for k in ("accounts.google.com", "login.microsoftonline.com", "login.live.com", "servicelogin", "/signin")):
                return True
            if "gemini.google.com" in url or "vertexaisearch.cloud.google.com" in url:
                return False
            title = (page.title() or "").lower()
            if any(k in title for k in ("sign in", "fazer login", "entrar")):
                return True
        except Exception:
            pass
        return False

    @staticmethod
    def _query_cdp_port_pid(port: int = 9222) -> int:
        """Fast (<1ms) Win32 TCP listener PID lookup for 127.0.0.1:<port> with zero subprocesses."""
        try:
            iphlpapi = ctypes.windll.iphlpapi
            AF_INET = 2
            TCP_TABLE_OWNER_PID_LISTENER = 3
            size = ctypes.c_uint32(0)
            res = iphlpapi.GetExtendedTcpTable(None, ctypes.byref(size), False, AF_INET, TCP_TABLE_OWNER_PID_LISTENER, 0)
            if size.value <= 0:
                return 0
            buf = ctypes.create_string_buffer(size.value)
            res = iphlpapi.GetExtendedTcpTable(buf, ctypes.byref(size), False, AF_INET, TCP_TABLE_OWNER_PID_LISTENER, 0)
            if res != 0:
                return 0
            num_entries = struct.unpack_from("<I", buf, 0)[0]
            for i in range(num_entries):
                offset = 4 + i * 24
                if offset + 24 > size.value:
                    break
                _, _, raw_port, _, _, owning_pid = struct.unpack_from("<6I", buf, offset)
                local_port = ((raw_port & 0xFF) << 8) | ((raw_port >> 8) & 0xFF)
                if local_port == port and owning_pid > 0:
                    return int(owning_pid)
        except Exception:
            pass
        return 0

    @classmethod
    def _query_cdp_chrome_pids(cls) -> set[int]:
        pids: set[int] = set()
        port_pid = cls._query_cdp_port_pid(9222)
        if port_pid > 0:
            pids.add(port_pid)
            return pids
        try:
            out = subprocess.check_output(
                [
                    "powershell.exe",
                    "-NoProfile",
                    "-Command",
                    "Get-CimInstance Win32_Process -Filter \"Name='chrome.exe'\" | Where-Object { $_.CommandLine -like '*GeminiCDP*' -or $_.CommandLine -like '*remote-debugging-port=9222*' } | Select-Object -ExpandProperty ProcessId",
                ],
                text=True,
                timeout=3.0,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000),
            )
            for line in out.splitlines():
                line = line.strip()
                if line.isdigit():
                    pids.add(int(line))
        except Exception:
            pass
        return pids

    def _find_cdp_chrome_hwnd(self, title_needle: str = "") -> int:
        user32 = ctypes.windll.user32

        def _scan(cdp_pids: set[int]) -> list[int]:
            pid_matches: list[int] = []
            if not cdp_pids:
                return pid_matches

            @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
            def enum_cb(hwnd, _lparam):
                if not user32.IsWindowVisible(hwnd):
                    return True
                cls_buf = ctypes.create_unicode_buffer(64)
                user32.GetClassNameW(hwnd, cls_buf, 64)
                if cls_buf.value != "Chrome_WidgetWin_1":
                    return True
                length = user32.GetWindowTextLengthW(hwnd)
                if length <= 0:
                    return True
                buf = ctypes.create_unicode_buffer(length + 1)
                user32.GetWindowTextW(hwnd, buf, length + 1)
                title = buf.value
                win_pid = ctypes.c_ulong(0)
                user32.GetWindowThreadProcessId(hwnd, ctypes.byref(win_pid))
                if win_pid.value in cdp_pids:
                    if title_needle and title_needle.lower() in title.lower():
                        pid_matches.insert(0, int(hwnd))
                    else:
                        pid_matches.append(int(hwnd))
                return True

            user32.EnumWindows(enum_cb, 0)
            return pid_matches

        if not self._cdp_pids:
            self._cdp_pids = self._query_cdp_chrome_pids()
        pid_matches = _scan(self._cdp_pids)
        if not pid_matches:
            refreshed = self._query_cdp_chrome_pids()
            self._cdp_pids = refreshed
            if refreshed:
                pid_matches = _scan(self._cdp_pids)
        return pid_matches[0] if pid_matches else 0

    @staticmethod
    def _restore_window_via_cdp(page) -> None:
        cdp = None
        try:
            cdp = page.context.new_cdp_session(page)
            info = cdp.send("Browser.getWindowForTarget")
            win_id = info.get("windowId")
            bounds = info.get("bounds", {})
            if win_id is not None and bounds.get("windowState") == "minimized":
                cdp.send(
                    "Browser.setWindowBounds",
                    {"windowId": win_id, "bounds": {"windowState": "normal"}},
                )
        except Exception:
            pass
        finally:
            if cdp is not None:
                try:
                    cdp.detach()
                except Exception:
                    pass

    @staticmethod
    def _activate_hwnd(hwnd: int) -> None:
        if not hwnd:
            return
        user32 = ctypes.windll.user32
        SW_RESTORE = 9
        if user32.IsIconic(hwnd):
            user32.ShowWindow(hwnd, SW_RESTORE)
        user32.SetForegroundWindow(hwnd)

    def _focus_cdp_window(self, page, skip_os_activate: bool = False) -> int:
        user32 = ctypes.windll.user32
        page_title = ""
        try:
            page_title = page.title() or ""
        except Exception:
            pass
        hwnd = self._find_cdp_chrome_hwnd(page_title)
        if not hwnd or user32.IsIconic(hwnd):
            self._restore_window_via_cdp(page)
        try:
            page.bring_to_front()
        except Exception:
            pass
        if not hwnd:
            hwnd = self._find_cdp_chrome_hwnd(page_title)
        if hwnd and not skip_os_activate:
            self._activate_hwnd(hwnd)
        return hwnd

    @staticmethod
    def _try_focus_composer_js(page) -> bool:
        try:
            return bool(
                page.evaluate(
                    """(sel) => {
                        function isVisible(el) {
                            const r = el.getBoundingClientRect();
                            if (r.width <= 0 || r.height <= 0) return false;
                            const cs = getComputedStyle(el);
                            return cs.display !== 'none' && cs.visibility !== 'hidden';
                        }
                        function findComposer(root) {
                            if (!root) return null;
                            for (const el of root.querySelectorAll(sel)) {
                                if (isVisible(el)) return el;
                            }
                            for (const host of root.querySelectorAll('*')) {
                                if (host.shadowRoot) {
                                    const found = findComposer(host.shadowRoot);
                                    if (found) return found;
                                }
                            }
                            return null;
                        }
                        let el = findComposer(document);
                        if (!el) return false;
                        if (!el.isContentEditable && el.shadowRoot) {
                            const inner = el.shadowRoot.querySelector('.ProseMirror, [contenteditable="true"], textarea, input');
                            if (inner) el = inner;
                        }
                        const rootNode = el.getRootNode ? el.getRootNode() : document;
                        const alreadyActive = (document.activeElement === el) || (rootNode && rootNode.activeElement === el);
                        el.focus();
                        if (!alreadyActive) {
                            try {
                                if (el.tagName === 'TEXTAREA' || el.tagName === 'INPUT') {
                                    const len = (el.value || '').length;
                                    el.setSelectionRange(len, len);
                                } else if (el.isContentEditable) {
                                    const selObj = window.getSelection();
                                    if (selObj && selObj.rangeCount === 0) {
                                        const range = document.createRange();
                                        range.selectNodeContents(el);
                                        range.collapse(false);
                                        selObj.removeAllRanges();
                                        selObj.addRange(range);
                                    }
                                }
                            } catch (_) {}
                        }
                        return (document.activeElement === el) || (rootNode && rootNode.activeElement === el);
                    }""",
                    COMPOSER_SEL,
                )
            )
        except Exception:
            return False

    def _focus_composer_fast(self, page, timeout_s: float = 6.0) -> bool:
        if self._try_focus_composer_js(page):
            return True
        composer = self._find_composer(page, timeout_s=timeout_s)
        if not composer:
            return False
        if self._try_focus_composer_js(page):
            return True
        try:
            composer.focus(timeout=1000)
            return True
        except Exception:
            pass
        try:
            composer.click()
            return True
        except Exception:
            return False

    @staticmethod
    def _has_stop_button(page) -> bool:
        return bool(
            page.evaluate(
                """() => {
                    const sel =
                        'button.send-button.stop, ' +
                        'button[aria-label^="Stop" i], ' +
                        'button[aria-label*="Stop generating" i], ' +
                        'button[aria-label*="Stop response" i], ' +
                        'button[aria-label*="Stop streaming" i], ' +
                        'button[aria-label^="Cancel" i], ' +
                        'button[aria-label^="Interromper" i], ' +
                        'mat-icon[data-mat-icon-name="stop"], ' +
                        '[aria-label="Stop streaming" i], ' +
                        '[aria-label="Stop generating" i], ' +
                        '[aria-label="Stop response" i], ' +
                        '[aria-label="Interromper transmissão" i]';
                    function isVisible(el) {
                        const r = el.getBoundingClientRect();
                        if (r.width <= 0 || r.height <= 0) return false;
                        const cs = getComputedStyle(el);
                        return cs.display !== 'none' && cs.visibility !== 'hidden';
                    }
                    function walk(root) {
                        if (!root) return false;
                        for (const el of root.querySelectorAll(sel)) {
                            if (el.closest('conversations-list, [role="navigation"], nav, aside')) continue;
                            if (isVisible(el)) return true;
                        }
                        for (const host of root.querySelectorAll('*')) {
                            if (host.shadowRoot && walk(host.shadowRoot)) return true;
                        }
                        return false;
                    }
                    return walk(document);
                }"""
            )
        )

    @staticmethod
    def _get_response_texts(page, enterprise: bool) -> list[str]:
        if not enterprise:
            return page.evaluate(
                """() => {
                    const nodes = document.querySelectorAll('model-response message-content, model-response .markdown, message-content');
                    const out = [];
                    for (const n of nodes) {
                        const t = (n.innerText || '').trim();
                        if (t) out.push(t);
                    }
                    return out;
                }"""
            )
        return page.evaluate(
            """() => {
                const sel = 'ucs-markdown, ucs-response-markdown, .markdown, .markdown-content, [class*="markdown" i], message-content';
                const out = [];
                function collect(root) {
                    if (!root) return;
                    for (const el of root.querySelectorAll(sel)) {
                        if (el.closest('button, [role="button"], .ProseMirror, [aria-busy="true"], [class*="user" i], [class*="query" i], [class*="prompt" i]')) continue;
                        const t = (el.innerText || '').trim();
                        if (!t) continue;
                        const low = t.toLowerCase();
                        if (low === 'thumb up' || low === 'thumb down' || low === 'thumb_up' || low === 'thumb_down') continue;
                        out.push(t);
                    }
                    for (const host of root.querySelectorAll('*')) {
                        if (host.tagName.includes('-') && host.shadowRoot) {
                            collect(host.shadowRoot);
                        }
                    }
                }
                collect(document);
                return out;
            }"""
        )

    @staticmethod
    def _get_code_texts(page) -> list[str]:
        return page.evaluate(
            """() => {
                function collect(root, out) {
                    if (!root) return;
                    const seenPres = new Set();
                    const blocks = root.querySelectorAll('pre code, code-block code, .code-block code');
                    for (const b of blocks) {
                        const t = (b.innerText || '').trim();
                        if (t) {
                            out.push(t);
                            const p = b.closest('pre');
                            if (p) seenPres.add(p);
                        }
                    }
                    const pres = root.querySelectorAll('code-block pre, .code-block pre, pre');
                    for (const p of pres) {
                        if (seenPres.has(p)) continue;
                        const t = (p.innerText || '').trim();
                        if (t) out.push(t);
                    }
                    for (const el of root.querySelectorAll('*')) {
                        if (el.shadowRoot) collect(el.shadowRoot, out);
                    }
                }
                const out = [];
                collect(document, out);
                return out;
            }"""
        )

    @staticmethod
    def _get_last_response_rich(page, enterprise: bool) -> dict | None:
        return page.evaluate(
            """(enterprise) => {
                function escapeHtml(s) {
                    return String(s || '')
                        .replace(/&/g, '&amp;')
                        .replace(/</g, '&lt;')
                        .replace(/>/g, '&gt;')
                        .replace(/"/g, '&quot;');
                }

                const SKIP_TAGS = new Set([
                    'SCRIPT', 'STYLE', 'NOSCRIPT', 'SVG', 'PATH', 'MAT-ICON',
                    'BUTTON', 'INPUT', 'TEXTAREA', 'SELECT', 'IFRAME',
                    'CANVAS', 'VIDEO', 'AUDIO', 'ANNOTATION', 'SOURCE-FOOTNOTE',
                    'RESPONSE-ELEMENT-FOOTER', 'TABLE-FOOTER', 'MAT-TOOLTIP-COMPONENT'
                ]);
                const SKIP_ROLES = new Set(['button', 'tooltip', 'menu', 'menuitem']);
                const SKIP_SEL = '.cdk-visually-hidden, .screen-reader-only, .sr-only, .overflow-menu-button, .table-footer, .export-sheets-button, .katex-mathml, .buttons, mat-tooltip-component';
                const KEEP_TAGS = new Set([
                    'h1', 'h2', 'h3', 'h4', 'h5', 'h6',
                    'p', 'ul', 'ol', 'li', 'blockquote', 'hr', 'br',
                    'strong', 'b', 'em', 'i', 'u', 's', 'del', 'ins', 'mark',
                    'code', 'sub', 'sup',
                    'thead', 'tbody', 'tfoot', 'tr', 'th', 'td',
                    'dl', 'dt', 'dd'
                ]);
                const EMPTY_OK = new Set(['hr', 'br']);
                const BOLD_PARENTS = new Set(['strong', 'b', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'th']);
                const ITALIC_PARENTS = new Set(['em', 'i']);
                const IGNORE_LANG = /^(copy|copy code|copiar|copiar código|code|download|run|share|more|more options)$/i;

                function extractCodeLang(container) {
                    if (!container || !container.querySelectorAll) return '';
                    const els = container.querySelectorAll('.code-block-decoration span, .code-block-header span, [class*="language"]');
                    for (const el of els) {
                        const raw = (el.textContent || '').trim();
                        if (!raw || raw.length > 32) continue;
                        if (IGNORE_LANG.test(raw)) continue;
                        if (/^language-/i.test(el.className || '')) {
                            const m = String(el.className).match(/language-([A-Za-z0-9_+#.-]+)/i);
                            if (m && m[1]) return m[1];
                        }
                        if (/^[A-Za-z0-9_+#.-]+$/.test(raw)) return raw;
                    }
                    return '';
                }

                function trimSingleOuterNewline(s) {
                    let out = String(s || '').replace(/\\r\\n/g, '\\n').replace(/\\r/g, '\\n');
                    if (out.startsWith('\\n')) out = out.slice(1);
                    if (out.endsWith('\\n')) out = out.slice(0, -1);
                    return out;
                }

                function shouldSkipEl(el) {
                    const tag = (el.tagName || '').toUpperCase();
                    if (SKIP_TAGS.has(tag)) return true;
                    const role = (el.getAttribute && (el.getAttribute('role') || '')).toLowerCase();
                    if (role && SKIP_ROLES.has(role)) return true;
                    if (el.matches) {
                        try {
                            if (el.matches(SKIP_SEL)) return true;
                        } catch (_) {}
                    }
                    if (el.getAttribute && el.getAttribute('aria-hidden') === 'true') {
                        const inKatex = el.closest && (el.closest('.katex-html') || el.closest('.katex'));
                        if (!inKatex) return true;
                    }
                    try {
                        const cs = getComputedStyle(el);
                        if (cs.display === 'none' || cs.visibility === 'hidden') return true;
                    } catch (_) {}
                    return false;
                }

                function childNodesOf(el) {
                    if (el.tagName === 'SLOT' && el.assignedNodes) {
                        const assigned = el.assignedNodes({ flatten: true });
                        if (assigned && assigned.length > 0) return assigned;
                    }
                    if (el.shadowRoot && el.shadowRoot.childNodes && el.shadowRoot.childNodes.length > 0) {
                        return el.shadowRoot.childNodes;
                    }
                    return el.childNodes;
                }

                function serializeChildren(node, ctx) {
                    let out = '';
                    const kids = childNodesOf(node);
                    for (const child of kids) {
                        out += serializeNode(child, ctx);
                    }
                    return out;
                }

                function hasVisibleContent(html) {
                    const stripped = html.replace(/<[^>]*>/g, '').replace(/&nbsp;/gi, ' ').trim();
                    return stripped.length > 0 || /<(hr|br)\\b/i.test(html);
                }

                function serializeNode(node, ctx) {
                    if (!node) return '';
                    if (node.nodeType === 3) {
                        return escapeHtml(node.nodeValue || '');
                    }
                    if (node.nodeType !== 1) return '';
                    const el = node;
                    if (shouldSkipEl(el)) return '';

                    const tag = (el.tagName || '').toLowerCase();

                    if (tag === 'code-block' || (el.classList && el.classList.contains('code-block'))) {
                        const pre = (el.querySelector && el.querySelector('pre')) || (el.shadowRoot && el.shadowRoot.querySelector('pre'));
                        if (pre) {
                            const lang = extractCodeLang(el);
                            const codeEl = pre.querySelector('code') || pre;
                            const codeText = trimSingleOuterNewline(codeEl.textContent || '');
                            const langHtml = lang ? '<div class="code-lang">' + escapeHtml(lang) + '</div>' : '';
                            return '<div class="code-block">' + langHtml + '<pre><code>' + escapeHtml(codeText) + '</code></pre></div>';
                        }
                    }

                    if (tag === 'pre') {
                        const codeEl = el.querySelector('code') || el;
                        const codeText = trimSingleOuterNewline(codeEl.textContent || '');
                        return '<div class="code-block"><pre><code>' + escapeHtml(codeText) + '</code></pre></div>';
                    }

                    if (tag === 'table') {
                        const inner = serializeChildren(el, ctx);
                        if (!hasVisibleContent(inner)) return '';
                        return '<div class="table-wrap"><table>' + inner + '</table></div>';
                    }

                    if (tag === 'a') {
                        const inner = serializeChildren(el, ctx);
                        if (!hasVisibleContent(inner)) return '';
                        const href = (el.getAttribute && el.getAttribute('href')) || '';
                        const titleAttr = href ? ' title="' + escapeHtml(href) + '"' : '';
                        return '<span class="link"' + titleAttr + '>' + inner + '</span>';
                    }

                    if (KEEP_TAGS.has(tag)) {
                        if (EMPTY_OK.has(tag)) return '<' + tag + '>';
                        const nextCtx = {
                            inCode: ctx.inCode || tag === 'code',
                            inBold: ctx.inBold || BOLD_PARENTS.has(tag),
                            inItalic: ctx.inItalic || ITALIC_PARENTS.has(tag),
                        };
                        const inner = serializeChildren(el, nextCtx);
                        if (tag === 'td' || tag === 'th') {
                            let attrs = '';
                            const cs = parseInt((el.getAttribute && el.getAttribute('colspan')) || '1', 10);
                            const rs = parseInt((el.getAttribute && el.getAttribute('rowspan')) || '1', 10);
                            if (cs > 1) attrs += ' colspan="' + cs + '"';
                            if (rs > 1) attrs += ' rowspan="' + rs + '"';
                            return '<' + tag + attrs + '>' + inner + '</' + tag + '>';
                        }
                        if (tag === 'tr') {
                            return '<tr>' + inner + '</tr>';
                        }
                        if (!hasVisibleContent(inner)) return '';
                        return '<' + tag + '>' + inner + '</' + tag + '>';
                    }

                    // Generic containers / spans / custom elements
                    let addBold = false;
                    let addItalic = false;
                    if (!ctx.inCode && tag === 'span') {
                        try {
                            const cs = getComputedStyle(el);
                            const fw = cs.fontWeight;
                            if (!ctx.inBold && (fw === 'bold' || parseInt(fw, 10) >= 600)) addBold = true;
                            if (!ctx.inItalic && cs.fontStyle === 'italic') addItalic = true;
                        } catch (_) {}
                    }
                    const nextCtx = {
                        inCode: ctx.inCode,
                        inBold: ctx.inBold || addBold,
                        inItalic: ctx.inItalic || addItalic,
                    };
                    let inner = serializeChildren(el, nextCtx);
                    if (!hasVisibleContent(inner)) return inner;
                    if (addItalic) inner = '<em>' + inner + '</em>';
                    if (addBold) inner = '<strong>' + inner + '</strong>';
                    return inner;
                }

                function pickLastResponseEl() {
                    if (!enterprise) {
                        const nodes = document.querySelectorAll('model-response message-content, model-response .markdown, message-content');
                        let last = null;
                        for (const n of nodes) {
                            const t = (n.innerText || '').trim();
                            if (t) last = n;
                        }
                        return last;
                    }
                    const sel = 'ucs-markdown, ucs-response-markdown, .markdown, .markdown-content, [class*="markdown" i], message-content';
                    let last = null;
                    function collect(root) {
                        if (!root) return;
                        for (const el of root.querySelectorAll(sel)) {
                            if (el.closest('button, [role="button"], .ProseMirror, [aria-busy="true"], [class*="user" i], [class*="query" i], [class*="prompt" i]')) continue;
                            const t = (el.innerText || '').trim();
                            if (!t) continue;
                            const low = t.toLowerCase();
                            if (low === 'thumb up' || low === 'thumb down' || low === 'thumb_up' || low === 'thumb_down') continue;
                            last = el;
                        }
                        for (const host of root.querySelectorAll('*')) {
                            if (host.tagName.includes('-') && host.shadowRoot) {
                                collect(host.shadowRoot);
                            }
                        }
                    }
                    collect(document);
                    return last;
                }

                const target = pickLastResponseEl();
                if (!target) return null;
                const text = (target.innerText || '').trim();
                if (!text) return null;
                const html = serializeChildren(target, { inCode: false, inBold: false, inItalic: false }).trim();
                return { text, html };
            }""",
            bool(enterprise),
        )

    @staticmethod
    def _get_last_code_rich(page) -> dict | None:
        return page.evaluate(
            """() => {
                function escapeHtml(s) {
                    return String(s || '')
                        .replace(/&/g, '&amp;')
                        .replace(/</g, '&lt;')
                        .replace(/>/g, '&gt;')
                        .replace(/"/g, '&quot;');
                }
                const IGNORE_LANG = /^(copy|copy code|copiar|copiar código|code|download|run|share|more|more options)$/i;
                function extractCodeLang(el) {
                    const container = el && el.closest ? el.closest('code-block, .code-block') : null;
                    if (!container || !container.querySelectorAll) return '';
                    const els = container.querySelectorAll('.code-block-decoration span, .code-block-header span, [class*="language"]');
                    for (const span of els) {
                        const raw = (span.textContent || '').trim();
                        if (!raw || raw.length > 32) continue;
                        if (IGNORE_LANG.test(raw)) continue;
                        if (/^[A-Za-z0-9_+#.-]+$/.test(raw)) return raw;
                    }
                    return '';
                }
                function collect(root, out) {
                    if (!root) return;
                    const seenPres = new Set();
                    const blocks = root.querySelectorAll('pre code, code-block code, .code-block code');
                    for (const b of blocks) {
                        const t = (b.innerText || '').trim();
                        if (t) {
                            out.push({ text: t, el: b });
                            const p = b.closest('pre');
                            if (p) seenPres.add(p);
                        }
                    }
                    const pres = root.querySelectorAll('code-block pre, .code-block pre, pre');
                    for (const p of pres) {
                        if (seenPres.has(p)) continue;
                        const t = (p.innerText || '').trim();
                        if (t) out.push({ text: t, el: p });
                    }
                    for (const el of root.querySelectorAll('*')) {
                        if (el.shadowRoot) collect(el.shadowRoot, out);
                    }
                }
                const out = [];
                collect(document, out);
                if (!out.length) return null;
                const last = out[out.length - 1];
                const lang = extractCodeLang(last.el);
                const langHtml = lang ? '<div class="code-lang">' + escapeHtml(lang) + '</div>' : '';
                const html = '<div class="code-block">' + langHtml + '<pre><code>' + escapeHtml(last.text) + '</code></pre></div>';
                return { text: last.text, html };
            }"""
        )

    def ensure(self, data: dict) -> dict:
        print(f"DEBUG: CDP action started: ensure, data: {data}")
        start_time = time.time()

        companion = data.get("companion", "gemini")
        activate = bool(data.get("activate", False))
        new_tab = bool(data.get("new_tab", False))
        skip_os_activate = bool(data.get("skip_os_activate", False))
        active_title = (data.get("active_title") or "").strip()
        target_id = (data.get("target_id") or "").strip()
        page = self._find_or_open_page(companion, launch_if_down=bool(data.get("launch_if_down", False)), new_tab=new_tab, minimized=not activate, active_title=active_title, target_id=target_id)
        if companion.strip().lower() in ("gemini", "enterprise", "geminienterprise"):
            self._ensure_full_width(page)
        page_title = ""
        if activate:
            hwnd = self._focus_cdp_window(page, skip_os_activate=skip_os_activate)
            if companion.strip().lower() not in ("whatsapp", "wa", "teams", "msteams"):
                self._focus_composer_fast(page, timeout_s=6.0)
            try:
                page_title = page.title() or ""
            except Exception:
                pass
        else:
            try:
                page_title = page.title() or ""
            except Exception:
                pass
            hwnd = self._find_cdp_chrome_hwnd(page_title)

        print(f"DEBUG: CDP action completed: ensure, took: {time.time() - start_time:.2f}s")
        return {"ok": True, "url": page.url, "title": page_title, "hwnd": hwnd, "target_id": self._get_page_target_id(page)}

    def warmup_full_width(self, _data: dict | None = None) -> dict:
        if not self._is_cdp_up():
            return {"ok": False, "skipped": True}
        browser = self._connect(launch_if_down=False)
        applied = 0
        for ctx in list(browser.contexts):
            for page in list(ctx.pages):
                try:
                    if not page.is_closed() and self._ensure_full_width(page):
                        applied += 1
                except Exception:
                    pass
        return {"ok": True, "applied": applied}

    def _toggle_image_gen(self, page, enterprise: bool) -> bool:
        for engaged_sel in [
            'button[aria-label*="Deselect Create image" i]',
            'button[aria-label*="Remove Create image" i]',
            'button[aria-label*="Remover Criar imagem" i]',
        ]:
            try:
                if page.locator(engaged_sel).locator("visible=true").count() > 0:
                    return True
            except Exception:
                pass
        selectors = [
            'button[aria-label*="Upload & tools" i]',
            'button:has-text("Tools")',
            'button:has-text("Select tools")',
            'button[aria-label*="Tools" i]',
        ]
        item_selectors = [
            'text="Create image"',
            'text="Create images"',
            'text="Criar imagem"',
            '[role="menuitem"]:has-text("Create image")',
            '[role="menuitemcheckbox"]:has-text("Create image")',
            'button:has-text("Create image")',
            '[role="menuitem"]:has-text("Criar imagem")',
            'button:has-text("Criar imagem")',
        ]
        for sel in selectors:
            try:
                btn = page.locator(sel).locator("visible=true").first
                if btn.count() > 0:
                    btn.click()
                    time.sleep(0.25)
                    for item_sel in item_selectors:
                        item = page.locator(item_sel).locator("visible=true").first
                        if item.count() > 0:
                            item.click()
                            return True
                    try:
                        more_btn = page.locator('button:has-text("More tools"), [role="menuitem"]:has-text("More tools")').locator("visible=true").first
                        if more_btn.count() > 0:
                            more_btn.click()
                            time.sleep(0.25)
                            for item_sel in item_selectors:
                                item = page.locator(item_sel).locator("visible=true").first
                                if item.count() > 0:
                                    item.click()
                                    return True
                    except Exception:
                        pass
            except Exception:
                pass
        return False

    def _attach_files(self, page, files: list[str], enterprise: bool = False) -> bool:
        valid = [f for f in files if f and os.path.isfile(f)]
        if files and not valid:
            return False
        if not valid:
            return True
        # 1a. Enterprise: target the visible ucs-search-bar's hidden input[type=file]
        if enterprise:
            try:
                bars = page.locator("ucs-search-bar")
                bar_count = bars.count()
                for idx in range(bar_count):
                    bar = bars.nth(idx)
                    try:
                        box = bar.bounding_box()
                        if not box or box.get("width", 0) <= 0 or box.get("height", 0) <= 0:
                            continue
                        inp = bar.locator('input[type="file"]').first
                        if inp.count() > 0:
                            inp.set_input_files(valid)
                            time.sleep(0.4)
                            return True
                    except Exception:
                        continue
            except Exception:
                pass
        # 1b. Try direct hidden input[type=file] or hidden-local-file-upload-button
        try:
            inp = page.locator('input[type="file"]').first
            if inp.count() > 0:
                inp.set_input_files(valid)
                time.sleep(0.4)
                return True
        except Exception:
            pass
        # 2. Try 2-step "Upload & tools" (+) menu -> "Upload files" (Consumer Gemini / Enterprise)
        for trigger_sel in [
            'button[aria-label*="Upload & tools" i]',
            'button[aria-label*="Open upload" i]',
            'button[aria-label*="Add file" i]',
            '#file-picker-button',
        ]:
            try:
                trig = page.locator(trigger_sel).locator("visible=true").first
                if trig.count() > 0:
                    trig.click()
                    time.sleep(0.25)
                    for item_sel in [
                        'button[aria-label*="Upload files" i]',
                        'button:has-text("Upload files")',
                        '[role="menuitem"]:has-text("Upload files")',
                        'md-menu-item[data-aria-label*="Upload files" i]',
                        '[aria-label*="Upload files" i]',
                        'md-menu-item:has-text("Upload files")',
                    ]:
                        item = page.locator(item_sel).locator("visible=true").first
                        if item.count() > 0:
                            with page.expect_file_chooser(timeout=3000) as fc_info:
                                item.click()
                            fc_info.value.set_files(valid)
                            time.sleep(0.5)
                            return True
            except Exception:
                pass
        # 3. Direct upload button fallback (Enterprise / older UI)
        for sel in ['button.hidden-local-file-upload-button', 'button[aria-label*="Upload" i]', 'button[aria-label*="Add file" i]']:
            try:
                btn = page.locator(sel).first
                if btn.count() > 0:
                    with page.expect_file_chooser(timeout=3000) as fc_info:
                        btn.click(force=True)
                    fc_info.value.set_files(valid)
                    time.sleep(0.5)
                    return True
            except Exception:
                pass
        return False

    @staticmethod
    def _inspect_upload_state(page, enterprise: bool = False) -> dict | None:
        try:
            return page.evaluate(
                """(enterprise) => {
                    function isVisible(el) {
                        if (!el || el.nodeType !== 1) return false;
                        const r = el.getBoundingClientRect();
                        if (r.width <= 0 || r.height <= 0) return false;
                        const cs = getComputedStyle(el);
                        return cs.display !== 'none' && cs.visibility !== 'hidden';
                    }
                    function parentAcrossShadow(el) {
                        if (!el) return null;
                        if (el.parentElement) return el.parentElement;
                        const root = el.getRootNode ? el.getRootNode() : null;
                        return (root && root.host) ? root.host : null;
                    }
                    function isInNavOrAside(el) {
                        let cur = el;
                        while (cur) {
                            if (cur.nodeType === 1) {
                                const tag = (cur.tagName || '').toLowerCase();
                                const role = (cur.getAttribute && cur.getAttribute('role') || '').toLowerCase();
                                if (tag === 'conversations-list' || tag === 'nav' || tag === 'aside' || role === 'navigation') {
                                    return true;
                                }
                            }
                            cur = parentAcrossShadow(cur);
                        }
                        return false;
                    }
                    function isInComposerScope(el) {
                        let cur = el;
                        while (cur) {
                            if (cur.nodeType === 1) {
                                const tag = (cur.tagName || '').toLowerCase();
                                if (tag === 'ucs-search-bar' || tag === 'input-container') return true;
                                if (cur.classList && (cur.classList.contains('omnibar') || cur.classList.contains('files-container'))) {
                                    return true;
                                }
                            }
                            cur = parentAcrossShadow(cur);
                        }
                        return false;
                    }
                    function isElementDisabled(el) {
                        if (!el) return false;
                        if (el.disabled === true || el.hasAttribute('disabled') || el.getAttribute('aria-disabled') === 'true') {
                            return true;
                        }
                        const root = el.getRootNode ? el.getRootNode() : null;
                        const host = root && root.host ? root.host : null;
                        if (host && (host.disabled === true || host.hasAttribute('disabled') || host.getAttribute('aria-disabled') === 'true')) {
                            return true;
                        }
                        const innerBtn = el.shadowRoot ? el.shadowRoot.querySelector('button') : null;
                        if (innerBtn && (innerBtn.disabled === true || innerBtn.hasAttribute('disabled') || innerBtn.getAttribute('aria-disabled') === 'true')) {
                            return true;
                        }
                        return false;
                    }

                    // 1. Enterprise ucs-search-bar API
                    let enterpriseApi = false;
                    let sbFiles = [];
                    let sbBlockSubmit = false;
                    let uploadStatusText = '';
                    let chosenSb = null;
                    let fallbackSb = null;
                    function findSearchBar(root) {
                        if (!root) return;
                        for (const el of root.querySelectorAll('ucs-search-bar')) {
                            if (!fallbackSb) fallbackSb = el;
                            if (isVisible(el) && !chosenSb) chosenSb = el;
                        }
                        for (const el of root.querySelectorAll('*')) {
                            if (el.shadowRoot) findSearchBar(el.shadowRoot);
                        }
                    }
                    findSearchBar(document);
                    const sb = chosenSb || fallbackSb;
                    if (sb) {
                        if (Array.isArray(sb.files)) {
                            enterpriseApi = true;
                            sbFiles = sb.files.map(f => ({
                                name: String((f && f.name) || ''),
                                uploaded: Boolean(f && f.uploaded),
                                error: (f && f.error) ? String(f.error.message || f.error) : '',
                                has_id: Boolean(f && f.id),
                            }));
                            sbBlockSubmit = Boolean(sb.blockSubmit);
                        }
                        if (sb.shadowRoot) {
                            const stEl = sb.shadowRoot.querySelector('.upload-status');
                            if (stEl) uploadStatusText = (stEl.textContent || '').trim();
                        }
                    }

                    // 2. Busy / progress indicators
                    const busySel =
                        'mat-progress-spinner, mat-progress-bar, mat-spinner, ' +
                        'md-circular-progress, md-linear-progress, ' +
                        '[role="progressbar"], [aria-busy="true"], .uploading, ' +
                        '[class*="spinner" i], [class*="progressbar" i]';
                    let busy = false;
                    let composerBusy = false;
                    function scanBusy(root) {
                        if (!root) return;
                        for (const el of root.querySelectorAll(busySel)) {
                            if (isInNavOrAside(el)) continue;
                            if (isVisible(el)) {
                                busy = true;
                                if (isInComposerScope(el)) composerBusy = true;
                            }
                        }
                        for (const el of root.querySelectorAll('*')) {
                            if (el.shadowRoot) scanBusy(el.shadowRoot);
                        }
                    }
                    scanBusy(document);

                    // 3. Deduplicated attachment chips
                    const containerChipSel =
                        'ucs-file-chip, ucs-attachment, .files-container > *, ' +
                        'uploader-file-preview, file-preview, .file-preview, .attachment-chip, ' +
                        '[data-test-id*="file-preview" i], [data-test-id*="attachment" i], ' +
                        'button.new-file-preview-file';
                    const containerMatched = [];
                    function scanContainerChips(root) {
                        if (!root) return;
                        for (const el of root.querySelectorAll(containerChipSel)) {
                            if (isInNavOrAside(el) || !isVisible(el)) continue;
                            if (el.parentElement && el.parentElement.classList && el.parentElement.classList.contains('files-container')) {
                                const lbl = ((el.getAttribute('aria-label') || '') + ' ' + (el.getAttribute('data-aria-label') || '')).toLowerCase();
                                const tag = (el.tagName || '').toLowerCase();
                                if (lbl.includes('add file') || lbl.includes('scroll') || tag === 'ucs-file-picker-menu') continue;
                            }
                            containerMatched.push(el);
                        }
                        for (const el of root.querySelectorAll('*')) {
                            if (el.shadowRoot) scanContainerChips(el.shadowRoot);
                        }
                    }
                    scanContainerChips(document);

                    function dedupNodes(nodes) {
                        const set = new Set(nodes);
                        const kept = [];
                        for (const el of nodes) {
                            let hasMatchedAncestor = false;
                            let cur = parentAcrossShadow(el);
                            while (cur) {
                                if (set.has(cur)) {
                                    hasMatchedAncestor = true;
                                    break;
                                }
                                cur = parentAcrossShadow(cur);
                            }
                            if (!hasMatchedAncestor) kept.push(el);
                        }
                        return kept;
                    }

                    let finalChips = dedupNodes(containerMatched);
                    if (finalChips.length === 0) {
                        const removeSel =
                            'button[aria-label*="Remove" i], button[aria-label*="Remover" i], ' +
                            'button[aria-label*="Delete attachment" i], button[aria-label*="Remove file" i]';
                        const toolPillRe = /create image|criar imagem|deep research|canvas|tools|search|grounding|deselect/i;
                        const removeMatched = [];
                        function scanRemoveChips(root) {
                            if (!root) return;
                            for (const el of root.querySelectorAll(removeSel)) {
                                if (isInNavOrAside(el) || !isVisible(el)) continue;
                                const lbl = (el.getAttribute('aria-label') || '') + ' ' + (el.getAttribute('data-aria-label') || '');
                                if (toolPillRe.test(lbl)) continue;
                                removeMatched.push(el);
                            }
                            for (const el of root.querySelectorAll('*')) {
                                if (el.shadowRoot) scanRemoveChips(el.shadowRoot);
                            }
                        }
                        scanRemoveChips(document);
                        finalChips = dedupNodes(removeMatched);
                    }

                    const chipTexts = finalChips.map(el => {
                        const txt = (el.innerText || el.textContent || '');
                        const aria = el.getAttribute('aria-label') || '';
                        const dAria = el.getAttribute('data-aria-label') || '';
                        const title = el.getAttribute('title') || '';
                        return (txt + ' ' + aria + ' ' + dAria + ' ' + title).trim().toLowerCase();
                    });

                    // 4. Send/Submit button state
                    const sendSels = [
                        'md-filled-tonal-icon-button.send-button.submit:not(.stop)',
                        'md-icon-button.send-button.submit:not(.stop)',
                        'button.send-button:not(.stop)',
                        'button[aria-label^="Send" i]',
                        'button[aria-label^="Enviar" i]',
                        'button[aria-label*="Submit" i]',
                        'md-icon-button[aria-label*="Submit" i]',
                        'md-icon-button[aria-label*="Send" i]',
                        'md-filled-tonal-icon-button[data-aria-label*="Submit" i]',
                        'button[type="submit"]',
                    ];
                    let sawSend = false;
                    let sawDisabledSend = false;
                    const seenSend = new Set();
                    function scanSend(root) {
                        if (!root) return;
                        for (const sel of sendSels) {
                            for (const btn of root.querySelectorAll(sel)) {
                                if (seenSend.has(btn) || !isVisible(btn)) continue;
                                seenSend.add(btn);
                                const cls = (btn.className || '').toString().toLowerCase().split(/\\s+/);
                                const lbl = ((btn.getAttribute('aria-label') || '') + ' ' + (btn.getAttribute('data-aria-label') || '')).trim().toLowerCase();
                                if (cls.includes('stop') || lbl.startsWith('stop') || lbl.startsWith('interromper')) continue;
                                if (cls.includes('microphone') || lbl.includes('microphone')) continue;
                                if (btn.querySelector('mat-icon[data-mat-icon-name="stop"]')) continue;
                                sawSend = true;
                                if (isElementDisabled(btn)) sawDisabledSend = true;
                            }
                        }
                        for (const el of root.querySelectorAll('*')) {
                            if (el.shadowRoot) scanSend(el.shadowRoot);
                        }
                    }
                    scanSend(document);

                    // 5. Snackbar / alert upload errors
                    let snackbarError = '';
                    const errorRe = /fail|error|unable|cannot|couldn't|unsupported|limit|too large|falha|erro|não foi possível/i;
                    function scanErrors(root) {
                        if (!root || snackbarError) return;
                        for (const el of root.querySelectorAll('mwc-snackbar, ucs-luminous-snackbar, [role="alert"], .mdc-snackbar--open')) {
                            if (!isVisible(el)) continue;
                            const txt = (el.innerText || el.textContent || '').trim();
                            if (txt && errorRe.test(txt)) {
                                snackbarError = txt.slice(0, 200);
                                return;
                            }
                        }
                        for (const el of root.querySelectorAll('*')) {
                            if (el.shadowRoot) scanErrors(el.shadowRoot);
                        }
                    }
                    scanErrors(document);

                    return {
                        enterprise_api: enterpriseApi,
                        sb_files: sbFiles,
                        sb_block_submit: sbBlockSubmit,
                        upload_status_text: uploadStatusText,
                        busy: busy,
                        composer_busy: composerBusy,
                        chip_count: finalChips.length,
                        chip_texts: chipTexts,
                        saw_send: sawSend,
                        saw_disabled_send: sawDisabledSend,
                        snackbar_error: snackbarError,
                    };
                }""",
                bool(enterprise),
            )
        except Exception:
            return None

    @classmethod
    def _count_attachment_chips(cls, page) -> int:
        state = cls._inspect_upload_state(page, False)
        return int((state or {}).get("chip_count") or 0)

    @classmethod
    def _wait_for_upload_ready(
        cls,
        page,
        *,
        enterprise: bool = False,
        expected_files: list[str] | None = None,
        before_state: dict | None = None,
        timeout_s: float = 30.0,
        require_send_enabled: bool = False,
        hold_override_s: float | None = None,
    ) -> tuple[bool, str]:
        expected_names = [os.path.basename(f).lower() for f in (expected_files or []) if f]
        expected_count = len(expected_names)
        if expected_count == 0:
            return True, "no_files"

        before_sb_files = list((before_state or {}).get("sb_files") or [])
        before_sb_count = len(before_sb_files)
        before_sb_uploaded = sum(1 for f in before_sb_files if f.get("uploaded") and not f.get("error"))
        before_chips = int((before_state or {}).get("chip_count") or 0)

        time.sleep(0.25)
        start_ts = time.time()
        deadline = start_ts + timeout_s
        stable_since = 0.0
        saw_full_chips = False
        saw_chip_drop = False
        last_diag = "no_state"

        while time.time() < deadline:
            state = cls._inspect_upload_state(page, enterprise)
            if state is None:
                stable_since = 0.0
                time.sleep(0.2)
                continue

            elapsed = time.time() - start_ts
            chip_count = int(state.get("chip_count") or 0)
            busy = bool(state.get("busy"))
            saw_send = bool(state.get("saw_send"))
            saw_disabled_send = bool(state.get("saw_disabled_send"))
            send_ok = (not saw_disabled_send) and (not require_send_enabled or saw_send)
            snackbar_err = str(state.get("snackbar_error") or "").strip()

            if enterprise and state.get("enterprise_api"):
                sb_files = list(state.get("sb_files") or [])
                failed_files = [f.get("name") or "(unnamed)" for f in sb_files if f.get("error")]
                if failed_files:
                    return False, f"FILE_UPLOAD_FAILED: {', '.join(failed_files)}"

                delta_total = max(0, len(sb_files) - before_sb_count)
                all_uploading = sum(1 for f in sb_files if not f.get("uploaded") and not f.get("error"))
                all_uploaded = sum(1 for f in sb_files if f.get("uploaded") and not f.get("error"))
                new_uploaded = max(0, all_uploaded - before_sb_uploaded)

                if chip_count >= before_chips + expected_count:
                    saw_full_chips = True
                elif saw_full_chips:
                    saw_chip_drop = True
                    stable_since = 0.0

                hold_s = hold_override_s if hold_override_s is not None else (1.5 if saw_chip_drop else 0.8)
                upload_status_busy = (state.get("upload_status_text") or "").strip().lower().startswith("uploading:")
                sb_block_submit = bool(state.get("sb_block_submit"))
                chips_redraw_ok = (not saw_chip_drop) or (chip_count >= before_chips + expected_count)

                last_diag = (
                    f"uploaded={new_uploaded}/{expected_count}, delta={delta_total}, "
                    f"uploading={all_uploading}, chips={chip_count}, busy={busy}, "
                    f"block={sb_block_submit}, disabledSend={saw_disabled_send}"
                )

                is_ready = (
                    delta_total >= expected_count
                    and new_uploaded >= expected_count
                    and all_uploading == 0
                    and not busy
                    and not sb_block_submit
                    and not upload_status_busy
                    and send_ok
                    and chips_redraw_ok
                )
                if is_ready:
                    if stable_since <= 0.0:
                        stable_since = time.time()
                    if time.time() - stable_since >= hold_s:
                        return True, f"uploaded:{new_uploaded}/{expected_count}"
                else:
                    stable_since = 0.0

                if snackbar_err and delta_total < expected_count and elapsed >= 3.0:
                    return False, f"FILE_UPLOAD_FAILED: {snackbar_err}"
            else:
                chip_texts = [str(t or "").lower() for t in (state.get("chip_texts") or [])]
                used_idx: set[int] = set()
                matched_names = 0
                for name in expected_names:
                    stem, _ext = os.path.splitext(name)
                    for idx, txt in enumerate(chip_texts):
                        if idx in used_idx:
                            continue
                        if name in txt or (len(stem) >= 2 and stem in txt):
                            used_idx.add(idx)
                            matched_names += 1
                            break

                chips_ready = (chip_count >= before_chips + expected_count) or (matched_names >= expected_count)
                hold_s = hold_override_s if hold_override_s is not None else (1.5 if enterprise else 0.5)

                last_diag = (
                    f"chips={chip_count}/{before_chips + expected_count}, "
                    f"matched={matched_names}/{expected_count}, busy={busy}, "
                    f"sawSend={saw_send}, disabledSend={saw_disabled_send}"
                )

                if chips_ready and not busy and send_ok:
                    if stable_since <= 0.0:
                        stable_since = time.time()
                    if time.time() - stable_since >= hold_s:
                        return True, f"chips:{max(chip_count - before_chips, matched_names)}/{expected_count}"
                else:
                    stable_since = 0.0

                if snackbar_err and not chips_ready and elapsed >= 4.0:
                    return False, f"FILE_UPLOAD_FAILED: {snackbar_err}"

            time.sleep(0.2)

        return False, f"FILE_UPLOAD_TIMEOUT: {last_diag}"

    @classmethod
    def _wait_for_active_uploads_idle(cls, page, enterprise: bool, timeout_s: float = 25.0) -> tuple[bool, str]:
        state = cls._inspect_upload_state(page, enterprise)
        if state is None:
            return True, "idle"

        def _is_busy_state(st: dict) -> tuple[bool, str]:
            sb_files = list(st.get("sb_files") or [])
            failed = [f.get("name") or "(unnamed)" for f in sb_files if f.get("error")]
            if failed:
                return False, f"FILE_UPLOAD_FAILED: {', '.join(failed)}"
            all_uploading = sum(1 for f in sb_files if not f.get("uploaded") and not f.get("error"))
            upload_status_busy = (st.get("upload_status_text") or "").strip().lower().startswith("uploading:")
            active = (
                all_uploading > 0
                or bool(st.get("sb_block_submit"))
                or bool(st.get("composer_busy"))
                or upload_status_busy
            )
            diag = (
                f"uploading={all_uploading}, composer_busy={bool(st.get('composer_busy'))}, "
                f"block={bool(st.get('sb_block_submit'))}, disabledSend={bool(st.get('saw_disabled_send'))}"
            )
            return active, diag

        active, detail = _is_busy_state(state)
        if detail.startswith("FILE_UPLOAD_FAILED:"):
            return False, detail
        if not active:
            return True, "idle"

        deadline = time.time() + timeout_s
        stable_since = 0.0
        last_diag = detail
        while time.time() < deadline:
            st = cls._inspect_upload_state(page, enterprise)
            if st is None:
                stable_since = 0.0
                time.sleep(0.2)
                continue
            active, diag = _is_busy_state(st)
            if diag.startswith("FILE_UPLOAD_FAILED:"):
                return False, diag
            last_diag = diag
            if not active and not bool(st.get("saw_disabled_send")):
                if stable_since <= 0.0:
                    stable_since = time.time()
                if time.time() - stable_since >= 0.6:
                    return True, "idle"
            else:
                stable_since = 0.0
            time.sleep(0.2)

        return False, f"FILE_UPLOAD_TIMEOUT: {last_diag}"

    def _atomic_click_send_if_idle(self, page, enterprise: bool, allow_empty_text: bool = False) -> str:
        """Click Send/Submit atomically in JS only if not already generating and composer/attachments are non-empty."""
        return str(
            page.evaluate(
                """(args) => {
                    const { enterprise, allowEmptyText } = args;
                    function isVisible(el) {
                        const r = el.getBoundingClientRect();
                        if (r.width <= 0 || r.height <= 0) return false;
                        const cs = getComputedStyle(el);
                        return cs.display !== 'none' && cs.visibility !== 'hidden';
                    }
                    const stopSel =
                        'button.send-button.stop, ' +
                        'button[aria-label^="Stop" i], ' +
                        'button[aria-label^="Interromper" i], ' +
                        'mat-icon[data-mat-icon-name="stop"], ' +
                        '[aria-label="Stop streaming" i], ' +
                        '[aria-label="Stop generating" i], ' +
                        '[aria-label="Interromper transmissão" i]';
                    function hasStop(root) {
                        if (!root) return false;
                        for (const el of root.querySelectorAll(stopSel)) {
                            if (el.closest('conversations-list, [role="navigation"], nav, aside')) continue;
                            if (isVisible(el)) return true;
                        }
                        for (const el of root.querySelectorAll('*')) {
                            if (el.shadowRoot && hasStop(el.shadowRoot)) return true;
                        }
                        return false;
                    }
                    if (hasStop(document)) return 'already_generating';

                    // If composer is already empty (and no attachments), Enter already submitted — never click Send/Stop.
                    let composerText = '';
                    if (!enterprise) {
                        const comp = document.querySelector('rich-textarea .ql-editor, div[contenteditable="true"][role="textbox"], textarea');
                        if (comp) composerText = (comp.innerText || comp.value || '').trim();
                    } else {
                        function findText(root) {
                            if (!root) return '';
                            for (const ed of root.querySelectorAll('.ProseMirror, div[contenteditable="true"], textarea')) {
                                const t = (ed.innerText || ed.value || '').trim();
                                if (t) return t;
                            }
                            for (const el of root.querySelectorAll('*')) {
                                if (el.shadowRoot) {
                                    const t = findText(el.shadowRoot);
                                    if (t) return t;
                                }
                            }
                            return '';
                        }
                        composerText = findText(document);
                    }
                    if (!composerText && !allowEmptyText) return 'composer_empty';

                    const sendSels = [
                        'md-filled-tonal-icon-button.send-button.submit:not(.stop):not([disabled])',
                        'md-icon-button.send-button.submit:not(.stop):not([disabled])',
                        'button.send-button:not(.stop):not([disabled])',
                        'button[aria-label^="Send" i]:not([disabled])',
                        'button[aria-label^="Enviar" i]:not([disabled])',
                        'button[aria-label*="Submit" i]:not([disabled])',
                        'md-icon-button[aria-label*="Submit" i]:not([disabled])',
                        'md-icon-button[aria-label*="Send" i]:not([disabled])',
                        'md-filled-tonal-icon-button[data-aria-label*="Submit" i]:not([disabled])',
                        'button[type="submit"]:not([disabled])',
                    ];
                    function findAndClick(root) {
                        if (!root) return '';
                        for (const sel of sendSels) {
                            for (const btn of root.querySelectorAll(sel)) {
                                if (!isVisible(btn)) continue;
                                if (btn.disabled || btn.hasAttribute('disabled') || btn.getAttribute('aria-disabled') === 'true') continue;
                                const host = btn.getRootNode && btn.getRootNode().host;
                                if (host && (host.disabled || host.hasAttribute('disabled') || host.getAttribute('aria-disabled') === 'true')) continue;
                                const innerBtn = btn.shadowRoot ? btn.shadowRoot.querySelector('button') : null;
                                if (innerBtn && (innerBtn.disabled || innerBtn.hasAttribute('disabled') || innerBtn.getAttribute('aria-disabled') === 'true')) continue;
                                const cls = (btn.className || '').toString().toLowerCase().split(/\\s+/);
                                const lbl = ((btn.getAttribute('aria-label') || '') + ' ' + (btn.getAttribute('data-aria-label') || '')).trim().toLowerCase();
                                if (cls.includes('stop') || lbl.startsWith('stop') || lbl.startsWith('interromper')) {
                                    return 'stop_found';
                                }
                                if (cls.includes('microphone') || lbl.includes('microphone')) {
                                    continue;
                                }
                                if (btn.querySelector('mat-icon[data-mat-icon-name="stop"]')) {
                                    return 'stop_found';
                                }
                                btn.click();
                                return 'clicked';
                            }
                        }
                        for (const el of root.querySelectorAll('*')) {
                            if (el.shadowRoot) {
                                const res = findAndClick(el.shadowRoot);
                                if (res) return res;
                            }
                        }
                        return '';
                    }
                    return findAndClick(document) || 'not_found';
                }""",
                {"enterprise": enterprise, "allowEmptyText": allow_empty_text},
            )
        )

    @staticmethod
    def _insert_text_in_composer(page, composer, text: str, clear: bool = False) -> bool:
        inserted = False
        try:
            inserted = bool(
                composer.evaluate(
                    """async (el, payload) => {
                        const { text, clear } = payload;
                        if (el && !el.isContentEditable && el.shadowRoot) {
                            const inner = el.shadowRoot.querySelector('.ProseMirror, [contenteditable="true"], textarea, input');
                            if (inner) el = inner;
                        }
                        el.focus();
                        const isInput = el.tagName === 'TEXTAREA' || el.tagName === 'INPUT';
                        if (clear) {
                            if (isInput) {
                                el.value = '';
                                el.dispatchEvent(new Event('input', { bubbles: true }));
                            } else {
                                const sel = window.getSelection();
                                const range = document.createRange();
                                range.selectNodeContents(el);
                                sel.removeAllRanges();
                                sel.addRange(range);
                                document.execCommand('delete', false, null);
                            }
                        }
                        if (!text) return true;
                        if (isInput) {
                            const start = el.selectionStart ?? el.value.length;
                            const end = el.selectionEnd ?? el.value.length;
                            el.setRangeText(text, start, end, 'end');
                            el.dispatchEvent(new Event('input', { bubbles: true }));
                            return (el.value || '').trim().length > 0;
                        }
                        const sel = window.getSelection();
                        const range = document.createRange();
                        range.selectNodeContents(el);
                        range.collapse(false);
                        sel.removeAllRanges();
                        sel.addRange(range);
                        document.execCommand('insertText', false, text);
                        if ((el.innerText || el.textContent || '').trim().length > 0)
                            return true;
                        // Lexical editors (e.g. WhatsApp Web) commit execCommand('insertText')
                        // asynchronously on the next microtask/frame; wait briefly before falling back.
                        await new Promise(r => setTimeout(r, 80));
                        if ((el.innerText || el.textContent || '').trim().length > 0)
                            return true;
                        try {
                            const dt = new DataTransfer();
                            dt.setData('text/plain', text);
                            el.dispatchEvent(new ClipboardEvent('paste', {
                                clipboardData: dt,
                                bubbles: true,
                                cancelable: true
                            }));
                            await new Promise(r => setTimeout(r, 80));
                        } catch (e) {}
                        return ((el.innerText || el.textContent || el.value || '').trim().length > 0);
                    }""",
                    {"text": text, "clear": clear},
                )
            )
        except Exception:
            inserted = False

        if not inserted and (text or clear):
            target = composer
            try:
                inner_loc = composer.locator('.ProseMirror, [contenteditable="true"], textarea').first
                if inner_loc.count() > 0:
                    target = inner_loc
            except Exception:
                pass
            try:
                target.focus(timeout=2000)
            except Exception:
                try:
                    target.click(timeout=2000, force=True)
                except Exception:
                    pass
            if clear:
                page.keyboard.press("Control+A")
                page.keyboard.press("Backspace")
                time.sleep(0.03)
            if text:
                page.keyboard.insert_text(text)
        if not (text or "").strip():
            return True
        try:
            if (composer.inner_text(timeout=1500) or "").strip():
                return True
        except Exception:
            pass
        try:
            return bool(composer.evaluate("""el => {
                if (el && !el.isContentEditable && el.shadowRoot) {
                    const inner = el.shadowRoot.querySelector('.ProseMirror, [contenteditable="true"], textarea, input');
                    if (inner) el = inner;
                }
                return ((el.innerText || el.value || el.textContent || '').trim().length > 0);
            }"""))
        except Exception:
            return False

    def _submit_and_confirm_start(self, page, enterprise: bool, has_attachments: bool = False) -> tuple[bool, int]:
        reply_count_before = len(self._get_response_texts(page, enterprise))

        # Prefer atomic JS Send-button click first: works reliably even when Chrome is minimized/unfocused.
        click_res = "not_found"
        btn_deadline = time.time() + (4.0 if has_attachments else 0.45)
        while time.time() < btn_deadline:
            click_res = self._atomic_click_send_if_idle(page, enterprise, allow_empty_text=has_attachments)
            if click_res in ("already_generating", "stop_found"):
                return True, reply_count_before
            if click_res == "composer_empty":
                if self._has_stop_button(page) or len(self._get_response_texts(page, enterprise)) > reply_count_before:
                    return True, reply_count_before
                return False, reply_count_before
            if click_res == "clicked":
                deadline = time.time() + 2.5
                while time.time() < deadline:
                    if self._has_stop_button(page) or len(self._get_response_texts(page, enterprise)) > reply_count_before:
                        return True, reply_count_before
                    time.sleep(0.08)
                return True, reply_count_before
            time.sleep(0.04)

        # Fallback: keyboard Enter (e.g. if a UI variant uses a non-matching Send button).
        page.keyboard.press("Enter")
        deadline = time.time() + 1.5
        while time.time() < deadline:
            if self._has_stop_button(page) or len(self._get_response_texts(page, enterprise)) > reply_count_before:
                return True, reply_count_before
            time.sleep(0.1)
        return False, reply_count_before

    def paste(self, data: dict) -> dict:
        print(f"DEBUG: CDP action started: paste, data: {data}")
        start_time = time.time()
        
        companion = data.get("companion", "gemini")
        enterprise = companion.strip().lower() in ("enterprise", "geminienterprise")
        text = data.get("text", "") or ""
        files = data.get("files") or []
        submit = bool(data.get("submit", False))
        clear = bool(data.get("clear", False))
        image_gen = bool(data.get("image_gen", False))
        active_title = (data.get("active_title") or "").strip()
        target_id = (data.get("target_id") or "").strip()

        page = self._find_or_open_page(companion, launch_if_down=bool(data.get("launch_if_down", False)), new_tab=False, minimized=True, active_title=active_title, target_id=target_id)
        resolved_tid = self._get_page_target_id(page)
        composer = self._find_composer(page, timeout_s=12.0)
        if composer is None:
            if self._is_auth_page(page):
                return {"ok": False, "error": "AUTH_REQUIRED"}
            return {"ok": False, "error": f"COMPOSER_NOT_FOUND on {page.url}"}

        if image_gen:
            self._toggle_image_gen(page, enterprise)
            time.sleep(0.2)

        valid_files = [f for f in files if f and os.path.isfile(f)]
        if files and not valid_files:
            return {"ok": False, "error": "FILE_NOT_FOUND"}

        before_state = {}
        if valid_files:
            before_state = self._inspect_upload_state(page, enterprise) or {}
            if not self._attach_files(page, valid_files, enterprise=enterprise):
                return {"ok": False, "error": "FILE_ATTACH_FAILED"}
            upload_timeout_s = min(60.0, max(25.0, 15.0 + len(valid_files) * 4.0))
            upload_ok, upload_detail = self._wait_for_upload_ready(
                page,
                enterprise=enterprise,
                expected_files=valid_files,
                before_state=before_state,
                timeout_s=upload_timeout_s,
                require_send_enabled=False,
            )
            if not upload_ok:
                print(f"DEBUG: CDP paste aborted — upload wait failed: {upload_detail}")
                return {"ok": False, "error": upload_detail}
            fresh_composer = self._find_composer(page, timeout_s=4.0)
            if fresh_composer is not None:
                composer = fresh_composer

        inserted = self._insert_text_in_composer(page, composer, text, clear=clear)
        if text.strip() and not inserted:
            return {"ok": False, "error": "PASTE_FAILED"}

        if submit:
            if valid_files:
                ready_ok, ready_detail = self._wait_for_upload_ready(
                    page,
                    enterprise=enterprise,
                    expected_files=valid_files,
                    before_state=before_state,
                    timeout_s=6.0,
                    require_send_enabled=True,
                    hold_override_s=0.2,
                )
                if not ready_ok:
                    print(f"DEBUG: CDP submit aborted — post-paste upload check failed: {ready_detail}")
                    return {"ok": False, "error": ready_detail}
            started, reply_count_before = self._submit_and_confirm_start(page, enterprise, has_attachments=bool(valid_files))
            print(f"DEBUG: CDP action completed: paste (with submit), took: {time.time() - start_time:.2f}s")
            return {
                "ok": True,
                "submitted": True,
                "started": started,
                "reply_count_before": reply_count_before,
                "hwnd": self._find_cdp_chrome_hwnd(),
                "target_id": resolved_tid,
            }

        print(f"DEBUG: CDP action completed: paste, took: {time.time() - start_time:.2f}s")
        return {"ok": True, "submitted": False, "hwnd": self._find_cdp_chrome_hwnd(), "target_id": resolved_tid}

    def submit(self, data: dict) -> dict:
        companion = data.get("companion", "gemini")
        enterprise = companion.strip().lower() in ("enterprise", "geminienterprise")
        active_title = (data.get("active_title") or "").strip()
        target_id = (data.get("target_id") or "").strip()
        page = self._find_or_open_page(companion, launch_if_down=False, active_title=active_title, target_id=target_id)
        resolved_tid = self._get_page_target_id(page)
        composer = self._find_composer(page, timeout_s=5.0)
        if composer is None and self._is_auth_page(page):
            return {"ok": False, "error": "AUTH_REQUIRED"}
        idle_ok, idle_detail = self._wait_for_active_uploads_idle(page, enterprise, timeout_s=25.0)
        if not idle_ok:
            return {"ok": False, "error": idle_detail}
        if composer is not None:
            try:
                composer.evaluate("el => el.focus()")
            except Exception:
                pass
        started, reply_count_before = self._submit_and_confirm_start(page, enterprise)
        return {"ok": True, "started": started, "reply_count_before": reply_count_before, "target_id": resolved_tid}

    def status(self, data: dict) -> dict:
        companion = data.get("companion", "gemini")
        enterprise = companion.strip().lower() in ("enterprise", "geminienterprise")
        active_title = (data.get("active_title") or "").strip()
        target_id = (data.get("target_id") or "").strip()
        page = self._find_or_open_page(companion, launch_if_down=False, active_title=active_title, target_id=target_id)
        resolved_tid = self._get_page_target_id(page)
        generating = self._has_stop_button(page)
        replies = self._get_response_texts(page, enterprise)
        composer_text = ""
        try:
            composer = self._find_composer(page, timeout_s=1.5)
            if composer is not None:
                composer_text = (composer.inner_text() or "").strip()
                if not composer_text:
                    composer_text = (
                        composer.evaluate(
                            """el => {
                                if (el && !el.isContentEditable && el.shadowRoot) {
                                    const inner = el.shadowRoot.querySelector('.ProseMirror, [contenteditable="true"], textarea, input');
                                    if (inner) el = inner;
                                }
                                return (el.innerText || el.value || el.textContent || '').trim();
                            }"""
                        )
                        or ""
                    )
        except Exception:
            pass
        return {
            "ok": True,
            "generating": generating,
            "reply_count": len(replies),
            "last_reply_len": len(replies[-1]) if replies else 0,
            "composer_text": composer_text,
            "title": page.title(),
            "target_id": resolved_tid,
        }

    def copy_last(self, data: dict) -> dict:
        companion = data.get("companion", "gemini")
        enterprise = companion.strip().lower() in ("enterprise", "geminienterprise")
        kind = (data.get("kind") or "message").strip().lower()
        active_title = (data.get("active_title") or "").strip()
        target_id = (data.get("target_id") or "").strip()
        page = self._find_or_open_page(companion, launch_if_down=bool(data.get("launch_if_down", False)), new_tab=False, minimized=True, active_title=active_title, target_id=target_id)
        rich = self._get_last_code_rich(page) if kind == "code" else self._get_last_response_rich(page, enterprise)
        text = ""
        html = ""
        if isinstance(rich, dict):
            text = rich.get("text") or ""
            html = rich.get("html") or ""
        if not text:
            items = self._get_code_texts(page) if kind == "code" else self._get_response_texts(page, enterprise)
            if not items:
                return {"ok": False, "error": "NO_RESPONSE_FOUND"}
            text = items[-1]
        return {"ok": True, "text": text, "html": html, "target_id": self._get_page_target_id(page)}

    _NAVIGATE_RESPONSE_JS = """(args) => {
        const { enterprise, direction, topMargin } = args;
        const dir = direction < 0 ? -1 : 1;
        const margin = (typeof topMargin === 'number' && topMargin >= 0) ? topMargin : 20;

        function getParentAcrossShadow(el) {
            if (!el) return null;
            if (el.parentElement) return el.parentElement;
            const root = el.getRootNode ? el.getRootNode() : null;
            if (root && root.host) return root.host;
            return null;
        }

        function isDescendantAcrossShadow(ancestor, node) {
            let cur = node;
            while (cur) {
                if (cur === ancestor) return true;
                cur = getParentAcrossShadow(cur);
            }
            return false;
        }

        function isInsideExcluded(el) {
            let cur = el;
            while (cur) {
                if (cur.nodeType === 1) {
                    const tag = (cur.tagName || '').toUpperCase();
                    if (tag === 'NAV' || tag === 'ASIDE' || tag === 'CONVERSATIONS-LIST' || tag === 'USER-QUERY' || tag === 'UCS-USER-MESSAGE' || tag === 'RICH-TEXTAREA') {
                        return true;
                    }
                    if (cur.id === 'agent-search-prosemirror-editor') return true;
                    const role = (cur.getAttribute && cur.getAttribute('role')) || '';
                    if (role === 'navigation' || role === 'button') return true;
                    if (cur.getAttribute && cur.getAttribute('aria-busy') === 'true') return true;
                    if (cur.matches && cur.matches('button, .ProseMirror, [class*="user-query" i], [class*="user-message" i], [class*="userMessage" i], [class*="query-content" i], [class*="prompt-container" i]')) {
                        return true;
                    }
                }
                cur = getParentAcrossShadow(cur);
            }
            return false;
        }

        function hasTextOrMedia(el, depth = 0) {
            if (!el || depth > 4) return false;
            const txt = (el.textContent || '').replace(/\\s+/g, ' ').trim();
            if (txt.length > 0) {
                const low = txt.toLowerCase();
                if (low !== 'thumb up' && low !== 'thumb down' && low !== 'thumb_up' && low !== 'thumb_down') {
                    return true;
                }
            }
            if (el.querySelector && el.querySelector('img, canvas, svg, video, pre, table, iframe')) {
                return true;
            }
            if (el.shadowRoot) {
                const sTxt = (el.shadowRoot.textContent || '').replace(/\\s+/g, ' ').trim();
                if (sTxt.length > 0) return true;
                if (el.shadowRoot.querySelector('img, canvas, svg, video, pre, table, iframe')) return true;
                for (const child of el.shadowRoot.querySelectorAll('*')) {
                    if (child.shadowRoot && hasTextOrMedia(child, depth + 1)) return true;
                }
            }
            return false;
        }

        function hasMeaningfulBox(el) {
            if (!el) return false;
            const r = el.getBoundingClientRect();
            if (r.width < 40 || r.height < 12) return false;
            const cs = getComputedStyle(el);
            if (cs.display === 'none' || cs.visibility === 'hidden') return false;
            return hasTextOrMedia(el);
        }

        function queryAllDeep(root, sel, out) {
            if (!root) return;
            try {
                for (const el of root.querySelectorAll(sel)) out.push(el);
            } catch (_) {}
            try {
                for (const host of root.querySelectorAll('*')) {
                    if (host.shadowRoot) queryAllDeep(host.shadowRoot, sel, out);
                }
            } catch (_) {}
        }

        function dedupOutermost(els) {
            const unique = [];
            const seen = new Set();
            for (const el of els) {
                if (!seen.has(el)) {
                    seen.add(el);
                    unique.push(el);
                }
            }
            return unique.filter(el => !unique.some(other => other !== el && isDescendantAcrossShadow(other, el)));
        }

        function findEnterpriseWrapper(el) {
            let cur = getParentAcrossShadow(el);
            for (let depth = 0; cur && depth < 8; depth++) {
                if (cur.nodeType === 1 && cur.matches && cur.matches(
                    'ucs-summary, ucs-model-response, ucs-assistant-message, ucs-response, ' +
                    '[class*="turn" i], [class*="response" i], [class*="answer" i], [class*="message" i], ' +
                    '[data-test-id*="turn" i], [data-testid*="turn" i], [data-test-id*="response" i], [data-testid*="response" i]'
                )) {
                    if (!cur.querySelector('user-query, ucs-user-message, .ProseMirror')) {
                        return cur;
                    }
                }
                cur = getParentAcrossShadow(cur);
            }
            return null;
        }

        let candidates = [];
        if (!enterprise) {
            const direct = Array.from(document.querySelectorAll('model-response'))
                .filter(el => !isInsideExcluded(el) && hasMeaningfulBox(el));
            if (direct.length > 0) {
                candidates = dedupOutermost(direct);
            } else {
                const fb = Array.from(document.querySelectorAll('response-container, message-content'))
                    .filter(el => !isInsideExcluded(el) && hasMeaningfulBox(el));
                candidates = dedupOutermost(fb);
            }
        } else {
            const tier1Sel =
                '.summary-container, ucs-summary, ucs-model-response, ucs-assistant-message, ucs-response, model-response, ' +
                '[data-test-id*="model-response" i], [data-testid*="model-response" i], ' +
                '[data-test-id*="assistant" i], [data-testid*="assistant" i]';
            const tier1 = [];
            queryAllDeep(document, tier1Sel, tier1);
            const tier1Filtered = dedupOutermost(tier1.filter(el => !isInsideExcluded(el) && hasMeaningfulBox(el)));
            if (tier1Filtered.length > 0) {
                candidates = tier1Filtered;
            } else {
                const tier2Sel = 'ucs-response-markdown, ucs-markdown, .markdown-content, .markdown, [class*="markdown" i], message-content';
                const tier2 = [];
                queryAllDeep(document, tier2Sel, tier2);
                const tier2Dedup = dedupOutermost(tier2.filter(el => !isInsideExcluded(el) && hasMeaningfulBox(el)));
                const grouped = [];
                const seenWrappers = new Set();
                for (const block of tier2Dedup) {
                    const wrapper = findEnterpriseWrapper(block);
                    if (wrapper) {
                        if (seenWrappers.has(wrapper)) continue;
                        seenWrappers.add(wrapper);
                    }
                    grouped.push(block);
                }
                candidates = grouped;
            }
        }

        if (candidates.length === 0) {
            return { ok: false, error: 'NO_RESPONSE_FOUND' };
        }

        candidates.sort((a, b) => a.getBoundingClientRect().top - b.getBoundingClientRect().top);
        const items = [];
        let lastTop = -Infinity;
        for (const el of candidates) {
            const top = el.getBoundingClientRect().top;
            if (items.length === 0 || Math.abs(top - lastTop) >= 8) {
                items.push(el);
                lastTop = top;
            }
        }

        function isDocScroller(el) {
            return el === document.scrollingElement || el === document.documentElement || el === document.body;
        }

        function findScrollContainer(anchorEl) {
            let cur = getParentAcrossShadow(anchorEl);
            while (cur) {
                if (cur.nodeType === 1) {
                    const delta = cur.scrollHeight - cur.clientHeight;
                    if (delta > 8) {
                        if (isDocScroller(cur)) return cur;
                        const oy = getComputedStyle(cur).overflowY;
                        if (oy === 'auto' || oy === 'scroll' || oy === 'overlay') return cur;
                    }
                }
                cur = getParentAcrossShadow(cur);
            }
            const all = [];
            queryAllDeep(document, '*', all);
            let best = document.scrollingElement || document.documentElement || document.body;
            let maxDelta = best ? Math.max(0, best.scrollHeight - best.clientHeight) : 0;
            for (const el of all) {
                const delta = el.scrollHeight - el.clientHeight;
                if (delta <= maxDelta || delta <= 8) continue;
                const oy = getComputedStyle(el).overflowY;
                if (!isDocScroller(el) && oy !== 'auto' && oy !== 'scroll' && oy !== 'overlay') continue;
                maxDelta = delta;
                best = el;
            }
            return best;
        }

        const scroller = findScrollContainer(items[0]);
        if (!scroller) {
            return { ok: false, error: 'NO_SCROLLER_FOUND' };
        }

        const docScroll = isDocScroller(scroller);
        const sRect = docScroll
            ? { top: 0, left: 0, width: window.innerWidth, height: window.innerHeight }
            : scroller.getBoundingClientRect();

        let effectiveTop = Math.max(0, sRect.top);
        const midX = sRect.left + sRect.width / 2;
        const headerNodes = [];
        queryAllDeep(document, 'header, [role="banner"], .top-bar, [class*="top-bar" i], [class*="app-bar" i], [class*="header" i]', headerNodes);
        for (const h of headerNodes) {
            if (isDescendantAcrossShadow(h, scroller)) continue;
            const r = h.getBoundingClientRect();
            if (r.height < 24 || r.height > 120) continue;
            if (r.width < sRect.width * 0.4) continue;
            if (r.left > midX || r.right < midX) continue;
            const cs = getComputedStyle(h);
            if (cs.display === 'none' || cs.visibility === 'hidden') continue;
            if (cs.position !== 'fixed' && cs.position !== 'sticky' && cs.position !== 'absolute') continue;
            if (r.top <= effectiveTop + 12 && r.bottom > effectiveTop) {
                effectiveTop = Math.max(effectiveTop, r.bottom);
            }
        }
        const anchorY = effectiveTop + margin;

        const N = items.length;
        const curScroll = docScroll ? (window.scrollY || scroller.scrollTop || 0) : scroller.scrollTop;
        const nav = window.__agyRespNav;
        let targetIdx = -1;
        let boundary = '';

        if (nav && nav.count === N && Math.abs(curScroll - nav.scrollTop) <= 45 && nav.idx >= 0 && nav.idx < N) {
            const rawNext = nav.idx + dir;
            if (rawNext < 0) {
                targetIdx = 0;
                boundary = 'first';
            } else if (rawNext >= N) {
                targetIdx = N - 1;
                boundary = 'last';
            } else {
                targetIdx = rawNext;
            }
        } else {
            const EPS = 60;
            const tops = items.map(el => el.getBoundingClientRect().top);
            if (dir < 0) {
                for (let i = N - 1; i >= 0; i--) {
                    if (tops[i] < anchorY - EPS) {
                        targetIdx = i;
                        break;
                    }
                }
                if (targetIdx < 0) {
                    targetIdx = 0;
                    boundary = 'first';
                }
            } else {
                for (let i = 0; i < N; i++) {
                    if (tops[i] > anchorY + EPS) {
                        targetIdx = i;
                        break;
                    }
                }
                if (targetIdx < 0) {
                    targetIdx = N - 1;
                    boundary = 'last';
                }
            }
        }

        const targetEl = items[targetIdx];
        for (let pass = 0; pass < 2; pass++) {
            const curTop = targetEl.getBoundingClientRect().top;
            const delta = curTop - anchorY;
            if (Math.abs(delta) > 1) {
                if (docScroll) {
                    window.scrollBy({ top: delta, behavior: 'instant' });
                } else {
                    scroller.scrollTop += delta;
                }
            }
            void targetEl.offsetHeight;
        }

        const finalScroll = docScroll ? (window.scrollY || scroller.scrollTop || 0) : scroller.scrollTop;
        const landedTop = targetEl.getBoundingClientRect().top;
        window.__agyRespNav = { idx: targetIdx, scrollTop: finalScroll, count: N };

        return {
            ok: true,
            index: targetIdx,
            count: N,
            boundary: boundary,
            landed_top: Math.round(landedTop),
            anchor_y: Math.round(anchorY),
            scroll_top: Math.round(finalScroll),
        };
    }"""

    def _navigate_response_on_page(self, page, enterprise: bool, direction: int, top_margin: int = 20) -> dict:
        res = page.evaluate(
            self._NAVIGATE_RESPONSE_JS,
            {"enterprise": enterprise, "direction": direction, "topMargin": top_margin},
        )
        return res if isinstance(res, dict) else {"ok": False, "error": "NAVIGATE_EVAL_FAILED"}

    def navigate_response(self, data: dict) -> dict:
        companion = data.get("companion", "gemini")
        enterprise = companion.strip().lower() in ("enterprise", "geminienterprise")
        direction = -1 if int(data.get("direction", 1) or 1) < 0 else 1
        top_margin = int(data.get("top_margin", 20) or 20)
        active_title = (data.get("active_title") or "").strip()
        target_id = (data.get("target_id") or "").strip()
        page = self._find_existing_page(companion, active_title=active_title, target_id=target_id)
        if page is None:
            return {"ok": False, "error": "NO_MATCHING_TAB"}
        res = self._navigate_response_on_page(page, enterprise, direction, top_margin=top_margin)
        if isinstance(res, dict):
            res["target_id"] = self._get_page_target_id(page)
        return res

    def new_chat(self, data: dict) -> dict:
        companion = data.get("companion", "gemini")
        active_title = (data.get("active_title") or "").strip()
        target_id = (data.get("target_id") or "").strip()
        page = self._find_or_open_page(companion, launch_if_down=bool(data.get("launch_if_down", False)), new_tab=False, minimized=True, active_title=active_title, target_id=target_id)
        resolved_tid = self._get_page_target_id(page)
        composer = self._find_composer(page, timeout_s=6.0)
        if composer is None and self._is_auth_page(page):
            return {"ok": False, "error": "AUTH_REQUIRED"}
        for sel in [
            'button:has-text("New chat")',
            'button[aria-label*="New chat" i]',
            'a[aria-label*="New chat" i]',
            'button[aria-label*="New conversation" i]',
            'button:has-text("New conversation")',
            'button[aria-label*="Novo chat" i]',
            'button:has-text("Novo chat")',
        ]:
            try:
                btn = page.locator(sel).locator("visible=true").first
                if btn.count() > 0:
                    try:
                        btn.evaluate("el => el.click()")
                    except Exception:
                        btn.click()
                    time.sleep(0.25)
                    return {"ok": True, "target_id": resolved_tid}
            except Exception:
                pass
        page.keyboard.press("Control+Shift+O")
        time.sleep(0.3)
        if self._find_composer(page, timeout_s=2.0) is not None:
            return {"ok": True, "target_id": resolved_tid}
        return {"ok": False, "error": "NEW_CHAT_NOT_FOUND"}

    def close_tab(self, data: dict) -> dict:
        companion = data.get("companion", "gemini")
        comp = (companion or "gemini").strip().lower()
        needle, _ = self._companion_meta(companion)
        browser = self._connect(launch_if_down=False)
        if not browser.contexts:
            return {"ok": False, "error": "NO_BROWSER_CONTEXT"}
        context = browser.contexts[0]
        is_consumer = (needle == "gemini.google.com")
        matching_pages = []
        for page in context.pages:
            u = (page.url or "").lower()
            if needle not in u:
                continue
            if not is_consumer or "/app" in u or "/gem/" in u:
                matching_pages.append(page)
        if len(matching_pages) <= 1:
            return {"ok": False, "error": "ONLY_ONE_TAB"}
        active_title = (data.get("active_title") or "").strip()
        target_id = (data.get("target_id") or "").strip()
        target = self._find_page_by_target_id(context, target_id) if target_id else None
        if target is None or target not in matching_pages:
            target = self._pick_current_page(comp, matching_pages, active_title=active_title)
        remaining = [p for p in matching_pages if p != target]
        try:
            target.close()
        except Exception as exc:
            return {"ok": False, "error": str(exc)}
        if remaining:
            self._active_pages[comp] = remaining[-1]
        else:
            self._active_pages.pop(comp, None)
        return {"ok": True, "remaining": len(remaining)}

    def select_model(self, data: dict) -> dict:
        companion = data.get("companion", "gemini")
        model_name = (data.get("model") or "").strip()
        if not model_name:
            return {"ok": False, "error": "EMPTY_MODEL"}
        active_title = (data.get("active_title") or "").strip()
        target_id = (data.get("target_id") or "").strip()
        page = self._find_or_open_page(companion, launch_if_down=bool(data.get("launch_if_down", False)), new_tab=False, minimized=True, active_title=active_title, target_id=target_id)
        resolved_tid = self._get_page_target_id(page)
        composer = self._find_composer(page, timeout_s=6.0)
        if composer is None and self._is_auth_page(page):
            return {"ok": False, "error": "AUTH_REQUIRED"}
        # Open model picker button
        opt_sel = (
            f'button:has-text("{model_name}"), '
            f'[role="menuitem"]:has-text("{model_name}"), '
            f'[role="menuitemradio"]:has-text("{model_name}"), '
            f'[role="option"]:has-text("{model_name}")'
        )
        for sel in [
            'button[aria-label*="Choose model" i]',
            'button[aria-label*="model" i]',
            'button[aria-label*="modelo" i]',
            '[data-test-id="bard-mode-menu-button"]',
            'button:has-text("Pro")',
            'button:has-text("Flash")',
            'button:has-text("Fast")',
            'button:has-text("Thinking")',
            'button:has-text("Auto")',
            'button:has-text("Hydrogen")',
            'button:has-text("Argon")',
            'button:has-text("Gemini")',
        ]:
            try:
                btn = page.locator(sel).locator("visible=true").first
                if btn.count() > 0:
                    try:
                        btn.evaluate("el => el.click()")
                    except Exception:
                        btn.click()
                    time.sleep(0.25)
                    opt = page.locator(f'text="{model_name}"').locator("visible=true").first
                    if opt.count() == 0:
                        opt = page.locator(opt_sel).locator("visible=true").first
                    if opt.count() > 0:
                        try:
                            opt.evaluate("el => el.click()")
                        except Exception:
                            opt.click()
                        time.sleep(0.2)
                        return {"ok": True, "model": model_name, "target_id": resolved_tid}
                    try:
                        page.keyboard.press("Escape")
                    except Exception:
                        pass
            except Exception:
                pass
        return {"ok": False, "error": f"MODEL_NOT_FOUND:{model_name}"}

    def read_aloud(self, data: dict) -> dict:
        companion = data.get("companion", "gemini")
        active_title = (data.get("active_title") or "").strip()
        target_id = (data.get("target_id") or "").strip()
        page = self._find_or_open_page(companion, launch_if_down=bool(data.get("launch_if_down", False)), new_tab=False, minimized=True, active_title=active_title, target_id=target_id)
        resolved_tid = self._get_page_target_id(page)
        for sel in ['button[aria-label*="Listen" i]', 'button[aria-label*="Read aloud" i]']:
            try:
                btns = page.locator(sel).locator("visible=true")
                cnt = btns.count()
                if cnt > 0:
                    btns.nth(cnt - 1).click()
                    return {"ok": True, "target_id": resolved_tid}
            except Exception:
                pass
        return {"ok": False, "error": "READ_ALOUD_NOT_FOUND"}

    def toggle_image_gen(self, data: dict) -> dict:
        companion = data.get("companion", "gemini")
        enterprise = companion.strip().lower() in ("enterprise", "geminienterprise")
        active_title = (data.get("active_title") or "").strip()
        target_id = (data.get("target_id") or "").strip()
        page = self._find_or_open_page(companion, launch_if_down=bool(data.get("launch_if_down", False)), new_tab=False, minimized=True, active_title=active_title, target_id=target_id)
        resolved_tid = self._get_page_target_id(page)
        composer = self._find_composer(page, timeout_s=6.0)
        if composer is None and self._is_auth_page(page):
            return {"ok": False, "error": "AUTH_REQUIRED"}
        if not self._toggle_image_gen(page, enterprise):
            return {"ok": False, "error": "IMAGE_GEN_NOT_FOUND", "target_id": resolved_tid}
        return {"ok": True, "target_id": resolved_tid}

    @staticmethod
    def _find_first_visible(page, selectors: list[str], timeout_s: float = 6.0):
        deadline = time.time() + timeout_s
        while time.time() < deadline:
            for sel in selectors:
                try:
                    loc = page.locator(sel).locator("visible=true").first
                    if loc.count() > 0:
                        return loc
                except Exception:
                    pass
            time.sleep(0.12)
        return None

    @staticmethod
    def _wa_debug_log(msg: str) -> None:
        try:
            log_path = os.path.join(os.environ.get("TEMP", "."), "whatsapp_cdp_jump.log")
            ts = time.strftime("%Y-%m-%d %H:%M:%S") + f".{int((time.time() % 1) * 1000):03d}"
            with open(log_path, "a", encoding="utf-8") as fh:
                fh.write(f"{ts} | PY | {msg}\n")
        except Exception:
            pass

    _WHATSAPP_SEARCH_SELS = (
        'input[data-tab="3"]',
        '#side input[role="textbox"]',
        '#side input',
        'div[contenteditable="true"][data-tab="3"]',
        'div[role="textbox"][aria-label*="Search" i]',
        'div[role="textbox"][aria-label*="Pesquisar" i]',
        'div[role="textbox"][aria-label*="Buscar" i]',
        'div[role="textbox"][title*="Search" i]',
        'div[contenteditable="true"][aria-placeholder*="Search" i]',
        'div[contenteditable="true"][aria-placeholder*="Pesquisar" i]',
        '#side div[role="textbox"][contenteditable="true"]',
        '#side [contenteditable="true"]',
        '#side [role="textbox"]',
        'input[aria-label*="Search" i]',
    )

    def _inspect_whatsapp_state(self, page) -> dict:
        state = {
            "auth_required": False,
            "search_visible": False,
            "chat_list_ready": False,
            "startup_loading": False,
            "eval_error": False,
        }
        try:
            if self._is_auth_page(page):
                state["auth_required"] = True
                return state
            raw = page.evaluate(
                """(searchSels) => {
                    const isVis = (el) => {
                        if (!el) return false;
                        const r = el.getBoundingClientRect();
                        if (r.width <= 0 || r.height <= 0) return false;
                        const cs = getComputedStyle(el);
                        return cs.display !== 'none' && cs.visibility !== 'hidden';
                    };
                    const qr = document.querySelector('canvas[aria-label*="Scan" i], div[data-ref]');
                    const authRequired = !!(qr && isVis(qr));
                    let searchVisible = false;
                    for (const sel of searchSels) {
                        for (const el of document.querySelectorAll(sel)) {
                            if (isVis(el)) { searchVisible = true; break; }
                        }
                        if (searchVisible) break;
                    }
                    const pane = document.querySelector('#pane-side');
                    const hasRows = !!(pane && pane.querySelector('[role="listitem"], [role="row"], [role="gridcell"], [data-testid="cell-frame-container"], [tabindex="0"], [tabindex="-1"]'));
                    const hasMainHeader = !!document.querySelector('#main header');
                    const startupEl = document.querySelector('#initial_startup, div[data-testid="startup"], progress');
                    const startupLoading = !!(startupEl && isVis(startupEl));
                    return {
                        auth_required: authRequired,
                        search_visible: searchVisible,
                        chat_list_ready: hasRows || hasMainHeader,
                        startup_loading: startupLoading
                    };
                }""",
                list(self._WHATSAPP_SEARCH_SELS),
            )
            if isinstance(raw, dict):
                state.update(raw)
        except Exception as exc:
            state["eval_error"] = True
            self._wa_debug_log(f"_inspect_whatsapp_state eval_error={exc!r}")
        return state

    def _wait_whatsapp_ready(self, page, timeout_s: float = 90.0) -> tuple[bool, str]:
        try:
            page.bring_to_front()
        except Exception:
            pass
        deadline = time.time() + timeout_s
        search_seen_at = 0.0
        while time.time() < deadline:
            st = self._inspect_whatsapp_state(page)
            if st.get("auth_required"):
                return False, "AUTH_REQUIRED"
            if st.get("search_visible"):
                if st.get("chat_list_ready"):
                    return True, ""
                if search_seen_at <= 0.0:
                    search_seen_at = time.time()
                elif not st.get("startup_loading") and (time.time() - search_seen_at) >= 8.0:
                    return True, ""
            else:
                search_seen_at = 0.0
            time.sleep(0.25)
        return False, "WHATSAPP_SEARCH_NOT_FOUND"

    def whatsapp_ready(self, data: dict) -> dict:
        if not self._is_cdp_up():
            return {"ok": True, "ready": False, "auth_required": False, "stage": "cdp_down"}
        try:
            browser = self._connect(launch_if_down=False)
        except Exception:
            return {"ok": True, "ready": False, "auth_required": False, "stage": "cdp_down"}
        if not browser.contexts:
            return {"ok": True, "ready": False, "auth_required": False, "stage": "cdp_down"}
        needle, _ = self._companion_meta("whatsapp")

        def _find_wa_pages(b):
            found = []
            for context in list(b.contexts):
                for p in list(context.pages):
                    try:
                        if p.is_closed():
                            continue
                        if needle in (p.url or "").lower():
                            found.append(p)
                    except Exception:
                        continue
            return found

        matching = _find_wa_pages(browser)
        if not matching and self._cdp_has_matching_tab(needle):
            self._wa_debug_log("whatsapp_ready: playwright missed open tab; resetting connection")
            self._reset_connection()
            try:
                browser = self._connect(launch_if_down=False)
                if browser.contexts:
                    matching = _find_wa_pages(browser)
            except Exception:
                return {"ok": True, "ready": False, "auth_required": False, "stage": "cdp_down"}
        if not matching:
            return {"ok": True, "ready": False, "auth_required": False, "stage": "tab_missing"}
        page = self._pick_current_page("whatsapp", matching)
        try:
            page.bring_to_front()
        except Exception:
            pass
        st = self._inspect_whatsapp_state(page)
        if st.get("eval_error"):
            self._wa_debug_log("whatsapp_ready: eval_error on page; resetting connection and retrying")
            self._reset_connection()
            try:
                browser = self._connect(launch_if_down=False)
                if browser.contexts:
                    matching = _find_wa_pages(browser)
                    if matching:
                        page = self._pick_current_page("whatsapp", matching)
                        try:
                            page.bring_to_front()
                        except Exception:
                            pass
                        st = self._inspect_whatsapp_state(page)
            except Exception:
                return {"ok": True, "ready": False, "auth_required": False, "stage": "cdp_down"}
        seen_map = getattr(self, "_wa_search_seen_at", None)
        if seen_map is None:
            seen_map = {}
            self._wa_search_seen_at = seen_map
        page_key = id(page)
        if st.get("auth_required"):
            seen_map.pop(page_key, None)
            return {"ok": True, "ready": False, "auth_required": True, "stage": "auth_required"}
        if st.get("search_visible"):
            if st.get("chat_list_ready"):
                seen_map.pop(page_key, None)
                return {"ok": True, "ready": True, "auth_required": False, "stage": "ready"}
            now = time.time()
            first_seen = seen_map.setdefault(page_key, now)
            if not st.get("startup_loading") and (now - first_seen) >= 2.0:
                return {"ok": True, "ready": True, "auth_required": False, "stage": "ready"}
            return {"ok": True, "ready": False, "auth_required": False, "stage": "syncing"}
        seen_map.pop(page_key, None)
        return {"ok": True, "ready": False, "auth_required": False, "stage": "loading"}

    @staticmethod
    def _normalize_chat_text(text: str) -> str:
        if not text:
            return ""
        nfd = unicodedata.normalize("NFD", str(text))
        stripped = "".join(ch for ch in nfd if unicodedata.category(ch) != "Mn")
        return re.sub(r"\s+", " ", stripped).strip().lower()

    @classmethod
    def _whatsapp_header_matches(cls, header_text: str, target_text: str) -> bool:
        norm_h = cls._normalize_chat_text(header_text)
        norm_t = cls._normalize_chat_text(target_text)
        if not norm_h or not norm_t:
            return False
        if norm_t == norm_h or norm_t in norm_h:
            return True
        tokens = [t for t in norm_t.split(" ") if t]
        return bool(tokens) and all(t in norm_h for t in tokens)

    @staticmethod
    def _get_whatsapp_active_chat_header(page) -> str:
        try:
            val = page.evaluate(
                """() => {
                    const header = document.querySelector('#main header');
                    if (!header) return '';
                    const isVis = (el) => {
                        if (!el) return false;
                        const r = el.getBoundingClientRect();
                        if (r.width <= 0 || r.height <= 0) return false;
                        const cs = getComputedStyle(el);
                        return cs.display !== 'none' && cs.visibility !== 'hidden';
                    };
                    const subtitleNoise = new Set([
                        'business account', 'conta comercial',
                        'message yourself', 'envie mensagens para você mesmo', 'envie mensagens para voce mesmo',
                        'click here for contact info', 'clique para dados do contato',
                        'click here for group info', 'clique para dados do grupo',
                        'online', 'typing...', 'digitando...'
                    ]);
                    const rawCands = Array.from(header.querySelectorAll('h1, h2, span[dir="auto"], span[title]'));
                    const cands = [];
                    for (const el of rawCands) {
                        if (!isVis(el)) continue;
                        if (el.closest('button, [role="button"][aria-label]')) continue;
                        const txt = (el.getAttribute('title') || el.innerText || el.textContent || '').trim();
                        if (!txt) continue;
                        const r = el.getBoundingClientRect();
                        cands.push({ txt, top: r.top, left: r.left });
                    }
                    cands.sort((a, b) => (Math.abs(a.top - b.top) > 4 ? a.top - b.top : a.left - b.left));
                    for (const c of cands) {
                        if (!subtitleNoise.has(c.txt.toLowerCase())) return c.txt;
                    }
                    if (cands.length) return cands[0].txt;
                    const lines = (header.innerText || '').split(/\\r?\\n/).map(s => s.trim()).filter(Boolean);
                    return lines[0] || '';
                }"""
            )
            return (val or "").strip() if isinstance(val, str) else ""
        except Exception:
            return ""

    @staticmethod
    def _whatsapp_get_side_titles(page, limit: int = 5) -> list[str]:
        try:
            res = page.evaluate(
                """(limit) => {
                    const pane = document.querySelector('#pane-side');
                    if (!pane) return [];
                    const out = [];
                    const seen = new Set();
                    for (const el of pane.querySelectorAll('span[title]')) {
                        const r = el.getBoundingClientRect();
                        if (r.width <= 0 || r.height <= 0) continue;
                        const t = (el.getAttribute('title') || '').trim();
                        if (!t || seen.has(t)) continue;
                        seen.add(t);
                        out.push(t);
                        if (out.length >= limit) break;
                    }
                    return out;
                }""",
                limit,
            )
            return list(res) if isinstance(res, list) else []
        except Exception:
            return []

    def _whatsapp_set_search_query(self, page, search_loc, contact: str) -> bool:
        cancel_sels = (
            '#side button[aria-label*="Cancel search" i]',
            '#side button[aria-label*="Cancelar pesquisa" i]',
            '#side button[aria-label*="Limpar" i]',
            '#side button[aria-label*="Clear" i]',
            '#side span[data-icon="x-alt"]',
            '#side span[data-icon="back"]',
        )
        for sel in cancel_sels:
            try:
                btn = page.locator(sel).locator("visible=true").first
                if btn.count() > 0:
                    try:
                        btn.evaluate('el => (el.closest("button, [role=\\"button\\"]") || el).click()')
                    except Exception:
                        btn.click(timeout=1000)
                    time.sleep(0.15)
                    break
            except Exception:
                pass

        norm_target = self._normalize_chat_text(contact)
        for _ in range(3):
            try:
                search_loc.click(timeout=1500)
            except Exception:
                try:
                    search_loc.focus(timeout=1500)
                except Exception:
                    pass
            try:
                page.keyboard.press("Control+a")
                page.keyboard.press("Backspace")
            except Exception:
                pass

            is_input = False
            try:
                is_input = bool(search_loc.evaluate("el => el.tagName === 'INPUT' || el.tagName === 'TEXTAREA'"))
            except Exception:
                pass

            if is_input:
                try:
                    search_loc.fill(contact, timeout=1500)
                except Exception:
                    self._insert_text_in_composer(page, search_loc, contact, clear=True)
            else:
                if not self._insert_text_in_composer(page, search_loc, contact, clear=True):
                    try:
                        page.keyboard.insert_text(contact)
                    except Exception:
                        pass

            time.sleep(0.12)
            cur_val = ""
            try:
                cur_val = search_loc.evaluate(
                    "el => (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA') ? (el.value || '') : (el.innerText || el.textContent || '')"
                ) or ""
            except Exception:
                try:
                    cur_val = search_loc.input_value() or ""
                except Exception:
                    try:
                        cur_val = search_loc.inner_text() or ""
                    except Exception:
                        cur_val = ""

            if norm_target and norm_target in self._normalize_chat_text(cur_val):
                return True
            time.sleep(0.1)
        return False

    def _whatsapp_find_search_result(self, page, contact: str, before_titles: list[str], timeout_s: float = 4.5) -> dict | None:
        start_t = time.time()
        deadline = start_t + timeout_s
        prev_first_title = ""
        first_seen_at = 0.0
        before_norm = [self._normalize_chat_text(t) for t in before_titles if t]

        while time.time() < deadline:
            try:
                res = page.evaluate(
                    """(payload) => {
                        const { contact } = payload;
                        const pane = document.querySelector('#pane-side');
                        if (!pane) return null;
                        for (const old of pane.querySelectorAll('[data-cdp-wa-target]')) {
                            old.removeAttribute('data-cdp-wa-target');
                        }
                        const norm = (s) => (s || '')
                            .normalize('NFD')
                            .replace(/[\\u0300-\\u036f]/g, '')
                            .replace(/\\s+/g, ' ')
                            .trim()
                            .toLowerCase();
                        const targetNorm = norm(contact);
                        const tokens = targetNorm.split(' ').filter(Boolean);
                        const sectionStop = new Set(['messages', 'mensagens']);
                        const sectionSkip = new Set(['chats', 'conversas', 'contacts', 'contatos', 'groups', 'grupos', 'archived', 'arquivadas']);

                        const candidates = Array.from(pane.querySelectorAll('[role="listitem"], [role="row"], [data-testid="cell-frame-container"]'));
                        const rows = [];
                        for (const el of candidates) {
                            const r = el.getBoundingClientRect();
                            if (r.width <= 0 || r.height <= 0) continue;
                            if (rows.some(parent => parent.contains(el))) continue;
                            rows.push(el);
                        }

                        let exactMatch = null;
                        let tokenMatch = null;
                        let rowTextMatch = null;
                        let firstReal = null;
                        const visibleTitles = [];

                        for (const row of rows) {
                            const titleEl = row.querySelector('span[title]');
                            const rawTitle = titleEl ? (titleEl.getAttribute('title') || '').trim() : '';
                            const rawText = (row.innerText || '').trim();
                            const textNorm = norm(rawText);

                            if (!rawTitle) {
                                if (sectionStop.has(textNorm)) break;
                                if (sectionSkip.has(textNorm)) continue;
                                continue;
                            }
                            const titleVis = titleEl.getBoundingClientRect();
                            if (titleVis.width <= 0 || titleVis.height <= 0) continue;

                            const titleNorm = norm(rawTitle);
                            if (sectionStop.has(titleNorm)) break;
                            if (sectionSkip.has(titleNorm)) continue;

                            visibleTitles.push(rawTitle);
                            if (!firstReal) {
                                firstReal = { row, title: rawTitle, rect: row.getBoundingClientRect() };
                            }

                            if (!exactMatch && titleNorm === targetNorm) {
                                exactMatch = { row, title: rawTitle, match_kind: 'exact', rect: row.getBoundingClientRect() };
                                break;
                            }
                            if (!tokenMatch && tokens.length && tokens.every(t => titleNorm.includes(t))) {
                                tokenMatch = { row, title: rawTitle, match_kind: 'token', rect: row.getBoundingClientRect() };
                            }
                            if (!rowTextMatch && tokens.length && tokens.every(t => textNorm.includes(t))) {
                                rowTextMatch = { row, title: rawTitle, match_kind: 'row_text', rect: row.getBoundingClientRect() };
                            }
                        }

                        const chosen = exactMatch || tokenMatch || rowTextMatch;
                        if (chosen) {
                            chosen.row.setAttribute('data-cdp-wa-target', '1');
                            return {
                                matched: true,
                                title: chosen.title,
                                match_kind: chosen.match_kind,
                                x: chosen.rect.left + chosen.rect.width / 2,
                                y: chosen.rect.top + chosen.rect.height / 2,
                                first_title: firstReal ? firstReal.title : '',
                                visible_titles: visibleTitles.slice(0, 5),
                            };
                        }
                        if (firstReal) {
                            firstReal.row.setAttribute('data-cdp-wa-target', '1');
                            return {
                                matched: false,
                                title: firstReal.title,
                                match_kind: 'settled_first',
                                x: firstReal.rect.left + firstReal.rect.width / 2,
                                y: firstReal.rect.top + firstReal.rect.height / 2,
                                first_title: firstReal.title,
                                visible_titles: visibleTitles.slice(0, 5),
                            };
                        }
                        return null;
                    }""",
                    {"contact": contact},
                )
            except Exception:
                res = None

            if isinstance(res, dict):
                if res.get("matched"):
                    return res
                first_title = res.get("first_title") or ""
                now = time.time()
                if first_title and first_title == prev_first_title:
                    stable_elapsed = now - first_seen_at
                else:
                    prev_first_title = first_title
                    first_seen_at = now
                    stable_elapsed = 0.0

                elapsed = now - start_t
                cur_norm = [self._normalize_chat_text(t) for t in (res.get("visible_titles") or []) if t]
                list_changed = bool(cur_norm) and (cur_norm != before_norm)
                if first_title and elapsed >= 1.2 and stable_elapsed >= 0.25 and (list_changed or elapsed >= 2.0):
                    return res

            time.sleep(0.15)
        return None

    def _whatsapp_click_search_result(self, page, search_loc, target: dict, method: str = "playwright") -> bool:
        if method == "enter":
            try:
                search_loc.focus(timeout=1000)
                search_loc.press("Enter")
                return True
            except Exception:
                return False

        if method == "js_events":
            try:
                return bool(
                    page.evaluate(
                        """() => {
                            const row = document.querySelector('#pane-side [data-cdp-wa-target="1"]');
                            if (!row) return false;
                            row.scrollIntoView({ block: 'nearest' });
                            const hit = row.querySelector('span[title]') || row;
                            for (const evt of ['pointerdown', 'mousedown', 'pointerup', 'mouseup', 'click']) {
                                hit.dispatchEvent(new MouseEvent(evt, { bubbles: true, cancelable: true, view: window }));
                            }
                            return true;
                        }"""
                    )
                )
            except Exception:
                return False

        try:
            loc = page.locator('#pane-side [data-cdp-wa-target="1"]').first
            if loc.count() > 0:
                try:
                    loc.scroll_into_view_if_needed(timeout=1000)
                except Exception:
                    pass
                loc.click(timeout=2000)
                return True
        except Exception:
            pass
        try:
            page.mouse.click(float(target["x"]), float(target["y"]))
            return True
        except Exception:
            return False

    def _whatsapp_wait_chat_opened(self, page, expected_title: str, contact: str, composer_sels: list[str], timeout_s: float = 3.0):
        deadline = time.time() + timeout_s
        last_header = ""
        while time.time() < deadline:
            last_header = self._get_whatsapp_active_chat_header(page)
            header_ok = self._whatsapp_header_matches(last_header, expected_title) or self._whatsapp_header_matches(last_header, contact)
            if header_ok:
                composer = self._find_first_visible(page, composer_sels, timeout_s=0.4)
                if composer is not None:
                    return composer, last_header
            time.sleep(0.12)
        return None, last_header

    def _chat_jump_whatsapp(self, page, contact: str, text: str, files: list[str], submit: bool, ready_timeout_s: float = 90.0) -> dict:
        t0 = time.time()
        self._wa_debug_log(f"_chat_jump_whatsapp start contact={contact!r} text_len={len(text)} files={len(files)} submit={submit} ready_timeout_s={ready_timeout_s}")
        try:
            page.bring_to_front()
        except Exception:
            pass
        ready_ok, ready_err = self._wait_whatsapp_ready(page, timeout_s=ready_timeout_s)
        if not ready_ok:
            self._wa_debug_log(f"wait_whatsapp_ready failed err={ready_err} elapsed={time.time() - t0:.2f}s")
            return {"ok": False, "error": ready_err}
        search_sels = list(self._WHATSAPP_SEARCH_SELS)
        composer_sels = [
            'footer div[contenteditable="true"][data-tab="10"]',
            'footer div[role="textbox"][contenteditable="true"]',
            'footer div[contenteditable="true"]',
        ]

        composer = None
        prev_header = self._get_whatsapp_active_chat_header(page)
        # Gate 1 (Fast-path): if the currently open chat header already matches contact, skip search & click.
        if prev_header and self._whatsapp_header_matches(prev_header, contact):
            composer = self._find_first_visible(page, composer_sels, timeout_s=1.0)
            if composer is not None:
                self._wa_debug_log(f"fast-path matched active chat header={prev_header!r} in {time.time() - t0:.2f}s")

        last_err = "WHATSAPP_SEARCH_NOT_FOUND"
        for attempt in range(1, 4):
            if composer is not None:
                break
            search_loc = self._find_first_visible(page, search_sels, timeout_s=15.0 if attempt == 1 else 5.0)
            if search_loc is None:
                try:
                    if page.locator('canvas[aria-label*="Scan" i], div[data-ref]').count() > 0 or self._is_auth_page(page):
                        return {"ok": False, "error": "AUTH_REQUIRED"}
                except Exception:
                    pass
                last_err = "WHATSAPP_SEARCH_NOT_FOUND"
                time.sleep(0.5)
                continue

            before_titles = self._whatsapp_get_side_titles(page)
            if not self._whatsapp_set_search_query(page, search_loc, contact):
                last_err = "WHATSAPP_SEARCH_NOT_FOUND"
                self._wa_debug_log(f"attempt={attempt} search_input_failed prev_header={prev_header!r}")
                try:
                    page.keyboard.press("Escape")
                except Exception:
                    pass
                time.sleep(0.25)
                continue

            target = self._whatsapp_find_search_result(page, contact, before_titles, timeout_s=4.5)
            if target is None:
                last_err = f"CONTACT_NOT_FOUND:{contact}"
                self._wa_debug_log(f"attempt={attempt} contact_not_found prev_header={prev_header!r}")
                try:
                    page.keyboard.press("Escape")
                except Exception:
                    pass
                time.sleep(0.3)
                continue

            expected_title = target.get("title") or contact
            match_kind = target.get("match_kind") or "unknown"
            active_header = prev_header
            used_method = ""

            for method, wait_s in (("playwright", 1.5), ("js_events", 1.2), ("enter", 1.5)):
                if not self._whatsapp_click_search_result(page, search_loc, target, method=method):
                    continue
                used_method = method
                composer, active_header = self._whatsapp_wait_chat_opened(
                    page, expected_title, contact, composer_sels, timeout_s=wait_s
                )
                if composer is not None:
                    break

            self._wa_debug_log(
                f"attempt={attempt} prev_header={prev_header!r} matched_title={expected_title!r} "
                f"match_kind={match_kind} click_method={used_method} active_header={active_header!r} "
                f"opened={composer is not None}"
            )
            if composer is not None:
                break

            last_err = f"CHAT_SWITCH_NOT_CONFIRMED:{contact}"
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            time.sleep(0.3)

        if composer is None:
            self._wa_debug_log(f"composer_none err={last_err} elapsed={time.time() - t0:.2f}s")
            return {"ok": False, "error": last_err}

        if files:
            attached = False
            for _ in range(3):
                if self._attach_files(page, files):
                    attached = True
                    break
                time.sleep(0.3)
            if not attached:
                self._wa_debug_log(f"file_attach_failed elapsed={time.time() - t0:.2f}s")
                return {"ok": False, "error": "FILE_ATTACH_FAILED"}
            self._wa_debug_log(f"files_attached elapsed={time.time() - t0:.2f}s")
            time.sleep(0.4)
        if text:
            for _ in range(3):
                self._insert_text_in_composer(page, composer, text, clear=False)
                time.sleep(0.1)
                try:
                    if (composer.inner_text() or "").strip():
                        break
                except Exception:
                    break

        if submit and (text or files):
            send_sels = [
                '[role="button"][aria-label="Send" i]',
                '[role="button"][aria-label="Enviar" i]',
                'button[aria-label="Send" i]',
                'button[aria-label="Enviar" i]',
                'span[data-icon="wds-ic-send-filled"]',
                'span[data-icon="send"]',
            ]
            send_btn = self._find_first_visible(page, send_sels, timeout_s=8.0 if files else 3.0)
            if send_btn is not None:
                try:
                    send_btn.evaluate(
                        """el => {
                            const btn = el.closest('button, [role="button"]') || el;
                            btn.click();
                        }"""
                    )
                except Exception:
                    try:
                        send_btn.click()
                    except Exception:
                        pass
            else:
                page.keyboard.press("Enter")

            if files:
                # Verify that the media preview / Send button actually cleared after clicking Send.
                cleared = False
                for attempt_idx in range(2):
                    verify_deadline = time.time() + (2.5 if attempt_idx == 0 else 1.5)
                    while time.time() < verify_deadline:
                        still_up = self._find_first_visible(page, send_sels, timeout_s=0.15)
                        if still_up is None:
                            cleared = True
                            break
                        time.sleep(0.15)
                    if cleared:
                        break
                    # Retry click or Enter once if the media preview Send button is still visible.
                    retry_btn = self._find_first_visible(page, send_sels, timeout_s=0.3)
                    if retry_btn is not None:
                        try:
                            retry_btn.evaluate(
                                """el => {
                                    const btn = el.closest('button, [role="button"]') || el;
                                    btn.click();
                                }"""
                            )
                        except Exception:
                            try:
                                retry_btn.click()
                            except Exception:
                                page.keyboard.press("Enter")
                    else:
                        page.keyboard.press("Enter")
                if not cleared:
                    self._wa_debug_log(f"send_not_confirmed elapsed={time.time() - t0:.2f}s")
                    return {"ok": False, "error": "WHATSAPP_SEND_NOT_CONFIRMED"}
        self._wa_debug_log(f"_chat_jump_whatsapp ok elapsed={time.time() - t0:.2f}s")
        return {"ok": True}

    def _chat_jump_teams(self, page, contact: str, text: str, files: list[str], submit: bool) -> dict:
        t0 = time.time()
        search_sels = [
            'input[id*="search" i]',
            '[data-tid="search-box"] input',
            'input[placeholder*="Search" i]',
            'input[placeholder*="Pesquisar" i]',
            'input[placeholder*="Buscar" i]',
            'input[aria-label*="Search" i]',
            'input[aria-label*="Pesquisar" i]',
            'input[aria-label*="Buscar" i]',
            'input[role="combobox"]',
        ]
        composer_sels = [
            '[data-tid="ckeditor"]',
            'div[role="textbox"][contenteditable="true"]',
        ]
        composer = None
        last_err = "TEAMS_SEARCH_NOT_FOUND"
        for attempt in range(1, 4):
            search_loc = self._find_first_visible(page, search_sels, timeout_s=15.0 if attempt == 1 else 6.0)
            if search_loc is None:
                if self._is_auth_page(page):
                    return {"ok": False, "error": "AUTH_REQUIRED"}
                last_err = "TEAMS_SEARCH_NOT_FOUND"
                time.sleep(0.5)
                continue

            typed_ok = False
            for _ in range(3):
                self._insert_text_in_composer(page, search_loc, contact, clear=True)
                time.sleep(0.15)
                try:
                    cur_val = (search_loc.input_value() or "").strip().lower()
                except Exception:
                    try:
                        cur_val = (search_loc.inner_text() or "").strip().lower()
                    except Exception:
                        cur_val = ""
                if contact.strip().lower() in cur_val:
                    typed_ok = True
                    break
                try:
                    search_loc.click()
                    search_loc.fill(contact)
                    time.sleep(0.15)
                    cur_val = (search_loc.input_value() or "").strip().lower()
                    if contact.strip().lower() in cur_val:
                        typed_ok = True
                        break
                except Exception:
                    pass
            if not typed_ok:
                last_err = "TEAMS_SEARCH_NOT_FOUND"
                time.sleep(0.25)
                continue
            time.sleep(0.35)

            result_loc = self._find_first_visible(
                page,
                [
                    '[data-tid*="search" i] [role="option"]',
                    '[role="listbox"] [role="option"]',
                    '[data-tid*="autosuggest" i] [role="listitem"]',
                ],
                timeout_s=5.0,
            )
            if result_loc is not None:
                try:
                    result_loc.evaluate("el => el.click()")
                except Exception:
                    result_loc.click()
            else:
                page.keyboard.press("ArrowDown")
                page.keyboard.press("Enter")

            composer = self._find_first_visible(page, composer_sels, timeout_s=5.0)
            if composer is not None:
                break
            last_err = "TEAMS_COMPOSER_NOT_FOUND"
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            time.sleep(0.3)

        if composer is None:
            self._wa_debug_log(f"composer_none err={last_err} elapsed={time.time() - t0:.2f}s")
            return {"ok": False, "error": last_err}

        if files:
            attached = False
            for _ in range(3):
                if self._attach_files(page, files):
                    attached = True
                    break
                time.sleep(0.3)
            if not attached:
                self._wa_debug_log(f"file_attach_failed elapsed={time.time() - t0:.2f}s")
                return {"ok": False, "error": "FILE_ATTACH_FAILED"}
            self._wa_debug_log(f"files_attached elapsed={time.time() - t0:.2f}s")
            time.sleep(0.4)
        if text:
            for _ in range(3):
                self._insert_text_in_composer(page, composer, text, clear=False)
                time.sleep(0.1)
                try:
                    if (composer.inner_text() or "").strip():
                        break
                except Exception:
                    break

        if submit and (text or files):
            send_btn = self._find_first_visible(
                page,
                ['button[data-tid="newMessageCommands-send"]', 'button[aria-label="Send" i]', 'button[aria-label="Enviar" i]'],
                timeout_s=2.5,
            )
            if send_btn is not None:
                try:
                    send_btn.evaluate("el => el.click()")
                except Exception:
                    send_btn.click()
            else:
                page.keyboard.press("Enter")
        return {"ok": True}

    def chat_jump(self, data: dict) -> dict:
        app = (data.get("app") or "").strip().lower()
        contact = (data.get("contact") or "").strip()
        text = data.get("text", "") or ""
        files = data.get("files") or []
        submit = bool(data.get("submit", False))
        activate = bool(data.get("activate", False))
        if app not in ("whatsapp", "teams"):
            return {"ok": False, "error": f"UNSUPPORTED_CHAT_APP:{app}"}
        if not contact:
            return {"ok": False, "error": "EMPTY_CONTACT"}

        ready_timeout_s = float(data.get("ready_timeout_s", 90.0) or 90.0)
        page = self._find_or_open_page(app, launch_if_down=bool(data.get("launch_if_down", False)), new_tab=False, minimized=not activate)
        res = (
            self._chat_jump_whatsapp(page, contact, text, files, submit, ready_timeout_s=ready_timeout_s)
            if app == "whatsapp"
            else self._chat_jump_teams(page, contact, text, files, submit)
        )
        if not res.get("ok"):
            return res

        hwnd = 0
        if activate:
            hwnd = self._focus_cdp_window(page)
        return {"ok": True, "hwnd": hwnd}

    def whatsapp_voice(self, data: dict) -> dict:
        page = self._find_or_open_page(
            "whatsapp",
            launch_if_down=bool(data.get("launch_if_down", False)),
            new_tab=False,
            minimized=False,
        )
        res = page.evaluate(
            """() => {
                const footer = document.querySelector('footer') || document;
                const isVisible = (el) => {
                    if (!el) return false;
                    const r = el.getBoundingClientRect();
                    if (r.width <= 0 || r.height <= 0) return false;
                    const cs = getComputedStyle(el);
                    return cs.display !== 'none' && cs.visibility !== 'hidden';
                };
                const clickEl = (el) => {
                    const btn = el.closest('button') || el;
                    btn.click();
                    return true;
                };
                const sendSels = [
                    'button[aria-label="Send" i]',
                    'button[aria-label="Enviar" i]',
                    'button[aria-label*="Stop recording" i]',
                    'button[aria-label*="Parar grava" i]',
                    'span[data-icon="send"]',
                ];
                for (const sel of sendSels) {
                    for (const el of footer.querySelectorAll(sel)) {
                        if (isVisible(el)) {
                            clickEl(el);
                            return { ok: true, state: 'sent' };
                        }
                    }
                }
                const micSels = [
                    'button[aria-label="Voice message" i]',
                    'button[aria-label*="Record voice" i]',
                    'button[aria-label*="Voice message" i]',
                    'button[aria-label*="Mensagem de voz" i]',
                    'button[aria-label*="Gravar mensagem" i]',
                    'span[data-icon="mic"]',
                    'span[data-icon="ptt"]',
                ];
                for (const sel of micSels) {
                    for (const el of footer.querySelectorAll(sel)) {
                        if (isVisible(el)) {
                            clickEl(el);
                            return { ok: true, state: 'recording' };
                        }
                    }
                }
                return { ok: false, error: 'WHATSAPP_VOICE_BUTTON_NOT_FOUND' };
            }"""
        )
        return res if isinstance(res, dict) else {"ok": False, "error": "WHATSAPP_VOICE_FAILED"}


def _file_sig() -> tuple[int, int]:
    try:
        st = os.stat(__file__)
        return (int(st.st_size), int(st.st_mtime))
    except Exception:
        return (0, 0)


_STARTUP_FILE_SIG = _file_sig()
BRIDGE = CDPBridge()


class _PlaywrightWorker:
    """Dedicated single-thread executor preserving Playwright's greenlet thread affinity
    while allowing ThreadingHTTPServer to serve /health without blocking."""

    def __init__(self) -> None:
        self._q: queue.Queue = queue.Queue()
        self.busy: bool = False
        self._thread = threading.Thread(target=self._run, name="cdp-playwright-worker", daemon=True)
        self._thread.start()

    def _run(self) -> None:
        while True:
            fn, data, done, box = self._q.get()
            self.busy = True
            try:
                box["result"] = fn(data)
            except Exception as exc:
                box["error"] = exc
            finally:
                self.busy = False
                done.set()
                self._q.task_done()

    def submit(self, fn, data: dict):
        done = threading.Event()
        box: dict = {}
        self._q.put((fn, data, done, box))
        done.wait()
        if "error" in box:
            raise box["error"]
        return box.get("result")


WORKER = _PlaywrightWorker()


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    timeout = 30

    def log_message(self, format, *args):
        return

    def _send_json(self, code: int, payload: dict, *, force_close: bool = False) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        req_conn = (self.headers.get("Connection") or "").strip().lower()
        want_close = force_close or (req_conn == "close")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        if want_close:
            self.send_header("Connection", "close")
        else:
            self.send_header("Connection", "keep-alive")
        self.end_headers()
        self.wfile.write(body)
        if want_close:
            self.close_connection = True

    def do_GET(self):
        if self.path == "/health":
            self._send_json(200, {
                "ok": True,
                "stale": _file_sig() != _STARTUP_FILE_SIG,
                "cdp_up": BRIDGE._is_cdp_up(),
                "busy": WORKER.busy,
            })
            return
        self._send_json(404, {"ok": False, "error": "NOT_FOUND"})

    def do_POST(self):
        if self.path == "/shutdown":
            self._send_json(200, {"ok": True}, force_close=True)
            os._exit(0)
        length = int(self.headers.get("Content-Length", "0") or "0")
        raw = self.rfile.read(length) if length > 0 else b"{}"
        try:
            data = json.loads(raw.decode("utf-8")) if raw else {}
        except Exception:
            self._send_json(400, {"ok": False, "error": "INVALID_JSON"})
            return

        routes = {
            "/ensure": BRIDGE.ensure,
            "/paste": BRIDGE.paste,
            "/submit": BRIDGE.submit,
            "/status": BRIDGE.status,
            "/copy_last": BRIDGE.copy_last,
            "/navigate_response": BRIDGE.navigate_response,
            "/new_chat": BRIDGE.new_chat,
            "/close_tab": BRIDGE.close_tab,
            "/select_model": BRIDGE.select_model,
            "/read_aloud": BRIDGE.read_aloud,
            "/toggle_image_gen": BRIDGE.toggle_image_gen,
            "/chat/jump": BRIDGE.chat_jump,
            "/whatsapp/ready": BRIDGE.whatsapp_ready,
            "/whatsapp/voice": BRIDGE.whatsapp_voice,
        }
        fn = routes.get(self.path)
        if fn is None:
            self._send_json(404, {"ok": False, "error": "NOT_FOUND"})
            return
        try:
            res = WORKER.submit(fn, data)
            self._send_json(200, res)
        except Exception as exc:
            self._send_json(500, {"ok": False, "error": str(exc)})


def _is_healthy_bridge_up() -> bool:
    try:
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        with opener.open(f"http://{HOST}:{PORT}/health", timeout=0.8) as resp:
            if resp.status != 200:
                return False
            data = json.loads(resp.read().decode("utf-8"))
            return bool(data.get("ok")) and not bool(data.get("stale"))
    except Exception:
        return False


class SingleInstanceHTTPServer(ThreadingHTTPServer):
    allow_reuse_address = False
    daemon_threads = True


def main() -> int:
    os.environ["NO_PROXY"] = "127.0.0.1,localhost"
    os.environ["no_proxy"] = "127.0.0.1,localhost"
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    # Fast-path: if a healthy bridge is already running, exit cleanly immediately.
    if _is_healthy_bridge_up():
        return 0

    server = None
    last_exc = None
    deadline = time.time() + 6.0
    while time.time() < deadline:
        try:
            server = SingleInstanceHTTPServer((HOST, PORT), Handler)
            break
        except OSError as exc:
            last_exc = exc
            if _is_healthy_bridge_up():
                return 0
            time.sleep(0.3)
    if server is None:
        try:
            log_path = os.path.join(os.environ.get("TEMP", "."), "ai_companion_cdp_server.log")
            with open(log_path, "a", encoding="utf-8") as fh:
                fh.write(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] bind failed: {last_exc}\n")
        except Exception:
            pass
        raise last_exc if last_exc is not None else RuntimeError("HTTPServer bind failed")
    if BRIDGE._is_cdp_up():
        def _bg_warmup() -> None:
            try:
                WORKER.submit(BRIDGE.warmup_full_width, {})
            except Exception:
                pass
        threading.Thread(target=_bg_warmup, name="cdp-fullwidth-warmup", daemon=True).start()
    server.serve_forever()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
