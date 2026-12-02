; =============================================================================
; Shift keys module: predicates_chrome_pdf.ahk
; IsChromePdfViewerActive predicate
; Extracted verbatim from Shift keys.ahk; loaded via #include into the
; Shift keys.ahk process, which remains the entry point / source of truth.
; =============================================================================

; Chrome PDF Viewer Shortcuts
;-------------------------------------------------------------------
; Cache for IsChromePdfViewerActive (efficiency-canon: cheap #HotIf).
; Same Chrome HWND can switch PDF <-> non-PDF tabs, so the cache key is hwnd + title.
; Positive results stay cached until hwnd/title changes; negative results use a short
; TTL so loading/redirecting PDF tabs recover without re-probing on rapid keypresses.
global g_ChromePdf_CacheHwnd := 0
global g_ChromePdf_CacheTitle := ""
global g_ChromePdf_CacheResult := false
global g_ChromePdf_CacheTick := 0
global g_ChromePdf_NegCacheTtlMs := 1500
global g_ChromePdf_LastMatchSource := ""

ChromePdf_InvalidatePredicateCache() {
    global g_ChromePdf_CacheHwnd, g_ChromePdf_CacheTitle, g_ChromePdf_CacheTick
    g_ChromePdf_CacheHwnd := 0
    g_ChromePdf_CacheTitle := ""
    g_ChromePdf_CacheTick := 0
}

IsChromePdfViewerActive() {
    HookTiming_Begin("IsChromePdfViewerActive")
    try
        return IsChromePdfViewerActive_Run()
    finally
        HookTiming_End("IsChromePdfViewerActive")
}

IsChromePdfViewerActive_Run() {
    global g_ChromePdf_CacheHwnd, g_ChromePdf_CacheTitle, g_ChromePdf_CacheResult
    global g_ChromePdf_CacheTick, g_ChromePdf_NegCacheTtlMs, g_ChromePdf_LastMatchSource

    ; Hard gate: avoid conflicts with non-Chrome apps
    if !WinActive("ahk_exe chrome.exe")
        return false

    hwnd := WinExist("A")
    if (!hwnd)
        return false

    title := ""
    try title := WinGetTitle("ahk_id " hwnd)
    if Chrome_IsAiCompanionTitle(title)
        return false

    if (hwnd = g_ChromePdf_CacheHwnd
        && title = g_ChromePdf_CacheTitle
        && WinExist("ahk_id " g_ChromePdf_CacheHwnd)) {
        if (g_ChromePdf_CacheResult) {
            g_ChromePdf_LastMatchSource := "cache"
            return true
        }
        if ((A_TickCount - g_ChromePdf_CacheTick) < g_ChromePdf_NegCacheTtlMs) {
            g_ChromePdf_LastMatchSource := "cache"
            ChromePdf_InvalidateSession()
            return false
        }
    }

    probe := ChromePdf_ProbeWindow(hwnd)
    if (!probe.ok) {
        g_ChromePdf_LastMatchSource := ""
        ChromePdf_InvalidateSession()
        return false
    }

    result := probe.isPdf
    g_ChromePdf_CacheHwnd := hwnd
    g_ChromePdf_CacheTitle := title
    g_ChromePdf_CacheResult := result
    g_ChromePdf_CacheTick := A_TickCount
    g_ChromePdf_LastMatchSource := probe.source
    if (!result)
        ChromePdf_InvalidateSession()
    return result
}

; Single-pass bounded UIA shell probe (TreeScope_Children only, never Descendants).
; Tier 1: Omnibox URL (.pdf path, extension ID, data:application/pdf).
; Tier 2: Direct Document child of outer RootWebArea matching Chrome's PDF extension.
ChromePdf_ProbeWindow(hwnd) {
    global USE_CHROME_PDF_SHALLOW_DOC_PROBE
    if (!hwnd)
        return { ok: false, isPdf: false, source: "" }

    root := 0
    try root := UIA.ElementFromHandle(hwnd, unset, 0)
    catch
        return { ok: false, isPdf: false, source: "" }
    if (!IsObject(root))
        return { ok: false, isPdf: false, source: "" }

    allowDocProbe := IsSet(USE_CHROME_PDF_SHALLOW_DOC_PROBE) ? !!USE_CHROME_PDF_SHALLOW_DOC_PROBE : true
    state := { visited: 0, maxNodes: 80 }
    match := ChromePdf_WalkShell(root, 0, state, allowDocProbe)
    if (match = "omnibox" || match = "doc_child")
        return { ok: true, isPdf: true, source: match }
    return { ok: true, isPdf: false, source: match }
}

ChromePdf_WalkShell(el, depth, state, allowDocProbe) {
    if (!IsObject(el) || depth > 12 || state.visited >= state.maxNodes)
        return ""
    state.visited += 1

    ct := 0
    try ct := el.ControlType
    catch
        return ""

    if (ct = 50004) {
        if (ChromeHotIf_IsOmniboxEdit(el)) {
            url := ""
            try url := el.Value
            if (ChromePdf_OmniboxIsViewer(url))
                return "omnibox"
            if (ChromePdf_OmniboxIsDefinitelyNotPdf(url))
                return "not_pdf"
        }
        return ""
    }

    if (ct = 50030) {
        if (allowDocProbe && ChromePdf_IsDocRootPdf(el))
            return "doc_child"
        return ""
    }

    if (!ChromeHotIf_IsContainerType(ct))
        return ""

    kids := 0
    try kids := el.FindAll(UIA.TrueCondition, 2)
    catch
        return ""
    if (!IsObject(kids))
        return ""

    for child in kids {
        res := ChromePdf_WalkShell(child, depth + 1, state, allowDocProbe)
        if (res = "omnibox" || res = "doc_child" || res = "not_pdf")
            return res
    }
    return ""
}

; Inspect outer RootWebArea and its direct Document children ONLY (TreeScope_Children = 2).
; Chrome's built-in PDF viewer mounts chrome-extension://mhjfbmdgcfjbbpaeojofohoefgiehjai
; as a direct child Document of RootWebArea; normal pages have 0 direct Document children.
ChromePdf_IsDocRootPdf(docEl) {
    if (!IsObject(docEl))
        return false
    val := ""
    try val := docEl.Value
    if (val != "" && InStr(StrLower(val), "mhjfbmdgcfjbbpaeojofohoefgiehjai"))
        return true

    kids := 0
    try kids := docEl.FindAll({ Type: 50030 }, 2)
    catch
        return false
    if (!IsObject(kids))
        return false

    for child in kids {
        cval := ""
        try cval := child.Value
        if (cval != "" && InStr(StrLower(cval), "mhjfbmdgcfjbbpaeojofohoefgiehjai"))
            return true
    }
    return false
}

; Address-bar path ends in .pdf, data:application/pdf, or Chrome's built-in viewer extension.
; Query and fragment are ignored, so a search for "file.pdf" is not the viewer.
ChromePdf_OmniboxIsViewer(url) {
    if (url = "")
        return false
    u := StrLower(url)
    if InStr(u, "mhjfbmdgcfjbbpaeojofohoefgiehjai")
        return true
    if (InStr(u, "data:application/pdf") = 1)
        return true
    path := RegExReplace(u, "[#?].*$", "")
    return RegExMatch(path, "\.pdf/?$") > 0
}

ChromePdf_OmniboxIsDefinitelyNotPdf(url) {
    if (url = "")
        return false
    u := StrLower(Trim(url))
    return (InStr(u, "chrome://") = 1 || InStr(u, "devtools://") = 1)
}
