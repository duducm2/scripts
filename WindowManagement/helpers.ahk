; =============================================================================
; WindowManagement module: helpers.ahk
; Small helper functions: notifications, window activation, automation cursor
; suppression, mouse centering. Pure functions (no top-level side effects).
; Extracted verbatim from WindowManagement.ahk (the entry point / source of truth).
; =============================================================================

; --- Helper Functions --------------------------------------------------------
ShowNotification_WM(message, durationMs := 1500) {
    ShowCenteredOverlay_Utils(message, durationMs, BANNER_ACCENT_ERROR)
}

; Activate window by winSpec; show graceful error and return false if not found.
TryActivateWindow_WM(winSpec, errorMessage := "❌ Error: Target window not found.") {
    if (!WinExist(winSpec)) {
        ShowNotification_WM(errorMessage)
        return false
    }
    try {
        WinActivate(winSpec)
        return true
    } catch {
        ShowNotification_WM(errorMessage)
        return false
    }
}

; Fast cached PID -> lowercase exe basename lookup (avoids OpenProcess handle churn across WinGetList scans).
WM_GetProcessNameCached(hwnd) {
    static pidCache := Map(), lastPruneTick := 0
    if (!hwnd)
        return ""
    pid := 0
    DllCall("User32\GetWindowThreadProcessId", "Ptr", hwnd, "UInt*", &pid)
    if (!pid)
        return ""
    now := A_TickCount
    if (pidCache.Count > 256 || (lastPruneTick && (now - lastPruneTick) > 30000)) {
        pidCache := Map()
        lastPruneTick := now
    } else if (!lastPruneTick) {
        lastPruneTick := now
    }
    if pidCache.Has(pid)
        return pidCache[pid]
    exe := ""
    try exe := StrLower(WinGetProcessName("ahk_id " hwnd))
    catch {
        return ""
    }
    if (exe != "")
        pidCache[pid] := exe
    return exe
}

; Teams chrome hard-exclude: sharing control bar + meeting compact view only.
; Chat (teams-chat.md) and full meeting (teams-meeting.md) MUST stay eligible.
; Do NOT FindFirst into meeting trees on the hot path — that stalls Place and looks
; like the meeting is ignored. Compact without a title prefix is detected via
; UIA root.Name only (dump Name still has "Meeting compact view | …"), cached per (hwnd, title).
WM_IsTeamsChromeHwnd(hwnd, preExe := "", preClass := "", preTitle := "") {
    static uiaCache := Map()
    if (!hwnd)
        return false
    exe := (preExe != "") ? preExe : WM_GetProcessNameCached(hwnd)
    class := preClass
    if (class = "") {
        try class := WinGetClass("ahk_id " hwnd)
        catch {
        }
    }
    isTeamsExe := (exe = "ms-teams.exe" || exe = "teams.exe" || exe = "msteams.exe")
    if (!isTeamsExe && class != "TeamsWebView")
        return false
    title := preTitle
    if (title = "") {
        try title := WinGetTitle("ahk_id " hwnd)
        catch {
        }
    }
    t := StrLower(title)

    ; --- Hard chrome by Win32 title ---
    if (InStr(t, "sharing control bar")
    || InStr(t, "barra de controle de compartilhamento")
    || InStr(t, "screen sharing toolbar"))
        return true
    if (InStr(t, "meeting compact view")
    || InStr(t, "modo de exibição compacto da reunião")
    || InStr(t, "modo de exibicao compacto da reuniao"))
        return true

    ; --- Eligible by Win32 title (no UIA tree walk) ---
    if (InStr(t, "chat |") || InStr(t, "bate-papo |"))
        return false

    now := A_TickCount
    if (uiaCache.Count > 64)
        uiaCache := Map()
    if uiaCache.Has(hwnd) {
        entry := uiaCache[hwnd]
        if (entry.title = t && (now - entry.tick) < 5000)
            return entry.result
    }

    ; Meeting-like title: allow unless UIA *root Name* says compact/share (cheap).
    ; Never FindFirst here — full meeting trees are huge and block rearrange.
    if (InStr(t, "| microsoft teams") || t = "microsoft teams") {
        res := false
        try {
            root := UIA.ElementFromHandle(hwnd)
            if (root) {
                uName := ""
                try uName := StrLower(root.Name)
                catch {
                }
                if (InStr(uName, "meeting compact view")
                || InStr(uName, "modo de exibição compacto da reunião")
                || InStr(uName, "modo de exibicao compacto da reuniao")
                || InStr(uName, "sharing control bar")
                || InStr(uName, "barra de controle de compartilhamento"))
                    res := true
            }
        } catch {
        }
        uiaCache[hwnd] := { title: t, tick: now, result: res }
        return res
    }

    ; Untitled / nonstandard Teams HWND only: short share strip or UIA Name chrome.
    h := 0
    try {
        rect := Buffer(16, 0)
        if DllCall("GetWindowRect", "ptr", hwnd, "ptr", rect)
            h := NumGet(rect, 12, "int") - NumGet(rect, 4, "int")
    } catch {
        h := 0
    }
    if (h > 0 && h <= 280)
        return true
    res := false
    try {
        root := UIA.ElementFromHandle(hwnd)
        if (root) {
            uName := ""
            try uName := StrLower(root.Name)
            catch {
            }
            if (InStr(uName, "sharing control bar")
            || InStr(uName, "barra de controle de compartilhamento")
            || InStr(uName, "meeting compact view")
            || InStr(uName, "modo de exibição compacto da reunião")
            || InStr(uName, "modo de exibicao compacto da reuniao"))
                res := true
            ; Share bar button — only on untitled/short path (not on titled meetings).
            else if (h > 0 && h <= 400) {
                if (root.FindFirst({ Name: "You're sharing your screen" })
                || root.FindFirst({ Name: "Você está compartilhando a tela" })
                || root.FindFirst({ Name: "Voce esta compartilhando a tela" }))
                    res := true
            }
        }
    } catch {
    }
    uiaCache[hwnd] := { title: t, tick: now, result: res }
    return res
}

; Handy, Clip Angel, Win+Shift+S clip UI, Teams chrome, and WindowManagement identity:
; skip for per-monitor cycling, move-to-monitor, tile, and auto-cursor.
WM_IsExcludedIndicatorWindow(hwnd, preClass := "", preTitle := "") {
    if (!hwnd)
        return false
    exe := WM_GetProcessNameCached(hwnd)
    if (exe = "")
        return false
    if (exe = "handy.exe" || exe = "clipangel.exe")
        return true
    if (exe = "screenclippinghost.exe" || exe = "snippingtool.exe" || exe = "screensketch.exe")
        return true
    title := preTitle
    if (title = "") {
        try title := WinGetTitle(hwnd)
        catch {
            return false
        }
    }
    if (WM_IsTeamsChromeHwnd(hwnd, exe, preClass, title))
        return true
    if (InStr(StrLower(title), "windowmanagement.ahk"))
        return true
    return false
}

WM_UsesAutomationDaemon() {
    global WM_USE_DAEMON := false, WM_USE_PIPE_IPC := false, WM_USE_EVENT_HOOK_CACHE := false
    return WM_USE_DAEMON && WM_USE_PIPE_IPC && WM_USE_EVENT_HOOK_CACHE
}

WMAutomation_SuppressCursorCentering(reason := "", durationMs := 0) {
    global g_WMAutomationSuppressUntil, g_WMAutomationSuppressReason
    durationMs := durationMs > 0 ? durationMs : WM_AUTOMATION_SWITCH_DEFAULT_MS
    g_WMAutomationSuppressUntil := A_TickCount + durationMs
    g_WMAutomationSuppressReason := reason
    if (WM_UsesAutomationDaemon()) {
        try WMIPC_BeginAutomationSwitch(reason, durationMs)
    }
    return g_WMAutomationSuppressUntil
}

WMAutomation_ClearCursorSuppression(reason := "") {
    global g_WMAutomationSuppressUntil, g_WMAutomationSuppressReason
    g_WMAutomationSuppressUntil := 0
    g_WMAutomationSuppressReason := ""
    if (WM_UsesAutomationDaemon()) {
        try WMIPC_EndAutomationSwitch(reason)
    }
}

WMAutomation_CursorCenteringSuppressed(hwnd := 0) {
    global g_WMAutomationSuppressUntil
    if (A_TickCount < g_WMAutomationSuppressUntil)
        return true
    if (WM_UsesAutomationDaemon()) {
        try {
            state := WMIPC_GetForegroundWindowState()
            if (state.Has("suppressCursorCentering") && state["suppressCursorCentering"])
                return true
        } catch {
        }
    }
    return false
}

; After SuppressCursorCentering, pass force := true if jump+flash is still desired.
WM_MaybeCenterMouse(hwnd, reason := "", force := false) {
    if (!hwnd)
        return false
    if (!force && WMAutomation_CursorCenteringSuppressed(hwnd))
        return false
    MoveMouseToCenter(hwnd)
    return true
}
