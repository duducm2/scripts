; =============================================================================
; Lib: AiCompanionCDP.ahk
; Always-on CDP AI Companion manager
; and WinHttp client for infra/cdp/ai_companion_cdp_server.py (127.0.0.1:8768).
; Included from Utils.ahk and Gemini.ahk.
; =============================================================================

global AI_COMPANION_CDP_PORT := 8768
global AI_COMPANION_CDP_CHROME_PORT := 9222

_AiCDP_RepoRoot() {
    static root := ""
    if (root != "")
        return root
    try {
        SplitPath(A_LineFile, , &libDir)
        SplitPath(libDir, , &parentDir)
        if (parentDir != "" && FileExist(parentDir . "\infra\cdp\ai_companion_cdp_server.py")) {
            root := parentDir
            return root
        }
    } catch {
    }
    root := A_ScriptDir
    return root
}

AiCompanionMode_Get() {
    return "cdp"
}

AiCompanionCDP_NormalizeCompanion(companionId := "") {
    if (companionId = "") {
        try companionId := ResolveGlobalAICompanion()
        catch {
            companionId := "gemini"
        }
    }
    c := StrLower(Trim(companionId))
    if (c = "enterprise" || c = "geminienterprise")
        return "enterprise"
    if (c = "gemini")
        return "gemini"
    return ""
}

AiCompanionMode_IsCDP(companionId := "") {
    return AiCompanionCDP_NormalizeCompanion(companionId) != ""
}

; --- Minimal JSON helpers (self-contained for Utils & Gemini hosts) ----------

_AiCDP_JsonEscape(s) {
    s := StrReplace(s, "\", "\\")
    s := StrReplace(s, '"', '\"')
    s := StrReplace(s, "`n", "\n")
    s := StrReplace(s, "`r", "\r")
    s := StrReplace(s, "`t", "\t")
    return s
}

_AiCDP_JsonEncode(val) {
    if (Type(val) = "Integer" || Type(val) = "Float")
        return String(val)
    if (Type(val) = "String")
        return '"' . _AiCDP_JsonEscape(val) . '"'
    if (Type(val) = "Map") {
        out := ""
        for k, v in val {
            if (out != "")
                out .= ","
            out .= '"' . _AiCDP_JsonEscape(String(k)) . '":' . _AiCDP_JsonEncode(v)
        }
        return "{" . out . "}"
    }
    if (Type(val) = "Array") {
        out := ""
        for item in val {
            if (out != "")
                out .= ","
            out .= _AiCDP_JsonEncode(item)
        }
        return "[" . out . "]"
    }
    if (val = true)
        return "true"
    if (val = false)
        return "false"
    return "null"
}

_AiCDP_JsonUnescape(s) {
    out := ""
    i := 1
    len := StrLen(s)
    while (i <= len) {
        ch := SubStr(s, i, 1)
        if (ch = "\" && i < len) {
            nxt := SubStr(s, i + 1, 1)
            if (nxt = '"') {
                out .= '"'
                i += 2
                continue
            } else if (nxt = "\") {
                out .= "\"
                i += 2
                continue
            } else if (nxt = "n") {
                out .= "`n"
                i += 2
                continue
            } else if (nxt = "r") {
                out .= "`r"
                i += 2
                continue
            } else if (nxt = "t") {
                out .= "`t"
                i += 2
                continue
            } else if (nxt = "/") {
                out .= "/"
                i += 2
                continue
            }
        }
        out .= ch
        i++
    }
    return out
}

_AiCDP_JsonGetBool(raw, key, defaultVal := false) {
    if RegExMatch(raw, '"' . key . '"\s*:\s*(true|false)', &m)
        return (m[1] = "true")
    return defaultVal
}

_AiCDP_JsonGetInt(raw, key, defaultVal := 0) {
    if RegExMatch(raw, '"' . key . '"\s*:\s*(-?\d+)', &m)
        return Integer(m[1])
    return defaultVal
}

_AiCDP_JsonGetStr(raw, key, defaultVal := "") {
    len := StrLen(raw)
    i := 1
    depth := 0
    insideStr := false
    escaped := false
    while (i <= len) {
        ch := SubStr(raw, i, 1)
        if (insideStr) {
            if (escaped)
                escaped := false
            else if (ch = "\")
                escaped := true
            else if (ch = '"')
                insideStr := false
            i++
            continue
        }
        if (ch = "{") {
            depth++
            i++
            continue
        }
        if (ch = "}") {
            depth--
            i++
            continue
        }
        if (ch = '"') {
            if (depth = 1) {
                keyStr := _AiCDP_ReadJsonString(raw, &i, len)
                while (i <= len && InStr(" `t`r`n", SubStr(raw, i, 1)))
                    i++
                if (i <= len && SubStr(raw, i, 1) = ":") {
                    i++
                    while (i <= len && InStr(" `t`r`n", SubStr(raw, i, 1)))
                        i++
                    if (keyStr = key) {
                        if (i <= len && SubStr(raw, i, 1) = '"')
                            return _AiCDP_ReadJsonString(raw, &i, len)
                        return defaultVal
                    }
                    continue
                }
                continue
            }
            insideStr := true
            i++
            continue
        }
        i++
    }
    return defaultVal
}

_AiCDP_ReadJsonString(raw, &pos, len) {
    ; pos points at opening quote '"'
    pos++
    out := ""
    while (pos <= len) {
        nextQuote := InStr(raw, '"', , pos)
        nextSlash := InStr(raw, '\', , pos)
        if (!nextQuote) {
            pos := len + 1
            return out
        }
        if (!nextSlash || nextQuote < nextSlash) {
            out .= SubStr(raw, pos, nextQuote - pos)
            pos := nextQuote + 1
            return out
        }
        if (nextSlash > pos)
            out .= SubStr(raw, pos, nextSlash - pos)
        if (nextSlash >= len) {
            pos := len + 1
            return out
        }
        esc := SubStr(raw, nextSlash + 1, 1)
        if (esc = '"')
            out .= '"'
        else if (esc = "\")
            out .= "\"
        else if (esc = "n")
            out .= "`n"
        else if (esc = "r")
            out .= "`r"
        else if (esc = "t")
            out .= "`t"
        else if (esc = "/")
            out .= "/"
        else if (esc = "b")
            out .= "`b"
        else if (esc = "f")
            out .= "`f"
        else if (esc = "u" && nextSlash + 5 <= len) {
            hex := SubStr(raw, nextSlash + 2, 4)
            try {
                cp := Integer("0x" . hex)
                if (cp >= 0xD800 && cp <= 0xDBFF && nextSlash + 11 <= len && SubStr(raw, nextSlash + 6, 2) = "\u") {
                    hex2 := SubStr(raw, nextSlash + 8, 4)
                    cp2 := Integer("0x" . hex2)
                    if (cp2 >= 0xDC00 && cp2 <= 0xDFFF) {
                        fullCp := 0x10000 + ((cp - 0xD800) << 10) + (cp2 - 0xDC00)
                        out .= Chr(fullCp)
                        pos := nextSlash + 12
                        continue
                    }
                }
                out .= Chr(cp)
            } catch {
                out .= "\u" . hex
            }
            pos := nextSlash + 6
            continue
        } else {
            out .= esc
        }
        pos := nextSlash + 2
    }
    return out
}

; Extracts top-level JSON objects `{...}` from a JSON array string while respecting
; quoted strings, backslash escapes, and nested braces.
_AiCDP_JsonArrayObjects(raw) {
    objs := []
    len := StrLen(raw)
    i := 1
    depth := 0
    inStr := false
    escaped := false
    objStart := 0
    while (i <= len) {
        ch := SubStr(raw, i, 1)
        if (inStr) {
            if (escaped) {
                escaped := false
            } else if (ch = "\") {
                escaped := true
            } else if (ch = '"') {
                inStr := false
            }
        } else {
            if (ch = '"') {
                inStr := true
            } else if (ch = "{") {
                if (depth = 0)
                    objStart := i
                depth++
            } else if (ch = "}" && depth > 0) {
                depth--
                if (depth = 0 && objStart > 0) {
                    objs.Push(SubStr(raw, objStart, i - objStart + 1))
                    objStart := 0
                }
            }
        }
        i++
    }
    return objs
}

_AiCDP_UrlHostNeedle(targetUrl) {
    if RegExMatch(Trim(targetUrl), "i)^https?://([^/?#]+)", &m)
        return StrLower(m[1])
    return ""
}

; --- Python / Server bootstrap -----------------------------------------------

AiCompanionCDP_FindPythonExe() {
    static cached := ""
    if (cached != "")
        return cached
    localApp := EnvGet("LOCALAPPDATA")
    candidates := [
        localApp . "\Python\pythoncore-3.14-64\python.exe",
        "C:\Users\fie7ca\AppData\Local\Python\pythoncore-3.14-64\python.exe"
    ]
    for glob in [
        localApp . "\Programs\Python\Python3*\python.exe",
        EnvGet("ProgramFiles") . "\Python3*\python.exe",
        "C:\Python3*\python.exe"
    ] {
        loop files glob, "F"
            candidates.Push(A_LoopFileFullPath)
    }
    if (FileExist(A_WinDir . "\py.exe"))
        candidates.Push(A_WinDir . "\py.exe")
    for c in candidates {
        if !FileExist(c)
            continue
        try {
            if (RunWait('"' . c . '" -c "import playwright"', , "Hide") = 0) {
                cached := '"' . c . '"'
                return cached
            }
        } catch {
        }
    }
    for c in candidates {
        if FileExist(c) {
            cached := '"' . c . '"'
            return cached
        }
    }
    for cmd in ["python", "py"] {
        try {
            if (RunWait(cmd . ' -c "import playwright"', , "Hide") = 0) {
                cached := cmd
                return cached
            }
        } catch {
        }
    }
    return "py"
}

if !IsSet(CDP_AGENT_LOG_ENABLED)
    global CDP_AGENT_LOG_ENABLED := false

_AiCDP_GetWinHttp(reset := false) {
    global EFF_CDP_REUSE_WINHTTP_AND_KEEPALIVE
    static sWhr := 0
    if (!IsSet(EFF_CDP_REUSE_WINHTTP_AND_KEEPALIVE) || !EFF_CDP_REUSE_WINHTTP_AND_KEEPALIVE) {
        whr := ComObject("WinHttp.WinHttpRequest.5.1")
        try whr.SetProxy(1)
        return whr
    }
    if (reset || !IsObject(sWhr)) {
        sWhr := ComObject("WinHttp.WinHttpRequest.5.1")
        try sWhr.SetProxy(1)
    }
    return sWhr
}

AiCompanionCDP_HealthOk(&cdpUp := false) {
    global AI_COMPANION_CDP_PORT
    cdpUp := false
    try {
        whr := _AiCDP_GetWinHttp()
        whr.Open("GET", "http://127.0.0.1:" . AI_COMPANION_CDP_PORT . "/health", false)
        whr.SetTimeouts(800, 800, 2000, 2000)
        whr.Send()
        if (whr.Status != 200)
            return false
        if (!InStr(whr.ResponseText, '"stale"')) {
            ; Legacy CDP server without /health stale detection: terminate via WMI so EnsureServer starts the updated script.
            try {
                wmi := ComObjGet("winmgmts:")
                procs := wmi.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE CommandLine LIKE '%ai_companion_cdp_server.py%'")
                for proc in procs {
                    try ProcessClose(Integer(proc.ProcessId))
                    catch {
                    }
                }
            } catch {
            }
            Sleep 150
            return false
        }
        if (_AiCDP_JsonGetBool(whr.ResponseText, "stale", false)) {
            try {
                shut := ComObject("WinHttp.WinHttpRequest.5.1")
                try shut.SetProxy(1)
                shut.Open("POST", "http://127.0.0.1:" . AI_COMPANION_CDP_PORT . "/shutdown", false)
                shut.SetTimeouts(300, 300, 500, 500)
                shut.Send("{}")
            } catch {
            }
            Sleep 150
            return false
        }
        cdpUp := _AiCDP_JsonGetBool(whr.ResponseText, "cdp_up", true)
        return true
    } catch {
        try _AiCDP_GetWinHttp(true)
        return false
    }
}

AiCompanionCDP_KillStaleServer() {
    try {
        wmi := ComObjGet("winmgmts:")
        procs := wmi.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE CommandLine LIKE '%ai_companion_cdp_server.py%'")
        for proc in procs {
            try ProcessClose(Integer(proc.ProcessId))
            catch {
            }
        }
    } catch {
    }
}

global g_AiCompanionCDP_LastRefreshTick := 0
global g_AiCompanionCDP_VerifiedServerPid := 0
global g_AiCompanionCDP_VerifiedServerMtime := ""
global g_AiCompanionCDP_LastMtimeCheckTick := 0
global g_AiCompanionCDP_CachedHwnd := 0
global g_AiCompanionCDP_CachedPid := 0

; Sub-millisecond (<0.1ms) Win32 TCP listener PID lookup for 127.0.0.1:<port> (no subprocess / no WMI).
AiCompanionCDP_QueryPortPid(port := 9222) {
    global EFF_WIN32_PORT_PID_PROBE
    if (IsSet(EFF_WIN32_PORT_PID_PROBE) && EFF_WIN32_PORT_PID_PROBE && IsSet(Runtime_QueryListeningPortPid))
        return Runtime_QueryListeningPortPid(port)
    try {
        size := 0
        ; AF_INET = 2, TCP_TABLE_OWNER_PID_LISTENER = 3
        DllCall("iphlpapi\GetExtendedTcpTable", "Ptr", 0, "UInt*", &size, "Int", 0, "UInt", 2, "Int", 3, "UInt", 0, "UInt")
        if (size <= 0)
            return 0
        buf := Buffer(size, 0)
        res := DllCall("iphlpapi\GetExtendedTcpTable", "Ptr", buf, "UInt*", &size, "Int", 0, "UInt", 2, "Int", 3, "UInt", 0, "UInt")
        if (res != 0)
            return 0
        numEntries := NumGet(buf, 0, "UInt")
        loop numEntries {
            offset := 4 + (A_Index - 1) * 24
            if (offset + 24 > size)
                break
            rawPort := NumGet(buf, offset + 8, "UInt")
            localPort := ((rawPort & 0xFF) << 8) | ((rawPort >> 8) & 0xFF)
            if (localPort = port) {
                owningPid := NumGet(buf, offset + 20, "UInt")
                if (owningPid > 0)
                    return owningPid
            }
        }
    } catch {
    }
    return 0
}

AiCompanionCDP_FastReadyCheck(&cdpUp := false) {
    global AI_COMPANION_CDP_PORT, AI_COMPANION_CDP_CHROME_PORT
    global g_AiCompanionCDP_VerifiedServerPid, g_AiCompanionCDP_VerifiedServerMtime, g_AiCompanionCDP_LastMtimeCheckTick

    if (!IsSet(g_AiCompanionCDP_VerifiedServerPid) || !g_AiCompanionCDP_VerifiedServerPid)
        return false

    bridgePid := AiCompanionCDP_QueryPortPid(AI_COMPANION_CDP_PORT)
    if (!bridgePid || bridgePid != g_AiCompanionCDP_VerifiedServerPid)
        return false

    now := A_TickCount
    if (!IsSet(g_AiCompanionCDP_LastMtimeCheckTick) || (now - g_AiCompanionCDP_LastMtimeCheckTick) > 3000) {
        g_AiCompanionCDP_LastMtimeCheckTick := now
        py := _AiCDP_RepoRoot() . "\infra\cdp\ai_companion_cdp_server.py"
        curMtime := ""
        try curMtime := FileGetTime(py, "M")
        catch {
            return false
        }
        if (curMtime = "" || curMtime != g_AiCompanionCDP_VerifiedServerMtime) {
            g_AiCompanionCDP_VerifiedServerPid := 0
            return false
        }
    }

    cdpUp := (AiCompanionCDP_QueryPortPid(AI_COMPANION_CDP_CHROME_PORT) > 0)
    return true
}

AiCompanionCDP_RecordVerifiedServer() {
    global AI_COMPANION_CDP_PORT
    global g_AiCompanionCDP_VerifiedServerPid, g_AiCompanionCDP_VerifiedServerMtime, g_AiCompanionCDP_LastMtimeCheckTick
    bridgePid := AiCompanionCDP_QueryPortPid(AI_COMPANION_CDP_PORT)
    if (bridgePid > 0) {
        py := _AiCDP_RepoRoot() . "\infra\cdp\ai_companion_cdp_server.py"
        try {
            g_AiCompanionCDP_VerifiedServerMtime := FileGetTime(py, "M")
            g_AiCompanionCDP_VerifiedServerPid := bridgePid
            g_AiCompanionCDP_LastMtimeCheckTick := A_TickCount
        } catch {
        }
    }
}

AiCompanionCDP_EnsureServer(&cdpUp := false) {
    if AiCompanionCDP_FastReadyCheck(&cdpUp)
        return true
    if AiCompanionCDP_HealthOk(&cdpUp) {
        AiCompanionCDP_RecordVerifiedServer()
        return true
    }
    repoRoot := _AiCDP_RepoRoot()
    py := repoRoot . "\infra\cdp\ai_companion_cdp_server.py"
    if !FileExist(py)
        return false
    pyExe := AiCompanionCDP_FindPythonExe()
    loop 3 {
        AiCompanionCDP_KillStaleServer()
        Sleep 150
        psPid := 0
        try Run(pyExe . ' -u "' . py . '"', repoRoot, "Hide", &psPid)
        catch {
            Sleep 250
            continue
        }
        deadline := A_TickCount + 8000
        while (A_TickCount < deadline) {
            if AiCompanionCDP_HealthOk(&cdpUp) {
                AiCompanionCDP_RecordVerifiedServer()
                return true
            }
            Sleep 100
        }
    }
    return false
}

QuickUpdate_RefreshCdpServer(&cdpUp := false) {
    global g_AiCompanionCDP_LastRefreshTick, g_AiCompanionCDP_VerifiedServerPid
    try {
        g_AiCompanionCDP_LastRefreshTick := A_TickCount
        g_AiCompanionCDP_VerifiedServerPid := 0
        AiCompanionCDP_KillStaleServer()
        Sleep 120
        return AiCompanionCDP_EnsureServer(&cdpUp)
    } catch {
        return false
    }
}

AiCompanionCDP_TrySelfHealServer(&cdpUp := false, minIntervalMs := 2500) {
    global g_AiCompanionCDP_LastRefreshTick, g_AiCompanionCDP_VerifiedServerPid
    g_AiCompanionCDP_VerifiedServerPid := 0
    now := A_TickCount
    if (g_AiCompanionCDP_LastRefreshTick > 0 && (now - g_AiCompanionCDP_LastRefreshTick) < minIntervalMs) {
        return AiCompanionCDP_EnsureServer(&cdpUp)
    }
    return QuickUpdate_RefreshCdpServer(&cdpUp)
}

global g_AiCompanionCDP_LastError := ""

AiCompanionCDP_GetLastError() {
    global g_AiCompanionCDP_LastError
    return g_AiCompanionCDP_LastError
}

AiCompanionCDP_FormatError(rawErr := "", companionId := "") {
    err := Trim(rawErr)
    if (err = "")
        return "Unknown CDP error — check companion Chrome window"
    low := StrLower(err)
    compLabel := (StrLower(Trim(companionId)) = "enterprise") ? "Gemini Enterprise" : "Gemini"
    if (InStr(low, "auth_required"))
        return "Sign in required in CDP Chrome — press Win+Alt+Shift+I to open " . compLabel . " (CDP) and log in"
    if (InStr(low, "cdp_not_running") || InStr(low, "cdp_launch_failed") || InStr(low, "cdp_unreachable") || InStr(low, "econnrefused"))
        return "CDP Chrome is not open — press Win+Alt+Shift+I to open " . compLabel
    if (InStr(low, "cdp server unavailable") || InStr(low, "0x80072efd") || InStr(low, "winhttp") || InStr(low, "conexão com o servidor") || InStr(low, "connection with the server"))
        return "CDP bridge unavailable — check Python / port 8768"
    if (InStr(low, "composer_not_found"))
        return compLabel . " prompt box not found — wait for page load or sign in"
    if (InStr(low, "no_response_found"))
        return "No AI reply found in this " . compLabel . " chat yet"
    if (InStr(low, "model_not_found:")) {
        mName := Trim(SubStr(err, InStr(low, "model_not_found:") + 16))
        return "Model '" . mName . "' not found in " . compLabel . " picker"
    }
    if (InStr(low, "empty_model"))
        return "No model configured for " . compLabel . " — press Shift+L to set one"
    if (InStr(low, "read_aloud_not_found"))
        return "Read aloud button not available on last reply"
    if (InStr(low, "new_chat_not_found"))
        return "Could not start a new chat in " . compLabel . " CDP tab"
    if (InStr(low, "only_one_tab"))
        return "Only 1 " . compLabel . " tab open — keeping it open"
    if (InStr(low, "file_upload_timeout"))
        return "Context file(s) did not finish uploading in " . compLabel . " — prompt was NOT sent"
    if (InStr(low, "file_upload_failed"))
        return "Context file upload failed in " . compLabel . " — prompt was NOT sent"
    if (InStr(low, "file_not_found"))
        return "Context file(s) not found on disk — prompt was NOT sent"
    if (InStr(low, "file_attach_failed"))
        return "Could not attach context file(s) in " . compLabel . " CDP Chrome"
    if (InStr(low, "paste_failed"))
        return "Could not paste text into " . compLabel . " CDP composer"
    if (InStr(low, "unsupported companion"))
        return "Current AI companion does not support CDP mode"
    return err
}

AiCompanionCDP_NotifyError(actionLabel, rawErr := "", companionId := "", durationMs := 2800) {
    global g_AiCompanionCDP_LastError
    err := (rawErr != "") ? rawErr : g_AiCompanionCDP_LastError
    msg := "❌ " . actionLabel . ": " . AiCompanionCDP_FormatError(err, companionId)
    try ShowCenteredOverlay_Utils(msg, durationMs, BANNER_ACCENT_ERROR)
    catch {
        try ToolTip(msg)
        catch {
        }
    }
}

_AiCDP_GetActiveWindowTitle(companionId := "") {
    try {
        activeHwnd := WinExist("A")
        if (activeHwnd && AiCompanionCDP_IsHwndCdpChrome(activeHwnd)) {
            t := Trim(WinGetTitle("ahk_id " activeHwnd))
            if (t != "")
                return t
        }
    } catch {
    }
    try {
        cdpHwnd := AiCompanionCDP_FindWindowHwnd(0, companionId)
        if (cdpHwnd) {
            t := Trim(WinGetTitle("ahk_id " cdpHwnd))
            if (t != "")
                return t
        }
    } catch {
    }
    return ""
}

AiCompanionCDP_Post(endpoint, payload, timeoutMs := 25000, allowLaunch := false) {
    global AI_COMPANION_CDP_PORT, g_AiCompanionCDP_LastError, g_StandardLoadingBarGui
    
    ; Ensure logging helper exists
    if !IsSet(SafeDebugLog)
        SafeDebugLog := (*) => 0
    cdpUp := false
    if !AiCompanionCDP_EnsureServer(&cdpUp) {
        g_AiCompanionCDP_LastError := "CDP server unavailable"
        return { ok: false, raw: "", error: "CDP server unavailable" }
    }

    if (!cdpUp && !allowLaunch) {
        g_AiCompanionCDP_LastError := "CDP_NOT_RUNNING"
        return { ok: false, raw: "", error: "CDP_NOT_RUNNING" }
    }

    isPassivePoll := (endpoint = "/status" || endpoint = "/close_tab" || endpoint = "/whatsapp/ready" || endpoint = "/navigate_response")
    ; Never retry /paste or /submit after dispatch: a slow/timed-out request may already have submitted.
    isMutatingSend := (endpoint = "/paste" || endpoint = "/submit")
    effectiveTimeout := timeoutMs
    shownColdNotice := false
    if (!cdpUp && allowLaunch && !isPassivePoll) {
        if (effectiveTimeout < 60000)
            effectiveTimeout := 60000
        if (!IsSet(g_StandardLoadingBarGui) || !IsObject(g_StandardLoadingBarGui)) {
            try {
                StandardLoadingBar_Show("⏳ CDP Chrome is closed — starting it now (first run may take longer)…",
                    BANNER_ACCENT_INTERMEDIATE, { passive: true, noActivate: true, centerOnHwnd: 0 })
                shownColdNotice := true
            } catch {
            }
        }
    }

    startTime := A_TickCount
    global EFF_GATE_AGENT_DEBUG_IO, CDP_AGENT_LOG_ENABLED
    doCdpLog := !(IsSet(EFF_GATE_AGENT_DEBUG_IO) && EFF_GATE_AGENT_DEBUG_IO) || CDP_AGENT_LOG_ENABLED
    ; #region agent log
    if (doCdpLog) {
        SafeDebugLog Format(
            "{`"id`":`"log_{1}_{2}`",`"timestamp`":{3},`"location`":`"Lib\AiCompanionCDP.ahk`",`"message`":`"AiCompanionCDP_Post request started`",`"data`":{`"endpoint`":`"{4}`"},`"sessionId`":`"debug-session`",`"runId`":`"run1`",`"hypothesisId`":`"debug-timeout`"}`n",
            A_TickCount, Random(1000, 9999), A_TickCount, endpoint)
    }
    ; #endregion

    if (allowLaunch && payload is Map && !payload.Has("launch_if_down"))
        payload["launch_if_down"] := true
    if (payload is Map && !payload.Has("active_title")) {
        compId := payload.Has("companion") ? payload["companion"] : ""
        activeTitle := _AiCDP_GetActiveWindowTitle(compId)
        if (activeTitle != "")
            payload["active_title"] := activeTitle
    }

    body := _AiCDP_JsonEncode(payload)
    maxAttempts := (isPassivePoll || isMutatingSend) ? 1 : 3
    lastRes := { ok: false, raw: "", error: "CDP request failed" }
    loop maxAttempts {
        try {
            whr := _AiCDP_GetWinHttp(A_Index > 1)
            whr.Open("POST", "http://127.0.0.1:" . AI_COMPANION_CDP_PORT . endpoint, false)
            whr.SetRequestHeader("Content-Type", "application/json; charset=utf-8")
            whr.SetTimeouts(2000, 2000, effectiveTimeout, effectiveTimeout)
            whr.Send(body)
            raw := whr.ResponseText
            ok := _AiCDP_JsonGetBool(raw, "ok", false)
            err := _AiCDP_JsonGetStr(raw, "error", "")
            g_AiCompanionCDP_LastError := ok ? "" : err
            lastRes := { ok: ok, raw: raw, error: err }

            elapsedTime := A_TickCount - startTime
            ; #region agent log
            if (doCdpLog) {
                SafeDebugLog Format(
                    "{`"id`":`"log_{1}_{2}`",`"timestamp`":{3},`"location`":`"Lib\AiCompanionCDP.ahk`",`"message`":`"AiCompanionCDP_Post request completed`",`"data`":{`"endpoint`":`"{4}`",`"ok`":{5},`"elapsedTime`":{6}},`"sessionId`":`"debug-session`",`"runId`":`"run1`",`"hypothesisId`":`"debug-timeout`"}`n",
                    A_TickCount, Random(1000, 9999), A_TickCount, endpoint, ok, elapsedTime)
            }
            ; #endregion

            if (ok)
                break
            lowErr := StrLower(err)
            isFatal := InStr(lowErr, "auth_required") || InStr(lowErr, "unsupported") || InStr(lowErr, "empty_contact") || InStr(lowErr, "empty_model") || InStr(lowErr, "only_one_tab") || InStr(lowErr, "contact_not_found:") || InStr(lowErr, "whatsapp_search_not_found") || InStr(lowErr, "whatsapp_composer_not_found") || InStr(lowErr, "file_attach_failed") || InStr(lowErr, "whatsapp_send_not_confirmed")
            if (A_Index < maxAttempts && !isFatal) {
                needsBridgeHeal := InStr(lowErr, "target") || InStr(lowErr, "browser") || InStr(lowErr, "context") || InStr(lowErr, "closed") || InStr(lowErr, "cdp_") || InStr(lowErr, "connect") || InStr(lowErr, "timeout") || (A_Index >= 2)
                if (needsBridgeHeal) {
                    if !AiCompanionCDP_TrySelfHealServer(&cdpUp) {
                        Sleep 300
                        if !AiCompanionCDP_EnsureServer(&cdpUp) {
                            g_AiCompanionCDP_LastError := "CDP server unavailable"
                            lastRes := { ok: false, raw: "", error: "CDP server unavailable" }
                            break
                        }
                    }
                }
                Sleep 600
                continue
            }
            break
        } catch as e {
            elapsedTime := A_TickCount - startTime
            ; #region agent log
            SafeDebugLog Format(
                "{`"id`":`"log_{1}_{2}`",`"timestamp`":{3},`"location`":`"Lib\AiCompanionCDP.ahk`",`"message`":`"AiCompanionCDP_Post request failed`",`"data`":{`"endpoint`":`"{4}`",`"error`":`"{5}`",`"elapsedTime`":{6}},`"sessionId`":`"debug-session`",`"runId`":`"run1`",`"hypothesisId`":`"debug-timeout`"}`n",
                A_TickCount, Random(1000, 9999), A_TickCount, endpoint, e.Message, elapsedTime)
            ; #endregion

            g_AiCompanionCDP_LastError := e.Message
            lastRes := { ok: false, raw: "", error: e.Message }
            if (A_Index < maxAttempts) {
                if !AiCompanionCDP_TrySelfHealServer(&cdpUp) {
                    Sleep 300
                    if !AiCompanionCDP_EnsureServer(&cdpUp) {
                        g_AiCompanionCDP_LastError := "CDP server unavailable"
                        lastRes := { ok: false, raw: "", error: "CDP server unavailable" }
                        break
                    }
                }
                Sleep 600
                continue
            }
            break
        }
    }
    if (shownColdNotice) {
        try StandardLoadingBar_Hide(0)
        catch {
        }
    }
    return lastRes
}

; --- Direct Chrome CDP HTTP helpers (port 9222 fallback) ---------------------

AiCompanionCDP_IsChromeCdpUp(timeoutMs := 600) {
    global AI_COMPANION_CDP_CHROME_PORT
    try {
        whr := ComObject("WinHttp.WinHttpRequest.5.1")
        try whr.SetProxy(1)
        whr.Open("GET", "http://127.0.0.1:" . AI_COMPANION_CDP_CHROME_PORT . "/json/version", false)
        whr.SetTimeouts(timeoutMs, timeoutMs, timeoutMs, timeoutMs)
        whr.Send()
        return (whr.Status = 200)
    } catch {
        return false
    }
}

_AiCDP_FindChromeExe() {
    candidates := [
        EnvGet("ProgramFiles") . "\Google\Chrome\Application\chrome.exe",
        EnvGet("ProgramFiles(x86)") . "\Google\Chrome\Application\chrome.exe",
        EnvGet("LOCALAPPDATA") . "\Google\Chrome\Application\chrome.exe"
    ]
    for c in candidates {
        if (c != "" && FileExist(c))
            return '"' . c . '"'
    }
    return "chrome.exe"
}

AiCompanionCDP_DirectOpenUrl(targetUrl, matchNeedle := "", activate := false, companionId := "") {
    global AI_COMPANION_CDP_CHROME_PORT
    baseUrl := "http://127.0.0.1:" . AI_COMPANION_CDP_CHROME_PORT
    if !AiCompanionCDP_IsChromeCdpUp(800)
        return { ok: false, hwnd: 0, error: "CDP_NOT_RUNNING" }

    ; 1. Check /json/list for an already-open tab matching matchNeedle and activate it.
    if (matchNeedle != "") {
        try {
            whr := ComObject("WinHttp.WinHttpRequest.5.1")
            try whr.SetProxy(1)
            whr.Open("GET", baseUrl . "/json/list", false)
            whr.SetTimeouts(800, 800, 2000, 2000)
            whr.Send()
            if (whr.Status = 200) {
                raw := whr.ResponseText
                needleLow := StrLower(matchNeedle)
                for obj in _AiCDP_JsonArrayObjects(raw) {
                    if (_AiCDP_JsonGetStr(obj, "type", "") != "page")
                        continue
                    tabUrl := StrLower(_AiCDP_JsonGetStr(obj, "url", ""))
                    if !InStr(tabUrl, needleLow)
                        continue
                    tabId := _AiCDP_JsonGetStr(obj, "id", "")
                    if (tabId != "") {
                        try {
                            act := ComObject("WinHttp.WinHttpRequest.5.1")
                            try act.SetProxy(1)
                            act.Open("GET", baseUrl . "/json/activate/" . tabId, false)
                            act.SetTimeouts(800, 800, 2000, 2000)
                            act.Send()
                        } catch {
                        }
                        hwnd := activate ? AiCompanionCDP_ActivateWindow(0, companionId) : AiCompanionCDP_FindWindowHwnd(0, companionId)
                        return { ok: true, hwnd: hwnd, error: "" }
                    }
                }
            }
        } catch {
        }
    }

    ; 2. No matching tab yet — open a new tab directly inside the running CDP Chrome window.
    for method in ["PUT", "GET"] {
        try {
            whr := ComObject("WinHttp.WinHttpRequest.5.1")
            try whr.SetProxy(1)
            whr.Open(method, baseUrl . "/json/new?" . targetUrl, false)
            whr.SetTimeouts(1000, 1000, 4000, 4000)
            whr.Send()
            if (whr.Status >= 200 && whr.Status < 300) {
                hwnd := activate ? AiCompanionCDP_ActivateWindow(0, companionId) : AiCompanionCDP_FindWindowHwnd(0, companionId)
                return { ok: true, hwnd: hwnd, error: "" }
            }
        } catch {
        }
    }
    return { ok: false, hwnd: 0, error: "CDP_DIRECT_OPEN_FAILED" }
}

AiCompanionCDP_DirectLaunchChrome(targetUrl, minimized := true, waitMs := 15000, companionId := "", matchNeedle := "") {
    effectiveNeedle := (Trim(matchNeedle) != "") ? Trim(matchNeedle) : _AiCDP_UrlHostNeedle(targetUrl)
    if AiCompanionCDP_IsChromeCdpUp(600)
        return AiCompanionCDP_DirectOpenUrl(targetUrl, effectiveNeedle, !minimized, companionId)

    ; Never spawn a second chrome.exe against GeminiCDP while a GeminiCDP Chrome process
    ; is already running or starting up (Chrome's ProcessSingleton would open a 2nd window).
    if (AiCompanionCDP_GetProcessPids().Count > 0) {
        graceDeadline := A_TickCount + Min(waitMs, 8000)
        while (A_TickCount < graceDeadline) {
            if AiCompanionCDP_IsChromeCdpUp(500)
                return AiCompanionCDP_DirectOpenUrl(targetUrl, effectiveNeedle, !minimized, companionId)
            Sleep 250
        }
        existingHwnd := minimized ? AiCompanionCDP_FindWindowHwnd(0, companionId) : AiCompanionCDP_ActivateWindow(0, companionId)
        if (existingHwnd > 0)
            return { ok: true, hwnd: existingHwnd, error: "" }
        return { ok: false, hwnd: 0, error: "CDP_UNREACHABLE" }
    }

    cdpProfile := EnvGet("LOCALAPPDATA") . "\GeminiCDP"
    chromeExe := _AiCDP_FindChromeExe()
    cmd := chromeExe . ' --user-data-dir="' . cdpProfile . '" --remote-debugging-port=9222 --disable-features=CalculateNativeWindowOcclusion --disable-backgrounding-occluded-windows'
    if (minimized)
        cmd .= " --start-minimized"
    cmd .= ' "' . targetUrl . '"'

    try Run(cmd, , minimized ? "Min" : "")
    catch {
        return { ok: false, hwnd: 0, error: "CDP_LAUNCH_FAILED" }
    }

    deadline := A_TickCount + waitMs
    while (A_TickCount < deadline) {
        if AiCompanionCDP_IsChromeCdpUp(500) {
            hwnd := minimized ? AiCompanionCDP_FindWindowHwnd(0, companionId) : AiCompanionCDP_ActivateWindow(0, companionId)
            return { ok: true, hwnd: hwnd, error: "" }
        }
        Sleep 300
    }
    return { ok: false, hwnd: 0, error: "CDP_LAUNCH_FAILED" }
}

; --- High-level Companion Operations -----------------------------------------

AiCompanionCDP_GetProcessPids(allowWmiFallback := true) {
    global AI_COMPANION_CDP_CHROME_PORT
    pids := Map()
    portPid := AiCompanionCDP_QueryPortPid(IsSet(AI_COMPANION_CDP_CHROME_PORT) ? AI_COMPANION_CDP_CHROME_PORT : 9222)
    if (portPid > 0) {
        pids[portPid] := true
        return pids
    }
    if (!allowWmiFallback)
        return pids
    try {
        wmi := ComObjGet("winmgmts:")
        procs := wmi.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE Name='chrome.exe' AND (CommandLine LIKE '%GeminiCDP%' OR CommandLine LIKE '%remote-debugging-port=9222%')")
        for proc in procs {
            try pid := Integer(proc.ProcessId)
            catch
                continue
            if (pid > 0)
                pids[pid] := true
        }
    } catch {
    }
    return pids
}

_AiCDP_IsValidChromeWindow(hwnd, expectedPid := 0) {
    if (!hwnd || !DllCall("IsWindow", "ptr", hwnd, "int") || !DllCall("IsWindowVisible", "ptr", hwnd, "int"))
        return false
    if (expectedPid > 0) {
        winPid := 0
        DllCall("GetWindowThreadProcessId", "ptr", hwnd, "uint*", &winPid)
        if (winPid != expectedPid)
            return false
    }
    clsBuf := Buffer(128, 0)
    DllCall("GetClassNameW", "ptr", hwnd, "ptr", clsBuf, "int", 64)
    if (StrGet(clsBuf, "UTF-16") != "Chrome_WidgetWin_1")
        return false
    return (DllCall("GetWindowTextLengthW", "ptr", hwnd, "int") > 0)
}

AiCompanionCDP_FindWindowHwnd(preferredHwnd := 0, companionId := "", fastOnly := false) {
    global AI_COMPANION_CDP_CHROME_PORT, g_AiCompanionCDP_CachedHwnd, g_AiCompanionCDP_CachedPid

    portPid := AiCompanionCDP_QueryPortPid(IsSet(AI_COMPANION_CDP_CHROME_PORT) ? AI_COMPANION_CDP_CHROME_PORT : 9222)
    if (portPid > 0) {
        if (preferredHwnd && _AiCDP_IsValidChromeWindow(preferredHwnd, portPid)) {
            g_AiCompanionCDP_CachedHwnd := preferredHwnd
            g_AiCompanionCDP_CachedPid := portPid
            return preferredHwnd
        }
        if (IsSet(g_AiCompanionCDP_CachedHwnd) && g_AiCompanionCDP_CachedHwnd && _AiCDP_IsValidChromeWindow(g_AiCompanionCDP_CachedHwnd, portPid)) {
            return g_AiCompanionCDP_CachedHwnd
        }
        try {
            for hwnd in WinGetList("ahk_pid " portPid " ahk_class Chrome_WidgetWin_1") {
                if (_AiCDP_IsValidChromeWindow(hwnd, portPid)) {
                    g_AiCompanionCDP_CachedHwnd := hwnd
                    g_AiCompanionCDP_CachedPid := portPid
                    return hwnd
                }
            }
        } catch {
        }
        return 0
    }

    if (fastOnly)
        return 0

    cdpPids := AiCompanionCDP_GetProcessPids(true)

    if (preferredHwnd && WinExist("ahk_id " preferredHwnd)) {
        if (cdpPids.Count = 0)
            return preferredHwnd
        try {
            winPid := WinGetPID("ahk_id " preferredHwnd)
            if cdpPids.Has(winPid) {
                g_AiCompanionCDP_CachedHwnd := preferredHwnd
                g_AiCompanionCDP_CachedPid := winPid
                return preferredHwnd
            }
        } catch {
        }
    }

    ; 1. Prefer the Chrome process launched with the dedicated GeminiCDP profile / port 9222.
    for pid, _ in cdpPids {
        try {
            for hwnd in WinGetList("ahk_pid " pid " ahk_class Chrome_WidgetWin_1") {
                title := ""
                try title := WinGetTitle("ahk_id " hwnd)
                if (title != "") {
                    g_AiCompanionCDP_CachedHwnd := hwnd
                    g_AiCompanionCDP_CachedPid := pid
                    return hwnd
                }
            }
        } catch {
        }
    }

    ; 2. Fallback only when WMI PID lookup returned empty: match visible Chrome_WidgetWin_1 windows by companion/chat title.
    if (cdpPids.Count > 0)
        return 0
    rawComp := StrLower(Trim(companionId))
    comp := (rawComp = "whatsapp" || rawComp = "teams") ? rawComp : AiCompanionCDP_NormalizeCompanion(companionId)
    for hwnd in WinGetList("ahk_exe chrome.exe ahk_class Chrome_WidgetWin_1") {
        title := ""
        try title := WinGetTitle("ahk_id " hwnd)
        if (title = "")
            continue
        if (comp = "enterprise") {
            if (InStr(title, "Vertex AI Search") || InStr(title, "AskBosch") || InStr(title, "Gemini Enterprise"))
                return hwnd
        } else if (comp = "whatsapp") {
            if InStr(title, "WhatsApp")
                return hwnd
        } else if (comp = "teams") {
            if InStr(title, "Teams")
                return hwnd
        } else if (InStr(title, "Gemini")) {
            return hwnd
        }
    }
    return 0
}

_AiCDP_ForceForegroundWindow(hwnd) {
    if (!hwnd)
        return false
    fg := DllCall("User32\GetForegroundWindow", "Ptr")
    if (fg = hwnd)
        return true
    curTid := DllCall("Kernel32\GetCurrentThreadId", "UInt")
    fgTid := fg ? DllCall("User32\GetWindowThreadProcessId", "Ptr", fg, "Ptr", 0, "UInt") : 0
    tgtTid := DllCall("User32\GetWindowThreadProcessId", "Ptr", hwnd, "Ptr", 0, "UInt")
    attachedFg := false
    attachedTgt := false
    try {
        if (fgTid && fgTid != curTid) {
            DllCall("User32\AttachThreadInput", "UInt", curTid, "UInt", fgTid, "Int", 1)
            attachedFg := true
        }
        if (tgtTid && tgtTid != curTid && tgtTid != fgTid) {
            DllCall("User32\AttachThreadInput", "UInt", curTid, "UInt", tgtTid, "Int", 1)
            attachedTgt := true
        }
        DllCall("User32\BringWindowToTop", "Ptr", hwnd)
        DllCall("User32\SetForegroundWindow", "Ptr", hwnd)
    } finally {
        if (attachedTgt)
            DllCall("User32\AttachThreadInput", "UInt", curTid, "UInt", tgtTid, "Int", 0)
        if (attachedFg)
            DllCall("User32\AttachThreadInput", "UInt", curTid, "UInt", fgTid, "Int", 0)
    }
    return (DllCall("User32\GetForegroundWindow", "Ptr") = hwnd)
}

AiCompanionCDP_ActivateWindow(preferredHwnd := 0, companionId := "") {
    hwnd := 0
    loop 3 {
        hwnd := AiCompanionCDP_FindWindowHwnd(A_Index = 1 ? preferredHwnd : 0, companionId)
        if (!hwnd || !DllCall("IsWindow", "ptr", hwnd, "int")) {
            Sleep 60
            continue
        }
        try {
            if DllCall("User32\IsIconic", "Ptr", hwnd, "Int")
                DllCall("User32\ShowWindow", "Ptr", hwnd, "Int", 9) ; SW_RESTORE
            if (DllCall("User32\GetForegroundWindow", "Ptr") = hwnd)
                return hwnd
            try WinActivate("ahk_id " hwnd)
            if (DllCall("User32\GetForegroundWindow", "Ptr") = hwnd || WinWaitActive("ahk_id " hwnd, , 0.08))
                return hwnd
            if _AiCDP_ForceForegroundWindow(hwnd)
                return hwnd
            if WinWaitActive("ahk_id " hwnd, , 0.15)
                return hwnd
        } catch {
        }
        Sleep 50
    }
    return hwnd
}

AiCompanionCDP_DetectCompanionFromTitle(title) {
    t := StrLower(Trim(title))
    if (t = "")
        return ""
    if (InStr(t, "gemini enterprise") || InStr(t, "vertex ai search") || InStr(t, "askbosch"))
        return "enterprise"
    if (InStr(t, "copilot"))
        return "copilot"
    if (InStr(t, "gemini"))
        return "gemini"
    return ""
}

AiCompanionCDP_CaptureChromeContext(preferredHwnd := 0) {
    hwnd := 0
    try {
        if (preferredHwnd && DllCall("IsWindow", "ptr", preferredHwnd) && WinExist("ahk_id " preferredHwnd))
            hwnd := preferredHwnd
    } catch {
        hwnd := 0
    }
    if (!hwnd) {
        try hwnd := WinGetID("A")
        catch {
            hwnd := 0
        }
    }
    if (!hwnd || !WinExist("ahk_id " hwnd))
        return { hwnd: 0, title: "", companion: "" }
    try {
        if (StrLower(WinGetProcessName("ahk_id " hwnd)) != "chrome.exe")
            return { hwnd: 0, title: "", companion: "" }
        title := WinGetTitle("ahk_id " hwnd)
        companion := AiCompanionCDP_DetectCompanionFromTitle(title)
        return { hwnd: hwnd, title: title, companion: companion }
    } catch {
        return { hwnd: 0, title: "", companion: "" }
    }
}

AiCompanionCDP_Ensure(companionId := "", activate := false, newTab := false, activeTitle := "", targetId := "") {
    comp := AiCompanionCDP_NormalizeCompanion(companionId)
    if (comp = "")
        return { ok: false, hwnd: 0, targetId: "", error: "Unsupported companion" }

    resolvedTitle := Trim(activeTitle)
    if (resolvedTitle = "")
        resolvedTitle := _AiCDP_GetActiveWindowTitle(comp)

    preActivated := false
    warmHwnd := 0
    if (activate && !newTab) {
        warmHwnd := AiCompanionCDP_FindWindowHwnd(0, comp, true)
        if (warmHwnd > 0) {
            warmHwnd := AiCompanionCDP_ActivateWindow(warmHwnd, comp)
            preActivated := (warmHwnd > 0 && DllCall("User32\GetForegroundWindow", "Ptr") = warmHwnd)
        }
    }

    payload := Map(
        "companion", comp,
        "activate", activate ? true : false,
        "new_tab", newTab ? true : false,
        "launch_if_down", true
    )
    if (preActivated)
        payload["skip_os_activate"] := true
    if (resolvedTitle != "")
        payload["active_title"] := resolvedTitle
    if (Trim(targetId) != "")
        payload["target_id"] := Trim(targetId)
    res := AiCompanionCDP_Post("/ensure", payload, 25000, true)
    hwnd := _AiCDP_JsonGetInt(res.raw, "hwnd", 0)
    if (!hwnd && warmHwnd)
        hwnd := warmHwnd
    if (res.ok && activate)
        hwnd := AiCompanionCDP_ActivateWindow(hwnd, comp)
    return {
        ok: res.ok,
        hwnd: hwnd,
        targetId: _AiCDP_JsonGetStr(res.raw, "target_id", ""),
        error: res.error
    }
}

AiCompanionCDP_Paste(companionId, text, submit := false, files := "", enableImageGen := false, clear := false, activeTitle := "", targetId := "") {
    comp := AiCompanionCDP_NormalizeCompanion(companionId)
    if (comp = "")
        return { ok: false, started: false, hwnd: 0, targetId: "", error: "Unsupported companion" }
    fileArr := IsObject(files) ? files : []
    payload := Map(
        "companion", comp,
        "text", text,
        "files", fileArr,
        "submit", submit ? true : false,
        "clear", clear ? true : false,
        "image_gen", enableImageGen ? true : false,
        "launch_if_down", true
    )
    if (Trim(activeTitle) != "")
        payload["active_title"] := Trim(activeTitle)
    if (Trim(targetId) != "")
        payload["target_id"] := Trim(targetId)
    pasteTimeoutMs := (fileArr.Length > 0) ? Min(90000, 45000 + fileArr.Length * 4000) : 45000
    res := AiCompanionCDP_Post("/paste", payload, pasteTimeoutMs, true)
    return {
        ok: res.ok,
        started: _AiCDP_JsonGetBool(res.raw, "started", false),
        replyCountBefore: _AiCDP_JsonGetInt(res.raw, "reply_count_before", -1),
        hwnd: _AiCDP_JsonGetInt(res.raw, "hwnd", 0),
        targetId: _AiCDP_JsonGetStr(res.raw, "target_id", ""),
        error: res.error
    }
}

AiCompanionCDP_Submit(companionId := "", activeTitle := "", targetId := "") {
    comp := AiCompanionCDP_NormalizeCompanion(companionId)
    if (comp = "")
        return false
    payload := Map("companion", comp)
    if (Trim(activeTitle) != "")
        payload["active_title"] := Trim(activeTitle)
    if (Trim(targetId) != "")
        payload["target_id"] := Trim(targetId)
    res := AiCompanionCDP_Post("/submit", payload, 15000)
    return res.ok && _AiCDP_JsonGetBool(res.raw, "started", true)
}

AiCompanionCDP_Status(companionId := "", activeTitle := "", targetId := "") {
    comp := AiCompanionCDP_NormalizeCompanion(companionId)
    if (comp = "")
        return { ok: false, generating: false, replyCount: 0, lastReplyLen: 0, composerText: "", title: "", targetId: "" }
    payload := Map("companion", comp)
    if (Trim(activeTitle) != "")
        payload["active_title"] := Trim(activeTitle)
    if (Trim(targetId) != "")
        payload["target_id"] := Trim(targetId)
    res := AiCompanionCDP_Post("/status", payload, 8000)
    return {
        ok: res.ok,
        generating: _AiCDP_JsonGetBool(res.raw, "generating", false),
        replyCount: _AiCDP_JsonGetInt(res.raw, "reply_count", 0),
        lastReplyLen: _AiCDP_JsonGetInt(res.raw, "last_reply_len", 0),
        composerText: _AiCDP_JsonGetStr(res.raw, "composer_text", ""),
        title: _AiCDP_JsonGetStr(res.raw, "title", ""),
        targetId: _AiCDP_JsonGetStr(res.raw, "target_id", "")
    }
}

global g_AiCompanionCDP_LastCopiedRich := { seq: 0, text: "", html: "" }

_AiCDP_BuildCfHtml(htmlFragment) {
    headerTemplate := "Version:0.9`r`nStartHTML:{:010d}`r`nEndHTML:{:010d}`r`nStartFragment:{:010d}`r`nEndFragment:{:010d}`r`n"
    prefix := "<html><body>`r`n<!--StartFragment-->"
    suffix := "<!--EndFragment-->`r`n</body></html>"
    dummyHeader := Format(headerTemplate, 0, 0, 0, 0)
    startHtml := StrPut(dummyHeader, "UTF-8") - 1
    startFrag := startHtml + (StrPut(prefix, "UTF-8") - 1)
    endFrag := startFrag + (StrPut(htmlFragment, "UTF-8") - 1)
    endHtml := endFrag + (StrPut(suffix, "UTF-8") - 1)
    return Format(headerTemplate, startHtml, endHtml, startFrag, endFrag) . prefix . htmlFragment . suffix
}

_AiCDP_SetClipboardRich(plainText, htmlFragment) {
    cfHtml := DllCall("user32\RegisterClipboardFormatW", "wstr", "HTML Format", "uint")
    if (!cfHtml)
        return false
    cfPayload := _AiCDP_BuildCfHtml(htmlFragment)
    htmlBytes := StrPut(cfPayload, "UTF-8")
    textBytes := StrPut(plainText, "UTF-16")
    opened := false
    loop 8 {
        if DllCall("user32\OpenClipboard", "ptr", 0, "int") {
            opened := true
            break
        }
        Sleep 15
    }
    if (!opened)
        return false
    try {
        DllCall("user32\EmptyClipboard")
        wroteText := false
        ; CF_UNICODETEXT = 13
        hText := DllCall("kernel32\GlobalAlloc", "uint", 0x0002, "uptr", textBytes, "ptr")
        if (hText) {
            pText := DllCall("kernel32\GlobalLock", "ptr", hText, "ptr")
            if (pText) {
                StrPut(plainText, pText, "UTF-16")
                DllCall("kernel32\GlobalUnlock", "ptr", hText)
                if DllCall("user32\SetClipboardData", "uint", 13, "ptr", hText, "ptr")
                    wroteText := true
                else
                    DllCall("kernel32\GlobalFree", "ptr", hText)
            } else {
                DllCall("kernel32\GlobalFree", "ptr", hText)
            }
        }
        ; HTML Format (UTF-8)
        hHtml := DllCall("kernel32\GlobalAlloc", "uint", 0x0002, "uptr", htmlBytes, "ptr")
        if (hHtml) {
            pHtml := DllCall("kernel32\GlobalLock", "ptr", hHtml, "ptr")
            if (pHtml) {
                StrPut(cfPayload, pHtml, "UTF-8")
                DllCall("kernel32\GlobalUnlock", "ptr", hHtml)
                if !DllCall("user32\SetClipboardData", "uint", cfHtml, "ptr", hHtml, "ptr")
                    DllCall("kernel32\GlobalFree", "ptr", hHtml)
            } else {
                DllCall("kernel32\GlobalFree", "ptr", hHtml)
            }
        }
        return wroteText
    } finally {
        DllCall("user32\CloseClipboard")
    }
}

AiCompanionCDP_CopyLast(companionId := "", isCode := false, playChimeAndNotify := false, activeTitle := "", targetId := "") {
    global g_AiCompanionCDP_LastCopiedRich
    comp := AiCompanionCDP_NormalizeCompanion(companionId)
    if (comp = "")
        return false
    payload := Map(
        "companion", comp,
        "kind", isCode ? "code" : "message"
    )
    if (Trim(activeTitle) != "")
        payload["active_title"] := Trim(activeTitle)
    if (Trim(targetId) != "")
        payload["target_id"] := Trim(targetId)
    res := AiCompanionCDP_Post("/copy_last", payload, 12000)
    if (!res.ok)
        return false
    text := _AiCDP_JsonGetStr(res.raw, "text", "")
    html := _AiCDP_JsonGetStr(res.raw, "html", "")
    if (Trim(text) = "") {
        global g_AiCompanionCDP_LastError
        g_AiCompanionCDP_LastError := "NO_RESPONSE_FOUND"
        return false
    }
    try {
        if (html != "") {
            if !_AiCDP_SetClipboardRich(text, html)
                A_Clipboard := text
        } else {
            A_Clipboard := text
        }
    } catch {
        return false
    }
    seq := 0
    try seq := DllCall("user32\GetClipboardSequenceNumber", "uint")
    g_AiCompanionCDP_LastCopiedRich := { seq: seq, text: text, html: html }
    if (playChimeAndNotify) {
        try ScriptSoundPlay(_AiCDP_RepoRoot() . "\assets\sounds\copy.wav")
        catch {
        }
        try ShowCenteredOverlay_Utils(isCode ? "Code copied!" : "Copied!", 800, BANNER_ACCENT_SUCCESS)
        catch {
        }
    }
    return true
}

AiCompanionCDP_NewChat(companionId := "", activeTitle := "", targetId := "") {
    comp := AiCompanionCDP_NormalizeCompanion(companionId)
    if (comp = "")
        return false
    payload := Map("companion", comp, "launch_if_down", true)
    if (Trim(activeTitle) != "")
        payload["active_title"] := Trim(activeTitle)
    if (Trim(targetId) != "")
        payload["target_id"] := Trim(targetId)
    res := AiCompanionCDP_Post("/new_chat", payload, 15000, true)
    return res.ok
}

AiCompanionCDP_CloseTab(companionId := "", activeTitle := "", targetId := "") {
    comp := AiCompanionCDP_NormalizeCompanion(companionId)
    if (comp = "")
        return { ok: false, remaining: 0, error: "Unsupported companion" }
    payload := Map("companion", comp)
    if (Trim(activeTitle) != "")
        payload["active_title"] := Trim(activeTitle)
    if (Trim(targetId) != "")
        payload["target_id"] := Trim(targetId)
    res := AiCompanionCDP_Post("/close_tab", payload, 10000)
    return {
        ok: res.ok,
        remaining: _AiCDP_JsonGetInt(res.raw, "remaining", 0),
        error: res.error
    }
}

AiCompanionCDP_SelectModel(companionId, modelName, activeTitle := "", targetId := "") {
    comp := AiCompanionCDP_NormalizeCompanion(companionId)
    if (comp = "")
        return false
    payload := Map(
        "companion", comp,
        "model", modelName
    )
    if (Trim(activeTitle) != "")
        payload["active_title"] := Trim(activeTitle)
    if (Trim(targetId) != "")
        payload["target_id"] := Trim(targetId)
    res := AiCompanionCDP_Post("/select_model", payload, 15000)
    return res.ok
}

AiCompanionCDP_ReadAloud(companionId := "", activeTitle := "", targetId := "") {
    comp := AiCompanionCDP_NormalizeCompanion(companionId)
    if (comp = "")
        return false
    payload := Map("companion", comp)
    if (Trim(activeTitle) != "")
        payload["active_title"] := Trim(activeTitle)
    if (Trim(targetId) != "")
        payload["target_id"] := Trim(targetId)
    res := AiCompanionCDP_Post("/read_aloud", payload, 10000)
    return res.ok
}

AiCompanionCDP_ToggleImageGen(companionId := "", activeTitle := "", targetId := "") {
    comp := AiCompanionCDP_NormalizeCompanion(companionId)
    if (comp = "")
        return false
    payload := Map("companion", comp, "launch_if_down", true)
    if (Trim(activeTitle) != "")
        payload["active_title"] := Trim(activeTitle)
    if (Trim(targetId) != "")
        payload["target_id"] := Trim(targetId)
    res := AiCompanionCDP_Post("/toggle_image_gen", payload, 15000, true)
    return res.ok
}

AiCompanionCDP_IsHwndCdpChrome(hwnd) {
    global AI_COMPANION_CDP_CHROME_PORT
    if (!hwnd)
        return false
    portPid := AiCompanionCDP_QueryPortPid(IsSet(AI_COMPANION_CDP_CHROME_PORT) ? AI_COMPANION_CDP_CHROME_PORT : 9222)
    if (portPid <= 0)
        return false
    winPid := 0
    try winPid := WinGetPID("ahk_id " hwnd)
    catch {
        return false
    }
    return (winPid = portPid)
}

AiCompanionCDP_NavigateResponse(companionId := "", direction := 1, activeTitle := "", targetId := "", topMargin := 20) {
    comp := AiCompanionCDP_NormalizeCompanion(companionId)
    if (comp = "")
        return { ok: false, index: -1, count: 0, boundary: "", landedTop: 0, anchorY: 0, error: "Unsupported companion" }
    payload := Map(
        "companion", comp,
        "direction", (direction < 0) ? -1 : 1,
        "top_margin", topMargin
    )
    if (Trim(activeTitle) != "")
        payload["active_title"] := Trim(activeTitle)
    if (Trim(targetId) != "")
        payload["target_id"] := Trim(targetId)
    res := AiCompanionCDP_Post("/navigate_response", payload, 2500, false)
    return {
        ok: res.ok,
        index: _AiCDP_JsonGetInt(res.raw, "index", -1),
        count: _AiCDP_JsonGetInt(res.raw, "count", 0),
        boundary: _AiCDP_JsonGetStr(res.raw, "boundary", ""),
        landedTop: _AiCDP_JsonGetInt(res.raw, "landed_top", 0),
        anchorY: _AiCDP_JsonGetInt(res.raw, "anchor_y", 0),
        error: res.error
    }
}
