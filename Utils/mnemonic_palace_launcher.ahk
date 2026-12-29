; =============================================================================
; Utils module: mnemonic_palace_launcher.ahk
; Memory Palace — thin AHK launcher: start localhost :8767 + open Chrome web app
; =============================================================================

global g_PalaceDashboardHwnd := 0
global g_PalaceServerPid := 0
global PALACE_LEGACY_DASHBOARD := false

; Picker chrome (80% work-area coverage / opacity ~246, AutoSlot-excluded; hide until placed).
global PALACE_PICKER_AUTOSLOT_PROP := "PalacePickerTempExclude"
global PALACE_PICKER_PREVIEW_SCALE := 0.8
global PALACE_PICKER_PREVIEW_OPACITY := 246
global PALACE_PICKER_TITLE_NEEDLE := "Select a study"
global g_PalacePickerWatchHwnd := 0
global g_PalacePickerWatchTimer := ""
global g_PalacePickerAnchorHwnd := 0
global g_PalacePickerSawTitle := false
global g_PalacePickerPlaceX := 0
global g_PalacePickerPlaceY := 0
global g_PalacePickerPlaceW := 0
global g_PalacePickerPlaceH := 0
global g_PalaceStudyModeHwnd := 0
global g_PalaceStudyModeAssertTimer := ""
global g_PalaceStudyModeAssertLeft := 0

Palace_AutoSlotSuppressPath() {
    return A_ScriptDir "\assets\data\palace_autoslot_suppress.ini"
}

; Call BEFORE Run chrome so AutoSlot debounce cannot Place the new window.
Palace_BeginAutoSlotSuppress(durationMs := 12000) {
    path := Palace_AutoSlotSuppressPath()
    try DirCreate(A_ScriptDir "\assets\data")
    catch {
    }
    suppressUntilTick := DllCall("GetTickCount", "UInt") + durationMs
    try {
        IniWrite(suppressUntilTick, path, "Suppress", "Until")
        IniWrite(1, path, "Suppress", "Active")
    } catch {
    }
}

Palace_EndAutoSlotSuppress() {
    path := Palace_AutoSlotSuppressPath()
    try {
        IniWrite(0, path, "Suppress", "Until")
        IniWrite(0, path, "Suppress", "Active")
    } catch {
    }
}

Palace_AutoSlotSuppressActive() {
    path := Palace_AutoSlotSuppressPath()
    try {
        active := Integer(IniRead(path, "Suppress", "Active", 0))
        suppressUntilTick := Integer(IniRead(path, "Suppress", "Until", 0))
    } catch {
        return false
    }
    if (!active || suppressUntilTick < 1)
        return false
    return DllCall("GetTickCount", "UInt") < suppressUntilTick
}

; Untitled / boot titles AutoSlot sees before picker sentinel is set.
Palace_IsChromeSuppressTitle(title) {
    t := Trim(title)
    if (t = "")
        return true
    if (Palace_IsChromeWindowTitle(t))
        return true
    if (InStr(t, "Sem título") || InStr(t, "Untitled"))
        return true
    return false
}

Palace_ServerPort() {
    return 8767
}

Palace_PlayOpenSound() {
    try ScriptSoundPlay(A_ScriptDir . "\assets\sounds\book-open.wav")
    catch {
    }
}

Palace_LaunchApp() {
    ; Fast path first: activate existing Chrome window with zero Google Drive file checks.
    existing := Palace_FindExistingWebHwnd()
    if (existing) {
        if (Palace_ActivateWeb(existing)) {
            Palace_PlayOpenSound()
            SetTimer((*) => (Palace_EnsureData(), Palace_EnsureServer(false)), -1)
            return true
        }
        ; Cached HWND went stale — clear and fall through to open/re-find.
        Palace_WebHwndCacheClear()
        existing := Palace_FindExistingWebHwnd()
        if (existing && Palace_ActivateWeb(existing)) {
            Palace_PlayOpenSound()
            SetTimer((*) => (Palace_EnsureData(), Palace_EnsureServer(false)), -1)
            return true
        }
    }
    Palace_EnsureData()
    try StandardLoadingBar_Show("⏳ Opening Memory Palace…", BANNER_ACCENT_INTERMEDIATE, { passive: false })
    catch {
    }
    ; Pre-warm Chrome in parallel while the Python server boots.
    if (!ProcessExist("chrome.exe")) {
        try Run("chrome.exe --no-startup-window")
        catch {
        }
    }
    if (!Palace_EnsureServer(false)) {
        try StandardLoadingBar_Hide(0)
        catch {
        }
        return false
    }
    ; Race: window may have appeared while the server was starting.
    existing := Palace_FindExistingWebHwnd()
    if (existing) {
        try StandardLoadingBar_Hide(0)
        catch {
        }
        if (Palace_ActivateWeb(existing)) {
            Palace_PlayOpenSound()
            return true
        }
        return false
    }
    url := "http://127.0.0.1:" . Palace_ServerPort() . "/?t=" . A_TickCount
    try StandardLoadingBar_Update("⏳ Opening Chrome…", BANNER_ACCENT_INTERMEDIATE)
    catch {
    }
    ok := Palace_OpenWebInChrome(url)
    ; Hide immediately so the bar cannot keep intercepting keys after picker reveal.
    try StandardLoadingBar_Hide(0)
    catch {
    }
    hwndFinal := Palace_WebHwndCacheGet()
    if (hwndFinal) {
        ; Never re-apply picker geometry after study selection (title left the picker needle).
        if (Palace_ChromeTitleLooksLikePicker(hwndFinal)) {
            global g_PalacePickerPlaceX, g_PalacePickerPlaceY, g_PalacePickerPlaceW, g_PalacePickerPlaceH
            if (g_PalacePickerPlaceW > 0 && g_PalacePickerPlaceH > 0)
                Palace_PickerForceMoveHwnd(hwndFinal, g_PalacePickerPlaceX, g_PalacePickerPlaceY,
                    g_PalacePickerPlaceW, g_PalacePickerPlaceH)
        }
    }
        if (!ok) {
            Palace_Notify("Chrome failed to open Memory Palace", 2500, BANNER_ACCENT_ERROR)
            return false
        }
    Palace_PlayOpenSound()
    return true
}

Palace_PidPath() {
    return Palace_DataDir() . "\palace_server.pid"
}

Palace_PidRead() {
    global g_PalaceServerPid
    pid := 0
    try pid := Integer(g_PalaceServerPid)
    catch {
        pid := 0
    }
    if (pid > 0) {
        try {
            if ProcessExist(pid)
                return pid
        } catch {
        }
    }
    path := Palace_PidPath()
    if (!FileExist(path))
        return 0
    raw := ""
    try raw := Trim(FileRead(path))
    catch {
        return 0
    }
    try pid := Integer(raw)
    catch {
        return 0
    }
    if (pid <= 0)
        return 0
    try {
        if ProcessExist(pid)
            return pid
    } catch {
    }
    return 0
}

Palace_PidWrite(pid) {
    global g_PalaceServerPid
    static s_LastDiskPid := -1
    try pid := Integer(pid)
    catch {
        pid := 0
    }
    path := Palace_PidPath()
    if (pid > 0) {
        if (g_PalaceServerPid = pid && s_LastDiskPid = pid)
            return
        g_PalaceServerPid := pid
        existingRaw := ""
        try {
            if (FileExist(path))
                existingRaw := Trim(FileRead(path))
        } catch {
            existingRaw := ""
        }
        if (existingRaw = String(pid)) {
            s_LastDiskPid := pid
            return
        }
        try FileDelete(path)
        catch {
        }
        try {
            FileAppend(String(pid), path, "UTF-8")
            s_LastDiskPid := pid
        } catch {
        }
        return
    }
    g_PalaceServerPid := 0
    s_LastDiskPid := 0
    try {
        if (FileExist(path))
            FileDelete(path)
    } catch {
    }
}

Palace_KillPidTree(pid) {
    try pid := Integer(pid)
    catch {
        return
    }
    if (pid <= 0)
        return
    try RunWait(A_ComSpec . " /c taskkill /F /T /PID " . pid . " >nul 2>&1", , "Hide")
    catch {
    }
}

; PID currently LISTENING on port (0 if none). Prefer this over Run()'s py launcher PID.
Palace_PortListeningPidProbe(port) {
    global EFF_WIN32_PORT_PID_PROBE
    if (IsSet(EFF_WIN32_PORT_PID_PROBE) && EFF_WIN32_PORT_PID_PROBE)
        return Runtime_QueryListeningPortPid(port)
    try port := Integer(port)
    catch {
        return 0
    }
    if (port <= 0)
        return 0
    output := ""
    try RunWait(A_ComSpec . ' /c netstat -ano | findstr /C:"' . port
        . '" | findstr LISTENING', &output, "Hide")
    catch {
        return 0
    }
    for line in StrSplit(output, "`n", "`r") {
        line := Trim(line)
        if (line = "")
            continue
        parts := RegExReplace(line, "\s+", " ")
        cols := StrSplit(parts, " ")
        if (cols.Length < 5)
            continue
        if (StrUpper(cols[4]) != "LISTENING")
            continue
        try return Integer(cols[5])
        catch {
        }
    }
    return 0
}

Palace_PortListeningPid(port) {
    global g_PalacePortListenCache
    try port := Integer(port)
    catch {
        return 0
    }
    if (port <= 0)
        return 0
    key := String(port)
    now := A_TickCount
    if (g_PalacePortListenCache.Has(key)) {
        ent := g_PalacePortListenCache[key]
        if (now - ent["tick"] < 500)
            return ent["pid"]
    }
    pid := Palace_PortListeningPidProbe(port)
    g_PalacePortListenCache[key] := Map("pid", pid, "tick", now)
    return pid
}

Palace_PortIsListening(port) {
    return Palace_PortListeningPid(port) > 0
}

Palace_StopServerNetstat(port) {
    global EFF_WIN32_PORT_PID_PROBE
    if (IsSet(EFF_WIN32_PORT_PID_PROBE) && EFF_WIN32_PORT_PID_PROBE) {
        pid := Runtime_QueryListeningPortPid(port)
        if (pid > 0)
            Palace_KillPidTree(pid)
        return
    }
    q := Chr(39)
    cmd := "for /f `"tokens=5`" %a in (" . q . "netstat -ano ^| findstr :" . port
        . " ^| findstr LISTENING" . q . ") do taskkill /F /PID %a >nul 2>&1"
    try RunWait(A_ComSpec . " /c " . cmd, , "Hide")
    catch {
    }
}

Palace_WaitPortFree(port, timeoutMs := 2500) {
    deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        if (!Palace_PortIsListening(port) && !Palace_IsServerRunning(port))
            return true
        Sleep 50
    }
    return !Palace_PortIsListening(port)
}

Palace_StopServer(port := 0) {
    if (port = 0)
        port := Palace_ServerPort()
    pid := Palace_PidRead()
    if (pid > 0)
        Palace_KillPidTree(pid)
    listenPid := Palace_PortListeningPid(port)
    if (listenPid > 0 && listenPid != pid)
        Palace_KillPidTree(listenPid)
    ; Always free LISTENING holders (hung sockets may fail /health).
    Palace_StopServerNetstat(port)
    Palace_WaitPortFree(port, 2500)
    Palace_PidWrite(0)
}

Palace_IsServerRunning(port := 0) {
    if (port = 0)
        port := Palace_ServerPort()
    try {
        whr := ComObject("WinHttp.WinHttpRequest.5.1")
        whr.Open("GET", "http://127.0.0.1:" . port . "/health", false)
        whr.SetTimeouts(400, 400, 1200, 1200)
        whr.Send()
        return (whr.Status = 200)
    } catch {
        return false
    }
}

Palace_StartServerProcess(port) {
    py := Palace_PythonDir() . "\palace_server.py"
    if (!FileExist(py)) {
        Palace_Notify("palace_server.py not found", 2200, BANNER_ACCENT_ERROR)
        return 0
    }
    pyCmd := Palace_FindPythonCmd()
    if (pyCmd = "") {
        Palace_Notify("Python not found for Memory Palace server", 2500, BANNER_ACCENT_ERROR)
        return 0
    }
    dataDir := Palace_DataDir()
    outDir := Palace_OutputDir()
    scriptsRoot := A_ScriptDir
    studiesRoot := A_ScriptDir . "\mnemonics\studies"
    cmd := pyCmd . ' -u "' . py . '" --data-dir "' . dataDir . '" --output-dir "' . outDir
        . '" --studies-root "' . studiesRoot . '" --scripts-root "' . scriptsRoot
        . '" --port ' . port
    pid := 0
    try Run(cmd, A_ScriptDir, "Hide", &pid)
    catch as e {
        Palace_Notify("Palace server failed: " . e.Message, 2800, BANNER_ACCENT_ERROR)
        return 0
    }
    try return Integer(pid)
    catch {
        return 0
    }
}

Palace_EnsureServer(forceRestart := false) {
    port := Palace_ServerPort()
    if (!forceRestart && Palace_IsServerRunning(port)) {
        listenPid := Palace_PortListeningPid(port)
        if (listenPid > 0)
            Palace_PidWrite(listenPid)
        return true
    }

    loop 2 {
        if (forceRestart || A_Index > 1 || Palace_PortIsListening(port) || Palace_PidRead() > 0) {
            Palace_StopServer(port)
            if (Palace_PortIsListening(port) || Palace_IsServerRunning(port))
                Sleep 200
        }
        if (!FileExist(Palace_PythonDir() . "\palace_server.py")) {
            Palace_Notify("palace_server.py not found", 2200, BANNER_ACCENT_ERROR)
            return false
        }
        if (Palace_FindPythonCmd() = "") {
            Palace_Notify("Python not found for Memory Palace server", 2500, BANNER_ACCENT_ERROR)
            return false
        }
        runPid := Palace_StartServerProcess(port)
        if (runPid > 0)
            Palace_PidWrite(runPid)

        deadline := A_TickCount + 6000
        while (A_TickCount < deadline) {
            if (Palace_IsServerRunning(port)) {
                listenPid := Palace_PortListeningPid(port)
                if (listenPid > 0)
                    Palace_PidWrite(listenPid)
                else if (runPid > 0)
                    Palace_PidWrite(runPid)
                return true
            }
            Sleep 60
        }
    }
    Palace_Notify("Palace server did not start", 2800, BANNER_ACCENT_ERROR)
    return false
}

; Do NOT stop :8767 on Utils exit/reload — web_servers_warmup.ahk keeps servers warm.
; Force-restart still available via Palace_EnsureServer(true) / Palace_StopServer().

Palace_IsChromeWindowTitle(title) {
    t := Trim(title)
    if (t = "")
        return false
    ; Chrome notification badge: "(1) Memory Palace - Google Chrome"
    t := RegExReplace(t, "^\(\d+\)\s+", "")
    if (t = "Memory Palace" || t = "Memory Palace - Google Chrome")
        return true
    if (InStr(t, "Memory Palace") = 1)
        return true
    ; Study picker title, set only after bootstrap has opened the modal.
    if (InStr(t, "Select a study"))
        return true
    ; Title still on the localhost URL (tab not fully titled yet, or URL bar mode).
    port := String(Palace_ServerPort())
    if (InStr(t, "127.0.0.1:" . port) || InStr(t, "localhost:" . port))
        return true
    return false
}

Palace_WebHwndValid(hwnd) {
    try hwnd := Integer(hwnd)
    catch {
        return 0
    }
    if (!(hwnd is Integer) || hwnd <= 0)
        return 0
    try {
        if !WinExist("ahk_id " hwnd)
            return 0
    } catch {
        return 0
    }
    return hwnd
}

Palace_WebHwndCacheGet() {
    global g_PalaceDashboardHwnd
    hwnd := Palace_WebHwndValid(g_PalaceDashboardHwnd)
    if (hwnd)
        return hwnd
    raw := Trim(Palace_Setting("General", "WebChromeHwnd", ""))
    if (raw = "")
        raw := Trim(Palace_Setting("General", "DashboardChromeHwnd", ""))
    hwnd := Palace_WebHwndValid(raw)
    g_PalaceDashboardHwnd := hwnd
    return hwnd
}

Palace_WebHwndCacheSet(hwnd) {
    global g_PalaceDashboardHwnd
    static s_LastSavedHwnd := -1
    hwnd := Palace_WebHwndValid(hwnd)
    g_PalaceDashboardHwnd := hwnd
    if (s_LastSavedHwnd = hwnd)
        return
    s_LastSavedHwnd := hwnd
    try Palace_SetSetting("General", "WebChromeHwnd", hwnd ? String(hwnd) : "")
    catch {
    }
}

Palace_WebHwndCacheClear() {
    Palace_WebHwndCacheSet(0)
}

Palace_HwndLooksLikeWeb(hwnd) {
    hwnd := Palace_WebHwndValid(hwnd)
    if (!hwnd)
        return 0
    try title := WinGetTitle("ahk_id " hwnd)
    catch {
        return 0
    }
    if !Palace_IsChromeWindowTitle(title)
        return 0
    return hwnd
}

Palace_FindExistingWebHwnd() {
    hwnd := Palace_HwndLooksLikeWeb(Palace_WebHwndCacheGet())
    if (hwnd)
        return hwnd
    ; Fast path: title contains "Memory Palace" (handles badges / suffixes).
    prev := A_TitleMatchMode
    try {
        SetTitleMatchMode(2)
        try hit := WinExist("Memory Palace ahk_exe chrome.exe")
        catch {
            hit := 0
        }
        hwnd := Palace_HwndLooksLikeWeb(hit)
        if (hwnd) {
            Palace_WebHwndCacheSet(hwnd)
            return hwnd
        }
        port := String(Palace_ServerPort())
        try hit := WinExist("127.0.0.1:" . port . " ahk_exe chrome.exe")
        catch {
            hit := 0
        }
        hwnd := Palace_HwndLooksLikeWeb(hit)
        if (hwnd) {
            Palace_WebHwndCacheSet(hwnd)
            return hwnd
        }
    } finally {
        SetTitleMatchMode(prev)
    }
    for h in WinGetList("ahk_exe chrome.exe") {
        hwnd := Palace_HwndLooksLikeWeb(h)
        if (hwnd) {
            Palace_WebHwndCacheSet(hwnd)
            return hwnd
        }
    }
    Palace_WebHwndCacheClear()
    return 0
}

Palace_ActivateWeb(hwnd) {
    hwnd := Palace_WebHwndValid(hwnd)
    if (!hwnd)
        return false
    try {
        if (WinGetMinMax("ahk_id " hwnd) = -1)
            WinRestore("ahk_id " hwnd)
    } catch {
    }
    try WinActivate("ahk_id " hwnd)
    catch {
        return false
    }
    try WinWaitActive("ahk_id " hwnd, , 1)
    catch {
    }
    Palace_WebHwndCacheSet(hwnd)
    return true
}

Palace_ChromeHwndSnapshot() {
    seen := Map()
    try {
        for h in WinGetList("ahk_exe chrome.exe")
            seen[h] := true
    }
    return seen
}

Palace_FindNewChromeHwnd(seen) {
    try {
        for h in WinGetList("ahk_exe chrome.exe") {
            if (!seen.Has(h))
                return h
        }
    }
    return 0
}

Palace_HideChromeUntilReady(hwnd) {
    if (!hwnd)
        return
    Palace_PickerMarkAutoSlotExclude(hwnd)
    ; Invisible via Transparent(0) only — WinHide drops Chrome document focus.
    try WinSetTransparent(0, "ahk_id " hwnd)
    catch {
    }
}

Palace_RevealReadyChrome(hwnd) {
    if (!hwnd || !DllCall("IsWindow", "ptr", hwnd))
        return
    global g_PalacePickerPlaceX, g_PalacePickerPlaceY, g_PalacePickerPlaceW, g_PalacePickerPlaceH
    Palace_StopPickerWatch()
    Palace_StopStudyModeAssert()
    g_PalacePickerPlaceX := 0
    g_PalacePickerPlaceY := 0
    g_PalacePickerPlaceW := 0
    g_PalacePickerPlaceH := 0
    try WinSetTransparent("Off", "ahk_id " hwnd)
    catch {
    }
    try WinShow("ahk_id " hwnd)
    catch {
    }
    Palace_ApplyStudyModeChrome(hwnd)
    Palace_ForceActivatePicker(hwnd)
    Palace_FocusPickerDocument(hwnd)
    Palace_ApplyStudyModeChrome(hwnd)
}

Palace_OpenWebInChrome(url) {
    ; Never spawn a duplicate if we can still see the app window.
    existing := Palace_FindExistingWebHwnd()
    if (existing) {
        Palace_ActivateWeb(existing)
        return true
    }
    anchorHwnd := 0
    try anchorHwnd := WinExist("A")
    catch {
        anchorHwnd := 0
    }
    global g_PalacePickerAnchorHwnd
    g_PalacePickerAnchorHwnd := anchorHwnd
    seen := Palace_ChromeHwndSnapshot()
    ; Suppress AutoSlot BEFORE Run — SHOW/Schedule races SetProp by hundreds of ms.
    Palace_BeginAutoSlotSuppress(6000)
    try Run('chrome.exe --new-window --start-maximized "' . url . '"')
    catch {
        try Run(url)
        catch {
            Palace_EndAutoSlotSuppress()
            return false
        }
    }
    ; boot() opens directly into Memory Palace study mode ("Memory Palace") rather than
    ; waiting on the modal picker ("Select a study"). Reveal & focus as soon as Chrome
    ; exposes the new Memory Palace window instead of stalling invisible for 20s.
    newHwnd := 0
    deadline := A_TickCount + 4000
    while (A_TickCount < deadline) {
        if (!newHwnd || !DllCall("IsWindow", "ptr", newHwnd))
            newHwnd := Palace_FindNewChromeHwnd(seen)
        if (newHwnd) {
            Palace_PickerMarkAutoSlotExclude(newHwnd)
            title := ""
            try title := WinGetTitle("ahk_id " newHwnd)
            catch {
                title := ""
            }
            if (Palace_IsChromeWindowTitle(title))
                break
        } else {
            hit := Palace_FindExistingWebHwnd()
            if (hit) {
                newHwnd := hit
                break
            }
        }
        Sleep 25
    }
    if (!newHwnd)
        newHwnd := Palace_FindExistingWebHwnd()
    if (!newHwnd) {
        Palace_EndAutoSlotSuppress()
        return false
    }
    Palace_WebHwndCacheSet(newHwnd)
    if (Palace_ChromeTitleLooksLikePicker(newHwnd))
        Palace_BeginPickerPreviewSession(newHwnd, anchorHwnd)
    else
        Palace_RevealReadyChrome(newHwnd)
    return true
}

; --- Picker preview placement (Desktop Preview parity) ---

Palace_PickerMarkAutoSlotExclude(hwnd) {
    global PALACE_PICKER_AUTOSLOT_PROP
    if (!hwnd)
        return
    try DllCall("SetPropW", "ptr", hwnd, "wstr", PALACE_PICKER_AUTOSLOT_PROP, "ptr", 1)
    catch {
    }
}

Palace_PickerClearAutoSlotExclude(hwnd) {
    global PALACE_PICKER_AUTOSLOT_PROP
    if (!hwnd)
        return
    try DllCall("RemovePropW", "ptr", hwnd, "wstr", PALACE_PICKER_AUTOSLOT_PROP)
    catch {
    }
}

Palace_PickerForceMoveHwnd(hwnd, x, y, w, h) {
    if (!hwnd || w < 1 || h < 1)
        return false
    okMove := DllCall("SetWindowPos", "ptr", hwnd, "ptr", 0, "int", x, "int", y, "int", 0, "int", 0, "uint",
        0x0015)
    okSize := DllCall("SetWindowPos", "ptr", hwnd, "ptr", 0, "int", 0, "int", 0, "int", w, "int", h, "uint",
        0x0016)
    if (okMove && okSize)
        return true
    try {
        WinMove(x, y, w, h, "ahk_id " hwnd)
        return true
    } catch {
        return false
    }
}

; Reveal after hide-until-place. previewOpacity:=true applies picker translucency; false clears invisibility.
Palace_RevealPickerChrome(hwnd, previewOpacity := true, activate := true) {
    global PALACE_PICKER_PREVIEW_OPACITY
    if (!hwnd || !DllCall("IsWindow", "ptr", hwnd))
        return
    try WinShow("ahk_id " hwnd)
    catch {
    }
    if (previewOpacity) {
        try WinSetTransparent(PALACE_PICKER_PREVIEW_OPACITY, "ahk_id " hwnd)
        catch {
        }
    } else {
        try WinSetTransparent("Off", "ahk_id " hwnd)
        catch {
        }
    }
    if (activate) {
        Palace_ForceActivatePicker(hwnd)
        Palace_FocusPickerDocument(hwnd)
        Palace_ForceActivatePicker(hwnd)
    }
    ; Re-assert preview geometry after activate (activate must not leave full-screen).
    global g_PalacePickerPlaceX, g_PalacePickerPlaceY, g_PalacePickerPlaceW, g_PalacePickerPlaceH
    if (g_PalacePickerPlaceW > 0 && g_PalacePickerPlaceH > 0)
        Palace_PickerForceMoveHwnd(hwnd, g_PalacePickerPlaceX, g_PalacePickerPlaceY,
            g_PalacePickerPlaceW, g_PalacePickerPlaceH)
}

; Foreground lock–resistant activate (same pattern as Desktop preview).
; Do not WinRestore here — restore already ran during place; Restore after size
; undoes 80% preview geometry.
Palace_ForceActivatePicker(hwnd) {
    if (!hwnd || !DllCall("IsWindow", "ptr", hwnd))
        return false
    try WinShow("ahk_id " hwnd)
    catch {
    }
    try WinActivate("ahk_id " hwnd)
    catch {
    }
    try {
        fg := DllCall("GetForegroundWindow", "ptr")
        if (fg != hwnd) {
            curTid := DllCall("GetCurrentThreadId", "UInt")
            fgTid := DllCall("GetWindowThreadProcessId", "ptr", fg, "ptr", 0, "UInt")
            tgtTid := DllCall("GetWindowThreadProcessId", "ptr", hwnd, "ptr", 0, "UInt")
            if (fgTid && tgtTid && fgTid != curTid)
                DllCall("AttachThreadInput", "UInt", curTid, "UInt", fgTid, "Int", 1)
            if (tgtTid && tgtTid != curTid)
                DllCall("AttachThreadInput", "UInt", curTid, "UInt", tgtTid, "Int", 1)
            DllCall("SetForegroundWindow", "ptr", hwnd)
            DllCall("BringWindowToTop", "ptr", hwnd)
            if (fgTid && tgtTid && fgTid != curTid)
                DllCall("AttachThreadInput", "UInt", curTid, "UInt", fgTid, "Int", 0)
            if (tgtTid && tgtTid != curTid)
                DllCall("AttachThreadInput", "UInt", curTid, "UInt", tgtTid, "Int", 0)
        }
    } catch {
    }
    try WinWaitActive("ahk_id " hwnd, , 0.4)
    catch {
    }
    _fg2 := 0
    try _fg2 := DllCall("GetForegroundWindow", "ptr")
    catch {
    }
    return (_fg2 = hwnd)
}

; Prefer ControlFocus on Chrome's render widget (do not Click — that steals FG to the anchor).
Palace_FocusPickerDocument(hwnd) {
    if (!hwnd || !DllCall("IsWindow", "ptr", hwnd))
        return false
    focused := ""
    try {
        for ctrl in WinGetControls("ahk_id " hwnd) {
            if (InStr(ctrl, "Chrome_RenderWidgetHostHWND") = 1
            || InStr(ctrl, "Intermediate D3D Window") = 1) {
                try {
                    ControlFocus(ctrl, "ahk_id " hwnd)
                    focused := ctrl
                    break
                } catch {
                }
            }
        }
    } catch {
    }
    if (focused = "") {
        try {
            ControlFocus("Chrome_RenderWidgetHostHWND1", "ahk_id " hwnd)
            focused := "Chrome_RenderWidgetHostHWND1"
        } catch {
        }
    }
    return (focused != "")
}

Palace_PlacePickerPreviewOnWorkArea(hwnd, workLeft, workTop, workRight, workBottom) {
    global PALACE_PICKER_PREVIEW_SCALE
    global g_PalacePickerPlaceX, g_PalacePickerPlaceY, g_PalacePickerPlaceW, g_PalacePickerPlaceH
    if (!hwnd || !DllCall("IsWindow", "ptr", hwnd))
        return false
    monW := workRight - workLeft
    monH := workBottom - workTop
    if (monW < 1 || monH < 1)
        return false
    w := Max(200, Round(monW * PALACE_PICKER_PREVIEW_SCALE))
    h := Max(150, Round(monH * PALACE_PICKER_PREVIEW_SCALE))
    x := Round(workLeft + (monW - w) / 2)
    y := Round(workTop + (monH - h) / 2)
    try {
        mm := WinGetMinMax("ahk_id " hwnd)
        if (mm = -1 || mm = 1)
            WinRestore("ahk_id " hwnd)
    } catch {
    }
    if (!Palace_PickerForceMoveHwnd(hwnd, x, y, w, h))
        return false
    rx := -1
    ry := -1
    rw := -1
    rh := -1
    try WinGetPos(&rx, &ry, &rw, &rh, "ahk_id " hwnd)
    catch {
        rx := -1
        ry := -1
        rw := -1
        rh := -1
    }
    if (rw > 0 && rh > 0 && (Abs(rw - w) > 40 || Abs(rh - h) > 40 || Abs(rx - x) > 40 || Abs(ry - y) > 40))
        Palace_PickerForceMoveHwnd(hwnd, x, y, w, h)
    g_PalacePickerPlaceX := x
    g_PalacePickerPlaceY := y
    g_PalacePickerPlaceW := w
    g_PalacePickerPlaceH := h
    Palace_PickerMarkAutoSlotExclude(hwnd)
    Palace_RevealPickerChrome(hwnd, true, true)
    ; Placement itself means we are in picker preview — do not require a later
    ; title tick before study-mode transition (fast pick race).
    global g_PalacePickerSawTitle
    if (Palace_ChromeTitleLooksLikePicker(hwnd))
        g_PalacePickerSawTitle := true
    return true
}

Palace_PlacePickerPreview(hwnd, anchorHwnd := 0) {
    if (!hwnd)
        return false
    workLeft := workTop := workRight := workBottom := 0
    if (anchorHwnd) {
        try {
            wa := GetWorkAreaForWindow_StandardBar(anchorHwnd)
            if (IsObject(wa)) {
                workLeft := wa.left
                workTop := wa.top
                workRight := wa.right
                workBottom := wa.bottom
            }
        } catch {
        }
    }
    if (workRight <= workLeft || workBottom <= workTop) {
        try {
            GetActiveMonitorWorkArea_StandardBar(&workLeft, &workTop, &workRight, &workBottom)
        } catch {
            try {
                MonitorGetWorkArea(1, &workLeft, &workTop, &workRight, &workBottom)
            } catch {
                return false
            }
        }
    }
    return Palace_PlacePickerPreviewOnWorkArea(hwnd, workLeft, workTop, workRight, workBottom)
}

Palace_StopPickerWatch() {
    global g_PalacePickerWatchTimer, g_PalacePickerWatchHwnd, g_PalacePickerSawTitle
    if (g_PalacePickerWatchTimer != "") {
        try SetTimer(g_PalacePickerWatchTimer, 0)
        catch {
        }
        g_PalacePickerWatchTimer := ""
    }
    g_PalacePickerWatchHwnd := 0
    g_PalacePickerSawTitle := false
}

Palace_ChromeTitleLooksLikePicker(hwnd) {
    global PALACE_PICKER_TITLE_NEEDLE
    if (!hwnd || !DllCall("IsWindow", "ptr", hwnd))
        return false
    title := ""
    try title := WinGetTitle("ahk_id " hwnd)
    catch {
        title := ""
    }
    return (title != "" && InStr(title, PALACE_PICKER_TITLE_NEEDLE))
}

Palace_StopStudyModeAssert() {
    global g_PalaceStudyModeAssertTimer, g_PalaceStudyModeAssertLeft, g_PalaceStudyModeHwnd
    if (g_PalaceStudyModeAssertTimer != "") {
        try SetTimer(g_PalaceStudyModeAssertTimer, 0)
        catch {
        }
        g_PalaceStudyModeAssertTimer := ""
    }
    g_PalaceStudyModeAssertLeft := 0
    g_PalaceStudyModeHwnd := 0
}

; True when study chrome still needs work (not maximized and/or still layered/translucent).
Palace_StudyModeNeedsApply(hwnd) {
    if (!hwnd || !DllCall("IsWindow", "ptr", hwnd))
        return false
    try {
        if (WinGetMinMax("ahk_id " hwnd) != 1)
            return true
    } catch {
        return true
    }
    ; WinGetTransparent returns "" when transparency is Off (not layered).
    try {
        tr := WinGetTransparent("ahk_id " hwnd)
        if (tr != "" && tr != "Off")
            return true
    } catch {
    }
    return false
}

Palace_StudyModeAssertTick(*) {
    global g_PalaceStudyModeHwnd, g_PalaceStudyModeAssertLeft
    hwnd := g_PalaceStudyModeHwnd
    if (!hwnd || !DllCall("IsWindow", "ptr", hwnd) || g_PalaceStudyModeAssertLeft < 1) {
        Palace_StopStudyModeAssert()
        return
    }
    ; If the picker title returned, abandon study-mode asserts.
    if (Palace_ChromeTitleLooksLikePicker(hwnd)) {
        Palace_StopStudyModeAssert()
        return
    }
    ; Already maximized + opaque — stop early (do not WinRestore; that causes flicker).
    if (!Palace_StudyModeNeedsApply(hwnd)) {
        Palace_StopStudyModeAssert()
        return
    }
    Palace_ApplyStudyModeChrome(hwnd)
    g_PalaceStudyModeAssertLeft -= 1
    if (g_PalaceStudyModeAssertLeft < 1 || !Palace_StudyModeNeedsApply(hwnd))
        Palace_StopStudyModeAssert()
}

Palace_ApplyStudyModeChrome(hwnd) {
    if (!hwnd || !DllCall("IsWindow", "ptr", hwnd))
        return
    ; Leave picker-only AutoSlot exclusion so maximized study chrome counts as
    ; occupancy again (lone-max free-half / SnapPair for other windows).
    Palace_PickerClearAutoSlotExclude(hwnd)
    Palace_EndAutoSlotSuppress()
    ; Fully opaque first so maximize does not animate a translucent frame.
    try WinSetTransparent("Off", "ahk_id " hwnd)
    catch {
    }
    mm := 0
    try mm := WinGetMinMax("ahk_id " hwnd)
    catch {
        mm := 0
    }
    ; Only restore when minimized. Never WinRestore a maximized window — that
    ; collapses to the 80% preview size and, with the assert timer, causes a
    ; restore↔maximize flicker loop (vertigo).
    if (mm = -1) {
        try WinRestore("ahk_id " hwnd)
        catch {
        }
        mm := 0
    }
    if (mm != 1) {
        try WinMaximize("ahk_id " hwnd)
        catch {
        }
        ; Reinforce for Chrome after SetWindowPos preview placement.
        try PostMessage(0x0112, 0xF030, 0, 0, "ahk_id " hwnd)  ; WM_SYSCOMMAND SC_MAXIMIZE
        catch {
        }
    }
}

Palace_RestorePickerChrome(hwnd) {
    if (!hwnd || !DllCall("IsWindow", "ptr", hwnd))
        return
    global g_PalaceStudyModeHwnd, g_PalaceStudyModeAssertTimer, g_PalaceStudyModeAssertLeft
    Palace_StopStudyModeAssert()
    Palace_ApplyStudyModeChrome(hwnd)
    ; Chrome may fight the first maximize after SetWindowPos preview placement.
    ; Re-assert only while still not maximized/opaque — never Restore+Maximize blindly.
    if (!Palace_StudyModeNeedsApply(hwnd))
        return
    g_PalaceStudyModeHwnd := hwnd
    g_PalaceStudyModeAssertLeft := 8
    g_PalaceStudyModeAssertTimer := Palace_StudyModeAssertTick
    SetTimer(g_PalaceStudyModeAssertTimer, 250)
}

Palace_PickerWatchTick(*) {
    global g_PalacePickerWatchHwnd, PALACE_PICKER_TITLE_NEEDLE, g_PalacePickerSawTitle
    global g_PalacePickerPlaceX, g_PalacePickerPlaceY, g_PalacePickerPlaceW, g_PalacePickerPlaceH
    global PALACE_PICKER_PREVIEW_OPACITY
    hwnd := g_PalacePickerWatchHwnd
    if (!hwnd || !DllCall("IsWindow", "ptr", hwnd)) {
        Palace_StopPickerWatch()
        return
    }
    title := ""
    try title := WinGetTitle("ahk_id " hwnd)
    catch {
        title := ""
    }
    if (InStr(title, PALACE_PICKER_TITLE_NEEDLE)) {
        g_PalacePickerSawTitle := true
        Palace_PickerMarkAutoSlotExclude(hwnd)
        try WinSetTransparent(PALACE_PICKER_PREVIEW_OPACITY, "ahk_id " hwnd)
        catch {
        }
        if (g_PalacePickerPlaceW > 0 && g_PalacePickerPlaceH > 0) {
            rx := -1
            ry := -1
            rw := -1
            rh := -1
            try WinGetPos(&rx, &ry, &rw, &rh, "ahk_id " hwnd)
            catch {
                rx := -1
                ry := -1
                rw := -1
                rh := -1
            }
            if (rw > 0 && (Abs(rw - g_PalacePickerPlaceW) > 40 || Abs(rh - g_PalacePickerPlaceH) > 40
            || Abs(rx - g_PalacePickerPlaceX) > 40 || Abs(ry - g_PalacePickerPlaceY) > 40)) {
                Palace_PickerForceMoveHwnd(hwnd, g_PalacePickerPlaceX, g_PalacePickerPlaceY,
                    g_PalacePickerPlaceW, g_PalacePickerPlaceH)
            }
        }
        return
    }
    ; Leave picker for study mode when title leaves the needle.
    ; Also transition if we already placed preview (sawTitle can miss a fast pick).
    if (g_PalacePickerSawTitle || g_PalacePickerPlaceW > 0) {
        Palace_RestorePickerChrome(hwnd)
        Palace_StopPickerWatch()
    }
}

Palace_BeginPickerPreviewSession(hwnd, anchorHwnd := 0) {
    global g_PalacePickerWatchHwnd, g_PalacePickerWatchTimer, g_PalacePickerSawTitle
    global g_PalacePickerPlaceW
    if (!hwnd)
        return
    Palace_StopStudyModeAssert()
    Palace_StopPickerWatch()
    g_PalacePickerSawTitle := Palace_ChromeTitleLooksLikePicker(hwnd)
    if (!Palace_PlacePickerPreview(hwnd, anchorHwnd)) {
        ; Fail-safe: never leave Chrome stuck hidden/transparent-0.
        Palace_RevealPickerChrome(hwnd, false, true)
    }
    ; If the user already left the picker during place, go straight to study chrome.
    if (!Palace_ChromeTitleLooksLikePicker(hwnd) && (g_PalacePickerSawTitle || g_PalacePickerPlaceW > 0)) {
        Palace_RestorePickerChrome(hwnd)
        return
    }
    g_PalacePickerWatchHwnd := hwnd
    g_PalacePickerWatchTimer := Palace_PickerWatchTick
    SetTimer(g_PalacePickerWatchTimer, 200)
}

Palace_ShowMainMenu() {
    Palace_LaunchApp()
}

Palace_PlanSaveServerPort() {
    return 8765
}

; Kill whatever is listening on the plan-save port so [D] always loads fresh Python.
Palace_StopPlanSaveServer(port := 0) {
    if (port = 0)
        port := Palace_PlanSaveServerPort()
    ; netstat+taskkill — kill every LISTENING PID (stale servers can stack).
    q := Chr(39)
    cmd := "for /f `"tokens=5`" %a in (" . q . "netstat -ano ^| findstr :" . port
        . " ^| findstr LISTENING" . q . ") do taskkill /F /PID %a >nul 2>&1"
    loop 3 {
        try RunWait(A_ComSpec . " /c " . cmd, , "Hide")
        catch {
        }
        Sleep 200
        if (!Palace_IsPlanSaveServerRunning(port))
            break
    }
    loop 15 {
        if (!Palace_IsPlanSaveServerRunning(port))
            return
        Sleep 100
    }
}

Palace_EnsurePlanSaveServer(forceRestart := false) {
    if (!PALACE_LEGACY_DASHBOARD)
        return false
    port := Palace_PlanSaveServerPort()
    if (forceRestart)
        Palace_StopPlanSaveServer(port)
    else if (Palace_IsPlanSaveServerRunning(port))
        return true
    py := Palace_PythonDir() . "\plan_save_server.py"
    if (!FileExist(py)) {
        Palace_Notify("plan_save_server.py not found", 2200, BANNER_ACCENT_ERROR)
        return false
    }
    pyCmd := Palace_FindPythonCmd()
    if (pyCmd = "") {
        Palace_Notify("Python not found for plan save server", 2500, BANNER_ACCENT_ERROR)
        return false
    }
    dataDir := Palace_DataDir()
    outDir := Palace_OutputDir()
    notesRoot := Palace_NotesStudiesRoot()
    cmd := pyCmd . ' "' . py . '" --data-dir "' . dataDir . '" --output-dir "' . outDir
        . '" --port ' . port
    if (notesRoot != "")
        cmd .= ' --studies-root "' . notesRoot . '"'
    try Run(cmd, A_ScriptDir, "Hide")
    catch as e {
        Palace_Notify("Plan save server failed: " . e.Message, 2800, BANNER_ACCENT_ERROR)
        return false
    }
    loop 20 {
        if (Palace_IsPlanSaveServerRunning(port))
            return true
        Sleep 150
    }
    Palace_Notify("Plan save server did not start", 2800, BANNER_ACCENT_ERROR)
    return false
}

Palace_IsPlanSaveServerRunning(port := 0) {
    if (port = 0)
        port := Palace_PlanSaveServerPort()
    try {
        whr := ComObject("WinHttp.WinHttpRequest.5.1")
        whr.Open("GET", "http://127.0.0.1:" . port . "/health", false)
        whr.Send()
        return (whr.Status = 200)
    } catch {
        return false
    }
}

; Idempotent: import *-plan.md into CSV for studies that have no plans.csv row yet.
; Does not use --force, so existing CSV edits are never overwritten.
Palace_MigratePlansToCsv(showUi := false) {
    py := Palace_PythonDir() . "\migrate_plans_to_csv.py"
    if (!FileExist(py))
        return false
    pyCmd := Palace_FindPythonCmd()
    if (pyCmd = "") {
        if (showUi)
            Palace_Notify("Python not found for plan migration", 2500, BANNER_ACCENT_ERROR)
        return false
    }
    dataDir := Palace_DataDir()
    notesRoot := Palace_NotesStudiesRoot()
    cmd := pyCmd . ' "' . py . '" --data-dir "' . dataDir . '"'
    if (notesRoot != "")
        cmd .= ' --studies-root "' . notesRoot . '"'
    exitCode := 0
    try {
        exitCode := RunWait(cmd, A_ScriptDir, "Hide")
    } catch as e {
        if (showUi)
            Palace_Notify("Plan migration failed: " . e.Message, 2800, BANNER_ACCENT_ERROR)
        return false
    }
    if (exitCode != 0) {
        if (showUi)
            Palace_Notify("Plan migration failed (exit " . exitCode . ")", 2800, BANNER_ACCENT_ERROR)
        return false
    }
    return true
}

Palace_OpenDashboard() {
    ; Legacy entry — primary UX is the web app on :8767 (same as Palace_LaunchApp).
    Palace_LaunchApp()
}

; Typed contract: positive HWND if chrome.exe window still exists, else 0.
Palace_DashboardHwndValid(hwnd) {
    try hwnd := Integer(hwnd)
    catch {
        return 0
    }
    if (!(hwnd is Integer) || hwnd <= 0)
        return 0
    if (!WinExist("ahk_id " hwnd))
        return 0
    try {
        if (WinGetProcessName("ahk_id " hwnd) != "chrome.exe")
            return 0
    } catch {
        return 0
    }
    return hwnd
}

Palace_DashboardHwndCacheGet() {
    global g_PalaceDashboardHwnd
    hwnd := Palace_DashboardHwndValid(g_PalaceDashboardHwnd)
    if (hwnd)
        return hwnd
    raw := Trim(Palace_Setting("General", "DashboardChromeHwnd", ""))
    if (raw = "" || raw = "0")
        return 0
    hwnd := Palace_DashboardHwndValid(raw)
    if (hwnd) {
        g_PalaceDashboardHwnd := hwnd
        return hwnd
    }
    return 0
}

Palace_DashboardHwndCacheSet(hwnd) {
    global g_PalaceDashboardHwnd
    hwnd := Palace_DashboardHwndValid(hwnd)
    g_PalaceDashboardHwnd := hwnd
    Palace_SetSetting("General", "DashboardChromeHwnd", hwnd ? String(hwnd) : "")
    return hwnd
}

Palace_DashboardHwndCacheClear() {
    Palace_DashboardHwndCacheSet(0)
}

; Dedicated Memory Palace Chrome window title (not Google Search, etc.).
; Includes SPA atom titles like "Memory Palace 3: AI Pricing & Elo Mechanics"
; and the study-picker / Quick Recall sentinel title.
Palace_IsDashboardChromeWindowTitle(title) {
    t := Trim(String(title))
    if (t = "")
        return false
    ; Chrome notification badge: "(1) Memory Palace - Google Chrome"
    t := RegExReplace(t, "^\(\d+\)\s+", "")
    if (InStr(t, "Google Search") || InStr(t, " - Search") || InStr(t, "Search - "))
        return false
    ; Starts with "Memory Palace" (home, atom view, or "… - Google Chrome").
    if (RegExMatch(t, "i)^Memory Palace(\b|$)"))
        return true
    ; Study picker / Quick Recall sentinel (set while modal is open).
    if (InStr(t, "Select a Study and Quick Recall"))
        return true
    return false
}

; True if the active document URL is our stable TEMP dashboard file.
Palace_DashboardWindowShowsDashboardFile(hwnd) {
    try {
        root := UIA.ElementFromHandle(hwnd)
        if (!root)
            return false
        doc := root.FindFirst({ Type: "Document" })
        if (!doc)
            return false
        return InStr(String(doc.Value), "palace_dashboard.html") > 0
    } catch {
        return false
    }
}

; Real Chrome omnibox only — never the first page Edit (Notes textarea).
Palace_DashboardFindOmnibox(hwnd) {
    try {
        root := UIA.ElementFromHandle(hwnd)
        if (!root)
            return 0
        for criteria in [{ Type: "Edit", AcceleratorKey: "Ctrl+L" }, { Type: "Edit", Name: "Address and search bar" }, { Type: "Edit",
            AutomationId: "view_1012" }] {
            try {
                el := root.FindFirst(criteria)
                if (el)
                    return el
            } catch {
            }
        }
    } catch {
    }
    return 0
}

; Set omnibox Value + Enter. Does not use UIA_Browser.SetURL (mistargets Notes).
Palace_DashboardNavigateViaOmnibox(hwnd, fileUrl) {
    omnibox := Palace_DashboardFindOmnibox(hwnd)
    if (!omnibox)
        return false
    try {
        omnibox.SetFocus()
        Sleep(40)
        try omnibox.ValuePattern.SetValue(fileUrl)
        catch {
            try omnibox.Value := fileUrl
            catch {
                return false
            }
        }
        Sleep(40)
        if (!InStr(String(omnibox.Value), "palace_dashboard.html"))
            return false
        ControlSend("{Enter}", , "ahk_id " hwnd)
        Sleep(300)
        return true
    } catch {
        return false
    }
}

; Ctrl+L → paste → Enter (after WinActivate). Avoids typing into Notes.
Palace_DashboardNavigateViaClipboard(hwnd, fileUrl) {
    clipSaved := ClipboardAll()
    try {
        A_Clipboard := fileUrl
        if (!ClipWait(1))
            return false
        Send "{LWin Up}{RWin Up}{LAlt Up}{RAlt Up}{LShift Up}{RShift Up}"
        Sleep(40)
        Send "^l"
        Sleep(100)
        Send "^a^v"
        Sleep(80)
        Send "{Enter}"
        Sleep(300)
        return true
    } catch {
        return false
    } finally {
        try A_Clipboard := clipSaved
        catch {
        }
    }
}

; Activate hwnd and load fileUrl. Returns true on success.
; Never call UIA_Browser.Navigate/SetURL — those can Write into the Notes Edit
; and ControlSend Ctrl+L, which leaves a stray "l" in the textarea.
Palace_DashboardNavigate(hwnd, fileUrl) {
    hwnd := Palace_DashboardHwndValid(hwnd)
    if (!hwnd)
        return false
    try {
        WinActivate("ahk_id " hwnd)
        if (!WinWaitActive("ahk_id " hwnd, , 2))
            return false
        ; Already on dashboard file (file overwritten): F5 refresh, no omnibox.
        if (Palace_DashboardWindowShowsDashboardFile(hwnd)) {
            ControlSend("{F5}", , "ahk_id " hwnd)
            Sleep(400)
            Palace_DashboardHwndCacheSet(hwnd)
            return true
        }
        if (Palace_DashboardNavigateViaOmnibox(hwnd, fileUrl)
        || Palace_DashboardNavigateViaClipboard(hwnd, fileUrl)) {
            Palace_DashboardHwndCacheSet(hwnd)
            return true
        }
        return false
    } catch {
        return false
    }
}

; Cache-first open/refresh. Avoids full UIA tab scans. Returns true/false.
Palace_OpenDashboardInChrome(fileUrl) {
    if (!PALACE_LEGACY_DASHBOARD)
        return false
    ; Fast path: cached HWND.
    hwnd := Palace_DashboardHwndCacheGet()
    if (hwnd) {
        if (Palace_DashboardNavigate(hwnd, fileUrl))
            return true
        Palace_DashboardHwndCacheClear()
    }

    ; Miss path: lightweight Win32 title scan (no per-window tab UIA).
    candidates := []
    for h in WinGetList("ahk_exe chrome.exe") {
        try title := WinGetTitle("ahk_id " h)
        catch {
            continue
        }
        if (Palace_IsDashboardChromeWindowTitle(title))
            candidates.Push(h)
    }
    if (candidates.Length) {
        keeper := candidates[1]
        if (Palace_DashboardNavigate(keeper, fileUrl)) {
            ; Close other dedicated dashboard windows only.
            loop candidates.Length {
                if (A_Index = 1)
                    continue
                other := candidates[A_Index]
                try {
                    otherTitle := WinGetTitle("ahk_id " other)
                    if (otherTitle = "Memory Palace" || otherTitle = "Memory Palace - Google Chrome")
                        WinClose("ahk_id " other)
                } catch {
                }
            }
            try WinActivate("ahk_id " keeper)
            catch {
            }
            return true
        }
        Palace_DashboardHwndCacheClear()
    }

    ; Cold path: new Chrome window, then cache HWND.
    baseline := Map()
    for h in WinGetList("ahk_exe chrome.exe")
        baseline[h] := true
    try Run('chrome.exe --new-window "' . fileUrl . '"')
    catch {
        return false
    }

    deadline := A_TickCount + 8000
    newHwnd := 0
    while (A_TickCount < deadline) {
        for h in WinGetList("ahk_exe chrome.exe") {
            if (baseline.Has(h))
                continue
            try title := WinGetTitle("ahk_id " h)
            catch {
                title := ""
            }
            if (Palace_IsDashboardChromeWindowTitle(title) || title = "") {
                newHwnd := h
                if (Palace_IsDashboardChromeWindowTitle(title))
                    break 2
            }
        }
        Sleep(100)
    }
    if (!newHwnd) {
        ; Fallback: any Memory Palace titled chrome window.
        for h in WinGetList("ahk_exe chrome.exe") {
            try title := WinGetTitle("ahk_id " h)
            catch {
                continue
            }
            if (Palace_IsDashboardChromeWindowTitle(title)) {
                newHwnd := h
                break
            }
        }
    }
    if (!newHwnd)
        return false
    ; Wait briefly for title to settle to Memory Palace.
    settleDeadline := A_TickCount + 3000
    while (A_TickCount < settleDeadline) {
        try title := WinGetTitle("ahk_id " newHwnd)
        catch {
            title := ""
        }
        if (Palace_IsDashboardChromeWindowTitle(title))
            break
        Sleep(80)
    }
    Palace_DashboardHwndCacheSet(newHwnd)
    try WinActivate("ahk_id " newHwnd)
    catch {
    }
    return true
}

; Memory Palace web (:8767) — study-link hotkeys while that Chrome window is active
; (including Quick Recall / picker title, not only "Memory Palace…").
Palace_IsMemoryPalaceChromeActive() {
    try {
        if (WinGetProcessName("A") != "chrome.exe")
            return false
        ; Prefer broad title match (picker sentinel, badge, localhost boot title).
        return Palace_IsChromeWindowTitle(SafeWinGetTitle())
    } catch {
        return false
    }
}

Palace_OnStudyLinkSetVideo(*) {
    StudyLink_SetFromClipboard(STUDYLINK_KEY_YOUTUBE, "video link")
}

Palace_OnStudyLinkSetArticle(*) {
    StudyLink_SetFromClipboard(STUDYLINK_KEY_ARTICLE, "article link")
}

Palace_OnStudyLinkSetFavorite(*) {
    StudyLink_SetFromClipboard(STUDYLINK_KEY_FAVORITE, "favorite link")
}

Palace_OnStudyLinkOpenVideo(*) {
    StudyLink_Open(STUDYLINK_KEY_YOUTUBE)
}

Palace_OnStudyLinkOpenArticle(*) {
    StudyLink_Open(STUDYLINK_KEY_ARTICLE)
}

Palace_OnStudyLinkOpenFavorite(*) {
    StudyLink_Open(STUDYLINK_KEY_FAVORITE)
}

#HotIf Palace_IsMemoryPalaceChromeActive()
; Shift+V/A/F open · Alt+V/A/F save from clipboard (AHK — works even if page focus is lost)
+v:: Palace_OnStudyLinkOpenVideo()
+a:: Palace_OnStudyLinkOpenArticle()
+f:: Palace_OnStudyLinkOpenFavorite()
!v:: Palace_OnStudyLinkSetVideo()
!a:: Palace_OnStudyLinkSetArticle()
!f:: Palace_OnStudyLinkSetFavorite()
#HotIf

; Ask (Shift+Q) — page posts the prompt; Utils pastes it into the resolved AI companion and sends.
; Shift+C also sets the image flag so the newest Desktop snapshot is attached first,
; and toggles image generation (companion Shift+I) before the prompt is sent.
Palace_AskPromptPath() {
    return A_Temp "\memory_palace_ask_prompt.txt"
}

Palace_AskImageFlagPath() {
    return A_Temp "\memory_palace_ask_attach_image.flag"
}

Palace_AskDraftFlagPath() {
    return A_Temp "\memory_palace_ask_draft_only.flag"
}

Palace_StageSnapshot(src) {
    if (!src || !FileExist(src))
        return ""
    SplitPath src, &name
    dst := A_Temp "\palace-snapshot-" A_TickCount "-" name
    try FileCopy(src, dst, 1)
    catch {
        return ""
    }
    return FileExist(dst) ? dst : ""
}

Palace_TakeDesktopSnapshot(&desktopImagePath := "") {
    desktopImagePath := ""
    desktopPath := ""
    try desktopPath := DesktopCutNewest_ResolveDesktopPath()
    catch
        desktopPath := ""
    if (desktopPath = "")
        return ""
    imagePath := ""
    try imagePath := DesktopCutNewest_ResolveNewestImagePath(desktopPath)
    catch
        imagePath := ""
    if (imagePath = "")
        return ""
    desktopImagePath := imagePath
    staged := Palace_StageSnapshot(imagePath)
    if (staged = "")
        return imagePath
    try PromptContext_ScheduleTempCleanup([staged])
    catch {
    }
    return staged
}

Palace_AskSendDeferred() {
    static sending := false
    if (sending)
        return
    sending := true
    try {
        path := Palace_AskPromptPath()
        if !FileExist(path)
            return
        text := ""
        try text := FileRead(path, "UTF-8")
        catch
            text := ""
        try FileDelete(path)
        catch {
        }
        text := Trim(text, "`r`n `t")
        if (text = "")
            return
        companion := ""
        try companion := ResolveGlobalAICompanion()
        catch
            companion := ""
        if (companion = "gemini" && !AiCompanionMode_IsCDP(companion) && !FindGeminiChromeHwnd()) {
            try ShowCenteredOverlay_Utils("⚠ Personal Gemini is not open", 2800, BANNER_ACCENT_ERROR)
            catch {
            }
            try A_Clipboard := text
            catch {
            }
            return
        }
        draftOnly := false
        try draftOnly := !!FileExist(Palace_AskDraftFlagPath())
        catch
            draftOnly := false
        try FileDelete(Palace_AskDraftFlagPath())
        catch {
        }
        ; Project step Ask AI (Shift+Q). The flag is set by the palace server; the prompt sentinel covers a server that has not restarted.
        if (!draftOnly && (InStr(text, "=== ROLE & INSTRUCTIONS ===") = 1 || RegExMatch(text, "=== MY QUESTION ===\s*$")))
            draftOnly := true
        attachSnapshot := false
        try attachSnapshot := !!FileExist(Palace_AskImageFlagPath())
        catch
            attachSnapshot := false
        try FileDelete(Palace_AskImageFlagPath())
        catch {
        }
        ; Compose prompt from Shift+C. The flag is set by the palace server; the header covers a server that has not restarted.
        if (!attachSnapshot && InStr(text, "=== CONTEXT (technique README) ===") = 1)
            attachSnapshot := true
        snapshotPaths := []
        desktopImagePath := ""
        if (attachSnapshot) {
            snapshot := Palace_TakeDesktopSnapshot(&desktopImagePath)
            if (snapshot = "") {
                try ShowCenteredOverlay_Utils("⚠ No JPG or PNG on the Desktop", 2200, BANNER_ACCENT_ERROR)
                catch {
                }
            } else {
                snapshotPaths.Push(snapshot)
            }
        }
        try AiCompanion_AbortReplyWatchesLocal()
        catch {
        }
        global g_lastExpansion
        g_lastExpansion := 0
        sentOk := false
        pasteChoice := draftOnly ? "paste" : "send"
        pasteBody := draftOnly ? (text . "`n") : text
        try {
            ; prompt false, paste the body, send (or paste-only draft for project step Ask AI).
            ; Shift+C also passes the newest Desktop image and toggles image generation (companion Shift+I).
            ; armResponseWatch=false: Memory Palace pack retrieval is manual; do not auto-watch/loop.
            sentOk := !!UtilitySelector_PastePromptToGemini(pasteBody, false, false, true, "", "", pasteChoice, snapshotPaths, attachSnapshot, false)
        } catch as err {
            try ShowCenteredOverlay_Utils("⚠ Ask prompt was not sent: " err.Message, 2800, BANNER_ACCENT_ERROR)
            catch {
            }
        }
        if (draftOnly && sentOk && AiCompanionMode_IsCDP(companion)) {
            try AiCompanionCDP_Ensure(companion, true)
            catch {
            }
        }
        if (sentOk && snapshotPaths.Length && desktopImagePath != "" && FileExist(desktopImagePath)) {
            ; Move the Desktop snapshot to the Recycle Bin once it has been placed into the companion composer.
            try FileRecycle(desktopImagePath)
            catch {
            }
        }
        try A_Clipboard := text
        catch {
        }
    } finally {
        sending := false
    }
}

Palace_OnAskSendMsg(wParam, lParam, msg, hwnd) {
    SetTimer(Palace_AskSendDeferred, -10)
    return 0
}

Palace_InstallAskSendListener() {
    static installed := false
    if (installed)
        return
    ; Utils is included by several scripts. Only the AppLaunchers owner pastes and sends.
    if (A_ScriptName != "AppLaunchers.ahk" && A_ScriptName != "Utils.ahk")
        return
    msgId := DllCall("RegisterWindowMessage", "Str", "MEMORY_PALACE_ASK_SEND", "UInt")
    if (msgId)
        OnMessage(msgId, Palace_OnAskSendMsg)
    installed := true
}

Palace_InstallAskSendListener()