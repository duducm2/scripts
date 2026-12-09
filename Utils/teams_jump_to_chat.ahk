; =============================================================================
; Utils module: teams_jump_to_chat.ahk
; Shared Jump-to-Chat logic for Teams
; Do NOT #include Lib\TeamsContext.ahk here — that file is already included by
; Microsoft Teams.ahk and Shift keys\teams_predicates.ahk; a second include
; redefines class TeamsContextCache and aborts Act reloads.
; =============================================================================

; Local process list (same as TEAMS_PROCESSES in Lib\TeamsContext.ahk).
TeamsJump_Processes() {
    return ["ms-teams.exe", "Teams.exe", "MSTeams.exe"]
}

TeamsJump_IsProcessRunning() {
    for proc in TeamsJump_Processes() {
        if (ProcessExist(proc))
            return true
    }
    return false
}

TeamsJump_DebugLog(msg) {
    try {
        logPath := A_Temp . "\teams_jump.log"
        if (FileExist(logPath) && FileGetSize(logPath) > 262144)
            try FileDelete(logPath)
        ts := FormatTime(, "yyyy-MM-dd HH:mm:ss") . "." . Format("{:03}", Mod(A_TickCount, 1000))
        FileAppend(ts . " | " . msg . "`n", logPath, "UTF-8")
    } catch {
    }
}

; Fold diacritics (e.g. "Débora" -> "debora") and collapse whitespace for accent-insensitive matching.
TeamsJump_NormalizeForMatch(text) {
    s := Trim(String(text))
    if (s = "")
        return ""
    out := ""
    try {
        ; NormalizationD = 2 (NFD decomposes accented chars into base + combining mark).
        reqLen := DllCall("Normaliz.dll\NormalizeString", "Int", 2, "WStr", s, "Int", -1, "Ptr", 0, "Int", 0, "Int")
        if (reqLen > 0) {
            buf := Buffer(reqLen * 2, 0)
            written := DllCall("Normaliz.dll\NormalizeString", "Int", 2, "WStr", s, "Int", -1, "Ptr", buf, "Int", reqLen, "Int")
            if (written > 0)
                out := StrGet(buf, "UTF-16")
        }
    } catch {
        out := ""
    }
    if (out != "") {
        out := RegExReplace(out, "[\x{0300}-\x{036f}]", "")
    } else {
        out := s
        static accentMap := Map(
            "á", "a", "à", "a", "â", "a", "ã", "a", "ä", "a", "å", "a",
            "Á", "a", "À", "a", "Â", "a", "Ã", "a", "Ä", "a", "Å", "a",
            "é", "e", "è", "e", "ê", "e", "ë", "e",
            "É", "e", "È", "e", "Ê", "e", "Ë", "e",
            "í", "i", "ì", "i", "î", "i", "ï", "i",
            "Í", "i", "Ì", "i", "Î", "i", "Ï", "i",
            "ó", "o", "ò", "o", "ô", "o", "õ", "o", "ö", "o",
            "Ó", "o", "Ò", "o", "Ô", "o", "Õ", "o", "Ö", "o",
            "ú", "u", "ù", "u", "û", "u", "ü", "u",
            "Ú", "u", "Ù", "u", "Û", "u", "Ü", "u",
            "ç", "c", "Ç", "c", "ñ", "n", "Ñ", "n"
        )
        for k, v in accentMap
            out := StrReplace(out, k, v, true)
    }
    out := StrLower(out)
    out := RegExReplace(out, "\s+", " ")
    return Trim(out)
}

TeamsJump_IsMeetingOrOverlayTitle(title) {
    if (!title)
        return true
    if InStr(title, "Sharing control bar |")
        return true
    if InStr(title, "Microsoft Teams meeting") || InStr(title, "Reunião do Microsoft Teams")
        return true
    if InStr(title, "Modo de exibição compacto da reunião")
        return true
    if InStr(title, "Meeting join |") || InStr(title, "Ingressar na reunião |") || InStr(title, "Entrar na reunião |")
        return true
    return false
}

; Returns a visible Teams HWND suitable for generic navigation (chat/search), or 0.
TeamsJump_ResolveMainHwnd() {
    for proc in TeamsJump_Processes() {
        for hwnd in WinGetList("ahk_exe " proc) {
            try {
                title := Trim(WinGetTitle(hwnd))
                if (TeamsJump_IsMeetingOrOverlayTitle(title))
                    continue
                if InStr(title, "Chat |") || InStr(title, "Bate-papo |")
                    return hwnd
                if (RegExMatch(title, "i)\| Microsoft Teams") || title = "Microsoft Teams")
                    return hwnd
            } catch {
                continue
            }
        }
    }
    return 0
}

; Finds a hidden Teams main window (e.g. minimized to system tray).
TeamsJump_FindHiddenMainHwnd() {
    prevDetect := A_DetectHiddenWindows
    DetectHiddenWindows(true)
    try {
        for proc in TeamsJump_Processes() {
            for hwnd in WinGetList("ahk_exe " proc) {
                try {
                    title := Trim(WinGetTitle("ahk_id " hwnd))
                    if (TeamsJump_IsMeetingOrOverlayTitle(title))
                        continue
                    if (InStr(title, "Chat |") || InStr(title, "Bate-papo |")
                        || RegExMatch(title, "i)\| Microsoft Teams") || title = "Microsoft Teams")
                        return hwnd
                } catch {
                    continue
                }
            }
        }
    } finally {
        DetectHiddenWindows(prevDetect)
    }
    return 0
}

; Wakes tray-hidden Teams or launches Teams if not running. Returns visible HWND if immediately available, else 0.
TeamsJump_WakeOrLaunch(allowFocus := true) {
    hwnd := TeamsJump_ResolveMainHwnd()
    if (hwnd > 0)
        return hwnd
    hiddenHwnd := TeamsJump_FindHiddenMainHwnd()
    if (hiddenHwnd > 0) {
        TeamsJump_DebugLog("WakeOrLaunch: found hidden hwnd=" . hiddenHwnd . " allowFocus=" . (allowFocus ? "1" : "0"))
        try {
            if (allowFocus) {
                WinShow("ahk_id " hiddenHwnd)
                if (WinGetMinMax("ahk_id " hiddenHwnd) = -1)
                    WinRestore("ahk_id " hiddenHwnd)
            } else {
                DllCall("user32\ShowWindow", "ptr", hiddenHwnd, "int", 4) ; SW_SHOWNOACTIVATE
            }
        } catch {
        }
        hwnd := TeamsJump_ResolveMainHwnd()
        if (hwnd > 0)
            return hwnd
    }
    TeamsJump_DebugLog("WakeOrLaunch: running TeamsJump_Run (processRunning=" . (TeamsJump_IsProcessRunning() ? "1" : "0") . ")")
    TeamsJump_Run()
    return TeamsJump_ResolveMainHwnd()
}

TeamsJump_ResolvePath() {
    global IS_WORK_ENVIRONMENT
    localAppData := EnvGet("LOCALAPPDATA")
    if (localAppData) {
        teamsExe := localAppData "\Microsoft\WindowsApps\ms-teams.exe"
        if (FileExist(teamsExe))
            return teamsExe
    }
    appData := EnvGet("APPDATA")
    if (appData) {
        shortcut := appData "\Microsoft\Windows\Start Menu\Programs\Microsoft Teams.lnk"
        if (FileExist(shortcut))
            return shortcut
    }
    try {
        loop reg "HKCU\SOFTWARE\Classes\Local Settings\Software\Microsoft\Windows\CurrentVersion\AppModel\Repository\Packages",
            "K" {
            if InStr(A_LoopRegName, "MSTeams_") && InStr(A_LoopRegName, "8wekyb3d8bbwe") {
                basePath := "C:\Program Files\WindowsApps\" A_LoopRegName "\ms-teams.exe"
                if (FileExist(basePath))
                    return basePath
            }
        }
    } catch {
    }
    return "ms-teams:"
}

TeamsJump_Run() {
    path := TeamsJump_ResolvePath()
    try {
        if (path = "ms-teams:")
            Run "ms-teams:"
        else
            Run path
    } catch {
        Run "ms-teams.exe"
    }
}

; CheckAndOpenOutlookTeams shows this modal when ms-teams.exe is not running:
; "Teams is closed. Do you want to open it?" (title "Open Applications?").
TeamsJump_OpenPromptIsOpen() {
    return WinExist("Open Applications? ahk_class #32770")
}

; Stay here until that Yes/No box is gone. Do not search for a person while it is up.
TeamsJump_WaitUntilOpenPromptClosed() {
    while TeamsJump_OpenPromptIsOpen()
        Sleep 50
}

; Composer names only. An empty go-to field is not a composer.
TeamsJump_NameIsComposer(text) {
    t := Trim(text)
    if (t = "")
        return false
    for name in TeamsJump_ComposerNameCandidates() {
        if (StrLower(t) = StrLower(name))
            return true
    }
    return false
}

; True when focused element name/id looks like Teams search or Go-To bar.
TeamsJump_IsSearchOrGoToElement(fe) {
    name := ""
    aid := ""
    try name := StrLower(fe.Name)
    catch {
    }
    try aid := StrLower(fe.AutomationId)
    catch {
    }
    for knownAid in ["ms-searchux-input", "search-box-input", "searchinput"] {
        if (aid = knownAid)
            return true
    }
    for kw in ["search", "pesquisar", "buscar", "go to", "ir para", "ctrl+g", "ctrl+e"] {
        if (InStr(name, kw))
            return true
    }
    return false
}

; One focused element. No tree walk. isGoTo when focus is an Edit/ComboBox and not the composer.
TeamsJump_ReadFocus() {
    info := { id: "", isGoTo: false, isNamedSearch: false }
    fe := 0
    try fe := UIA.GetFocusedElement()
    catch
        return info
    if (!fe)
        return info
    try info.id := UIA.RuntimeIdToString(fe.RuntimeId)
    catch {
    }
    type := 0
    name := ""
    try type := fe.Type
    catch
        return info
    try name := fe.Name
    catch
        name := ""
    if (type != UIA.Type.Edit && type != UIA.Type.ComboBox)
        return info
    if (TeamsJump_NameIsComposer(name))
        return info
    info.isGoTo := true
    info.isNamedSearch := TeamsJump_IsSearchOrGoToElement(fe)
    return info
}

; Ctrl+G / Ctrl+E once. True when focus moved onto the go-to/search field.
TeamsJump_ProbeGoToField() {
    before := TeamsJump_ReadFocus()
    if (before.isGoTo && before.isNamedSearch)
        return true
    Send "{LWin Up}{RWin Up}{LAlt Up}{RAlt Up}{LShift Up}{RShift Up}"
    for key in ["^g", "^e"] {
        Send key
        Sleep 250
        after := TeamsJump_ReadFocus()
        if (after.isNamedSearch)
            return true
        if (after.isGoTo && before.id != "" && after.id != before.id)
            return true
    }
    return false
}

TeamsJump_FindSearchElement(root) {
    if (!root)
        return 0
    for aid in ["ms-searchux-input", "search-box-input", "searchInput"] {
        try {
            el := root.FindFirst({ AutomationId: aid })
            if (el)
                return el
        } catch {
        }
    }
    for nm in ["Search", "Pesquisar", "Buscar", "Go to", "Ir para"] {
        for ct in ["Edit", "ComboBox"] {
            try {
                el := root.FindFirst({ Name: nm, ControlType: ct, matchmode: "Substring" })
                if (el)
                    return el
            } catch {
            }
        }
    }
    return 0
}

; Lightweight background UIA check: true once Teams' search bar is hydrated (no WinActivate needed).
TeamsJump_IsUiHydrated(hwnd) {
    if (!hwnd || !WinExist("ahk_id " hwnd))
        return false
    try {
        root := UIA.ElementFromHandle(hwnd)
        if (TeamsJump_FindSearchElement(root))
            return true
    } catch {
    }
    try {
        root := UIA.ElementFromChromium("ahk_id " hwnd, 400)
        if (TeamsJump_FindSearchElement(root))
            return true
    } catch {
    }
    return false
}

; Gate 2: Cold start after the open prompt. gotoAlreadyOpen: Ctrl+G already focused the field, do not send it again.
; Polls UIA in the background without stealing focus while Teams loads, then activates once to confirm Ctrl+G.
TeamsJump_WaitUntilGoToReady(&hwnd, &gotoAlreadyOpen, timeoutMs := 30000) {
    gotoAlreadyOpen := false
    TeamsJump_WaitUntilOpenPromptClosed()
    start := A_TickCount
    deadline := start + timeoutMs
    lastUpdate := 0
    shown := false
    try {
        StandardLoadingBar_Show("⏳ Waiting until Teams is ready...", BANNER_ACCENT_INTERMEDIATE)
        shown := true
    } catch {
    }
    try {
        while (A_TickCount < deadline) {
            if (TeamsJump_OpenPromptIsOpen()) {
                TeamsJump_WaitUntilOpenPromptClosed()
                continue
            }
            elapsed := Round((A_TickCount - start) / 1000)
            if ((A_TickCount - lastUpdate) >= 800) {
                try StandardLoadingBar_Update("⏳ Waiting until Teams is ready... (" elapsed "s)")
                lastUpdate := A_TickCount
            }
            fresh := TeamsJump_ResolveMainHwnd()
            if (fresh > 0)
                hwnd := fresh
            if (hwnd > 0 && WinExist("ahk_id " hwnd)) {
                ; Restore minimized Teams immediately so WebView2/Chromium hydrates UIA without a 12s stall.
                try {
                    if (WinGetMinMax("ahk_id " hwnd) = -1)
                        WinRestore("ahk_id " hwnd)
                } catch {
                }
                ; Only activate Teams once UIA confirms the search UI is hydrated (or after 12s fallback).
                if (TeamsJump_IsUiHydrated(hwnd) || (A_TickCount - start) >= 12000) {
                    if (TeamsJump_ActivateWindowWithRetry(hwnd, 2, 300) && TeamsJump_ProbeGoToField()) {
                        gotoAlreadyOpen := true
                        return true
                    }
                }
            }
            Sleep 400
        }
        return false
    } finally {
        if (shown) {
            try StandardLoadingBar_Hide(0)
        }
    }
}

TeamsJump_ActivateWindowWithRetry(hwnd, attempts := 3, waitMs := 300) {
    if (!hwnd || hwnd <= 0 || !WinExist("ahk_id " hwnd))
        return false
    if (WinActive("ahk_id " hwnd))
        return true

    try {
        pid := WinGetPID("ahk_id " hwnd)
        if (pid)
            DllCall("AllowSetForegroundWindow", "UInt", pid)
    } catch {
    }

    loop attempts {
        attachedFg := false
        attachedTgt := false
        targetTid := 0
        fgTid := 0
        curTid := DllCall("GetCurrentThreadId", "UInt")
        try {
            targetTid := DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "UInt*", 0, "UInt")
            fg := DllCall("GetForegroundWindow", "Ptr")
            if (fg)
                fgTid := DllCall("GetWindowThreadProcessId", "Ptr", fg, "UInt*", 0, "UInt")
            if (fgTid && fgTid != curTid)
                attachedFg := !!DllCall("AttachThreadInput", "UInt", curTid, "UInt", fgTid, "Int", 1)
            if (targetTid && targetTid != curTid && targetTid != fgTid)
                attachedTgt := !!DllCall("AttachThreadInput", "UInt", curTid, "UInt", targetTid, "Int", 1)

            try WinShow("ahk_id " hwnd)
            catch {
            }
            try {
                if (WinGetMinMax("ahk_id " hwnd) = -1 || DllCall("IsIconic", "Ptr", hwnd)) {
                    WinRestore("ahk_id " hwnd)
                    Sleep 80
                }
            } catch {
            }

            WinActivate("ahk_id " hwnd)
            if WinWaitActive("ahk_id " hwnd, , waitMs / 1000)
                return true

            try DllCall("SwitchToThisWindow", "Ptr", hwnd, "Int", 1)
            try DllCall("SetForegroundWindow", "Ptr", hwnd)
            try DllCall("BringWindowToTop", "Ptr", hwnd)
            WinActivate("ahk_id " hwnd)
            if WinWaitActive("ahk_id " hwnd, , waitMs / 1000)
                return true

            ; Last-resort z-order nudge when foreground lock resists WinActivate.
            try {
                WinSetAlwaysOnTop("On", "ahk_id " hwnd)
                Sleep 30
                WinSetAlwaysOnTop("Off", "ahk_id " hwnd)
                WinActivate("ahk_id " hwnd)
                if WinWaitActive("ahk_id " hwnd, , waitMs / 1000)
                    return true
            } catch {
            }
        } catch {
        } finally {
            try {
                if (attachedTgt && targetTid)
                    DllCall("AttachThreadInput", "UInt", curTid, "UInt", targetTid, "Int", 0)
                if (attachedFg && fgTid)
                    DllCall("AttachThreadInput", "UInt", curTid, "UInt", fgTid, "Int", 0)
            } catch {
            }
        }
        Sleep 150
    }
    return !!WinActive("ahk_id " hwnd)
}

TeamsJump_EnsureVisibleNoActivate(hwnd) {
    if (!hwnd || !WinExist("ahk_id " hwnd))
        return
    try {
        if (WinGetMinMax("ahk_id " hwnd) = -1)
            DllCall("user32\ShowWindow", "ptr", hwnd, "int", 4)
    } catch {
    }
}

TeamsJump_SearchAndSelectViaUia(hwndTeams, contact) {
    if (!hwndTeams || contact = "")
        return false
    TeamsJump_EnsureVisibleNoActivate(hwndTeams)
    root := TeamsJump_AttachUiaRoot(hwndTeams)
    if (!root)
        return false
    searchEl := 0
    for aid in ["ms-searchux-input", "search-box-input", "searchInput"] {
        try searchEl := root.FindFirst({ AutomationId: aid })
        catch {
            searchEl := 0
        }
        if (searchEl)
            break
    }
    if (!searchEl) {
        for nm in ["Search", "Pesquisar", "Go to"] {
            try searchEl := root.FindFirst({ Name: nm, ControlType: "Edit", matchmode: "Substring" })
            catch {
                searchEl := 0
            }
            if (searchEl)
                break
        }
    }
    if (!searchEl)
        return false
    try {
        searchEl.Value := contact
    } catch {
        return false
    }
    tokens := StrSplit(StrLower(Trim(contact)), " ")
    deadline := A_TickCount + 3000
    while (A_TickCount < deadline) {
        for ct in ["ListItem", "MenuItem", "Option", "TreeItem"] {
            try {
                items := root.FindAll({ ControlType: ct })
                for item in items {
                    nm := ""
                    try nm := StrLower(item.Name)
                    if (nm = "")
                        continue
                    allMatch := true
                    for tok in tokens {
                        if (tok != "" && !InStr(nm, tok)) {
                            allMatch := false
                            break
                        }
                    }
                    if (allMatch) {
                        try {
                            item.Invoke()
                            return true
                        } catch {
                            try {
                                item.Select()
                                return true
                            } catch {
                            }
                        }
                    }
                }
            } catch {
            }
        }
        Sleep 80
    }
    return false
}

; Gate 3: Ensure Teams is active and focus is actually in the Go-To / Search box before pasting.
TeamsJump_EnsureGoToFocused(hwndTeams, gotoAlreadyOpen := false, attempts := 3) {
    if (!hwndTeams || !WinExist("ahk_id " hwndTeams))
        return false
    if (WinActive("ahk_id " hwndTeams) && TeamsJump_ReadFocus().isNamedSearch)
        return true

    searchEl := 0
    loop attempts {
        if (!WinActive("ahk_id " hwndTeams)) {
            if (!TeamsJump_ActivateWindowWithRetry(hwndTeams, 2, 300)) {
                Sleep 120
                continue
            }
            Sleep 60
        }
        cur := TeamsJump_ReadFocus()
        if (cur.isNamedSearch)
            return true

        Send "{LWin Up}{RWin Up}{LAlt Up}{RAlt Up}{LShift Up}{RShift Up}"
        Sleep 30
        ; Prefer Ctrl+E (top Search bar) first to avoid Ctrl+G Go-To modal flash; fall back to Ctrl+G only if needed.
        for key in ["^e", "^g"] {
            if (!WinActive("ahk_id " hwndTeams))
                break
            Send key
            deadline := A_TickCount + 450
            while (A_TickCount < deadline) {
                if (TeamsJump_ReadFocus().isNamedSearch)
                    return true
                Sleep 60
            }
        }

        ; Only attach UIA / wait for hydration if keyboard shortcuts did not focus the search bar.
        if (!searchEl) {
            hydrateDeadline := A_TickCount + (A_Index = 1 ? 1000 : 300)
            while (A_TickCount < hydrateDeadline) {
                root := TeamsJump_AttachUiaRoot(hwndTeams)
                searchEl := TeamsJump_FindSearchElement(root)
                if (searchEl)
                    break
                Sleep 80
            }
        }
        if (searchEl) {
            try {
                searchEl.SetFocus()
                deadline := A_TickCount + 220
                while (A_TickCount < deadline) {
                    if (TeamsJump_ReadFocus().isNamedSearch)
                        return true
                    Sleep 50
                }
            } catch {
                searchEl := 0
            }
        }
        if (searchEl) {
            ; Physical screen-coordinate click fallback (preserving cursor position) when UIA SetFocus is ignored.
            try {
                if (!WinActive("ahk_id " hwndTeams))
                    WinActivate("ahk_id " hwndTeams)
                rect := searchEl.BoundingRectangle
                if (WinActive("ahk_id " hwndTeams) && IsObject(rect) && (rect.r > rect.l) && (rect.b > rect.t)) {
                    cx := Round((rect.l + rect.r) / 2)
                    cy := Round((rect.t + rect.b) / 2)
                    prevMode := A_CoordModeMouse
                    CoordMode("Mouse", "Screen")
                    MouseGetPos(&origX, &origY)
                    try {
                        Click(cx, cy)
                        MouseMove(origX, origY, 0)
                    } finally {
                        CoordMode("Mouse", prevMode)
                    }
                    deadline := A_TickCount + 280
                    while (A_TickCount < deadline) {
                        if (TeamsJump_ReadFocus().isNamedSearch)
                            return true
                        Sleep 50
                    }
                }
            } catch {
                searchEl := 0
            }
        }
        Sleep 80
    }
    cur := TeamsJump_ReadFocus()
    TeamsJump_DebugLog("EnsureGoToFocused failed: active=" . (WinActive("ahk_id " hwndTeams) ? "1" : "0") .
        " isGoTo=" . (cur.isGoTo ? "1" : "0") . " isNamedSearch=" . (cur.isNamedSearch ? "1" : "0"))
    return cur.isNamedSearch
}

TeamsJump_ReadFocusedOrSearchValue(hwndTeams, &cachedSearchEl := 0) {
    try {
        fe := UIA.GetFocusedElement()
        if (fe && TeamsJump_IsSearchOrGoToElement(fe)) {
            v := ""
            try v := fe.Value
            catch {
            }
            if (v != "")
                return v
        }
    } catch {
    }
    try {
        if (!cachedSearchEl) {
            root := TeamsJump_AttachUiaRoot(hwndTeams)
            cachedSearchEl := TeamsJump_FindSearchElement(root)
        }
        if (cachedSearchEl) {
            v := ""
            try v := cachedSearchEl.Value
            catch {
                cachedSearchEl := 0
            }
            return v
        }
    } catch {
        cachedSearchEl := 0
    }
    return ""
}

TeamsJump_WriteSearchText(hwndTeams, contact) {
    targetLow := StrLower(Trim(contact))
    lastVal := ""
    cachedSearchEl := 0
    loop 3 {
        if (!WinActive("ahk_id " hwndTeams)) {
            if (!TeamsJump_ActivateWindowWithRetry(hwndTeams, 2, 250)) {
                Sleep 100
                continue
            }
        }
        if (A_Index > 1 || !TeamsJump_ReadFocus().isNamedSearch) {
            if (!TeamsJump_EnsureGoToFocused(hwndTeams, false, 2))
                return false
        }
        Send "{LWin Up}{RWin Up}{LAlt Up}{RAlt Up}{LShift Up}{RShift Up}"
        Sleep 40
        Send "^a"
        Sleep 40
        if (A_Index = 1) {
            if (A_Clipboard != contact) {
                A_Clipboard := contact
                ClipWait(1)
            }
            Send "^v"
        } else {
            Send "{BackSpace}"
            Sleep 40
            oldKeyDelay := A_KeyDelay
            try {
                SetKeyDelay 15, 15
                SendEvent("{Text}" . contact)
            } finally {
                SetKeyDelay oldKeyDelay, 0
            }
        }
        deadline := A_TickCount + 360
        while (A_TickCount < deadline) {
            lastVal := StrLower(Trim(TeamsJump_ReadFocusedOrSearchValue(hwndTeams, &cachedSearchEl)))
            if (lastVal != "" && InStr(lastVal, targetLow)) {
                ; Let Teams' search dropdown debounce/refresh with the newly entered query before Gate 4 scans it.
                Sleep 350
                return true
            }
            Sleep 50
        }
    }
    TeamsJump_DebugLog("WriteSearchText failed: val='" . lastVal . "' isNamedSearch=" . (TeamsJump_ReadFocus().isNamedSearch ? "1" : "0"))
    return false
}

TeamsJump_GetCandidateText(item) {
    try {
        nm := Trim(String(item.Name))
        if (nm != "")
            return nm
    } catch {
    }
    parts := []
    seen := Map()
    addPart(txt) {
        t := Trim(String(txt))
        if (t = "" || seen.Has(t))
            return
        seen[t] := true
        parts.Push(t)
    }
    try addPart(item.FullDescription)
    catch {
    }
    try {
        texts := item.FindAll({ ControlType: "Text" })
        for t in texts {
            try addPart(t.Name)
            catch {
            }
        }
    } catch {
    }
    joined := ""
    for p in parts
        joined .= (joined != "" ? " " : "") . p
    return joined
}

TeamsJump_IsSearchActionRow(normText) {
    if (normText = "")
        return true
    for prefix in [
        "search for ", "pesquisar ", "buscar ",
        "see all results", "ver todos os resultados",
        "show all", "all results", "todos os resultados",
        "press enter", "look for ", "procurar "
    ] {
        if (InStr(normText, prefix))
            return true
    }
    if (normText = "messages" || normText = "mensagens" || normText = "files" || normText = "arquivos")
        return true
    return false
}

TeamsJump_ScoreCandidate(normText, normContact, tokens, firstTok) {
    score := 0
    if (normText = normContact)
        score += 120
    else if (InStr(normText, normContact . " ") = 1
        || InStr(normText, normContact . ",") = 1
        || InStr(normText, normContact . "(") = 1)
        score += 100

    allWordBoundary := true
    for tok in tokens {
        if (tok = "")
            continue
        esc := "\Q" . StrReplace(tok, "\E", "\E\\E\Q") . "\E"
        if (!RegExMatch(normText, "(?:^|[^a-z0-9])" . esc . "(?:$|[^a-z0-9])")) {
            allWordBoundary := false
            break
        }
    }
    if (allWordBoundary)
        score += 60

    if (firstTok != "" && InStr(normText, firstTok) = 1)
        score += 25

    if (!InStr(normContact, ",")) {
        StrReplace(normText, ",", ",", , &commaCount)
        if (commaCount >= 2 || InStr(normText, "group chat") || InStr(normText, "chat em grupo"))
            score -= 40
    }
    return score
}

TeamsJump_IsChatNavigated(hwndTeams, firstTok := "", initialTitle := "", item := 0) {
    curNormTitle := ""
    try curNormTitle := TeamsJump_NormalizeForMatch(WinGetTitle("ahk_id " hwndTeams))
    catch {
        curNormTitle := ""
    }
    normInitialTitle := TeamsJump_NormalizeForMatch(initialTitle)
    if ((InStr(curNormTitle, "chat |") || InStr(curNormTitle, "bate-papo |"))
        && (firstTok = "" || InStr(curNormTitle, firstTok)))
        return true
    if (normInitialTitle != "" && curNormTitle != "" && curNormTitle != normInitialTitle
        && (firstTok = "" || InStr(curNormTitle, firstTok)))
        return true

    focusInfo := TeamsJump_ReadFocus()
    if (!focusInfo.isGoTo && !focusInfo.isNamedSearch) {
        if (TeamsJump_FindComposer(hwndTeams))
            return true
    }
    if (item) {
        ; If the dropdown item disappeared / went offscreen after clicking, Teams dismissed the search overlay.
        itemGone := false
        try {
            if (item.IsOffscreen)
                itemGone := true
            else {
                r := item.BoundingRectangle
                if (!IsObject(r) || r.r <= r.l || r.b <= r.t)
                    itemGone := true
            }
        } catch {
            itemGone := true
        }
        if (itemGone && !focusInfo.isNamedSearch)
            return true
    }
    return false
}

TeamsJump_WaitAfterClick(hwndTeams, firstTok := "", initialTitle := "", item := 0, waitMs := 360) {
    deadline := A_TickCount + waitMs
    while (A_TickCount < deadline) {
        if (TeamsJump_IsChatNavigated(hwndTeams, firstTok, initialTitle, item))
            return true
        Sleep 60
    }
    return false
}

TeamsJump_ClickItemAndVerify(hwndTeams, item, firstTok := "", initialTitle := "") {
    if (!WinActive("ahk_id " hwndTeams)) {
        try WinActivate("ahk_id " hwndTeams)
        catch {
        }
        Sleep 40
    }

    ; 1. Fast UIA InvokePattern (no cursor movement)
    try {
        item.Invoke()
        if (TeamsJump_WaitAfterClick(hwndTeams, firstTok, initialTitle, item, 350))
            return true
    } catch {
    }

    ; 2. Direct screen-coordinate Click at item center (preserving mouse position) — most reliable in WebView2
    try {
        isOff := false
        try isOff := item.IsOffscreen
        catch {
            isOff := true
        }
        if (!isOff) {
            rect := item.BoundingRectangle
            if (IsObject(rect) && (rect.r > rect.l) && (rect.b > rect.t)) {
                cx := Round((rect.l + rect.r) / 2)
                cy := Round((rect.t + rect.b) / 2)
                prevMode := A_CoordModeMouse
                CoordMode("Mouse", "Screen")
                MouseGetPos(&origX, &origY)
                try {
                    Click(cx, cy)
                    MouseMove(origX, origY, 0)
                } finally {
                    CoordMode("Mouse", prevMode)
                }
                if (TeamsJump_WaitAfterClick(hwndTeams, firstTok, initialTitle, item, 360))
                    return true
            }
        }
    } catch {
    }

    ; 3. Focus/Select item + Enter fallback
    try {
        try item.SetFocus()
        catch {
            item.Select()
        }
        Sleep 60
        if (WinActive("ahk_id " hwndTeams))
            Send "{Enter}"
        if (TeamsJump_WaitAfterClick(hwndTeams, firstTok, initialTitle, item, 300))
            return true
    } catch {
    }
    return false
}

; Gate 4 helper: Wait until Teams' search dropdown shows at least one non-action result row below the search box.
TeamsJump_WaitForSearchDropdownReady(hwndTeams, timeoutMs := 1800) {
    if (!hwndTeams)
        return false
    root := TeamsJump_AttachUiaRoot(hwndTeams)
    if (!root)
        return false
    searchRect := 0
    try {
        searchEl := TeamsJump_FindSearchElement(root)
        if (searchEl)
            searchRect := searchEl.BoundingRectangle
    } catch {
        searchRect := 0
    }
    deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        for ct in ["Option", "ListItem", "MenuItem"] {
            try {
                items := root.FindAll({ ControlType: ct })
                for item in items {
                    try {
                        if (item.IsOffscreen)
                            continue
                    } catch {
                    }
                    if (IsObject(searchRect)) {
                        try {
                            ir := item.BoundingRectangle
                            if (!IsObject(ir) || (ir.r <= ir.l) || (ir.b <= ir.t)
                                || ir.t < (searchRect.b - 6) || ir.t > (searchRect.b + 520)
                                || ir.l > (searchRect.r + 120) || ir.r < (searchRect.l - 120))
                                continue
                        } catch {
                            continue
                        }
                    }
                    nm := TeamsJump_NormalizeForMatch(TeamsJump_GetCandidateText(item))
                    if (nm != "" && !TeamsJump_IsSearchActionRow(nm))
                        return true
                }
            } catch {
            }
        }
        Sleep 80
    }
    return false
}

; Gate 4: Wait for search results to populate and click/invoke the matching contact item.
TeamsJump_SelectSearchResult(hwndTeams, contact, timeoutMs := 5000, initialTitle := "") {
    if (!hwndTeams || Trim(contact) = "")
        return false
    root := TeamsJump_AttachUiaRoot(hwndTeams)
    if (!root)
        return false
    normContact := TeamsJump_NormalizeForMatch(contact)
    tokens := StrSplit(normContact, " ")
    firstTok := ""
    for tok in tokens {
        if (tok != "") {
            firstTok := tok
            break
        }
    }

    searchRect := 0
    try {
        searchEl := TeamsJump_FindSearchElement(root)
        if (searchEl)
            searchRect := searchEl.BoundingRectangle
    } catch {
        searchRect := 0
    }

    startTick := A_TickCount
    deadline := startTick + timeoutMs
    stableText := ""
    stableY := 0
    stableCount := 0
    while (A_TickCount < deadline) {
        bestDropdown := 0
        bestDropScore := -99999
        bestDropText := ""
        bestDropY := 999999
        bestFallback := 0
        bestFallScore := -99999
        bestFallText := ""

        for ct in ["Option", "ListItem", "MenuItem"] {
            try {
                items := root.FindAll({ ControlType: ct })
                for item in items {
                    try {
                        if (item.IsOffscreen)
                            continue
                    } catch {
                    }

                    ; Geometry check first so we don't call expensive UIA text walks on unrelated sidebar/message items.
                    inDropdown := false
                    itemY := 999999
                    if (IsObject(searchRect)) {
                        try {
                            ir := item.BoundingRectangle
                            if (IsObject(ir) && (ir.r > ir.l) && (ir.b > ir.t)) {
                                itemY := ir.t
                                if (ir.t >= (searchRect.b - 6) && ir.t <= (searchRect.b + 520)
                                    && ir.l <= (searchRect.r + 120) && ir.r >= (searchRect.l - 120))
                                    inDropdown := true
                            }
                        } catch {
                        }
                        if (!inDropdown && (A_TickCount - startTick) < 2500)
                            continue
                    }

                    rawText := TeamsJump_GetCandidateText(item)
                    nm := TeamsJump_NormalizeForMatch(rawText)
                    if (nm = "" || TeamsJump_IsSearchActionRow(nm))
                        continue
                    allMatch := true
                    for tok in tokens {
                        if (tok != "" && !InStr(nm, tok)) {
                            allMatch := false
                            break
                        }
                    }
                    if (!allMatch)
                        continue

                    sc := TeamsJump_ScoreCandidate(nm, normContact, tokens, firstTok)
                    if (inDropdown) {
                        if (sc > bestDropScore || (sc = bestDropScore && itemY < bestDropY)) {
                            bestDropdown := item
                            bestDropScore := sc
                            bestDropText := nm
                            bestDropY := itemY
                        }
                    } else if (sc > bestFallScore) {
                        bestFallback := item
                        bestFallScore := sc
                        bestFallText := nm
                    }
                }
            } catch {
            }
        }

        if (bestDropdown) {
            if (bestDropText = stableText && Abs(bestDropY - stableY) <= 6) {
                stableCount += 1
            } else {
                stableText := bestDropText
                stableY := bestDropY
                stableCount := 1
            }
            ; Wait for two consecutive matching polls (anti-reflow) unless near timeout.
            if (stableCount >= 2 || (deadline - A_TickCount) <= 350) {
                TeamsJump_DebugLog("SelectSearchResult: matched dropdown score=" . bestDropScore .
                    " y=" . bestDropY . " text='" . bestDropText . "' contact=" . contact)
                if (TeamsJump_ClickItemAndVerify(hwndTeams, bestDropdown, firstTok, initialTitle))
                    return true
                stableCount := 0
            } else {
                Sleep 140
                continue
            }
        } else if (bestFallback && (!IsObject(searchRect) || (A_TickCount - startTick) >= 2500)) {
            TeamsJump_DebugLog("SelectSearchResult: matched fallback score=" . bestFallScore .
                " text='" . bestFallText . "' contact=" . contact)
            if (TeamsJump_ClickItemAndVerify(hwndTeams, bestFallback, firstTok, initialTitle))
                return true
        }
        Sleep 80
    }
    TeamsJump_DebugLog("SelectSearchResult: timed out for contact=" . contact)
    return false
}

; Gate 5: Confirm Teams actually navigated to the contact's chat (Go-To closed, title or composer ready).
TeamsJump_WaitUntilChatOpened(hwndTeams, contact, timeoutMs := 3500, initialTitle := "") {
    normContact := TeamsJump_NormalizeForMatch(contact)
    firstTok := ""
    for tok in StrSplit(normContact, " ") {
        if (tok != "") {
            firstTok := tok
            break
        }
    }
    normInitialTitle := TeamsJump_NormalizeForMatch(initialTitle)
    deadline := A_TickCount + timeoutMs
    sentFallbackKey := false
    while (A_TickCount < deadline) {
        curNormTitle := ""
        try curNormTitle := TeamsJump_NormalizeForMatch(WinGetTitle("ahk_id " hwndTeams))
        catch {
            curNormTitle := ""
        }
        if ((InStr(curNormTitle, "chat |") || InStr(curNormTitle, "bate-papo |"))
            && (firstTok = "" || InStr(curNormTitle, firstTok)))
            return true

        focusInfo := TeamsJump_ReadFocus()
        if (!focusInfo.isGoTo) {
            if (curNormTitle != "" && curNormTitle != normInitialTitle && (firstTok = "" || InStr(curNormTitle, firstTok)))
                return true
            if (TeamsJump_FindComposer(hwndTeams)) {
                if (normInitialTitle = "" || curNormTitle != normInitialTitle || (firstTok != "" && InStr(curNormTitle, firstTok)))
                    return true
            }
        }
        if (!sentFallbackKey && (deadline - A_TickCount) < (timeoutMs - 800)) {
            if (focusInfo.isGoTo) {
                sentFallbackKey := true
                try {
                    if (!WinActive("ahk_id " hwndTeams))
                        WinActivate("ahk_id " hwndTeams)
                    if (WinActive("ahk_id " hwndTeams)) {
                        Send "{Down}"
                        Sleep 100
                        Send "{Enter}"
                    }
                } catch {
                }
            }
        }
        Sleep 150
    }
    return false
}

TeamsJumpToChat(contact, backgroundOnly := false, forceColdStart := false) {
    ; Gate 1: Closed means no Teams process or no hydrated main Teams window yet.
    ; If a hydrated main window already exists, never enter the cold-start wait even if forceColdStart=true.
    hwndTeams := TeamsJump_ResolveMainHwnd()
    teamsWasClosed := !TeamsJump_IsProcessRunning() || (hwndTeams <= 0) || (forceColdStart && !TeamsJump_IsUiHydrated(hwndTeams))
    TeamsJump_DebugLog("Jump start contact=" . contact . " hwnd=" . hwndTeams . " proc=" . (TeamsJump_IsProcessRunning() ? "1" : "0") . " cold=" . (teamsWasClosed ? "1" : "0"))
    prevHwnd := 0
    try prevHwnd := WinGetID("A")
    catch {
        prevHwnd := 0
    }

    if (!CheckAndOpenOutlookTeams(false, true))
        return false
    TeamsJump_WaitUntilOpenPromptClosed()

    oldWinDelay := A_WinDelay
    oldKeyDelay := A_KeyDelay
    oldControlDelay := A_ControlDelay

    try {
        SetWinDelay 0
        SetKeyDelay 0, 0
        SetControlDelay 0

        hwndTeams := TeamsJump_ResolveMainHwnd()
        if (hwndTeams <= 0) {
            teamsWasClosed := true
            hwndTeams := TeamsJump_WakeOrLaunch(true)
        } else if (TeamsJump_IsUiHydrated(hwndTeams)) {
            teamsWasClosed := false
        }

        ; Gate 2: Wait for main window + UIA-verified Ctrl+G readiness on cold start.
        gotoAlreadyOpen := false
        if (teamsWasClosed) {
            if (!TeamsJump_WaitUntilGoToReady(&hwndTeams, &gotoAlreadyOpen, 30000)) {
                TeamsJump_DebugLog("Gate 2 failed: Teams did not become ready")
                try ShowCenteredOverlay_Utils("❌ Teams did not become ready in time.", 2500, BANNER_ACCENT_ERROR)
                return false
            }
        } else if (hwndTeams <= 0) {
            waitStart := A_TickCount
            while ((A_TickCount - waitStart) < 15000) {
                hwndTeams := TeamsJump_ResolveMainHwnd()
                if (hwndTeams > 0)
                    break
                Sleep 150
            }
        }
        if (hwndTeams <= 0) {
            TeamsJump_DebugLog("Gate 2 failed: hwndTeams=0")
            try ShowCenteredOverlay_Utils("❌ Error: Target window not found.", 2000, BANNER_ACCENT_ERROR)
            return false
        }

        if (!gotoAlreadyOpen && !TeamsJump_ActivateWindowWithRetry(hwndTeams, 3, 300)) {
            TeamsJump_DebugLog("Activation failed for hwnd=" . hwndTeams)
            ShowCenteredOverlay_Utils("❌ Could not activate Teams window.", 2500, BANNER_ACCENT_ERROR)
            return false
        }

        TeamsJump_WaitUntilOpenPromptClosed()

        initialTitle := ""
        try initialTitle := WinGetTitle("ahk_id " hwndTeams)
        catch {
            initialTitle := ""
        }

        ; Gate 3: Verify focus is in the Go-To / Search input before pasting the contact name.
        if (!TeamsJump_EnsureGoToFocused(hwndTeams, gotoAlreadyOpen)) {
            TeamsJump_DebugLog("Gate 3 failed: could not focus Go-To")
            ShowCenteredOverlay_Utils("❌ Could not focus Teams Go-To search bar.", 2500, BANNER_ACCENT_ERROR)
            return false
        }

        loop 5 {
            A_Clipboard := ""
            A_Clipboard := contact
            if ClipWait(2) && (A_Clipboard = contact)
                break
            if A_Index = 5 {
                ShowCenteredOverlay_Utils("❌ CLIPBOARD ERROR - TRY AGAIN", 3000, BANNER_ACCENT_ERROR)
                return false
            }
            Sleep 100
        }
        if (!TeamsJump_WriteSearchText(hwndTeams, contact)) {
            TeamsJump_DebugLog("Gate 3b failed: WriteSearchText failed")
            ShowCenteredOverlay_Utils("❌ Could not type contact in Teams search bar.", 2500, BANNER_ACCENT_ERROR)
            return false
        }

        ; Gate 4: Wait for search dropdown results to populate, then run the in-house Alt+1 sequence (Down, Down, Enter).
        dropdownReady := TeamsJump_WaitForSearchDropdownReady(hwndTeams, teamsWasClosed ? 3000 : 1800)
        TeamsJump_DebugLog("Gate 4 dropdownReady=" . (dropdownReady ? "1" : "0") . " contact=" . contact)
        if (!WinActive("ahk_id " hwndTeams))
            TeamsJump_ActivateWindowWithRetry(hwndTeams, 2, 250)
        selected := false
        if (WinActive("ahk_id " hwndTeams)) {
            Send "{Down}"
            Sleep 100
            Send "{Down}"
            Sleep 100
            Send "{Enter}"
            selected := true
        }

        ; Gate 5: Confirm navigation landed in the chat before returning or restoring focus.
        opened := TeamsJump_WaitUntilChatOpened(hwndTeams, contact, 3500, initialTitle)
        TeamsJump_DebugLog("Gate 5 result selected=" . (selected ? "1" : "0") . " opened=" . (opened ? "1" : "0"))
        if (!opened && !selected) {
            ShowCenteredOverlay_Utils("❌ Could not select contact in Teams: " . contact, 2500, BANNER_ACCENT_ERROR)
            return false
        }

        if (backgroundOnly && prevHwnd && prevHwnd != hwndTeams && WinExist("ahk_id " prevHwnd)) {
            try WinActivate("ahk_id " prevHwnd)
            catch {
            }
        }
        return true
    } finally {
        SetWinDelay oldWinDelay
        SetKeyDelay oldKeyDelay, 0
        SetControlDelay oldControlDelay
    }
}

; Prefer a dedicated chat window; skip meeting / share-bar chrome.
TeamsJump_ResolveChatHwnd() {
    for proc in TeamsJump_Processes() {
        for hwnd in WinGetList("ahk_exe " proc) {
            try {
                title := WinGetTitle(hwnd)
                if (TeamsJump_IsMeetingOrOverlayTitle(title))
                    continue
                if InStr(title, "Chat |") || InStr(title, "Bate-papo |")
                    return hwnd
                if (RegExMatch(title, "i)\| Microsoft Teams$") || title = "Microsoft Teams")
                    return hwnd
            } catch {
                continue
            }
        }
    }
    return TeamsJump_ResolveMainHwnd()
}

TeamsJump_ComposerNameCandidates() {
    return [
        "Type a message",
        "Type a message...",
        "Digite uma mensagem",
        "Digite uma mensagem...",
        "Start a new message",
        "Iniciar uma nova mensagem",
        "Message",
        "Mensagem"
    ]
}

; Attach UIA root for Teams (Chromium-first, then HWND root).
TeamsJump_AttachUiaRoot(hwnd) {
    if (!hwnd)
        return 0
    try {
        root := UIA.ElementFromChromium("ahk_id " hwnd, 500)
        if (root)
            return root
    } catch {
    }
    try {
        return UIA.ElementFromHandle(hwnd)
    } catch {
        return 0
    }
}

; True when text looks like a composer placeholder name, not real typed content.
TeamsJump_IsComposerPlaceholder(text) {
    t := Trim(text)
    if (t = "")
        return true
    for name in TeamsJump_ComposerNameCandidates() {
        if (StrLower(t) = StrLower(name))
            return true
    }
    return false
}

; Find the chat compose Edit/Document element, or 0.
TeamsJump_FindComposer(hwnd) {
    if (!hwnd)
        return 0
    root := TeamsJump_AttachUiaRoot(hwnd)
    if (!root)
        return 0
    saved := UiElements_TrySaved(root, "TeamsChat", "Composer")
    if (saved)
        return saved
    names := TeamsJump_ComposerNameCandidates()
    types := ["Edit", "Document"]
    for typeName in types {
        for name in names {
            el := 0
            try el := root.FindFirst({ Name: name, Type: typeName })
            catch {
                el := 0
            }
            if (!el) {
                try el := root.FindFirst({ Name: name, matchmode: "Substring", Type: typeName })
                catch {
                    el := 0
                }
            }
            if (el)
                return el
        }
    }
    ; Last resort: any Edit whose name looks like a message box.
    try {
        edits := root.FindAll({ Type: "Edit" })
        for el in edits {
            n := ""
            try n := el.Name
            nLower := StrLower(n)
            if (InStr(nLower, "message") || InStr(nLower, "mensagem") || InStr(nLower, "type a") || InStr(nLower,
                "digite"))
                return el
        }
    } catch {
    }
    return 0
}

; Focus the chat compose Edit/Document. Returns true if focus likely succeeded.
TeamsJump_FocusComposer(hwnd) {
    if (!hwnd)
        return false
    focused := PasteField_TryFocusMappedField(hwnd)
    el := TeamsJump_FindComposer(hwnd)
    if (el && PasteField_SetFocusWithFallback(el))
        return true
    return focused
}

; Read composer text via UIA Value/TextPattern; empty on failure / placeholder.
TeamsJump_ComposerGetTextViaUia(hwnd) {
    el := TeamsJump_FindComposer(hwnd)
    if (!el)
        return ""
    try {
        text := Trim(el.Value)
        if (text != "" && !TeamsJump_IsComposerPlaceholder(text))
            return text
    } catch {
    }
    try {
        text := Trim(el.TextPattern.DocumentRange.GetText(-1))
        if (text != "" && !TeamsJump_IsComposerPlaceholder(text))
            return text
    } catch {
    }
    return ""
}

; Focus composer and copy selection (clipboard restored). Fallback when UIA Value is empty.
TeamsJump_ComposerGetTextViaClipboard(hwnd) {
    if (!hwnd)
        return ""
    if (!TeamsJump_FocusComposer(hwnd))
        return ""
    Sleep 60
    saved := ClipboardAll()
    try {
        A_Clipboard := ""
        Send "^a"
        Sleep 40
        Send "^c"
        if !ClipWait(1, 1)
            return ""
        text := A_Clipboard
        if (Type(text) != "String")
            text := ""
        text := Trim(text)
        if (TeamsJump_IsComposerPlaceholder(text))
            return ""
        return text
    } finally {
        Sleep 40
        try A_Clipboard := saved
        catch {
        }
    }
}

TeamsJump_ComposerGetText(hwnd) {
    if (!hwnd)
        hwnd := WinExist("A")
    text := TeamsJump_ComposerGetTextViaUia(hwnd)
    if (text != "")
        return text
    return TeamsJump_ComposerGetTextViaClipboard(hwnd)
}

; Paste expectedText into focused composer; verify content landed; retry up to maxAttempts.
TeamsJump_PasteAndVerify(hwnd, expectedText, maxAttempts := 3, backgroundOnly := false) {
    expected := Trim(expectedText)
    if (!hwnd || expected = "") {
        ShowCenteredOverlay_Utils("❌ Teams paste failed - composer empty", 3000, BANNER_ACCENT_ERROR)
        return false
    }
    prevHwnd := 0
    if (backgroundOnly) {
        try prevHwnd := WinGetID("A")
        catch {
            prevHwnd := 0
        }
        TeamsJump_EnsureVisibleNoActivate(hwnd)
        el := TeamsJump_FindComposer(hwnd)
        if (el) {
            try {
                el.Value := expected
                Sleep 80
                got := TeamsJump_ComposerGetTextViaUia(hwnd)
                if (got != "" && InStr(got, expected))
                    return true
            } catch {
            }
        }
    }
    try {
        loop maxAttempts {
            if (!WinExist("ahk_id " hwnd)) {
                ShowCenteredOverlay_Utils("❌ Teams paste failed - composer empty", 3000, BANNER_ACCENT_ERROR)
                return false
            }
            if (!WinActive("ahk_id " hwnd)) {
                if (!TeamsJump_ActivateWindowWithRetry(hwnd, 2, 300)) {
                    Sleep 100
                    continue
                }
            }
            A_Clipboard := ""
            A_Clipboard := expected
            if (!ClipWait(2) || Trim(A_Clipboard) != expected) {
                Sleep 100
                continue
            }
            TeamsJump_FocusComposer(hwnd)
            Sleep 60
            Send "^v"
            Sleep 200
            got := TeamsJump_ComposerGetText(hwnd)
            if (got != "" && InStr(got, expected))
                return true
            Sleep 150
        }
        ShowCenteredOverlay_Utils("❌ Teams paste failed - composer empty", 3000, BANNER_ACCENT_ERROR)
        return false
    } finally {
        if (backgroundOnly && prevHwnd && prevHwnd != hwnd && WinExist("ahk_id " prevHwnd)) {
            try WinActivate("ahk_id " prevHwnd)
            catch {
            }
        }
    }
}

; Activate Teams chat, focus composer via UIA, paste + verify. Never presses Enter to send.
; expectedText: fixed message to paste (default = current A_Clipboard at call time).
TeamsJump_PasteToComposer(expectedText := "") {
    if (expectedText = "")
        expectedText := A_Clipboard
    if (Type(expectedText) != "String")
        expectedText := ""

    if (!CheckAndOpenOutlookTeams(false, true))
        return false

    hwnd := TeamsJump_ResolveChatHwnd()
    if (hwnd <= 0) {
        TeamsJump_Run()
        waitStart := A_TickCount
        while ((A_TickCount - waitStart) < 15000) {
            hwnd := TeamsJump_ResolveChatHwnd()
            if (hwnd > 0)
                break
            Sleep 150
        }
    }
    if (hwnd <= 0) {
        ShowCenteredOverlay_Utils("❌ Teams chat window not found.", 2500, BANNER_ACCENT_ERROR)
        return false
    }
    if (!TeamsJump_ActivateWindowWithRetry(hwnd, 3, 300)) {
        ShowCenteredOverlay_Utils("❌ Could not activate Teams chat.", 2500, BANNER_ACCENT_ERROR)
        return false
    }

    Send "{LWin Up}{RWin Up}{LAlt Up}{RAlt Up}{LShift Up}{RShift Up}"
    Sleep 80
    return TeamsJump_PasteAndVerify(hwnd, expectedText)
}
