; =============================================================================
; Utils module: soft_reset_wipe.ahk
; Macros [W] — Windows Soft Reset ("start from zero" without rebooting)
;   Phase 1: Release stuck modifiers, disable Focus Mode, stop local servers/watches
;   Phase 2: Dynamic user-window discovery + known heavy background/dev bloat
;   Phase 3: Two-stage termination (graceful WM_CLOSE -> batched taskkill /F /T)
;   Phase 4: Shut down WSL2 / vmmem if active
;   Phase 5: Reclaim physical RAM (psapi\EmptyWorkingSet + Standby purge if admin)
;   Phase 6: Clean Windows Explorer shell refresh
;   Phase 7: Report freed RAM & closed-app summary
; Overridable globals (set in env.ahk before #include Utils.ahk):
;   SOFT_RESET_RESTART_EXPLORER, SOFT_RESET_SHUTDOWN_WSL,
;   SOFT_RESET_TRIM_WORKING_SETS, SOFT_RESET_GRACEFUL_WAIT_MS,
;   SOFT_RESET_EXTRA_PROTECTED_EXES
; =============================================================================

if !IsSet(SOFT_RESET_RESTART_EXPLORER)
    global SOFT_RESET_RESTART_EXPLORER := true
if !IsSet(SOFT_RESET_SHUTDOWN_WSL)
    global SOFT_RESET_SHUTDOWN_WSL := true
if !IsSet(SOFT_RESET_TRIM_WORKING_SETS)
    global SOFT_RESET_TRIM_WORKING_SETS := true
if !IsSet(SOFT_RESET_GRACEFUL_WAIT_MS)
    global SOFT_RESET_GRACEFUL_WAIT_MS := 900
if !IsSet(SOFT_RESET_EXTRA_PROTECTED_EXES)
    global SOFT_RESET_EXTRA_PROTECTED_EXES := []

global g_MacroWipeHeavyAppsBusy := false

MacroWipeHeavyApps(*) {
    keyCallbacks := Map("Y", MacroWipeHeavyApps_Confirm, "N", MacroWipeHeavyApps_Cancel)
    StandardLoadingBar_ShowWithKeys("❓ Soft reset: wipe all user apps & free RAM? Yes in 3s", keyCallbacks, 3000, 0,
        MacroWipeHeavyApps_Confirm, BANNER_ACCENT_INTERMEDIATE, 620, 17, "", true,
        "[Y] Yes  [N] Cancel  [Esc] Cancel", false, true)
}

; N dismisses. Escape is the default ShowWithKeys cancel and needs no extra callback.
MacroWipeHeavyApps_Cancel(*) {
}

MacroWipeHeavyApps_Confirm(*) {
    global g_MacroWipeHeavyAppsBusy
    if (g_MacroWipeHeavyAppsBusy)
        return
    g_MacroWipeHeavyAppsBusy := true
    ; Next tick: ShowWithKeys still closes the prompt after this callback returns.
    SetTimer(MacroWipeHeavyApps_Run, -1)
}

; Backwards-compatible helper preserved for external callers.
WipeKillProcessTree(imageName) {
    if !ProcessExist(imageName)
        return
    SoftReset_RunHiddenWithTimeout('taskkill.exe /F /T /IM "' . imageName . '"', 5000)
}

MacroWipeHeavyApps_Run(*) {
    global g_MacroWipeHeavyAppsBusy
    global SOFT_RESET_RESTART_EXPLORER, SOFT_RESET_SHUTDOWN_WSL
    global SOFT_RESET_TRIM_WORKING_SETS, SOFT_RESET_GRACEFUL_WAIT_MS

    closedAppCount := 0
    wslShutDown := false
    memBefore := SoftReset_GetMemoryStatus()
    memAfter := { ok: false, loadPct: 0, totalPhys: 0, availPhys: 0 }

    try {
        try StandardLoadingBar_Show("🧹 Soft reset: stopping servers & watches…", BANNER_ACCENT_INTERMEDIATE,
            { passive: false, maxDurationMs: 60000 })
        catch {
        }

        ; Phase 1 — Teardown active automation & resident local servers
        SoftReset_TeardownAutomationAndServers()

        ; Phase 2 — Discover user apps & known heavy background processes
        ownPid := DllCall("kernel32\GetCurrentProcessId", "UInt")
        ownSessionId := SoftReset_GetProcessSessionId(ownPid)
        protectedMap := SoftReset_BuildProtectedMap()
        targets := SoftReset_DiscoverUserTargets(protectedMap, ownPid, ownSessionId)

        ; Phase 3 — Two-stage termination (graceful WM_CLOSE -> batched taskkill /F /T)
        closedAppCount := SoftReset_TerminateTargets(targets, protectedMap, ownPid, ownSessionId,
            SOFT_RESET_GRACEFUL_WAIT_MS)

        ; Phase 4 — Shut down WSL2 / vmmem if active
        if (IsSet(SOFT_RESET_SHUTDOWN_WSL) && SOFT_RESET_SHUTDOWN_WSL) {
            if (SoftReset_IsWslRunning()) {
                SoftReset_UpdateStatus("🧹 Soft reset: shutting down WSL…")
                SoftReset_RunHiddenWithTimeout("wsl.exe --shutdown", 10000)
                wslShutDown := true
            }
        }

        ; Phase 5 — Reclaim physical RAM (EmptyWorkingSet + Standby List purge if admin)
        if (IsSet(SOFT_RESET_TRIM_WORKING_SETS) && SOFT_RESET_TRIM_WORKING_SETS) {
            SoftReset_UpdateStatus("🧹 Soft reset: trimming RAM working sets…")
            SoftReset_TrimAllWorkingSets()
            if (A_IsAdmin)
                SoftReset_TryPurgeStandbyList()
        }

        ; Phase 6 — Clean Windows Explorer shell refresh
        if (IsSet(SOFT_RESET_RESTART_EXPLORER) && SOFT_RESET_RESTART_EXPLORER) {
            SoftReset_UpdateStatus("🧹 Soft reset: refreshing Explorer shell…")
            SoftReset_RestartExplorer()
        }

        ; Phase 7 — Measure reclaimed RAM & prepare summary
        Sleep 300
        memAfter := SoftReset_GetMemoryStatus()
    } finally {
        try StandardLoadingBar_Hide(0)
        catch {
        }
        g_MacroWipeHeavyAppsBusy := false
    }

    msg := SoftReset_FormatSummary(closedAppCount, wslShutDown, memBefore, memAfter)
    try ShowCenteredOverlay_Utils(msg, 3500, BANNER_ACCENT_SUCCESS)
    catch {
    }
}

SoftReset_UpdateStatus(text) {
    try StandardLoadingBar_Update(text)
    catch {
    }
}

SoftReset_RunHiddenWithTimeout(cmdLine, timeoutMs := 8000) {
    pid := 0
    try Run(cmdLine, , "Hide", &pid)
    catch {
        return false
    }
    if (!pid)
        return true
    sec := Max(0.2, timeoutMs / 1000.0)
    if (!ProcessWaitClose(pid, sec)) {
        if (ProcessExist(pid)) {
            try ProcessClose(pid)
            catch {
            }
        }
        return false
    }
    return true
}

SoftReset_GetMemoryStatus() {
    buf := Buffer(64, 0)
    NumPut("UInt", 64, buf, 0)
    if !DllCall("kernel32\GlobalMemoryStatusEx", "Ptr", buf.Ptr, "Int")
        return { ok: false, loadPct: 0, totalPhys: 0, availPhys: 0 }
    return {
        ok: true,
        loadPct: NumGet(buf, 4, "UInt"),
        totalPhys: NumGet(buf, 8, "UInt64"),
        availPhys: NumGet(buf, 16, "UInt64")
    }
}

SoftReset_TeardownAutomationAndServers() {
    global g_AiCompanionCDP_VerifiedServerPid, g_AiCompanionCDP_CachedHwnd, g_AiCompanionCDP_CachedPid

    try UtilityShortcuts_ReleaseStuckModifiers()
    catch {
    }
    try DisableFocusMode()
    catch {
    }
    try AiCompanion_AbortReplyWatches()
    catch {
    }
    try StopResidentWebServers()
    catch {
    }
    try Task_StopServer()
    catch {
    }
    try AiCompanionCDP_KillStaleServer()
    catch {
    }
    g_AiCompanionCDP_VerifiedServerPid := 0
    g_AiCompanionCDP_CachedHwnd := 0
    g_AiCompanionCDP_CachedPid := 0

    try WhatsAppJump_InvalidateHwndCache()
    catch {
    }
    try Task_DashboardHwndCacheClear()
    catch {
    }
    try Palace_WebHwndCacheClear()
    catch {
    }
}

SoftReset_BuildProtectedMap() {
    global SOFT_RESET_EXTRA_PROTECTED_EXES
    protected := Map()

    coreOs := [
        "system", "registry", "idle", "memory compression", "ntoskrnl.exe",
        "smss.exe", "csrss.exe", "wininit.exe", "winlogon.exe", "services.exe",
        "lsass.exe", "lsaiso.exe", "svchost.exe", "fontdrvhost.exe", "dwm.exe",
        "sihost.exe", "taskhostw.exe", "runtimebroker.exe", "ctfmon.exe",
        "dllhost.exe", "conhost.exe", "explorer.exe", "shellexperiencehost.exe",
        "startmenuexperiencehost.exe", "searchhost.exe", "searchindexer.exe",
        "textinputhost.exe", "lockapp.exe", "applicationframehost.exe",
        "systemsettingsbroker.exe", "backgroundtaskhost.exe", "compkgsrv.exe",
        "audiodg.exe", "spoolsv.exe", "wmiprvse.exe", "unsecapp.exe",
        "dashost.exe", "msdtc.exe", "wlanext.exe", "smartscreen.exe",
        "securityhealthsystray.exe", "securityhealthservice.exe", "msmpeng.exe",
        "nissrv.exe", "mpdefendercoreservice.exe", "sgrmbroker.exe",
        "tabtip.exe", "wudfhost.exe", "aggregatorhost.exe",
        "useroobebroker.exe", "credentialuibroker.exe", "consent.exe"
    ]
    daemons := [
        "onedrive.exe", "onedrivestandaloneupdater.exe",
        "googledrivesync.exe", "googledrivefs.exe",
        "zsa.exe", "zsatray.exe", "zsatunnel.exe",
        "pangpa.exe", "pangps.exe", "vpnui.exe", "vpnagent.exe", "px.exe",
        "fortitray.exe", "ciscoanyconnect.exe",
        "csfalconservice.exe", "sentinelagent.exe", "cyberark.exe", "epm.exe",
        "logioptionsplus_agent.exe", "logioptionsplus_appbroker.exe",
        "logi_lamparray_service.exe", "lghub_agent.exe",
        "nvcontainer.exe", "nvdisplay.container.exe",
        "igfxem.exe", "igfxtray.exe",
        "rtkauduservice64.exe", "ravbg64.exe", "fmapp.exe", "bttray.exe"
    ]
    userAutomation := [
        "autohotkey.exe", "autohotkey64.exe", "autohotkey32.exe",
        "autohotkey64_uia.exe", "autohotkey32_uia.exe", "autohotkeyux.exe",
        "clipangel.exe", "clipangeldb.exe", "handy.exe", "quicklook.exe",
        "caffeine64.exe", "caffeine.exe", "hap.exe",
        "powertoys.exe", "powertoys.peek.ui.exe"
    ]

    for lst in [coreOs, daemons, userAutomation] {
        for name in lst
            protected[name] := true
    }

    try {
        SplitPath(A_AhkPath, &ahkExe)
        if (ahkExe != "")
            protected[StrLower(ahkExe)] := true
    } catch {
    }

    if (IsSet(SOFT_RESET_EXTRA_PROTECTED_EXES) && IsObject(SOFT_RESET_EXTRA_PROTECTED_EXES)) {
        for extra in SOFT_RESET_EXTRA_PROTECTED_EXES {
            cleaned := StrLower(Trim(String(extra)))
            if (cleaned != "")
                protected[cleaned] := true
        }
    }

    return protected
}

SoftReset_KnownHeavyBackgroundExes() {
    return [
        ; Browsers & WebView2
        "chrome.exe", "msedge.exe", "firefox.exe", "brave.exe",
        "opera.exe", "vivaldi.exe", "msedgewebview2.exe",
        ; IDEs & Editors
        "Cursor.exe", "Code.exe", "Antigravity IDE.exe", "Antigravity.exe",
        "devenv.exe", "idea64.exe", "pycharm64.exe", "rider64.exe",
        "webstorm64.exe", "sublime_text.exe",
        ; Comms, Office & Media
        "ms-teams.exe", "Teams.exe", "MSTeams.exe",
        "OUTLOOK.EXE", "olk.exe", "ONENOTE.EXE",
        "WINWORD.EXE", "EXCEL.EXE", "POWERPNT.EXE", "PBIDesktop.exe",
        "WhatsApp.exe", "Slack.exe", "Discord.exe", "Zoom.exe",
        "Webex.exe", "Telegram.exe", "Spotify.exe",
        ; Heavy Dev / Container / Orphaned Language-Server Runtimes
        "Docker Desktop.exe", "com.docker.backend.exe", "com.docker.build.exe",
        "dockerd.exe", "WindowsTerminal.exe",
        "node.exe", "deno.exe", "bun.exe", "java.exe", "javaw.exe",
        "dotnet.exe", "python.exe", "pythonw.exe", "py.exe",
        "clangd.exe", "rust-analyzer.exe", "gopls.exe", "esbuild.exe",
        "rg.exe", "git.exe",
        ; Win11 Consumer Hosts
        "Widgets.exe", "WidgetService.exe", "WidgetBoard.exe",
        "GameBar.exe", "GameBarFTServer.exe",
        "PhoneExperienceHost.exe", "CrossDeviceResume.exe", "Copilot.exe"
    ]
}

SoftReset_GetProcessSessionId(pid) {
    if (!pid)
        return -1
    sess := 0
    if DllCall("kernel32\ProcessIdToSessionId", "UInt", pid, "UInt*", &sess, "Int")
        return sess
    return -1
}

SoftReset_DiscoverUserTargets(protectedMap, ownPid, ownSessionId) {
    gracefulHwnds := []
    targetPids := Map()
    targetExes := Map()
    uwpHwnds := []

    ; 2A — Dynamic visible user windows
    prevDetect := A_DetectHiddenWindows
    DetectHiddenWindows(false)
    try {
        for hwnd in WinGetList() {
            title := ""
            try title := Trim(WinGetTitle("ahk_id " hwnd))
            catch {
                continue
            }
            if (title = "")
                continue

            pid := 0
            try pid := WinGetPID("ahk_id " hwnd)
            catch {
                continue
            }
            if (!pid || pid = ownPid)
                continue
            if (ownSessionId >= 0 && SoftReset_GetProcessSessionId(pid) != ownSessionId)
                continue

            exe := ""
            try exe := WinGetProcessName("ahk_id " hwnd)
            catch {
                continue
            }
            if (exe = "")
                continue
            exeLower := StrLower(exe)

            if (exeLower = "applicationframehost.exe") {
                cloaked := 0
                hr := DllCall("dwmapi\DwmGetWindowAttribute", "Ptr", hwnd, "UInt", 14,
                    "UInt*", &cloaked, "UInt", 4, "Int")
                if (hr = 0 && (cloaked & 0x1))
                    continue
                gracefulHwnds.Push(hwnd)
                uwpHwnds.Push(hwnd)
            } else if (exeLower = "explorer.exe") {
                cls := ""
                try cls := WinGetClass("ahk_id " hwnd)
                catch {
                    cls := ""
                }
                if (cls = "CabinetWClass" || cls = "ExploreWClass")
                    gracefulHwnds.Push(hwnd)
            } else if (!protectedMap.Has(exeLower)) {
                gracefulHwnds.Push(hwnd)
                targetPids[pid] := exeLower
                if (!targetExes.Has(exeLower))
                    targetExes[exeLower] := exe
            }
        }
    } finally {
        DetectHiddenWindows(prevDetect)
    }

    ; 2B — Known heavy background / tray / dev / Win11 consumer bloat processes
    for img in SoftReset_KnownHeavyBackgroundExes() {
        low := StrLower(img)
        if (protectedMap.Has(low))
            continue
        if (ProcessExist(img)) {
            if (!targetExes.Has(low))
                targetExes[low] := img
        }
    }

    return {
        gracefulHwnds: gracefulHwnds,
        targetPids: targetPids,
        targetExes: targetExes,
        uwpHwnds: uwpHwnds
    }
}

SoftReset_SnapshotSessionExePids(ownSessionId, ownPid) {
    snapshot := Map()
    maxPids := 4096
    pidsBuf := Buffer(maxPids * 4, 0)
    bytesReturned := 0
    if !DllCall("psapi\EnumProcesses", "Ptr", pidsBuf.Ptr, "UInt", pidsBuf.Size, "UInt*", &bytesReturned, "Int")
        return snapshot

    count := Min(bytesReturned // 4, maxPids)
    nameBuf := Buffer(520 * 2, 0)

    loop count {
        pid := NumGet(pidsBuf, (A_Index - 1) * 4, "UInt")
        if (pid <= 4 || pid = ownPid)
            continue

        ; PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
        hProc := DllCall("kernel32\OpenProcess", "UInt", 0x1000, "Int", 0, "UInt", pid, "Ptr")
        if (!hProc)
            continue
        try {
            charLen := 520
            if !DllCall("kernel32\QueryFullProcessImageNameW", "Ptr", hProc, "UInt", 0,
                "Ptr", nameBuf.Ptr, "UInt*", &charLen, "Int")
                continue
            fullPath := StrGet(nameBuf.Ptr, charLen, "UTF-16")
            SplitPath(fullPath, &exeName)
            if (exeName = "")
                continue
            exeLower := StrLower(exeName)
            if (!snapshot.Has(exeLower))
                snapshot[exeLower] := { inOwnSession: [], inOtherSession: false }
            sess := SoftReset_GetProcessSessionId(pid)
            if (ownSessionId < 0 || sess = ownSessionId)
                snapshot[exeLower].inOwnSession.Push(pid)
            else
                snapshot[exeLower].inOtherSession := true
        } finally {
            DllCall("kernel32\CloseHandle", "Ptr", hProc)
        }
    }
    return snapshot
}

SoftReset_RunTaskkillBatch(argsList, chunkSize := 12, timeoutMs := 8000) {
    if (argsList.Length = 0)
        return
    idx := 1
    while (idx <= argsList.Length) {
        chunkArgs := ""
        endIdx := Min(idx + chunkSize - 1, argsList.Length)
        i := idx
        while (i <= endIdx) {
            chunkArgs .= " " . argsList[i]
            i++
        }
        SoftReset_RunHiddenWithTimeout("taskkill.exe /F /T" . chunkArgs, timeoutMs)
        idx := endIdx + 1
    }
}

SoftReset_TerminateTargets(targets, protectedMap, ownPid, ownSessionId, gracefulWaitMs := 900) {
    ; Record pre-existing UWP windows & exe presence for accurate closed count
    preUwpHwnds := []
    for hwnd in targets.uwpHwnds {
        if (WinExist("ahk_id " hwnd))
            preUwpHwnds.Push(hwnd)
    }
    preSnap := SoftReset_SnapshotSessionExePids(ownSessionId, ownPid)
    preTargetExes := Map()
    for exeLower, imgName in targets.targetExes {
        if (preSnap.Has(exeLower) && preSnap[exeLower].inOwnSession.Length > 0)
            preTargetExes[exeLower] := { imgName: imgName, hadOther: preSnap[exeLower].inOtherSession,
                ownPids: preSnap[exeLower].inOwnSession }
        else if (ProcessExist(imgName))
            preTargetExes[exeLower] := { imgName: imgName, hadOther: false, ownPids: [] }
    }

    ; 3A — Graceful close (WM_CLOSE) so apps can flush state / close cleanly
    if (targets.gracefulHwnds.Length > 0) {
        SoftReset_UpdateStatus("🧹 Soft reset: closing open apps…")
        for hwnd in targets.gracefulHwnds {
            try PostMessage(0x0010, 0, 0, , "ahk_id " hwnd)
            catch {
            }
        }
        deadline := A_TickCount + Max(0, gracefulWaitMs)
        while (A_TickCount < deadline) {
            anyAlive := false
            for pid, _ in targets.targetPids {
                if (ProcessExist(pid)) {
                    anyAlive := true
                    break
                }
            }
            if (!anyAlive) {
                for hwnd in preUwpHwnds {
                    if (WinExist("ahk_id " hwnd)) {
                        anyAlive := true
                        break
                    }
                }
            }
            if (!anyAlive)
                break
            Sleep 100
        }
    }

    ; 3B — Batched force tree kill + straggler sweep
    SoftReset_UpdateStatus("🧹 Soft reset: terminating remaining processes…")
    snap := SoftReset_SnapshotSessionExePids(ownSessionId, ownPid)
    argsList := []
    coveredExes := Map()

    for exeLower, imgName in targets.targetExes {
        if (protectedMap.Has(exeLower))
            continue
        if (!ProcessExist(imgName))
            continue
        if (snap.Has(exeLower)) {
            info := snap[exeLower]
            if (info.inOtherSession) {
                coveredExes[exeLower] := true
                for pid in info.inOwnSession
                    argsList.Push("/PID " . pid)
                continue
            }
            if (info.inOwnSession.Length = 0)
                continue
        }
        coveredExes[exeLower] := true
        argsList.Push('/IM "' . imgName . '"')
    }

    for pid, exeLower in targets.targetPids {
        if (protectedMap.Has(exeLower) || coveredExes.Has(exeLower))
            continue
        if (ProcessExist(pid))
            argsList.Push("/PID " . pid)
    }

    SoftReset_RunTaskkillBatch(argsList, 12, 8000)

    ; Brief settle + straggler sweep for respawning browser/language-server children
    Sleep 200
    stragglerList := ["chrome.exe", "msedge.exe", "msedgewebview2.exe",
        "node.exe", "python.exe", "pythonw.exe", "java.exe", "javaw.exe"]
    stragglerSnap := SoftReset_SnapshotSessionExePids(ownSessionId, ownPid)
    stragglerArgs := []
    for img in stragglerList {
        low := StrLower(img)
        if (protectedMap.Has(low) || !ProcessExist(img))
            continue
        if (stragglerSnap.Has(low)) {
            info := stragglerSnap[low]
            if (info.inOtherSession) {
                for pid in info.inOwnSession
                    stragglerArgs.Push("/PID " . pid)
                continue
            }
            if (info.inOwnSession.Length = 0)
                continue
        }
        stragglerArgs.Push('/IM "' . img . '"')
    }
    SoftReset_RunTaskkillBatch(stragglerArgs, 12, 6000)

    ; Count distinct closed exes + closed UWP windows
    closedCount := 0
    for exeLower, meta in preTargetExes {
        if (meta.hadOther && meta.ownPids.Length > 0) {
            allDead := true
            for pid in meta.ownPids {
                if (ProcessExist(pid)) {
                    allDead := false
                    break
                }
            }
            if (allDead)
                closedCount++
        } else if (!ProcessExist(meta.imgName)) {
            closedCount++
        }
    }
    for hwnd in preUwpHwnds {
        if (!WinExist("ahk_id " hwnd))
            closedCount++
    }
    return closedCount
}

SoftReset_IsWslRunning() {
    for img in ["vmmem", "vmmemWSL", "wslhost.exe", "wsl.exe", "wslrelay.exe"] {
        if (ProcessExist(img))
            return true
    }
    return false
}

SoftReset_TrimAllWorkingSets() {
    maxPids := 4096
    pidsBuf := Buffer(maxPids * 4, 0)
    bytesReturned := 0
    if (DllCall("psapi\EnumProcesses", "Ptr", pidsBuf.Ptr, "UInt", pidsBuf.Size, "UInt*", &bytesReturned, "Int")) {
        count := Min(bytesReturned // 4, maxPids)
        loop count {
            pid := NumGet(pidsBuf, (A_Index - 1) * 4, "UInt")
            if (pid <= 4)
                continue
            ; PROCESS_QUERY_INFORMATION (0x0400) | PROCESS_SET_QUOTA (0x0100) = 0x0500
            hProc := DllCall("kernel32\OpenProcess", "UInt", 0x0500, "Int", 0, "UInt", pid, "Ptr")
            if (!hProc)
                continue
            try DllCall("psapi\EmptyWorkingSet", "Ptr", hProc, "Int")
            catch {
            }
            DllCall("kernel32\CloseHandle", "Ptr", hProc)
        }
    }
    try DllCall("psapi\EmptyWorkingSet", "Ptr", DllCall("kernel32\GetCurrentProcess", "Ptr"), "Int")
    catch {
    }
}

SoftReset_TryPurgeStandbyList() {
    if (!A_IsAdmin)
        return
    hToken := 0
    curProc := DllCall("kernel32\GetCurrentProcess", "Ptr")
    ; TOKEN_ADJUST_PRIVILEGES (0x0020) | TOKEN_QUERY (0x0008) = 0x0028
    if DllCall("advapi32\OpenProcessToken", "Ptr", curProc, "UInt", 0x0028, "Ptr*", &hToken, "Int") {
        try {
            luid := Buffer(8, 0)
            if DllCall("advapi32\LookupPrivilegeValueW", "Ptr", 0,
                "Str", "SeProfileSingleProcessPrivilege", "Ptr", luid.Ptr, "Int") {
                tp := Buffer(16, 0)
                NumPut("UInt", 1, tp, 0)
                NumPut("UInt64", NumGet(luid, 0, "UInt64"), tp, 4)
                NumPut("UInt", 2, tp, 12) ; SE_PRIVILEGE_ENABLED
                DllCall("advapi32\AdjustTokenPrivileges", "Ptr", hToken, "Int", 0,
                    "Ptr", tp.Ptr, "UInt", 0, "Ptr", 0, "Ptr", 0, "Int")
            }
        } finally {
            DllCall("kernel32\CloseHandle", "Ptr", hToken)
        }
    }
    ; SystemMemoryListInformation (80), MemoryPurgeStandbyList (4)
    cmdBuf := Buffer(4, 0)
    NumPut("Int", 4, cmdBuf, 0)
    try DllCall("ntdll\NtSetSystemInformation", "Int", 80, "Ptr", cmdBuf.Ptr, "UInt", 4, "Int")
    catch {
    }
}

SoftReset_RestartExplorer() {
    SoftReset_RunHiddenWithTimeout("taskkill.exe /F /IM explorer.exe", 5000)
    ; Winlogon usually auto-restarts Explorer; wait briefly before manual launch.
    loop 12 {
        if (ProcessExist("explorer.exe"))
            break
        Sleep 100
    }
    if (!ProcessExist("explorer.exe")) {
        try Run("explorer.exe")
        catch {
        }
    }
    loop 25 {
        if (WinExist("ahk_class Shell_TrayWnd"))
            break
        Sleep 100
    }
}

SoftReset_FormatMb(mb) {
    if (mb >= 1024)
        return Format("{:.1f} GB", mb / 1024.0)
    return mb . " MB"
}

SoftReset_FormatSummary(closedAppCount, wslShutDown, memBefore, memAfter) {
    msg := "✅ Soft reset done — " . closedAppCount . " app" . (closedAppCount = 1 ? "" : "s") . " closed"
    if (wslShutDown)
        msg .= ", WSL off"
    freedMb := (memBefore.ok && memAfter.ok && memAfter.availPhys > memBefore.availPhys)
        ? Round((memAfter.availPhys - memBefore.availPhys) / 1048576) : 0
    if (freedMb >= 10 && memBefore.ok && memAfter.ok)
        msg .= ", freed " . SoftReset_FormatMb(freedMb) . " RAM (" . memBefore.loadPct . "% → " . memAfter.loadPct . "%)"
    else if (memAfter.ok)
        msg .= " (RAM " . memAfter.loadPct . "%)"
    return msg
}
