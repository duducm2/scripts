; =============================================================================
; Utils module: focus_mode.ahk
; Focus mode multi-monitor blackout + Main Repos status (#!+Y tap-dance)
; Extracted from Utils.ahk; loaded via #include into the Utils.ahk orchestrator.
; =============================================================================

; =============================================================================
; Focus Mode (multi-monitor blackout)
; Hotkey: Win+Alt+Shift+Y
;   1× = Focus Mode toggle
;   2× = Main Repos window (scripts + notes dirty files; push via [G]/[P])
; Pattern mirrors WindowManagement\audio_bt_menu.ahk #!+9 / Utils\finance_hotkey_d.ahk.
; =============================================================================

global g_FocusModeOn := false
global g_FocusModeActiveMonitor := 0
global g_FocusModeOverlays := []  ; active (visible) GUI overlays
global g_FocusModeOverlayPool := []  ; reusable hidden/shown GUI overlays to avoid CreateWindowEx/Destroy churn
global g_FocusModeTrackedWindow := 0  ; window handle that was active when focus mode was enabled
global g_FocusModeAnchorHwnd := 0  ; window that may relocate blackout when it moves to another monitor
global g_FocusModeMonitorTimer := false  ; timer for monitoring window focus changes
global g_FocusModeKeepMonitorFile := A_ScriptDir "\.cursor\focus_mode_keep_monitor"
global g_FocusModeDisableRequestFile := A_ScriptDir "\.cursor\focus_mode_disable_request"
global g_FocusModeStateSyncTimer := 0
global g_FocusModeCursorDirReady := false

FocusMode_EnsureState() {
    global g_FocusModeOn, g_FocusModeActiveMonitor, g_FocusModeOverlays, g_FocusModeOverlayPool
    global g_FocusModeTrackedWindow, g_FocusModeAnchorHwnd, g_FocusModeMonitorTimer
    global g_FocusModeKeepMonitorFile, g_FocusModeDisableRequestFile
    global g_FocusModeStateSyncTimer, g_FocusModeCursorDirReady

    if !IsSet(g_FocusModeOn)
        g_FocusModeOn := false
    if !IsSet(g_FocusModeActiveMonitor)
        g_FocusModeActiveMonitor := 0
    if !IsSet(g_FocusModeOverlays) || !IsObject(g_FocusModeOverlays)
        g_FocusModeOverlays := []
    if !IsSet(g_FocusModeOverlayPool) || !IsObject(g_FocusModeOverlayPool)
        g_FocusModeOverlayPool := []
    if !IsSet(g_FocusModeTrackedWindow)
        g_FocusModeTrackedWindow := 0
    if !IsSet(g_FocusModeAnchorHwnd)
        g_FocusModeAnchorHwnd := 0
    if !IsSet(g_FocusModeMonitorTimer)
        g_FocusModeMonitorTimer := false
    if !IsSet(g_FocusModeKeepMonitorFile)
        g_FocusModeKeepMonitorFile := A_ScriptDir "\.cursor\focus_mode_keep_monitor"
    if !IsSet(g_FocusModeDisableRequestFile)
        g_FocusModeDisableRequestFile := A_ScriptDir "\.cursor\focus_mode_disable_request"
    if !IsSet(g_FocusModeStateSyncTimer)
        g_FocusModeStateSyncTimer := 0
    if !IsSet(g_FocusModeCursorDirReady)
        g_FocusModeCursorDirReady := false
}

FocusMode_EnsureCursorDir() {
    global g_FocusModeCursorDirReady
    if (IsSet(g_FocusModeCursorDirReady) && g_FocusModeCursorDirReady)
        return
    cursorDir := A_ScriptDir "\.cursor"
    if !DirExist(cursorDir)
        DirCreate(cursorDir)
    g_FocusModeCursorDirReady := true
}

FocusMode_WriteKeepMonitorState(mon) {
    global g_FocusModeKeepMonitorFile
    FocusMode_EnsureState()
    if (!mon)
        return
    try {
        FocusMode_EnsureCursorDir()
        f := FileOpen(g_FocusModeKeepMonitorFile, "w", "UTF-8-RAW")
        if (f) {
            f.Write(String(mon))
            f.Close()
        }
    } catch {
    }
}

FocusMode_ClearKeepMonitorState() {
    global g_FocusModeKeepMonitorFile, g_FocusModeDisableRequestFile
    FocusMode_EnsureState()
    try {
        if FileExist(g_FocusModeKeepMonitorFile)
            FileDelete(g_FocusModeKeepMonitorFile)
    } catch {
    }
    try {
        if FileExist(g_FocusModeDisableRequestFile)
            FileDelete(g_FocusModeDisableRequestFile)
    } catch {
    }
}

; Coalesce sentinel disk writes/deletes off the UI critical path (A_ScriptDir often sits on Google Drive).
FocusMode_FlushStateToDisk() {
    global g_FocusModeOn, g_FocusModeActiveMonitor, g_FocusModeStateSyncTimer
    FocusMode_EnsureState()
    g_FocusModeStateSyncTimer := 0
    if (g_FocusModeOn && g_FocusModeActiveMonitor > 0)
        FocusMode_WriteKeepMonitorState(g_FocusModeActiveMonitor)
    else
        FocusMode_ClearKeepMonitorState()
}

FocusMode_ScheduleStateSync() {
    global g_FocusModeStateSyncTimer
    FocusMode_EnsureState()
    if (g_FocusModeStateSyncTimer)
        SetTimer(g_FocusModeStateSyncTimer, 0)
    g_FocusModeStateSyncTimer := FocusMode_FlushStateToDisk
    SetTimer(g_FocusModeStateSyncTimer, -10)
}

FocusMode_ReadKeepMonitorFromFile() {
    global g_FocusModeKeepMonitorFile
    FocusMode_EnsureState()
    try {
        if !FileExist(g_FocusModeKeepMonitorFile)
            return 0
        t := Trim(FileRead(g_FocusModeKeepMonitorFile, "UTF-8"))
        if (t != "" && t is Integer)
            return Integer(t)
    } catch {
    }
    return 0
}

FocusMode_RequestDisableCrossProcess() {
    global g_FocusModeDisableRequestFile
    FocusMode_EnsureState()
    try {
        FocusMode_EnsureCursorDir()
        if !FileExist(g_FocusModeDisableRequestFile) {
            f := FileOpen(g_FocusModeDisableRequestFile, "w", "UTF-8-RAW")
            if (f)
                f.Close()
        }
    } catch {
    }
}

FocusMode_CheckCrossProcessRequests() {
    global g_FocusModeDisableRequestFile
    FocusMode_EnsureState()
    try {
        if !FileExist(g_FocusModeDisableRequestFile)
            return false
        FileDelete(g_FocusModeDisableRequestFile)
    } catch {
        return false
    }
    DisableFocusMode()
    return true
}

GetActiveMonitorIndex(hwnd := 0) {
    if (!hwnd)
        hwnd := WinExist("A")
    if (!hwnd) {
        return 0
    }

    rect := Buffer(16, 0)
    if (!DllCall("GetWindowRect", "ptr", hwnd, "ptr", rect)) {
        return 0
    }

    left := NumGet(rect, 0, "int")
    top := NumGet(rect, 4, "int")
    right := NumGet(rect, 8, "int")
    bottom := NumGet(rect, 12, "int")

    centerX := left + (right - left) // 2
    centerY := top + (bottom - top) // 2

    monitorCount := MonitorGetCount()
    loop monitorCount {
        MonitorGet(A_Index, &ml, &mt, &mr, &mb)
        if (centerX >= ml && centerX <= mr && centerY >= mt && centerY <= mb) {
            return A_Index
        }
    }

    return 0
}

FocusMode_IsOverlayLive(overlay) {
    if (!IsObject(overlay))
        return false
    try {
        hwnd := overlay.Hwnd
        return hwnd && DllCall("IsWindow", "ptr", hwnd, "int") && DllCall("IsWindowVisible", "ptr", hwnd, "int")
    } catch {
        return false
    }
}

FocusMode_CreateOverlayGui() {
    overlay := Gui("+AlwaysOnTop -Caption +ToolWindow +E0x20") ; WS_EX_TRANSPARENT => click-through
    overlay.Opt("-DPIScale")
    overlay.BackColor := "000000"
    return overlay
}

FocusMode_AcquireOverlayGui(slotIdx) {
    global g_FocusModeOverlayPool
    FocusMode_EnsureState()

    while (g_FocusModeOverlayPool.Length < slotIdx)
        g_FocusModeOverlayPool.Push(FocusMode_CreateOverlayGui())

    overlay := g_FocusModeOverlayPool[slotIdx]
    valid := false
    if (IsObject(overlay)) {
        try valid := overlay.Hwnd && DllCall("IsWindow", "ptr", overlay.Hwnd, "int")
        catch {
            valid := false
        }
    }
    if (!valid) {
        overlay := FocusMode_CreateOverlayGui()
        g_FocusModeOverlayPool[slotIdx] := overlay
    }
    return overlay
}

FocusMode_PrewarmOverlayPool() {
    FocusMode_EnsureState()
    try {
        needed := MonitorGetCount() - 1
        if (needed > 0)
            FocusMode_AcquireOverlayGui(needed)
    } catch {
    }
}

FocusMode_HideOverlays() {
    global g_FocusModeOverlays, g_FocusModeOverlayPool
    FocusMode_EnsureState()

    for overlay in g_FocusModeOverlays {
        try {
            if (IsObject(overlay) && overlay.Hwnd && DllCall("IsWindow", "ptr", overlay.Hwnd, "int"))
                overlay.Hide()
        } catch {
        }
    }
    for overlay in g_FocusModeOverlayPool {
        try {
            if (IsObject(overlay) && overlay.Hwnd && DllCall("IsWindowVisible", "ptr", overlay.Hwnd, "int"))
                overlay.Hide()
        } catch {
        }
    }
    g_FocusModeOverlays := []
}

FocusMode_DestroyOverlays() {
    global g_FocusModeOverlays, g_FocusModeOverlayPool
    FocusMode_EnsureState()

    for overlay in g_FocusModeOverlays {
        try {
            if (IsObject(overlay) && overlay.Hwnd)
                overlay.Destroy()
        } catch {
        }
    }
    for overlay in g_FocusModeOverlayPool {
        try {
            if (IsObject(overlay) && overlay.Hwnd)
                overlay.Destroy()
        } catch {
        }
    }
    g_FocusModeOverlays := []
    g_FocusModeOverlayPool := []
}

FocusMode_BuildOverlays(keepMonitorIndex) {
    global g_FocusModeOverlays, g_FocusModeOverlayPool
    FocusMode_EnsureState()

    if (!keepMonitorIndex)
        return

    activeOverlays := []
    slotIdx := 0
    monitorCount := MonitorGetCount()
    loop monitorCount {
        i := A_Index
        if (i = keepMonitorIndex)
            continue

        MonitorGet(i, &l, &t, &r, &b)
        w := r - l
        h := b - t
        if (w <= 0 || h <= 0)
            continue

        slotIdx += 1
        overlay := FocusMode_AcquireOverlayGui(slotIdx)
        overlay.Show("NA x" l " y" t " w" w " h" h)
        ; Re-assert HWND_TOPMOST (-1) without activation (SWP_NOSIZE|SWP_NOMOVE|SWP_NOACTIVATE = 0x0013).
        DllCall("SetWindowPos", "ptr", overlay.Hwnd, "ptr", -1, "int", 0, "int", 0, "int", 0, "int", 0, "uint", 0x0013)
        activeOverlays.Push(overlay)
    }

    ; Hide any surplus pooled overlays if monitor count shrank since last build.
    idx := slotIdx + 1
    while (idx <= g_FocusModeOverlayPool.Length) {
        extra := g_FocusModeOverlayPool[idx]
        try {
            if (IsObject(extra) && extra.Hwnd && DllCall("IsWindowVisible", "ptr", extra.Hwnd, "int"))
                extra.Hide()
        } catch {
        }
        idx += 1
    }

    g_FocusModeOverlays := activeOverlays
}

FocusMode_SetKeepMonitor(keepMonitorIndex) {
    global g_FocusModeOn, g_FocusModeActiveMonitor, g_FocusModeOverlays, g_FocusModeTrackedWindow
    FocusMode_EnsureState()

    if (!g_FocusModeOn || !keepMonitorIndex)
        return
    try {
        if (keepMonitorIndex < 1 || keepMonitorIndex > MonitorGetCount())
            return
    } catch {
        return
    }

    if (g_FocusModeActiveMonitor = keepMonitorIndex) {
        hasLiveOverlay := false
        for overlay in g_FocusModeOverlays {
            if (FocusMode_IsOverlayLive(overlay)) {
                hasLiveOverlay := true
                break
            }
        }
        if (hasLiveOverlay)
            return
    }

    g_FocusModeActiveMonitor := keepMonitorIndex
    FocusMode_BuildOverlays(keepMonitorIndex)
    g_FocusModeTrackedWindow := WinExist("A")
    FocusMode_ScheduleStateSync()
}

EnableFocusMode(keepMonitorIndex := 0) {
    global g_FocusModeOn, g_FocusModeActiveMonitor, g_FocusModeOverlays, g_FocusModeTrackedWindow,
        g_FocusModeAnchorHwnd
    FocusMode_EnsureState()

    hasOverlayRefs := g_FocusModeOverlays.Length > 0
    hasLiveOverlay := false
    if (hasOverlayRefs) {
        for overlay in g_FocusModeOverlays {
            if (FocusMode_IsOverlayLive(overlay)) {
                hasLiveOverlay := true
                break
            }
        }
    }

    if (g_FocusModeOn || hasOverlayRefs) {
        if (hasOverlayRefs && !g_FocusModeOn) {
            DisableFocusMode()
        } else if (g_FocusModeOn && hasLiveOverlay) {
            return
        } else if (g_FocusModeOn && hasOverlayRefs && !hasLiveOverlay) {
            DisableFocusMode()
        }
        ; g_FocusModeOn && !hasOverlayRefs: inconsistent — fall through and recreate overlays
    }

    fgHwnd := WinExist("A")
    activeMon := keepMonitorIndex
    if (!activeMon)
        activeMon := GetActiveMonitorIndex(fgHwnd)
    if (!activeMon) {
        return
    }

    ; Paint blackout overlays FIRST before starting timers or syncing disk sentinel.
    FocusMode_BuildOverlays(activeMon)
    g_FocusModeActiveMonitor := activeMon
    g_FocusModeTrackedWindow := fgHwnd
    g_FocusModeAnchorHwnd := fgHwnd
    g_FocusModeOn := true
    StartFocusModeWindowMonitor()
    FocusMode_ScheduleStateSync()
}

DisableFocusMode() {
    global g_FocusModeOn, g_FocusModeActiveMonitor, g_FocusModeOverlays, g_FocusModeTrackedWindow,
        g_FocusModeMonitorTimer, g_FocusModeAnchorHwnd
    FocusMode_EnsureState()

    ; Hide overlays FIRST so monitors un-blackout immediately.
    FocusMode_HideOverlays()

    g_FocusModeActiveMonitor := 0
    g_FocusModeTrackedWindow := 0
    g_FocusModeAnchorHwnd := 0
    g_FocusModeOn := false

    ; Stop monitoring window focus changes and schedule background sentinel cleanup.
    StopFocusModeWindowMonitor()
    StopPdfFocusMonitor()
    FocusMode_ScheduleStateSync()
}

ToggleFocusMode() {
    global g_FocusModeOn, g_FocusModeOverlays, g_FocusModeTrackedWindow
    FocusMode_EnsureState()

    ; Treat non-empty overlay array as active even if visibility checks fail on edge setups,
    ; so #!+Y always tears down focus-mode state instead of calling EnableFocusMode() by mistake.
    hasOverlayRefs := g_FocusModeOverlays.Length > 0
    actualState := g_FocusModeOn || hasOverlayRefs

    if (actualState) {
        DisableFocusMode()
    } else {
        EnableFocusMode()
        try {
            if (MonitorGetCount() > 1) {
                hwnd := g_FocusModeTrackedWindow ? g_FocusModeTrackedWindow : WinExist("A")
                if (hwnd)
                    StartPdfFocusMonitor(hwnd, "Immediate")
            }
        } catch {
        }
    }
}

; Keep tracked HWND in sync while foreground stays on the keep-clear monitor.
FocusModeWindowMonitor(*) {
    global g_FocusModeOn, g_FocusModeActiveMonitor, g_FocusModeTrackedWindow

    if (!g_FocusModeOn)
        return

    fg := WinExist("A")
    if (!fg)
        return

    fgMon := GetActiveMonitorIndex(fg)
    if (fgMon && g_FocusModeActiveMonitor && fgMon = g_FocusModeActiveMonitor)
        g_FocusModeTrackedWindow := fg
}

; Start monitoring window focus changes
StartFocusModeWindowMonitor() {
    global g_FocusModeMonitorTimer

    ; Stop any existing timer first
    StopFocusModeWindowMonitor()

    ; Start timer to check window focus every 200ms
    g_FocusModeMonitorTimer := FocusModeWindowMonitor
    SetTimer(g_FocusModeMonitorTimer, 200)
}

; Stop monitoring window focus changes
StopFocusModeWindowMonitor() {
    global g_FocusModeMonitorTimer

    ; First-call safety: global may be unset
    if (!IsSet(g_FocusModeMonitorTimer))
        g_FocusModeMonitorTimer := false

    if (g_FocusModeMonitorTimer) {
        try {
            SetTimer(g_FocusModeMonitorTimer, 0)  ; Disable timer
        } catch {
            ; Ignore errors
        }
        g_FocusModeMonitorTimer := false
    }
}

; Pre-warm overlay GUI pool shortly after startup in the hotkey owner process (Shift keys.ahk / standalone Utils.ahk)
; so even the very first blackout skips CreateWindowEx latency.
FocusMode_OnExternalFocusHwnd(wParam, lParam, msg, hwnd) {
    SetTimer(() => FocusMode_ApplyExternalFocusHwnd(wParam), -1)
    return 1
}

FocusMode_ApplyExternalFocusHwnd(targetHwnd := 0) {
    global g_FocusModeOn, g_FocusModeOverlays, g_FocusModeTrackedWindow, g_FocusModeAnchorHwnd
    FocusMode_EnsureState()

    local fg := targetHwnd ? targetHwnd : WinExist("A")
    local monIdx := GetActiveMonitorIndex(fg)
    if (!monIdx)
        monIdx := GetActiveMonitorIndex(WinExist("A"))
    if (!monIdx)
        return

    local isOn := g_FocusModeOn || (g_FocusModeOverlays.Length > 0)
    if (isOn)
        FocusMode_SetKeepMonitor(monIdx)
    else
        EnableFocusMode(monIdx)

    if (fg) {
        g_FocusModeTrackedWindow := fg
        g_FocusModeAnchorHwnd := fg
    }
    try {
        if (MonitorGetCount() > 1 && fg)
            StartPdfFocusMonitor(fg, "Immediate")
    } catch {
    }
}

if (A_ScriptName = "Shift keys.ahk" || A_ScriptName = "Utils.ahk") {
    SetTimer(FocusMode_PrewarmOverlayPool, -100)
    OnMessage(0x8020, FocusMode_OnExternalFocusHwnd)
}

global FOCUS_Y_HOLD_MS := 700
global g_FocusY_DoubleTapArmed := false
global g_FocusY_LastPressTick := 0
global g_FocusY_DoubleTapTimer := 0
global g_FocusY_LastHoldReleaseTick := 0
global g_FocusY_PreTapSnapshot := ""

FocusY_EnsureState() {
    global FOCUS_Y_HOLD_MS
    global g_FocusY_DoubleTapArmed, g_FocusY_LastPressTick, g_FocusY_DoubleTapTimer
    global g_FocusY_LastHoldReleaseTick, g_FocusY_PreTapSnapshot

    if !IsSet(FOCUS_Y_HOLD_MS)
        FOCUS_Y_HOLD_MS := 700
    if !IsSet(g_FocusY_DoubleTapArmed)
        g_FocusY_DoubleTapArmed := false
    if !IsSet(g_FocusY_LastPressTick)
        g_FocusY_LastPressTick := 0
    if !IsSet(g_FocusY_DoubleTapTimer)
        g_FocusY_DoubleTapTimer := 0
    if !IsSet(g_FocusY_LastHoldReleaseTick)
        g_FocusY_LastHoldReleaseTick := 0
    if !IsSet(g_FocusY_PreTapSnapshot)
        g_FocusY_PreTapSnapshot := ""
}

FocusY_CaptureSnapshot() {
    global g_FocusModeOn, g_FocusModeOverlays, g_FocusModeActiveMonitor
    global g_FocusModeTrackedWindow, g_FocusModeAnchorHwnd
    global g_PdfFocusMonitorTimer, g_PdfFocusTrackedHwnd, g_PdfFocusLossMode
    FocusMode_EnsureState()

    wasOn := g_FocusModeOn || (g_FocusModeOverlays.Length > 0)
    pdfActive := IsSet(g_PdfFocusMonitorTimer) && g_PdfFocusMonitorTimer ? true : false
    pdfTracked := IsSet(g_PdfFocusTrackedHwnd) ? g_PdfFocusTrackedHwnd : 0
    pdfMode := IsSet(g_PdfFocusLossMode) ? g_PdfFocusLossMode : "Immediate"

    return {
        wasOn: wasOn,
        keepMon: g_FocusModeActiveMonitor,
        trackedHwnd: g_FocusModeTrackedWindow,
        anchorHwnd: g_FocusModeAnchorHwnd,
        pdfActive: pdfActive,
        pdfTrackedHwnd: pdfTracked,
        pdfLossMode: pdfMode
    }
}

FocusY_RestoreSnapshot(snap) {
    global g_FocusModeTrackedWindow, g_FocusModeAnchorHwnd
    if !IsObject(snap)
        return

    if (!snap.wasOn) {
        DisableFocusMode()
        return
    }

    if (snap.keepMon)
        EnableFocusMode(snap.keepMon)
    else
        EnableFocusMode()

    if (snap.trackedHwnd)
        g_FocusModeTrackedWindow := snap.trackedHwnd
    if (snap.anchorHwnd)
        g_FocusModeAnchorHwnd := snap.anchorHwnd

    if (snap.pdfActive) {
        try {
            if (MonitorGetCount() > 1) {
                hwnd := snap.anchorHwnd ? snap.anchorHwnd : (snap.pdfTrackedHwnd ? snap.pdfTrackedHwnd : WinExist("A"))
                if (hwnd)
                    StartPdfFocusMonitor(hwnd, snap.pdfLossMode)
            }
        } catch {
        }
    }
}

class FocusY_DoubleTapTimerObj {
    static OnSingleTapTimeout() {
        global g_FocusY_DoubleTapArmed, g_FocusY_DoubleTapTimer, g_FocusY_PreTapSnapshot
        FocusY_EnsureState()
        if (!g_FocusY_DoubleTapArmed)
            return
        ; Single-tap action already executed optimistically on key-down for zero blackout delay.
        g_FocusY_DoubleTapArmed := false
        g_FocusY_DoubleTapTimer := 0
        g_FocusY_PreTapSnapshot := ""
    }
}

FocusY_DisarmDoubleTap() {
    global g_FocusY_DoubleTapArmed, g_FocusY_DoubleTapTimer
    global g_FocusY_LastPressTick, g_FocusY_PreTapSnapshot
    FocusY_EnsureState()
    g_FocusY_DoubleTapArmed := false
    g_FocusY_LastPressTick := 0
    g_FocusY_PreTapSnapshot := ""
    if (g_FocusY_DoubleTapTimer) {
        SetTimer(g_FocusY_DoubleTapTimer, 0)
        g_FocusY_DoubleTapTimer := 0
    }
}

#!+Y:: {
    global FOCUS_Y_HOLD_MS
    global g_FocusY_DoubleTapArmed, g_FocusY_LastPressTick, g_FocusY_DoubleTapTimer
    global g_FocusY_LastHoldReleaseTick, g_FocusY_PreTapSnapshot
    FocusY_EnsureState()

    ; Drop queued auto-repeat ghosts right after a hold release without blocking fast taps
    ; or ZMK tap-dance chords where Y is already up on key-down entry.
    if (g_FocusY_LastHoldReleaseTick > 0 && (A_TickCount - g_FocusY_LastHoldReleaseTick) < 80)
        return

    thresholdMs := 400
    try thresholdMs := AI_QD_DOUBLE_TAP_MS
    catch {
        thresholdMs := 400
    }

    pressTime := A_TickCount
    elapsed := (g_FocusY_LastPressTick > 0) ? (pressTime - g_FocusY_LastPressTick) : 9999
    isSecondTap := g_FocusY_DoubleTapArmed && elapsed >= 0 && elapsed < thresholdMs

    if (isSecondTap) {
        preSnap := g_FocusY_PreTapSnapshot
        FocusY_DisarmDoubleTap()
        FocusY_RestoreSnapshot(preSnap)
        SetTimer((*) => Utility_GitStatusShow(), -1)
        if GetKeyState("y", "P") {
            KeyWait "y"
            if ((A_TickCount - pressTime) >= FOCUS_Y_HOLD_MS)
                g_FocusY_LastHoldReleaseTick := A_TickCount
        }
        return
    }

    ; Optimistic 1× toggle on key-down: black out / restore immediately (0 ms tap-dance wait).
    ; If a 2nd tap arrives within thresholdMs (or key is held >= FOCUS_Y_HOLD_MS), we revert to preSnap.
    g_FocusY_PreTapSnapshot := FocusY_CaptureSnapshot()
    ToggleFocusMode()

    if (g_FocusY_DoubleTapTimer) {
        SetTimer(g_FocusY_DoubleTapTimer, 0)
        g_FocusY_DoubleTapTimer := 0
    }
    g_FocusY_LastPressTick := pressTime
    g_FocusY_DoubleTapArmed := true
    g_FocusY_DoubleTapTimer := ObjBindMethod(FocusY_DoubleTapTimerObj, "OnSingleTapTimeout")
    SetTimer(g_FocusY_DoubleTapTimer, -thresholdMs)

    if GetKeyState("y", "P") {
        KeyWait "y", "T" . (FOCUS_Y_HOLD_MS / 1000)
        if ((A_TickCount - pressTime) >= FOCUS_Y_HOLD_MS) {
            ; No hold action today — revert optimistic toggle and stay until release so repeats cannot re-arm.
            preSnap := g_FocusY_PreTapSnapshot
            FocusY_DisarmDoubleTap()
            FocusY_RestoreSnapshot(preSnap)
            KeyWait "y"
            g_FocusY_LastHoldReleaseTick := A_TickCount
            return
        }
        ; Refresh double-tap window from physical release so a slightly slower 1st tap still catches 2×.
        if (g_FocusY_DoubleTapArmed) {
            g_FocusY_LastPressTick := A_TickCount
            SetTimer(g_FocusY_DoubleTapTimer, -thresholdMs)
        }
    }
}
