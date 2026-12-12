; =============================================================================
; WindowManagement module: move_monitor.ahk
; Move window to ordered monitor and MEH Alt+Tab
; Extracted verbatim from WindowManagement.ahk; loaded via #include into the
; WindowManagement.ahk process, which remains the entry point / source of truth.
; =============================================================================

MoveWinToOrderedMonitor(order) {
    idx := GetMonitorIndexByOrder(order)
    if (idx)
        MoveWinToMonitor(idx)
    else
        ShowNotification_WM("Monitor " order " not available (only " MonitorGetCount() " detected).")
}

; Cached monitor topology (ordered left-to-right, HMONITOR <-> AHK index map).
WM_GetMonitorTopology() {
    static cache := 0
    count := 0
    try count := MonitorGetCount()
    catch
        count := 0
    now := A_TickCount
    if (IsObject(cache) && cache.count = count && (now - cache.tick) < 2000)
        return cache

    monitors := []
    idxToHMon := Map()
    hMonToIdx := Map()
    loop count {
        i := A_Index
        MonitorGet i, &l, &t, &r, &b
        cx := (l + r) // 2
        cy := (t + b) // 2
        point64 := (cy & 0xFFFFFFFF) << 32 | (cx & 0xFFFFFFFF)
        hMon := Integer(DllCall("MonitorFromPoint", "int64", point64, "uint", 2, "ptr"))
        idxToHMon[i] := hMon
        if (hMon)
            hMonToIdx[hMon] := i
        monitors.Push({ idx: i, cx: cx, cy: cy })
    }

    n := monitors.Length
    if (n > 1) {
        loop n - 1 {
            i := A_Index
            loop n - i {
                j := A_Index
                a := monitors[j]
                b := monitors[j + 1]
                if (a.cx > b.cx || (a.cx == b.cx && a.cy > b.cy)) {
                    monitors[j] := b
                    monitors[j + 1] := a
                }
            }
        }
    }

    ordered := []
    for m in monitors
        ordered.Push(m.idx)

    cache := {
        tick: now,
        count: count,
        ordered: ordered,
        idxToHMon: idxToHMon,
        hMonToIdx: hMonToIdx
    }
    return cache
}

GetMonitorIndexByOrder(order) {
    topo := WM_GetMonitorTopology()
    if (order < 1 || order > topo.ordered.Length)
        return 0
    return topo.ordered[order]
}

; Fast bounded unmaximize/unminimize without blind 80-100ms Sleep when user32 updates synchronously.
WM_FastRestoreHwnd(hwnd, maxWaitMs := 60) {
    if (!hwnd)
        return false
    state := 0
    try state := WinGetMinMax("ahk_id " hwnd)
    catch {
        return false
    }
    if (state = 0)
        return true
    DllCall("User32\ShowWindow", "Ptr", hwnd, "Int", 9) ; SW_RESTORE
    deadline := A_TickCount + maxWaitMs
    while (A_TickCount < deadline) {
        cur := 0
        try cur := WinGetMinMax("ahk_id " hwnd)
        catch {
            break
        }
        if (cur = 0)
            return true
        Sleep 5
    }
    return true
}

; =============================================================================
; Switch to Previous Window
; Hotkey: Ctrl+Alt+Shift+B (MEH+B)
; =============================================================================
^!+b:: AltTab(1)

; =============================================================================
; Switch to Second Previous Window
; Hotkey: Ctrl+Alt+Shift+C (MEH+C)
; =============================================================================
^!+c:: AltTab(2)

AltTab(count := 1) {
    if (count < 1)
        return

    ; Temporarily release Ctrl/Shift atomically via SendInput so they don't trigger Ctrl+Alt+Tab / Shift+Alt+Tab,
    ; avoiding SendEvent key delays and the trailing 250ms thread block.
    ctrlHeld := GetKeyState("Ctrl", "P")
    shiftHeld := GetKeyState("Shift", "P")

    seq := ""
    if (ctrlHeld)
        seq .= "{Ctrl Up}"
    if (shiftHeld)
        seq .= "{Shift Up}"
    seq .= "{Alt Down}" . Format("{Tab {:d}}", count) . "{Alt Up}"
    if (shiftHeld)
        seq .= "{Shift Down}"
    if (ctrlHeld)
        seq .= "{Ctrl Down}"
    SendInput(seq)
}

; ----------------------------------------------------------------------------
; Mouse click hooks (update g_LastMouseClickTick)
; ----------------------------------------------------------------------------
~*LButton::
{
    global g_LastMouseClickTick
    g_LastMouseClickTick := A_TickCount
}
~*RButton::
{
    global g_LastMouseClickTick
    g_LastMouseClickTick := A_TickCount
}
~*MButton::
{
    global g_LastMouseClickTick
    g_LastMouseClickTick := A_TickCount
}

; ----------------------------------------------------------------------------
; Set a timer that monitors active-window changes and, when they are triggered
; by keyboard activity (i.e. not immediately after a mouse click), moves the
; cursor to the centre of the newly-activated window.
; ----------------------------------------------------------------------------
MonitorActiveWindow() {
    global g_LastMouseClickTick
    static lastHwnd := 0
    hwnd := 0
    state := ""
    if (WM_UsesAutomationDaemon()) {
        try {
            state := WMIPC_GetForegroundWindowState()
            if (state.Has("hwnd"))
                hwnd := Integer(state["hwnd"])
        } catch {
        }
    }
    if (!hwnd) {
        try {
            hwnd := WinExist("A")
        } catch {
            return
        }
    }
    if (!hwnd || hwnd = lastHwnd)
        return

    lastHwnd := hwnd

    if (A_TickCount - g_LastMouseClickTick < 1000)
        return

    if (WM_IsExcludedIndicatorWindow(hwnd))
        return

    if (WMAutomation_CursorCenteringSuppressed(hwnd))
        return

    MoveMouseToCenter(hwnd)
}

MoveMouseToCenter(hwnd) {
    static lastCenterTick := 0, lastCenterHwnd := 0
    ; Avoid showing two halos for the same window in rapid succession.
    if (hwnd = lastCenterHwnd && A_TickCount - lastCenterTick < 500)
        return
    lastCenterHwnd := hwnd
    lastCenterTick := A_TickCount

    if !hwnd
        return

    rect := Buffer(16, 0)
    if !DllCall("GetWindowRect", "ptr", hwnd, "ptr", rect)
        return

    left := NumGet(rect, 0, "int")
    top := NumGet(rect, 4, "int")
    right := NumGet(rect, 8, "int")
    bottom := NumGet(rect, 12, "int")

    centerX := left + (right - left) // 2
    centerY := top + (bottom - top) // 2

    ; Move the mouse cursor to the calculated centre point
    DllCall("SetCursorPos", "int", centerX, "int", centerY)

    ; Show a flash highlight around the cursor (lightweight indicator)
    ShowCursorFlash(centerX, centerY)
}

; ---------------------------------------------------------------------------
; Shows a lightweight flashing indicator at the cursor position.
; Flashes twice (150ms on, 100ms off, 150ms on) with a large red square.
; Uses size and motion for attention capture, minimizing GPU usage.
; ---------------------------------------------------------------------------
ShowCursorFlash(cx, cy) {
    static flashGui := 0, lastCx := "", lastCy := "", lastFlashTick := 0
    static timerHide := 0, timerShow := 0, timerEnd := 0
    ; Configuration: Large red square for visibility
    static size := 250
    static alpha := 220
    static bgColor := "DF2935"

    ; Same spot within 300ms is a duplicate (hotkey + foreground timer).
    ; A new center always restarts the blink so the next cycled window is marked.
    sameSpot := (cx = lastCx && cy = lastCy)
    if (sameSpot && (A_TickCount - lastFlashTick) < 300)
        return
    lastCx := cx
    lastCy := cy
    lastFlashTick := A_TickCount

    if (timerHide)
        SetTimer(timerHide, 0)
    if (timerShow)
        SetTimer(timerShow, 0)
    if (timerEnd)
        SetTimer(timerEnd, 0)

    x := cx - (size // 2)
    y := cy - (size // 2)

    ; Reuse one always-on-top GUI. Recreate only if the previous one is gone.
    try {
        if !(flashGui && IsObject(flashGui)) {
            flashGui := Gui("+AlwaysOnTop -Caption +ToolWindow +E0x20 -DPIScale")
            flashGui.BackColor := bgColor
            flashGui.Add("Text", "x0 y0 w" size " h" size " Background" bgColor)
        }
        flashGui.Show("NA x" x " y" y " w" size " h" size)
        WinSetTransparent(alpha, flashGui.Hwnd)
    } catch {
        try {
            if (flashGui && IsObject(flashGui))
                flashGui.Destroy()
        }
        flashGui := 0
        return
    }

    ; Same blink: on, hide at 150ms, show at 250ms, hide at 400ms. GUI stays for the next move.
    timerHide := HideFlash.Bind(flashGui)
    timerShow := ShowFlash.Bind(flashGui, alpha)
    timerEnd := HideFlash.Bind(flashGui)
    SetTimer(timerHide, -150)
    SetTimer(timerShow, -250)
    SetTimer(timerEnd, -400)
}

HideFlash(gui) {
    if (gui && IsObject(gui)) {
        try gui.Hide()
    }
}

ShowFlash(gui, alpha) {
    if (gui && IsObject(gui)) {
        try {
            gui.Show("NA")
            WinSetTransparent(alpha, gui.Hwnd)
        }
    }
}

DestroyFlash(gui) {
    if (gui && IsObject(gui)) {
        try gui.Destroy()
    }
}

; Move cursor to work-area center of AHK monitor index (spatial navigation when no window to move/cycle).
_WM_MoveCursorToMonitorWorkCenter(ahkMonIdx) {
    if (ahkMonIdx < 1 || ahkMonIdx > MonitorGetCount())
        return
    MonitorGet ahkMonIdx, &l, &t, &r, &b
    cx := (l + r) // 2
    cy := (t + b) // 2
    DllCall("user32\SetCursorPos", "int", cx, "int", cy)
    ShowCursorFlash(cx, cy)
}

WM_IsDesktopOrTaskbarClass(cls) {
    return cls = "Progman" || cls = "WorkerW" || cls = "Shell_TrayWnd" || cls = "Shell_SecondaryTrayWnd"
}

; -----------------------------------------------------------------------------
; Moves the active window to the specified monitor index and maximises it.
; Re-added because it was inadvertently removed during refactor.
; -----------------------------------------------------------------------------
MoveWinToMonitor(mon) {
    ; Validate monitor index
    if (mon > MonitorGetCount() || mon < 1) {
        ShowNotification_WM("Invalid monitor index: " mon)
        return
    }

    hwnd := 0
    try {
        hwnd := WinExist("A")
    } catch {
        hwnd := 0
    }
    if !hwnd {
        _WM_MoveCursorToMonitorWorkCenter(mon)
        return
    }

    if (WM_IsExcludedIndicatorWindow(hwnd)) {
        ShowNotification_WM("Cannot move this window (indicator / overlay).")
        return
    }

    try {
        activeClass := WinGetClass(hwnd)
    } catch {
        activeClass := ""
    }
    if (WM_IsDesktopOrTaskbarClass(activeClass)) {
        _WM_MoveCursorToMonitorWorkCenter(mon)
        return
    }

    sourceMon := WM_GetHwndMonitorIndex(hwnd)
    curMinMax := 0
    try curMinMax := WinGetMinMax("ahk_id " hwnd)
    catch
        curMinMax := 0

    ; Already maximized on the requested monitor: avoid unmaximize + 100ms sleep + remaximize flash.
    if (sourceMon = mon && curMinMax = 1) {
        WM_EnsureForegroundHwnd(hwnd)
        WM_MaybeCenterMouse(hwnd, "already_on_target_monitor", true)
        return
    }

    companionHwnd := (sourceMon >= 1 && curMinMax != 1) ? WM_FindStrictSnapCompanion(hwnd, sourceMon) : 0

    ; AutoSlot: exchange whole-monitor FG layouts (full↔pair / half↔full / full↔full).
    if (sourceMon >= 1 && sourceMon != mon) {
        swapped := false
        try swapped := !!AutoSlot_TryForegroundSwap(hwnd, sourceMon, mon)
        catch
            swapped := false
        if (swapped)
            return
    }

    StandardLoadingBar_BusyAllMonitors_Begin()
    try {
        WMAutomation_SuppressCursorCentering("move_window_to_monitor", 800)

        ; Break any 50/50 snap-pair / F11-restore link before moving so
        ; AutoSlot_OnLocationChange cannot drag or affect the former partner.
        try {
            AutoSlot_PairSuppressMark(hwnd)
            AutoSlot_ClearPairMaxPending(hwnd)
            AutoSlot_UnregisterSnapPair(hwnd)
            if (companionHwnd) {
                AutoSlot_PairSuppressMark(companionHwnd)
                AutoSlot_ClearPairMaxPending(companionHwnd)
                AutoSlot_UnregisterSnapPair(companionHwnd)
            }
        } catch {
        }

        ; Obtain monitor work area
        MonitorGetWorkArea mon, &left, &top, &right, &bottom

        ; Ensure window can be moved across monitors without a blind 100ms Sleep.
        if (curMinMax != 0)
            WM_FastRestoreHwnd(hwnd, 60)

        width := right - left
        height := bottom - top

        ; First try the native WinMove (AHK v2: WinMove(X, Y, W, H, WinTitle))
        ok := false
        try {
            WinMove(left, top, width, height, hwnd)
            ok := true
        } catch {
            ok := false
        }

        ; Fallback to MoveWindow API if WinMove fails
        if !ok {
            DllCall("MoveWindow", "ptr", hwnd, "int", left, "int", top, "int", width, "int", height, "int", true)
        }

        ; Finally maximise so Windows treats it as maximised on that monitor
        WinMaximize hwnd

        try AutoSlot_RememberHwndMon(hwnd)
        catch {
        }

        ; Heal source companion and ensure moved window is foreground + cursor centered.
        WM_AfterLeavingMonitor(hwnd, sourceMon, companionHwnd, mon, -1)
    } finally {
        StandardLoadingBar_BusyAllMonitors_End()
    }
}
