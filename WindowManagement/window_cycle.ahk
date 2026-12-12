; =============================================================================
; WindowManagement module: window_cycle.ahk
; Cycle / minimize / close visible windows on a monitor (by left-to-right order)
; Extracted verbatim from WindowManagement.ahk; loaded via #include into the
; WindowManagement.ahk process, which remains the entry point / source of truth.
; =============================================================================

; =============================================================================
; Cycle through visible windows on a monitor (top-to-bottom rows, left-to-right)
; Hotkeys: Ctrl+Alt+Win+Q/W/E/R map to monitors 1-4 (left-to-right order)
; =============================================================================
CycleWindowsOnMonitor(order) {
    global g_WindowCycleIndices
    static lastCycleIdx := 0, lastCycleTick := 0, lastCycleNeedRetry := false
    idx := GetMonitorIndexByOrder(order)
    if (!idx) {
        ShowNotification_WM("Monitor " order " not available (only " MonitorGetCount() " detected).")
        return
    }

    windows := GetVisibleWindowsOnMonitor(idx)
    if (windows.Length = 0) {
        ; Empty monitor (or only excluded overlays): jump pointer to that screen instead of trapping on the old one.
        _WM_MoveCursorToMonitorWorkCenter(idx)
        return
    }

    hwndCur := 0
    try hwndCur := WinExist("A")
    catch {
        hwndCur := 0
    }
    ; Next window is the one after whatever is actually in front, when that
    ; window is on this monitor. When coming from another monitor, always start at
    ; windows[1] (top-most row, left-most window). Only advance the stored index
    ; when the immediately preceding cycle on this same monitor failed to take focus.
    activeIdx := 0
    loop windows.Length {
        if (windows[A_Index].hwnd = hwndCur) {
            activeIdx := A_Index
            break
        }
    }

    if (activeIdx)
        pos := activeIdx + 1
    else if (lastCycleNeedRetry && lastCycleIdx = idx && (A_TickCount - lastCycleTick) < 2000 && g_WindowCycleIndices.Has(
        idx))
        pos := g_WindowCycleIndices[idx] + 1
    else
        pos := 1
    if (pos > windows.Length || pos < 1)
        pos := 1

    ; Ensure we don't stay on the same window if hotkey is pressed rapidly.
    startPos := pos
    loop windows.Length {
        target := windows[pos]
        if (target.hwnd != hwndCur)  ; found the next different window
            break
        ; Otherwise advance to next and wrap
        pos++
        if (pos > windows.Length)
            pos := 1
        ; If we've come full circle, all windows are the same – just break
        if (pos = startPos)
            break
    }

    g_WindowCycleIndices.Set(idx, pos)
    lastCycleIdx := idx
    lastCycleTick := A_TickCount
    lastCycleNeedRetry := false
    target := windows[pos]

    if (DllCall("GetForegroundWindow", "ptr") != target.hwnd) {
        try WinActivate "ahk_id " target.hwnd
        catch {
            lastCycleNeedRetry := true
            ShowNotification_WM("Error: Target window not found.")
            return
        }
        ; Cross-monitor switches (!activeIdx) frequently hit Windows foreground lock; nudge after 15ms
        ; instead of stalling 50ms + 200ms before moving the cursor.
        waitSec := activeIdx ? 0.03 : 0.015
        if (DllCall("GetForegroundWindow", "ptr") != target.hwnd && !WinWaitActive("ahk_id " target.hwnd, , waitSec)) {
            Cycle_ForceForeground(target.hwnd)
            if (DllCall("GetForegroundWindow", "ptr") != target.hwnd && !WinWaitActive("ahk_id " target.hwnd, , 0.04))
                lastCycleNeedRetry := true
        }
    }

    ; Draw the square immediately. MoveMouseToCenter ignores a second call for this hwnd
    ; within 500ms, so the foreground timer does not flash again.
    MoveMouseToCenter(target.hwnd)

    ; Check focus-mode sentinel off the hotkey thread (A_ScriptDir often sits on Google Drive).
    Cycle_ScheduleFocusModeCheck(idx)
}

Cycle_ScheduleFocusModeCheck(monIdx) {
    static pendingMon := 0, timerFn := 0
    pendingMon := monIdx
    if (!timerFn)
        timerFn := () => Cycle_RunFocusModeCheck(&pendingMon)
    SetTimer(timerFn, -1)
}

Cycle_RunFocusModeCheck(&pendingMon) {
    idx := pendingMon
    if (!idx)
        return
    keepMon := Cycle_CachedKeepMonitor()
    if (keepMon && idx != keepMon)
        FocusMode_RequestDisableCrossProcess()
}

; Focus-mode sentinel lives under A_ScriptDir (often Google Drive). Repeat
; presses of the cycle hotkey reuse the last read for about one second.
Cycle_CachedKeepMonitor() {
    static lastTick := 0, lastMon := 0
    if (lastTick && (A_TickCount - lastTick) < 1000)
        return lastMon
    lastMon := FocusMode_ReadKeepMonitorFromFile()
    lastTick := A_TickCount
    return lastMon
}

; WinActivate often fails while the foreground window is on another monitor.
; Attach this thread to that window's thread for one SetForegroundWindow call.
Cycle_ForceForeground(hwnd) {
    if (!hwnd)
        return false
    fg := DllCall("GetForegroundWindow", "ptr")
    if (fg = hwnd)
        return true
    curTid := DllCall("GetCurrentThreadId", "UInt")
    fgTid := fg ? DllCall("GetWindowThreadProcessId", "ptr", fg, "ptr", 0, "UInt") : 0
    tgtTid := DllCall("GetWindowThreadProcessId", "ptr", hwnd, "ptr", 0, "UInt")
    attFg := false
    attTgt := false
    try {
        if (fgTid && fgTid != curTid) {
            DllCall("AttachThreadInput", "UInt", curTid, "UInt", fgTid, "Int", 1)
            attFg := true
        }
        if (tgtTid && tgtTid != curTid && tgtTid != fgTid) {
            DllCall("AttachThreadInput", "UInt", curTid, "UInt", tgtTid, "Int", 1)
            attTgt := true
        }
        DllCall("BringWindowToTop", "ptr", hwnd)
        DllCall("SetForegroundWindow", "ptr", hwnd)
    } catch {
    } finally {
        if (attTgt)
            DllCall("AttachThreadInput", "UInt", curTid, "UInt", tgtTid, "Int", 0)
        if (attFg)
            DllCall("AttachThreadInput", "UInt", curTid, "UInt", fgTid, "Int", 0)
    }
    return (DllCall("GetForegroundWindow", "ptr") = hwnd)
}

GetVisibleWindowsOnMonitor(mon, skipDaemon := false) {
    ; Daemon path: use O(1) cache when flags enabled (Phase 3)
    daemonFallback := ""
    if (WM_UsesAutomationDaemon() && !skipDaemon) {
        try {
            winList := WMIPC_GetVisibleWindowsByMonitor(mon)
            if (winList.Length > 0) {
                visible := []
                for w in winList {
                    h := Integer(w["hwnd"])
                    if (WM_IsExcludedIndicatorWindow(h))
                        continue
                    wl := Integer(w["left"]), wt := Integer(w["top"])
                    wr := Integer(w["right"]), wb := Integer(w["bottom"])
                    visible.Push({ hwnd: h, left: wl, top: wt, right: wr, bottom: wb,
                        cx: (wl + wr) // 2, cy: (wt + wb) // 2, z: Integer(w["z"]) })
                }
                ; Daemon uses EnumDisplayMonitors slot (mon); AHK uses MonitorGet(mon). If they diverge,
                ; every HWND can sit on a different HMONITOR than the work area center expects — fall back to legacy.
                MonitorGet mon, &dml, &dmt, &dmr, &dmb
                dcx := (dml + dmr) // 2
                dcy := (dmt + dmb) // 2
                dpoint64 := (dcy & 0xFFFFFFFF) << 32 | (dcx & 0xFFFFFFFF)
                hExpected := DllCall("MonitorFromPoint", "int64", dpoint64, "uint", 2, "ptr")
                onMonitor := []
                for v in visible {
                    try {
                        hMon := DllCall("MonitorFromWindow", "ptr", v.hwnd, "uint", 2, "ptr")
                        if (Integer(hMon) = Integer(hExpected))
                            onMonitor.Push(v)
                    } catch {
                    }
                }
                if (onMonitor.Length > 0) {
                    nSort := onMonitor.Length
                    if (nSort > 1) {
                        loop nSort - 1 {
                            i := A_Index
                            loop nSort - i {
                                j := A_Index
                                ; Center-based: frame/border asymmetries won't flip 50/50 left↔right.
                                rowDiff := onMonitor[j].cy - onMonitor[j + 1].cy
                                if (rowDiff > 40 || (Abs(rowDiff) <= 40 && onMonitor[j].cx > onMonitor[j + 1].cx)) {
                                    tmp := onMonitor[j]
                                    onMonitor[j] := onMonitor[j + 1]
                                    onMonitor[j + 1] := tmp
                                }
                            }
                        }
                    }
                    return onMonitor
                }
                daemonFallback := "daemon_hmon_mismatch"
            }
            if (daemonFallback = "")
                daemonFallback := "daemon_empty_list"
        } catch {
            daemonFallback := "daemon_exception"
        }
    }
    ; Step-1: determine target monitor handle (cached O(1) topology) ----------
    topo := WM_GetMonitorTopology()
    hTarget := topo.idxToHMon.Has(mon) ? topo.idxToHMon[mon] : 0
    if (!hTarget) {
        MonitorGet mon, &ml, &mt, &mr, &mb
        cx := (ml + mr) // 2
        cy := (mt + mb) // 2
        point64 := (cy & 0xFFFFFFFF) << 32 | (cx & 0xFFFFFFFF)
        hTarget := Integer(DllCall("MonitorFromPoint", "int64", point64, "uint", 2, "ptr"))
    }

    ; Enumerate all windows – WinGetList() returns them in top-to-bottom z-order
    hwnds := WinGetList()

    GWL_EXSTYLE := -20
    WS_EX_TOOLWINDOW := 0x00000080
    DWMWA_CLOAKED := 14
    TOL := 40  ; tolerance when deciding if two windows share a “row”
    rect := Buffer(16, 0)

    visible := []      ; windows that remain at least PARTIALLY visible

    for hwnd in hwnds {
        zIdx := hwnds.Length - A_Index  ; 0 = topmost, grows toward bottom

        try {
            ; --- Cheapest Win32 gates first (rejects >90% of HWNDs in <1µs) ---
            if (!DllCall("IsWindowVisible", "ptr", hwnd, "int") || DllCall("IsIconic", "ptr", hwnd, "int"))
                continue
            exStyle := DllCall("GetWindowLongPtr", "ptr", hwnd, "int", GWL_EXSTYLE, "ptr")
            if (exStyle & WS_EX_TOOLWINDOW)
                continue
            if !DllCall("GetWindowRect", "ptr", hwnd, "ptr", rect)
                continue
            left := NumGet(rect, 0, "int")
            top := NumGet(rect, 4, "int")
            right := NumGet(rect, 8, "int")
            bottom := NumGet(rect, 12, "int")
            if (right <= left || bottom <= top)
                continue

            ; Center-point monitor match: rejects all windows on other monitors BEFORE title/class/DWM/process queries,
            ; and prevents maximized/half-pane border bleed from misattributing to an adjacent monitor.
            wcx := (left + right) // 2
            wcy := (top + bottom) // 2
            wPoint := (wcy & 0xFFFFFFFF) << 32 | (wcx & 0xFFFFFFFF)
            hMon := Integer(DllCall("MonitorFromPoint", "int64", wPoint, "uint", 2, "ptr"))
            if (hMon != hTarget)
                continue

            cloaked := 0
            if (DllCall("dwmapi\DwmGetWindowAttribute", "ptr", hwnd, "uint", DWMWA_CLOAKED, "int*", &cloaked, "uint", 4) = 0 && cloaked != 0)
                continue
            if (DllCall("GetWindowTextLengthW", "ptr", hwnd, "int") <= 0)
                continue

            class := WinGetClass(hwnd)
            if (class = "Progman" || class = "WorkerW" || class = "Shell_TrayWnd" || class = "Shell_SecondaryTrayWnd")
                continue
            title := WinGetTitle(hwnd)
            if (title = "")
                continue
            if (WM_IsExcludedIndicatorWindow(hwnd, class, title))
                continue

            ; Skip only a window fully inside one already accepted (higher z-order).
            covered := false
            for win in visible {
                if (left >= win.left && right <= win.right
                    && top >= win.top && bottom <= win.bottom) {
                    covered := true
                    break
                }
            }
            if (covered)
                continue            ; fully inside a higher window

            ; Otherwise, accept it as visible (cx/cy for center-based spatial sort)
            visible.Push({ hwnd: hwnd, left: left, top: top, right: right,
                bottom: bottom, cx: wcx, cy: wcy, z: zIdx })
        } catch {
            continue                ; ignore windows that throw on inspection
        }
    }

    ; ──────────────────────────────────────────────────────────────
    ; Re-order by center: Y (top→bottom), then X (left→right).
    ; Centers ignore frame/border asymmetries that can flip 50/50 order.
    ; ──────────────────────────────────────────────────────────────
    n := visible.Length
    if (n > 1) {
        loop n - 1 {
            i := A_Index
            loop n - i {
                j := A_Index
                rowDiff := visible[j].cy - visible[j + 1].cy
                if (rowDiff > TOL)                         ; lower row → move down
                || (Abs(rowDiff) <= TOL                  ; same “row”
                && visible[j].cx > visible[j + 1].cx) {
                    temp := visible[j]
                    visible[j] := visible[j + 1]
                    visible[j + 1] := temp
                }
            }
        }
    }

    return visible
}

; =============================================================================
; Minimize the active window on the specified monitor
; Function: MinimizeWindowOnMonitor(order)
; =============================================================================
MinimizeWindowOnMonitor(order) {
    idx := GetMonitorIndexByOrder(order)
    if (!idx) {
        ShowNotification_WM("Monitor " order " not available (only " MonitorGetCount() " detected).")
        return
    }

    windows := GetVisibleWindowsOnMonitor(idx)
    if (windows.Length = 0) {
        ShowNotification_WM("No windows found on monitor " order)
        return
    }

    targetWindow := windows[1]
    th := targetWindow.hwnd
    fgBefore := DllCall("GetForegroundWindow", "ptr")

    try {
        if (th = fgBefore) {
            WinMinimize "ahk_id " th
        } else {
            ; Minimize without stealing focus or jumping the cursor off the user's active monitor.
            WMAutomation_SuppressCursorCentering("minimize_other_monitor", 400)
            DllCall("User32\ShowWindowAsync", "Ptr", th, "Int", 6) ; SW_MINIMIZE
            if (fgBefore && DllCall("GetForegroundWindow", "ptr") != fgBefore && DllCall("IsWindow", "ptr", fgBefore, "int"))
                Cycle_ForceForeground(fgBefore)
        }
    } catch Error as e {
        ShowNotification_WM("Failed to minimize window on monitor " order ": " e.Message)
    }
}

; =============================================================================
; Close the active window on the specified monitor
; Function: CloseWindowOnMonitor(order)
; =============================================================================
CloseWindowOnMonitor(order) {
    idx := GetMonitorIndexByOrder(order)
    if (!idx) {
        ShowNotification_WM("Monitor " order " not available (only " MonitorGetCount() " detected).")
        return
    }

    ; Close always uses legacy WinGetList enumeration so the list matches MonitorGet(idx); daemon IPC can
    ; disagree with AHK monitor numbering when focus is on other displays.
    windows := GetVisibleWindowsOnMonitor(idx, true)
    if (windows.Length = 0) {
        ShowNotification_WM("No windows found on monitor " order)
        return
    }

    ; Always close spatial [1] (Y then X sort).
    targetWindow := windows[1]

    try {
        th := targetWindow.hwnd
        ; Non-blocking async WM_CLOSE first; escalate off the hotkey thread only if still open after 60ms.
        PostMessage 0x0010, 0, 0, , "ahk_id " th
        if !WinWaitClose("ahk_id " th, , 0.06)
            SetTimer(() => _WM_CloseWindowEscalation(th), -1)
    } catch Error as e {
        ShowNotification_WM("Failed to close window on monitor " order ": " e.Message)
    }
}

_WM_CloseWindowEscalation(th) {
    if (!th || !DllCall("IsWindow", "ptr", th, "int"))
        return
    try {
        WinClose "ahk_id " th
        if !WinWaitClose("ahk_id " th, , 0.15) {
            try WinShow "ahk_id " th
            WinActivate "ahk_id " th
            if !WinWaitActive("ahk_id " th, , 0.1)
                Cycle_ForceForeground(th)
            PostMessage 0x0010, 0, 0, , "ahk_id " th
        }
    } catch {
    }
}
