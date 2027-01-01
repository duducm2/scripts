; AutoHotkey Mouse Navigation Tool - Mousemaster.ahk (AutoHotkey v2)
; Multi-monitor foreground & popup UIA hint overlay with atomic DWM reveal, monitor-anchored prefix-free 2/3-letter codes,
; single-key modifier action modes, and zero-leak kernel-event Escape suppression.
#Requires AutoHotkey v2.0
#SingleInstance Force
#Warn

ListLines(false)
SetWinDelay(-1)
SetControlDelay(-1)
A_MenuMaskKey := "vkE8"
CoordMode("ToolTip", "Screen")

; Enable Per-Monitor DPI Awareness v2 on the main thread before UIA / overlay init so
; MonitorGet, GetWindowRect/DWM bounds, UIA BoundingRectangle, Gui(-DPIScale), and SetCursorPos
; all operate in exact 1:1 physical screen pixels across mixed-DPI monitors (100% / 125% / 150%).
MM_SetPerMonitorDpi()

; Incluindo a biblioteca UIA-v2 que você já possui instalada
#Include %A_ScriptDir%\vendor\UIA-v2\Lib\UIA.ahk
#Include %A_ScriptDir%\vendor\UIA-v2\Lib\UIA_Browser.ahk

MM_SetPerMonitorDpi()

; ==============================================================================
; Phase 1: Activation and Initialization
; ==============================================================================

global MousemasterActive := false
global MousemasterOverlayGui := ""       ; Primary overlay reference (kept for backwards compatibility)
global MM_MonitorOverlays := []          ; Per-monitor overlay pool
global MM_OverlayHwndMap := Map()        ; Fast O(1) self-exclusion lookup for overlay HWNDs
global MousemasterElements := []
global MM_ExactHintMap := Map()          ; O(1) hint -> element lookup
global MM_ValidPrefixMap := Map()        ; O(1) prefix -> true lookup
global UserInputBuffer := ""
global MM_InputHook := ""
global ActiveWinID := ""

; Fully disjoint monitor-anchored prefix-free code tables (zero cross-monitor coupling):
;   - 24 starting letters (A..X) * 26 = 624 two-letter hints (AA..XZ), 156 per monitor M1..M4:
;       Monitor 1: AA..FZ (156) | Monitor 2: GA..LZ (156) | Monitor 3: MA..RZ (156) | Monitor 4: SA..XZ (156)
;   -  2 starting letters (Y..Z) * 676 = 1,352 three-letter hints (YAA..ZZZ), also partitioned per monitor:
;       Monitor 1: YAA..YHZ (208) | Monitor 2: YIA..YPZ (208) | Monitor 3: YQA..YXZ (208) | Monitor 4: YYA..ZFZ (208)
;       Monitors >= 5: ZGA..ZZZ (520)
;   Every monitor's 2-letter and 3-letter slots are 100% fixed and independent of all other monitors!
global MM_TwoLetterPrefixes := "ABCDEFGHIJKLMNOPQRSTUVWX"
global MM_ThreeLetterPrefixes := "YZ"
global MM_Alphabet := "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
global MM_BankSizePerMonitor := 156          ; 6 prefixes * 26 two-letter codes per monitor
global MM_ThreeBankSizePerMonitor := 208     ; 8 prefixes * 26 three-letter overflow codes per monitor
global Mousemaster_MaxHints := 1520          ; Global cap across all visible windows on 4 monitors
global Mousemaster_MaxHintsPerWin := 300     ; Per-window cap so one huge DOM never starves other monitors
global Mousemaster_MaxControlsPerMon := 364  ; 156 (2-letter) + 208 (3-letter) fixed badge slots per monitor
global Mousemaster_TimeoutSec := 4           ; Expiration timeout in seconds
global Mousemaster_CascadeDelayMs := 1000    ; Delay before re-triggering after click
global Mousemaster_PageWheelNotches := 4     ; 4 * WHEEL_DELTA (120) notches ~= 1 viewport page with WheelScrollLines=6

global MM_CascadePending := false
global MM_CancelRequested := false
global MM_EscapeBound := false
global MM_EscPollPrev := false
global MM_EscSwallowActive := false
global MM_EscSwallowReleaseTick := 0
global MM_EscSwallowDeadline := 0
global MM_SessionEventName := "Local\EDU_Mousemaster_SessionOpen"
global MM_SessionEventHandle := DllCall("kernel32\CreateEventW", "ptr", 0, "int", 1, "int", 0, "wstr", MM_SessionEventName, "ptr")
global MM_SentinelOpenFile := A_ScriptDir "\.cursor\mm_session_open"
global MM_SentinelCloseReqFile := A_ScriptDir "\.cursor\mm_session_close_request"

; Pre-warmed UIA condition/cache, static prefix-free hint tables, topology cache, and cascade delta cache
global MM_UIA_Condition := ""
global MM_UIA_CacheRequest := ""
global MM_TwoLetterTable := []
global MM_ThreeLetterTable := []
global MM_HintTable := []
global MM_ActivateTimerFn := 0
global MM_ColdMonitorTimerFn := 0
global MM_PendingColdMonitors := []
global MM_ColdTargetsByMon := Map()
global MM_SessionGen := 0
global MM_TimeoutPaused := false
global MM_ActiveActionMode := "click"
global MM_CapsPhysDown := false
global MM_ShiftPhysDown := false
global MM_CtrlPhysDown := false
global MM_AltPhysDown := false
global MM_TabPhysDown := false
global MM_MouseWatchArmed := false
global MM_MouseOriginX := 0
global MM_MouseOriginY := 0
global MM_MouseMoveThresholdSq := 144    ; 12 px Euclidean radius ignores keyboard/desk optical jitter
global MM_PerformingAction := false
global MM_HoverRecenterTimerFn := 0
global MM_ActiveSessionMonOrd := 1
global MM_ModeBannerGui := ""
global MM_ModeBannerText := ""
global MM_ModeBannerHwnd := 0
global MM_ModeBannerVisible := false
global MM_ModeBannerLastDpi := 0
global MM_ModeBannerLastAccent := ""
global MM_ConfirmHook := ""
global MM_WindowScanCache := Map()       ; hwnd -> { l, t, r, b, title, tick, rects: [{l,t,r,b}, ...] }
global MM_BgCacheTtlMs := 45000          ; Persistent event-guarded background window cache TTL (45s)
global MM_BgCacheMaxEntries := 24        ; Bounded background HWND cache entries
global MM_AwakenedChromiumPids := Map()  ; pid -> true once WM_GETOBJECT has awakened Chromium renderer AXTree
global MM_WinEventHook := 0
global MM_WinEventCbPtr := 0
global MM_LastKnownForeHwnd := 0
global MM_PrewarmCandidateHwnd := 0
global MM_SelfPid := DllCall("kernel32\GetCurrentProcessId", "uint")
global MM_TopologyDirty := false
global MM_LastTopologyCheckTick := 0

; Double-tap & key-repeat protection state (Ctrl+Alt+Win+C)
global MM_DoubleTapArmed := false
global MM_LastPressTick := 0
global MM_DoubleTapThresholdMs := 330
global MM_DoubleTapTimer := 0
global MM_DoubleTapOverlayGui := ""
global MM_TriggerKeyPhysDown := false
global MM_TriggerModsStillReleasing := false

MM_ClearEscapeSentinels()
OnExit((*) => MM_OnScriptExit())
OnMessage(0x8001, MM_OnTriggerDoubleTapSearch)
OnMessage(0x8002, MM_OnCrossProcessCancel)
OnMessage(0x007E, MM_OnDisplayChange) ; WM_DISPLAYCHANGE -> invalidate monitor topology cache immediately
MM_BuildPrefixFreeHintTable()
MM_InitUIA()
MM_InitInputHook()
MM_InitOverlay()
MM_InitWinEventHook()

MM_SetPerMonitorDpi() {
    try DllCall("user32\SetThreadDpiAwarenessContext", "ptr", -4, "ptr")
}

MM_OnDisplayChange(wParam, lParam, msg, hwnd) {
    global MM_TopologyDirty
    MM_TopologyDirty := true
}

MM_OnScriptExit() {
    global MM_SessionEventHandle, MM_WinEventHook, MM_WinEventCbPtr
    try SetTimer(MM_IdlePrewarmPrevWindow, 0)
    MM_DestroyModeBanner()
    if (MM_WinEventHook) {
        DllCall("user32\UnhookWinEvent", "ptr", MM_WinEventHook)
        MM_WinEventHook := 0
    }
    if (MM_WinEventCbPtr) {
        CallbackFree(MM_WinEventCbPtr)
        MM_WinEventCbPtr := 0
    }
    MM_ClearEscapeSentinels()
    if (MM_SessionEventHandle) {
        DllCall("kernel32\ResetEvent", "ptr", MM_SessionEventHandle)
        DllCall("kernel32\CloseHandle", "ptr", MM_SessionEventHandle)
        MM_SessionEventHandle := 0
    }
}

MM_WatchTriggerRelease() {
    global MM_TriggerKeyPhysDown, MM_TriggerModsStillReleasing
    local cDown := GetKeyState("c", "P")
    if (!cDown)
        MM_TriggerKeyPhysDown := false
    if (!cDown && !GetKeyState("Ctrl", "P") && !GetKeyState("Alt", "P")
        && !GetKeyState("LWin", "P") && !GetKeyState("RWin", "P"))
        MM_TriggerModsStillReleasing := false
    if (!MM_TriggerKeyPhysDown && !MM_TriggerModsStillReleasing)
        SetTimer(MM_WatchTriggerRelease, 0)
}

; ==============================================================================
; Phase 0.5: Hotkey Entry (Key-Repeat Safe + Instant Single-Tap / 330ms Double-Tap)
; ==============================================================================
#MaxThreadsPerHotkey 2
$^!#c:: {
    global MousemasterActive, ActiveWinID, MM_DoubleTapArmed, MM_LastPressTick, MM_DoubleTapThresholdMs,
        MM_DoubleTapTimer, MM_CascadePending, MM_CancelRequested, MM_ActivateTimerFn, MM_WindowScanCache,
        MM_TriggerKeyPhysDown, MM_TriggerModsStillReleasing

    ; Ignore OS keyboard auto-repeat while 'C' is still physically held down from the initial press.
    if (MM_TriggerKeyPhysDown && GetKeyState("c", "P"))
        return
    MM_TriggerKeyPhysDown := true
    MM_TriggerModsStillReleasing := true
    SetTimer(MM_WatchTriggerRelease, 25)

    MM_SetPerMonitorDpi()
    local now := A_TickCount
    local elapsed := (MM_LastPressTick > 0) ? (now - MM_LastPressTick) : 9999

    ; === Double-tap detection FIRST (second physical tap within 330ms -> active-window text search) ===
    if (MM_DoubleTapArmed && elapsed >= 0 && elapsed < MM_DoubleTapThresholdMs) {
        MM_DoubleTapArmed := false
        MM_LastPressTick := 0
        MM_CancelRequested := true
        if (MM_DoubleTapTimer) {
            SetTimer(MM_DoubleTapTimer, 0)
            MM_DoubleTapTimer := 0
        }
        if (MM_ActivateTimerFn) {
            SetTimer(MM_ActivateTimerFn, 0)
            MM_ActivateTimerFn := 0
        }
        MM_DoubleTap_HideOverlay()
        Mousemaster_Deactivate(false)
        Mousemaster_ExecuteDoubleTapSearch()
        return
    }

    local wasAlreadyOpen := MousemasterActive
    if (MousemasterActive || MM_CascadePending) {
        Mousemaster_Deactivate(false)
    }

    ; Re-pressing Ctrl+Alt+Win+C while hints are already open (>=330ms) forces a full cache clear;
    ; normal single-tap keeps event-guarded background monitor caches warm for sub-80ms reveal!
    if (wasAlreadyOpen)
        MM_WindowScanCache := Map()
    else
        MM_PruneWindowScanCache()

    try {
        ActiveWinID := WinGetID("A")
    } catch {
        ActiveWinID := 0
    }

    ; Arm double-tap window in background WITHOUT delaying hint activation
    MM_CancelRequested := false
    MM_LastPressTick := now
    MM_DoubleTapArmed := true
    if (MM_DoubleTapTimer)
        SetTimer(MM_DoubleTapTimer, 0)
    MM_DoubleTapTimer := ObjBindMethod(MM_DoubleTapTimerObj, "OnSingleTapTimeout")
    SetTimer(MM_DoubleTapTimer, -MM_DoubleTapThresholdMs)

    MM_BindEscape()
    if (MM_ActivateTimerFn)
        SetTimer(MM_ActivateTimerFn, 0)
    local targetWin := ActiveWinID
    MM_ActivateTimerFn := () => (MM_ActivateTimerFn := 0, Mousemaster_Activate(targetWin, false))
    SetTimer(MM_ActivateTimerFn, -1)
}
#MaxThreadsPerHotkey 1

class MM_DoubleTapTimerObj {
    static OnSingleTapTimeout() {
        global MM_DoubleTapArmed, MM_DoubleTapTimer
        MM_DoubleTapArmed := false
        MM_DoubleTapTimer := 0
    }
}

; ==============================================================================
; Phase 1.2: Prefix-Free Hint Tables, Pre-Compiled UIA & InputHook, Overlay Pools
; ==============================================================================
MM_BuildPrefixFreeHintTable() {
    global MM_TwoLetterTable, MM_ThreeLetterTable, MM_HintTable
    global MM_TwoLetterPrefixes, MM_ThreeLetterPrefixes, MM_Alphabet

    MM_TwoLetterTable := []
    MM_ThreeLetterTable := []
    MM_HintTable := []

    ; Tier 1: 624 two-letter prefix-free hints (AA..XZ)
    loop parse MM_TwoLetterPrefixes {
        local p1 := A_LoopField
        loop parse MM_Alphabet {
            local code2 := p1 . A_LoopField
            MM_TwoLetterTable.Push(code2)
            MM_HintTable.Push(code2)
        }
    }

    ; Tier 2: 1,352 three-letter prefix-free hints (YAA..ZZZ)
    loop parse MM_ThreeLetterPrefixes {
        local p1 := A_LoopField
        loop parse MM_Alphabet {
            local p12 := p1 . A_LoopField
            loop parse MM_Alphabet {
                local code3 := p12 . A_LoopField
                MM_ThreeLetterTable.Push(code3)
                MM_HintTable.Push(code3)
            }
        }
    }
}

MM_GetDisjointMonitorCode(monOrd, slotIdx) {
    global MM_TwoLetterTable, MM_ThreeLetterTable, MM_BankSizePerMonitor, MM_ThreeBankSizePerMonitor
    if (slotIdx < 1)
        return ""
    if (monOrd >= 1 && monOrd <= 4) {
        if (slotIdx <= MM_BankSizePerMonitor) {
            return MM_TwoLetterTable[(monOrd - 1) * MM_BankSizePerMonitor + slotIdx]
        }
        local overIdx := slotIdx - MM_BankSizePerMonitor
        if (overIdx <= MM_ThreeBankSizePerMonitor) {
            return MM_ThreeLetterTable[(monOrd - 1) * MM_ThreeBankSizePerMonitor + overIdx]
        }
        return ""
    }
    local extraIdx := (4 * MM_ThreeBankSizePerMonitor) + ((monOrd - 5) * 260) + slotIdx
    if (extraIdx >= 1 && extraIdx <= MM_ThreeLetterTable.Length)
        return MM_ThreeLetterTable[extraIdx]
    return ""
}

; ==============================================================================
; Phase 1.3: Out-of-Context WinEvent Cache Guard & Post-Focus-Switch Idle Pre-Warm
; ==============================================================================
MM_InitWinEventHook() {
    global MM_WinEventHook, MM_WinEventCbPtr, MM_LastKnownForeHwnd
    if (MM_WinEventHook)
        return
    try MM_LastKnownForeHwnd := DllCall("user32\GetForegroundWindow", "ptr")
    MM_WinEventCbPtr := CallbackCreate(MM_OnWinEvent, "F", 7)
    ; Events 0x0003..0x0017 (FOREGROUND, MOVESIZEEND, SCROLLINGEND, MINIMIZESTART/END)
    ; Flags 0x0002 = WINEVENT_OUTOFCONTEXT (0x0) | WINEVENT_SKIPOWNPROCESS (0x2) — zero idle overhead
    MM_WinEventHook := DllCall("user32\SetWinEventHook",
        "uint", 0x0003, "uint", 0x0017, "ptr", 0, "ptr", MM_WinEventCbPtr,
        "uint", 0, "uint", 0, "uint", 0x0002, "ptr")
}

MM_OnWinEvent(hHook, event, hwnd, idObject, idChild, dwEventThread, dwmsEventTime) {
    global MM_WindowScanCache, MM_LastKnownForeHwnd, MM_PrewarmCandidateHwnd
    if (event != 0x0003 && event != 0x000B && event != 0x0013 && event != 0x0016 && event != 0x0017)
        return 0

    local root := 0
    if (hwnd) {
        root := DllCall("user32\GetAncestor", "ptr", hwnd, "uint", 2, "ptr")
        if (!root)
            root := hwnd
        if MM_WindowScanCache.Has(hwnd)
            MM_WindowScanCache.Delete(hwnd)
        if (root != hwnd && MM_WindowScanCache.Has(root))
            MM_WindowScanCache.Delete(root)
    }

    if (event = 0x0003) {
        local prevFg := MM_LastKnownForeHwnd
        MM_LastKnownForeHwnd := root
        if (prevFg && MM_WindowScanCache.Has(prevFg))
            MM_WindowScanCache.Delete(prevFg)
        if (prevFg && prevFg != root) {
            MM_PrewarmCandidateHwnd := prevFg
            SetTimer(MM_IdlePrewarmPrevWindow, -850)
        }
    }
    return 0
}

MM_PruneWindowScanCache() {
    global MM_WindowScanCache, MM_BgCacheTtlMs, MM_BgCacheMaxEntries
    if (MM_WindowScanCache.Count = 0)
        return
    local now := A_TickCount
    local stale := []
    for h, entry in MM_WindowScanCache {
        if ((now - entry.tick) > MM_BgCacheTtlMs || !DllCall("user32\IsWindow", "ptr", h, "int"))
            stale.Push(h)
    }
    for h in stale
        MM_WindowScanCache.Delete(h)

    while (MM_WindowScanCache.Count > MM_BgCacheMaxEntries) {
        local oldestH := 0
        local oldestAge := -1
        for h, entry in MM_WindowScanCache {
            local age := now - entry.tick
            if (age > oldestAge) {
                oldestAge := age
                oldestH := h
            }
        }
        if (!oldestH)
            break
        MM_WindowScanCache.Delete(oldestH)
    }
}

MM_IdlePrewarmPrevWindow() {
    global MousemasterActive, MM_CascadePending, MM_DoubleTapArmed, MM_PrewarmCandidateHwnd,
        MM_OverlayHwndMap, MM_SelfPid, MM_WindowScanCache
    static rectBuf := Buffer(16, 0)

    local hwnd := MM_PrewarmCandidateHwnd
    MM_PrewarmCandidateHwnd := 0
    if (!hwnd || MousemasterActive || MM_CascadePending || MM_DoubleTapArmed || MM_OverlayHwndMap.Has(hwnd))
        return

    try {
        if (!DllCall("user32\IsWindow", "ptr", hwnd, "int")
            || hwnd = DllCall("user32\GetForegroundWindow", "ptr")
            || !DllCall("user32\IsWindowVisible", "ptr", hwnd, "int")
            || DllCall("user32\IsIconic", "ptr", hwnd, "int")
            || DllCall("user32\IsHungAppWindow", "ptr", hwnd, "int"))
            return

        local pid := 0
        DllCall("user32\GetWindowThreadProcessId", "ptr", hwnd, "uint*", &pid)
        if (!pid || pid = MM_SelfPid)
            return

        local exStyle := DllCall("user32\GetWindowLongPtrW", "ptr", hwnd, "int", -20, "ptr")
        if ((exStyle & 0x00000020) || (exStyle & 0x00000080))
            return

        local cloaked := 0
        if (DllCall("dwmapi\DwmGetWindowAttribute", "ptr", hwnd, "uint", 14, "int*", &cloaked, "uint", 4) = 0
            && cloaked != 0)
            return

        if (DllCall("dwmapi\DwmGetWindowAttribute", "ptr", hwnd, "uint", 9, "ptr", rectBuf, "uint", 16) != 0) {
            if (!DllCall("user32\GetWindowRect", "ptr", hwnd, "ptr", rectBuf))
                return
        }

        local l := NumGet(rectBuf, 0, "int")
        local t := NumGet(rectBuf, 4, "int")
        local r := NumGet(rectBuf, 8, "int")
        local b := NumGet(rectBuf, 12, "int")
        if ((r - l) < 100 || (b - t) < 60)
            return

        local monOrd := 0, cl := 0, ct := 0, cr := 0, cb := 0
        if (!MM_RectIntersectsAnyMonitor(l, t, r, b, &monOrd, &cl, &ct, &cr, &cb))
            return

        local cls := WinGetClass("ahk_id " hwnd)
        if (MM_IsExcludedClassFast(cls))
            return
        local title := WinGetTitle("ahk_id " hwnd)
        if (title = "")
            return
        local exe := MM_GetProcessNameFast(hwnd, pid)
        if (MM_IsExcludedWindow(cls, title, exe))
            return

        MM_PruneWindowScanCache()
        MM_ScanTargetWindowRects({
            hwnd: hwnd,
            pid: pid,
            cls: cls,
            title: title,
            rawL: l,
            rawT: t,
            rawR: r,
            rawB: b,
            isPopup: false,
            isActiveGroup: false
        }, false)
    } catch {
    }
}

MM_InitUIA() {
    global MM_UIA_Condition, MM_UIA_CacheRequest

    ; Bound COM provider timeouts so a sluggish background window can never stall Mousemaster for 20s
    try UIA.ConnectionTimeout := 400
    try UIA.TransactionTimeout := 900

    ; Pre-compile flat native C++ OrCondition array across all interactive ControlTypes:
    ;   50000=Button, 50002=CheckBox, 50003=ComboBox, 50004=Edit, 50005=Hyperlink,
    ;   50011=MenuItem (context/dropdown items!), 50013=RadioButton, 50019=TabItem,
    ;   50024=TreeItem (Explorer/IDE file trees), 50031=SplitButton
    local types := [50000, 50002, 50003, 50004, 50005, 50011, 50013, 50019, 50024, 50031]
    local condObjs := []
    local orBuf := Buffer(types.Length * A_PtrSize, 0)
    for idx, cType in types {
        local c := UIA.CreatePropertyCondition(30003, cType)
        condObjs.Push(c)
        NumPut("ptr", c.ptr, orBuf, (idx - 1) * A_PtrSize)
    }

    local typeOrCond := ""
    try {
        typeOrCond := UIA.CreateOrConditionFromNativeArray(orBuf, types.Length)
    } catch {
        typeOrCond := condObjs[1]
        local k := 2
        while (k <= condObjs.Length) {
            typeOrCond := UIA.CreateOrCondition(typeOrCond, condObjs[k])
            k++
        }
    }

    ; 30022=IsOffscreen(false), 30010=IsEnabled(true), 30016=IsControlElement(true)
    local cOffscreen := UIA.CreatePropertyCondition(30022, false)
    local cEnabled := UIA.CreatePropertyCondition(30010, true)
    local cControl := UIA.CreatePropertyCondition(30016, true)
    try {
        local andObjs := [cOffscreen, cEnabled, cControl, typeOrCond]
        local andBuf := Buffer(andObjs.Length * A_PtrSize, 0)
        for idx, c in andObjs
            NumPut("ptr", c.ptr, andBuf, (idx - 1) * A_PtrSize)
        local andPtr := 0
        ComCall(27, UIA, "ptr", andBuf, "int", andObjs.Length, "ptr*", &andPtr := 0)
        if (andPtr)
            MM_UIA_Condition := UIA.IUIAutomationAndCondition(andPtr)
    } catch {
        MM_UIA_Condition := ""
    }
    if (!MM_UIA_Condition) {
        MM_UIA_Condition := UIA.CreateAndCondition(
            UIA.CreateAndCondition(cOffscreen, cEnabled),
            UIA.CreateAndCondition(cControl, typeOrCond)
        )
    }

    ; Cache only BoundingRectangle with AutomationElementMode.None (0) — zero live cross-process COM element marshaling
    MM_UIA_CacheRequest := UIA.CreateCacheRequest(
        ["BoundingRectangle"], , UIA.TreeScope.Element, UIA.AutomationElementMode.None
    )
}

MM_InitInputHook() {
    global MM_InputHook
    MM_InputHook := InputHook()
    MM_InputHook.KeyOpt("{Escape}", "ES")
    MM_InputHook.KeyOpt("{Backspace}", "NS")
    MM_InputHook.KeyOpt("abcdefghijklmnopqrstuvwxyz", "NS")
    MM_InputHook.KeyOpt("{LAlt}{RAlt}{LShift}{RShift}{LCtrl}{RCtrl}", "N")
    MM_InputHook.KeyOpt("{CapsLock}", "NS")
    MM_InputHook.KeyOpt("{Tab}", "NS")
    MM_InputHook.KeyOpt("{PgUp}{PgDn}", "NS")
    MM_InputHook.KeyOpt("{Home}{End}", "NS")
    MM_InputHook.OnKeyDown := Mousemaster_OnKeyDown
    MM_InputHook.OnKeyUp := Mousemaster_OnKeyUp
    MM_InputHook.OnEnd := Mousemaster_OnEnd
}

MM_QueryCurrentMonitors() {
    MM_SetPerMonitorDpi()
    local count := 0
    try count := MonitorGetCount()
    catch {
        count := 0
    }
    local raw := []
    loop count {
        local ml := 0, mt := 0, mr := 0, mb := 0
        MonitorGet(A_Index, &ml, &mt, &mr, &mb)
        local cx := (ml + mr) // 2
        local cy := (mt + mb) // 2
        local pt64 := ((cy & 0xFFFFFFFF) << 32) | (cx & 0xFFFFFFFF)
        local hMon := DllCall("user32\MonitorFromPoint", "int64", pt64, "uint", 2, "ptr")
        local dpiX := A_ScreenDPI, dpiY := A_ScreenDPI
        if (hMon) {
            try DllCall("Shcore\GetDpiForMonitor", "ptr", hMon, "int", 0, "uint*", &dpiX, "uint*", &dpiY)
        }
        raw.Push({
            ahkIdx: A_Index,
            hMon: Integer(hMon),
            l: ml,
            t: mt,
            r: mr,
            b: mb,
            w: mr - ml,
            h: mb - mt,
            cx: cx,
            cy: cy,
            dpi: dpiX ? dpiX : A_ScreenDPI
        })
    }

    ; Sort left-to-right by center (cx, then cy), matching WindowManagement ordinal monitors 1..4
    local n := raw.Length
    if (n > 1) {
        loop n - 1 {
            local i := A_Index
            loop n - i {
                local j := A_Index
                if (raw[j].cx > raw[j + 1].cx || (raw[j].cx = raw[j + 1].cx && raw[j].cy > raw[j + 1].cy)) {
                    local tmp := raw[j]
                    raw[j] := raw[j + 1]
                    raw[j + 1] := tmp
                }
            }
        }
    }
    loop raw.Length
        raw[A_Index].ord := A_Index
    return raw
}

MM_InitOverlay() {
    global MousemasterOverlayGui, MM_MonitorOverlays, MM_OverlayHwndMap, Mousemaster_MaxControlsPerMon,
        MM_HintTable, MM_BankSizePerMonitor, MM_TopologyDirty, MM_LastTopologyCheckTick

    MM_SetPerMonitorDpi()

    MM_DestroyModeBanner()
    for ov in MM_MonitorOverlays {
        try ov.gui.Destroy()
    }
    MM_MonitorOverlays := []
    MM_OverlayHwndMap := Map()
    MousemasterOverlayGui := ""

    local mons := MM_QueryCurrentMonitors()
    local baseScreenDpi := A_ScreenDPI ? A_ScreenDPI : 96

    for mon in mons {
        local scale := mon.dpi / 96.0
        local fontPt := Max(8, Round(11 * mon.dpi / baseScreenDpi))
        local bh := Max(18, Round(19 * scale))
        local w2 := Max(28, Round(30 * scale))
        local w3 := Max(38, Round(41 * scale))

        local g := Gui("+ToolWindow +AlwaysOnTop -Caption +E0x20 -DPIScale", "MousemasterOverlay_M" mon.ord)
        g.BackColor := "00FF00"
        WinSetTransColor("00FF00", g.Hwnd)
        ; Start cloaked at alpha=0 so first Show() never flashes stale/uninitialized GDI surface
        DllCall("user32\SetLayeredWindowAttributes", "ptr", g.Hwnd, "uint", 0x00FF00, "uchar", 0, "uint", 3)
        g.SetFont("s" fontPt " w700 cBlack", "Arial")

        local ctrls := []
        loop Mousemaster_MaxControlsPerMon {
            local defText := MM_GetDisjointMonitorCode(mon.ord, A_Index)
            if (defText = "")
                defText := MM_HintTable[Min(A_Index, MM_HintTable.Length)]
            local defW := (StrLen(defText) > 2) ? w3 : w2
            local ctrl := g.Add("Text",
                "x0 y0 w" defW " h" bh " 0x200 Border Background0xFFFFFF Center Hidden", defText)
            ctrls.Push({
                hwnd: ctrl.Hwnd,
                lastText: defText,
                lastX: 0,
                lastY: 0,
                lastW: defW,
                currentlyShown: false
            })
        }

        local ovObj := {
            ord: mon.ord,
            ahkIdx: mon.ahkIdx,
            hMon: mon.hMon,
            l: mon.l,
            t: mon.t,
            r: mon.r,
            b: mon.b,
            w: mon.w,
            h: mon.h,
            dpi: mon.dpi,
            bh: bh,
            w2: w2,
            w3: w3,
            gui: g,
            hwnd: g.Hwnd,
            ctrls: ctrls,
            elems: [],
            visibleCount: 0,
            isShown: false
        }
        MM_MonitorOverlays.Push(ovObj)
        MM_OverlayHwndMap[g.Hwnd] := true
        if (!MousemasterOverlayGui)
            MousemasterOverlayGui := g
    }

    MM_TopologyDirty := false
    MM_LastTopologyCheckTick := A_TickCount
}

MM_EnsureOverlayTopology() {
    global MM_MonitorOverlays, MM_TopologyDirty, MM_LastTopologyCheckTick
    local now := A_TickCount
    if (!MM_TopologyDirty && MM_MonitorOverlays.Length > 0 && (now - MM_LastTopologyCheckTick) < 3000)
        return

    MM_LastTopologyCheckTick := now
    MM_TopologyDirty := false

    local mons := MM_QueryCurrentMonitors()
    if (mons.Length != MM_MonitorOverlays.Length) {
        MM_InitOverlay()
        return
    }
    loop mons.Length {
        local m := mons[A_Index]
        local o := MM_MonitorOverlays[A_Index]
        if (m.l != o.l || m.t != o.t || m.r != o.r || m.b != o.b || m.dpi != o.dpi) {
            MM_InitOverlay()
            return
        }
    }
}

; ==============================================================================
; Phase 1.5: Multi-Monitor Foreground & Popup Discovery (Cheapest-First Gates)
; ==============================================================================
MM_GetProcessNameFast(hwnd, pid := 0) {
    static pidCache := Map(), lastPruneTick := 0
    if (!pid)
        DllCall("user32\GetWindowThreadProcessId", "ptr", hwnd, "uint*", &pid)
    if (!pid)
        return ""
    local now := A_TickCount
    if (pidCache.Count > 256 || (lastPruneTick && (now - lastPruneTick) > 30000)) {
        pidCache := Map()
        lastPruneTick := now
    } else if (!lastPruneTick) {
        lastPruneTick := now
    }
    if pidCache.Has(pid)
        return pidCache[pid]
    local exe := ""
    try exe := StrLower(WinGetProcessName("ahk_id " hwnd))
    catch {
        return ""
    }
    if (exe != "")
        pidCache[pid] := exe
    return exe
}

MM_IsExcludedClassFast(cls) {
    return (cls = "Progman" || cls = "WorkerW" || cls = "Shell_TrayWnd" || cls = "Shell_SecondaryTrayWnd"
        || cls = "tooltips_class32" || cls = "SysShadow" || cls = "CursorShadow"
        || cls = "DummyDWMListenerWindow" || cls = "EdgeUiInputTopWndClass"
        || cls = "MSCTFIME UI" || cls = "IME" || cls = "#32774")
}

MM_IsExcludedWindow(cls, title, exe) {
    if (exe = "handy.exe" || exe = "clipangel.exe"
        || exe = "screenclippinghost.exe" || exe = "snippingtool.exe" || exe = "screensketch.exe")
        return true

    local t := StrLower(title)
    if (t != "") {
        if (exe = "ms-teams.exe" || exe = "teams.exe" || exe = "msteams.exe" || cls = "TeamsWebView") {
            if (InStr(t, "sharing control bar")
                || InStr(t, "barra de controle de compartilhamento")
                || InStr(t, "screen sharing toolbar")
                || InStr(t, "meeting compact view")
                || InStr(t, "modo de exibição compacto da reunião")
                || InStr(t, "modo de exibicao compacto da reuniao"))
                return true
        }
        if ((exe = "autohotkey64.exe" || exe = "autohotkey.exe")
            && (InStr(t, "windowmanagement.ahk") || InStr(t, "mousemaster.ahk")))
            return true
    }
    return false
}

MM_IsEligiblePopupOrMenu(style, cls, pid, forePid, w, h) {
    if (w < 36 || h < 22)
        return false
    if (cls = "#32768" || cls = "DropDown" || cls = "Net UI Tool Window" || cls = "MsoCommandBarPopup"
        || cls = "Xaml_WindowedPopupClass" || cls = "Microsoft.UI.Content.PopupWindowSiteBridge")
        return true
    if (forePid && pid = forePid && (style & 0x80000000))
        return true
    return false
}

MM_FindMonitorOrdForPoint(x, y) {
    global MM_MonitorOverlays
    for ov in MM_MonitorOverlays {
        if (x >= ov.l && x < ov.r && y >= ov.t && y < ov.b)
            return ov.ord
    }
    return 0
}

MM_RectIntersectsAnyMonitor(l, t, r, b, &primaryOrd := 0, &clampedL := 0, &clampedT := 0, &clampedR := 0, &clampedB := 0) {
    global MM_MonitorOverlays
    primaryOrd := 0
    local bestArea := 0
    local hasAny := false
    local uL := 999999, uT := 999999, uR := -999999, uB := -999999

    for ov in MM_MonitorOverlays {
        local il := Max(l, ov.l)
        local it := Max(t, ov.t)
        local ir := Min(r, ov.r)
        local ib := Min(b, ov.b)
        if (ir > il && ib > it) {
            hasAny := true
            if (il < uL)
                uL := il
            if (it < uT)
                uT := it
            if (ir > uR)
                uR := ir
            if (ib > uB)
                uB := ib
            local area := (ir - il) * (ib - it)
            if (area > bestArea) {
                bestArea := area
                primaryOrd := ov.ord
            }
        }
    }
    clampedL := uL, clampedT := uT, clampedR := uR, clampedB := uB
    return hasAny
}

MM_IsRectOccludedByUnion(l, t, r, b, occluders) {
    if (occluders.Length = 0)
        return false
    local w := r - l
    local h := b - t
    if (w <= 0 || h <= 0)
        return true

    for occ in occluders {
        if (l >= occ.l && r <= occ.r && t >= occ.t && b <= occ.b)
            return true
    }

    if (occluders.Length < 2)
        return false

    loop 5 {
        local iy := A_Index
        local py := t + ((h * (iy * 2 - 1)) // 10)
        loop 5 {
            local ix := A_Index
            local px := l + ((w * (ix * 2 - 1)) // 10)
            local ptCovered := false
            for occ in occluders {
                if (px >= occ.l && px <= occ.r && py >= occ.t && py <= occ.b) {
                    ptCovered := true
                    break
                }
            }
            if (!ptCovered)
                return false
        }
    }
    return true
}

MM_CollectVisibleForegroundTargets(foreHwnd) {
    global MM_OverlayHwndMap, MM_DoubleTapOverlayGui, MM_SelfPid, MM_MonitorOverlays
    static rectBuf := Buffer(16, 0)

    local forePid := 0
    if (foreHwnd)
        DllCall("user32\GetWindowThreadProcessId", "ptr", foreHwnd, "uint*", &forePid)

    local dtHwnd := (MM_DoubleTapOverlayGui && IsObject(MM_DoubleTapOverlayGui)) ? MM_DoubleTapOverlayGui.Hwnd : 0
    local hwnds := WinGetList()
    local globalOccluders := []
    local accepted := []

    for hwnd in hwnds {
        if (hwnd = dtHwnd || MM_OverlayHwndMap.Has(hwnd))
            continue

        try {
            ; 1. Cheapest user32 kernel flags first (<1 µs): visible, non-minimized, non-hung
            if (!DllCall("user32\IsWindowVisible", "ptr", hwnd, "int")
                || DllCall("user32\IsIconic", "ptr", hwnd, "int")
                || DllCall("user32\IsHungAppWindow", "ptr", hwnd, "int"))
                continue

            local pid := 0
            DllCall("user32\GetWindowThreadProcessId", "ptr", hwnd, "uint*", &pid)
            if (pid = MM_SelfPid)
                continue

            local exStyle := DllCall("user32\GetWindowLongPtrW", "ptr", hwnd, "int", -20, "ptr")
            local cloaked := 0
            if (DllCall("dwmapi\DwmGetWindowAttribute", "ptr", hwnd, "uint", 14, "int*", &cloaked, "uint", 4) = 0
                && cloaked != 0)
                continue

            ; 2. Exact physical frame bounds + monitor intersection BEFORE any cross-process WM_GETTEXT / OpenProcess
            if (DllCall("dwmapi\DwmGetWindowAttribute", "ptr", hwnd, "uint", 9, "ptr", rectBuf, "uint", 16) != 0) {
                if (!DllCall("user32\GetWindowRect", "ptr", hwnd, "ptr", rectBuf))
                    continue
            }

            local l := NumGet(rectBuf, 0, "int")
            local t := NumGet(rectBuf, 4, "int")
            local r := NumGet(rectBuf, 8, "int")
            local b := NumGet(rectBuf, 12, "int")
            local w := r - l
            local h := b - t
            if (w < 36 || h < 22)
                continue

            local monOrd := 0, cl := 0, ct := 0, cr := 0, cb := 0
            if (!MM_RectIntersectsAnyMonitor(l, t, r, b, &monOrd, &cl, &ct, &cr, &cb))
                continue

            ; 3. Click-through windows (WS_EX_TRANSPARENT = 0x20):
            ;    - Layered (WS_EX_LAYERED = 0x80000): transparent HUD/flash -> skip.
            ;    - Non-layered: solid opaque curtain (e.g. Focus Mode #!+Y blackout) -> occludes monitor underneath.
            if (exStyle & 0x00000020) {
                if !(exStyle & 0x00080000)
                    globalOccluders.Push({ l: cl, t: ct, r: cr, b: cb })
                continue
            }

            ; 4. Reject buried background windows BEFORE WinGetClass / WinGetTitle / WinGetProcessName!
            if (MM_IsRectOccludedByUnion(cl, ct, cr, cb, globalOccluders))
                continue

            local cls := WinGetClass("ahk_id " hwnd)
            if (MM_IsExcludedClassFast(cls))
                continue

            local style := DllCall("user32\GetWindowLongPtrW", "ptr", hwnd, "int", -16, "ptr")
            local isTool := !!(exStyle & 0x00000080)
            local title := WinGetTitle("ahk_id " hwnd)
            local isPopup := false

            if (isTool || title = "" || w < 100 || h < 60) {
                if (!MM_IsEligiblePopupOrMenu(style, cls, pid, forePid, w, h))
                    continue
                isPopup := true
            }

            local exe := MM_GetProcessNameFast(hwnd, pid)
            if (MM_IsExcludedWindow(cls, title, exe))
                continue

            local myOccluders := []
            for occ in globalOccluders {
                if (occ.r > cl && occ.l < cr && occ.b > ct && occ.t < cb)
                    myOccluders.Push(occ)
            }

            local isActive := (hwnd = foreHwnd) || (isPopup && forePid && pid = forePid)
            accepted.Push({
                hwnd: hwnd,
                pid: pid,
                cls: cls,
                title: title,
                l: cl,
                t: ct,
                r: cr,
                b: cb,
                rawL: l,
                rawT: t,
                rawR: r,
                rawB: b,
                cx: (cl + cr) // 2,
                cy: (ct + cb) // 2,
                monOrd: monOrd,
                isPopup: isPopup,
                isActiveGroup: isActive,
                zRank: accepted.Length + 1,
                occluders: myOccluders
            })

            local occL := cl, occT := ct, occR := cr, occB := cb
            if (!isPopup && monOrd >= 1 && monOrd <= MM_MonitorOverlays.Length) {
                local mOv := MM_MonitorOverlays[monOrd]
                occL := (cl >= mOv.l) ? Max(mOv.l, cl - 8) : cl - 8
                occT := (ct >= mOv.t) ? Max(mOv.t, ct - 8) : ct - 8
                occR := (cr <= mOv.r) ? Min(mOv.r, cr + 8) : cr + 8
                occB := (cb <= mOv.b) ? Min(mOv.b, cb + 8) : cb + 8
            }
            globalOccluders.Push({
                l: occL,
                t: occT,
                r: occR,
                b: occB
            })
        } catch {
            continue
        }
    }

    ; Sort targets deterministically by Monitor 1 -> 4, popups ahead of main windows, then top-to-bottom / left-to-right.
    local n := accepted.Length
    if (n > 1) {
        loop n - 1 {
            local i := A_Index
            loop n - i {
                local j := A_Index
                if (MM_CompareTargetSpatialOrder(accepted[j], accepted[j + 1]) > 0) {
                    local tmp := accepted[j]
                    accepted[j] := accepted[j + 1]
                    accepted[j + 1] := tmp
                }
            }
        }
    }
    return accepted
}

MM_CompareTargetSpatialOrder(a, b) {
    if (a.monOrd != b.monOrd)
        return a.monOrd - b.monOrd
    if (a.isPopup != b.isPopup)
        return a.isPopup ? -1 : 1
    local rowDiff := a.cy - b.cy
    if (Abs(rowDiff) > 40)
        return rowDiff
    if (a.cx != b.cx)
        return a.cx - b.cx
    return a.zRank - b.zRank
}

; ==============================================================================
; Phase 2: Direct COM UIA Scan + Spatial Dedupe/Sort + Disjoint Per-Monitor Banks
; ==============================================================================
MM_IsTargetCached(target) {
    global MM_WindowScanCache, MM_BgCacheTtlMs
    if (target.isPopup || !MM_WindowScanCache.Has(target.hwnd))
        return false
    local cached := MM_WindowScanCache[target.hwnd]
    if (cached.l != target.rawL || cached.t != target.rawT
        || cached.r != target.rawR || cached.b != target.rawB
        || cached.title != target.title)
        return false
    local age := A_TickCount - cached.tick
    return (!target.isActiveGroup && age <= MM_BgCacheTtlMs) || (age >= 0 && age <= 250)
}

MM_AreAllTargetsCached(monTargets) {
    for tgt in monTargets {
        if (!MM_IsTargetCached(tgt))
            return false
    }
    return true
}

MM_EnsureChromiumAwakeFast(hwnd, pid) {
    global MM_AwakenedChromiumPids
    if (pid && MM_AwakenedChromiumPids.Has(pid))
        return false
    if (MM_AwakenedChromiumPids.Count > 64)
        MM_AwakenedChromiumPids := Map()

    local cHwnd := DllCall("user32\FindWindowExW", "ptr", hwnd, "ptr", 0,
        "wstr", "Chrome_RenderWidgetHostHWND", "ptr", 0, "ptr")
    if (!cHwnd) {
        try cHwnd := ControlGetHwnd("Chrome_RenderWidgetHostHWND1", hwnd)
    }
    if (!cHwnd)
        return false

    local smRes := 0
    ; WM_GETOBJECT (0x003D) with SMTO_ABORTIFHUNG (0x0002), bounded to 45ms so hung tabs never block
    DllCall("user32\SendMessageTimeoutW", "ptr", cHwnd, "uint", 0x003D,
        "uptr", 0, "ptr", 1, "uint", 0x0002, "uint", 45, "uptr*", &smRes)
    if (pid)
        MM_AwakenedChromiumPids[pid] := true
    return true
}

MM_ScanTargetWindowRects(target, useCache) {
    global MM_UIA_Condition, MM_UIA_CacheRequest, MM_WindowScanCache, Mousemaster_MaxHintsPerWin
    static rectBuf := Buffer(16, 0)

    local hwnd := target.hwnd
    if (useCache && MM_IsTargetCached(target))
        return MM_WindowScanCache[hwnd].rects

    local rawRects := []
    local rootPtr := 0
    local foundPtr := 0
    local justWokeChromium := false
    try {
        if (target.cls = "Chrome_WidgetWin_1")
            justWokeChromium := MM_EnsureChromiumAwakeFast(hwnd, target.pid)

        ; Direct ComCall 6 = IUIAutomation::ElementFromHandle (zero AHK wrapper / Children.Length overhead)
        if (ComCall(6, UIA, "ptr", hwnd, "ptr*", &rootPtr := 0) < 0 || !rootPtr)
            return rawRects

        ; ComCall 8 = IUIAutomationElement::FindAllBuildCache (TreeScope_Descendants = 4)
        ComCall(8, rootPtr, "int", 4, "ptr", MM_UIA_Condition, "ptr", MM_UIA_CacheRequest, "ptr*", &foundPtr := 0)
        local arrLen := 0
        if (foundPtr)
            ComCall(3, foundPtr, "int*", &arrLen := 0)

        local i := 0
        local rawCap := Mousemaster_MaxHintsPerWin * 2
        while (i < arrLen) {
            local elPtr := 0
            ComCall(4, foundPtr, "int", i, "ptr*", &elPtr := 0)
            i++
            if (!elPtr)
                continue
            local hr := ComCall(75, elPtr, "ptr", rectBuf, "int")
            ObjRelease(elPtr)
            if (hr < 0)
                continue

            local l := NumGet(rectBuf, 0, "int")
            local t := NumGet(rectBuf, 4, "int")
            local r := NumGet(rectBuf, 8, "int")
            local b := NumGet(rectBuf, 12, "int")
            if ((r - l) > 5 && (b - t) > 5) {
                rawRects.Push({ l: l, t: t, r: r, b: b })
                if (rawRects.Length >= rawCap)
                    break
            }
        }

        if (!target.isPopup && !(justWokeChromium && rawRects.Length <= 25)) {
            MM_WindowScanCache[hwnd] := {
                l: target.rawL,
                t: target.rawT,
                r: target.rawR,
                b: target.rawB,
                title: target.title,
                tick: A_TickCount,
                rects: rawRects
            }
        }
    } catch {
    } finally {
        if (foundPtr)
            ObjRelease(foundPtr)
        if (rootPtr)
            ObjRelease(rootPtr)
    }
    return rawRects
}

MM_CollectFilteredWindowElements(target, rawRects) {
    global MM_MonitorOverlays, Mousemaster_MaxHintsPerWin

    local items := []
    local wl := target.l, wt := target.t, wr := target.r, wb := target.b
    local occluders := target.occluders
    local hasOcc := (occluders.Length > 0)
    local monLen := MM_MonitorOverlays.Length
    local tMon := target.monOrd
    local tOv := (tMon >= 1 && tMon <= monLen) ? MM_MonitorOverlays[tMon] : ""

    for rc in rawRects {
        local cx := (rc.l + rc.r) // 2
        local cy := (rc.t + rc.b) // 2

        if (cx < wl || cx >= wr || cy < wt || cy >= wb)
            continue

        if (hasOcc) {
            local covered := false
            for occ in occluders {
                if (cx >= occ.l && cx <= occ.r && cy >= occ.t && cy <= occ.b) {
                    covered := true
                    break
                }
            }
            if (covered)
                continue
        }

        local monOrd := 0
        if (tOv && cx >= tOv.l && cx < tOv.r && cy >= tOv.t && cy < tOv.b)
            monOrd := tMon
        else
            monOrd := MM_FindMonitorOrdForPoint(cx, cy)

        if (!monOrd || monOrd > monLen)
            continue

        items.Push({
            hwnd: target.hwnd,
            monOrd: monOrd,
            x: rc.l,
            y: rc.t,
            cx: cx,
            cy: cy,
            rowBand: cy // 18
        })
    }

    ; Spatial row-major sort (top-to-bottom 18px bands, left-to-right)
    local n := items.Length
    if (n <= 1)
        return items

    local i := 2
    while (i <= n) {
        local cur := items[i]
        local j := i - 1
        while (j >= 1 && (items[j].rowBand > cur.rowBand
            || (items[j].rowBand = cur.rowBand && items[j].cx > cur.cx))) {
            items[j + 1] := items[j]
            j--
        }
        items[j + 1] := cur
        i++
    }

    ; Deduplicate overlapping nested DOM wrappers (e.g. <a role="button"> wrapping <button> at identical coordinates)
    ; so two badges never stack on top of each other and waste 2-letter hint codes.
    local deduped := [items[1]]
    local k := 2
    while (k <= n && deduped.Length < Mousemaster_MaxHintsPerWin) {
        local cand := items[k]
        local prev := deduped[deduped.Length]
        if !(Abs(cand.x - prev.x) <= 6 && Abs(cand.y - prev.y) <= 6
            && Abs(cand.cx - prev.cx) <= 8 && Abs(cand.cy - prev.cy) <= 8) {
            deduped.Push(cand)
        }
        k++
    }
    return deduped
}

MM_AssignDisjointHintsForMonitor(monOrd, monCandidates) {
    global MousemasterElements, MM_MonitorOverlays, Mousemaster_MaxHints, Mousemaster_MaxControlsPerMon

    if (monOrd < 1 || monOrd > MM_MonitorOverlays.Length)
        return 0

    local ov := MM_MonitorOverlays[monOrd]
    ov.elems := []
    local cap := Min(monCandidates.Length, Mousemaster_MaxControlsPerMon)
    local added := 0

    loop cap {
        if (MousemasterElements.Length >= Mousemaster_MaxHints)
            break
        local code := MM_GetDisjointMonitorCode(monOrd, A_Index)
        if (code = "")
            break
        MM_RegisterAssignedElement(monCandidates[A_Index], code)
        added++
    }
    return added
}

MM_RegisterAssignedElement(item, hintCode) {
    global MousemasterElements, MM_ExactHintMap, MM_ValidPrefixMap, MM_MonitorOverlays

    local ov := MM_MonitorOverlays[item.monOrd]
    local slot := ov.elems.Length + 1
    local el := {
        hint: hintCode,
        hwnd: item.hwnd,
        monOrd: item.monOrd,
        ctrlSlot: slot,
        x: item.x,
        y: item.y,
        cx: item.cx,
        cy: item.cy
    }
    ov.elems.Push(el)
    MousemasterElements.Push(el)
    MM_ExactHintMap[hintCode] := el
    MM_ValidPrefixMap[SubStr(hintCode, 1, 1)] := true
    if (StrLen(hintCode) = 3)
        MM_ValidPrefixMap[SubStr(hintCode, 1, 2)] := true
}

; ==============================================================================
; Phase 3: Atomic Topmost Zero-Flicker Per-Monitor Reveal & Prefix Filter
; ==============================================================================
MM_HideMonitorOverlayFast(ov) {
    if (ov.isShown) {
        DllCall("user32\SetLayeredWindowAttributes", "ptr", ov.hwnd, "uint", 0x00FF00, "uchar", 0, "uint", 3)
        DllCall("user32\ShowWindow", "ptr", ov.hwnd, "int", 0)
        ov.isShown := false
    }
}

MM_HideAndResetMonitorOverlay(ov) {
    MM_HideMonitorOverlayFast(ov)
    local prevCount := ov.visibleCount
    if (prevCount > 0) {
        local hdwpHide := DllCall("user32\BeginDeferWindowPos", "int", prevCount, "ptr")
        loop prevCount {
            local cHide := ov.ctrls[A_Index]
            if (cHide.currentlyShown) {
                cHide.currentlyShown := false
                if (hdwpHide)
                    hdwpHide := DllCall("user32\DeferWindowPos", "ptr", hdwpHide, "ptr", cHide.hwnd, "ptr", 0,
                        "int", 0, "int", 0, "int", 0, "int", 0, "uint", 0x0097, "ptr")
            }
        }
        if (hdwpHide)
            DllCall("user32\EndDeferWindowPos", "ptr", hdwpHide)
        ov.visibleCount := 0
    }
}

MM_RevealMonitorOverlay(ov) {
    global UserInputBuffer

    local elems := ov.elems
    local used := elems.Length
    if (used = 0) {
        MM_HideAndResetMonitorOverlay(ov)
        return
    }

    local prevCount := ov.visibleCount
    local overlayHwnd := ov.hwnd
    local prefixLen := StrLen(UserInputBuffer)

    ; 1. Cloak layered window to alpha=0 BEFORE mutating controls or calling SetWindowPos
    DllCall("user32\SetLayeredWindowAttributes", "ptr", overlayHwnd, "uint", 0x00FF00, "uchar", 0, "uint", 3)

    local maxScan := (used > prevCount) ? used : prevCount
    local hdwp := DllCall("user32\BeginDeferWindowPos", "int", maxScan, "ptr")

    loop used {
        local el := elems[A_Index]
        local ctrlEntry := ov.ctrls[A_Index]
        local targetW := (StrLen(el.hint) > 2) ? ov.w3 : ov.w2

        if (ctrlEntry.lastText != el.hint) {
            DllCall("user32\SetWindowTextW", "ptr", ctrlEntry.hwnd, "wstr", el.hint)
            ctrlEntry.lastText := el.hint
        }

        local hx := el.x - ov.l + 2
        local hy := el.y - ov.t + 2
        if (hx < 0)
            hx := 0
        else if (hx + targetW > ov.w)
            hx := Max(0, ov.w - targetW)
        if (hy < 0)
            hy := 0
        else if (hy + ov.bh > ov.h)
            hy := Max(0, ov.h - ov.bh)

        local wantShow := (prefixLen = 0) || (SubStr(el.hint, 1, prefixLen) = UserInputBuffer)
        local needResize := (ctrlEntry.lastW != targetW)
        local needMove := (ctrlEntry.lastX != hx) || (ctrlEntry.lastY != hy)
        local needVis := (ctrlEntry.currentlyShown != wantShow)

        if ((needResize || needMove || needVis) && hdwp) {
            ctrlEntry.currentlyShown := wantShow
            ctrlEntry.lastX := hx
            ctrlEntry.lastY := hy
            if (needResize) {
                ctrlEntry.lastW := targetW
                local flagsResize := wantShow ? 0x0054 : 0x0094
                hdwp := DllCall("user32\DeferWindowPos", "ptr", hdwp, "ptr", ctrlEntry.hwnd, "ptr", 0,
                    "int", hx, "int", hy, "int", targetW, "int", ov.bh, "uint", flagsResize, "ptr")
            } else {
                local flagsMove := wantShow ? 0x0055 : 0x0095
                hdwp := DllCall("user32\DeferWindowPos", "ptr", hdwp, "ptr", ctrlEntry.hwnd, "ptr", 0,
                    "int", hx, "int", hy, "int", 0, "int", 0, "uint", flagsMove, "ptr")
            }
        }
    }

    if (prevCount > used) {
        local hideIdx := used + 1
        while (hideIdx <= prevCount) {
            local cExtra := ov.ctrls[hideIdx]
            if (cExtra.currentlyShown) {
                cExtra.currentlyShown := false
                if (hdwp)
                    hdwp := DllCall("user32\DeferWindowPos", "ptr", hdwp, "ptr", cExtra.hwnd, "ptr", 0,
                        "int", 0, "int", 0, "int", 0, "int", 0, "uint", 0x0097, "ptr")
            }
            hideIdx++
        }
    }

    if (hdwp)
        DllCall("user32\EndDeferWindowPos", "ptr", hdwp)
    ov.visibleCount := used

    ; 2. Realize as WS_VISIBLE AND re-assert HWND_TOPMOST (-1) above any newer topmost popups/menus while cloaked
    DllCall("user32\SetWindowPos", "ptr", overlayHwnd, "ptr", -1,
        "int", ov.l, "int", ov.t, "int", ov.w, "int", ov.h, "uint", 0x0050)
    ov.isShown := true

    ; 3. Synchronously paint offscreen surface while cloaked at alpha=0
    DllCall("user32\RedrawWindow", "ptr", overlayHwnd, "ptr", 0, "ptr", 0, "uint", 0x0585)

    ; 4. Atomic single-frame reveal: full opacity color-key (LWA_COLORKEY = 1)
    DllCall("user32\SetLayeredWindowAttributes", "ptr", overlayHwnd, "uint", 0x00FF00, "uchar", 255, "uint", 1)

    ; Keep the static mode indicator banner above any freshly revealed monitor overlay
    global MM_ModeBannerVisible, MM_ModeBannerHwnd, MM_ActiveSessionMonOrd
    if (MM_ModeBannerVisible && MM_ModeBannerHwnd && ov.ord = MM_ActiveSessionMonOrd)
        DllCall("user32\SetWindowPos", "ptr", MM_ModeBannerHwnd, "ptr", -1, "int", 0, "int", 0, "int", 0, "int", 0, "uint", 0x0013)
}

MM_ScanAndRevealSingleMonitor(monOrd, monTargets, myGen) {
    global MM_MonitorOverlays, MM_SessionGen
    if (monOrd < 1 || monOrd > MM_MonitorOverlays.Length)
        return false

    local ov := MM_MonitorOverlays[monOrd]
    if (monTargets.Length = 0) {
        ov.elems := []
        MM_HideAndResetMonitorOverlay(ov)
        return true
    }

    local monItems := []
    for tgt in monTargets {
        local rawRects := MM_ScanTargetWindowRects(tgt, true)
        if (MM_CheckCancelInterrupt() || myGen != MM_SessionGen)
            return false

        local winItems := MM_CollectFilteredWindowElements(tgt, rawRects)
        for item in winItems {
            ; Keep monitor reveal strictly self-contained to monOrd so no monitor is ever painted twice
            if (item.monOrd = monOrd)
                monItems.Push(item)
        }
    }

    MM_AssignDisjointHintsForMonitor(monOrd, monItems)
    MM_RevealMonitorOverlay(ov)
    return true
}

; Delta-only single-pass visibility filter while typing 1st/2nd letter (or Backspace):
; Never calls WM_SETREDRAW or RDW_ERASE, and never touches already-matching controls -> zero blink!
MM_ApplyPrefixFilter() {
    global MM_MonitorOverlays, UserInputBuffer

    local prefixLen := StrLen(UserInputBuffer)

    for ov in MM_MonitorOverlays {
        local elems := ov.elems
        local used := elems.Length
        if (used = 0)
            continue

        local toggles := []
        loop used {
            local el := elems[A_Index]
            local ctrlEntry := ov.ctrls[A_Index]
            local shouldShow := (prefixLen = 0) || (SubStr(el.hint, 1, prefixLen) = UserInputBuffer)
            if (ctrlEntry.currentlyShown != shouldShow) {
                ctrlEntry.currentlyShown := shouldShow
                toggles.Push({ hwnd: ctrlEntry.hwnd, flags: shouldShow ? 0x0057 : 0x0097 })
            }
        }

        if (toggles.Length = 0)
            continue

        local hdwp := DllCall("user32\BeginDeferWindowPos", "int", toggles.Length, "ptr")
        if (hdwp) {
            for tg in toggles {
                hdwp := DllCall("user32\DeferWindowPos", "ptr", hdwp, "ptr", tg.hwnd, "ptr", 0,
                    "int", 0, "int", 0, "int", 0, "int", 0, "uint", tg.flags, "ptr")
            }
            DllCall("user32\EndDeferWindowPos", "ptr", hdwp)
        }
    }
}

MM_CheckCancelInterrupt() {
    global MM_CancelRequested, MousemasterActive
    if (DllCall("user32\GetAsyncKeyState", "int", 0x1B, "short") & 0x8001) {
        Mousemaster_CancelSession()
        return true
    }
    if (MM_CancelRequested || !MousemasterActive) {
        Mousemaster_Deactivate()
        return true
    }
    return false
}

MM_GetActionChordMode(vk := 0, physical := false) {
    local winHeld := (physical ? (GetKeyState("LWin", "P") || GetKeyState("RWin", "P")) : (GetKeyState("LWin") || GetKeyState("RWin"))) || (vk = 0x5B || vk = 0x5C)
    if (winHeld)
        return ""
    local ctrlHeld := (physical ? GetKeyState("Ctrl", "P") : GetKeyState("Ctrl")) || (vk = 0xA2 || vk = 0xA3 || vk = 0x11)
    local altHeld := (physical ? GetKeyState("Alt", "P") : GetKeyState("Alt")) || (vk = 0xA4 || vk = 0xA5 || vk = 0x12)
    local shiftHeld := (physical ? GetKeyState("Shift", "P") : GetKeyState("Shift")) || (vk = 0xA0 || vk = 0xA1 || vk = 0x10)
    local capsHeld := (vk = 0x14) || GetKeyState("CapsLock", "P")
    local tabHeld := (vk = 0x09) || GetKeyState("Tab", "P")
    local pgUpHeld := (vk = 0x21) || GetKeyState("PgUp", "P")
    local pgDnHeld := (vk = 0x22) || GetKeyState("PgDn", "P")
    local homeHeld := (vk = 0x24) || GetKeyState("Home", "P")
    local endHeld := (vk = 0x23) || GetKeyState("End", "P")

    if (homeHeld && !endHeld && !pgUpHeld && !pgDnHeld && !ctrlHeld && !altHeld && !shiftHeld && !capsHeld && !tabHeld)
        return "scroll_top"
    if (endHeld && !homeHeld && !pgUpHeld && !pgDnHeld && !ctrlHeld && !altHeld && !shiftHeld && !capsHeld && !tabHeld)
        return "scroll_bottom"
    if (pgUpHeld && !pgDnHeld && !homeHeld && !endHeld && !ctrlHeld && !altHeld && !shiftHeld && !capsHeld && !tabHeld)
        return "page_up"
    if (pgDnHeld && !pgUpHeld && !homeHeld && !endHeld && !ctrlHeld && !altHeld && !shiftHeld && !capsHeld && !tabHeld)
        return "page_down"
    if (tabHeld && !ctrlHeld && !altHeld && !shiftHeld && !capsHeld)
        return "double_click"
    if (capsHeld && !ctrlHeld && !altHeld && !shiftHeld)
        return "hover"
    if (ctrlHeld && !altHeld && !shiftHeld)
        return "click_paste"
    if (!ctrlHeld && !altHeld && shiftHeld)
        return "click_copy"
    if (!ctrlHeld && altHeld && !shiftHeld)
        return "right_click"
    if (!ctrlHeld && altHeld && shiftHeld)
        return "hover"
    return ""
}

MM_DestroyModeBanner() {
    global MM_ModeBannerGui, MM_ModeBannerText, MM_ModeBannerHwnd, MM_ModeBannerVisible,
        MM_ModeBannerLastDpi, MM_ModeBannerLastAccent, MM_OverlayHwndMap
    if (MM_ModeBannerHwnd && MM_OverlayHwndMap.Has(MM_ModeBannerHwnd))
        MM_OverlayHwndMap.Delete(MM_ModeBannerHwnd)
    if (MM_ModeBannerGui) {
        try MM_ModeBannerGui.Destroy()
    }
    MM_ModeBannerGui := ""
    MM_ModeBannerText := ""
    MM_ModeBannerHwnd := 0
    MM_ModeBannerVisible := false
    MM_ModeBannerLastDpi := 0
    MM_ModeBannerLastAccent := ""
}

MM_HideModeBanner() {
    global MM_ModeBannerVisible, MM_ModeBannerHwnd
    if (MM_ModeBannerVisible && MM_ModeBannerHwnd) {
        try DllCall("user32\ShowWindow", "ptr", MM_ModeBannerHwnd, "int", 0)
    }
    MM_ModeBannerVisible := false
}

MM_GetModeBannerSpec(actionMode) {
    if (actionMode = "click_paste")
        return { text: "📋  MODO: CLICAR E COLAR  [Ctrl 1× · ^V]   ·   Esc p/ fechar", accent: "2980B9" }
    if (actionMode = "click_delete")
        return { text: "🗑️  MODO: CLICAR E DELETAR  [Ctrl 2× · Del]   ·   Esc p/ fechar", accent: "C0392B" }
    if (actionMode = "click_copy")
        return { text: "📄  MODO: CLICAR E COPIAR  [Shift 1× · ^C]   ·   Esc p/ fechar", accent: "16A085" }
    if (actionMode = "click_cut")
        return { text: "✂️  MODO: CLICAR E RECORTAR  [Shift 2× · ^X]   ·   Esc p/ fechar", accent: "C0392B" }
    if (actionMode = "double_click")
        return { text: "🖱️  MODO: DUPLO CLIQUE  [Tab 1×]   ·   Esc p/ fechar", accent: "27AE60" }
    if (actionMode = "middle_click")
        return { text: "🔘  MODO: CLIQUE DO MEIO  [Tab 2×]   ·   Esc p/ fechar", accent: "00BCD4" }
    if (actionMode = "right_click")
        return { text: "📑  MODO: MENU CONTEXTO  [Alt 1×]   ·   Esc p/ fechar", accent: "F1C40F" }
    if (actionMode = "swap_window")
        return { text: "🔀  MODO: TROCAR JANELAS/SLOTS  [Alt 2×]   ·   Esc p/ fechar", accent: "8E44AD" }
    if (actionMode = "page_up")
        return { text: "⬆️  MODO: PAGE UP  [PgUp]   ·   Esc p/ fechar", accent: "9B59B6" }
    if (actionMode = "page_down")
        return { text: "⬇️  MODO: PAGE DOWN  [PgDn]   ·   Esc p/ fechar", accent: "9B59B6" }
    if (actionMode = "scroll_top")
        return { text: "⏫  MODO: TOPO DA PÁGINA  [Home]   ·   Esc p/ fechar", accent: "E67E22" }
    if (actionMode = "scroll_bottom")
        return { text: "⏬  MODO: FIM DA PÁGINA  [End]   ·   Esc p/ fechar", accent: "E67E22" }
    if (actionMode = "hover")
        return { text: "🎯  MODO: MOVER SEM CLICAR  [CapsLock 1×]   ·   Esc p/ fechar", accent: "F1C40F" }
    if (actionMode = "hover_focus")
        return { text: "🔦  MODO: MOVER + FOCUS MONITOR  [CapsLock 2× · #!+Y]   ·   Esc p/ fechar", accent: "FF9800" }
    return { text: "⏸️  MODO PAUSADO   ·   Esc p/ fechar", accent: "F1C40F" }
}

MM_ShowBannerOnMonitor(text, accent, targetMonOrd := 0) {
    global MM_MonitorOverlays, MM_ActiveSessionMonOrd, MM_OverlayHwndMap,
        MM_ModeBannerGui, MM_ModeBannerText, MM_ModeBannerHwnd, MM_ModeBannerVisible,
        MM_ModeBannerLastDpi, MM_ModeBannerLastAccent

    MM_SetPerMonitorDpi()
    if (MM_MonitorOverlays.Length = 0)
        return

    local monOrd := (targetMonOrd >= 1 && targetMonOrd <= MM_MonitorOverlays.Length)
        ? targetMonOrd
        : ((MM_ActiveSessionMonOrd >= 1 && MM_ActiveSessionMonOrd <= MM_MonitorOverlays.Length)
            ? MM_ActiveSessionMonOrd : 1)
    local ov := MM_MonitorOverlays[monOrd]
    local scale := ov.dpi / 96.0
    local baseScreenDpi := A_ScreenDPI ? A_ScreenDPI : 96
    local fontPt := Max(9, Round(11 * ov.dpi / baseScreenDpi))
    local bannerW := Min(ov.w - 40, Max(460, Round(560 * scale)))
    local bannerH := Max(34, Round(38 * scale))
    local borderPx := Max(2, Round(2 * scale))
    local bx := ov.l + ((ov.w - bannerW) // 2)
    local by := ov.t + Max(10, Round(12 * scale))

    if (!MM_ModeBannerGui || !MM_ModeBannerHwnd || !DllCall("user32\IsWindow", "ptr", MM_ModeBannerHwnd, "int")
        || MM_ModeBannerLastDpi != ov.dpi) {
        MM_DestroyModeBanner()
        local g := Gui("+ToolWindow +AlwaysOnTop -Caption +E0x20 +E0x08000000 -DPIScale", "MM_ModeBanner")
        g.BackColor := accent
        g.SetFont("s" fontPt " w700 cFFFFFF", "Segoe UI")
        local ctrl := g.Add("Text",
            "x" borderPx " y" borderPx " w" (bannerW - 2 * borderPx) " h" (bannerH - 2 * borderPx)
            " 0x200 Background181C24 Center", text)
        MM_ModeBannerGui := g
        MM_ModeBannerText := ctrl
        MM_ModeBannerHwnd := g.Hwnd
        MM_ModeBannerLastDpi := ov.dpi
        MM_ModeBannerLastAccent := accent
        MM_OverlayHwndMap[MM_ModeBannerHwnd] := true
    } else {
        if (MM_ModeBannerLastAccent != accent) {
            MM_ModeBannerGui.BackColor := accent
            MM_ModeBannerLastAccent := accent
        }
        MM_ModeBannerText.Move(borderPx, borderPx, bannerW - 2 * borderPx, bannerH - 2 * borderPx)
        MM_ModeBannerText.Text := text
    }

    DllCall("user32\SetWindowPos", "ptr", MM_ModeBannerHwnd, "ptr", -1,
        "int", bx, "int", by, "int", bannerW, "int", bannerH, "uint", 0x0050)
    DllCall("user32\RedrawWindow", "ptr", MM_ModeBannerHwnd, "ptr", 0, "ptr", 0, "uint", 0x0585)
    MM_ModeBannerVisible := true
}

MM_ShowModeBanner(actionMode) {
    global MM_ActiveSessionMonOrd
    local spec := MM_GetModeBannerSpec(actionMode)
    MM_ShowBannerOnMonitor(spec.text, spec.accent, MM_ActiveSessionMonOrd)
}

MM_PauseSessionTimeout(chordAction := "") {
    global MousemasterActive, MM_TimeoutPaused, MM_ActiveActionMode, MM_TriggerModsStillReleasing,
        MM_CapsPhysDown, MM_ShiftPhysDown, MM_CtrlPhysDown, MM_AltPhysDown, MM_TabPhysDown
    if (!MousemasterActive || chordAction = "")
        return
    if ((chordAction = "click_paste" || chordAction = "click_delete" || chordAction = "right_click" || chordAction = "swap_window") && MM_TriggerModsStillReleasing)
        return
    if ((chordAction = "hover" || chordAction = "hover_focus") && GetKeyState("CapsLock", "P"))
        MM_CapsPhysDown := true
    if ((chordAction = "double_click" || chordAction = "middle_click") && GetKeyState("Tab", "P"))
        MM_TabPhysDown := true
    if ((chordAction = "click_copy" || chordAction = "click_cut") && GetKeyState("Shift", "P"))
        MM_ShiftPhysDown := true
    if ((chordAction = "click_paste" || chordAction = "click_delete") && GetKeyState("Ctrl", "P"))
        MM_CtrlPhysDown := true
    if ((chordAction = "right_click" || chordAction = "swap_window") && GetKeyState("Alt", "P"))
        MM_AltPhysDown := true
    if (!MM_TimeoutPaused || chordAction != MM_ActiveActionMode) {
        MM_TimeoutPaused := true
        MM_ActiveActionMode := chordAction
        SetTimer(MM_OnSessionTimeout, 0)
        if ((chordAction = "right_click" || chordAction = "swap_window" || chordAction = "hover" || chordAction = "hover_focus")
            && (GetKeyState("Alt") || GetKeyState("Alt", "P")))
            SendInput("{Blind}{vkE8}")
        ToolTip()
        MM_ShowModeBanner(chordAction)
    }
}

MM_OnSessionTimeout() {
    global MousemasterActive, MM_TimeoutPaused
    if (!MousemasterActive || MM_TimeoutPaused)
        return
    ToolTip("❌ Mousemaster Expirou", 200, 40)
    SetTimer(() => ToolTip(), -1500)
    Mousemaster_Deactivate(false)
}

MM_StartInputHookIfNeeded() {
    global MM_InputHook, Mousemaster_TimeoutSec, MM_TimeoutPaused, MM_ActiveActionMode, MM_TriggerModsStillReleasing
    if (!MM_InputHook)
        MM_InitInputHook()
    if (MM_InputHook.InProgress)
        return
    MM_TimeoutPaused := false
    MM_ActiveActionMode := "click"
    MM_InputHook.Start()
    local initChord := MM_GetActionChordMode(0, true)
    if (initChord != "" && !((initChord = "click_paste" || initChord = "right_click") && MM_TriggerModsStillReleasing)) {
        MM_PauseSessionTimeout(initChord)
    } else {
        SetTimer(MM_OnSessionTimeout, -(Mousemaster_TimeoutSec * 1000))
    }
}

MM_StopColdMonitorQueue() {
    global MM_ColdMonitorTimerFn, MM_PendingColdMonitors, MM_ColdTargetsByMon
    if (MM_ColdMonitorTimerFn) {
        SetTimer(MM_ColdMonitorTimerFn, 0)
        MM_ColdMonitorTimerFn := 0
    }
    MM_PendingColdMonitors := []
    MM_ColdTargetsByMon := Map()
}

MM_ProcessNextColdMonitorSlice(myGen) {
    global MousemasterActive, MM_CancelRequested, MM_SessionGen,
        MM_PendingColdMonitors, MM_ColdTargetsByMon, MM_ColdMonitorTimerFn

    MM_ColdMonitorTimerFn := 0
    if (!MousemasterActive || MM_CancelRequested || myGen != MM_SessionGen || MM_PendingColdMonitors.Length = 0) {
        MM_StopColdMonitorQueue()
        return
    }

    local nextMon := MM_PendingColdMonitors.RemoveAt(1)
    local monTargets := MM_ColdTargetsByMon.Has(nextMon) ? MM_ColdTargetsByMon[nextMon] : []
    if (!MM_ScanAndRevealSingleMonitor(nextMon, monTargets, myGen))
        return

    if (MousemasterActive && !MM_CancelRequested && myGen = MM_SessionGen && MM_PendingColdMonitors.Length > 0) {
        MM_ColdMonitorTimerFn := () => MM_ProcessNextColdMonitorSlice(myGen)
        SetTimer(MM_ColdMonitorTimerFn, -1)
    } else {
        MM_StopColdMonitorQueue()
    }
}

MM_FlushPendingColdMonitors() {
    global MousemasterActive, MM_CancelRequested, MM_SessionGen,
        MM_PendingColdMonitors, MM_ColdTargetsByMon, MM_ColdMonitorTimerFn

    if (MM_ColdMonitorTimerFn) {
        SetTimer(MM_ColdMonitorTimerFn, 0)
        MM_ColdMonitorTimerFn := 0
    }
    local myGen := MM_SessionGen
    while (MousemasterActive && !MM_CancelRequested && myGen = MM_SessionGen && MM_PendingColdMonitors.Length > 0) {
        local nextMon := MM_PendingColdMonitors.RemoveAt(1)
        local monTargets := MM_ColdTargetsByMon.Has(nextMon) ? MM_ColdTargetsByMon[nextMon] : []
        if (!MM_ScanAndRevealSingleMonitor(nextMon, monTargets, myGen))
            return
    }
    MM_StopColdMonitorQueue()
}

Mousemaster_Activate(WinID := 0, useCascadeCache := false) {
    global MousemasterActive, MousemasterElements, MM_ExactHintMap, MM_ValidPrefixMap,
        MM_MonitorOverlays, UserInputBuffer, MM_CancelRequested, MM_CascadePending, MM_SessionGen,
        MM_PendingColdMonitors, MM_ColdTargetsByMon, MM_ColdMonitorTimerFn
    static ptBuf := Buffer(8, 0)

    MM_SetPerMonitorDpi()
    if (MM_CancelRequested)
        return

    try SetTimer(MM_IdlePrewarmPrevWindow, 0)
    MM_StopColdMonitorQueue()
    MM_EnsureOverlayTopology()

    MousemasterActive := true
    MM_CascadePending := false
    MM_SessionGen++
    local myGen := MM_SessionGen
    MM_BindEscape()
    UserInputBuffer := ""
    MousemasterElements := []
    MM_ExactHintMap := Map()
    MM_ValidPrefixMap := Map()
    for ov in MM_MonitorOverlays
        ov.elems := []

    if (!WinID) {
        try WinID := WinGetID("A")
        catch {
            WinID := 0
        }
    }

    local targets := MM_CollectVisibleForegroundTargets(WinID)
    if (targets.Length = 0) {
        ToolTip("❌ Nenhuma janela visível encontrada nos monitores.", 200, 40)
        SetTimer(() => ToolTip(), -2000)
        Mousemaster_Deactivate()
        return
    }

    local monCount := MM_MonitorOverlays.Length
    local targetsByMon := Map()
    loop monCount
        targetsByMon[A_Index] := []

    local activeMonOrd := 0
    for tgt in targets {
        if (tgt.isActiveGroup && !activeMonOrd)
            activeMonOrd := tgt.monOrd
        local addedAny := false
        for ov in MM_MonitorOverlays {
            if ((Min(tgt.r, ov.r) - Max(tgt.l, ov.l)) >= 24
                && (Min(tgt.b, ov.b) - Max(tgt.t, ov.t)) >= 20) {
                targetsByMon[ov.ord].Push(tgt)
                addedAny := true
            }
        }
        if (!addedAny && targetsByMon.Has(tgt.monOrd))
            targetsByMon[tgt.monOrd].Push(tgt)
    }

    local cursorMonOrd := 0
    if DllCall("user32\GetCursorPos", "ptr", ptBuf) {
        local curX := NumGet(ptBuf, 0, "int")
        local curY := NumGet(ptBuf, 4, "int")
        cursorMonOrd := MM_FindMonitorOrdForPoint(curX, curY)
    }
    if (!activeMonOrd)
        activeMonOrd := (cursorMonOrd >= 1 && cursorMonOrd <= monCount) ? cursorMonOrd : targets[1].monOrd

    global MM_ActiveSessionMonOrd, MM_CapsPhysDown, MM_ShiftPhysDown, MM_CtrlPhysDown, MM_AltPhysDown, MM_TabPhysDown
    MM_ActiveSessionMonOrd := activeMonOrd
    MM_CapsPhysDown := false
    MM_ShiftPhysDown := false
    MM_CtrlPhysDown := false
    MM_AltPhysDown := false
    MM_TabPhysDown := false

    ; Step A: Immediately reveal active monitor + all warm cached monitors (typically ALL 4 monitors in ~50-120ms!),
    ; and queue any uncached cold background monitors for 1-monitor-per-slice progressive atomic reveal.
    local coldList := []
    if (activeMonOrd >= 1 && activeMonOrd <= monCount) {
        if (!MM_ScanAndRevealSingleMonitor(activeMonOrd, targetsByMon[activeMonOrd], myGen))
            return
    }

    loop monCount {
        local m := A_Index
        if (m = activeMonOrd)
            continue
        local mTargets := targetsByMon[m]
        if (mTargets.Length = 0 || MM_AreAllTargetsCached(mTargets)) {
            if (!MM_ScanAndRevealSingleMonitor(m, mTargets, myGen))
                return
        } else {
            if (m = cursorMonOrd)
                coldList.InsertAt(1, m)
            else
                coldList.Push(m)
        }
    }

    ; Guarantee at least one interactive hint exists before starting input hook (e.g. if activeMonOrd was empty)
    while (MousemasterElements.Length = 0 && coldList.Length > 0) {
        local fallbackMon := coldList.RemoveAt(1)
        if (!MM_ScanAndRevealSingleMonitor(fallbackMon, targetsByMon[fallbackMon], myGen))
            return
    }

    if (MousemasterElements.Length = 0 && coldList.Length = 0) {
        ToolTip("❌ UIA: Nenhum elemento interativo encontrado nas janelas visíveis.", 200, 40)
        SetTimer(() => ToolTip(), -2000)
        Mousemaster_Deactivate()
        return
    }

    MM_StartInputHookIfNeeded()
    MM_ArmMouseCancelWatch()

    if (coldList.Length > 0) {
        MM_PendingColdMonitors := coldList
        MM_ColdTargetsByMon := targetsByMon
        MM_ColdMonitorTimerFn := () => MM_ProcessNextColdMonitorSlice(myGen)
        SetTimer(MM_ColdMonitorTimerFn, -1)
    }
}

; ==============================================================================
; Phase 4: Prefix-Free Input Interception (2 & 3 Letters + Delta Badge Filtering)
; ==============================================================================
Mousemaster_OnKeyUp(hook, vk, sc) {
    global MM_CapsPhysDown, MM_ShiftPhysDown, MM_CtrlPhysDown, MM_AltPhysDown, MM_TabPhysDown
    if (vk = 0x14)
        MM_CapsPhysDown := false
    else if (vk = 0x09)
        MM_TabPhysDown := false
    else if (vk = 0xA0 || vk = 0xA1 || vk = 0x10)
        MM_ShiftPhysDown := false
    else if (vk = 0xA2 || vk = 0xA3 || vk = 0x11)
        MM_CtrlPhysDown := false
    else if (vk = 0xA4 || vk = 0xA5 || vk = 0x12)
        MM_AltPhysDown := false
}

Mousemaster_OnKeyDown(hook, vk, sc) {
    global MM_ExactHintMap, MM_ValidPrefixMap, UserInputBuffer, MM_ActiveActionMode,
        MM_TriggerKeyPhysDown, MM_TriggerModsStillReleasing, MM_TimeoutPaused, MM_CapsPhysDown,
        MM_ShiftPhysDown, MM_CtrlPhysDown, MM_AltPhysDown, MM_TabPhysDown

    ; Ignore OS key-repeat of 'C' while 'C' is still physically held from the initial Ctrl+Alt+Win+C chord
    if (vk = 0x43 && MM_TriggerKeyPhysDown)
        return

    if (GetKeyState("LWin") || GetKeyState("RWin") || vk = 0x5B || vk = 0x5C)
        return

    if (vk = 0x14) {
        if (MM_CapsPhysDown)
            return
        MM_CapsPhysDown := true
        if (!GetKeyState("Ctrl") && !GetKeyState("Alt") && !GetKeyState("Shift")) {
            local nextCapsMode := (MM_ActiveActionMode = "hover") ? "hover_focus" : "hover"
            MM_PauseSessionTimeout(nextCapsMode)
        }
        return
    }

    if (vk = 0x09) {
        if (MM_TabPhysDown)
            return
        MM_TabPhysDown := true
        if (!GetKeyState("Ctrl") && !GetKeyState("Alt") && !GetKeyState("Shift")) {
            local nextTabMode := (MM_ActiveActionMode = "double_click") ? "middle_click" : "double_click"
            MM_PauseSessionTimeout(nextTabMode)
        }
        return
    }

    if (vk = 0xA0 || vk = 0xA1 || vk = 0x10) {
        if (MM_ShiftPhysDown)
            return
        MM_ShiftPhysDown := true
        if (!GetKeyState("Ctrl") && !GetKeyState("Alt")) {
            local nextShiftMode := (MM_ActiveActionMode = "click_copy") ? "click_cut" : "click_copy"
            MM_PauseSessionTimeout(nextShiftMode)
        } else if (!GetKeyState("Ctrl") && GetKeyState("Alt")) {
            MM_PauseSessionTimeout("hover")
        }
        return
    }

    if (vk = 0xA2 || vk = 0xA3 || vk = 0x11) {
        if (MM_TriggerModsStillReleasing || MM_CtrlPhysDown)
            return
        MM_CtrlPhysDown := true
        if (!GetKeyState("Alt") && !GetKeyState("Shift")) {
            local nextCtrlMode := (MM_ActiveActionMode = "click_paste") ? "click_delete" : "click_paste"
            MM_PauseSessionTimeout(nextCtrlMode)
        }
        return
    }

    if (vk = 0xA4 || vk = 0xA5 || vk = 0x12) {
        if (MM_TriggerModsStillReleasing || MM_AltPhysDown)
            return
        MM_AltPhysDown := true
        if (!GetKeyState("Ctrl") && !GetKeyState("Shift")) {
            local nextAltMode := (MM_ActiveActionMode = "right_click") ? "swap_window" : "right_click"
            MM_PauseSessionTimeout(nextAltMode)
        } else if (!GetKeyState("Ctrl") && GetKeyState("Shift")) {
            MM_PauseSessionTimeout("hover")
        }
        return
    }

    local isModKey := (vk = 0xA2 || vk = 0xA3 || vk = 0x11
        || vk = 0xA4 || vk = 0xA5 || vk = 0x12
        || vk = 0xA0 || vk = 0xA1 || vk = 0x10
        || vk = 0x14 || vk = 0x09 || vk = 0x21 || vk = 0x22
        || vk = 0x23 || vk = 0x24)

    local chordAction := MM_GetActionChordMode(vk, false)
    if (chordAction != "") {
        if (isModKey || MM_ActiveActionMode = "click")
            MM_PauseSessionTimeout(chordAction)
        if (!isModKey && (chordAction = "right_click" || chordAction = "hover")
            && (GetKeyState("Alt") || GetKeyState("Alt", "P")))
            SendInput("{Blind}{vkE8}")
    } else if (!MM_TriggerModsStillReleasing && (GetKeyState("Ctrl") || GetKeyState("Alt"))) {
        return
    }

    if (isModKey)
        return

    ; Backspace Undo: restore badges smoothly without blinking
    if (vk = 0x08) {
        if (StrLen(UserInputBuffer) > 0) {
            UserInputBuffer := SubStr(UserInputBuffer, 1, StrLen(UserInputBuffer) - 1)
            MM_ApplyPrefixFilter()
        }
        return
    }

    if (vk < 0x41 || vk > 0x5A)
        return

    local letter := Chr(vk)
    UserInputBuffer .= letter

    if (!MM_ExactHintMap.Has(UserInputBuffer) && !MM_ValidPrefixMap.Has(UserInputBuffer)
        && MM_PendingColdMonitors.Length > 0) {
        MM_FlushPendingColdMonitors()
    }

    if (MM_ExactHintMap.Has(UserInputBuffer)) {
        local exactElement := MM_ExactHintMap[UserInputBuffer]
        local actionMode := MM_ActiveActionMode
        hook.Stop()
        Mousemaster_PerformAction(exactElement, actionMode)
        return
    }

    if (!MM_ValidPrefixMap.Has(UserInputBuffer)) {
        if (MM_TimeoutPaused) {
            ; While paused in a decision mode, don't kill the session on a typo — reset buffer and keep Escape-to-close!
            local badBuf := UserInputBuffer
            UserInputBuffer := ""
            MM_ApplyPrefixFilter()
            ToolTip("⚠️ Sem correspondência: " badBuf " (tente novamente ou Esc)", 200, 40)
            SetTimer(() => ToolTip(), -1500)
        } else {
            ToolTip("❌ Sem correspondência: " UserInputBuffer, 200, 40)
            SetTimer(() => ToolTip(), -1500)
            hook.Stop()
            Mousemaster_Deactivate()
        }
    } else {
        ; User started typing a valid hint prefix — stop the auto-vanish timer until completion or Escape
        if (!MM_TimeoutPaused) {
            MM_TimeoutPaused := true
            SetTimer(MM_OnSessionTimeout, 0)
        }
        ; Delta-only hide of non-matching badges — matching badges stay untouched with zero flicker
        MM_ApplyPrefixFilter()
    }
}

Mousemaster_OnEnd(hook) {
    if (hook.EndReason = "Stopped")
        return
    if (hook.EndReason = "EndKey" && hook.EndKey = "Escape") {
        Mousemaster_CancelSession()
        return
    } else if (hook.EndReason = "Timeout") {
        ToolTip("❌ Mousemaster Expirou", 200, 40)
        SetTimer(() => ToolTip(), -1500)
    }
    Mousemaster_Deactivate()
}

Mousemaster_Deactivate(keepCascade := false) {
    global MousemasterActive, MM_MonitorOverlays, UserInputBuffer, MM_InputHook, MM_DoubleTapArmed,
        MM_CascadePending, MM_DoubleTapTimer, MM_ActivateTimerFn, MM_SessionGen,
        MM_TimeoutPaused, MM_ActiveActionMode, MM_CapsPhysDown, MM_ShiftPhysDown, MM_CtrlPhysDown, MM_AltPhysDown,
        MM_TabPhysDown, MM_ConfirmHook

    MM_SessionGen++
    SetTimer(MM_OnSessionTimeout, 0)
    MM_StopColdMonitorQueue()
    MM_TimeoutPaused := false
    MM_ActiveActionMode := "click"
    MM_CapsPhysDown := false
    MM_ShiftPhysDown := false
    MM_CtrlPhysDown := false
    MM_AltPhysDown := false
    MM_TabPhysDown := false
    MM_HideModeBanner()

    if (MM_ActivateTimerFn) {
        SetTimer(MM_ActivateTimerFn, 0)
        MM_ActivateTimerFn := 0
    }

    if (MM_DoubleTapArmed) {
        MM_DoubleTapArmed := false
        if (MM_DoubleTapTimer) {
            SetTimer(MM_DoubleTapTimer, 0)
            MM_DoubleTapTimer := 0
        }
        MM_DoubleTap_HideOverlay()
    }

    if (!keepCascade) {
        if (MM_ConfirmHook && MM_ConfirmHook.InProgress) {
            try MM_ConfirmHook.Stop()
        }
        if (MM_CascadePending) {
            SetTimer(Mousemaster_CascadeRetrigger, 0)
            MM_CascadePending := false
        }
        MM_DisarmMouseCancelWatch()
        MM_UnbindEscape()
    }

    if (!MousemasterActive)
        return

    MousemasterActive := false
    UserInputBuffer := ""

    if (MM_InputHook && MM_InputHook.InProgress)
        MM_InputHook.Stop()

    for ov in MM_MonitorOverlays {
        if (ov.isShown)
            MM_HideMonitorOverlayFast(ov)
    }
}

; ==============================================================================
; Phase 3.5: Double-Tap Overlay Helpers
; ==============================================================================
MM_GetTopCenterPos(&outX, &outY, width, height, topMargin := 8) {
    local monLeft, monTop, monRight, monBottom
    MonitorGetWorkArea(MonitorGetPrimary(), &monLeft, &monTop, &monRight, &monBottom)
    outX := monLeft + ((monRight - monLeft) - width) // 2
    outY := monTop + topMargin
}

MM_ShowTopInputBox(Prompt, Title) {
    local ibW := 300, ibH := 88
    local ibX, ibY
    MM_GetTopCenterPos(&ibX, &ibY, ibW, ibH)
    return InputBox(Prompt, Title, "x" ibX " y" ibY " w" ibW " h" ibH)
}

MM_DoubleTap_ShowOverlay() {
    global MM_DoubleTapOverlayGui
    if (MM_DoubleTapOverlayGui) {
        MM_DoubleTapOverlayGui.Destroy()
        MM_DoubleTapOverlayGui := ""
    }
    MM_DoubleTapOverlayGui := Gui("+ToolWindow +AlwaysOnTop -Caption +E0x20 -DPIScale", "MM_DoubleTapOverlay")
    MM_DoubleTapOverlayGui.BackColor := "2980B9"
    WinSetTransColor("2980B9", MM_DoubleTapOverlayGui.Hwnd)
    MM_DoubleTapOverlayGui.SetFont("s11 w700 cWhite", "Segoe UI")
    local ovlW := 280, ovlH := 36
    MM_DoubleTapOverlayGui.Add("Text", "x12 y8 w256 h20 0x200 Background2980B9 Center",
        "🔍 Double-tap for text selection")
    local ovlX, ovlY
    MM_GetTopCenterPos(&ovlX, &ovlY, ovlW, ovlH)
    MM_DoubleTapOverlayGui.Show("NoActivate x" ovlX " y" ovlY " w" ovlW " h" ovlH)
}

MM_DoubleTap_HideOverlay() {
    global MM_DoubleTapOverlayGui
    if (MM_DoubleTapOverlayGui) {
        MM_DoubleTapOverlayGui.Destroy()
        MM_DoubleTapOverlayGui := ""
    }
}

; ==============================================================================
; Phase 4.5: Double-Tap Text Selection Macro (Active Window Scoped)
; ==============================================================================
MM_OnTriggerDoubleTapSearch(wParam, lParam, msg, hwnd) {
    global ActiveWinID
    if (wParam && DllCall("IsWindow", "ptr", wParam)) {
        ActiveWinID := wParam
    } else {
        try ActiveWinID := WinGetID("A")
        catch {
            ActiveWinID := 0
        }
    }
    SetTimer(Mousemaster_ExecuteDoubleTapSearch, -1)
    return 1
}

Mousemaster_ExecuteDoubleTapSearch() {
    global ActiveWinID

    if (!ActiveWinID || !WinExist("ahk_id " ActiveWinID)) {
        ToolTip("❌ Target window no longer exists.", 200, 40)
        SetTimer(() => ToolTip(), -2000)
        return
    }

    local startSeq := ""
    local endSeq := ""
    local ibResult := 0

    ibResult := MM_ShowTopInputBox("Enter the START letters of the target text range:", "Double-Tap — Start Text")
    if (ibResult.Result = "Cancel")
        return
    startSeq := Trim(ibResult.Value)
    if (startSeq = "") {
        ToolTip("❌ Start text cannot be empty.", 200, 40)
        SetTimer(() => ToolTip(), -2000)
        return
    }

    ibResult := MM_ShowTopInputBox("Enter the END letters of the target text range:", "Double-Tap — End Text")
    if (ibResult.Result = "Cancel")
        return
    endSeq := Trim(ibResult.Value)
    if (endSeq = "") {
        ToolTip("❌ End text cannot be empty.", 200, 40)
        SetTimer(() => ToolTip(), -2000)
        return
    }

    local clipSaved := ""
    try clipSaved := ClipboardAll()

    local foundResult := ""
    local extractionSuccess := false

    try {
        WinActivate("ahk_id " ActiveWinID)
        if !WinWaitActive("ahk_id " ActiveWinID, , 0.5) {
            ToolTip("❌ Target window did not activate in time.", 200, 40)
            SetTimer(() => ToolTip(), -2000)
            return
        }
        Send("^a")
        Sleep(80)
        local seqBefore := DllCall("GetClipboardSequenceNumber", "uint")
        Send("^c")

        local deadline := A_TickCount + 2000
        local changed := false
        while (A_TickCount < deadline) {
            local seqNow := DllCall("GetClipboardSequenceNumber", "uint")
            if (seqNow && seqNow != seqBefore) {
                changed := true
                break
            }
            Sleep(20)
        }
        if (!changed) {
            ToolTip("❌ Clipboard capture timed out.", 200, 40)
            SetTimer(() => ToolTip(), -2000)
            return
        }

        local fullText := A_Clipboard
        if (Trim(fullText) = "") {
            ToolTip("❌ No text content found in active window.", 200, 40)
            SetTimer(() => ToolTip(), -2000)
            return
        }

        local searchPos := 1
        local maxAttempts := 4
        loop maxAttempts {
            local startAt := InStr(fullText, startSeq, , searchPos)
            if (!startAt) {
                ToolTip("❌ Start text '" startSeq "' not found.", 200, 40)
                SetTimer(() => ToolTip(), -2000)
                return
            }

            local endAt := InStr(fullText, endSeq, , startAt + StrLen(startSeq))
            if (endAt) {
                foundResult := SubStr(fullText, startAt, endAt + StrLen(endSeq) - startAt)
                break
            }
            searchPos := startAt + 1
        }

        if (foundResult = "") {
            ToolTip("❌ End text '" endSeq "' not found after any start occurrence.", 200, 40)
            SetTimer(() => ToolTip(), -2000)
            return
        }

        if (StrLen(foundResult) < 3) {
            ToolTip("❌ Extracted text too short (" StrLen(foundResult) " chars).", 200, 40)
            SetTimer(() => ToolTip(), -2000)
            return
        }

        extractionSuccess := true

    } finally {
        try A_Clipboard := clipSaved
    }

    if (extractionSuccess) {
        A_Clipboard := foundResult
        Sleep(60)
        WinActivate("ahk_id " ActiveWinID)
        if !WinWaitActive("ahk_id " ActiveWinID, , 0.5)
            return
        Send("{Escape}")
        Sleep(45)

        local isMonacoEditor := false
        try {
            local procName := WinGetProcessName("ahk_id " ActiveWinID)
            if (procName = "Cursor.exe" || procName = "Code.exe"
                || procName = "Antigravity IDE.exe" || procName = "Antigravity.exe")
                isMonacoEditor := true
        }

        if (isMonacoEditor) {
            Send("^f")
            Sleep(80)
            Send("^v")
            Sleep(120)
            try {
                local mmUia := UIA_Browser("ahk_id " ActiveWinID)
                if (mmUia) {
                    local findCheckbox := mmUia.FindFirst({
                        Type: 50002,
                        Name: "Find in Selection (Alt+L)"
                    })
                    if (!findCheckbox) {
                        findCheckbox := mmUia.FindFirst({
                            Type: 50002,
                            Name: "Find in Selection"
                        })
                    }
                    if (findCheckbox) {
                        findCheckbox.Click()
                        Sleep(60)
                    }
                }
            } catch {
                Send("!l")
            }
            Send("{Escape}")
        } else {
            Send("^f")
            Sleep(80)
            Send("^v")
            Sleep(80)
        }

        ToolTip("✅ Texto capturado (" StrLen(foundResult) " chars)", 200, 40)
        SetTimer(() => ToolTip(), -2000)
    }
}

; ==============================================================================
; Phase 5: Cross-Monitor Action Execution & Cascade Loop
; ==============================================================================
MM_ReleaseModifiersForAction() {
    SendInput("{Blind}{vkE8}{LCtrl Up}{RCtrl Up}{LShift Up}{RShift Up}{LAlt Up}{RAlt Up}")
}

MM_SendCtrlChord(keyChar) {
    ; Clear logical Shift/Alt/Ctrl first so a still-held Shift (Shift 2x) never turns ^c into ^+c (Copy as path / DevTools)
    SendInput("{Blind}{vkE8}{LCtrl Up}{RCtrl Up}{LShift Up}{RShift Up}{LAlt Up}{RAlt Up}")
    Sleep(15)
    SendInput("{LCtrl down}")
    Sleep(25)
    SendInput("{Blind}{" keyChar " down}")
    Sleep(18)
    SendInput("{Blind}{" keyChar " up}")
    Sleep(20)
    SendInput("{LCtrl up}")
}

MM_WaitClipboardChange(seqBefore, timeoutMs := 220) {
    global MM_CancelRequested, MM_CascadePending
    local deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        if (MM_CancelRequested || !MM_CascadePending)
            return false
        local seqNow := DllCall("user32\GetClipboardSequenceNumber", "uint")
        if (seqNow && seqNow != seqBefore)
            return true
        Sleep(20)
    }
    local seqFinal := DllCall("user32\GetClipboardSequenceNumber", "uint")
    return (seqFinal && seqFinal != seqBefore)
}

; Condition-based bounded foreground check before injecting ^v/^c/^x across monitors (efficiency-canon §2/§9)
MM_WaitTargetForegroundForPaste(targetHwnd, timeoutMs := 360) {
    global MM_CancelRequested, MM_CascadePending
    if (!targetHwnd || !DllCall("user32\IsWindow", "ptr", targetHwnd, "int"))
        return false

    local rootTarget := DllCall("user32\GetAncestor", "ptr", targetHwnd, "uint", 2, "ptr")
    if (!rootTarget)
        rootTarget := targetHwnd

    local startTick := A_TickCount
    local deadline := startTick + timeoutMs
    local nudgedActivate := false

    while (A_TickCount < deadline) {
        if (MM_CancelRequested || !MM_CascadePending)
            return false

        local fg := DllCall("user32\GetForegroundWindow", "ptr")
        if (fg = rootTarget || fg = targetHwnd)
            return true

        ; Accept only an actual Win32 owner/owned popup relationship (never same-PID sibling windows!)
        if (fg) {
            local fgOwner := DllCall("user32\GetWindow", "ptr", fg, "uint", 4, "ptr")
            local targetOwner := DllCall("user32\GetWindow", "ptr", rootTarget, "uint", 4, "ptr")
            if (fgOwner = rootTarget || targetOwner = fg)
                return true
        }

        ; If physical click alone hasn't transferred cross-monitor foreground after 75ms, assist deterministically
        if (!nudgedActivate && (A_TickCount - startTick) >= 75) {
            nudgedActivate := true
            local exStyle := DllCall("user32\GetWindowLongPtrW", "ptr", rootTarget, "int", -20, "ptr")
            if !(exStyle & 0x08000000) {
                try WinActivate("ahk_id " rootTarget)
            }
        }
        Sleep(15)
    }

    local finalFg := DllCall("user32\GetForegroundWindow", "ptr")
    return (finalFg = rootTarget || finalFg = targetHwnd)
}

MM_TriggerFocusModeForWindow(targetHwnd := 0) {
    local prevDetect := A_DetectHiddenWindows
    local prevMatch := A_TitleMatchMode
    DetectHiddenWindows(true)
    SetTitleMatchMode(2)
    local skHwnd := 0
    try {
        skHwnd := WinExist("Shift keys.ahk ahk_class AutoHotkey")
        if (!skHwnd)
            skHwnd := WinExist("Utils.ahk ahk_class AutoHotkey")
    } finally {
        DetectHiddenWindows(prevDetect)
        SetTitleMatchMode(prevMatch)
    }
    if (skHwnd) {
        if (DllCall("user32\PostMessageW", "ptr", skHwnd, "uint", 0x8020, "uptr", targetHwnd, "ptr", 0, "int"))
            return true
    }
    SendLevel(1)
    try SendInput("#!+y")
    finally SendLevel(0)
    return false
}

MM_SwapWindowSlotsWithWM(srcHwnd, dstHwnd) {
    if (!srcHwnd || !dstHwnd || srcHwnd = dstHwnd)
        return false
    local prevDetect := A_DetectHiddenWindows
    local prevMatch := A_TitleMatchMode
    DetectHiddenWindows(true)
    SetTitleMatchMode(2)
    local wmHwnd := 0
    try wmHwnd := WinExist("WindowManagement.ahk ahk_class AutoHotkey")
    finally {
        DetectHiddenWindows(prevDetect)
        SetTitleMatchMode(prevMatch)
    }
    if (!wmHwnd)
        return false
    try {
        local smRes := 0
        local ok := DllCall("user32\SendMessageTimeoutW", "ptr", wmHwnd, "uint", 0x8021,
            "uptr", srcHwnd, "ptr", dstHwnd, "uint", 0x0002, "uint", 3000, "uptr*", &smRes, "ptr")
        return !!(ok && smRes = 1)
    } catch {
        return false
    }
}

MM_TryScrollToEdgeAtPoint(cx, cy, toTop) {
    try {
        local el := UIA.ElementFromPoint(cx, cy, , false)
        local targetPct := toTop ? 0.0 : 100.0
        loop 14 {
            if (!el)
                break
            try {
                if (el.IsScrollPatternAvailable && el.ScrollVerticallyScrollable) {
                    local sp := el.ScrollPattern
                    sp.SetScrollPercent(targetPct, -1)
                    local afterPct := sp.VerticalScrollPercent
                    if (afterPct >= 0 && Abs(afterPct - targetPct) <= 5)
                        return true
                }
            } catch {
            }
            try el := el.Parent
            catch {
                break
            }
        }
    } catch {
    }
    return false
}

MM_FocusScrollContainerAtPoint(cx, cy) {
    ; Place keyboard focus inside the vertically scrollable container under (cx, cy) WITHOUT clicking
    ; so repeated physical PgUp/PgDn/Home/End keep scrolling that exact container after Mousemaster closes.
    try {
        local el := UIA.ElementFromPoint(cx, cy, , false)
        if (!el)
            return false

        local scrollEl := ""
        local highestFocusInScroll := ""
        local docEl := ""
        local anyFocusEl := ""
        local walk := el

        loop 14 {
            if (!walk)
                break
            local wType := 0
            local wKf := false
            local wSp := false
            local wVs := false
            try wType := walk.Type
            try wKf := !!walk.IsKeyboardFocusable
            try wSp := !!walk.IsScrollPatternAvailable
            if (wSp) {
                try wVs := !!walk.ScrollVerticallyScrollable
            }

            if (wType = 50030 && !docEl)
                docEl := walk
            if (wKf && wType != 50004 && wType != 50003 && wType != 50032 && !anyFocusEl)
                anyFocusEl := walk

            if (wSp && wVs) {
                scrollEl := walk
                break
            }
            if (wKf && wType != 50004 && wType != 50003 && wType != 50032)
                highestFocusInScroll := walk

            try walk := walk.Parent
            catch {
                break
            }
        }

        if (scrollEl) {
            local scrollKf := false
            try scrollKf := !!scrollEl.IsKeyboardFocusable
            if (scrollKf) {
                try {
                    scrollEl.SetFocus()
                    return true
                } catch {
                }
            }
            if (highestFocusInScroll) {
                try {
                    highestFocusInScroll.SetFocus()
                    return true
                } catch {
                }
            }
            try {
                scrollEl.SetFocus()
                if (scrollEl.HasKeyboardFocus)
                    return true
            } catch {
            }
            try {
                local cond := UIA.CreateAndCondition(
                    UIA.CreatePropertyCondition(30009, true),
                    UIA.CreatePropertyCondition(30022, false)
                )
                local found := scrollEl.FindAll(cond)
                local limit := Min(found.Length, 30)
                loop limit {
                    local cand := found[A_Index]
                    local cType := 0
                    try cType := cand.Type
                    if (cType != 50004 && cType != 50003 && cType != 50032) {
                        try {
                            cand.SetFocus()
                            return true
                        } catch {
                        }
                    }
                }
            } catch {
            }
        }

        if (docEl) {
            try {
                docEl.SetFocus()
                return true
            } catch {
            }
        }
        if (anyFocusEl) {
            try {
                anyFocusEl.SetFocus()
                return true
            } catch {
            }
        }
    } catch {
    }
    return false
}

MM_CancelExplorerInlineRenameIfActive(rootTarget) {
    if (!rootTarget || !DllCall("user32\IsWindow", "ptr", rootTarget, "int"))
        return false
    local winCls := ""
    try winCls := WinGetClass("ahk_id " rootTarget)
    catch {
        return false
    }
    if (winCls != "CabinetWClass" && winCls != "ExploreWClass")
        return false
    try {
        local focused := UIA.GetFocusedElement()
        if (!focused || focused.Type != 50004)
            return false
        local isRenameEdit := false
        local walk := focused
        loop 3 {
            if (!walk)
                break
            local wType := 0
            local wCls := ""
            try wType := walk.Type
            try wCls := walk.ClassName
            if (wType = 50007 || wCls = "UIItemsView") {
                isRenameEdit := true
                break
            }
            try walk := walk.Parent
            catch {
                break
            }
        }
        if (!isRenameEdit)
            return false
        local editHwnd := 0
        try editHwnd := focused.NativeWindowHandle
        if (!editHwnd) {
            try editHwnd := ControlGetFocus("ahk_id " rootTarget)
        }
        if (editHwnd) {
            ; Direct PostMessage bypasses AHK keyboard hooks so Mousemaster_CancelSession is never triggered
            DllCall("user32\PostMessageW", "ptr", editHwnd, "uint", 0x0100, "uptr", 0x1B, "ptr", 0x00010001)
            DllCall("user32\PostMessageW", "ptr", editHwnd, "uint", 0x0101, "uptr", 0x1B, "ptr", 0xC0010001)
            Sleep(35)
            return true
        }
    } catch {
    }
    return false
}

MM_TrySelectTargetItemSafely(cx, cy, rootTarget, &outItemName) {
    outItemName := ""
    if (!rootTarget || !DllCall("user32\IsWindow", "ptr", rootTarget, "int"))
        return false
    local winCls := ""
    try winCls := WinGetClass("ahk_id " rootTarget)
    catch {
        return false
    }

    ; Case A: Windows File Explorer — select ListItem via UIA COM instead of clicking System.ItemNameDisplay
    ; so Explorer NEVER triggers its ~500ms inline filename-rename box!
    if (winCls = "CabinetWClass" || winCls = "ExploreWClass") {
        MM_CancelExplorerInlineRenameIfActive(rootTarget)
        try {
            local el := UIA.ElementFromPoint(cx, cy, , false)
            local itemEl := ""
            local walk := el
            loop 4 {
                if (!walk)
                    break
                local wType := 0
                try wType := walk.Type
                if (wType = 50007) {
                    local hasSel := false
                    try hasSel := !!walk.IsSelectionItemPatternAvailable
                    if (hasSel) {
                        itemEl := walk
                        break
                    }
                } else if (wType = 50024 && outItemName = "") {
                    try outItemName := walk.Name
                }
                try walk := walk.Parent
                catch {
                    break
                }
            }
            if (itemEl) {
                try outItemName := itemEl.Name
                local selectedOk := false
                try {
                    itemEl.SelectionItemPattern.Select()
                    itemEl.SetFocus()
                    selectedOk := !!itemEl.SelectionItemPattern.IsSelected
                } catch {
                    selectedOk := false
                }
                if (!selectedOk) {
                    ; Fallback: click the left file-icon edge (strictly left of filename text, never enters rename)
                    local rc := itemEl.BoundingRectangle
                    local safeX := rc.l + 10
                    local safeY := (rc.t + rc.b) // 2
                    MM_ReleaseModifiersForAction()
                    Sleep(12)
                    DllCall("user32\SetCursorPos", "int", safeX, "int", safeY)
                    Sleep(18)
                    DllCall("user32\mouse_event", "uint", 0x0002, "int", 0, "int", 0, "uint", 0, "uptr", 0)
                    Sleep(18)
                    DllCall("user32\mouse_event", "uint", 0x0004, "int", 0, "int", 0, "uint", 0, "uptr", 0)
                }
                DllCall("user32\SetCursorPos", "int", cx, "int", cy)
                return true
            }
        } catch {
        }
        return false
    }

    ; Case B: Antigravity IDE / VS Code / Cursor — grab TreeItem name for delete confirm, let normal click focus ListService
    if (winCls = "Chrome_WidgetWin_1") {
        local exe := MM_GetProcessNameFast(rootTarget)
        if (exe = "code.exe" || exe = "antigravity ide.exe" || exe = "antigravity.exe" || exe = "cursor.exe") {
            try {
                local el := UIA.ElementFromPoint(cx, cy, , false)
                local walk := el
                loop 3 {
                    if (!walk)
                        break
                    local wType := 0
                    try wType := walk.Type
                    if (wType = 50024) {
                        try outItemName := walk.Name
                        break
                    }
                    try walk := walk.Parent
                    catch {
                        break
                    }
                }
            } catch {
            }
        }
    }
    return false
}

MM_ConfirmDeletePrompt(monOrd := 0, itemName := "") {
    global MM_ConfirmHook, MM_CancelRequested, MM_CascadePending

    local promptText := "🗑️  CONFIRMAR EXCLUSÃO?   [Y / Enter] Sim   ·   [N / Esc] Não"
    if (itemName != "") {
        local displayName := (StrLen(itemName) > 36) ? (SubStr(itemName, 1, 35) "…") : itemName
        promptText := "🗑️  DELETAR `"" displayName "`"?   [Y / Enter] Sim   ·   [N / Esc] Não"
    }
    MM_ShowBannerOnMonitor(promptText, "C0392B", monOrd)
    local hook := InputHook("T8")
    hook.KeyOpt("{All}", "S")
    hook.KeyOpt("{Enter}{Escape}yn", "ES")
    MM_ConfirmHook := hook
    local result := "cancel"
    try {
        hook.Start()
        hook.Wait()
        if (MM_CancelRequested || !MM_CascadePending) {
            result := "cancel"
        } else if (hook.EndReason = "EndKey") {
            local ek := StrLower(hook.EndKey)
            if (ek = "y" || ek = "enter")
                result := "yes"
            else if (ek = "n")
                result := "no"
            else
                result := "cancel"
        } else {
            result := "cancel"
        }
    } finally {
        if (hook.InProgress)
            try hook.Stop()
        MM_ConfirmHook := ""
        MM_HideModeBanner()
    }
    return result
}

Mousemaster_PerformAction(elementObject, actionMode := "click") {
    global ActiveWinID, MM_CascadePending, Mousemaster_CascadeDelayMs, MM_CancelRequested, MM_WindowScanCache,
        Mousemaster_PageWheelNotches, MM_PerformingAction, MM_HoverRecenterTimerFn

    MM_SetPerMonitorDpi()

    MM_DisarmMouseCancelWatch()
    MM_CascadePending := true
    MM_CancelRequested := false
    MM_BindEscape()

    local prevActiveWinID := ActiveWinID
    local targetHwnd := elementObject.hwnd
    ActiveWinID := targetHwnd
    if (targetHwnd && MM_WindowScanCache.Has(targetHwnd))
        MM_WindowScanCache.Delete(targetHwnd)

    Mousemaster_Deactivate(true)

    if (MM_CancelRequested || !MM_CascadePending)
        return

    local cx := elementObject.cx
    local cy := elementObject.cy

    MM_PerformingAction := true
    try {
    if (actionMode = "click") {
        DllCall("user32\SetCursorPos", "int", cx, "int", cy)
        Sleep(18)

        if (MM_CancelRequested || !MM_CascadePending)
            return

        DllCall("user32\mouse_event", "uint", 0x0002, "int", 0, "int", 0, "uint", 0, "uptr", 0)
        Sleep(16)
        DllCall("user32\mouse_event", "uint", 0x0004, "int", 0, "int", 0, "uint", 0, "uptr", 0)
    } else if (actionMode = "double_click") {
        MM_ReleaseModifiersForAction()
        DllCall("user32\SetCursorPos", "int", cx, "int", cy)
        Sleep(18)

        if (MM_CancelRequested || !MM_CascadePending)
            return

        DllCall("user32\mouse_event", "uint", 0x0002, "int", 0, "int", 0, "uint", 0, "uptr", 0)
        Sleep(16)
        DllCall("user32\mouse_event", "uint", 0x0004, "int", 0, "int", 0, "uint", 0, "uptr", 0)
        Sleep(40)
        DllCall("user32\mouse_event", "uint", 0x0002, "int", 0, "int", 0, "uint", 0, "uptr", 0)
        Sleep(16)
        DllCall("user32\mouse_event", "uint", 0x0004, "int", 0, "int", 0, "uint", 0, "uptr", 0)
    } else if (actionMode = "right_click") {
        MM_ReleaseModifiersForAction()
        DllCall("user32\SetCursorPos", "int", cx, "int", cy)
        Sleep(18)

        if (MM_CancelRequested || !MM_CascadePending)
            return

        DllCall("user32\mouse_event", "uint", 0x0008, "int", 0, "int", 0, "uint", 0, "uptr", 0)
        Sleep(16)
        DllCall("user32\mouse_event", "uint", 0x0010, "int", 0, "int", 0, "uint", 0, "uptr", 0)
    } else if (actionMode = "middle_click") {
        MM_ReleaseModifiersForAction()
        DllCall("user32\SetCursorPos", "int", cx, "int", cy)
        Sleep(18)

        if (MM_CancelRequested || !MM_CascadePending)
            return

        DllCall("user32\mouse_event", "uint", 0x0020, "int", 0, "int", 0, "uint", 0, "uptr", 0)
        Sleep(16)
        DllCall("user32\mouse_event", "uint", 0x0040, "int", 0, "int", 0, "uint", 0, "uptr", 0)
    } else if (actionMode = "page_up" || actionMode = "page_down") {
        local rootTarget := targetHwnd ? DllCall("user32\GetAncestor", "ptr", targetHwnd, "uint", 2, "ptr") : 0
        if (!rootTarget)
            rootTarget := targetHwnd
        if (rootTarget && DllCall("user32\GetForegroundWindow", "ptr") != rootTarget) {
            local exStyle := DllCall("user32\GetWindowLongPtrW", "ptr", rootTarget, "int", -20, "ptr")
            if !(exStyle & 0x08000000) {
                try WinActivate("ahk_id " rootTarget)
                MM_WaitTargetForegroundForPaste(rootTarget, 300)
            }
        }

        MM_ReleaseModifiersForAction()
        DllCall("user32\SetCursorPos", "int", cx, "int", cy)
        Sleep(20)

        if (MM_CancelRequested || !MM_CascadePending)
            return

        local wheelDelta := (actionMode = "page_up") ? 120 : -120
        loop Mousemaster_PageWheelNotches {
            if (MM_CancelRequested || !MM_CascadePending)
                return
            DllCall("user32\mouse_event", "uint", 0x0800, "int", 0, "int", 0, "int", wheelDelta, "uptr", 0)
            if (A_Index < Mousemaster_PageWheelNotches)
                Sleep(10)
        }
        Sleep(35)
        if (!MM_CancelRequested && MM_CascadePending)
            MM_FocusScrollContainerAtPoint(cx, cy)
    } else if (actionMode = "scroll_top" || actionMode = "scroll_bottom") {
        local rootTarget := targetHwnd ? DllCall("user32\GetAncestor", "ptr", targetHwnd, "uint", 2, "ptr") : 0
        if (!rootTarget)
            rootTarget := targetHwnd
        if (rootTarget && DllCall("user32\GetForegroundWindow", "ptr") != rootTarget) {
            local exStyle := DllCall("user32\GetWindowLongPtrW", "ptr", rootTarget, "int", -20, "ptr")
            if !(exStyle & 0x08000000) {
                try WinActivate("ahk_id " rootTarget)
                MM_WaitTargetForegroundForPaste(rootTarget, 300)
            }
        }

        MM_ReleaseModifiersForAction()
        DllCall("user32\SetCursorPos", "int", cx, "int", cy)
        Sleep(20)

        if (MM_CancelRequested || !MM_CascadePending)
            return

        local toTop := (actionMode = "scroll_top")
        if (!MM_TryScrollToEdgeAtPoint(cx, cy, toTop)) {
            local edgeDelta := toTop ? 1200 : -1200
            loop 20 {
                if (MM_CancelRequested || !MM_CascadePending)
                    return
                DllCall("user32\mouse_event", "uint", 0x0800, "int", 0, "int", 0, "int", edgeDelta, "uptr", 0)
                if (A_Index < 20)
                    Sleep(4)
            }
        }
        Sleep(35)
        if (!MM_CancelRequested && MM_CascadePending)
            MM_FocusScrollContainerAtPoint(cx, cy)
    } else if (actionMode = "click_paste" || actionMode = "click_copy" || actionMode = "click_cut" || actionMode = "click_delete") {
        local rootTarget := targetHwnd ? DllCall("user32\GetAncestor", "ptr", targetHwnd, "uint", 2, "ptr") : 0
        if (!rootTarget)
            rootTarget := targetHwnd

        ; Pre-activate inactive target window so WM_MOUSEACTIVATE never eats the single selection click
        local wasForeground := (rootTarget && DllCall("user32\GetForegroundWindow", "ptr") = rootTarget)
        if (rootTarget && !wasForeground) {
            local exStyle := DllCall("user32\GetWindowLongPtrW", "ptr", rootTarget, "int", -20, "ptr")
            if !(exStyle & 0x08000000) {
                try WinActivate("ahk_id " rootTarget)
                MM_WaitTargetForegroundForPaste(rootTarget, 300)
                Sleep(25)
            }
        }

        if (MM_CancelRequested || !MM_CascadePending)
            return

        local selectedItemName := ""
        local selectedViaUia := MM_TrySelectTargetItemSafely(cx, cy, rootTarget, &selectedItemName)
        if (!selectedViaUia) {
            MM_ReleaseModifiersForAction()
            Sleep(12) ; prevent lingering Ctrl/Shift from turning the click into Ctrl+Click or Shift+Click
            DllCall("user32\SetCursorPos", "int", cx, "int", cy)
            Sleep(18)

            if (MM_CancelRequested || !MM_CascadePending)
                return

            DllCall("user32\mouse_event", "uint", 0x0002, "int", 0, "int", 0, "uint", 0, "uptr", 0)
            Sleep(18)
            DllCall("user32\mouse_event", "uint", 0x0004, "int", 0, "int", 0, "uint", 0, "uptr", 0)
        }

        if (MM_WaitTargetForegroundForPaste(rootTarget, 360)) {
            local settleMs := selectedViaUia ? 50 : ((actionMode = "click_paste") ? 45 : 95)
            Sleep(settleMs) ; let clicked Explorer item / IDE tree / Edit commit selection before chord
            if (MM_CancelRequested || !MM_CascadePending)
                return
            if (actionMode = "click_paste") {
                MM_CancelExplorerInlineRenameIfActive(rootTarget)
                MM_SendCtrlChord("v")
            } else if (actionMode = "click_delete") {
                local confirmRes := MM_ConfirmDeletePrompt(elementObject.monOrd, selectedItemName)
                if (confirmRes = "yes") {
                    if (MM_WaitTargetForegroundForPaste(rootTarget, 250)) {
                        MM_CancelExplorerInlineRenameIfActive(rootTarget)
                        ; Explicitly release Shift/Ctrl/Alt so Delete NEVER turns into permanent Shift+Delete!
                        SendInput("{Blind}{vkE8}{LCtrl Up}{RCtrl Up}{LShift Up}{RShift Up}{LAlt Up}{RAlt Up}")
                        Sleep(15)
                        SendInput("{Delete down}")
                        Sleep(18)
                        SendInput("{Delete up}")
                        if (!MM_CancelRequested) {
                            ToolTip("🗑️ Deletado", 200, 40)
                            SetTimer(() => ToolTip(), -1500)
                        }
                    }
                } else if (confirmRes = "no") {
                    if (!MM_CancelRequested) {
                        ToolTip("❌ Exclusão cancelada", 200, 40)
                        SetTimer(() => ToolTip(), -1500)
                    }
                } else {
                    if (!MM_CancelRequested)
                        Mousemaster_CancelSession()
                    return
                }
            } else {
                MM_CancelExplorerInlineRenameIfActive(rootTarget)
                local keyChar := (actionMode = "click_copy") ? "c" : "x"
                local seqBefore := DllCall("user32\GetClipboardSequenceNumber", "uint")
                MM_SendCtrlChord(keyChar)
                local changed := MM_WaitClipboardChange(seqBefore, 220)
                if (!changed && !MM_CancelRequested && MM_CascadePending) {
                    Sleep(50)
                    MM_SendCtrlChord(keyChar) ; retry chord once without re-clicking (never trigger double-click!)
                    changed := MM_WaitClipboardChange(seqBefore, 220)
                }
                if (!MM_CancelRequested) {
                    if (changed)
                        ToolTip((actionMode = "click_copy") ? "📄 Copiado" : "✂️ Recortado", 200, 40)
                    else
                        ToolTip((actionMode = "click_copy") ? "⚠️ Nada copiado" : "⚠️ Nada recortado", 200, 40)
                    SetTimer(() => ToolTip(), -1500)
                }
            }
        } else if (!MM_CancelRequested) {
            local verb := (actionMode = "click_paste") ? "colar" : (actionMode = "click_copy") ? "copiar" : (actionMode = "click_cut") ? "recortar" : "deletar"
            ToolTip("⚠️ Janela destino não focou a tempo p/ " verb, 200, 40)
            SetTimer(() => ToolTip(), -2000)
        }
    } else if (actionMode = "hover") {
        SendInput("{Blind}{vkE8}")
        if (targetHwnd && DllCall("user32\GetForegroundWindow", "ptr") != targetHwnd) {
            local exStyle := DllCall("user32\GetWindowLongPtrW", "ptr", targetHwnd, "int", -20, "ptr")
            if !(exStyle & 0x08000000) {
                try WinActivate("ahk_id " targetHwnd)
                Sleep(60)
            }
        }
        DllCall("user32\SetCursorPos", "int", cx, "int", cy)
        MM_HoverRecenterTimerFn := () => MM_HoverRecenterTick(cx, cy)
        SetTimer(MM_HoverRecenterTimerFn, -70)
    } else if (actionMode = "hover_focus") {
        MM_ReleaseModifiersForAction()
        local rootTarget := targetHwnd ? DllCall("user32\GetAncestor", "ptr", targetHwnd, "uint", 2, "ptr") : 0
        if (!rootTarget)
            rootTarget := targetHwnd
        if (rootTarget && DllCall("user32\GetForegroundWindow", "ptr") != rootTarget) {
            local exStyle := DllCall("user32\GetWindowLongPtrW", "ptr", rootTarget, "int", -20, "ptr")
            if !(exStyle & 0x08000000) {
                try WinActivate("ahk_id " rootTarget)
                MM_WaitTargetForegroundForPaste(rootTarget, 300)
            }
        }
        DllCall("user32\SetCursorPos", "int", cx, "int", cy)
        MM_HoverRecenterTimerFn := () => MM_HoverRecenterTick(cx, cy)
        SetTimer(MM_HoverRecenterTimerFn, -70)
        MM_TriggerFocusModeForWindow(rootTarget)
    } else if (actionMode = "swap_window") {
        MM_ReleaseModifiersForAction()
        local srcHwnd := prevActiveWinID ? prevActiveWinID : DllCall("user32\GetForegroundWindow", "ptr")
        local srcRoot := srcHwnd ? DllCall("user32\GetAncestor", "ptr", srcHwnd, "uint", 2, "ptr") : 0
        if (!srcRoot)
            srcRoot := srcHwnd
        local dstRoot := targetHwnd ? DllCall("user32\GetAncestor", "ptr", targetHwnd, "uint", 2, "ptr") : 0
        if (!dstRoot)
            dstRoot := targetHwnd
        if (!srcRoot || !dstRoot || srcRoot = dstRoot) {
            if (!MM_CancelRequested) {
                ToolTip("ℹ️ Mesma janela — nada para trocar", 200, 40)
                SetTimer(() => ToolTip(), -1500)
            }
        } else {
            local swappedOk := MM_SwapWindowSlotsWithWM(srcRoot, dstRoot)
            MM_WindowScanCache := Map()
            ActiveWinID := srcRoot
            if (!swappedOk && !MM_CancelRequested) {
                ToolTip("⚠️ Não foi possível trocar as janelas", 200, 40)
                SetTimer(() => ToolTip(), -1500)
            }
        }
    }
    } finally {
        MM_PerformingAction := false
    }

    if (MM_CancelRequested || !MM_CascadePending)
        return

    if (actionMode != "hover" && actionMode != "hover_focus")
        MM_ArmMouseCancelWatch()

    SetTimer(Mousemaster_CascadeRetrigger, -Mousemaster_CascadeDelayMs)
}

Mousemaster_CascadeRetrigger() {
    global MousemasterActive, MM_DoubleTapArmed, MM_CascadePending, ActiveWinID, MM_CancelRequested, MM_WindowScanCache

    if (!MM_CascadePending)
        return

    MM_SetPerMonitorDpi()

    if (MM_CancelRequested) {
        MM_CascadePending := false
        MM_UnbindEscape()
        return
    }

    if (MousemasterActive || MM_DoubleTapArmed) {
        MM_CascadePending := false
        return
    }

    local currentWinID := 0
    try currentWinID := WinGetID("A")
    catch {
        currentWinID := 0
    }
    if (currentWinID) {
        ActiveWinID := currentWinID
        if (MM_WindowScanCache.Has(currentWinID))
            MM_WindowScanCache.Delete(currentWinID)
    }

    Mousemaster_Activate(ActiveWinID, true)
}

; ==============================================================================
; Phase 6: Zero-Leak Escape Fortress (Kernel Event + Top-Slot Hook + Key-Up Swallow)
; ==============================================================================
MM_OnCrossProcessCancel(wParam, lParam, msg, hwnd) {
    SetTimer(Mousemaster_CancelSession, -1)
    return 1
}

MM_SwallowEscape(*) {
    ; Intentionally swallow Escape key-repeat and key-up so nothing behind Mousemaster receives it
}

Mousemaster_CancelSession(*) {
    global MM_CancelRequested, MousemasterActive, MM_CascadePending, MM_DoubleTapArmed
    if (!MousemasterActive && !MM_CascadePending && !MM_DoubleTapArmed) {
        MM_UnbindEscape()
        return
    }
    MM_CancelRequested := true
    Mousemaster_Deactivate(false)
    ToolTip("❌ Mousemaster Cancelado", 200, 40)
    SetTimer(() => ToolTip(), -1500)
}

MM_ClearEscapeSentinels() {
    global MM_SentinelOpenFile, MM_SentinelCloseReqFile
    try FileDelete(MM_SentinelOpenFile)
    try FileDelete(MM_SentinelCloseReqFile)
}

MM_BindEscape() {
    global MM_EscapeBound, MM_EscPollPrev, MM_InputHook, MM_SessionEventHandle,
        MM_EscSwallowActive, MM_EscSwallowReleaseTick

    ; Cancel any trailing Escape-swallow window from a previous session
    if (MM_EscSwallowActive) {
        MM_EscSwallowActive := false
        MM_EscSwallowReleaseTick := 0
        SetTimer(MM_EscapeSwallowTick, 0)
    }

    ; Immediately signal kernel event (1 µs, zero disk I/O) so AppLaunchers.ahk never forwards Escape
    if (MM_SessionEventHandle)
        DllCall("kernel32\SetEvent", "ptr", MM_SessionEventHandle)

    if (MM_EscapeBound) {
        try {
            HotIf()
            Hotkey("*Escape", Mousemaster_CancelSession, "I10 On")
            Hotkey("*Escape up", MM_SwallowEscape, "I10 On")
        } catch {
        }
        return
    }

    local state := DllCall("user32\GetAsyncKeyState", "int", 0x1B, "short")
    MM_EscPollPrev := !!(GetKeyState("Escape", "P") || (state & 0x8000))
    MM_EscapeBound := true
    try {
        ; Reinstall WH_KEYBOARD_LL hook to the #1 top slot above AppLaunchers.ahk when InputHook is idle
        if (!MM_InputHook || !MM_InputHook.InProgress)
            InstallKeybdHook(true, true)
        HotIf()
        Hotkey("*Escape", Mousemaster_CancelSession, "I10 On")
        Hotkey("*Escape up", MM_SwallowEscape, "I10 On")
    } catch {
    }
    SetTimer(MM_EscapePoll, 25)
}

MM_UnbindEscape() {
    global MM_EscapeBound, MM_EscSwallowActive, MM_EscSwallowReleaseTick, MM_EscSwallowDeadline
    try SetTimer(MM_EscapePoll, 0)

    if (MM_EscapeBound) {
        local escDown := !!(GetKeyState("Escape", "P")
            || (DllCall("user32\GetAsyncKeyState", "int", 0x1B, "short") & 0x8000))
        if (escDown) {
            ; Keep Escape key-repeat & key-up swallowed (and kernel event signaled!) until physically released
            try {
                HotIf()
                Hotkey("*Escape", MM_SwallowEscape, "I10 On")
                Hotkey("*Escape up", MM_SwallowEscape, "I10 On")
            } catch {
            }
            MM_EscSwallowActive := true
            MM_EscSwallowReleaseTick := 0
            MM_EscSwallowDeadline := A_TickCount + 1500
            SetTimer(MM_EscapeSwallowTick, 20)
            return
        }
        MM_FinishUnbindEscape()
    } else if (!MM_EscSwallowActive) {
        MM_FinishUnbindEscape()
    }
}

MM_EscapeSwallowTick() {
    global MM_EscSwallowActive, MM_EscSwallowReleaseTick, MM_EscSwallowDeadline
    if (!MM_EscSwallowActive) {
        SetTimer(MM_EscapeSwallowTick, 0)
        return
    }
    local now := A_TickCount
    local escDown := !!(GetKeyState("Escape", "P")
        || (DllCall("user32\GetAsyncKeyState", "int", 0x1B, "short") & 0x8000))
    if (!escDown) {
        if (!MM_EscSwallowReleaseTick)
            MM_EscSwallowReleaseTick := now
        if ((now - MM_EscSwallowReleaseTick) >= 45) {
            MM_FinishUnbindEscape()
            return
        }
    } else {
        MM_EscSwallowReleaseTick := 0
    }
    if (now >= MM_EscSwallowDeadline)
        MM_FinishUnbindEscape()
}

MM_FinishUnbindEscape() {
    global MM_EscapeBound, MM_EscPollPrev, MM_EscSwallowActive, MM_EscSwallowReleaseTick,
        MM_EscSwallowDeadline, MM_SessionEventHandle
    try SetTimer(MM_EscapeSwallowTick, 0)
    try SetTimer(MM_EscapePoll, 0)
    MM_EscSwallowActive := false
    MM_EscSwallowReleaseTick := 0
    MM_EscSwallowDeadline := 0
    MM_EscapeBound := false
    MM_EscPollPrev := false
    try {
        HotIf()
        Hotkey("*Escape", "Off")
        Hotkey("*Escape up", "Off")
    } catch {
    }
    if (MM_SessionEventHandle)
        DllCall("kernel32\ResetEvent", "ptr", MM_SessionEventHandle)
}

MM_ArmMouseCancelWatch() {
    global MM_MouseWatchArmed, MM_MouseOriginX, MM_MouseOriginY
    static ptBuf := Buffer(8, 0)
    if DllCall("user32\GetCursorPos", "ptr", ptBuf) {
        MM_MouseOriginX := NumGet(ptBuf, 0, "int")
        MM_MouseOriginY := NumGet(ptBuf, 4, "int")
        MM_MouseWatchArmed := true
    } else {
        MM_MouseWatchArmed := false
    }
}

MM_DisarmMouseCancelWatch() {
    global MM_MouseWatchArmed, MM_HoverRecenterTimerFn
    MM_MouseWatchArmed := false
    if (MM_HoverRecenterTimerFn) {
        SetTimer(MM_HoverRecenterTimerFn, 0)
        MM_HoverRecenterTimerFn := 0
    }
}

MM_HoverRecenterTick(cx, cy) {
    global MM_HoverRecenterTimerFn, MM_PerformingAction, MousemasterActive, MM_CascadePending
    MM_HoverRecenterTimerFn := 0
    if (!MousemasterActive && !MM_CascadePending)
        return
    MM_PerformingAction := true
    try DllCall("user32\SetCursorPos", "int", cx, "int", cy)
    finally MM_PerformingAction := false
    if (MousemasterActive || MM_CascadePending)
        MM_ArmMouseCancelWatch()
}

MM_EscapePoll() {
    global MousemasterActive, MM_CascadePending, MM_DoubleTapArmed, MM_EscPollPrev,
        MM_TriggerModsStillReleasing, MM_TimeoutPaused,
        MM_MouseWatchArmed, MM_MouseOriginX, MM_MouseOriginY, MM_MouseMoveThresholdSq, MM_PerformingAction
    static ptBuf := Buffer(8, 0)
    if (!MousemasterActive && !MM_CascadePending && !MM_DoubleTapArmed) {
        MM_UnbindEscape()
        return
    }
    if (MM_MouseWatchArmed && !MM_PerformingAction && (MousemasterActive || MM_CascadePending)) {
        if DllCall("user32\GetCursorPos", "ptr", ptBuf) {
            local dx := NumGet(ptBuf, 0, "int") - MM_MouseOriginX
            local dy := NumGet(ptBuf, 4, "int") - MM_MouseOriginY
            if ((dx * dx + dy * dy) >= MM_MouseMoveThresholdSq) {
                MM_MouseWatchArmed := false
                Mousemaster_CancelSession()
                return
            }
        }
    }
    if (MousemasterActive && !MM_TimeoutPaused) {
        local pollChord := MM_GetActionChordMode(0, true)
        if (pollChord != "" && !((pollChord = "click_paste" || pollChord = "right_click") && MM_TriggerModsStillReleasing))
            MM_PauseSessionTimeout(pollChord)
    }
    local asyncState := DllCall("user32\GetAsyncKeyState", "int", 0x1B, "short")
    local escDown := !!(GetKeyState("Escape", "P") || (asyncState & 0x8000))
    local escTapped := !MM_EscPollPrev && !!(asyncState & 0x0001)
    if ((escDown && !MM_EscPollPrev) || escTapped) {
        MM_EscPollPrev := true
        Mousemaster_CancelSession()
    } else if (!escDown) {
        MM_EscPollPrev := false
    }
}

Mousemaster_GenerateHint(index) {
    global MM_HintTable
    if (index >= 1 && index <= MM_HintTable.Length)
        return MM_HintTable[index]
    return ""
}
