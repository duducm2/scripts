; AutoHotkey Mouse Navigation Tool - Mousemaster.ahk (AutoHotkey v2)
; Based on architectural plan in mousemaster_ahk_plan.md
#Requires AutoHotkey v2.0
#Warn

ListLines(false)
SetWinDelay(-1)
SetControlDelay(-1)

; Incluindo a biblioteca UIA-v2 que você já possui instalada
#Include %A_ScriptDir%\vendor\UIA-v2\Lib\UIA.ahk
#Include %A_ScriptDir%\vendor\UIA-v2\Lib\UIA_Browser.ahk

; ==============================================================================
; Phase 1: Activation and Initialization
; ==============================================================================

global MousemasterActive := false
global MousemasterOverlayGui := ""
global MousemasterElements := []
global UserInputBuffer := ""
global MM_InputHook := ""
global ActiveWinID := ""
; Cap hints after UIA FindElements (trade-off: faster overlay build vs incomplete hint coverage on huge trees).
global Mousemaster_MaxHints := 350
global Mousemaster_TimeoutSec := 3        ; Expiration timeout in seconds
global Mousemaster_CascadeDelayMs := 1000 ; Delay before re-triggering after click
global MM_CascadePending := false
global MM_CancelRequested := false
global MM_EscapeBound := false
global MM_EscPollPrev := false
global MM_SentinelOpenFile := A_ScriptDir "\.cursor\mm_session_open"
global MM_SentinelCloseReqFile := A_ScriptDir "\.cursor\mm_session_close_request"

; Pre-warmed UIA condition/cache and pre-allocated overlay pool for instant first-trigger response
global MM_UIA_Condition := ""
global MM_UIA_CacheRequest := ""
global MM_HintTable := []
global MM_HintCtrlHwnds := []
global MM_VisibleHintCount := 0
global MM_ActivateTimerFn := 0

MM_ClearEscapeSentinels()
OnExit((*) => MM_ClearEscapeSentinels())
MM_InitUIA()
MM_InitOverlay()

; ==============================================================================
; Phase 0.5: Double-Tap State (Ctrl+Alt+Win+C)
; ==============================================================================
global MM_DoubleTapArmed := false
global MM_LastPressTick := 0
global MM_DoubleTapThresholdMs := 330
global MM_DoubleTapTimer := 0
global MM_DoubleTapOverlayGui := ""

#MaxThreadsPerHotkey 2
$^!#c:: {
    global MousemasterActive, ActiveWinID, MM_DoubleTapArmed, MM_LastPressTick, MM_DoubleTapThresholdMs,
        MM_DoubleTapTimer, MM_CascadePending, MM_CancelRequested, MM_ActivateTimerFn

    local now := A_TickCount
    local elapsed := (MM_LastPressTick > 0) ? (now - MM_LastPressTick) : 9999

    ; === Double-tap detection FIRST (second press within 330ms switches immediately to text search) ===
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

    if (MousemasterActive || MM_CascadePending) {
        Mousemaster_Deactivate(false)
        ToolTip("🔄 Mousemaster Reiniciado", 200, 200)
        SetTimer(() => ToolTip(), -1500)
    }

    try {
        ActiveWinID := WinGetID("A")
        if (!ActiveWinID) {
            ToolTip("❌ Nenhuma janela ativa encontrada!", 200, 200)
            SetTimer(() => ToolTip(), -2000)
            return
        }
    } catch as e {
        ToolTip("❌ Erro ao obter janela ativa: " e.Message, 200, 200)
        SetTimer(() => ToolTip(), -2000)
        return
    }

    ; Arm double-tap window in background WITHOUT delaying hint activation (saves 330ms!)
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
    MM_ActivateTimerFn := () => (MM_ActivateTimerFn := 0, Mousemaster_Activate(targetWin))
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

MM_InitUIA() {
    global MM_UIA_Condition, MM_UIA_CacheRequest
    ; Pre-warm CUIAutomation COM and compile native C++ filter + lightweight cache request once at startup
    ; 50000=Button, 50002=CheckBox, 50003=RadioButton, 50004=Edit, 50005=Hyperlink, 50009=MenuItem
    local typeCond := UIA.CreatePropertyCondition(30003, 50000)
    for cType in [50002, 50003, 50004, 50005, 50009]
        typeCond := UIA.CreateOrCondition(typeCond, UIA.CreatePropertyCondition(30003, cType))

    ; 30022=IsOffscreen, 30010=IsEnabled
    MM_UIA_Condition := UIA.CreateAndCondition(
        UIA.CreateAndCondition(
            UIA.CreatePropertyCondition(30022, false),
            UIA.CreatePropertyCondition(30010, true)
        ),
        typeCond
    )
    ; Cache only BoundingRectangle with AutomationElementMode.None (0) — zero live cross-process COM element marshaling
    MM_UIA_CacheRequest := UIA.CreateCacheRequest(
        ["BoundingRectangle"], , UIA.TreeScope.Element, UIA.AutomationElementMode.None
    )
}

MM_InitOverlay() {
    global MousemasterOverlayGui, Mousemaster_MaxHints, MM_HintTable, MM_HintCtrlHwnds, MM_VisibleHintCount
    MM_HintTable := []
    MM_HintCtrlHwnds := []
    MM_VisibleHintCount := 0

    MousemasterOverlayGui := Gui("+ToolWindow +AlwaysOnTop -Caption +E0x20 -DPIScale", "MousemasterOverlay")
    MousemasterOverlayGui.BackColor := "00FF00"
    WinSetTransColor("00FF00", MousemasterOverlayGui.Hwnd)
    MousemasterOverlayGui.SetFont("s12 w700 cBlack", "Arial")

    loop Mousemaster_MaxHints {
        local hText := Mousemaster_GenerateHint(A_Index)
        MM_HintTable.Push(hText)
        local hW := (StrLen(hText) > 1) ? 40 : 25
        local ctrl := MousemasterOverlayGui.Add("Text",
            "x0 y0 w" hW " h20 0x200 Border Background0xFFFFFF Center Hidden", hText)
        MM_HintCtrlHwnds.Push(ctrl.Hwnd)
    }
}

Mousemaster_Activate(WinID) {
    global MousemasterActive, MousemasterOverlayGui, MousemasterElements, UserInputBuffer, MM_InputHook,
        MM_CancelRequested, MM_CascadePending, MM_SentinelCloseReqFile, Mousemaster_MaxHints,
        MM_UIA_Condition, MM_UIA_CacheRequest, MM_HintTable, MM_HintCtrlHwnds, MM_VisibleHintCount,
        Mousemaster_TimeoutSec

    if (MM_CancelRequested)
        return

    MousemasterActive := true
    MM_CascadePending := false
    MM_BindEscape()
    MousemasterElements := []
    UserInputBuffer := ""

    local ActiveWinX := 0, ActiveWinY := 0, ActiveWinW := 0, ActiveWinH := 0
    WinGetPos(&ActiveWinX, &ActiveWinY, &ActiveWinW, &ActiveWinH, "ahk_id " WinID)

    ; ==============================================================================
    ; Phase 2: Single-Pass Native UIA FindAllBuildCache (Zero per-element IPC)
    ; ==============================================================================
    static rectBuf := Buffer(16, 0)
    local foundPtr := 0
    try {
        local RootElement := UIA.ElementFromHandle(WinID)
        if (!RootElement) {
            ToolTip("❌ UIA: Não foi possível obter o RootElement da janela.", 200, 200)
            SetTimer(() => ToolTip(), -2000)
            Mousemaster_Deactivate()
            return
        }

        ; ComCall 8 = IUIAutomationElement::FindAllBuildCache (TreeScope_Descendants = 4)
        ComCall(8, RootElement, "int", 4, "ptr", MM_UIA_Condition, "ptr", MM_UIA_CacheRequest, "ptr*", &foundPtr := 0)

        if (FileExist(MM_SentinelCloseReqFile)
            || (DllCall("user32\GetAsyncKeyState", "int", 0x1B, "short") & 0x8001)) {
            Mousemaster_CancelSession()
            return
        }
        if (MM_CancelRequested || !MousemasterActive) {
            Mousemaster_Deactivate()
            return
        }

        local arrLen := 0
        if (foundPtr)
            ComCall(3, foundPtr, "int*", &arrLen := 0) ; IUIAutomationElementArray::get_Length

        if (arrLen = 0) {
            ToolTip("❌ UIA: Nenhum elemento interativo encontrado.", 200, 200)
            SetTimer(() => ToolTip(), -2000)
            Mousemaster_Deactivate()
            return
        }

        local count := 0
        local i := 0
        while (i < arrLen) {
            local elPtr := 0
            ComCall(4, foundPtr, "int", i, "ptr*", &elPtr := 0) ; GetElement(i)
            i++
            if (!elPtr)
                continue
            ; ComCall 75 = IUIAutomationElement::get_CachedBoundingRectangle (local memory read)
            local hr := ComCall(75, elPtr, "ptr", rectBuf, "int")
            ObjRelease(elPtr)
            if (hr < 0)
                continue

            local l := NumGet(rectBuf, 0, "int")
            local t := NumGet(rectBuf, 4, "int")
            local w := NumGet(rectBuf, 8, "int") - l
            local h := NumGet(rectBuf, 12, "int") - t

            if (w > 5 && h > 5) {
                count++
                MousemasterElements.Push({
                    hint: MM_HintTable[count],
                    x: l,
                    y: t,
                    cx: l + (w // 2),
                    cy: t + (h // 2)
                })
                if (count >= Mousemaster_MaxHints)
                    break
            }
        }

        if (count = 0) {
            ToolTip("❌ UIA: Nenhum elemento válido/clicável encontrado.", 200, 200)
            SetTimer(() => ToolTip(), -2000)
            Mousemaster_Deactivate()
            return
        }

    } catch as e {
        ToolTip("❌ UIA Erro (Ativação): " e.Message, 200, 200)
        SetTimer(() => ToolTip(), -2000)
        Mousemaster_Deactivate()
        return
    } finally {
        if (foundPtr)
            ObjRelease(foundPtr)
    }

    ; ==============================================================================
    ; Phase 3: Batch Visual Overlay Update (Pre-allocated pool + DeferWindowPos)
    ; ==============================================================================
    local newCount := MousemasterElements.Length
    local updateCount := (newCount > MM_VisibleHintCount) ? newCount : MM_VisibleHintCount
    local overlayHwnd := MousemasterOverlayGui.Hwnd

    ; Freeze child redraws during batch move/show/hide
    DllCall("SendMessage", "ptr", overlayHwnd, "uint", 0x000B, "ptr", 0, "ptr", 0)
    local hdwp := DllCall("BeginDeferWindowPos", "int", updateCount, "ptr")

    loop newCount {
        local el := MousemasterElements[A_Index]
        local hx := el.x - ActiveWinX + 2
        local hy := el.y - ActiveWinY + 2
        ; 0x0055 = SWP_NOSIZE (0x1) | SWP_NOZORDER (0x4) | SWP_NOACTIVATE (0x10) | SWP_SHOWWINDOW (0x40)
        if (hdwp)
            hdwp := DllCall("DeferWindowPos", "ptr", hdwp, "ptr", MM_HintCtrlHwnds[A_Index], "ptr", 0,
                "int", hx, "int", hy, "int", 0, "int", 0, "uint", 0x0055, "ptr")
    }

    if (MM_VisibleHintCount > newCount) {
        local hideIdx := newCount + 1
        while (hideIdx <= MM_VisibleHintCount) {
            ; 0x0097 = SWP_NOSIZE (0x1) | SWP_NOMOVE (0x2) | SWP_NOZORDER (0x4) | SWP_NOACTIVATE (0x10) | SWP_HIDEWINDOW (0x80)
            if (hdwp)
                hdwp := DllCall("DeferWindowPos", "ptr", hdwp, "ptr", MM_HintCtrlHwnds[hideIdx], "ptr", 0,
                    "int", 0, "int", 0, "int", 0, "int", 0, "uint", 0x0097, "ptr")
            hideIdx++
        }
    }

    if (hdwp)
        DllCall("EndDeferWindowPos", "ptr", hdwp)
    MM_VisibleHintCount := newCount

    DllCall("SendMessage", "ptr", overlayHwnd, "uint", 0x000B, "ptr", 1, "ptr", 0)
    MousemasterOverlayGui.Show("NoActivate x" ActiveWinX " y" ActiveWinY " w" ActiveWinW " h" ActiveWinH)
    ; Force immediate synchronous repaint of all hint badges in a single frame
    DllCall("RedrawWindow", "ptr", overlayHwnd, "ptr", 0, "ptr", 0, "uint", 0x0585)

    ; ==============================================================================
    ; Phase 4: Input Interception using InputHook
    ; ==============================================================================
    MM_InputHook := InputHook("T" Mousemaster_TimeoutSec)
    MM_InputHook.KeyOpt("{Escape}", "ES")
    MM_InputHook.KeyOpt("abcdefghijklmnopqrstuvwxyz", "NS")
    MM_InputHook.OnKeyDown := Mousemaster_OnKeyDown
    MM_InputHook.OnEnd := Mousemaster_OnEnd
    MM_InputHook.Start()
}

Mousemaster_OnKeyDown(hook, vk, sc) {
    global MousemasterElements, UserInputBuffer

    ; Ignore Ctrl/Win combos and Alt-without-Shift
    if (GetKeyState("Ctrl") || GetKeyState("LWin") || GetKeyState("RWin"))
        return

    local altHeld := GetKeyState("Alt")
    local shiftHeld := GetKeyState("Shift")
    if (altHeld && !shiftHeld)
        return

    if (vk < 0x41 || vk > 0x5A)
        return

    local letter := Chr(vk)
    UserInputBuffer .= letter
    OutputDebug("Mousemaster_OnKeyDown: Received '" letter "', Buffer: '" UserInputBuffer "'")

    local foundPartialMatch := false
    local foundExactMatch := false
    local exactElement := ""
    local potentialCount := 0

    for index, element in MousemasterElements {
        if (SubStr(element.hint, 1, StrLen(UserInputBuffer)) = UserInputBuffer) {
            foundPartialMatch := true
            potentialCount++
            if (element.hint = UserInputBuffer) {
                foundExactMatch := true
                exactElement := element
            }
        }
    }

    if (foundExactMatch && potentialCount = 1) {
        local doClick := !(altHeld && shiftHeld)
        hook.Stop()
        Mousemaster_PerformAction(exactElement, doClick)
    } else if (!foundPartialMatch) {
        ToolTip("❌ Não há correspondência para: " UserInputBuffer, 200, 200)
        SetTimer(() => ToolTip(), -2000)
        hook.Stop()
        Mousemaster_Deactivate()
    } else {
        ToolTip("❓ Correspondência parcial para: " UserInputBuffer, 200, 200)
        SetTimer(() => ToolTip(), -2000)
    }
}

Mousemaster_OnEnd(hook) {
    if (hook.EndReason = "Stopped")
        return
    if (hook.EndReason = "EndKey" && hook.EndKey = "Escape") {
        ToolTip("❌ Mousemaster Cancelado", 200, 200)
        SetTimer(() => ToolTip(), -2000)
    } else if (hook.EndReason = "Timeout") {
        ToolTip("❌ Mousemaster Expirou", 200, 200)
        SetTimer(() => ToolTip(), -2000)
    }
    Mousemaster_Deactivate()
}

Mousemaster_Deactivate(keepCascade := false) {
    global MousemasterActive, MousemasterOverlayGui, UserInputBuffer, MM_InputHook, MM_DoubleTapArmed,
        MM_CascadePending, MM_DoubleTapTimer, MM_ActivateTimerFn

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
        if (MM_CascadePending) {
            SetTimer(Mousemaster_CascadeRetrigger, 0)
            MM_CascadePending := false
        }
        MM_UnbindEscape()
    }

    if (!MousemasterActive)
        return

    MousemasterActive := false
    UserInputBuffer := ""

    if (MM_InputHook) {
        MM_InputHook.Stop()
        MM_InputHook := ""
    }

    if (MousemasterOverlayGui)
        MousemasterOverlayGui.Hide()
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
; Phase 4.5: Double-Tap Text Selection Macro
; ==============================================================================
OnMessage(0x8001, MM_OnTriggerDoubleTapSearch)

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
    ; Initialize logging (safe: creates dir, checks file exists, try/catch)
    static logFile := A_AppData "\..\Local\AutoHotkey\logs\mousemaster.log"

    ; 1. Dynamically extract the directory path from the logFile variable
    SplitPath(logFile, , &logDir)

    ; 2. If the folder structure doesn't exist, create it first
    if (!DirExist(logDir))
        DirCreate(logDir)

    ; 3. Only attempt to delete the file if it actually exists on disk
    if (FileExist(logFile))
        FileDelete(logFile)

    ; 4. Now line 313 can execute safely without throwing Error (3)
    FileAppend("Starting Mousemaster_ExecuteDoubleTapSearch...`n", logFile)

    global ActiveWinID

    ; 0. Validate target window still exists
    if (!ActiveWinID || !WinExist("ahk_id " ActiveWinID)) {
        ToolTip("❌ Target window no longer exists.", 200, 200)
        SetTimer(() => ToolTip(), -2000)
        return
    }

    ; 1. Prompt for start and end text
    local startSeq := ""
    local endSeq := ""
    local ibResult := 0

    ibResult := MM_ShowTopInputBox("Enter the START letters of the target text range:", "Double-Tap — Start Text")
    if (ibResult.Result = "Cancel")
        return
    startSeq := Trim(ibResult.Value)
    if (startSeq = "") {
        ToolTip("❌ Start text cannot be empty.", 200, 200)
        SetTimer(() => ToolTip(), -2000)
        return
    }

    ibResult := MM_ShowTopInputBox("Enter the END letters of the target text range:", "Double-Tap — End Text")
    if (ibResult.Result = "Cancel")
        return
    endSeq := Trim(ibResult.Value)
    if (endSeq = "") {
        ToolTip("❌ End text cannot be empty.", 200, 200)
        SetTimer(() => ToolTip(), -2000)
        return
    }

    ; 2. Save clipboard + capture full text via Ctrl+A → Ctrl+C
    local clipSaved := ""
    try clipSaved := ClipboardAll()

    local foundResult := ""
    local extractionSuccess := false

    try {
        WinActivate("ahk_id " ActiveWinID)
        Sleep(60)
        Send("^a")
        Sleep(80)
        local seqBefore := DllCall("GetClipboardSequenceNumber", "uint")
        Send("^c")

        ; Bounded wait for clipboard change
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
            ToolTip("❌ Clipboard capture timed out.", 200, 200)
            SetTimer(() => ToolTip(), -2000)
            return
        }

        local fullText := A_Clipboard
        if (Trim(fullText) = "") {
            ToolTip("❌ No text content found in active window.", 200, 200)
            SetTimer(() => ToolTip(), -2000)
            return
        }

        ; 3. Search loop — up to 4 start-text occurrences
        local searchPos := 1
        local maxAttempts := 4
        loop maxAttempts {
            local startAt := InStr(fullText, startSeq, , searchPos)
            if (!startAt) {
                ToolTip("❌ Start text '" startSeq "' not found.", 200, 200)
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
            ToolTip("❌ End text '" endSeq "' not found after any start occurrence.", 200, 200)
            SetTimer(() => ToolTip(), -2000)
            return
        }

        if (StrLen(foundResult) < 3) {
            ToolTip("❌ Extracted text too short (" StrLen(foundResult) " chars).", 200, 200)
            SetTimer(() => ToolTip(), -2000)
            return
        }

        ; Success — extraction passed all checks
        extractionSuccess := true

    } finally {
        ; Restore original clipboard content (only here, not duplicated after)
        try A_Clipboard := clipSaved
    }

    ; 4. Visual selection — adaptive per app type
    if (extractionSuccess) {
        A_Clipboard := foundResult
        Sleep(80)
        WinActivate("ahk_id " ActiveWinID)
        Sleep(50)
        Send("{Escape}")
        Sleep(60)

        ; Detecta se é Cursor ou VS Code
        local isMonacoEditor := false
        try {
            local procName := WinGetProcessName("ahk_id " ActiveWinID)
            if (procName = "Cursor.exe" || procName = "Code.exe"
                || procName = "Antigravity IDE.exe" || procName = "Antigravity.exe")
                isMonacoEditor := true
        }

        if (isMonacoEditor) {
            ; VS Code/Cursor: Ctrl+F, cola texto, clica checkbox "Find in Selection"
            ; via UIA (Alt+L tem bug no VS Code), depois Escape — seleção permanece.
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
                        ; Tenta nome alternativo (EN vs locale)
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
                ; Fallback se UIA falhar — tenta Alt+L
                Send("!l")
            }
            Send("{Escape}")
        } else {
            ; Demais apps: Ctrl+F, cola o texto, mantém find bar aberta
            Send("^f")
            Sleep(80)
            Send("^v")
            Sleep(80)
        }

        ToolTip("✅ Texto capturado (" StrLen(foundResult) " chars)", 200, 200)
        SetTimer(() => ToolTip(), -2000)
    }
}
Mousemaster_PerformAction(elementObject, doClick := true) {
    global ActiveWinID, MM_CascadePending, Mousemaster_CascadeDelayMs, MM_CancelRequested

    ; Mantém Escape monitorado continuamente durante o clique e o intervalo de cascata
    MM_CascadePending := true
    MM_CancelRequested := false
    MM_BindEscape()

    ; 0. Destrói a interface gráfica para limpar o caminho (preservando MM_CascadePending)
    Mousemaster_Deactivate(true)
    Sleep(80)

    if (MM_CancelRequested || !MM_CascadePending)
        return

    ; 1. Garante que a janela correta está ativa e recebendo comandos
    if (ActiveWinID) {
        try WinActivate("ahk_id " ActiveWinID)
        Sleep(40)
    }

    if (MM_CancelRequested || !MM_CascadePending)
        return

    cx := elementObject.cx
    cy := elementObject.cy

    ; 2. API Nativa do Windows: Move o cursor para as coordenadas físicas exatas.
    ; Ignora completamente a escala de DPI do Windows ou do AutoHotkey.
    DllCall("SetCursorPos", "int", cx, "int", cy)

    ; Pequena pausa para os listeners Javascript ('hover') da página web ou app detectarem o cursor
    Sleep(40)

    ; 3. API Nativa do Windows: Envia o evento de clique físico (apenas se Alt+Shift não estiver pressionado).
    if (doClick) {
        ; 0x0002 = MOUSEEVENTF_LEFTDOWN
        ; 0x0004 = MOUSEEVENTF_LEFTUP
        DllCall("mouse_event", "uint", 0x0002, "int", 0, "int", 0, "uint", 0, "uptr", 0)
        Sleep(25) ; Duração realística da pressão de um dedo
        DllCall("mouse_event", "uint", 0x0004, "int", 0, "int", 0, "uint", 0, "uptr", 0)

        ToolTip("✅ Clique hardware nativo via DllCall.", 200, 200)
    } else {
        ToolTip("🖱️ Cursor movido (sem clique).", 200, 200)
    }
    SetTimer(() => ToolTip(), -2000)

    if (MM_CancelRequested || !MM_CascadePending)
        return

    if (!doClick) {
        Mousemaster_Deactivate(false)
        return
    }

    SetTimer(Mousemaster_CascadeRetrigger, -Mousemaster_CascadeDelayMs)
}

Mousemaster_CascadeRetrigger() {
    global MousemasterActive, MM_DoubleTapArmed, MM_CascadePending, ActiveWinID, MM_CancelRequested

    if (MM_CancelRequested) {
        MM_CascadePending := false
        MM_UnbindEscape()
        return
    }

    if (MousemasterActive || MM_DoubleTapArmed) {
        MM_CascadePending := false
        return
    }

    try {
        local currentWinID := WinGetID("A")
        if (!currentWinID) {
            MM_CascadePending := false
            MM_UnbindEscape()
            return
        }
        ActiveWinID := currentWinID
    } catch {
        MM_CascadePending := false
        MM_UnbindEscape()
        return
    }

    Mousemaster_Activate(ActiveWinID)
}

Mousemaster_CancelSession(*) {
    global MM_CancelRequested, MousemasterActive, MM_CascadePending, MM_DoubleTapArmed
    if (!MousemasterActive && !MM_CascadePending && !MM_DoubleTapArmed) {
        MM_UnbindEscape()
        return
    }
    MM_CancelRequested := true
    Mousemaster_Deactivate(false)
    ToolTip("❌ Mousemaster Cancelado", 200, 200)
    SetTimer(() => ToolTip(), -2000)
}

MM_ClearEscapeSentinels() {
    global MM_SentinelOpenFile, MM_SentinelCloseReqFile
    try FileDelete(MM_SentinelOpenFile)
    try FileDelete(MM_SentinelCloseReqFile)
}

MM_BindEscape() {
    global MM_EscapeBound, MM_EscPollPrev, MM_InputHook, MM_SentinelOpenFile, MM_SentinelCloseReqFile
    if (MM_EscapeBound)
        return
    ; Flush any stale 0x0001 async transition bit from before Mousemaster started
    local state := DllCall("user32\GetAsyncKeyState", "int", 0x1B, "short")
    MM_EscPollPrev := !!(GetKeyState("Escape", "P") || (state & 0x8000))
    MM_EscapeBound := true
    try {
        DirCreate(A_ScriptDir "\.cursor")
        try FileDelete(MM_SentinelCloseReqFile)
        try FileDelete(MM_SentinelOpenFile)
        FileAppend(String(DllCall("GetCurrentProcessId", "uint")), MM_SentinelOpenFile)
    } catch {
    }
    try {
        HotIf()
        Hotkey("*Escape", Mousemaster_CancelSession, "I10 On")
        ; Refresh mousemaster's WH_KEYBOARD_LL hook to the top of the OS hook chain so *Escape is suppressed first
        if (!MM_InputHook || !MM_InputHook.InProgress) {
            Suspend(true)
            Suspend(false)
        }
    } catch {
    }
    SetTimer(MM_EscapePoll, 25)
}

MM_UnbindEscape() {
    global MM_EscapeBound, MM_EscPollPrev
    if (!MM_EscapeBound) {
        MM_ClearEscapeSentinels()
        return
    }
    MM_EscapeBound := false
    MM_EscPollPrev := false
    try SetTimer(MM_EscapePoll, 0)
    try {
        HotIf()
        Hotkey("*Escape", Mousemaster_CancelSession, "Off")
    } catch {
    }
    MM_ClearEscapeSentinels()
}

MM_EscapePoll() {
    global MousemasterActive, MM_CascadePending, MM_DoubleTapArmed, MM_EscPollPrev, MM_SentinelCloseReqFile
    if (!MousemasterActive && !MM_CascadePending && !MM_DoubleTapArmed) {
        MM_UnbindEscape()
        return
    }
    if (FileExist(MM_SentinelCloseReqFile)) {
        MM_EscPollPrev := true
        Mousemaster_CancelSession()
        return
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

; ==============================================================================
; Helper Functions
; ==============================================================================
Mousemaster_GenerateHint(index) {
    local hint := ""
    local alphabet := "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    local base := StrLen(alphabet)

    index--

    if (index < 0)
        return ""

    while (true) {
        local remainder := Mod(index, base)
        hint := SubStr(alphabet, remainder + 1, 1) . hint
        index := Floor(index / base) - 1
        if (index < 0)
            break
    }
    return hint
}
