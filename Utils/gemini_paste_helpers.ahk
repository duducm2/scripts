; =============================================================================
; Utils module: gemini_paste_helpers.ahk
; Gemini navigate/focus/paste helpers used by D2C and legacy dictation flows.
; =============================================================================

global g_HotstringGeminiAutoSubmit := true
global g_HotstringGeminiRestoreHwnd := 0
global g_GeminiDelayedSubmit_PreEnterDelayMs := 0
global g_GeminiDelayedSubmit_WaitContentMaxMs := 5000

; AHK names are case-insensitive, so a parameter named uia hides the UIA class.
; Cache requests must be created here, where UIA still refers to the library.
UIA_NameClassCacheRequest() {
    static cr := UIA.CreateCacheRequest(["Name", "ClassName"], , 5)
    return cr
}

Gemini_GetSearchRoot(uia) {
    if (!IsObject(uia))
        return 0
    try {
        root := Gemini_ActivePageRoot(uia)
        if (IsObject(root))
            return root
    } catch {
    }
    try {
        root := uia.GetCurrentMainPaneElement()
        if (root)
            return root
    } catch {
    }
    return uia
}

; Navigate to consumer Gemini, focus the prompt, paste snippet (optional text or current clipboard).
GeminiNavigateFocusAndPasteFirstSnippet(optionalPromptText := "", switchToFirstTab := false, forceNonCdp := false, playFocusedChime := true) {
    if (!forceNonCdp && AiCompanionMode_IsCDP("gemini")) {
        textToPaste := (optionalPromptText != "") ? optionalPromptText : A_Clipboard
        res := AiCompanionCDP_Paste("gemini", textToPaste, false)
        if (!res.ok) {
            AiCompanionCDP_NotifyError("Paste to Gemini", res.error, "gemini")
            return 0
        }
        ScriptSoundPlay(A_ScriptDir . "\assets\sounds\gemini-focused.wav")
        return res.hwnd ? res.hwnd : 1
    }
    prevTitleMatchMode := A_TitleMatchMode
    SetTitleMatchMode(2)
    geminiHwnd := 0
    try {
        if (!switchToFirstTab) {
            try {
                activeHwnd := WinExist("A")
                if (activeHwnd && WinGetProcessName("ahk_id " activeHwnd) = "chrome.exe" && InStr(WinGetTitle(
                    "ahk_id " activeHwnd), "gemini", false))
                    geminiHwnd := activeHwnd
            } catch {
            }
        }
        if (!geminiHwnd) {
            try {
                for hwnd in WinGetList("ahk_exe chrome.exe") {
                    try {
                        if IsConsumerGeminiChromeTitle(WinGetTitle("ahk_id " hwnd)) {
                            geminiHwnd := hwnd
                            break
                        }
                    } catch {
                    }
                }
            } catch {
            }
        }

        if (!geminiHwnd) {
            Run "chrome.exe --new-window https://gemini.google.com/"
            if !WinWaitActive("ahk_exe chrome.exe", , 5)
                return 0
            Sleep 2500
            geminiHwnd := WinExist("A")
        }

        if (geminiHwnd) {
            WinActivate("ahk_id " geminiHwnd)
            if !WinWaitActive("ahk_id " geminiHwnd, , 2)
                return 0
            Sleep 350
        } else {
            WinActivate("ahk_exe chrome.exe")
            if !WinWaitActive("ahk_exe chrome.exe", , 2)
                return 0
            Sleep 350
            geminiHwnd := WinExist("A")
        }

        if (switchToFirstTab) {
            Send("^1")
            Sleep 280
        }

        targetHwnd := geminiHwnd ? geminiHwnd : WinExist("A")
        if (!AiCompanion_PasteWithQualityGate(targetHwnd, "gemini", optionalPromptText))
            return 0

        if (playFocusedChime)
            ScriptSoundPlay(A_ScriptDir . "\assets\sounds\gemini-focused.wav")
        return targetHwnd
    } finally {
        SetTitleMatchMode(prevTitleMatchMode)
    }
}

Gemini_IsExcludedSendButtonName(name) {
    if (!name)
        return true
    if (InStr(name, "Stop response", false) || InStr(name, "Interromper", false) || InStr(name, "Stop streaming",
        false))
        return true
    if (InStr(name, "Open upload file menu", false) || name = "Tools")
        return true
    return false
}

Gemini_IsSendButtonCandidate(btn) {
    try {
        name := btn.Name
        className := btn.ClassName
        if (Gemini_IsExcludedSendButtonName(name))
            return false
        if (InStr(className, "send-button", false) && !InStr(className, "stop", false))
            return true
        if (InStr(name, "Send", false) || InStr(name, "Enviar", false))
            return true
    } catch {
    }
    return false
}

; Send/stop discovery: FindFirstBuildCache on main pane only; no FindAll fallback (canon §3).
Gemini_FindSendButton(uia) {
    if (!IsObject(uia))
        return 0
    saved := AiCompanionButtons_FindSaved(uia, AI_COMPANION_GEMINI, "Send")
    if (saved && Gemini_IsSendButtonCandidate(saved))
        return saved
    static cacheRequest := UIA_NameClassCacheRequest()
    root := Gemini_GetSearchRoot(uia)
    if (!root)
        return 0
    try {
        el := root.FindFirstBuildCache(cacheRequest, { Type: UIA_ControlType_Button, ClassName: "send-button",
            matchmode: "Substring" }, 4)
        if (el && Gemini_IsSendButtonCandidate(el))
            return el
    } catch {
    }
    for nameSpec in ["Send", "Enviar"] {
        try {
            el := root.FindFirstBuildCache(cacheRequest, { Type: UIA_ControlType_Button, Name: nameSpec,
                matchmode: "Substring" }, 4)
            if (el && Gemini_IsSendButtonCandidate(el))
                return el
        } catch {
        }
    }
    return 0
}

Gemini_HasGeneratingStopButtonForUia(uia) {
    if (!IsObject(uia))
        return false
    saved := UiElements_TrySaved(uia, "Gemini", "Stop")
    if (saved)
        return true
    static cacheRequest := UIA_NameClassCacheRequest()
    root := Gemini_GetSearchRoot(uia)
    if (!root)
        return false
    for n in ["Stop response", "Stop streaming", "Interromper transmissão"] {
        try {
            if (root.FindFirstBuildCache(cacheRequest, { Type: UIA_ControlType_Button, Name: n }, 4))
                return true
        } catch {
        }
    }
    return false
}

; Stop control only. An empty composer is not proof the prompt was received or that work started.
Gemini_SubmitAttemptSucceeded(uia) {
    return Gemini_HasGeneratingStopButtonForUia(uia)
}

GeminiPromptFieldGetTextFromUia(uia) {
    if (!IsObject(uia))
        return ""
    pf := 0
    try pf := FindGeminiPromptField(uia)
    catch {
    }
    if (!pf)
        return ""
    try {
        text := Trim(pf.Value)
        if (text != "")
            return text
    } catch {
    }
    try {
        text := Trim(pf.TextPattern.DocumentRange.GetText(-1))
        if (text != "")
            return text
    } catch {
    }
    return ""
}

Gemini_StripComposerHumanReminders() {
    try {
        uia := UIA_Browser()
        text := GeminiPromptFieldGetTextFromUia(uia)
        if (text = "")
            return false
        newText := StripPromptHumanReminders(text)
        if (newText = "")
            return false
        phase := ""
        if !Gemini_FocusPromptWithChime(uia, { playChime: false }, &phase) {
            pf := FindGeminiPromptField(uia)
            if pf {
                try pf.SetFocus()
                catch {
                }
            }
        }
        return ReplaceFocusedEditWithText(newText)
    } catch {
        return false
    }
}

Gemini_TrySubmitOnce(uia, fallback := "enter") {
    if (!IsObject(uia))
        return false
    if (Gemini_HasGeneratingStopButtonForUia(uia))
        return true
    sendBtn := Gemini_FindSendButton(uia)
    if (sendBtn) {
        try {
            if (sendBtn.GetPropertyValue(UIA.Property.IsInvokePatternAvailable)) {
                sendBtn.InvokePattern.Invoke()
                return true
            }
        } catch {
        }
        try {
            sendBtn.Click()
            return true
        } catch {
        }
    }
    if (fallback = "ctrlEnter")
        SendInput "^{Enter}"
    else
        SendInput "{Enter}"
    return true
}

; Hotkey Enter submit: saved Send when mapped, otherwise the same UIA/Enter leaf as paste.
; A prompt that is still in the composer gets Ctrl+Enter, then Enter.
Gemini_SubmitComposer(hwnd) {
    AiCompanion_TakeCatalogSendClick()
    uia := 0
    try uia := UIA_Browser("ahk_id " hwnd)
    catch
        uia := 0
    ; A reply already in progress: deliver Enter, same as the old hotkey pass-through.
    if (IsObject(uia) && Gemini_HasGeneratingStopButtonForUia(uia)) {
        Send "{Enter}"
        return
    }
    try {
        root := IsObject(uia) ? uia : UIA.ElementFromHandle(hwnd)
        if (IsObject(root)) {
            saved := AiCompanionButtons_FindSaved(root, AI_COMPANION_GEMINI, "Send")
            if (IsObject(saved) && AiCompanionButtons_Click(saved)) {
                AiCompanion_MarkCatalogSendClick()
                return
            }
        }
    } catch {
    }
    if (IsObject(uia))
        Gemini_TrySubmitOnce(uia)
    else
        Send "{Enter}"
    text := IsObject(uia) ? GeminiPromptFieldGetTextFromUia(uia) : ""
    if (text = "")
        return
    SendInput "^{Enter}"
    Sleep 200
    text := IsObject(uia) ? GeminiPromptFieldGetTextFromUia(uia) : ""
    if (text != "")
        SendInput "{Enter}"
}

; Bounded content wait: return on the first poll where the composer has text; 25 ms poll (canon §13).
Gemini_WaitForPromptContent(uia, maxMs, minSettleMs := "") {
    global g_GeminiDelayedSubmit_PreEnterDelayMs
    if (minSettleMs = "")
        minSettleMs := g_GeminiDelayedSubmit_PreEnterDelayMs
    if (!IsObject(uia))
        return false
    t0 := A_TickCount
    loop {
        if (GeminiPromptFieldGetTextFromUia(uia) != "" && (A_TickCount - t0) >= minSettleMs)
            return true
        if (A_TickCount - t0 >= maxMs)
            break
        Sleep GEMINI_PROMPT_FOCUS_POLL_MS
    }
    return GeminiPromptFieldGetTextFromUia(uia) != ""
}

Gemini_TrySubmit(geminiHwnd, uia := 0) {
    if (!geminiHwnd || !WinExist("ahk_id " geminiHwnd))
        return false
    if (!WinActive("ahk_id " geminiHwnd)) {
        try WinActivate("ahk_id " geminiHwnd)
        catch {
            return false
        }
        if (!WinWaitActive("ahk_id " geminiHwnd, , 1))
            return false
    }
    if (!IsObject(uia)) {
        try uia := UIA_Browser("ahk_id " geminiHwnd)
        catch {
            return false
        }
    }
    if (!IsObject(uia))
        return false
    snapStatus := ""
    sentText := AiCompanion_SnapshotComposer(geminiHwnd, "gemini", &snapStatus)
    if (snapStatus = "ok" && Trim(sentText) = "") {
        AiCompanion_AnnounceConfirm("empty")
        return false
    }
    state := "unreadable"
    for fallback in ["enter", "ctrlEnter"] {
        Gemini_FocusPromptWithChime(uia, { playChime: false, useAnchorFallback: true })
        Gemini_TrySubmitOnce(uia, fallback)
        state := AiCompanion_ConfirmAfterEnter(geminiHwnd, "gemini", sentText, 3000, snapStatus = "ok")
        ; A second chord is only useful when the prompt is still sitting in the composer.
        if (state != "held")
            break
    }
    AiCompanion_AnnounceConfirm(state)
    return state = "working"
}

Gemini_WaitForPromptContentAndSubmit(geminiHwnd) {
    global g_GeminiDelayedSubmit_WaitContentMaxMs
    if (!geminiHwnd || !WinExist("ahk_id " geminiHwnd))
        return false
    uia := 0
    try uia := UIA_Browser("ahk_id " geminiHwnd)
    catch {
        return false
    }
    if (!IsObject(uia))
        return false
    if (!Gemini_WaitForPromptContent(uia, g_GeminiDelayedSubmit_WaitContentMaxMs))
        return false
    return Gemini_TrySubmit(geminiHwnd, uia)
}

GetGrammarPromptText() {
    return GetPromptText("grammar")
}

GetAioptPromptText() {
    return GetPromptText("aiopt")
}

GeminiDelayedSubmitMonitorStartFromUtils(originalHwnd, geminiChromeHwnd) {
    WM_START_DELAYED_SUBMIT_MONITOR := 0x8002
    targetHwnd := GetGeminiScriptMsgTargetHwnd()
    if (targetHwnd) {
        try SendMessage(WM_START_DELAYED_SUBMIT_MONITOR, originalHwnd, geminiChromeHwnd, , "ahk_id " targetHwnd)
    }
}

GeminiDelayedSubmitMonitorStopFromUtils() {
    WM_STOP_DELAYED_SUBMIT_MONITOR := 0x8003
    targetHwnd := GetGeminiScriptMsgTargetHwnd()
    if (targetHwnd) {
        try SendMessage(WM_STOP_DELAYED_SUBMIT_MONITOR, 0, 0, , "ahk_id " targetHwnd)
    }
}

DEPRECATED_GeminiDictationPasteOnlyFlow() {
    restoreHwnd := WinExist("A")
    GeminiNavigateFocusAndPasteFirstSnippet("", false)
    if (restoreHwnd && WinExist("ahk_id " restoreHwnd))
        WinActivate("ahk_id " restoreHwnd)
}

DEPRECATED_GeminiDelayedSubmitFlow() {
    global g_HotstringGeminiAutoSubmit, g_HotstringGeminiRestoreHwnd
    g_HotstringGeminiRestoreHwnd := WinExist("A")
    g_HotstringGeminiAutoSubmit := true
    GeminiFinalizeSubmit()
}

GeminiPromptFieldGetText(geminiHwnd := 0) {
    try {
        uia := geminiHwnd ? UIA_Browser("ahk_id " geminiHwnd) : UIA_Browser()
        return GeminiPromptFieldGetTextFromUia(uia)
    } catch {
    }
    return ""
}

GeminiFinalizeSubmit() {
    global g_HotstringGeminiAutoSubmit, g_HotstringGeminiRestoreHwnd

    try Hotkey("n", "Off")
    try Hotkey("N", "Off")
    try Hotkey("y", "Off")
    try Hotkey("Y", "Off")
    HotstringGeminiBanner_Hide()

    geminiChromeHwnd := GeminiNavigateFocusAndPasteFirstSnippet("", false)
    if (!geminiChromeHwnd)
        geminiChromeHwnd := WinExist("A")
    didAutoSubmit := false
    if (g_HotstringGeminiAutoSubmit && geminiChromeHwnd)
        didAutoSubmit := Gemini_WaitForPromptContentAndSubmit(geminiChromeHwnd)

    g_HotstringGeminiAutoSubmit := true

    if (g_HotstringGeminiRestoreHwnd && WinExist("ahk_id " g_HotstringGeminiRestoreHwnd)) {
        WinActivate("ahk_id " g_HotstringGeminiRestoreHwnd)
    }

    if (didAutoSubmit && geminiChromeHwnd)
        GeminiDelayedSubmitMonitorStartFromUtils(g_HotstringGeminiRestoreHwnd, geminiChromeHwnd)
}
