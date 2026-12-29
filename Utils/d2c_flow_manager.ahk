; =============================================================================
; Utils module: d2c_flow_manager.ahk
; D2C_FlowManager dictation-Gemini-Cursor state machine
; Extracted verbatim from Utils.ahk; loaded via #include into the
; Utils.ahk orchestrator / shared library entry point.
; =============================================================================

global D2C_DICTATION_PREVIEW_TRUNCATE_CHARS := 240

; Hold completion on screen: stop progress animation, fill bar, update message, block until hideMs elapses.
PasteWindow_FinishLoadingHold(state, holdMs := 1000, accentColor := "") {
    if (accentColor = "")
        accentColor := BANNER_ACCENT_SUCCESS
    try SetTimer(StandardLoadingBar_Tick, 0)
    catch {
    }
    try StandardLoadingBar_SetProgressValue(100)
    catch {
    }
    try StandardLoadingBar_Update(state, accentColor)
    catch {
    }
    if (holdMs > 0) {
        try StandardLoadingBar_Hide(holdMs)
        catch {
        }
        Sleep holdMs
    } else {
        try StandardLoadingBar_Hide(0)
        catch {
        }
    }
}

; Terminal completion copy + hold duration after visible-window paste automation.
PasteWindow_CompletionForPasteOutcome(autoSend, needsLearnPrompt) {
    if (needsLearnPrompt)
        return { state: "✅ Pasted — save main field?", holdMs: 500 }
    if (autoSend)
        return { state: "✅ Sent — you can continue", holdMs: 1400 }
    return { state: "✅ Pasted — you can continue", holdMs: 900 }
}

; Checks if a window/tab title matches the given companion name/identity.
; Ultra-fast string check (<10 microseconds), zero UIA overhead.
D2C_CompanionTitleMatches(title, companion) {
    if (title = "")
        return false
    companion := StrLower(Trim(companion))
    if (companion = "gemini")
        return IsConsumerGeminiChromeTitle(title)
    if (companion = "enterprise")
        return GeminiEnterprise_TitleMatches(title)
    if (companion = "copilot")
        return CopilotWeb_TitleMatchesCopilot(title)
    if (companion = "chatgpt")
        return InStr(title, "chatgpt", false) > 0
    return IsConsumerGeminiChromeTitle(title) || GeminiEnterprise_TitleMatches(title) || CopilotWeb_TitleMatchesCopilot(
        title) || InStr(title, "chatgpt", false) > 0
}

; Generic/placeholder titles for fresh AI chats before they get renamed to a specific conversation topic.
D2C_IsGenericCompanionTitle(title, companion) {
    if (title = "")
        return true
    t := StrLower(Trim(title))
    ; Strip browser suffix: " - Google Chrome", " - Microsoft Edge", etc.
    t := RegExReplace(t, "\s*-\s*(google chrome|microsoft edge|edge|chrome).*$", "")
    t := Trim(t)
    companion := StrLower(Trim(companion))
    if (companion = "gemini")
        return (t = "gemini" || t = "google gemini" || t = "gemini advanced")
    if (companion = "enterprise")
        return (t = "askbosch" || t = "ask bosch" || t = "gemini enterprise" || t = "vertex ai search")
    if (companion = "copilot")
        return (t = "copilot" || t = "microsoft copilot" || InStr(t, "copilot: your ai companion"))
    if (companion = "chatgpt")
        return (t = "chatgpt" || t = "new chat" || t = "chatgpt - new chat")
    return false
}

; Returns true if the user switched tabs on Chrome away from the generating conversation,
; closed the window, or navigated away.
; Extremely lightweight: purely Win32 title comparison, no UIA.
D2C_CompanionTabSwitched(hwnd, companion, initialTitle := "") {
    if (!hwnd || !DllCall("IsWindow", "ptr", hwnd) || !WinExist("ahk_id " hwnd))
        return true
    currentTitle := ""
    try currentTitle := WinGetTitle("ahk_id " hwnd)
    catch
        return true
    if (currentTitle = "")
        return true
    ; If the active tab no longer matches the companion at all (e.g. switched to YouTube, Docs, GitHub, etc.):
    if (!D2C_CompanionTitleMatches(currentTitle, companion))
        return true
    ; If we had an initial title recorded and it was an established conversation name:
    if (initialTitle != "" && currentTitle != initialTitle) {
        if (!D2C_IsGenericCompanionTitle(initialTitle, companion))
            return true
    }
    return false
}

; True when this companion window is still generating. One targeted stop lookup per call.
D2C_CompanionHasStop(hwnd, companion) {
    return AiGeneratingWatcher_IsGenerating(hwnd, companion, D2C_ProbeCompanionHasStop)
}

D2C_ProbeCompanionHasStop(hwnd, companion) {
    if (AiCompanionMode_IsCDP(companion))
        return AiCompanionCDP_Status(companion).generating
    if (!hwnd || !WinExist("ahk_id " hwnd))
        return false
    companion := StrLower(Trim(companion))
    try {
        if (companion = "copilot") {
            root := CopilotWeb_ReadRootFromHwnd(hwnd)
            return IsObject(root) && !!CopilotWeb_FindStopGenerating(root)
        }
        if (companion = "enterprise") {
            root := GeminiEnterprise_ReadRootFromHwnd(hwnd)
            return IsObject(root) && !!GeminiEnterprise_FindStopButton(root)
        }
        if (companion = "gemini") {
            root := UIA.ElementFromHandle(hwnd)
            return Gemini_HasGeneratingStopButtonForUia(root)
        }
        if (companion = "chatgpt") {
            root := UIA.ElementFromHandle(hwnd)
            return !!ChatGPT_FindStopButton(root)
        }
        root := UIA.ElementFromHandle(hwnd)
        if (!IsObject(root))
            return false
        for n in ["Stop streaming", "Interromper transmissão", "Stop response"] {
            try {
                if (root.FindElement({ Name: n, Type: "Button" }))
                    return true
            } catch {
            }
        }
    } catch {
    }
    return false
}

; Self-chat names: "@eduardoassis" and legacy "eu (" plus fast-typing neighbors (dropped space, extra letter, wrong bracket).
D2C_WhatsAppIsSelfContact(contact) {
    compact := StrLower(Trim(contact))
    compact := RegExReplace(compact, "\s+")
    if (compact = "")
        return false
    aliases := Map(
        "@eduardoassis", true,
        "eduardoassis", true,
        "eu(", true,
        "eu", true,
        "e(", true,
        "eu)", true,
        "e()", true,
        "eu((", true,
        "euu(", true,
        "euu", true,
        "ue(", true,
        "ue", true,
        "eu[", true,
        "eu]", true
    )
    if (aliases.Has(compact))
        return true
    return !!RegExMatch(compact, "^e+u+\W{0,3}$")
}

global g_WhatsAppSelfPasteChoice := ""
global g_WhatsAppSelfPasteActive := false

D2C_WhatsAppSelfPaste_Finish(choice) {
    global g_WhatsAppSelfPasteChoice, g_WhatsAppSelfPasteActive
    if (!g_WhatsAppSelfPasteActive)
        return
    g_WhatsAppSelfPasteChoice := choice
    g_WhatsAppSelfPasteActive := false
}

D2C_WhatsAppSelfPaste_OnYes(*) {
    D2C_WhatsAppSelfPaste_Finish("yes")
}

D2C_WhatsAppSelfPaste_OnSkip(*) {
    D2C_WhatsAppSelfPaste_Finish("")
}

; 4s Interactive Input. Y confirms; Esc or timeout leaves the chat untouched.
D2C_WhatsAppSelfPaste_Confirm() {
    global g_WhatsAppSelfPasteChoice, g_WhatsAppSelfPasteActive, g_StandardLoadingBarIsKeysOverlay
    g_WhatsAppSelfPasteChoice := ""
    g_WhatsAppSelfPasteActive := true
    keyCallbacks := Map(
        "Y", D2C_WhatsAppSelfPaste_OnYes,
        "Escape", D2C_WhatsAppSelfPaste_OnSkip
    )
    StandardLoadingBar_ShowWithKeys(
        "❓ Paste and send to yourself? (4s)",
        keyCallbacks,
        4000,
        0,
        D2C_WhatsAppSelfPaste_OnSkip,
        BANNER_ACCENT_INTERMEDIATE,
        520,
        17,
        "",
        true,
        "[Y] Yes  [Esc] Skip",
        true,
        true,
        false
    )
    startTick := A_TickCount
    deadline := startTick + 5500
    while (g_WhatsAppSelfPasteActive) {
        if (A_TickCount >= deadline || ((A_TickCount - startTick) > 250 && !g_StandardLoadingBarIsKeysOverlay)) {
            D2C_WhatsAppSelfPaste_Finish("")
            try StandardLoadingBar_CloseKeysOverlay()
            break
        }
        Sleep 30
    }
    return g_WhatsAppSelfPasteChoice = "yes"
}

D2C_WhatsAppClipHasPayload(clipData) {
    try return (IsObject(clipData) && clipData.Size > 0)
    catch {
        return false
    }
}

; Put every clipboard format back (text, image, files). Text-only ClipWait times out on images.
D2C_WhatsAppRestoreClip(clipData) {
    if (!D2C_WhatsAppClipHasPayload(clipData))
        return false
    loop 5 {
        before := DllCall("user32\GetClipboardSequenceNumber", "UInt")
        try A_Clipboard := clipData
        catch {
            Sleep 120
            continue
        }
        deadline := A_TickCount + 900
        while (A_TickCount < deadline) {
            seq := DllCall("user32\GetClipboardSequenceNumber", "UInt")
            ; Second arg 1: any format, not text. Image-only data never satisfies text ClipWait.
            if (seq != before && ClipWait(0.3, 1))
                return true
            Sleep 40
        }
        Sleep 80
    }
    return false
}

; Event-mode Ctrl+V so Chrome/WhatsApp receives it after the banner took focus.
D2C_WhatsAppSendCtrlV(hwnd) {
    if (hwnd > 0 && !WinActive("ahk_id " hwnd))
        WhatsAppJump_ActivateHwnd(hwnd, 2)
    Send "{LWin Up}{RWin Up}{LAlt Up}{RAlt Up}{LShift Up}{RShift Up}{LCtrl Up}{RCtrl Up}"
    prevMode := A_SendMode
    prevDelay := A_KeyDelay
    prevDuration := A_KeyDuration
    try {
        SendMode "Event"
        SetKeyDelay 40, 30
        if (hwnd > 0 && WinActive("ahk_id " hwnd))
            Send "^v"
        else if (hwnd > 0)
            ControlSend "^v", , "ahk_id " hwnd
        else
            Send "^v"
    } finally {
        try SendMode prevMode
        try SetKeyDelay prevDelay, prevDuration
    }
}

; clipData is ClipboardAll captured before the contact search overwrote the clipboard.
; pressEnter: self-chat waits 1s so the paste (including an image) can land, then sends.
D2C_WhatsAppPastePayload(clipData, pressEnter := false) {
    hwnd := WhatsAppJump_FindHwnd()
    if (hwnd <= 0 || !WhatsAppJump_ActivateHwnd(hwnd, 3)) {
        ShowCenteredOverlay_Utils("❌ Could not focus WhatsApp to send.", 2500, BANNER_ACCENT_ERROR)
        return false
    }
    WhatsAppJump_FocusComposer(hwnd)
    Sleep 150
    if (!D2C_WhatsAppRestoreClip(clipData)) {
        ShowCenteredOverlay_Utils("❌ CLIPBOARD ERROR - COULD NOT RESTORE DICTATION", 3000, BANNER_ACCENT_ERROR)
        return false
    }
    ; Clipboard must be closed before WhatsApp reads it.
    Sleep 100
    D2C_WhatsAppSendCtrlV(hwnd)
    if (pressEnter) {
        Sleep 1200
        if (hwnd > 0 && !WinActive("ahk_id " hwnd))
            WhatsAppJump_ActivateHwnd(hwnd, 2)
        prevMode := A_SendMode
        prevDelay := A_KeyDelay
        prevDuration := A_KeyDuration
        try {
            SendMode "Event"
            SetKeyDelay 40, 30
            if (hwnd > 0 && WinActive("ahk_id " hwnd))
                Send "{Enter}"
            else if (hwnd > 0)
                ControlSend "{Enter}", , "ahk_id " hwnd
            else
                Send "{Enter}"
        } finally {
            try SendMode prevMode
            try SetKeyDelay prevDelay, prevDuration
        }
        Sleep 250
    } else {
        Sleep 600
    }
    return true
}

; =============================================================================
; D2C_FlowManager: Unified state machine for Dictation → Gemini → Cursor flow.
; Replaces legacy fragmented functions with a central authority to prevent race conditions.
; =============================================================================
class D2C_FlowManager {
    static _instance := 0

    static GetInstance() {
        if (!D2C_FlowManager._instance)
            D2C_FlowManager._instance := D2C_FlowManager()
        return D2C_FlowManager._instance
    }

    __New() {
        this.Reset()
    }

    Reset() {
        global g_AiCompanionResponseWatchArmedBySend
        try {
            if (this.MonitorTimer)
                SetTimer(this.MonitorTimer, 0)
        } catch {
        }
        g_AiCompanionResponseWatchArmedBySend := false
        this.CurrentPhase := "Idle"
        this.OriginHwnd := 0
        this.GeminiHwnd := 0
        this.CursorHwnd := 0
        this.CompanionId := ""
        this.MonitorTimer := ""
        this.MonitorRetryCount := 0
        this.MonitorMaxRetries := 300 ; 150s
        this.MonitorButtonEverFound := false
        this.MonitorLastCheckTick := 0
        this.HasCopiedForThisResponse := false
        this.AutoCopiedClipSeq := 0
        this.ShowReplyHereAfterSend := false
        this.MonitorInitialTitle := ""
        this.CdpReplyCountBefore := -1
        this.CdpTargetId := ""
    }

    ; --- Entry Points ---

    StartFromDictation() {
        global g_D2C_DictationSubmitMenuCycleFinished
        if (g_D2C_DictationSubmitMenuCycleFinished)
            return
        ; Same-wave duplicates use g_D2C_DictationSubmitMenuCycleFinished.
        ; PromptingSubmit (e.g. post-[B] menu still open) must be closed and replaced
        ; so a new dictation wave can show Send dictation? again.
        if (this.CurrentPhase != "Idle") {
            try StandardLoadingBar_CloseKeysOverlay()
            try StandardLoadingBar_Hide(0)
        }
        this.Reset()
        this.OriginHwnd := 0
        try this.OriginHwnd := WinGetID("A")
        this.PromptForGeminiSubmit()
    }

    StartFromHotstring() {
        if (this.CurrentPhase != "Idle") {
            return
        }
        this.Reset()
        this.OriginHwnd := WinActive("A")
        this.ExecuteGeminiSubmit(true)
    }

    StartFromClipboard(originHwnd := 0) {
        if (!originHwnd) {
            global g_UtilitySelectorRestoreHwnd
            try {
                if (g_UtilitySelectorRestoreHwnd && DllCall("IsWindow", "ptr", g_UtilitySelectorRestoreHwnd))
                    originHwnd := g_UtilitySelectorRestoreHwnd
            } catch {
                originHwnd := 0
            }
        }
        if (!originHwnd) {
            try originHwnd := WinGetID("A")
            catch {
                originHwnd := 0
            }
        }
        if (!AiCompanion_GetClipboardPastePayload()) {
            ShowCenteredOverlay_Utils("❌ Clipboard is empty — nothing to send.", 2000, BANNER_ACCENT_ERROR)
            return false
        }
        this.Reset()
        if (originHwnd && WinExist("ahk_id " originHwnd))
            this.OriginHwnd := originHwnd
        else
            this.OriginHwnd := 0
        return this.ExecuteGeminiSubmit(true, "", true)
    }

    ; --- Phase 1: Submit Prompt ---

    PromptForGeminiSubmit() {
        this.CurrentPhase := "PromptingSubmit"
        ; Drop a stuck Win/Ctrl/Alt from the stop chord so V is not Clip Angel's Ctrl+Alt+V.
        try UtilityShortcuts_ReleaseStuckModifiers()
        catch {
        }
        cancelCb := this.OnSubmitN.Bind(this)
        keyCallbacks := Map(
            "D", this.OnSubmitH.Bind(this),
            "H", this.OnSubmitH.Bind(this),
            "G", this.OnSubmitG.Bind(this),
            "A", this.OnSubmitA.Bind(this),
            "T", this.OnSubmitT.Bind(this),
            "I", this.OnSubmitI.Bind(this),
            "U", this.OnSubmitU.Bind(this),
            "Y", this.OnSubmitY.Bind(this),
            "S", this.OnSubmitS.Bind(this),
            "V", this.OnSubmitV.Bind(this),
            "W", this.OnSubmitW.Bind(this),
            "E", this.OnSubmitE.Bind(this),
            "F", this.OnSubmitF.Bind(this),
            "O", this.OnSubmitO.Bind(this),
            "M", this.OnSubmitM.Bind(this),
            "K", this.OnSubmitK.Bind(this),
            "Z", this.OnSubmitZ.Bind(this),
            "P", this.OnSubmitP.Bind(this),
            "R", this.OnSubmitR.Bind(this),
            "L", this.OnSubmitL.Bind(this),
            "C", this.OnSubmitC.Bind(this),
            "B", this.OnSubmitB.Bind(this),
            "J", this.OnSubmitJ.Bind(this),
            "X", this.OnSubmitX.Bind(this),
            "N", cancelCb,
            "Escape", cancelCb
        )
        dictatedText := ""
        try dictatedText := A_Clipboard
        catch {
            dictatedText := ""
        }
        StandardLoadingBar_ShowWithKeys(
            "❓ Send dictation? (5s)",
            keyCallbacks,
            D2C_SUBMIT_MENU_TIMEOUT_MS,
            0,
            this.OnSubmitTimeout.Bind(this),
            BANNER_ACCENT_INTERMEDIATE, 1000, 17, "", true,
            "[D] Display  [H] Here  [G] Grammar  [A] AI opt  [T] Tasks pack  [I] Finance daily  [U] Outlook event  [Y] Send  [S] Paste only  [V] Paste dictated  [W] Paste to window  [E] Paste & send  [F] Favorite  [O] Clip Angel  [M] Teams to  [K] Teams paste  [Z] WhatsApp  [P] Spotify  [R] Replay  [B] Model+retranscribe  [J] Dictate again  [L] Email note  [C] Chrome  [X] Expand  [N]/Esc Cancel",
            true,
            true,
            true
        )
        StandardLoadingBar_ShowPreviewContainer(dictatedText, {
            truncateChars: D2C_DICTATION_PREVIEW_TRUNCATE_CHARS,
            noActivate: true
        })
    }

    ; [X] Expand & Pause: stop the auto-submit timer and expand Container 2 to show full dictated text.
    OnSubmitX(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return ""
        StandardLoadingBar_PauseKeysTimeout("⏸ Send dictation? (Paused — choose an action)")
        StandardLoadingBar_ExpandPreviewContainer()
        return "KEEP_OPEN"
    }

    ; OriginHwnd is captured when the submit menu opens, before the keys overlay activates.
    ActivateOriginForPaste() {
        if (!this.OriginHwnd || !WinExist("ahk_id " this.OriginHwnd))
            return
        WinActivate("ahk_id " this.OriginHwnd)
        if (!WinActive("ahk_id " this.OriginHwnd))
            WinWaitActive("ahk_id " this.OriginHwnd, , 0.3)
    }

    OnSubmitG(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return
        this.ExecuteGeminiSubmit(true, "grammar")
    }

    OnSubmitA(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return
        this.ExecuteGeminiSubmit(true, "aiopt")
    }

    OnSubmitT(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return
        this.ExecuteGeminiSubmit(true, "task_pack")
    }

    OnSubmitI(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return
        this.ExecuteGeminiSubmit(true, "finance_daily")
    }

    OnSubmitU(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return
        this.ExecuteGeminiSubmit(true, "outlook_event")
    }

    OnSubmitD(*) {
        this.OnSubmitH()
    }

    OnSubmitY(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return
        this.ExecuteGeminiSubmit(true)
    }

    ; [D] Display / [H] Here: Same send as [Y]. When the reply is done, copy it back onto OriginHwnd
    ; and show the full text in a banner. Skips the Response ready menu.
    OnSubmitH(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return
        this.ShowReplyHereAfterSend := true
        this.ExecuteGeminiSubmit(true)
    }

    OnSubmitS(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return
        this.ExecuteGeminiSubmit(false)
    }

    OnSubmitV(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return
        this.PasteDictationToActiveWindow()
    }

    ; Shared pick step for #!+L / submit [W] / response paste-window keys / #!+p [W].
    ; Returns { targetHwnd, autoSend: true } or false if picker cancelled.
    PickVisiblePasteTargetAndAutoSend(originHwnd := 0) {
        if (!originHwnd)
            try originHwnd := WinGetID("A")
        targetHwnd := Dictation_ShowVisiblePasteSelector(originHwnd)
        if (!targetHwnd || !WinExist("ahk_id " targetHwnd))
            return false
        return { targetHwnd: targetHwnd, autoSend: true }
    }

    ; Shared by menu [W] and #!+L global hotkey.
    ; Pick a visible window, paste the OS clipboard (^v), and press Enter. Does not touch Clip Angel.
    ; If exe+title/url has a saved main field (paste_field_mappings.ini), focus it first.
    ; If unmapped, after paste prompt Y/N to learn/persist the focused field.
    ; After paste (+ learn prompt), restores focus to originHwnd (window active before the picker).
    PasteClipboardToVisibleWindow(originHwnd := 0, onDone := "") {
        if (!originHwnd)
            try originHwnd := WinGetID("A")
        picked := this.PickVisiblePasteTargetAndAutoSend(originHwnd)
        if (!picked)
            return false
        SetTimer(this._FinishDeferredPaste.Bind(this, picked.targetHwnd, onDone, picked.autoSend, originHwnd), -50)
        return true
    }

    ; restoreHwnd: window that was active before the picker; restored after paste (+ learn prompt).
    _FinishDeferredPaste(targetHwnd, onDone, autoSend := false, restoreHwnd := 0) {
        mappingResult := { hasMapping: false, focused: false }
        pasteCompleted := false
        try {
            if (!WinExist("ahk_id " targetHwnd)) {
                StandardLoadingBar_Show("❌ Window not found", BANNER_ACCENT_ERROR, {
                    passive: true,
                    centerOnHwnd: 0,
                    passiveBgColor: BANNER_ACCENT_ERROR
                })
                PasteWindow_FinishLoadingHold("❌ Window not found", 2000, BANNER_ACCENT_ERROR)
            } else {
                StandardLoadingBar_Show("⏳ Activating window...", BANNER_ACCENT_INTERMEDIATE, {
                    passive: false,
                    centerOnHwnd: targetHwnd
                })

                try WinActivate("ahk_id " targetHwnd)
                if (!WinActive("ahk_id " targetHwnd))
                    WinWaitActive("ahk_id " targetHwnd, , 0.3)
                Sleep 60

                mappingResult := PasteField_FocusMappedField(targetHwnd)
                if (mappingResult.hasMapping) {
                    StandardLoadingBar_Update("⏳ Focusing main field...", BANNER_ACCENT_INTERMEDIATE)
                    if (!mappingResult.focused) {
                        loop 2 {
                            try WinActivate("ahk_id " targetHwnd)
                            Sleep 40
                            mappingResult := PasteField_FocusMappedField(targetHwnd)
                            if (mappingResult.focused)
                                break
                        }
                    }
                }

                StandardLoadingBar_Update("⏳ Pasting...", BANNER_ACCENT_INTERMEDIATE)
                try WinActivate("ahk_id " targetHwnd)
                Sleep 40
                Send "^v"
                Sleep 120
                if (autoSend) {
                    StandardLoadingBar_Update("⏳ Sending...", BANNER_ACCENT_INTERMEDIATE)
                    Send "{Enter}"
                    Sleep 180
                }
                pasteCompleted := true
            }
        } catch {
            try StandardLoadingBar_Update("❌ Paste failed", BANNER_ACCENT_ERROR)
            catch {
            }
            PasteWindow_FinishLoadingHold("❌ Paste failed", 2000, BANNER_ACCENT_ERROR)
        }

        if (pasteCompleted) {
            needsLearn := !mappingResult.hasMapping
            completion := PasteWindow_CompletionForPasteOutcome(autoSend, needsLearn)
            PasteWindow_FinishLoadingHold(completion.state, completion.holdMs)
            ; Capture focused-field signature while target still has focus.
            if (needsLearn)
                PasteField_PromptSaveMainField(targetHwnd)
            ; Return OS focus to the window that was active before the picker.
            if (restoreHwnd && restoreHwnd != targetHwnd && WinExist("ahk_id " restoreHwnd)) {
                if (autoSend)
                    Sleep CURSOR_TRANSFER_POST_ENTER_BEFORE_RESTORE_MS
                Handy_RestorePrevWindow(restoreHwnd, targetHwnd)
            }
        }

        if (onDone)
            onDone.Call()
    }

    ; [W] Pick a visible window, paste OS clipboard (^v), end flow.
    OnSubmitW(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return
        this.CurrentPhase := "PickingVisiblePaste"
        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
        HideDictationIndicator()

        onDone := this._OnSubmitWDone.Bind(this)
        if (this.PasteClipboardToVisibleWindow(this.OriginHwnd, onDone)) {
            return
        }
        ; Picker cancelled or post-pick Esc — restore submit menu; keep OriginHwnd.
        this.PromptForGeminiSubmit()
    }

    _OnSubmitWDone() {
        global g_D2C_DictationSubmitMenuCycleFinished
        g_D2C_DictationSubmitMenuCycleFinished := true
        this.Reset()
    }

    ; Paste dictated text into the field that is focused now, then end the D2C flow (menu [V]).
    PasteDictationToActiveWindow() {
        global g_D2C_DictationSubmitMenuCycleFinished

        this.CurrentPhase := "PastingDictation"
        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
        HideDictationIndicator()

        ; Release modifiers before Ctrl+V so a stuck Alt cannot become Clip Angel's Ctrl+Alt+V.
        try UtilityShortcuts_ReleaseStuckModifiers()
        catch {
        }
        text := Dictation_WaitForCompletedText(1500)
        if (text = "") {
            ShowCenteredOverlay_Utils("❌ Dictation text was not copied", 2000, BANNER_ACCENT_ERROR)
            g_D2C_DictationSubmitMenuCycleFinished := true
            this.Reset()
            return
        }
        try {
            A_Clipboard := text
            if !ClipWait(1)
                Sleep 50
        } catch {
        }
        Send("^v")

        g_D2C_DictationSubmitMenuCycleFinished := true
        this.Reset()
    }

    ; Paste at the field that was focused when E was pressed, then Enter (no Gemini).
    OnSubmitE(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return

        ; Lock target at keypress time: last text field the user selected before pressing E.
        targetHwnd := 0
        try targetHwnd := WinGetID("A")

        this.CurrentPhase := "PastingSendHere"
        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
        HideDictationIndicator()

        if (targetHwnd && WinExist("ahk_id " targetHwnd)) {
            try WinActivate("ahk_id " targetHwnd)
            if (!WinActive("ahk_id " targetHwnd))
                WinWaitActive("ahk_id " targetHwnd, , 0.2)
        }
        Sleep 60
        Send("^v")
        Sleep 150
        Send("{Enter}")

        global g_D2C_DictationSubmitMenuCycleFinished
        g_D2C_DictationSubmitMenuCycleFinished := true
        this.Reset()
    }

    ; [F] Mark newest Clip Angel clip (dictation) as favorite; no Gemini.
    OnSubmitF(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return
        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
        HideDictationIndicator()
        try {
            clipRaw := A_Clipboard
            clip := Trim(clipRaw)
            if (clip = "" || StrLen(clip) < 10) {
                ShowCenteredOverlay_Utils("❌ Nothing to favorite - clipboard empty or too short", 2000,
                    BANNER_ACCENT_ERROR)
                if (this.OriginHwnd && WinExist("ahk_id " this.OriginHwnd))
                    WinActivate("ahk_id " this.OriginHwnd)
                return
            }
            MarkLastClipAsFavorite("first", true)
        } finally {
            global g_D2C_DictationSubmitMenuCycleFinished
            g_D2C_DictationSubmitMenuCycleFinished := true
            this.Reset()
        }
    }

    ; [O] Open Clip Angel (Row 0), then Edit text (F4). Shared with Copy-response [O].
    OnSubmitO(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return
        StandardLoadingBar_CloseKeysOverlay()
        HideDictationIndicator()
        try {
            this._OpenClipAngelEditForOrigin(this.OriginHwnd)
        } finally {
            global g_D2C_DictationSubmitMenuCycleFinished
            g_D2C_DictationSubmitMenuCycleFinished := true
            this.Reset()
        }
    }

    ; Open Clip Angel on newest clip and Edit text (F4) — same path as #!+p [O] / HotkeyCopy_OnClipAngelEdit.
    _OpenClipAngelEditForOrigin(originHwnd := 0) {
        if !ClipAngel_TryAcquireAutomationLock()
            return

        StandardLoadingBar_Show("⏳ Clip Angel: opening...", BANNER_ACCENT_INTERMEDIATE)
        try {
            if (!originHwnd)
                try originHwnd := WinGetID("A")
            originMon := GetAhkMonitorIndexFromHwnd(originHwnd)

            ActivateClipAngelWithFocusCorrection(true, originMon, true)
            clipHwnd := ClipAngel_MainHwnd()
            if (!clipHwnd) {
                StandardLoadingBar_Update("❌ Clip Angel: window not found", BANNER_ACCENT_ERROR)
                return
            }

            if (!WinWaitActive("ahk_id " clipHwnd, , 0.6)) {
                StandardLoadingBar_Update("❌ Clip Angel: failed to activate", BANNER_ACCENT_ERROR)
                return
            }

            StandardLoadingBar_Update("⏳ Clip Angel: opening editor...", BANNER_ACCENT_INTERMEDIATE)
            ClipAngel_LeaveFavoritesFilter(clipHwnd)
            priorSendLevel := A_SendLevel
            SendLevel 0
            SendInput "{Tab}"
            Sleep 40
            SendInput "^a"
            Sleep 40
            SendInput "^c"
            try ClipWait(0.3)
            catch {
            }
            SendInput "{F10}"
            ClipAngel_UiaWaitPreviewFocused(clipHwnd, 150)
            SendInput "{Up}"
            Sleep 40
            SendInput "{F4}"
            SendLevel priorSendLevel

            StandardLoadingBar_Update("⏳ Clip Angel: maximizing...", BANNER_ACCENT_INTERMEDIATE)
            TryMaximizeWindow(clipHwnd)
            StandardLoadingBar_Update("✅ Clip Angel: ready", BANNER_ACCENT_SUCCESS)
        } finally {
            StandardLoadingBar_Hide(350)
            ClipAngel_ReleaseAutomationLock()
        }
    }

    OnSubmitN(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return
        this.DismissSubmitPromptInstantly()
    }

    ; N / Esc: close the Send dictation? menu immediately (no follow-up banner).
    DismissSubmitPromptInstantly() {
        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
        global g_D2C_DictationSubmitMenuCycleFinished
        g_D2C_DictationSubmitMenuCycleFinished := true
        this.Reset()
    }

    ; [M] Prompt for Teams contact, jump to chat, paste dictated text (no Enter).
    OnSubmitM(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return

        this.CurrentPhase := "PastingToTeams"
        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
        HideDictationIndicator()

        messageText := A_Clipboard
        clipSaved := ClipboardAll()

        try {
            ib := InputBox("Enter a Teams contact name:", "Jump to Chat")
            contact := Trim(ib.Value)
            if (ib.Result = "Cancel" || contact = "") {
                return
            }

            if (ChatCDP_IsEnabled("teams")) {
                clipText := ""
                tempFiles := []
                staged := AiCompanion_StageClipboardForCdp(&clipText, &tempFiles)
                filePaths := (staged != false) ? staged : []
                if (clipText = "" && !filePaths.Length)
                    clipText := messageText
                StandardLoadingBar_Show("⏳ Sending to Teams (" . contact . ") via CDP…", BANNER_ACCENT_INTERMEDIATE)
                res := { ok: false, error: "CDP failed" }
                try {
                    res := ChatCDP_Jump("teams", contact, clipText, filePaths, false, true)
                } finally {
                    for tmp in tempFiles {
                        try {
                            if (FileExist(tmp))
                                FileDelete(tmp)
                        } catch {
                        }
                    }
                    StandardLoadingBar_Hide(0)
                }
                if (res.ok)
                    ShowCenteredOverlay_Utils("✅ Message ready in Teams (CDP)", 1400, BANNER_ACCENT_SUCCESS)
                else
                    ChatCDP_NotifyError("teams", res.error)
                return
            }

            if (!TeamsJumpToChat(contact, false)) {
                return
            }

            hwnd := TeamsJump_ResolveChatHwnd()
            if (hwnd <= 0) {
                ShowCenteredOverlay_Utils("❌ Could not find Teams chat.", 2500, BANNER_ACCENT_ERROR)
                return
            }
            if (TeamsJump_PasteAndVerify(hwnd, messageText, 3, false)) {
                if (this.OriginHwnd && this.OriginHwnd != hwnd && WinExist("ahk_id " this.OriginHwnd)) {
                    try WinActivate("ahk_id " this.OriginHwnd)
                    catch {
                    }
                }
                ShowCenteredOverlay_Utils("✅ Message ready in Teams", 1400, BANNER_ACCENT_SUCCESS)
            }
        } finally {
            A_Clipboard := clipSaved
            if (ClipWait(1)) {
            }
            global g_D2C_DictationSubmitMenuCycleFinished
            g_D2C_DictationSubmitMenuCycleFinished := true
            this.Reset()
        }
    }

    ; [K] Activate Teams chat, UIA-focus composer, paste dictated text (no contact picker, no Enter).
    OnSubmitK(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return

        this.CurrentPhase := "PastingToTeamsComposer"
        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
        HideDictationIndicator()

        messageText := A_Clipboard
        try {
            TeamsJump_PasteToComposer(messageText)
        } finally {
            global g_D2C_DictationSubmitMenuCycleFinished
            g_D2C_DictationSubmitMenuCycleFinished := true
            this.Reset()
        }
    }

    ; [Z] Prompt for WhatsApp contact, jump to chat, paste clipboard (no Enter).
    ; Self-chat ("eu (" and close typos): 4s banner; Y pastes every format, waits 1s, then Enter.
    OnSubmitZ(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return

        this.CurrentPhase := "PastingToWhatsApp"
        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
        HideDictationIndicator()

        clipSaved := ClipboardAll()
        sentSelf := false

        try {
            ib := InputBox("Enter a WhatsApp contact name:", "Jump to Chat")
            contact := Trim(ib.Value)
            if (ib.Result = "Cancel" || contact = "") {
                return
            }

            if (ChatCDP_IsEnabled("whatsapp")) {
                isSelf := D2C_WhatsAppIsSelfContact(contact)
                if (isSelf && !D2C_WhatsAppSelfPaste_Confirm())
                    return
                clipText := ""
                tempFiles := []
                staged := AiCompanion_StageClipboardForCdp(&clipText, &tempFiles)
                filePaths := (staged != false) ? staged : []
                StandardLoadingBar_Show("⏳ Sending to WhatsApp (" . contact . ") via CDP…", BANNER_ACCENT_INTERMEDIATE)
                res := { ok: false, error: "CDP failed" }
                try {
                    res := ChatCDP_Jump("whatsapp", contact, clipText, filePaths, isSelf, !isSelf)
                } finally {
                    for tmp in tempFiles {
                        try {
                            if (FileExist(tmp))
                                FileDelete(tmp)
                        } catch {
                        }
                    }
                    StandardLoadingBar_Hide(0)
                }
                if (res.ok) {
                    if (isSelf)
                        sentSelf := true
                    else
                        ShowCenteredOverlay_Utils("✅ Message ready in WhatsApp (CDP)", 1400, BANNER_ACCENT_SUCCESS)
                } else {
                    ChatCDP_NotifyError("whatsapp", res.error)
                }
                return
            }

            ; keepBarVisible so Loading Indication continues through paste.
            jumped := WhatsAppJumpToChat(contact, true)
            if (D2C_WhatsAppIsSelfContact(contact)) {
                ; Banner even when composer detection failed: the chat can still be open.
                WhatsAppJump_HideLoading()
                if (!D2C_WhatsAppSelfPaste_Confirm())
                    return
                if (!D2C_WhatsAppPastePayload(clipSaved, true))
                    return
                sentSelf := true
                return
            }
            if (!jumped)
                return

            WhatsAppJump_UpdateLoading("⏳ Pasting message...")
            if (!D2C_WhatsAppPastePayload(clipSaved, false)) {
                WhatsAppJump_HideLoading()
                return
            }
            StandardLoadingBar_Update("✅ Message ready in WhatsApp")
            Sleep 400
        } finally {
            WhatsAppJump_HideLoading()
            try A_Clipboard := clipSaved
            if (ClipWait(1, 1)) {
            }
            if (sentSelf)
                ShowCenteredOverlay_Utils("✅ Message sent in WhatsApp", 1500, BANNER_ACCENT_SUCCESS)
            global g_D2C_DictationSubmitMenuCycleFinished
            g_D2C_DictationSubmitMenuCycleFinished := true
            this.Reset()
        }
    }

    ; [R] Open Handy History and play the last recording.
    OnSubmitR(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return

        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
        HideDictationIndicator()

        global g_D2C_DictationSubmitMenuCycleFinished
        g_D2C_DictationSubmitMenuCycleFinished := true
        this.Reset()

        HandyReplay_PlayLastRecording()
    }

    ; [B] Toggle Nemotron Streaming 3.5 <-> Voxtral Mini 3B, re-transcribe newest History entry, copy, re-open menu.
    OnSubmitB(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return

        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
        HideDictationIndicator()

        originHwnd := this.OriginHwnd
        this.CurrentPhase := "Retranscribing"

        try {
            HandyRetranscribe_ToggleModelAndCopy()
        } catch {
            ShowCenteredOverlay_Utils("❌ Model toggle / re-transcribe failed.", 2200, BANNER_ACCENT_ERROR)
        }

        ; Keep origin for paste/send; do not mark cycle finished — menu continues.
        this.OriginHwnd := originHwnd
        this.PromptForGeminiSubmit()
    }

    ; [J] Close Send dictation? and immediately start Handy dictation again.
    OnSubmitJ(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return

        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
        HideDictationIndicator()

        global g_D2C_DictationSubmitMenuCycleFinished
        g_D2C_DictationSubmitMenuCycleFinished := true
        this.Reset()

        ; Defer out of the #InputLevel 10 keys-overlay hotkey thread before sending #!+0.
        SetTimer((*) => Dictation_StartAgainFromMenu("j"), -10)
    }

    ; [P] Open Spotify, Ctrl+K search, paste dictation, Enter, then immerse (play + fullscreen).
    OnSubmitP(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return

        this.CurrentPhase := "PlayingOnSpotify"
        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
        HideDictationIndicator()

        messageText := A_Clipboard

        try {
            SpotifyDictation_PlayFromClipboard(messageText)
        } finally {
            global g_D2C_DictationSubmitMenuCycleFinished
            g_D2C_DictationSubmitMenuCycleFinished := true
            this.Reset()
        }
    }

    ; [C] New Chrome window, paste dictation into address bar, Enter.
    OnSubmitC(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return

        this.CurrentPhase := "OpeningChromeNavigate"
        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
        HideDictationIndicator()

        messageText := A_Clipboard

        try {
            ChromeDictation_NavigateFromClipboard(messageText)
        } finally {
            global g_D2C_DictationSubmitMenuCycleFinished
            g_D2C_DictationSubmitMenuCycleFinished := true
            this.Reset()
        }
    }

    ; [L] Email note: new mail to both inboxes, dictated text as Subject.
    OnSubmitL(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return

        this.CurrentPhase := "CreatingEmailNote"
        StandardLoadingBar_CloseKeysOverlay()
        messageText := A_Clipboard
        StandardLoadingBar_Hide(0)
        HideDictationIndicator()

        try {
            EmailNote_Create(messageText)
        } finally {
            global g_D2C_DictationSubmitMenuCycleFinished
            g_D2C_DictationSubmitMenuCycleFinished := true
            this.Reset()
        }
    }

    OnSubmitTimeout(*) {
        if (this.CurrentPhase != "PromptingSubmit")
            return
        this.CancelFlow(GetGlobalAIProviderLabel() . " submission cancelled")
    }

    ; --- Phase 2: Submit Execute ---

    ; presetMode: "" = current clipboard; "grammar" | "aiopt" | "task_pack" | "finance_daily" | "outlook_event"
    ; load Utility Shortcuts prompt by char (Prompt Manager metadata applied via PreparedBodyForSend).
    ; Finance daily / registry presets: attach context files then paste prompt + dictation.
    ; Finance daily sends only (no wait / download / import); user finishes manually.
    ExecuteGeminiSubmit(autoSubmit := true, presetMode := "", playCompletionChime := false) {
        this.CurrentPhase := "Submitting"
        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
        HideDictationIndicator()

        optionalSnippet := ""
        registryPrompt := false
        useRegistryPastePath := false
        contextEntries := []
        attachCount := 0
        dictation := ""
        try dictation := A_Clipboard

        static presetCharMap := Map(
            "finance_daily", "d",
            "grammar", "1",
            "aiopt", "3",
            "task_pack", "k",
            "outlook_event", "o"
        )
        if (presetCharMap.Has(presetMode)) {
            PromptData_Load(true)
            charKey := presetCharMap[presetMode]
            registryPrompt := PromptData_FindByChar(charKey)
            if (!IsObject(registryPrompt) && (presetMode = "finance_daily" || presetMode = "task_pack" || presetMode = "outlook_event")) {
                missingMsg := (presetMode = "finance_daily") ? "⚠ Finance daily prompt not found (char d)"
                    : (presetMode = "task_pack") ? "⚠ Convert to Task pack prompt not found (char k)"
                    : "⚠ Outlook Calendar Event prompt not found (char o)"
                ShowCenteredOverlay_Utils(missingMsg, 2200, BANNER_ACCENT_ERROR)
                this.Reset()
                return
            }
            presetBody := ""
            if (IsObject(registryPrompt)) {
                presetBody := PromptData_PreparedBodyForSend(registryPrompt)
                if (presetBody = "") {
                    this.Reset()
                    return
                }
                useRegistryPastePath := true
            } else if (presetMode = "grammar") {
                presetBody := GetGrammarPromptText()
            } else if (presetMode = "aiopt") {
                presetBody := GetAioptPromptText()
            }
            optionalSnippet := D2C_CombinePresetWithDictation(presetBody, dictation)
        }

        ctx := AiCompanionCDP_CaptureChromeContext(this.OriginHwnd)
        isCdpOrigin := (ctx.hwnd && AiCompanionCDP_IsHwndCdpChrome(ctx.hwnd))
        this.CompanionId := (ctx.companion != "") ? ctx.companion : ResolveGlobalAICompanion()
        isNonCdpAiTab := (ctx.hwnd && ctx.companion != "" && !isCdpOrigin)
        useCdp := (!isNonCdpAiTab && AiCompanionMode_IsCDP(this.CompanionId))
        activeTitle := (isCdpOrigin && ctx.companion != "") ? ctx.title : ""
        aiLabel := (this.CompanionId = "enterprise") ? "Gemini Enterprise"
            : (this.CompanionId = "copilot") ? "Copilot"
            : (this.CompanionId = "gemini") ? "Gemini"
            : GetGlobalAIProviderLabel()
        if (useCdp) {
            filePaths := []
            tempFiles := []
            textToSend := (optionalSnippet != "") ? optionalSnippet : dictation
            hasClipDrop := false
            try hasClipDrop := Clipboard_HasFileDrop()
            catch {
                hasClipDrop := false
            }
            if (useRegistryPastePath) {
                resolved := UtilitySelector_ResolveContextEntries(registryPrompt)
                if (resolved = false) {
                    this.Reset()
                    return false
                }
                filePaths := UtilitySelector_ResolveCdpAttachFilePaths(registryPrompt, resolved.entries)
            } else if (textToSend = "" || (optionalSnippet = "" && hasClipDrop)) {
                clipText := ""
                staged := AiCompanion_StageClipboardForCdp(&clipText, &tempFiles)
                if (staged = false) {
                    ShowCenteredOverlay_Utils("❌ Could not read clipboard image/text for CDP send.", 2000, BANNER_ACCENT_ERROR)
                    this.Reset()
                    return false
                }
                filePaths := staged
                if (optionalSnippet = "")
                    textToSend := clipText
            }
            res := { ok: false, error: "CDP paste failed" }
            shownUploadBar := false
            try {
                if (filePaths.Length > 0) {
                    try {
                        StandardLoadingBar_Show(
                            "⏳ Uploading " . filePaths.Length . " file(s) to " . aiLabel . "…",
                            BANNER_ACCENT_INTERMEDIATE,
                            { passive: true, noActivate: true }
                        )
                        shownUploadBar := true
                    } catch {
                    }
                }
                res := AiCompanionCDP_Paste(this.CompanionId, textToSend, autoSubmit, filePaths, false, false, activeTitle)
            } finally {
                if (shownUploadBar) {
                    try StandardLoadingBar_Hide(0)
                    catch {
                    }
                }
                for tmp in tempFiles {
                    try {
                        if (FileExist(tmp))
                            FileDelete(tmp)
                    } catch {
                    }
                }
            }
            if (!res.ok) {
                AiCompanionCDP_NotifyError("Send to " . aiLabel, res.error, this.CompanionId)
                this.Reset()
                return false
            }
            this.GeminiHwnd := res.hwnd ? res.hwnd : 1
            this.CdpReplyCountBefore := res.HasProp("replyCountBefore") ? res.replyCountBefore : -1
            this.CdpTargetId := res.HasProp("targetId") ? res.targetId : ""
            if (autoSubmit) {
                if (!res.started) {
                    try ShowCenteredOverlay_Utils("❌ Send to " . aiLabel . " (CDP): submission did not start", 2200, BANNER_ACCENT_ERROR)
                    catch {
                    }
                    this.Reset()
                    return false
                }
                if (playCompletionChime)
                    Utils_PlayAICompanionSentChime()
                try ShowCenteredOverlay_Utils("🚀 Sent to " . aiLabel . " (CDP) — waiting for reply…", 1300, BANNER_ACCENT_INFO)
                catch {
                }
                this.StartGeminiMonitor()
                this.MonitorButtonEverFound := true
            } else {
                if (playCompletionChime)
                    Utils_PlayAICompanionPastedChime()
                try ShowCenteredOverlay_Utils("📋 Pasted to " . aiLabel . " (CDP)", 1200, BANNER_ACCENT_SUCCESS)
                catch {
                }
                this.Reset()
            }
            return true
        }
        if (useRegistryPastePath) {
            resolved := UtilitySelector_ResolveContextEntries(registryPrompt)
            if (resolved = false) {
                this.Reset()
                return
            }
            contextEntries := resolved.entries
            attachCount := IsObject(contextEntries) ? contextEntries.Length : 0
            ; Focus only (no ClipAngel paste). Attach Prompt Manager context, then paste once.
            if (this.CompanionId = "enterprise") {
                GeminiEnterprise_OpenOrFocus()
                this.GeminiHwnd := GetGeminiEnterpriseWindowHwnd()
            } else if (this.CompanionId = "copilot") {
                CopilotWeb_OpenOrFocus()
                this.GeminiHwnd := GetCopilotWebWindowHwnd()
            } else {
                SetTitleMatchMode(2)
                geminiHwnd := 0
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
                if (geminiHwnd) {
                    WinActivate("ahk_id " geminiHwnd)
                    WinWaitActive("ahk_id " geminiHwnd, , 2)
                } else {
                    WinActivate("ahk_exe chrome.exe")
                    WinWaitActive("ahk_exe chrome.exe", , 2)
                    geminiHwnd := WinExist("A")
                }
                try {
                    uia := geminiHwnd ? UIA_Browser("ahk_id " geminiHwnd) : UIA_Browser()
                    Gemini_FocusPromptWithChime(uia, { playChime: false, useAnchorFallback: true })
                } catch {
                }
                this.GeminiHwnd := geminiHwnd ? geminiHwnd : WinExist("A")
            }
            if (!this.GeminiHwnd)
                this.GeminiHwnd := WinExist("A")
            if (presetMode = "finance_daily") {
                try StandardLoadingBar_Show("⏳ Attaching finance context…", BANNER_ACCENT_INTERMEDIATE, {
                    passive: false,
                    centerOnHwnd: this.GeminiHwnd
                })
                catch {
                }
            }
            UtilitySelector_AttachPromptContextFiles(registryPrompt, contextEntries)
            if (optionalSnippet != "")
                InsertText(optionalSnippet)
        } else {
            if (isNonCdpAiTab && WinExist("ahk_id " ctx.hwnd)) {
                try {
                    WinActivate("ahk_id " ctx.hwnd)
                    WinWaitActive("ahk_id " ctx.hwnd, , 1.0)
                } catch {
                }
            }
            if (this.CompanionId = "enterprise") {
                this.GeminiHwnd := GeminiEnterprise_NavigateFocusAndPaste(optionalSnippet, false, isNonCdpAiTab, !playCompletionChime)
            } else if (this.CompanionId = "copilot") {
                this.GeminiHwnd := CopilotWeb_NavigateFocusAndPaste(optionalSnippet, false, !playCompletionChime)
            } else {
                this.GeminiHwnd := GeminiNavigateFocusAndPasteFirstSnippet(optionalSnippet, false, isNonCdpAiTab, !playCompletionChime)
            }
        }

        if (!useRegistryPastePath && !this.GeminiHwnd) {
            if (this.OriginHwnd && WinExist("ahk_id " this.OriginHwnd))
                AICompanion_RestoreOriginWindow(this.OriginHwnd, , true, "D2C_PasteFail")
            ShowCenteredOverlay_Utils("❌ Paste quality gate failed — composer did not receive clipboard.", 2200, BANNER_ACCENT_ERROR)
            this.Reset()
            return false
        }

        if (autoSubmit) {
            ; Shared Prompt Manager path for all companions (upload idle / chips / Send / confirm).
            ; Consumer Gemini without registry attaches keeps the classic content+submit helper.
            ; Completion watches start only after ConfirmAfterEnter returns working.
            if (this.CompanionId = "enterprise" || this.CompanionId = "copilot"
                || (useRegistryPastePath && attachCount > 0))
                submitted := PromptPaste_SubmitWhenReady(this.GeminiHwnd, this.CompanionId, attachCount)
            else
                submitted := Gemini_WaitForPromptContentAndSubmit(this.GeminiHwnd)
            if (!submitted) {
                if (this.OriginHwnd && WinExist("ahk_id " this.OriginHwnd))
                    WinActivate("ahk_id " this.OriginHwnd)
                this.Reset()
                return false
            }
            if (playCompletionChime)
                Utils_PlayAICompanionSentChime()
            this.StartGeminiMonitor()
        } else if (playCompletionChime) {
            Utils_PlayAICompanionPastedChime()
        }

        if (this.OriginHwnd && WinExist("ahk_id " this.OriginHwnd)) {
            Sleep 100
            if (!AICompanion_RestoreOriginWindow(this.OriginHwnd, this.GeminiHwnd, !playCompletionChime, "D2C_Submit")) {
                Sleep 150
                AICompanion_RestoreOriginWindow(this.OriginHwnd, this.GeminiHwnd, !playCompletionChime, "D2C_Submit")
            }
        }

        if (!autoSubmit)
            this.Reset()
        return true
    }

    ; --- Phase 3: Monitor ---

    StartGeminiMonitor() {
        ; A catalog Send click may already be watching this hwnd. Do not reset that timer.
        if (this.CurrentPhase = "Monitoring" && this.GeminiHwnd && this.MonitorTimer != "")
            return
        this.CurrentPhase := "Monitoring"
        this.MonitorRetryCount := 0
        this.MonitorButtonEverFound := false
        this.MonitorInitialTitle := ""
        try {
            if (this.GeminiHwnd && WinExist("ahk_id " this.GeminiHwnd))
                this.MonitorInitialTitle := WinGetTitle("ahk_id " this.GeminiHwnd)
        } catch {
        }
        this.MonitorTimer := this.CheckGeminiCompletion.Bind(this)
        SetTimer(this.MonitorTimer, 500)
    }

    IsCompanionTabSwitched(companion := "") {
        if (companion = "")
            companion := this.CompanionId != "" ? this.CompanionId : ResolveGlobalAICompanion()
        if (AiCompanionMode_IsCDP(companion))
            return false
        if (!this.GeminiHwnd || !DllCall("IsWindow", "ptr", this.GeminiHwnd) || !WinExist("ahk_id " this.GeminiHwnd))
            return true
        currentTitle := ""
        try currentTitle := WinGetTitle("ahk_id " this.GeminiHwnd)
        catch
            return true
        if (currentTitle = "")
            return true
        if (companion = "")
            companion := this.CompanionId != "" ? this.CompanionId : ResolveGlobalAICompanion()
        if (!D2C_CompanionTitleMatches(currentTitle, companion))
            return true
        if (this.MonitorInitialTitle != "" && currentTitle != this.MonitorInitialTitle) {
            if (D2C_IsGenericCompanionTitle(this.MonitorInitialTitle, companion))
                this.MonitorInitialTitle := currentTitle
            else
                return true
        } else if (this.MonitorInitialTitle = "") {
            this.MonitorInitialTitle := currentTitle
        }
        return false
    }

    CheckGeminiCompletion() {
        delta := this.MonitorLastCheckTick ? (A_TickCount - this.MonitorLastCheckTick) : -1
        this.MonitorLastCheckTick := A_TickCount
        if (this.CurrentPhase != "Monitoring") {
            SetTimer(this.MonitorTimer, 0)
            return
        }

        companion := this.CompanionId != "" ? this.CompanionId : ResolveGlobalAICompanion()

        ; If user switched tabs on Chrome or navigated away, deliberately cancel the flow
        ; without showing the "Response ready" banner. Fast title-only check (<10µs, no UIA).
        if (this.IsCompanionTabSwitched(companion)) {
            SetTimer(this.MonitorTimer, 0)
            this.Reset()
            return
        }

        this.MonitorRetryCount++
        if (this.MonitorRetryCount > this.MonitorMaxRetries) {
            SetTimer(this.MonitorTimer, 0)
            if (AiCompanionMode_IsCDP(companion)) {
                try ShowCenteredOverlay_Utils("⏱ Timed out waiting for " . GetGlobalAIProviderLabel() . " reply (CDP) — open companion to check", 3000, BANNER_ACCENT_ERROR)
                catch {
                }
            }
            this.Reset()
            return
        }

        if (AiCompanionMode_IsCDP(companion)) {
            tid := this.HasProp("CdpTargetId") ? this.CdpTargetId : ""
            st := AiCompanionCDP_Status(companion, "", tid)
            if (!st.ok)
                return
            if (st.generating) {
                this.MonitorButtonEverFound := true
                return
            }
            hasNewReply := (this.CdpReplyCountBefore >= 0) ? (st.replyCount > this.CdpReplyCountBefore && st.lastReplyLen > 0) : (this.MonitorButtonEverFound && st.lastReplyLen > 0)
            if (!hasNewReply)
                return

            SetTimer(this.MonitorTimer, 0)
            isTrulyDone := true
            prevLen := st.lastReplyLen
            loop 4 {
                Sleep 350
                st2 := AiCompanionCDP_Status(companion, "", tid)
                if (!st2.ok || st2.generating || st2.lastReplyLen <= 0
                    || (this.CdpReplyCountBefore >= 0 && st2.replyCount <= this.CdpReplyCountBefore)
                    || st2.lastReplyLen != prevLen) {
                    isTrulyDone := false
                    break
                }
            }
            if (isTrulyDone) {
                if (this.ShowReplyHereAfterSend) {
                    try ScriptSoundPlay(A_ScriptDir . "\assets\sounds\gemini-completion.wav")
                    catch {
                    }
                    this.CurrentPhase := "PromptingAction"
                    this.OnActionH()
                } else
                    this.PromptForResponseAction()
            } else {
                SetTimer(this.MonitorTimer, 500)
            }
            return
        }

        if (D2C_CompanionHasStop(this.GeminiHwnd, companion)) {
            this.MonitorButtonEverFound := true
            return
        }

        if (this.MonitorButtonEverFound) {
            ; Suspend timer to prevent re-entrancy during the 800ms Sleep block
            SetTimer(this.MonitorTimer, 0)

            isTrulyGone := true
            loop 5 {
                Sleep 250
                if (this.IsCompanionTabSwitched(companion)) {
                    this.Reset()
                    return
                }
                if (D2C_CompanionHasStop(this.GeminiHwnd, companion)) {
                    isTrulyGone := false
                    break
                }
            }

            if (isTrulyGone) {
                if (this.IsCompanionTabSwitched(companion)) {
                    this.Reset()
                    return
                }
                ; Timer is already stopped, proceed to next phase
                if (this.ShowReplyHereAfterSend) {
                    try ScriptSoundPlay(A_ScriptDir . "\assets\sounds\gemini-completion.wav")
                    catch {
                        ; Ignore chime failures
                    }
                    ; Reuse [H] Here on the response menu: copy, restore origin, show banner.
                    this.CurrentPhase := "PromptingAction"
                    this.OnActionH()
                } else
                    this.PromptForResponseAction()
            } else {
                ; False alarm, the button is still there. Resume polling.
                SetTimer(this.MonitorTimer, 500)
            }
        }
    }

    ; --- Phase 4: Action Prompt ---

    PromptForResponseAction() {
        ; Prevent duplicate banner spawns from timer re-entrancy
        if (this.CurrentPhase = "PromptingAction") {
            return
        }
        companion := this.CompanionId != "" ? this.CompanionId : ResolveGlobalAICompanion()
        if (this.IsCompanionTabSwitched(companion)) {
            this.Reset()
            return
        }
        this.CurrentPhase := "PromptingAction"
        ; Auto-copy as a shortcut (same copy core & copy.wav sound as [P]), while still
        ; showing the Response Ready banner so all actions—including [P] Copy again—remain available.
        autoCopied := false
        try autoCopied := this.DoCopyCore(false, false, false, true)
        catch
            autoCopied := false
        if (!autoCopied) {
            try ScriptSoundPlay(A_ScriptDir . "\assets\sounds\gemini-completion.wav")
            catch {
            }
        }
        ; If the auto-copied reply is an importable pack, run its import immediately
        ; (skipping the 5s keys overlay so it cannot conflict with the confirm GUI).
        ; Manual [I] Import remains in the banner below for all other responses / retries.
        if (autoCopied && ImportMgmt_TryAutoImportClipboard(this.Reset.Bind(this)))
            return
        ; Same destinations as #!+p. [D] Display shows the reply (same reader as #!+p [D]).
        ; [H] Here stays: Send dictation's [D] and [H] skip this menu and land on the same reader.
        ; Send dictation now uses [I] for Finance daily.
        ; Paste-window keys: pick target immediately → copy reply → paste (same as #!+p [W]).
        ; To add another letter with this identical workflow, append it to pasteWindowKeys and
        ; include it in the pk strip below.
        pasteWindowKeys := ["W"]
        keyCallbacks := Map(
            "P", this.OnActionP.Bind(this),
            "D", this.OnActionH.Bind(this),
            "H", this.OnActionH.Bind(this),
            "Y", this.OnActionY.Bind(this),
            "F", this.OnActionF.Bind(this),
            "I", this.OnActionI.Bind(this),
            "O", this.OnActionO.Bind(this),
            "N", this.OnActionN.Bind(this),
            "Escape", this.OnActionN.Bind(this)
        )
        for k in pasteWindowKeys
            keyCallbacks[k] := this.OnActionPasteWindow.Bind(this)
        if (companion != "enterprise")
            keyCallbacks["R"] := this.OnActionR.Bind(this)
        if (companion = "enterprise")
            pk :=
                "[P] Copy  [D] Display  [H] Here  [Y] Desktop  [F] Favorite  [I] Import  [W] Paste window  [O] Clip Angel  [N] No"
        else
            pk :=
                "[P] Copy  [D] Display  [H] Here  [Y] Desktop  [F] Favorite  [I] Import  [R] Read  [W] Paste window  [O] Clip Angel  [N] No"
        bannerPrompt := autoCopied
            ? "✅ Response ready (copied) — what next? (5s)"
            : "❓ Response ready — what next? (5s)"
        StandardLoadingBar_ShowWithKeys(
            bannerPrompt,
            keyCallbacks,
            D2C_SUBMIT_MENU_TIMEOUT_MS,
            0,
            this.OnActionTimeout.Bind(this),
            BANNER_ACCENT_INTERMEDIATE, 900, 17, "", true,
            pk,
            true,
            true
        )
    }

    ; [Y] Copy reply then export last Clip Angel clip to Desktop (same as #!+p [Y]).
    OnActionY(*) {
        if (this.CurrentPhase != "PromptingAction")
            return
        this.CleanupActionPrompt()
        try {
            if (!this.DoCopyCore(false, false)) {
                if (this.OriginHwnd && WinExist("ahk_id " this.OriginHwnd))
                    WinActivate("ahk_id " this.OriginHwnd)
                return
            }
            clipRaw := A_Clipboard
            clip := Trim(clipRaw)
            if (clip = "" || StrLen(clip) < 10) {
                ShowCenteredOverlay_Utils("❌ Copy failed or empty - try again", 2000, BANNER_ACCENT_ERROR)
                if (this.OriginHwnd && WinExist("ahk_id " this.OriginHwnd))
                    WinActivate("ahk_id " this.OriginHwnd)
                return
            }
            ClipAngel_WaitForClipboardIngest()
            ClipAngel_ExportLastClipToDesktop()
        } finally {
            this.Reset()
        }
    }

    OnActionR(*) {
        if (this.CurrentPhase != "PromptingAction")
            return
        this.ExecuteAction(true, false)
    }

    ; [P] Copy reply to clipboard only (same as #!+p [P]). Forces a fresh copy even if auto-copy already ran.
    OnActionP(*) {
        if (this.CurrentPhase != "PromptingAction")
            return
        this.CleanupActionPrompt()
        try {
            if (!this.DoCopyCore(false, false, true, false)) {
                if (this.OriginHwnd && WinExist("ahk_id " this.OriginHwnd))
                    WinActivate("ahk_id " this.OriginHwnd)
                return
            }
            ShowCenteredOverlay_Utils("✅ Copied", 800, BANNER_ACCENT_SUCCESS)
        } finally {
            this.Reset()
        }
    }

    ; [D] Display and [H] Here: copy reply, restore OriginHwnd, show the reading pane (same as #!+p [D]).
    ; [H] remains so Send dictation's [H] Here, which skips this menu, still opens that pane.
    OnActionH(*) {
        if (this.CurrentPhase != "PromptingAction")
            return
        ; Prompt monitor first. Reset() below clears OriginHwnd, and the copy focuses the companion.
        place := ShowCopiedResponse_CapturePromptWorkArea()
        origin := this.OriginHwnd
        this.CleanupActionPrompt()
        bannerText := ""
        showBanner := false
        try {
            if (!this.DoCopyCore(false, false)) {
                if (this.OriginHwnd && WinExist("ahk_id " this.OriginHwnd))
                    WinActivate("ahk_id " this.OriginHwnd)
                return
            }
            bannerText := A_Clipboard
            clip := Trim(bannerText)
            if (clip = "" || StrLen(clip) < 10) {
                ShowCenteredOverlay_Utils("❌ Copy failed or empty - try again", 2000, BANNER_ACCENT_ERROR)
                if (this.OriginHwnd && WinExist("ahk_id " this.OriginHwnd))
                    WinActivate("ahk_id " this.OriginHwnd)
                return
            }
            showBanner := true
        } finally {
            this.Reset()
        }
        ; Defer past KeyWrapper's post-callback CloseKeysOverlay (same pattern as #!+8 SetTimer).
        if (showBanner) {
            bt := bannerText
            anchor := IsObject(place) ? place : origin
            SetTimer((*) => ShowCopiedResponseBanner(bt, anchor), -1)
        }
    }

    ; [I] Copy reply, then run Import Management on that clipboard (same as #!+p [I]).
    OnActionI(*) {
        if (this.CurrentPhase != "PromptingAction")
            return
        this.CleanupActionPrompt()
        try {
            if (!this.DoCopyCore(false, false)) {
                if (this.OriginHwnd && WinExist("ahk_id " this.OriginHwnd))
                    WinActivate("ahk_id " this.OriginHwnd)
                return
            }
            clip := Trim(A_Clipboard)
            if (clip = "" || StrLen(clip) < 10) {
                ShowCenteredOverlay_Utils("❌ Copy failed or empty - try again", 2000, BANNER_ACCENT_ERROR)
                if (this.OriginHwnd && WinExist("ahk_id " this.OriginHwnd))
                    WinActivate("ahk_id " this.OriginHwnd)
                return
            }
            ImportMgmt_RunClassifiedClipboard()
        } catch as e {
            ShowCenteredOverlay_Utils("❌ Import failed: " (e.Message ? e.Message : "unknown"), 2800,
            BANNER_ACCENT_ERROR)
        } finally {
            this.Reset()
        }
    }

    ; [F] Copy reply, then mark newest Clip Angel clip as favorite (same as #!+p [F]).
    OnActionF(*) {
        if (this.CurrentPhase != "PromptingAction")
            return
        this.CleanupActionPrompt()
        try {
            if (!this.DoCopyCore(false, false)) {
                if (this.OriginHwnd && WinExist("ahk_id " this.OriginHwnd))
                    WinActivate("ahk_id " this.OriginHwnd)
                return
            }
            clipRaw := A_Clipboard
            clip := Trim(clipRaw)
            if (clip = "" || StrLen(clip) < 10) {
                ShowCenteredOverlay_Utils("❌ Copy failed or empty - try again", 2000, BANNER_ACCENT_ERROR)
                if (this.OriginHwnd && WinExist("ahk_id " this.OriginHwnd))
                    WinActivate("ahk_id " this.OriginHwnd)
                return
            }
            MarkLastClipAsFavorite("first", true)
        } finally {
            this.Reset()
        }
    }

    ; [W] (and any pasteWindowKeys entry): pick window first, then copy reply, then paste.
    ; Matches #!+p [W] (HotkeyCopy_WRunPickerThenCopy) — continuous pick → copy → paste flow.
    OnActionW(*) {
        this.OnActionPasteWindow()
    }

    OnActionPasteWindow(*) {
        if (this.CurrentPhase != "PromptingAction")
            return
        this.CleanupActionPrompt()
        this.CurrentPhase := "PickingVisiblePaste"
        originHwnd := this.OriginHwnd
        try {
            picked := this.PickVisiblePasteTargetAndAutoSend(originHwnd)
            if (!picked) {
                if (originHwnd && WinExist("ahk_id " originHwnd))
                    WinActivate("ahk_id " originHwnd)
                this.Reset()
                return
            }

            StandardLoadingBar_Show("⏳ Copying...", BANNER_ACCENT_INTERMEDIATE)
            if (!this.DoCopyCore(false, true)) {
                try StandardLoadingBar_Hide(0)
                catch {
                }
                if (originHwnd && WinExist("ahk_id " originHwnd))
                    WinActivate("ahk_id " originHwnd)
                this.Reset()
                return
            }
            clipRaw := A_Clipboard
            clip := Trim(clipRaw)
            if (clip = "" || StrLen(clip) < 10) {
                try StandardLoadingBar_Hide(0)
                catch {
                }
                ShowCenteredOverlay_Utils("❌ Copy failed or empty - try again", 2000, BANNER_ACCENT_ERROR)
                if (originHwnd && WinExist("ahk_id " originHwnd))
                    WinActivate("ahk_id " originHwnd)
                this.Reset()
                return
            }
            try A_Clipboard := clipRaw
            try StandardLoadingBar_Hide(0)
            catch {
            }
            onDone := this._OnActionPasteWindowDone.Bind(this)
            SetTimer(this._FinishDeferredPaste.Bind(this, picked.targetHwnd, onDone, picked.autoSend, originHwnd), -50)
        } catch {
            this.Reset()
        }
    }

    _OnActionPasteWindowDone() {
        this.Reset()
    }

    ; [O] Copy reply, then open Clip Angel Edit (same as #!+p [O]).
    OnActionO(*) {
        if (this.CurrentPhase != "PromptingAction")
            return
        this.CleanupActionPrompt()
        try {
            if (!this.DoCopyCore(false, true)) {
                if (this.OriginHwnd && WinExist("ahk_id " this.OriginHwnd))
                    WinActivate("ahk_id " this.OriginHwnd)
                return
            }
            clipRaw := A_Clipboard
            clip := Trim(clipRaw)
            if (clip = "" || StrLen(clip) < 10) {
                ShowCenteredOverlay_Utils("❌ Copy failed or empty - try again", 2000, BANNER_ACCENT_ERROR)
                if (this.OriginHwnd && WinExist("ahk_id " this.OriginHwnd))
                    WinActivate("ahk_id " this.OriginHwnd)
                return
            }
            ClipAngel_WaitForClipboardIngest()
            this._OpenClipAngelEditForOrigin(this.OriginHwnd)
        } finally {
            this.Reset()
        }
    }

    OnActionN(*) {
        if (this.CurrentPhase != "PromptingAction")
            return
        this.CleanupActionPrompt()
        this.Reset()
    }

    OnActionTimeout(*) {
        if (this.CurrentPhase != "PromptingAction")
            return
        this.CleanupActionPrompt()
        this.Reset()
    }

    CleanupActionPrompt() {
        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
    }

    ExecuteAction(readAloud := false, skipRestoreFocus := false) {
        this.CleanupActionPrompt()
        try {
            this.DoCopyCore(readAloud, skipRestoreFocus)
        } finally {
            this.Reset()
        }
    }

    ; Returns true only when copy passed all quality gates (clipboard change + min length +
    ; gemini_copy_result.txt = "1" for Gemini/Copilot IPC — same guarantee as #!+p / Bridge_CopyGemini).
    DoCopyCore(readAloud := false, skipRestoreFocus := false, forceCopy := false, silentFail := false) {
        aiLabel := GetGlobalAIProviderLabel()
        companion := this.CompanionId != "" ? this.CompanionId : ResolveGlobalAICompanion()

        alreadyCopiedValid := !forceCopy && this.HasCopiedForThisResponse
            && (this.AutoCopiedClipSeq > 0 && Clipboard_GetSequenceNumber() = this.AutoCopiedClipSeq)
            && StrLen(Trim(A_Clipboard)) >= 10
        if (alreadyCopiedValid) {
            if (!readAloud)
                return true
            return this._TriggerReadAloudOnly(companion, skipRestoreFocus)
        }

        if (AiCompanionMode_IsCDP(companion)) {
            tid := this.HasProp("CdpTargetId") ? this.CdpTargetId : ""
            clipOk := AiCompanionCDP_CopyLast(companion, false, false, "", tid)
            if (clipOk) {
                clip := Trim(A_Clipboard)
                clipOk := (clip != "" && StrLen(clip) >= 10)
            }
            if (clipOk) {
                this.HasCopiedForThisResponse := true
                this.AutoCopiedClipSeq := Clipboard_GetSequenceNumber()
                if (readAloud) {
                    if (!AiCompanionCDP_ReadAloud(companion, "", tid))
                        AiCompanionCDP_NotifyError("Read aloud", AiCompanionCDP_GetLastError(), companion)
                } else {
                    try ScriptSoundPlay(A_ScriptDir . "\assets\sounds\copy.wav")
                }
            } else if (!silentFail) {
                AiCompanionCDP_NotifyError("Copy reply", AiCompanionCDP_GetLastError(), companion)
            }
            return clipOk
        }

        restoreHwnd := this.OriginHwnd
        if (!restoreHwnd || !WinExist("ahk_id " restoreHwnd)) {
            activeBeforeCopy := WinExist("A")
            if (activeBeforeCopy && activeBeforeCopy != this.GeminiHwnd)
                restoreHwnd := activeBeforeCopy
            else
                restoreHwnd := 0
        }

        if (!WinExist("ahk_id " this.GeminiHwnd)) {
            if (restoreHwnd && WinExist("ahk_id " restoreHwnd))
                WinActivate("ahk_id " restoreHwnd)
            return false
        }

        ; By the time DoCopyCore runs, Gemini should already be active. If it is not, activate it.
        if (!WinActive("ahk_id " this.GeminiHwnd)) {
            try WinActivate("ahk_id " this.GeminiHwnd)
            catch {
                if (restoreHwnd && WinExist("ahk_id " restoreHwnd))
                    WinActivate("ahk_id " restoreHwnd)
                return false
            }
            if (!WinWaitActive("ahk_exe chrome.exe", , 0.5)) {
                if (restoreHwnd && WinExist("ahk_id " restoreHwnd))
                    WinActivate("ahk_id " restoreHwnd)
                return false
            }
        }

        ; ChatGPT copy/read live in Shift keys. Other hosts skip this branch.
        if (companion = "chatgpt") {
            clipOk := false
            try clipOk := ChatGPT_CopyLastMessageToClipboard(this.GeminiHwnd)
            catch
                clipOk := false
            if (clipOk) {
                this.HasCopiedForThisResponse := true
                this.AutoCopiedClipSeq := Clipboard_GetSequenceNumber()
                if (readAloud) {
                    try ChatGPT_TriggerReadAloud(this.GeminiHwnd)
                    catch
                        ShowCenteredOverlay_Utils("❌ Read aloud failed", 3000, BANNER_ACCENT_ERROR)
                } else {
                    try ScriptSoundPlay(A_ScriptDir . "\assets\sounds\copy.wav")
                }
            } else if (!silentFail) {
                ShowCenteredOverlay_Utils("❌ Copy failed or empty - try again", 3000, BANNER_ACCENT_ERROR)
            }
            if (!skipRestoreFocus && restoreHwnd && WinExist("ahk_id " restoreHwnd) && !WinActive("ahk_id " restoreHwnd)) {
                WinActivate("ahk_id " restoreHwnd)
                if (!WinActive("ahk_id " restoreHwnd))
                    WinWaitActive("ahk_id " restoreHwnd, , 0.5)
            }
            return clipOk
        }

        ; Enterprise: same in-process copy as #!+p (no Gemini.ahk IPC / result file).
        if (companion = "enterprise") {
            clipOk := false
            try {
                clipOk := GeminiEnterprise_CopyLastMessageToClipboard({ restoreWindow: false, playChimeAndNotify: false,
                    alreadyActive: true }, this.GeminiHwnd)
            } catch {
                clipOk := false
            }
            if (clipOk) {
                clip := Trim(A_Clipboard)
                clipOk := (clip != "" && StrLen(clip) >= 10)
            }
            if (!clipOk) {
                if (!silentFail)
                    ShowCenteredOverlay_Utils("❌ Copy failed or empty - try again", 3000, BANNER_ACCENT_ERROR)
            } else {
                this.HasCopiedForThisResponse := true
                this.AutoCopiedClipSeq := Clipboard_GetSequenceNumber()
                try {
                    root := GeminiEnterprise_ReadRootFromHwnd(this.GeminiHwnd)
                    if (IsObject(root))
                        GeminiEnterprise_FocusComposer(root, true)
                } catch {
                }
                if (!readAloud)
                    try ScriptSoundPlay(A_ScriptDir . "\assets\sounds\copy.wav")
            }
            if (!skipRestoreFocus && restoreHwnd && WinExist("ahk_id " restoreHwnd) && !WinActive("ahk_id " restoreHwnd)) {
                WinActivate("ahk_id " restoreHwnd)
                if (!WinActive("ahk_id " restoreHwnd))
                    WinWaitActive("ahk_id " restoreHwnd, , 0.5)
            }
            return clipOk
        }

        ; Y/F/C/R/W/O/P: same synchronous copy first. R then blocks on read-aloud IPC (wParam=1 skips duplicate Copy in Gemini).
        clipBefore := A_Clipboard
        seqBefore := Clipboard_GetSequenceNumber()
        WM_COPY_LAST_GEMINI := 0x8001
        WM_COPY_LAST_COPILOT := 0x8005
        WM_TRIGGER_READ_ALOUD := 0x8004
        WM_TRIGGER_COPILOT_READ_ALOUD := 0x8006
        useCopilot := (companion = "copilot")
        wmCopy := useCopilot ? WM_COPY_LAST_COPILOT : WM_COPY_LAST_GEMINI
        wmRead := useCopilot ? WM_TRIGGER_COPILOT_READ_ALOUD : WM_TRIGGER_READ_ALOUD
        targetHwnd := GetGeminiScriptMsgTargetHwnd()
        sendOk := false
        clipOk := false
        copyResultPath := A_ScriptDir "\.cursor\gemini_copy_result.txt"

        if (targetHwnd) {
            ; Guarantee layer: only accept a copy Gemini.ahk confirms via result file (same as #!+p bridge).
            try {
                if (FileExist(copyResultPath))
                    FileDelete(copyResultPath)
                FileAppend("0", copyResultPath)
            } catch {
            }
            prevDH := A_DetectHiddenWindows
            DetectHiddenWindows true
            try {
                SendMessage(wmCopy, 0, this.GeminiHwnd, , "ahk_id " targetHwnd, , , , 20000)
                sendOk := true
            } catch {
            } finally {
                DetectHiddenWindows prevDH
            }
            changed := Clipboard_WaitForSequenceChange(seqBefore, 2000, 850)
            clipNow := A_Clipboard
            clipTrim := Trim(clipNow)
            resultOk := false
            try {
                resultOk := FileExist(copyResultPath) && Trim(FileRead(copyResultPath)) = "1"
            } catch {
                resultOk := false
            }
            ; Quality gates: IPC ok + clipboard changed + non-empty min length + Gemini.ahk result file.
            clipOk := sendOk && changed && clipNow != clipBefore && clipTrim != "" && StrLen(clipTrim) >= 10 &&
            resultOk
            if (!sendOk) {
                if (!silentFail)
                    ShowCenteredOverlay_Utils("❌ " . aiLabel . " copy timed out or IPC failed", 3500, BANNER_ACCENT_ERROR)
            } else if (!clipOk) {
                if (!silentFail)
                    ShowCenteredOverlay_Utils("❌ Copy failed or clipboard empty - try again", 3000, BANNER_ACCENT_ERROR)
            } else {
                this.HasCopiedForThisResponse := true
                this.AutoCopiedClipSeq := Clipboard_GetSequenceNumber()
                if (readAloud) {
                    DetectHiddenWindows true
                    try {
                        SendMessage(wmRead, 1, restoreHwnd, , "ahk_id " targetHwnd, , , , 120000)
                    } catch {
                        ShowCenteredOverlay_Utils("❌ Read aloud failed or timed out", 4000, BANNER_ACCENT_ERROR)
                    } finally {
                        DetectHiddenWindows prevDH
                    }
                } else
                    try ScriptSoundPlay(A_ScriptDir . "\assets\sounds\copy.wav")
            }
        } else if (!silentFail) {
            ShowCenteredOverlay_Utils("❌ Gemini.ahk not running", 2000, BANNER_ACCENT_ERROR)
        }

        ; Gemini/Clipboard → Original: return transitions are immediate (no warning).
        if (!skipRestoreFocus && restoreHwnd && WinExist("ahk_id " restoreHwnd)) {
            AICompanion_RestoreOriginWindow(restoreHwnd, , true, "D2C_ExecuteAction")
        }
        return clipOk
    }

    ; Triggers Read Aloud when the response was already auto-copied to the clipboard.
    _TriggerReadAloudOnly(companion, skipRestoreFocus := false) {
        if (AiCompanionMode_IsCDP(companion)) {
            tid := this.HasProp("CdpTargetId") ? this.CdpTargetId : ""
            if (!AiCompanionCDP_ReadAloud(companion, "", tid))
                AiCompanionCDP_NotifyError("Read aloud", AiCompanionCDP_GetLastError(), companion)
            return true
        }
        if (companion = "enterprise")
            return true

        restoreHwnd := this.OriginHwnd
        if (!restoreHwnd || !WinExist("ahk_id " restoreHwnd)) {
            activeBefore := WinExist("A")
            restoreHwnd := (activeBefore && activeBefore != this.GeminiHwnd) ? activeBefore : 0
        }

        if (!WinExist("ahk_id " this.GeminiHwnd)) {
            if (!skipRestoreFocus && restoreHwnd && WinExist("ahk_id " restoreHwnd))
                WinActivate("ahk_id " restoreHwnd)
            return false
        }
        if (!WinActive("ahk_id " this.GeminiHwnd)) {
            try WinActivate("ahk_id " this.GeminiHwnd)
            catch {
                if (!skipRestoreFocus && restoreHwnd && WinExist("ahk_id " restoreHwnd))
                    WinActivate("ahk_id " restoreHwnd)
                return false
            }
            if (!WinWaitActive("ahk_exe chrome.exe", , 0.5)) {
                if (!skipRestoreFocus && restoreHwnd && WinExist("ahk_id " restoreHwnd))
                    WinActivate("ahk_id " restoreHwnd)
                return false
            }
        }

        if (companion = "chatgpt") {
            try ChatGPT_TriggerReadAloud(this.GeminiHwnd)
            catch
                ShowCenteredOverlay_Utils("❌ Read aloud failed", 3000, BANNER_ACCENT_ERROR)
            if (!skipRestoreFocus && restoreHwnd && WinExist("ahk_id " restoreHwnd) && !WinActive("ahk_id " restoreHwnd)) {
                WinActivate("ahk_id " restoreHwnd)
                if (!WinActive("ahk_id " restoreHwnd))
                    WinWaitActive("ahk_id " restoreHwnd, , 0.5)
            }
            return true
        }

        WM_TRIGGER_READ_ALOUD := 0x8004
        WM_TRIGGER_COPILOT_READ_ALOUD := 0x8006
        wmRead := (companion = "copilot") ? WM_TRIGGER_COPILOT_READ_ALOUD : WM_TRIGGER_READ_ALOUD
        targetHwnd := GetGeminiScriptMsgTargetHwnd()
        if (targetHwnd) {
            prevDH := A_DetectHiddenWindows
            DetectHiddenWindows true
            try {
                SendMessage(wmRead, 1, restoreHwnd, , "ahk_id " targetHwnd, , , , 120000)
            } catch {
                ShowCenteredOverlay_Utils("❌ Read aloud failed or timed out", 4000, BANNER_ACCENT_ERROR)
            } finally {
                DetectHiddenWindows prevDH
            }
        } else {
            ShowCenteredOverlay_Utils("❌ Gemini.ahk not running", 2000, BANNER_ACCENT_ERROR)
        }
        if (!skipRestoreFocus && restoreHwnd && WinExist("ahk_id " restoreHwnd)) {
            AICompanion_RestoreOriginWindow(restoreHwnd, , true, "D2C_ExecuteAction")
        }
        return true
    }

    ; --- Helpers ---

    CancelFlow(message) {
        StandardLoadingBar_CloseKeysOverlay()
        StandardLoadingBar_Hide(0)
        if (message != "")
            ShowCenteredOverlay_Utils("⚠ " . message, 1500, BANNER_ACCENT_INTERMEDIATE)
        global g_D2C_DictationSubmitMenuCycleFinished
        g_D2C_DictationSubmitMenuCycleFinished := true
        this.Reset()
    }
}
