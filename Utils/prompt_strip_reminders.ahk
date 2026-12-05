; =============================================================================
; Utils module: prompt_strip_reminders.ahk
; Strip human-reminder blocks after the last --- divider in AI prompt text.
; Loaded via #include into Utils.ahk.
; =============================================================================

; Owns the Loading Indication for Prompt Manager paste / attach / auto-send (pause for modals).
global g_PromptPasteBusyActive := false
global g_PromptPasteBusyPaused := false

; Persistent Loading Indication for Prompt Manager async work (attach, paste, auto-send).
PromptPaste_BusyShow(state := "⏳ Preparing prompt…", centerOnHwnd := 0) {
    global g_PromptPasteBusyActive, g_PromptPasteBusyPaused
    g_PromptPasteBusyActive := true
    g_PromptPasteBusyPaused := false
    try StandardLoadingBar_Show(state, BANNER_ACCENT_INTERMEDIATE, {
        passive: true,
        centerOnHwnd: centerOnHwnd,
        trackActiveMonitor: true
    })
    catch {
    }
}

PromptPaste_BusyUpdate(state) {
    global g_PromptPasteBusyActive, g_PromptPasteBusyPaused
    if (!g_PromptPasteBusyActive || g_PromptPasteBusyPaused || state = "")
        return
    try StandardLoadingBar_Update(state, BANNER_ACCENT_INTERMEDIATE)
    catch {
    }
}

; Show if we own busy but the bar was dismissed; otherwise Update.
PromptPaste_BusyEnsure(state := "⏳ Preparing prompt…", centerOnHwnd := 0) {
    global g_PromptPasteBusyActive, g_PromptPasteBusyPaused, g_StandardLoadingBarGui
    if (!g_PromptPasteBusyActive || g_PromptPasteBusyPaused || !IsObject(g_StandardLoadingBarGui)) {
        PromptPaste_BusyShow(state, centerOnHwnd)
        return
    }
    PromptPaste_BusyUpdate(state)
}

PromptPaste_BusyPause() {
    global g_PromptPasteBusyActive, g_PromptPasteBusyPaused
    if (!g_PromptPasteBusyActive)
        return
    g_PromptPasteBusyPaused := true
    try StandardLoadingBar_Hide(0)
    catch {
    }
}

PromptPaste_BusyResume(state := "⏳ Preparing prompt…", centerOnHwnd := 0) {
    global g_PromptPasteBusyActive, g_PromptPasteBusyPaused
    if (!g_PromptPasteBusyActive)
        return
    g_PromptPasteBusyPaused := false
    try StandardLoadingBar_Show(state, BANNER_ACCENT_INTERMEDIATE, {
        passive: true,
        centerOnHwnd: centerOnHwnd,
        trackActiveMonitor: true
    })
    catch {
    }
}

PromptPaste_BusyHide(delayMs := 0) {
    global g_PromptPasteBusyActive, g_PromptPasteBusyPaused
    g_PromptPasteBusyActive := false
    g_PromptPasteBusyPaused := false
    try StandardLoadingBar_Hide(delayMs)
    catch {
    }
}

; Keep text through the last standalone "---" line, then two blank lines for comments.
; Returns "" if no --- divider is found (caller shows error).
StripPromptHumanReminders(text) {
    if (text = "")
        return ""
    t := StrReplace(StrReplace(text, "`r`n", "`n"), "`r", "`n")
    lines := StrSplit(t, "`n")
    last := 0
    for line in lines {
        if (Trim(line) = "---")
            last := A_Index
    }
    if (!last)
        return ""
    out := ""
    loop last {
        if (A_Index > 1)
            out .= "`n"
        out .= lines[A_Index]
    }
    return out . "`n`n"
}

; Text after the last standalone "---" line (human reminders). "" if no divider.
ExtractPromptHumanReminders(text) {
    if (text = "")
        return ""
    t := StrReplace(StrReplace(text, "`r`n", "`n"), "`r", "`n")
    lines := StrSplit(t, "`n")
    last := 0
    for line in lines {
        if (Trim(line) = "---")
            last := A_Index
    }
    if (!last || last >= lines.Length)
        return ""
    out := ""
    loop (lines.Length - last) {
        if (A_Index > 1)
            out .= "`n"
        out .= lines[last + A_Index]
    }
    return out
}

; Replace the focused edit (composer/prompt) with newText via select-all + paste.
ReplaceFocusedEditWithText(newText) {
    if (newText = "")
        return false
    saved := ClipboardAll()
    try {
        A_Clipboard := newText
        if !ClipWait(1, 1)
            return false
        Send "^a"
        Sleep 40
        Send "^v"
        Sleep 80
        return true
    } finally {
        Sleep 100
        try A_Clipboard := saved
        catch {
        }
    }
}

; After a full prompt is already in the composer, strip reminders from fullText in memory
; and replace the composer (native Ctrl+Z restores the full paste). Returns false if no ---.
ReplaceComposerWithStrippedReminders(fullText, settleMs := 250) {
    stripped := StripPromptHumanReminders(fullText)
    if (stripped = "")
        return false
    if (settleMs > 0)
        Sleep settleMs
    return ReplaceFocusedEditWithText(stripped)
}

PromptPaste_ResolveText(fullText, includeReminders) {
    if (includeReminders)
        return fullText
    stripped := StripPromptHumanReminders(fullText)
    return (stripped != "") ? stripped : fullText
}

PromptPaste_ApplyChoice(choice, fullText, onAfterPaste := "", restoreFocus := "", submitOpts := "") {
    global g_PromptPasteBusyActive
    if (fullText = "" || choice = "")
        return
    includeReminders := (choice = "reminders")
    doSend := (choice = "send")
    hwnd := 0
    companionId := ""
    attachCount := 0
    armResponseWatch := true
    if (IsObject(submitOpts)) {
        if (submitOpts.HasProp("hwnd"))
            hwnd := submitOpts.hwnd
        if (submitOpts.HasProp("companionId"))
            companionId := submitOpts.companionId
        if (submitOpts.HasProp("attachCount"))
            attachCount := submitOpts.attachCount
        if (submitOpts.HasProp("armResponseWatch"))
            armResponseWatch := !!submitOpts.armResponseWatch
    }
    if (restoreFocus != "") {
        PromptPaste_BusyEnsure(doSend ? "⏳ Focusing companion…" : "⏳ Preparing paste…", hwnd)
        try restoreFocus()
        catch {
        }
        Sleep 80
    }
    PromptPaste_BusyEnsure(doSend ? "⏳ Pasting prompt to send…" : "⏳ Pasting prompt…", hwnd)
    textToPaste := PromptPaste_ResolveText(fullText, includeReminders)
    InsertText(textToPaste)
    if (onAfterPaste != "") {
        PromptPaste_BusyUpdate("⏳ Assembling context…")
        try onAfterPaste()
        catch {
        }
    }
    if (doSend) {
        PromptPaste_SubmitWhenReady(hwnd, companionId, attachCount, armResponseWatch)
        return
    }
    if (g_PromptPasteBusyActive)
        PromptPaste_BusyHide(0)
}
