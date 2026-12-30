; =============================================================================
; Utils module: utility_shortcuts.ahk
; Utility shortcuts #!+U, #!+W, #!+L and ^!# secondary triggers
; Extracted verbatim from Utils.ahk; loaded via #include into the
; Utils.ahk orchestrator / shared library entry point.
; =============================================================================

; =============================================================================
; Hotkey Handler: Windows + Alt + Shift + U (*#!+U)
; * so the menu still opens while Control is stuck down.
; =============================================================================
*#!+U::
{
    global g_HotstringSelectorActive, g_HotstringSelectorGui

    if (g_HotstringSelectorActive && IsObject(g_HotstringSelectorGui)) {
        CleanupHotstringSelector()
    } else {
        ShowHotstringSelector()
    }
}

; Win+Alt+Shift+W — Utility Shortcuts → Macros
; Same UI as #!+U then [M]; toggles closed if Macros is already open.
; * so the menu still opens while Control is stuck down.
*#!+w::
{
    ShowHotstringSelector("Macros")
}

; Macros [S] — stop in-flight AI companion reply watches and return those flows to idle.
; The next send can arm them again.
MacroStopAICompanionReplyWatch(*) {
    AiCompanion_AbortReplyWatches()
}

RegisterMacro(MacroStopAICompanionReplyWatch, "⏹ Stop AI companion reply watch", "s")

; Force Control/Alt/Shift/Win up. {Blind} so AutoHotkey does not press them again.
; keybd_event covers the case where the hook already dropped the physical key-up.
UtilityShortcuts_ReleaseStuckModifiers() {
    ChordSend_WithoutRestoringModifiers()
    for vk in [0x11, 0xA2, 0xA3, 0x12, 0xA4, 0xA5, 0x10, 0xA0, 0xA1, 0x5B, 0x5C]
        DllCall("keybd_event", "UChar", vk, "UChar", 0, "UInt", 2, "UPtr", 0)
}

MacroReleaseStuckControl(*) {
    UtilityShortcuts_ReleaseStuckModifiers()
    try ShowCenteredOverlay_Utils("Control released", 1200, BANNER_ACCENT_SUCCESS)
}

RegisterMacro(MacroReleaseStuckControl, "🔓 Release stuck Control", "u")

; Macros [W] — Windows Soft Reset ("start from zero" without rebooting).
; Implementation lives in Utils\soft_reset_wipe.ahk (MacroWipeHeavyApps* and WipeKillProcessTree).
RegisterMacro(MacroWipeHeavyApps, "🧹 Soft reset — wipe apps & free RAM", "w")

; Macros [P] — confirm via MsgBox, commit & push all configured repos (assets\data\git_push_repos.ini), then shut down PC.
; Counterpart to Act.ahk; aborts shutdown with an error MsgBox if ANY repo commit or push fails.
global g_MacroShutdownPcBusy := false

MacroShutdownPc_RepoSummary() {
    targets := []
    try targets := GitPushRepos_ActiveForCurrentEnv(GitPushRepos_Load(true))
    catch {
        targets := []
    }
    if (targets.Length = 0)
        return "No repositories are enabled for this environment (nothing will be pushed)."
    shown := []
    limit := Min(targets.Length, 7)
    loop limit {
        entry := targets[A_Index]
        nm := (entry.HasProp("name") && Trim(entry.name) != "") ? Trim(entry.name) : ("Repo " . A_Index)
        shown.Push(nm)
    }
    listText := ""
    for i, nm in shown {
        if (i > 1)
            listText .= ", "
        listText .= nm
    }
    if (targets.Length > limit)
        listText .= " … and " . (targets.Length - limit) . " more"
    return "Before shutting down, this will commit and push " . targets.Length
        . (targets.Length = 1 ? " repository:`n" : " repositories:`n")
        . listText
}

MacroShutdownPc(*) {
    global g_MacroShutdownPcBusy, g_UtilityGitPushBusy, g_UtilityGitPullBusy
    if (g_MacroShutdownPcBusy) {
        try ShowCenteredOverlay_Utils("ℹ Turn off PC already in progress", 1800, BANNER_ACCENT_INFO)
        catch {
        }
        return
    }
    if (g_UtilityGitPushBusy || g_UtilityGitPullBusy) {
        MsgBox("A git push or pull is currently in progress.`n`nWait for it to finish, then try again.",
            "Turn off PC", "Icon! 0x40000")
        return
    }
    answer := MsgBoxYesNo(
        "Are you sure you want to turn off the PC?`n`n"
        . MacroShutdownPc_RepoSummary() . "`n`n"
        . "If ANY commit or push fails, the PC will NOT turn off.`n"
        . "(Manage repos in Win+Alt+Shift+W → [Y])",
        "Turn off PC",
        "YesNo Icon! Default2 0x40000"
    )
    if (answer != "Yes")
        return
    if (g_MacroShutdownPcBusy || g_UtilityGitPushBusy || g_UtilityGitPullBusy) {
        MsgBox("A git push, pull, or shutdown is already in progress.`n`nWait for it to finish, then try again.",
            "Turn off PC", "Icon! 0x40000")
        return
    }
    g_MacroShutdownPcBusy := true
    g_UtilityGitPushBusy := true
    SetTimer(MacroShutdownPc_Run, -1)
}

MacroShutdownPc_UpdateStatus(text) {
    try StandardLoadingBar_Update(text)
    catch {
        try StandardLoadingBar_Show(text, BANNER_ACCENT_INTERMEDIATE, { passive: false, maxDurationMs: 0 })
        catch {
        }
    }
}

MacroShutdownPc_Run(*) {
    global g_MacroShutdownPcBusy, g_UtilityGitPushBusy
    res := { ok: false, msg: "❌ Unknown error", accent: BANNER_ACCENT_ERROR }
    try {
        Utility_GitChimeStart()
        try StandardLoadingBar_Show("⏳ Preparing to turn off PC…", BANNER_ACCENT_INTERMEDIATE,
            { passive: false, maxDurationMs: 0 })
        catch {
        }
        res := Utility_GitSyncPushCore(MacroShutdownPc_UpdateStatus)
    } catch as e {
        res := { ok: false, msg: "❌ Commit/push error: " . e.Message, accent: BANNER_ACCENT_ERROR }
    } finally {
        try StandardLoadingBar_Hide(0)
        catch {
        }
        g_UtilityGitPushBusy := false
        g_MacroShutdownPcBusy := false
    }

    if (!res.ok) {
        Utility_GitChimeEnd(false)
        report := (res.HasProp("report") && IsObject(res.report))
            ? res.report
            : Utility_GitPushMakeModuleErrorReport(res.msg)
        ActReposSync_ShowSummaryModal(
            report,
            Utility_GitPushModalMeta({
                title: "Turn off PC — Push Failed",
                headlinePrefix: "Turn off PC aborted",
                footerNote: "The PC will NOT turn off. Fix the git issue(s) (or adjust the list in Win+Alt+Shift+W → [Y]) and try again."
            }),
            0,
            false
        )
        return
    }

    Utility_GitChimeEnd(true)
    try StopResidentWebServers()
    catch {
    }
    hasAlerts := (res.HasProp("alerts") && IsObject(res.alerts) && res.alerts.Length > 0)
    doneAccent := hasAlerts ? BANNER_ACCENT_INTERMEDIATE : BANNER_ACCENT_SUCCESS
    try ShowCenteredOverlay_Utils("🔌 " . res.msg . " — turning off PC…", 2000, doneAccent)
    catch {
    }
    Sleep 1200
    MacroShutdownPc_ExecuteShutdown()
}

MacroShutdownPc_ExecuteShutdown() {
    try {
        ; 9 = Shutdown (1) + Power down (8), graceful (no Force flag).
        Shutdown(9)
    } catch as e {
        try {
            RunWait('shutdown.exe /s /t 0', , "Hide")
        } catch as e2 {
            MsgBox(
                "Changes were pushed, but Windows shutdown could not be started:`n`n"
                . e.Message . "`n" . e2.Message,
                "Turn off PC — Shutdown failed",
                "IconX 0x40000"
            )
        }
    }
}

RegisterMacro(MacroShutdownPc, "🔌 Turn off PC (commit & push)", "p")
RegisterMacro(GitPushReposGui_Show, "📦 Push repos — manage git push list", "y")
RegisterMacro(Utility_GitSyncPull, "⬇️ Pull repos — stash, pull & apply all", "j")

; Extract the first http(s) URL from plain text; normalize bare www. hosts.
OpenClipboardLinkInChrome_ExtractHttpUrl(text) {
    t := Trim(text)
    if (t = "")
        return ""
    if StudyLink_IsValidHttpUrl(t)
        return t
    if RegExMatch(t, "i)(https?://[^\s`"<>]+)", &m) {
        url := RegExReplace(m[1], "[)\].,;:!?]+$")
        if StudyLink_IsValidHttpUrl(url)
            return url
    }
    if RegExMatch(t, "i)\b((?:https?://|www\.)[^\s`"<>]+)", &m2) {
        url := RegExReplace(m2[1], "[)\].,;:!?]+$")
        if (SubStr(StrLower(url), 1, 4) = "www.")
            url := "https://" url
        if StudyLink_IsValidHttpUrl(url)
            return url
    }
    return ""
}

; Macros [L] — selected text (Ctrl+C like #!+8) or fallback clipboard; open in Chrome / Google search.
OpenClipboardLinkInChrome() {
    savedClip := ""
    try savedClip := A_Clipboard
    catch {
        savedClip := ""
    }
    ; Prefer selection in the window that opened Utility Shortcuts (#!+8 pattern).
    UtilitySelector_RestorePreviousHwnd()
    Sleep 150
    A_Clipboard := ""
    copied := TryCopySelectionToClipboard_QuickLookAware()
    if (copied) {
        text := Trim(A_Clipboard)
    } else {
        try A_Clipboard := savedClip
        catch {
        }
        text := Trim(savedClip)
    }
    if (text = "") {
        ShowCenteredOverlay_Utils("❌ No selection and clipboard is empty.", 2000, BANNER_ACCENT_ERROR)
        return
    }
    url := OpenClipboardLinkInChrome_ExtractHttpUrl(text)
    if (url != "") {
        banner := "✅ Opening link in Chrome…"
    } else {
        url := "https://www.google.com/search?q=" . StudyLink_UrlEncode(text)
        banner := "✅ Searching on Google…"
    }
    if !StudyLink_OpenUrlInChrome(url, true) {
        ShowCenteredOverlay_Utils("❌ Could not open Chrome.", 2000, BANNER_ACCENT_ERROR)
        return
    }
    ShowCenteredOverlay_Utils(banner, 1200, BANNER_ACCENT_SUCCESS)
}

RegisterMacro(OpenClipboardLinkInChrome, "🔗 Open selected/clipboard text/link in Chrome / Google search", "l")

; Macros [T] — Copy text between two words/strings on screen (Mousemaster double-tap search).
MacroCopyTextBetweenWords(*) {
    global g_UtilitySelectorRestoreHwnd
    targetHwnd := 0
    try {
        if (g_UtilitySelectorRestoreHwnd && DllCall("IsWindow", "ptr", g_UtilitySelectorRestoreHwnd))
            targetHwnd := g_UtilitySelectorRestoreHwnd
    } catch {
        targetHwnd := 0
    }
    if (!targetHwnd) {
        try targetHwnd := WinGetID("A")
        catch {
            targetHwnd := 0
        }
    }
    prevDetect := A_DetectHiddenWindows
    prevMatch := A_TitleMatchMode
    DetectHiddenWindows(true)
    SetTitleMatchMode(2)
    mmHwnd := 0
    sendErr := ""
    try {
        mmHwnd := WinExist("mousemaster.ahk ahk_class AutoHotkey")
        if (!mmHwnd)
            mmHwnd := WinExist("Mousemaster.ahk ahk_class AutoHotkey")
        if (mmHwnd) {
            try {
                SendMessage(0x8001, targetHwnd, 0, , "ahk_id " mmHwnd)
            } catch as e {
                sendErr := e.Message
            }
        }
    } finally {
        DetectHiddenWindows(prevDetect)
        SetTitleMatchMode(prevMatch)
    }
    if (!mmHwnd) {
        ShowCenteredOverlay_Utils("❌ mousemaster.ahk is not running.", 2000, BANNER_ACCENT_ERROR)
        return
    }
    if (sendErr != "") {
        ShowCenteredOverlay_Utils("❌ Failed to trigger text copy: " . sendErr, 2000, BANNER_ACCENT_ERROR)
    }
}

RegisterMacro(MacroCopyTextBetweenWords, "✂️ Copy text between two words (start → end)", "t")

; Study links — one-shot set (clipboard URL) / open (new Chrome). Keys: 1/2/3 set, v/a/f open.
MacroStudyLink_SetVideo(*) {
    StudyLink_SetFromClipboard(STUDYLINK_KEY_YOUTUBE, "video link")
}
MacroStudyLink_SetArticle(*) {
    StudyLink_SetFromClipboard(STUDYLINK_KEY_ARTICLE, "article link")
}
MacroStudyLink_SetFavorite(*) {
    StudyLink_SetFromClipboard(STUDYLINK_KEY_FAVORITE, "favorite link")
}
MacroStudyLink_OpenVideo(*) {
    StudyLink_Open(STUDYLINK_KEY_YOUTUBE)
}
MacroStudyLink_OpenArticle(*) {
    StudyLink_Open(STUDYLINK_KEY_ARTICLE)
}
MacroStudyLink_OpenFavorite(*) {
    StudyLink_Open(STUDYLINK_KEY_FAVORITE)
}

RegisterMacro(MacroStudyLink_SetVideo, "📹 Set video from clipboard", "1")
RegisterMacro(MacroStudyLink_SetArticle, "📖 Set article from clipboard", "2")
RegisterMacro(MacroStudyLink_SetFavorite, "❤️ Set favorite from clipboard", "3")
RegisterMacro(PinnedQuickLink_Open, "📌 Open pinned link", "4")
RegisterMacro(MacroStudyLink_OpenVideo, "📹 Open video", "v")
RegisterMacro(MacroStudyLink_OpenArticle, "📖 Open article", "a")
RegisterMacro(MacroStudyLink_OpenFavorite, "❤️ Open favorite", "f")

; Win+Alt+Shift+L — paste OS clipboard (^v) + Enter to a picked visible window (same as D2C menu [W]).
; After paste (+ optional learn-field prompt), restores focus to the window that was active before the picker.
; If a main text field is saved for that exe+title/url (assets/data/paste_field_mappings.ini),
; focus it via UIA before paste; if unknown, after paste ask [Y]/[N] to persist the focused field.
; In the picker: slot key = paste; [Q] close mode (slot key closes that window; [Q] leaves it; [ESC] closes the picker);
; [R] then slot = ignore that process (exe) for AutoSlot;
; [I] = manage/remove ignore entries (assets/data/autoslot_user_excludes.ini);
; [M] = manage/remove main text-field mappings (assets/data/paste_field_mappings.ini).
#!+l:: {
    mgr := D2C_FlowManager.GetInstance()
    if (mgr.CurrentPhase = "PromptingSubmit") {
        mgr.OnSubmitW()
        return
    }
    mgr.PasteClipboardToVisibleWindow()
}

; Ctrl+Alt+Win+L removed (available for future use).
; Ctrl+Alt+Win+7 removed (available for future use; 1-tap #!+0 & 2-tap ^!#4 invert Live/Thorough by environment).

; Map ResolveGlobalAICompanion() → AI_COMPANION_* ids for AiCompanionModels_*.
GlobalAICompanionModelsId() {
    switch ResolveGlobalAICompanion() {
        case "enterprise":
            return AI_COMPANION_ENTERPRISE
        case "copilot":
            return AI_COMPANION_COPILOT
        default:
            return AI_COMPANION_GEMINI
    }
}

; Title/cache only — for Macros list paint. Never walks Chrome with full UIA (that stalled #!+W).
ResolveGlobalAICompanionForUi() {
    global IS_WORK_ENVIRONMENT
    global g_GeminiEnterpriseCachedHwnd, g_GeminiEnterpriseHotkeyActive
    global g_CopilotWebCachedHwnd, g_CopilotWebHotkeyActive
    if (!IS_WORK_ENVIRONMENT)
        return "gemini"
    try {
        if (g_GeminiEnterpriseHotkeyActive && g_GeminiEnterpriseCachedHwnd && WinExist("ahk_id " g_GeminiEnterpriseCachedHwnd
        ))
            return "enterprise"
    } catch {
    }
    sawCopilot := false
    try {
        for h in WinGetList("ahk_exe chrome.exe") {
            title := ""
            try title := WinGetTitle("ahk_id " h)
            catch {
                continue
            }
            if (GeminiEnterprise_TitleMatches(title))
                return "enterprise"
            if (!sawCopilot && CopilotWeb_TitleMatchesCopilot(title))
                sawCopilot := true
        }
    } catch {
    }
    if (sawCopilot)
        return "copilot"
    try {
        if (g_CopilotWebHotkeyActive && g_CopilotWebCachedHwnd && WinExist("ahk_id " g_CopilotWebCachedHwnd))
            return "copilot"
    } catch {
    }
    return "enterprise"
}

GlobalAICompanionModelsIdForUi() {
    switch ResolveGlobalAICompanionForUi() {
        case "enterprise":
            return AI_COMPANION_ENTERPRISE
        case "copilot":
            return AI_COMPANION_COPILOT
        default:
            return AI_COMPANION_GEMINI
    }
}

GetGlobalAIProviderLabelForUi() {
    switch ResolveGlobalAICompanionForUi() {
        case "enterprise":
            return "Gemini Enterprise"
        case "copilot":
            return "Copilot"
        default:
            return "Gemini"
    }
}

; Resolve companion hwnd + label (same pattern as ToggleAICompanionChromeTab).
GlobalAICompanionHwndAndLabel(&hwnd, &label) {
    hwnd := 0
    label := "Gemini"
    switch ResolveGlobalAICompanion() {
        case "enterprise":
            hwnd := GetGeminiEnterpriseWindowHwnd()
            label := "Gemini Enterprise"
        case "copilot":
            hwnd := GetCopilotWebWindowHwnd()
            label := "Copilot"
        default:
            hwnd := FindGeminiChromeHwnd()
            label := "Gemini"
    }
}

; Open/focus the resolved companion via CDP (Copilot falls back to CopilotWeb).
GlobalAICompanionOpenOrFocus() {
    companion := ResolveGlobalAICompanion()
    if (companion = "copilot")
        return !!CopilotWeb_OpenOrFocus()
    return !!AiCompanionCDP_Ensure(companion, true, false).ok
}

; Global Fast / Deep — via CDP (Copilot falls back to CopilotWeb).
GlobalAICompanionSelectRole(role) {
    global g_UtilitySelectorRestoreHwnd
    originHwnd := 0
    try {
        if (g_UtilitySelectorRestoreHwnd && DllCall("IsWindow", "ptr", g_UtilitySelectorRestoreHwnd))
            originHwnd := g_UtilitySelectorRestoreHwnd
    } catch {
        originHwnd := 0
    }
    if (!originHwnd) {
        try originHwnd := WinGetID("A")
        catch {
            originHwnd := 0
        }
    }

    ctx := AiCompanionCDP_CaptureChromeContext(originHwnd)
    isChromeCompanion := (ctx.hwnd && ctx.companion != "")

    if (AiCompanionMode_IsCDP()) {
        compId := isChromeCompanion ? ctx.companion : GlobalAICompanionModelsId()
        if (isChromeCompanion && compId != AI_COMPANION_COPILOT) {
            cdpHwnd := AiCompanionCDP_FindWindowHwnd(0, compId)
            if (cdpHwnd && ctx.hwnd != cdpHwnd) {
                try {
                    WinActivate("ahk_id " ctx.hwnd)
                    WinWaitActive("ahk_id " ctx.hwnd, , 1.0)
                } catch {
                }
                ok := AiCompanionModels_SelectRole(compId, role)
                AICompanion_RestoreOriginWindow(ctx.hwnd, ctx.hwnd, true, "RoleSelect")
                return ok
            }
        }
        activeTitle := (isChromeCompanion && compId != AI_COMPANION_COPILOT) ? ctx.title : ""
        ok := AiCompanionModels_SelectRole(compId, role, activeTitle)
        if (ok) {
            try ShowCenteredOverlay_Utils("⚡ Switched model (" . role . ") via CDP", 1200, BANNER_ACCENT_SUCCESS)
            catch {
            }
        } else {
            AiCompanionCDP_NotifyError("Switch model (" . role . ")", AiCompanionCDP_GetLastError(), compId)
        }
        return ok
    }
    prevHwnd := originHwnd
    hwnd := 0
    label := "Copilot"
    GlobalAICompanionHwndAndLabel(&hwnd, &label)
    if (!hwnd) {
        ShowCenteredOverlay_Utils("❌ " . label . " is not open.", 1800, BANNER_ACCENT_ERROR)
        return false
    }
    ok := AiCompanionModels_SelectRole(GlobalAICompanionModelsId(), role)
    AICompanion_RestoreOriginWindow(prevHwnd, hwnd, true, "RoleSelect")
    return ok
}

; Macros list Q/M — live Shift+L Fast/Deep name. Pass companionId to avoid re-resolve on open.
AICompanionRoleMacroTitle(role, companionId := "") {
    id := (companionId != "") ? companionId : GlobalAICompanionModelsIdForUi()
    name := (role = "fast") ? AiCompanionModels_GetFast(id) : AiCompanionModels_GetDeep(id)
    if (Trim(name) = "")
        name := "(not set — Shift+L)"
    label := AiCompanionModels_DisplayName(id)
    if (role = "fast")
        return "⚡ Quick — " . label . ": " . name
    return "🔄 Deep — " . label . ": " . name
}

AICompanionNewChatMacroTitle(providerLabel := "") {
    if (providerLabel = "")
        providerLabel := GetGlobalAIProviderLabelForUi()
    return "💬 New chat — " . providerLabel . " (Shift+N)"
}

MacroAICompanionQuickModel(*) {
    return GlobalAICompanionSelectRole("fast")
}

MacroAICompanionDeepModel(*) {
    GlobalAICompanionSelectRole("deep")
}

; Detect AI companion id from a Chrome window title, or "" if not an AI companion tab.
UtilityShortcuts_DetectAICompanionFromTitle(title) {
    t := StrLower(Trim(title))
    if (t = "")
        return ""
    if (InStr(t, "gemini enterprise"))
        return AI_COMPANION_ENTERPRISE
    if (InStr(t, "copilot"))
        return AI_COMPANION_COPILOT
    if (InStr(t, "gemini"))
        return AI_COMPANION_GEMINI
    return ""
}

; Macros [N] / #!+W → N: start a new chat in the current active AI companion Chrome tab when one is active,
; otherwise in the resolved AI companion.
MacroAICompanionNewChat(*) {
    global g_UtilitySelectorRestoreHwnd
    ; Prefer the hwnd captured at #!+W open — not whatever is foreground after menu teardown.
    prevHwnd := 0
    try {
        if (g_UtilitySelectorRestoreHwnd && DllCall("IsWindow", "ptr", g_UtilitySelectorRestoreHwnd))
            prevHwnd := g_UtilitySelectorRestoreHwnd
    } catch {
        prevHwnd := 0
    }
    if (!prevHwnd) {
        try prevHwnd := WinGetID("A")
        catch {
            prevHwnd := 0
        }
    }

    isChromeTab := false
    prevTitle := ""
    tabCompanion := ""
    if (prevHwnd && WinExist("ahk_id " prevHwnd)) {
        try {
            if (StrLower(WinGetProcessName("ahk_id " prevHwnd)) = "chrome.exe") {
                prevTitle := WinGetTitle("ahk_id " prevHwnd)
                tabCompanion := UtilityShortcuts_DetectAICompanionFromTitle(prevTitle)
                isChromeTab := (tabCompanion != "")
            }
        } catch {
        }
    }

    if (AiCompanionMode_IsCDP()) {
        if (isChromeTab) {
            cdpHwnd := AiCompanionCDP_FindWindowHwnd(0, tabCompanion)
            if (cdpHwnd && prevHwnd != cdpHwnd) {
                try {
                    WinActivate("ahk_id " prevHwnd)
                    WinWaitActive("ahk_id " prevHwnd, , 1.0)
                } catch {
                }
                return AiCompanion_StartNewChatInWindow(prevHwnd, tabCompanion)
            }
            ok := AiCompanionCDP_NewChat(tabCompanion, prevTitle)
            if (ok)
                AiCompanion_ShowNewChatBanner(tabCompanion)
            else
                AiCompanionCDP_NotifyError("New chat", AiCompanionCDP_GetLastError(), tabCompanion)
            return ok
        }
        companion := ResolveGlobalAICompanion()
        ok := AiCompanionCDP_NewChat(companion)
        if (ok)
            AiCompanion_ShowNewChatBanner(GlobalAICompanionModelsId())
        else
            AiCompanionCDP_NotifyError("New chat", AiCompanionCDP_GetLastError(), companion)
        return ok
    }

    if (isChromeTab) {
        try {
            WinActivate("ahk_id " prevHwnd)
            WinWaitActive("ahk_id " prevHwnd, , 1.0)
        } catch {
        }
        return AiCompanion_StartNewChatInWindow(prevHwnd, tabCompanion)
    }

    label := GetGlobalAIProviderLabel()
    StandardLoadingBar_Show("⏳ Opening " . label . "…", BANNER_ACCENT_INTERMEDIATE, { passive: false,
        centerOnHwnd: 0 })
    opened := false
    try opened := GlobalAICompanionOpenOrFocus()
    catch {
        opened := false
    }
    StandardLoadingBar_Hide(0)
    if (!opened) {
        ShowCenteredOverlay_Utils("❌ Could not open " . label . ".", 2000, BANNER_ACCENT_ERROR)
        AICompanion_RestoreOriginWindow(prevHwnd, , true, "NewChatFailed")
        return false
    }
    companionHwnd := 0
    try companionHwnd := WinGetID("A")
    catch {
        companionHwnd := 0
    }
    Sleep 120
    ok := AiCompanion_StartNewChat(GlobalAICompanionModelsId())
    ; Companion UIA (ReturnToComposer) can steal focus after click — settle, then restore origin.
    Sleep 80
    if (!AICompanion_RestoreOriginWindow(prevHwnd, companionHwnd, true, "NewChat")) {
        Sleep 120
        AICompanion_RestoreOriginWindow(prevHwnd, companionHwnd, true, "NewChat")
    }
    return ok
}

; Macros [I] / #!+W → I: toggle image generation in the active or resolved AI companion (in parallel via CDP when available).
MacroAICompanionToggleImageGen(*) {
    global g_UtilitySelectorRestoreHwnd
    prevHwnd := 0
    try {
        if (g_UtilitySelectorRestoreHwnd && DllCall("IsWindow", "ptr", g_UtilitySelectorRestoreHwnd))
            prevHwnd := g_UtilitySelectorRestoreHwnd
    } catch {
        prevHwnd := 0
    }
    if (!prevHwnd) {
        try prevHwnd := WinGetID("A")
        catch {
            prevHwnd := 0
        }
    }

    isChromeTab := false
    prevTitle := ""
    tabCompanion := ""
    if (prevHwnd && WinExist("ahk_id " prevHwnd)) {
        try {
            if (StrLower(WinGetProcessName("ahk_id " prevHwnd)) = "chrome.exe") {
                prevTitle := WinGetTitle("ahk_id " prevHwnd)
                tabCompanion := UtilityShortcuts_DetectAICompanionFromTitle(prevTitle)
                isChromeTab := (tabCompanion != "")
            }
        } catch {
        }
    }

    companion := isChromeTab ? tabCompanion : ResolveGlobalAICompanion()
    label := (companion = "enterprise") ? "Gemini Enterprise" : ((companion = "copilot") ? "Copilot" : ((companion = "gemini") ? "Gemini" : GetGlobalAIProviderLabel()))

    if (AiCompanionMode_IsCDP(companion)) {
        if (isChromeTab) {
            cdpHwnd := AiCompanionCDP_FindWindowHwnd(0, tabCompanion)
            if (cdpHwnd && prevHwnd != cdpHwnd) {
                try {
                    WinActivate("ahk_id " prevHwnd)
                    WinWaitActive("ahk_id " prevHwnd, , 1.0)
                } catch {
                }
                ok := AiCompanion_ToggleImageGeneration(tabCompanion)
                if (ok)
                    ShowCenteredOverlay_Utils("🎨 Image generation enabled — " . label, 1200, BANNER_ACCENT_SUCCESS)
                return ok
            }
        }
        ok := AiCompanionCDP_ToggleImageGen(companion, isChromeTab ? prevTitle : "")
        if (ok)
            ShowCenteredOverlay_Utils("🎨 Image generation enabled — " . label . " (CDP)", 1200, BANNER_ACCENT_SUCCESS)
        else
            AiCompanionCDP_NotifyError("Image generation", AiCompanionCDP_GetLastError(), companion)
        return ok
    }

    if (isChromeTab) {
        try {
            WinActivate("ahk_id " prevHwnd)
            WinWaitActive("ahk_id " prevHwnd, , 1.0)
        } catch {
        }
        ok := AiCompanion_ToggleImageGeneration(tabCompanion)
        if (ok)
            ShowCenteredOverlay_Utils("🎨 Image generation enabled — " . label, 1200, BANNER_ACCENT_SUCCESS)
        return ok
    }

    StandardLoadingBar_Show("⏳ Opening " . label . "…", BANNER_ACCENT_INTERMEDIATE, { passive: false,
        centerOnHwnd: 0 })
    opened := false
    try opened := GlobalAICompanionOpenOrFocus()
    catch {
        opened := false
    }
    StandardLoadingBar_Hide(0)
    if (!opened) {
        ShowCenteredOverlay_Utils("❌ Could not open " . label . ".", 2000, BANNER_ACCENT_ERROR)
        AICompanion_RestoreOriginWindow(prevHwnd, , true, "ToggleImageGenFailed")
        return false
    }
    companionHwnd := 0
    try companionHwnd := WinGetID("A")
    catch {
        companionHwnd := 0
    }
    Sleep 120
    ok := AiCompanion_ToggleImageGeneration(GlobalAICompanionModelsId())
    Sleep 80
    if (!AICompanion_RestoreOriginWindow(prevHwnd, companionHwnd, true, "ToggleImageGen")) {
        Sleep 120
        AICompanion_RestoreOriginWindow(prevHwnd, companionHwnd, true, "ToggleImageGen")
    }
    if (ok)
        ShowCenteredOverlay_Utils("🎨 Image generation enabled — " . label, 1200, BANNER_ACCENT_SUCCESS)
    return ok
}

; Win+Alt+Q / Win+Alt+M — OS-wide Quick / Deep model on the resolved AI companion
#!q:: MacroAICompanionQuickModel()
#!m:: MacroAICompanionDeepModel()

RegisterMacro(MacroAICompanionQuickModel, "⚡ AI companion Quick / Fast model", "q")
RegisterMacro(MacroAICompanionDeepModel, "🔄 AI companion Deep model", "m")
RegisterMacro(MacroAICompanionNewChat, "💬 New chat — AI companion (Shift+N)", "n")
RegisterMacro(MacroAICompanionToggleImageGen, "🎨 Image generation — AI companion (Shift+I)", "i")

; Macros [X] — close active AI companion tab (only if >1 tab is open; keeps single tab open).
MacroAICompanionCloseTab(*) {
    global g_UtilitySelectorRestoreHwnd
    originHwnd := 0
    try {
        if (g_UtilitySelectorRestoreHwnd && DllCall("IsWindow", "ptr", g_UtilitySelectorRestoreHwnd))
            originHwnd := g_UtilitySelectorRestoreHwnd
    } catch {
        originHwnd := 0
    }
    ctx := AiCompanionCDP_CaptureChromeContext(originHwnd)
    companion := (ctx.companion = "enterprise" || ctx.companion = "gemini") ? ctx.companion : ResolveGlobalAICompanion()
    label := (companion = "enterprise") ? "Gemini Enterprise" : ((companion = "gemini") ? "Gemini" : GetGlobalAIProviderLabel())
    if (AiCompanionMode_IsCDP(companion)) {
        res := AiCompanionCDP_CloseTab(companion, ctx.title)
        if (res.ok) {
            ShowCenteredOverlay_Utils("🗂 Closed " . label . " tab (" . res.remaining . " left)", 1200,
                BANNER_ACCENT_SUCCESS)
            return true
        }
        if (InStr(StrLower(res.error), "only_one_tab")) {
            ShowCenteredOverlay_Utils("ℹ Only 1 " . label . " tab open — keeping it open", 1500,
                BANNER_ACCENT_INFO)
            return false
        }
        AiCompanionCDP_NotifyError("Close tab", res.error, companion)
        return false
    }

    global g_UtilitySelectorRestoreHwnd
    prevHwnd := 0
    try {
        if (g_UtilitySelectorRestoreHwnd && DllCall("IsWindow", "ptr", g_UtilitySelectorRestoreHwnd))
            prevHwnd := g_UtilitySelectorRestoreHwnd
    } catch {
        prevHwnd := 0
    }
    if (!prevHwnd) {
        try prevHwnd := WinGetID("A")
        catch {
            prevHwnd := 0
        }
    }

    hwnd := 0
    GlobalAICompanionHwndAndLabel(&hwnd, &label)
    if (!hwnd || !WinExist("ahk_id " hwnd)) {
        ShowCenteredOverlay_Utils("ℹ No " . label . " window open.", 1500, BANNER_ACCENT_INFO)
        return false
    }

    tabCount := 0
    try {
        root := UIA.ElementFromHandle(hwnd)
        if (root) {
            tabs := root.FindAll({ Type: "TabItem" })
            if (IsObject(tabs))
                tabCount := tabs.Length
        }
    } catch {
        tabCount := 0
    }
    if (tabCount <= 1) {
        ShowCenteredOverlay_Utils("ℹ Only 1 " . label . " tab open — keeping it open", 1500,
            BANNER_ACCENT_INFO)
        return false
    }

    try {
        WinActivate("ahk_id " hwnd)
        if (WinWaitActive("ahk_id " hwnd, , 1.5)) {
            Send("^w")
            Sleep 80
        }
    } catch {
    } finally {
        if (prevHwnd && prevHwnd != hwnd && WinExist("ahk_id " prevHwnd)) {
            try WinActivate("ahk_id " prevHwnd)
            catch {
            }
        }
    }
    ShowCenteredOverlay_Utils("🗂 Closed " . label . " tab (" . (tabCount - 1) . " left)", 1200,
        BANNER_ACCENT_SUCCESS)
    return true
}

RegisterMacro(MacroAICompanionCloseTab, "🗂 Close AI companion tab (keep ≥1)", "x")

; Macros [B] — open a new tab in the AI companion window with a fresh companion page (transferred from #!+I 2×).
MacroAICompanionNewTab(*) {
    companion := ""
    try companion := ResolveGlobalAICompanionFast()
    catch {
        companion := ResolveGlobalAICompanion()
    }
    compLabel := (companion = "enterprise" ? "Enterprise" : "Gemini")
    warmHwnd := 0
    if (companion != "copilot") {
        try warmHwnd := AiCompanionCDP_FindWindowHwnd(0, companion, true)
        catch {
            warmHwnd := 0
        }
    }
    showedLoading := false
    if (!warmHwnd) {
        try {
            StandardLoadingBar_Show("🌐 Opening new " . compLabel . " tab (CDP)…", BANNER_ACCENT_INTERMEDIATE)
            showedLoading := true
        } catch {
        }
    }
    res := AiCompanionCDP_Ensure(companion, true, true)
    if (showedLoading) {
        try StandardLoadingBar_Hide(0)
        catch {
        }
    }
    if (!res.ok)
        AiCompanionCDP_NotifyError("Open new tab", res.error, companion)
    else {
        Utils_PlayGeminiFocusedChime()
        try ShowCenteredOverlay_Utils("🌐 Opened new " . compLabel . " tab (CDP)", 1200, BANNER_ACCENT_SUCCESS)
        catch {
        }
    }
    return res.ok
}

RegisterMacro(MacroAICompanionNewTab, "🌐 New AI companion tab", "b")

; Utility Shortcuts [Q] — paste OS clipboard to active / resolved AI companion (no submit)
UtilityShortcuts_AICompanionPaste(originHwnd := 0) {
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
        ShowCenteredOverlay_Utils("❌ Clipboard is empty — nothing to paste.", 2000, BANNER_ACCENT_ERROR)
        return false
    }

    ctx := AiCompanionCDP_CaptureChromeContext(originHwnd)
    isCdpOrigin := (ctx.hwnd && AiCompanionCDP_IsHwndCdpChrome(ctx.hwnd))
    companionId := (ctx.companion != "") ? ctx.companion : ResolveGlobalAICompanion()
    label := (companionId = "enterprise") ? "Gemini Enterprise" : ((companionId = "copilot") ? "Copilot" : ((companionId = "gemini") ? "Gemini" : GetGlobalAIProviderLabel()))
    isNonCdpAiTab := (ctx.hwnd && ctx.companion != "" && !isCdpOrigin)
    useCdp := (!isNonCdpAiTab && AiCompanionMode_IsCDP(companionId))
    activeTitle := (isCdpOrigin && ctx.companion != "") ? ctx.title : ""
    if (useCdp) {
        clipText := ""
        tempFiles := []
        filePaths := AiCompanion_StageClipboardForCdp(&clipText, &tempFiles)
        if (filePaths = false) {
            ShowCenteredOverlay_Utils("❌ Could not read clipboard image/text for CDP paste.", 2000, BANNER_ACCENT_ERROR)
            return false
        }
        res := { ok: false, error: "CDP paste failed" }
        try {
            res := AiCompanionCDP_Paste(companionId, clipText, false, filePaths, false, false, activeTitle)
        } finally {
            for tmp in tempFiles {
                try {
                    if (FileExist(tmp))
                        FileDelete(tmp)
                } catch {
                }
            }
        }
        if (!res.ok) {
            AiCompanionCDP_NotifyError("Paste to " . label, res.error, companionId)
            return false
        }
        Utils_PlayAICompanionPastedChime()
        ShowCenteredOverlay_Utils("📋 Pasted to " . label . " (CDP)", 1200, BANNER_ACCENT_SUCCESS)
        return true
    }
    hwnd := 0
    try {
        if (isNonCdpAiTab && WinExist("ahk_id " ctx.hwnd)) {
            WinActivate("ahk_id " ctx.hwnd)
            WinWaitActive("ahk_id " ctx.hwnd, , 1.0)
        }
        switch companionId {
            case "enterprise":
                hwnd := GeminiEnterprise_NavigateFocusAndPaste("", false, isNonCdpAiTab, false)
            case "copilot":
                hwnd := CopilotWeb_NavigateFocusAndPaste("", false, false)
            default:
                hwnd := GeminiNavigateFocusAndPasteFirstSnippet("", false, isNonCdpAiTab, false)
        }
    } catch as err {
        if (originHwnd && WinExist("ahk_id " originHwnd))
            AICompanion_RestoreOriginWindow(originHwnd, , true, "CompanionPasteErr")
        ShowCenteredOverlay_Utils("❌ Error pasting to " . label . ": " . err.Message, 2000, BANNER_ACCENT_ERROR)
        return false
    }
    if (!hwnd) {
        ShowCenteredOverlay_Utils("❌ Could not open or focus " . label . ".", 2000, BANNER_ACCENT_ERROR)
        if (originHwnd && WinExist("ahk_id " originHwnd))
            AICompanion_RestoreOriginWindow(originHwnd, , true, "CompanionPasteFail")
        ShowCenteredOverlay_Utils("❌ Failed to paste to " . label . " (composer did not receive clipboard).", 2200, BANNER_ACCENT_ERROR)
        return false
    }

    ; Return focus to the previously active window
    if (originHwnd && WinExist("ahk_id " originHwnd)) {
        Sleep 120
        if (!AICompanion_RestoreOriginWindow(originHwnd, hwnd, false, "CompanionPaste")) {
            Sleep 150
            AICompanion_RestoreOriginWindow(originHwnd, hwnd, false, "CompanionPaste")
        }
    }

    Utils_PlayAICompanionPastedChime()
    ShowCenteredOverlay_Utils("📋 Pasted to " . label, 1200, BANNER_ACCENT_SUCCESS)
    return true
}

; Utility Shortcuts [A] — paste OS clipboard to AI companion, submit, and trigger D2C response ready flow
UtilityShortcuts_AICompanionSend(originHwnd := 0) {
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

    mgr := D2C_FlowManager.GetInstance()
    return mgr.StartFromClipboard(originHwnd)
}

RegisterMacro(UtilityShortcuts_AICompanionPaste, "📋 AI companion paste clipboard", "")
RegisterMacro(UtilityShortcuts_AICompanionSend, "🚀 AI companion send clipboard (response banner)", "")

; Ctrl+Alt+Win+2..8 — dedicated chords (not listed in #!+U Macros)
^!#2:: QuickUpdateScripts()
^!#3:: ToggleOutlookAndTeams()
; InputLevel 10 + hook so ZMK / firmware chords win over other low-level handlers.
#InputLevel 10
#UseHook
^!#5:: CleanClipboard()
#UseHook False
#InputLevel 0
#!+c:: MarkLastClipAsFavorite()
^!#8:: DesktopToRecycle_Trigger()
; Win+Alt+Shift+O: 1× cut, 2× open, 3× paste→Desktop (clipboard / Explorer selection / Cursor·Code active file), hold 700ms+ copy path
#!+o:: DesktopCutNewest_OnHotkey()
; Ctrl+Alt+Win+4 (ZMK 2-tap) - Thorough (slot 2) in personal, Live (slot 1) in work.
; Skips model switch if already active; stops & finishes if currently dictating.
^!#4:: Dictation_TriggerWithModel(Dictation_SlotForTapCount(2), "4")

; $ so the forwarded chord does not re-enter this hotkey and swallow Control's key-up.
$#^!m::
{
    Sleep 50
    SendInput "#^!m"
    UtilityShortcuts_ReleaseStuckModifiers()
    SendInput "{Blind}" "{Left}"
}
