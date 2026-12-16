; =============================================================================
; Utils module: dictation_toggle.ahk
; Dictation indicator, ~#!+0 hotkey, ToggleDictationMode
; Extracted verbatim from Utils.ahk; loaded via #include into the
; Utils.ahk orchestrator / shared library entry point.
; =============================================================================

; =============================================================================
; Dictation Indicator - Opaque language flag (no red square)
; Top-center of the active window (clamped inside); top-center of every other
; monitor's work area. Follows focus/window moves via a short timer.
; Handy slot 1=LIVE (Nemotron Streaming 3.5), 2=TRANS (Voxtral Mini 3B). Toggles with Win+Alt+Shift+0.
; =============================================================================

; Global variables for dictation indicator
global g_DictationActive := false
global g_DictationPulseTimer := false
global g_DictationCheckTimer := false  ; Timer to check if Recording window still exists
global g_DictationCompletionChimeScheduled := false  ; Flag to prevent multiple completion chimes
global g_LastDictationSoundTick := 0  ; Timestamp of last dictation sound to throttle audio output
global g_DictationStartSound := A_ScriptDir . "\assets\sounds\speach-start.wav"
; Multi-lang (Handy slot 3) start cue. CC0: Robin Lamb, "UI Sound Effects",
; https://opengameart.org/content/ui-sound-effects-button-clicks-user-feedback-notifications
; Pack file ding_deep.wav (instant attack, matches speach-start.wav loudness).
global g_DictationStartSoundMultilang := A_ScriptDir . "\assets\sounds\dictation-start-multilang.wav"
global g_DictationStopSound := A_ScriptDir . "\assets\sounds\speach-finished.wav"
global g_PendingDictationAction := ""  ; Action to execute after transcription: "Paste" (reserved for future)
global g_PendingGeminiPromptAfterDictation := false  ; When set by ~#!+0 stop, show "Send dictation? Y (4s)" after completion
global g_D2C_DictationSubmitMenuCycleFinished := false  ; After V/W/E/N/timeout/F/O: block stray second StartFromDictation for this wave
global g_DictationGeminiConfirmBannerVisible := false  ; Guard: only one "Send dictation?" banner at a time
global g_KeepIndicatorVisible := false  ; Flag to keep indicator visible until paste action completes
global g_LastStateTransitionTick := 0  ; Timestamp of last state transition to prevent rapid re-detection
global g_DictationSoundPlayed := false  ; Atomic test-and-set: one start chime per session
global g_DictationStartClipboardText := "" ; Track clipboard content at start to detect changes
global g_DictationHotkeyOwnerHandle := 0 ; Named mutex handle for cross-process single-owner dictation hotkey
global g_DictationHotkeyIsOwner := false ; True only in the single process that owns dictation hotkey handling
global g_DictationFlagGuis := []  ; Recording language flags, one GUI per monitor
global g_DictationFlagSlot := -1  ; Slot last shown (-1 = none; 0 = unknown/? fallback)
global g_DictationFlagFollowCache := ""  ; Skip redundant flag Move when geometry/slot unchanged
; Aborted EN <-> multi-lang take: monitor may hide the flag, but must not chime, hook clipboard, or banner.
global g_DictationSuppressCompletion := false
; After a language-switch restart, ignore "overlay gone" until the new Recording window has been seen.
global g_DictationAwaitRecordingWindow := false
; A Recording overlay counts as the restarted take only after the previous one has been absent.
global g_DictationRestartSawOverlayAbsent := false
; One-shot: the language-swap start chime ignores the shared 7s start-cue cooldown.
global g_DictationBypassStartSoundCooldown := false
; True while a K/L swap has muted the capture endpoint and not yet restored it.
global g_DictationSwapMicMuted := false
; True only during Utility Shortcuts K/L. Await and suppress must not affect a later take.
global g_DictationLanguageSwapActive := false
; Text Handy copied when the last user stop finished. V pastes this, not an older clip.
global g_DictationCompletedText := ""
; Tick until which a stop keeps listening for Handy's copy. 0 means not listening.
global g_DictationClipboardListenUntil := 0
global g_DictationClipboardHookOn := false

; AppLaunchers.ahk is the single long-lived owner for ~#!+0, Recording flag, and
; Send dictation? banner — same script-name pin as HandyAi_IsOwnerProcess().
; Act / Shift keys / Gemini / WM / Teams / Outlook include Utils but must not own.
Dictation_IsOwnerProcess() {
    return A_ScriptName = "AppLaunchers.ahk"
}

; Primary: script-name pin. Secondary: named mutex guards against a second AppLaunchers.
InitializeDictationHotkeyOwnership() {
    global g_DictationHotkeyOwnerHandle, g_DictationHotkeyIsOwner
    g_DictationHotkeyIsOwner := false
    g_DictationHotkeyOwnerHandle := 0
    if (!Dictation_IsOwnerProcess())
        return

    mutexName := "Local\D2C_Dictation_Hotkey_Owner"
    hMutex := DllCall("CreateMutex", "Ptr", 0, "Int", 0, "Str", mutexName, "Ptr")
    if (!hMutex)
        return
    err := DllCall("GetLastError", "UInt")
    if (err = 183) { ; ERROR_ALREADY_EXISTS — another AppLaunchers already owns
        DllCall("CloseHandle", "Ptr", hMutex)
        return
    }
    g_DictationHotkeyOwnerHandle := hMutex
    g_DictationHotkeyIsOwner := true
}

ReleaseDictationHotkeyOwnership(*) {
    global g_DictationHotkeyOwnerHandle
    if (g_DictationHotkeyOwnerHandle) {
        try DllCall("CloseHandle", "Ptr", g_DictationHotkeyOwnerHandle)
        g_DictationHotkeyOwnerHandle := 0
    }
}

InitializeDictationHotkeyOwnership()
OnExit(ReleaseDictationHotkeyOwnership)

; Debug logging helper for dictation workflow
LogDebug(sessionId, runId, hypothesisId, location, message, data := "") {
    logPath := A_ScriptDir "\.cursor\debug.log"
    timestamp := A_Now "." Format("{:03}", A_MSec)
    logEntry := Format(
        '{{"sessionId":"{}","runId":"{}","hypothesisId":"{}","location":"{}","message":"{}","timestamp":"{}","data":{}}}',
        sessionId, runId, hypothesisId, location, message, timestamp, data ? '"' . data . '"' : '""')
    try {
        FileAppend(logEntry . "`n", logPath)
    } catch {
        ; Silently ignore logging errors
    }
}

; Constants for dictation indicator
global DICTATION_SQUARE_SIZE := 50  ; Flag height in px (150 minus 30%; aspect preserved)
global DICTATION_PULSE_INTERVAL := 50 ; Timer interval in ms (follow active window)

; Get the monitor that contains the active window
; Returns monitor index (1-based) or 0 if not found
GetDictationActiveMonitor() {
    hwnd := WinExist("A")
    if (!hwnd) {
        return 1  ; Default to primary monitor
    }

    rect := Buffer(16, 0)
    if (!DllCall("GetWindowRect", "ptr", hwnd, "ptr", rect)) {
        return 1  ; Default to primary monitor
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

    return 1  ; Default to primary monitor
}

; Active-window screen rect used to clamp the recording flag.
; Returns false when there is no usable window (caller should use the monitor work area).
GetDictationActiveWindowRect(&wl, &wt, &wr, &wb) {
    hwnd := WinExist("A")
    if (hwnd) {
        try {
            if (WinGetMinMax("ahk_id " hwnd) = -1)
                hwnd := 0
        } catch {
            hwnd := 0
        }
    }
    if (!hwnd)
        return false
    rect := Buffer(16, 0)
    if (!DllCall("GetWindowRect", "ptr", hwnd, "ptr", rect))
        return false
    wl := NumGet(rect, 0, "int")
    wt := NumGet(rect, 4, "int")
    wr := NumGet(rect, 8, "int")
    wb := NumGet(rect, 12, "int")
    return (wr - wl >= 8 && wb - wt >= 8)
}

DictationFlag_SlotLabel(slot) {
    return (slot = 1) ? "LIVE" : (slot = 2) ? "TRANS" : "?"
}

; Opaque recording flag. Do not use WS_EX_TRANSPARENT (+E0x20): it suppresses painting.
DictationFlag_CreateGui(slot, imagePath) {
    global DICTATION_SQUARE_SIZE

    ; WS_EX_NOACTIVATE: the flag stays visible without becoming the foreground window.
    flagGui := Gui("+AlwaysOnTop -Caption +ToolWindow -DPIScale +E0x08000000")
    flagGui.BackColor := "313244"
    flagGui.MarginX := 0
    flagGui.MarginY := 0

    usedPicture := false
    if (imagePath != "") {
        try {
            flagGui.Add("Picture", "h" . DICTATION_SQUARE_SIZE . " w-1", imagePath)
            usedPicture := true
        } catch {
            usedPicture := false
        }
    }
    if !usedPicture {
        flagGui.SetFont("s20 cFFFFFF Bold", "Segoe UI")
        flagGui.Add("Text", "Center w" . DICTATION_SQUARE_SIZE . " h" . DICTATION_SQUARE_SIZE . " Background45475A",
            DictationFlag_SlotLabel(slot))
    }
    flagGui.Show("AutoSize Hide")
    return flagGui
}

DictationFlag_Hide() {
    global g_DictationFlagGuis, g_DictationFlagSlot, g_DictationFlagFollowCache
    for item in g_DictationFlagGuis {
        try {
            if IsObject(item.gui)
                item.gui.Destroy()
        } catch {
        }
    }
    g_DictationFlagGuis := []
    g_DictationFlagSlot := -1
    g_DictationFlagFollowCache := ""
}

DictationFlag_MoveGui(flagGui, guiX, guiY) {
    try {
        hwnd := flagGui.Hwnd
        if (hwnd) {
            ; SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW
            ; Show without taking focus while the user keeps working in another window.
            DllCall("SetWindowPos", "Ptr", hwnd, "Ptr", 0, "Int", guiX, "Int", guiY, "Int", 0, "Int", 0,
                "UInt", 0x0055)
        }
    } catch {
    }
}

; Top-center of the active window on its monitor; top-center of the work area on other monitors.
DictationFlag_RepositionAll() {
    global g_DictationFlagGuis, g_DictationFlagSlot, g_DictationFlagFollowCache
    if (!g_DictationFlagGuis.Length)
        return

    hasWin := GetDictationActiveWindowRect(&wl, &wt, &wr, &wb)
    activeMon := GetDictationActiveMonitor()
    monitorCount := MonitorGetCount()
    winKey := hasWin ? (wl . "," . wt . "," . wr . "," . wb) : "0"
    key := winKey . "|" . activeMon . "|" . g_DictationFlagSlot . "|" . monitorCount
    if (key = g_DictationFlagFollowCache)
        return
    g_DictationFlagFollowCache := key

    for item in g_DictationFlagGuis {
        flagGui := item.gui
        monitorIdx := item.monitor
        if !IsObject(flagGui)
            continue

        try {
            MonitorGetWorkArea(monitorIdx, &ml, &mt, &mr, &mb)
            flagGui.GetPos(, , &gw, &gh)
        } catch {
            continue
        }

        if (monitorIdx = activeMon && hasWin) {
            guiX := wl + ((wr - wl) - gw) // 2
            guiY := wt + 8
            if (guiX < wl + 2)
                guiX := wl + 2
            if (guiY < wt + 2)
                guiY := wt + 2
            if (guiX + gw > wr - 2)
                guiX := wr - gw - 2
            if (guiY + gh > wb - 2)
                guiY := wb - gh - 2
        } else {
            guiX := ml + ((mr - ml) - gw) // 2
            guiY := mt + 12
        }
        if (guiX < ml)
            guiX := ml
        if (guiY < mt)
            guiY := mt
        if (guiX + gw > mr)
            guiX := mr - gw
        if (guiY + gh > mb)
            guiY := mb - gh

        DictationFlag_MoveGui(flagGui, guiX, guiY)
    }
}

; Show or refresh recording flags on every monitor from the persisted Handy slot.
; This is the only language flag. It is destroyed when the take ends.
DictationFlag_ShowForRecording() {
    global g_DictationFlagGuis, g_DictationFlagSlot

    ; In-memory slot. The INI is read only on a cache miss, not on every recording poll.
    slot := 0
    try slot := Handy_GetPersistedAiModelSlot()
    if (slot < 1 || slot > 2)
        slot := 0

    monitorCount := MonitorGetCount()
    if (monitorCount < 1) {
        DictationFlag_Hide()
        return
    }

    needRebuild := (slot != g_DictationFlagSlot) || (g_DictationFlagGuis.Length != monitorCount)
    if (!needRebuild) {
        for item in g_DictationFlagGuis {
            try {
                if !IsObject(item.gui) || !item.gui.Hwnd {
                    needRebuild := true
                    break
                }
            } catch {
                needRebuild := true
                break
            }
        }
    }

    if (needRebuild) {
        DictationFlag_Hide()
        g_DictationFlagSlot := slot
        imagePath := (slot >= 1) ? LanguageFlag_GetImagePath(slot) : ""
        loop monitorCount {
            flagGui := DictationFlag_CreateGui(slot, imagePath)
            g_DictationFlagGuis.Push({ monitor: A_Index, gui: flagGui })
        }
    }

    DictationFlag_RepositionAll()
}

DictationIndicator_SyncPosition() {
    DictationFlag_RepositionAll()
}

; Show or refresh the opaque language flag on every monitor.
ShowDictationIndicator() {
    DictationFlag_ShowForRecording()
}

; Kept for callers (e.g. "Pasting..."); the flag has no status text overlay.
UpdateDictationIndicatorText(message := "") {
}

; Hide and destroy the dictation indicator
HideDictationIndicator() {
    DictationFlag_Hide()
}

; Follow the active window so the flag stays top-centered.
UpdateDictationIndicatorPulse() {
    global g_DictationFlagGuis
    if (!g_DictationFlagGuis.Length)
        return
    DictationIndicator_SyncPosition()
}

; Start the follow timer
StartDictationPulseTimer() {
    global g_DictationPulseTimer, DICTATION_PULSE_INTERVAL

    StopDictationPulseTimer()

    g_DictationPulseTimer := UpdateDictationIndicatorPulse
    SetTimer(g_DictationPulseTimer, DICTATION_PULSE_INTERVAL)
}

; Stop the pulse animation timer
StopDictationPulseTimer() {
    global g_DictationPulseTimer

    if (g_DictationPulseTimer) {
        try {
            SetTimer(g_DictationPulseTimer, 0)
        } catch {
            ; Ignore errors
        }
        g_DictationPulseTimer := false
    }
}

; Live transcription (slot 1) uses speach-start.wav. Accurate translation (slot 2) uses dictation-start-multilang.wav.
Dictation_StartSoundForCurrentModel() {
    global g_DictationStartSound, g_DictationStartSoundMultilang, HANDY_AI_SLOT_TRANSLATE
    slot := 0
    try slot := Handy_GetPersistedAiModelSlot()
    catch
        slot := 0
    if (slot = HANDY_AI_SLOT_TRANSLATE)
        return g_DictationStartSoundMultilang
    return g_DictationStartSound
}

; Audio firewall: Throttle dictation sounds to prevent duplicates
; Enforces a minimum 1000ms gap between sounds regardless of how many times logic fires
SafePlayDictationSound(filePath) {
    Critical  ; Prevents thread interruption - ensures atomic check-and-update sequence
    global g_LastDictationSoundTick, g_DictationStartSound, g_DictationStartSoundMultilang
    global g_DictationBypassStartSoundCooldown
    static lastStartSoundTick := 0

    ; Start cues: 7 second cooldown to prevent duplicates (English and multi-lang).
    ; A language-swap restart sets the bypass so the new language chime still plays.
    if (filePath = g_DictationStartSound || filePath = g_DictationStartSoundMultilang) {
        bypass := g_DictationBypassStartSoundCooldown
        if (bypass)
            g_DictationBypassStartSoundCooldown := false
        if (!bypass && A_TickCount - lastStartSoundTick < 7000) {
            return
        }
        lastStartSoundTick := A_TickCount
    } else {
        ; Standard 1 second cooldown for other sounds
        if (A_TickCount - g_LastDictationSoundTick < 1000) {
            return
        }
    }

    ; Update timestamp and play sound (if enabled)
    g_LastDictationSoundTick := A_TickCount
    if (FileExist(filePath)) {
        try {
            ScriptSoundPlay(filePath)
        } catch {
            ; Silently ignore playback failures (missing file, sync placeholder, format, etc.)
        }
    }
}

; Remember Handy’s new clipboard text so V can paste it after the stop.
Dictation_NoteCompletedClipboard() {
    global g_DictationCompletedText, g_DictationStartClipboardText
    clip := ""
    try clip := A_Clipboard
    catch
        clip := ""
    if (clip != "" && clip != g_DictationStartClipboardText)
        g_DictationCompletedText := clip
    return g_DictationCompletedText
}

; Wait until Handy’s stop has copied new text. Do not return the pre-take clipboard.
Dictation_WaitForCompletedText(timeoutMs := 1500) {
    global g_DictationCompletedText
    start := A_TickCount
    while (A_TickCount - start < timeoutMs) {
        noted := Dictation_NoteCompletedClipboard()
        if (noted != "")
            return noted
        Sleep 50
    }
    return g_DictationCompletedText
}

; Handler for clipboard changes during dictation completion.
; An empty or unchanged clipboard is not the transcription yet, so the hook stays.
DictationClipboardHandler(DataType) {
    global g_DictationSuppressCompletion, g_PendingGeminiPromptAfterDictation
    global g_DictationCompletionChimeScheduled, g_DictationClipboardListenUntil, g_DictationStartClipboardText

    ; Aborted wrong-language take: its transcription must not complete the next session.
    if (g_DictationSuppressCompletion && !g_PendingGeminiPromptAfterDictation) {
        Dictation_RemoveClipboardHook()
        return
    }

    Dictation_NoteCompletedClipboard()
    ; Stale text from the previous take is not this stop's transcription.
    clipNow := ""
    try clipNow := A_Clipboard
    catch
        clipNow := ""
    if (clipNow = "" || clipNow = g_DictationStartClipboardText)
        return

    Dictation_RemoveClipboardHook()
    g_DictationClipboardListenUntil := 0
    try SetTimer(Dictation_StopClipboardListen, 0)
    catch {
    }

    ; Tail after the chime only stores text. Do not open a second banner.
    if (g_DictationCompletionChimeScheduled)
        PlayDictationCompletionChime()
}

Dictation_EnsureClipboardHook() {
    global g_DictationClipboardHookOn
    if (g_DictationClipboardHookOn)
        return
    OnClipboardChange(DictationClipboardHandler)
    g_DictationClipboardHookOn := true
}

Dictation_RemoveClipboardHook() {
    global g_DictationClipboardHookOn
    g_DictationClipboardHookOn := false
    try OnClipboardChange(DictationClipboardHandler, 0)
    catch {
    }
}

; Listen from the stop for up to 4s. A second call does not extend the deadline.
Dictation_BeginClipboardListen() {
    global g_DictationClipboardListenUntil
    if (g_DictationClipboardListenUntil > A_TickCount)
        return
    g_DictationClipboardListenUntil := A_TickCount + 4000
    SetTimer(Dictation_StopClipboardListen, -4000)
}

; Drop the tail hook. Does not cancel the completion chime.
Dictation_StopClipboardListen(*) {
    global g_DictationClipboardListenUntil
    g_DictationClipboardListenUntil := 0
    try SetTimer(Dictation_StopClipboardListen, 0)
    catch {
    }
    Dictation_RemoveClipboardHook()
}

; After the chime, keep the hook only until the new text arrives or the 4s deadline.
Dictation_ContinueClipboardListenIfNeeded() {
    global g_DictationCompletedText, g_DictationClipboardListenUntil
    if (g_DictationCompletedText != "") {
        Dictation_StopClipboardListen()
        return
    }
    if (g_DictationClipboardListenUntil > A_TickCount) {
        Dictation_EnsureClipboardHook()
        return
    }
    Dictation_RemoveClipboardHook()
}

; Drop a queued stop chime and clipboard hook (aborted take, or the moment the new overlay appears).
Dictation_DisarmCompletionHooks() {
    global g_DictationCompletionChimeScheduled
    g_DictationCompletionChimeScheduled := false
    SetTimer(PlayDictationCompletionChime, 0)
    Dictation_StopClipboardListen()
}

; Play completion chime after transcription finishes
PlayDictationCompletionChime(*) {
    global g_DictationCompletionChimeScheduled, g_PendingDictationAction,
        g_KeepIndicatorVisible, g_PendingGeminiPromptAfterDictation, g_D2C_DictationSubmitMenuCycleFinished
    global g_DictationSuppressCompletion

    ; Cancel fallback timer to prevent redundant calls
    SetTimer(PlayDictationCompletionChime, 0)

    Dictation_NoteCompletedClipboard()

    ; CRITICAL: Test-and-set pattern - clear flag IMMEDIATELY to prevent duplicates
    ; Use Critical to ensure atomicity
    Critical "On"
    chimeShouldPlay := g_DictationCompletionChimeScheduled
    g_DictationCompletionChimeScheduled := false  ; Clear IMMEDIATELY to prevent other calls
    Critical "Off"

    ; Only play if flag was set (prevent duplicate execution)
    if (!chimeShouldPlay)
        return

    ; Aborted take: consume the flag so it cannot steal the next stop's chime, and do not banner.
    if (g_DictationSuppressCompletion && !g_PendingGeminiPromptAfterDictation) {
        Dictation_RemoveClipboardHook()
        return
    }
    g_D2C_DictationSubmitMenuCycleFinished := false
    SafePlayDictationSound(g_DictationStopSound)

    ; Execute pending action if one was set (reserved for future use).
    pendingAction := g_PendingDictationAction
    g_PendingDictationAction := ""  ; Clear immediately after reading

    if (pendingAction = "Paste") {
        ; Update indicator text to show status
        UpdateDictationIndicatorText("Pasting...")
        ; Execute paste command
        Send "^v"
        ; Wait for paste to complete before hiding indicator
        Sleep 100  ; Small delay to ensure paste completes
        ; Hide indicator only after paste completes
        HideDictationIndicator()
        g_KeepIndicatorVisible := false
    }

    ; If user stopped dictation with Win+Alt+Shift+0 (no pending action), show Gemini confirm banner (once only).
    Critical "On"
    pendingGemini := g_PendingGeminiPromptAfterDictation
    g_PendingGeminiPromptAfterDictation := false  ; Claim atomically so only one invocation shows the banner
    Critical "Off"
    if (pendingGemini && pendingAction = "") {
        D2C_FlowManager.GetInstance().StartFromDictation()
    }

    ; A copy that lands during the chime, or after an empty clipboard event, still has until 4s.
    Dictation_NoteCompletedClipboard()
    Dictation_ContinueClipboardListenIfNeeded()
}

; Called when dictation stop detected: play chime now if clipboard already changed, else wait for change
DictationCompletionChimeOrWaitForClipboard() {
    global g_DictationStartClipboardText
    Dictation_BeginClipboardListen()
    currentClip := ""
    try {
        currentClip := A_Clipboard
    }
    if (currentClip != g_DictationStartClipboardText) {
        Dictation_NoteCompletedClipboard()
        PlayDictationCompletionChime()
    } else {
        Dictation_EnsureClipboardHook()
        SetTimer(PlayDictationCompletionChime, -1500)
    }
}

; True when Handy Recording overlay is present (EN + common PT titles).
Dictation_RecordingWindowExists() {
    static titles := [
        "Recording ahk_exe handy.exe",
        "Recording Overlay ahk_exe handy.exe",
        "Gravação ahk_exe handy.exe",
        "Gravacao ahk_exe handy.exe",
        "Gravando ahk_exe handy.exe"
    ]
    for t in titles {
        try {
            if WinExist(t)
                return true
        } catch {
        }
    }
    return false
}

; Live transcription (slot 1) <-> Accurate translation (slot 2) while Handy is recording: stop the session.
; The synthetic chord is ignored by ~#!+0 so "Send dictation?" does not open.
; Only the dictation owner may inject the chord; other hosts would look like a user stop.
; Returns true when a recording was stopped.
Handy_StopDictationIfEnglishMultilangSwitch(targetSlot) {
    global g_ProgrammaticDictationStop, g_DictationSuppressCompletion, HANDY_AI_SLOT_LIVE, HANDY_AI_SLOT_TRANSLATE
    if (!Dictation_IsOwnerProcess())
        return false
    current := Handy_GetPersistedAiModelSlot()
    if (current = targetSlot)
        return false
    crossing := (current = HANDY_AI_SLOT_LIVE && targetSlot = HANDY_AI_SLOT_TRANSLATE)
    || (current = HANDY_AI_SLOT_TRANSLATE && targetSlot = HANDY_AI_SLOT_LIVE)
    if (!crossing || !Dictation_RecordingWindowExists())
        return false
    ; Aborted take must not arm a chime, clipboard hook, or Send dictation? banner.
    g_DictationSuppressCompletion := true
    Dictation_DisarmCompletionHooks()
    g_ProgrammaticDictationStop := true
    Send "#!+0"
    loop 30 {
        if (!Dictation_RecordingWindowExists())
            break
        Sleep 50
    }
    ; Send does not run ~#!+0, so a leftover flag would swallow the next physical chord.
    g_ProgrammaticDictationStop := false
    return true
}

; Release stuck modifiers, then send #!+0. forStop arms the stop flag; otherwise the start flag.
; Send does not run the hook hotkey, so callers clear the flag when the overlay matches.
Dictation_SendProgrammaticChord(forStop) {
    global g_ProgrammaticDictationStop, g_ProgrammaticDictationStart
    try SetTimer(Dictation_ExpireProgrammaticStart, 0)
    catch {
    }
    try UtilityShortcuts_ReleaseStuckModifiers()
    catch {
    }
    if (forStop) {
        g_ProgrammaticDictationStart := false
        g_ProgrammaticDictationStop := true
    } else {
        g_ProgrammaticDictationStop := false
        g_ProgrammaticDictationStart := true
    }
    Send "#!+0"
}

; K/L finished or failed. Drop swap-only state so the next user stop can open Send dictation.
Dictation_EndLanguageSwap() {
    global g_DictationLanguageSwapActive, g_DictationSuppressCompletion
    global g_DictationAwaitRecordingWindow, g_DictationRestartSawOverlayAbsent
    global g_ProgrammaticDictationStop, g_ProgrammaticDictationStart
    g_DictationLanguageSwapActive := false
    g_DictationSuppressCompletion := false
    g_DictationAwaitRecordingWindow := false
    g_DictationRestartSawOverlayAbsent := false
    ; Send does not run ~#!+0, so a leftover flag would swallow the next physical stop.
    g_ProgrammaticDictationStop := false
    g_ProgrammaticDictationStart := false
}

; Hide the recording flag for an aborted take. Does not chime or open Send dictation?.
Dictation_FinishAbortedTake() {
    global g_DictationActive, g_DictationSoundPlayed, g_LastStateTransitionTick
    g_DictationActive := false
    g_DictationSoundPlayed := false
    g_LastStateTransitionTick := A_TickCount
    try StopDictationPulseTimer()
    catch {
    }
    try HideDictationIndicator()
    catch {
    }
}

; Mid-dictation model swap while a take is up. Stops whatever is recording.
; or Portuguese take. Returns "none" (nothing to stop), "stopped", or "failed".
; On failure the capture endpoint is unmuted and no further chord is sent.
Handy_StopDictationForLanguageSwap() {
    global g_DictationSuppressCompletion, g_ProgrammaticDictationStop, g_DictationRestartSawOverlayAbsent
    if (!Dictation_IsOwnerProcess())
        return "failed"
    if (!Dictation_RecordingWindowExists())
        return "none"

    Dictation_MuteCaptureForSwap()
    g_DictationSuppressCompletion := true
    g_DictationRestartSawOverlayAbsent := false
    Dictation_DisarmCompletionHooks()

    loop 3 {
        Dictation_SendProgrammaticChord(true)
        start := A_TickCount
        while (A_TickCount - start < 2000) {
            ; The hook hotkey does not see this Send, so do not wait for it to clear the flag.
            if (!Dictation_RecordingWindowExists()) {
                g_ProgrammaticDictationStop := false
                g_DictationRestartSawOverlayAbsent := true
                Dictation_FinishAbortedTake()
                return "stopped"
            }
            Sleep 50
        }
    }

    g_ProgrammaticDictationStop := false
    Dictation_UnmuteCaptureAfterSwap()
    AiModelBanner_Show("❌ Could not stop dictation", "E74C3C")
    Sleep 2000
    AiModelBanner_Hide()
    return "failed"
}

; After a mid-dictation language swap: start a normal take again.
; Returns true once the new overlay is up. The start flag is cleared then, not by ~#!+0.
Handy_RestartDictationAfterLanguageSwitch() {
    global g_ProgrammaticDictationStart, g_ProgrammaticDictationStop, g_DictationActive, g_DictationSoundPlayed
    global g_PendingGeminiPromptAfterDictation
    global g_DictationSuppressCompletion, g_DictationAwaitRecordingWindow, g_DictationRestartSawOverlayAbsent
    global g_DictationBypassStartSoundCooldown
    if (!Dictation_IsOwnerProcess())
        return false
    ; A leftover stop flag would swallow this chord and the user's later stop.
    g_ProgrammaticDictationStop := false
    g_ProgrammaticDictationStart := false
    try SetTimer(Dictation_ExpireProgrammaticStart, 0)
    catch {
    }
    g_DictationActive := false
    g_DictationSoundPlayed := false
    g_PendingGeminiPromptAfterDictation := false
    g_DictationSuppressCompletion := true
    g_DictationAwaitRecordingWindow := true
    g_DictationRestartSawOverlayAbsent := !Dictation_RecordingWindowExists()
    g_DictationBypassStartSoundCooldown := true
    Dictation_DisarmCompletionHooks()

    loop 3 {
        ; A previous chord may have opened the overlay just after the last poll.
        if (A_Index > 1 && g_DictationRestartSawOverlayAbsent && Dictation_RecordingWindowExists()) {
            if (Dictation_WaitRestartedOverlay(200)) {
                g_ProgrammaticDictationStart := false
                return true
            }
        }
        Dictation_SendProgrammaticChord(false)
        if (Dictation_WaitRestartedOverlay(2000)) {
            g_ProgrammaticDictationStart := false
            return true
        }
        ; This attempt did not land. Drop a stuck start flag before the next chord.
        g_ProgrammaticDictationStart := false
    }

    g_ProgrammaticDictationStart := false
    g_DictationAwaitRecordingWindow := false
    g_DictationRestartSawOverlayAbsent := false
    g_DictationBypassStartSoundCooldown := false
    g_DictationSuppressCompletion := false
    Dictation_UnmuteCaptureAfterSwap()
    return false
}

; Poll until a Recording overlay appears after the previous one was absent.
Dictation_WaitRestartedOverlay(timeoutMs) {
    global g_DictationRestartSawOverlayAbsent, g_DictationSoundPlayed, g_DictationBypassStartSoundCooldown
    global g_DictationAwaitRecordingWindow, g_DictationSuppressCompletion, g_DictationActive
    start := A_TickCount
    while (A_TickCount - start < timeoutMs) {
        exists := Dictation_RecordingWindowExists()
        if (!exists) {
            g_DictationRestartSawOverlayAbsent := true
            Sleep 50
            continue
        }
        ; Monitor already accepted this overlay, or it appeared only after the previous one was gone.
        if (g_DictationRestartSawOverlayAbsent || !g_DictationAwaitRecordingWindow) {
            CheckDictationRecordingWindow()
            Dictation_UnmuteCaptureAfterSwap()
            if (!g_DictationSoundPlayed) {
                g_DictationSoundPlayed := true
                g_DictationActive := true
                g_DictationBypassStartSoundCooldown := true
                g_DictationAwaitRecordingWindow := false
                g_DictationSuppressCompletion := false
                SafePlayDictationSound(Dictation_StartSoundForCurrentModel())
                try ShowDictationIndicator()
                catch {
                }
                try StartDictationPulseTimer()
                catch {
                }
            }
            return true
        }
        Sleep 50
    }
    return false
}

Dictation_ExpireProgrammaticStart(*) {
    global g_ProgrammaticDictationStart
    g_ProgrammaticDictationStart := false
}

; First sight of the Recording overlay after the previous overlay has been absent.
Dictation_AcceptRestartedRecordingWindow() {
    global g_DictationAwaitRecordingWindow, g_DictationSuppressCompletion, g_DictationStartClipboardText
    global g_DictationRestartSawOverlayAbsent, g_DictationCompletedText
    g_DictationAwaitRecordingWindow := false
    g_DictationRestartSawOverlayAbsent := false
    g_DictationSuppressCompletion := false
    g_DictationCompletedText := ""
    Dictation_DisarmCompletionHooks()
    Dictation_UnmuteCaptureAfterSwap()
    try g_DictationStartClipboardText := A_Clipboard
    catch {
        g_DictationStartClipboardText := ""
    }
}

; No take, swap, or Recording overlay: drop the poll so other hotkeys are not waiting on it.
Dictation_StopRecordingPollIfIdle() {
    global g_DictationActive, g_DictationLanguageSwapActive, g_DictationAwaitRecordingWindow
    global g_DictationCheckTimer
    if (g_DictationActive || g_DictationLanguageSwapActive || g_DictationAwaitRecordingWindow)
        return
    if (Dictation_RecordingWindowExists())
        return
    try SetTimer(CheckDictationRecordingWindow, 0)
    catch {
    }
    try SetTimer(RevertDictationPolling, 0)
    catch {
    }
    g_DictationCheckTimer := false
}

CheckDictationRecordingWindow() {
    global g_DictationActive, g_LastStateTransitionTick, g_DictationStartClipboardText
    global g_DictationSoundPlayed, g_DictationCompletionChimeScheduled, g_DictationPulseTimer, g_KeepIndicatorVisible
    global g_DictationHotkeyIsOwner, g_DictationAwaitRecordingWindow, g_DictationSuppressCompletion
    global g_DictationRestartSawOverlayAbsent, g_DictationLanguageSwapActive, g_PendingGeminiPromptAfterDictation
    ; Non-owners must never drive Recording flag / chime / banner (Act used to steal this).
    if (!IsSet(g_DictationHotkeyIsOwner) || !g_DictationHotkeyIsOwner)
        return

    try {
        windowExists := Dictation_RecordingWindowExists()
        ; Await and suppress apply only while a K/L swap is running.
        swapActive := g_DictationLanguageSwapActive

        ; The pre-stop overlay must disappear before any window counts as the restarted take.
        if (swapActive && g_DictationAwaitRecordingWindow && !windowExists) {
            g_DictationRestartSawOverlayAbsent := true
            if (g_DictationSuppressCompletion) {
                Dictation_FinishAbortedTake()
                return
            }
            return
        }
        if (swapActive && g_DictationAwaitRecordingWindow && windowExists && !g_DictationRestartSawOverlayAbsent)
            return

        ; New take's overlay: drop the aborted take's completion so it cannot swallow this stop.
        if (swapActive && windowExists && g_DictationAwaitRecordingWindow && g_DictationRestartSawOverlayAbsent)
            Dictation_AcceptRestartedRecordingWindow()

        ; Handle Start: window exists
        if (windowExists) {
            if (!g_DictationActive) {
                g_DictationActive := true
                g_LastStateTransitionTick := A_TickCount

                ; Capture current clipboard content to detect changes later
                try {
                    g_DictationStartClipboardText := A_Clipboard
                } catch {
                    g_DictationStartClipboardText := ""
                }

                try {
                    RunSetMicVolumeScript()
                } catch Error as e {
                    ; Silently handle errors - don't interrupt dictation if script fails
                }

                ShowDictationIndicator()
                StartDictationPulseTimer()
            }

            ; Atomic test-and-set: one sound per session when window first detected
            Critical "On"
            if (!g_DictationSoundPlayed) {
                g_DictationSoundPlayed := true
                Critical "Off"
                SafePlayDictationSound(Dictation_StartSoundForCurrentModel())
            } else {
                Critical "Off"
            }
            ; Overlay is up and the start chime has run. Drop the 25ms scan; the 3s cap still covers a late window.
            if (g_DictationSoundPlayed)
                RevertDictationPolling()
        }
        ; Handle Stop: window gone and was active
        else if (!windowExists && g_DictationActive) {
            ; Gap before the restarted overlay appears. Not a user stop.
            if (swapActive && g_DictationAwaitRecordingWindow)
                return

            ; Aborted wrong-language take closed. Hide the flag; do not chime or banner.
            if (swapActive && g_DictationSuppressCompletion) {
                g_DictationActive := false
                g_DictationSoundPlayed := false
                g_LastStateTransitionTick := A_TickCount
                StopDictationPulseTimer()
                try HideDictationIndicator()
                catch {
                }
                return
            }

            Critical "On"
            if (!g_DictationActive || g_DictationCompletionChimeScheduled) {
                Critical "Off"
                return
            }

            ; An explicit user stop is not an overlay flicker.
            if (!g_PendingGeminiPromptAfterDictation && g_LastStateTransitionTick && (A_TickCount -
                g_LastStateTransitionTick < 500)) {
                Critical "Off"
                return
            }

            g_DictationCompletionChimeScheduled := true
            g_LastStateTransitionTick := A_TickCount
            g_DictationActive := false
            Critical "Off"
            g_DictationSoundPlayed := false

            StopDictationPulseTimer()
            HideDictationIndicator()
            DictationCompletionChimeOrWaitForClipboard()
        } else if (g_DictationActive && windowExists) {
            ShowDictationIndicator()
            if (!g_DictationPulseTimer) {
                StartDictationPulseTimer()
            }
        }
    } finally {
        Dictation_StopRecordingPollIfIdle()
    }
}

; Start timer to periodically check Recording window state
StartDictationCheckTimer() {
    global g_DictationCheckTimer

    ; Stop any existing timer
    StopDictationCheckTimer()

    ; Check every 500ms
    g_DictationCheckTimer := CheckDictationRecordingWindow
    SetTimer(g_DictationCheckTimer, 500)
}

; Stop the check timer
StopDictationCheckTimer() {
    global g_DictationCheckTimer

    if (g_DictationCheckTimer) {
        try {
            SetTimer(g_DictationCheckTimer, 0)
        } catch {
            ; Ignore errors
        }
        g_DictationCheckTimer := false
    }
}

; Toggle dictation mode on/off
; The check timer handles everything automatically, this just triggers an immediate check
ToggleDictationMode() {
    global g_DictationHotkeyIsOwner, g_DictationSoundPlayed, g_DictationCheckTimer
    if (!IsSet(g_DictationHotkeyIsOwner) || !g_DictationHotkeyIsOwner)
        return
    ; Trigger immediate check (the timer will handle showing/hiding)
    ; This provides instant detection if window already exists
    CheckDictationRecordingWindow()

    ; Fast poll only until the overlay and start chime are confirmed. That check reverts to 500ms.
    ; The 3s cap still applies when the Recording window has not appeared yet.
    if (!g_DictationSoundPlayed) {
        SetTimer(CheckDictationRecordingWindow, 25)
        SetTimer(RevertDictationPolling, -3000)
    } else if (!g_DictationCheckTimer) {
        g_DictationCheckTimer := CheckDictationRecordingWindow
        SetTimer(g_DictationCheckTimer, 500)
    }
}

RevertDictationPolling() {
    SetTimer(CheckDictationRecordingWindow, 500)
}

; Force end dictation immediately (e.g., when Ask action is triggered)
; This immediately removes Esc restriction and hides the indicator
EndDictation() {
    global g_DictationActive, g_DictationSoundPlayed

    g_DictationActive := false
    g_DictationSoundPlayed := false

    StopDictationPulseTimer()
    HideDictationIndicator()
}

; Cleanup dictation indicator resources
CleanupDictationIndicator(*) {
    StopDictationPulseTimer()
    StopDictationCheckTimer()
    HideDictationIndicator()
}

; Register cleanup on script exit
OnExit(CleanupDictationIndicator)

; The poll may already have opened Send dictation during KeyWait. Arm only when it did not.
Dictation_ArmUserStopCompletion() {
    global g_PendingGeminiPromptAfterDictation, g_DictationCompletionChimeScheduled
    global g_DictationActive, g_DictationSoundPlayed, g_LastStateTransitionTick

    ; Chime already ran and claimed pending. Do not open a second banner.
    if (!g_PendingGeminiPromptAfterDictation)
        return
    if (g_DictationCompletionChimeScheduled)
        return

    if (g_DictationActive)
        ToggleDictationMode()

    if (!g_PendingGeminiPromptAfterDictation || g_DictationCompletionChimeScheduled)
        return
    ; Overlay still up: pending skips the flicker guard, and the poll arms the chime when it closes.
    if (Dictation_RecordingWindowExists())
        return

    g_DictationCompletionChimeScheduled := true
    g_LastStateTransitionTick := A_TickCount
    g_DictationActive := false
    g_DictationSoundPlayed := false
    try StopDictationPulseTimer()
    catch {
    }
    try HideDictationIndicator()
    catch {
    }
    DictationCompletionChimeOrWaitForClipboard()
}

; Returns the Handy model slot for 1-tap (#!+0) vs 2-tap (^!#4) dictation chords.
; Personal: 1-tap = Live (slot 1), 2-tap = Thorough (slot 2).
; Work: 1-tap = Thorough (slot 2), 2-tap = Live (slot 1) — work GPU handles the thorough model.
Dictation_SlotForTapCount(tapCount) {
    global IS_WORK_ENVIRONMENT, HANDY_AI_SLOT_LIVE, HANDY_AI_SLOT_TRANSLATE
    isWork := IsSet(IS_WORK_ENVIRONMENT) && IS_WORK_ENVIRONMENT
    if (tapCount = 1)
        return isWork ? HANDY_AI_SLOT_TRANSLATE : HANDY_AI_SLOT_LIVE
    return isWork ? HANDY_AI_SLOT_LIVE : HANDY_AI_SLOT_TRANSLATE
}

; Start/stop dictation (ZMK 1-tap: Live in personal, Thorough in work) with Win+Alt+Shift+0.
; Hooked without ~ so a model switch can complete before Handy receives #!+0.
; Only AppLaunchers owns this path (Dictation_IsOwnerProcess / g_DictationHotkeyIsOwner).
$#!+0:: Dictation_TriggerWithModel(Dictation_SlotForTapCount(1), "0")

; Unified dictation trigger for $#!+0 (1-tap) and ^!#4 (2-tap).
; - If currently dictating: stops dictation and runs the standard completion + Send dictation? flow.
; - If idle and targetSlot is already active: skips Handy UIA and starts dictation immediately.
; - If idle and a different slot is active: switches Handy to targetSlot, then starts dictation.
Dictation_TriggerWithModel(targetSlot, triggerKey := "0", bypassDebounce := false) {
    global g_DictationActive, g_DictationSoundPlayed, g_LastStateTransitionTick, g_DictationStartClipboardText
    global g_ProgrammaticDictationStop, g_ProgrammaticDictationStart, g_PendingGeminiPromptAfterDictation,
        g_D2C_DictationSubmitMenuCycleFinished, g_DictationGeminiConfirmBannerVisible
    global g_DictationHotkeyIsOwner, g_DictationCompletionChimeScheduled
    global g_DictationSuppressCompletion, g_DictationAwaitRecordingWindow, g_DictationRestartSawOverlayAbsent
    global g_DictationCompletedText, g_DictationLanguageSwapActive, g_HandyModelSwitchBusy
    static lastHotkeyTick := 0
    static isProcessing := false

    ; Defensive: if Utils is included after a script-level auto-execute return, globals may be uninitialized.
    ; Default to "not owner" to avoid double-handling dictation across processes.
    if (!IsSet(g_DictationHotkeyIsOwner))
        g_DictationHotkeyIsOwner := false

    if (!g_DictationHotkeyIsOwner) {
        return
    }

    if (IsSet(g_HandyModelSwitchBusy) && g_HandyModelSwitchBusy)
        return

    overlayAlreadyUp := Dictation_RecordingWindowExists()

    ; Decide before KeyWait. The poll can clear g_DictationActive while KeyWait yields,
    ; so a short second tap must not be dropped.
    userStop := overlayAlreadyUp || g_DictationActive

    if (!userStop && isProcessing)
        return

    currentTick := A_TickCount
    if (!userStop && !bypassDebounce && currentTick - lastHotkeyTick < 200)
        return
    lastHotkeyTick := currentTick
    isProcessing := true
    try {
        ; Clear any stale programmatic/swap state on an explicit user chord.
        g_ProgrammaticDictationStop := false
        g_ProgrammaticDictationStart := false
        g_DictationSuppressCompletion := false
        g_DictationAwaitRecordingWindow := false
        g_DictationRestartSawOverlayAbsent := false

        if (userStop) {
            g_PendingGeminiPromptAfterDictation := true
            g_D2C_DictationSubmitMenuCycleFinished := false
            g_DictationGeminiConfirmBannerVisible := false
            g_DictationCompletedText := ""

            try UtilityShortcuts_ReleaseStuckModifiers()
            catch {
            }
            Send "#!+0"

            KeyWait(triggerKey, "L")
            ; Never fall into the start branch if Recording closed during KeyWait.
            Dictation_ArmUserStopCompletion()
        } else if (!g_DictationActive) {
            currentSlot := Handy_GetPersistedAiModelSlot()
            if (currentSlot = targetSlot) {
                ; Fast path: requested model is already active — skip Handy UIA and start immediately.
                Critical "On"
                g_DictationActive := true
                shouldPlayStartSound := !g_DictationSoundPlayed
                g_DictationSoundPlayed := true
                Critical "Off"
                if (shouldPlayStartSound)
                    SafePlayDictationSound(Dictation_StartSoundForCurrentModel())

                try UtilityShortcuts_ReleaseStuckModifiers()
                catch {
                }
                Send "#!+0"

                g_DictationCompletedText := ""
                Dictation_StopClipboardListen()
                try g_DictationStartClipboardText := A_Clipboard
                catch
                    g_DictationStartClipboardText := ""

                g_LastStateTransitionTick := A_TickCount
                ShowDictationIndicator()
                StartDictationPulseTimer()
                try {
                    RunSetMicVolumeScript()
                } catch {
                }
                ToggleDictationMode()
                ; Wait for physical release after starting to block typematic repeats without delaying audio.
                KeyWait(triggerKey, "L")
            } else {
                ; Switch path: select targetSlot in Handy first, then start dictation.
                KeyWait(triggerKey, "L")
                if (!ExecuteHandyAiModelSelection(targetSlot, false, 0, false))
                    return

                g_DictationLanguageSwapActive := true
                started := false
                try {
                    started := Handy_RestartDictationAfterLanguageSwitch()
                } finally {
                    Dictation_EndLanguageSwap()
                    Dictation_UnmuteCaptureAfterSwap()
                }
                if (started) {
                    ToggleDictationMode()
                } else {
                    AiModelBanner_Show("❌ Could not start dictation", "E74C3C")
                    Sleep 2000
                    AiModelBanner_Hide()
                }
            }
        }
    } finally {
        isProcessing := false
    }
}

; Send dictation? [J]: start a new Handy dictation take using the active model slot.
; Runs at SendLevel 0 (deferred from the #InputLevel 10 keys overlay) and bypasses the
; 7s start-sound cooldown so short back-to-back dictations still play the start cue.
Dictation_StartAgainFromMenu(triggerKey := "j") {
    global g_DictationBypassStartSoundCooldown, g_DictationHotkeyIsOwner, g_DictationActive
    if (!IsSet(g_DictationHotkeyIsOwner) || !g_DictationHotkeyIsOwner)
        return false
    if (Dictation_RecordingWindowExists())
        return true
    if (triggerKey != "") {
        try KeyWait(triggerKey, "T0.35")
        catch {
        }
    }
    targetSlot := 0
    try targetSlot := Handy_GetPersistedAiModelSlot()
    catch {
        targetSlot := 0
    }
    if (targetSlot < 1 || targetSlot > 2)
        targetSlot := Dictation_SlotForTapCount(1)

    priorSendLevel := A_SendLevel
    SendLevel 0
    g_DictationBypassStartSoundCooldown := true
    try {
        Dictation_TriggerWithModel(targetSlot, triggerKey, true)
    } finally {
        if (!g_DictationActive)
            g_DictationBypassStartSoundCooldown := false
        SendLevel priorSendLevel
    }
    return true
}

; After an explicit stop where the monitor already cleared g_DictationActive during KeyWait.
Dictation_ForceSubmitMenuAfterStop(*) {
    global g_PendingGeminiPromptAfterDictation, g_D2C_DictationSubmitMenuCycleFinished
    try HideDictationIndicator()
    catch {
    }
    try StopDictationPulseTimer()
    catch {
    }
    if (g_D2C_DictationSubmitMenuCycleFinished)
        return
    Critical "On"
    pending := g_PendingGeminiPromptAfterDictation
    g_PendingGeminiPromptAfterDictation := false
    Critical "Off"
    if (!pending)
        return
    try {
        D2C_FlowManager.GetInstance().StartFromDictation()
    } catch {
    }
}
