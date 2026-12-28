#Requires AutoHotkey v2.0+
#SingleInstance Force

; -----------------------------------------------------------------------------
; This script consolidates all Microsoft Teams related hotkeys and functions.
; -----------------------------------------------------------------------------

; --- Config and feature flags (Phase 1 / Phase 3 rollout) --------------------
; Rollout order: 1) HWND cache 2) activation/wait params 3) UIA cache (always on)
TEAMS_USE_HWND_CACHE := true
TEAMS_ACTIVATION_ATTEMPTS := 3
TEAMS_ACTIVATION_WAIT_MS := 300
WS_VISIBLE := 0x10000000

; --- Includes ----------------------------------------------------------------
#include vendor\UIA-v2\Lib\UIA.ahk
#include %A_ScriptDir%\Lib\TeamsContext.ahk
#include %A_ScriptDir%\Utils.ahk
try Hotkey("#!+Y", "Off")
try Hotkey("#!+X", "Off")

; --- Singleton HWND cache (Phase 1.3) ----------------------------------------
class TeamsHwndCache {
    static MeetingHwnd := 0
    static ChatHwnd := 0
    static IsValid(hwnd) {
        if (!hwnd || hwnd <= 0)
            return false
        try {
            if !WinExist("ahk_id " hwnd)
                return false
            style := WinGetStyle("ahk_id " hwnd)
            return (style & WS_VISIBLE) != 0
        } catch {
            return false
        }
    }
    static InvalidateMeeting() {
        TeamsHwndCache.MeetingHwnd := 0
    }
    static InvalidateChat() {
        TeamsHwndCache.ChatHwnd := 0
    }
}

; --- Helper Functions --------------------------------------------------------

; Returns meeting window HWND (integer) or 0. Uses cache when TEAMS_USE_HWND_CACHE.
ResolveTeamsMeetingHwnd() {
    if (TEAMS_USE_HWND_CACHE && TeamsHwndCache.IsValid(TeamsHwndCache.MeetingHwnd)) {
        if TeamsIsMeetingHwnd(TeamsHwndCache.MeetingHwnd)
            return TeamsHwndCache.MeetingHwnd
        TeamsHwndCache.InvalidateMeeting()
    }
    for proc in TEAMS_PROCESSES {
        for hwnd in WinGetList("ahk_exe " proc) {
            if TeamsIsMeetingHwnd(hwnd) {
                if (TEAMS_USE_HWND_CACHE)
                    TeamsHwndCache.MeetingHwnd := hwnd
                return hwnd
            }
        }
    }
    if (TEAMS_USE_HWND_CACHE)
        TeamsHwndCache.InvalidateMeeting()
    return 0
}

ActivateWindowWithRetry(hwnd, attempts := 3, waitMs := 300) {
    if (!hwnd || hwnd <= 0 || !WinExist("ahk_id " hwnd)) {
        try ShowCenteredOverlay(WinGetID("A"), "❌ Error: Target window not found.", 2000, BANNER_ACCENT_ERROR)
        catch {
        }
        return false
    }
    originalState := ""
    try {
        originalState := WinGetMinMax(hwnd)
        if !(originalState = -1 || originalState = 0 || originalState = 1)
            originalState := ""
    } catch {
        originalState := ""
    }
    loop attempts {
        try {
            if (originalState = -1) {
                WinRestore(hwnd)
                Sleep 100
            }
            WinActivate(hwnd)
            if WinWaitActive("ahk_id " hwnd, , waitMs / 1000)
                return true
        } catch {
            try ShowCenteredOverlay(WinGetID("A"), "❌ Error: Target window not found.", 2000, BANNER_ACCENT_ERROR)
        }
        try {
            if (originalState = -1) {
                DllCall("ShowWindow", "Ptr", hwnd, "Int", 9)
                Sleep 100
            }
            DllCall("SetForegroundWindow", "Ptr", hwnd)
            if WinWaitActive("ahk_id " hwnd, , waitMs / 1000)
                return true
        } catch {
            try ShowCenteredOverlay(WinGetID("A"), "❌ Error: Target window not found.", 2000, BANNER_ACCENT_ERROR)
        }
        try {
            DllCall("BringWindowToTop", "Ptr", hwnd)
            Sleep 100
            WinActivate(hwnd)
            if WinWaitActive("ahk_id " hwnd, , waitMs / 1000)
                return true
        } catch {
            try ShowCenteredOverlay(WinGetID("A"), "❌ Error: Target window not found.", 2000, BANNER_ACCENT_ERROR)
        }
        Sleep 200
    }
    return false
}

ActivateTeamsMeetingWindow() {
    hwnd := ResolveTeamsMeetingHwnd()
    if (hwnd <= 0) {
        TeamsHwndCache.InvalidateMeeting()
        ShowCenteredOverlay(WinGetID("A"), "NO MEETING WINDOW FOUND", 3000, BANNER_ACCENT_ERROR)
        return false
    }
    if ActivateWindowWithRetry(hwnd, TEAMS_ACTIVATION_ATTEMPTS, TEAMS_ACTIVATION_WAIT_MS)
        return true
    TeamsHwndCache.InvalidateMeeting()
    ShowCenteredOverlay(WinGetID("A"), "MEETING WINDOW FOUND BUT COULD NOT ACTIVATE", 3000, BANNER_ACCENT_ERROR)
    return false
}

ActivateTeamsChatWindow() {
    activeHwnd := WinExist("A")
    if (activeHwnd && TeamsIsChatHwnd(activeHwnd)) {
        WinActivate(activeHwnd)
        return true
    }
    for proc in TEAMS_PROCESSES {
        for hwnd in WinGetList("ahk_exe " proc) {
            if TeamsIsChatHwnd(hwnd) {
                if (WinExist("ahk_id " hwnd)) {
                    WinActivate(hwnd)
                    return true
                }
            }
        }
    }
    return false
}

; Returns a visible Teams HWND suitable for generic navigation (chat/search), or 0.
ResolveTeamsMainHwnd() {
    for proc in TEAMS_PROCESSES {
        for hwnd in WinGetList("ahk_exe " proc) {
            try {
                title := Trim(WinGetTitle(hwnd))
                if (!title)
                    continue
                if InStr(title, "Sharing control bar |")
                    continue
                if (RegExMatch(title, "i)\| Microsoft Teams") || title = "Microsoft Teams")
                    return hwnd
            } catch {
                continue
            }
        }
    }
    return 0
}

; Phase 2.3: single list-item finder (string or array of strings).
FindListItemByNames(root, nameOrNames) {
    names := Type(nameOrNames) = "Array" ? nameOrNames : [nameOrNames]
    items := root.FindAll(UIA.CreateCondition({ ControlType: "ListItem" }))
    for item in items {
        for text in names {
            if InStr(item.Name, text)
                return item
        }
    }
    return false
}

; Single wait helper; poll interval 150 ms.
WaitListItemByNames(root, nameOrNames, timeout := 3000) {
    start := A_TickCount
    while (A_TickCount - start < timeout) {
        item := FindListItemByNames(root, nameOrNames)
        if item
            return item
        Sleep 150
    }
    return false
}

; --- Standard overlay (uses Utils) -------------------------------------------
ShowCenteredOverlay(hwndTarget, text, duration := 1500, bgColor := BANNER_ACCENT_INTERMEDIATE) {
    ; hwndTarget kept for API compatibility; placement uses foreground monitor (centerOnHwnd 0) after WinActivate patterns.
    StandardLoadingBar_Show(text, bgColor, { passive: true, centerOnHwnd: 0, textWidth: 500, fontSize: 17,
        passiveBgColor: bgColor })
    StandardLoadingBar_Hide(duration)
}

; --- Hotkeys & Functions -----------------------------------------------------

; --- Audio feedback helper ---
PlayMicrophoneBeep() {
    ; Play a single short beep to indicate microphone action (if enabled)
    ScriptSoundBeep(800, 150)
}

; Phase 2.1/2.2: one cache request for toggle buttons; generic state resolver.
TEAMS_TOGGLE_CACHE := UIA.CreateCacheRequest(["Name", "AutomationId"], ["Toggle"])

; Returns state string from mapping, or "unknown". Uses cached UIA (Phase 2.1).
GetTeamsToggleState(hwndTeams, automationId, namePatterns, stateFromToggle, stateFromName, maxRetries := 3) {
    loop maxRetries {
        try {
            root := UIA.ElementFromHandleBuildCache(TEAMS_TOGGLE_CACHE, hwndTeams)
            if !root {
                if A_Index < maxRetries
                    Sleep 150
                continue
            }
            btn := root.FindFirstBuildCache(TEAMS_TOGGLE_CACHE, UIA.CreateCondition({ AutomationId: automationId }))
            if !btn {
                for pattern in namePatterns {
                    btn := root.FindFirstBuildCache(TEAMS_TOGGLE_CACHE, UIA.CreateCondition({ Name: pattern }))
                    if btn
                        break
                }
            }
            if btn {
                try {
                    state := btn.CachedToggleState
                    if (state is "Integer" && stateFromToggle.Has(state))
                        return stateFromToggle[state]
                } catch {
                }
                try {
                    name := btn.CachedName
                    if name
                        for needle, result in stateFromName
                            if InStr(name, needle)
                                return result
                } catch {
                }
            }
        } catch {
            if A_Index < maxRetries
                Sleep 200
        }
    }
    return "unknown"
}

; stateFromToggle: map ToggleState (0/1/2) to label; stateFromName: map Name substring to label (or use Has + InStr).
GetMicrophoneState(hwndTeams, maxRetries := 3) {
    stateFromToggle := Map(UIA.ToggleState.On, "muted", UIA.ToggleState.Off, "unmuted")
    stateFromName := Map(
        "Desativar mudo", "muted", "Desligar microfone", "muted", "Ativar mudo", "unmuted", "Ligar microfone",
        "unmuted",
        "Unmute", "muted", "Turn on microphone", "muted", "Mute", "unmuted", "Turn off microphone", "unmuted")
    return GetTeamsToggleState(hwndTeams, "microphone-button", [
        "Microphone", "Mic", "Mute", "Unmute", "Microfone", "Mudo",
        "Turn on microphone", "Turn off microphone", "Ligar microfone", "Desligar microfone"
    ], stateFromToggle, stateFromName, maxRetries)
}

GetCameraState(hwndTeams, maxRetries := 3) {
    stateFromToggle := Map(UIA.ToggleState.On, "on", UIA.ToggleState.Off, "off")
    stateFromName := Map(
        "Desativar câmera", "on", "Parar vídeo", "on", "Ativar câmera", "off", "Iniciar vídeo", "off",
        "Turn off camera", "on", "Turn camera off", "on", "Stop video", "on",
        "Turn on camera", "off", "Turn camera on", "off", "Start video", "off")
    return GetTeamsToggleState(hwndTeams, "video-button", [
        "Camera", "Video", "Turn on camera", "Turn off camera", "Turn camera on", "Turn camera off",
        "Câmera", "Vídeo", "Ativar câmera", "Desativar câmera", "Start video", "Stop video", "Iniciar vídeo",
        "Parar vídeo"
    ], stateFromToggle, stateFromName, maxRetries)
}

; =============================================================================
; Meeting: Toggle Mute
; Hotkey: Win+Alt+Shift+5
; Original File: Microsoft Teams - meeting shortcuts.ahk
; =============================================================================
#!+5:: {
    ; Check if Teams is closed and prompt to open if needed
    if (!CheckAndOpenOutlookTeams(false, true)) {
        return  ; User cancelled opening Teams
    }

    prev := WinGetID("A")                     ; window you were in
    if !ActivateTeamsMeetingWindow()
        return

    hwndTeams := WinGetID("A")
    ; Get initial state
    initialState := GetMicrophoneState(hwndTeams)

    ; Toggle microphone once
    Send "^+m"
    Sleep 600

    ; Verify the state changed (check only; do not re-toggle)
    finalState := "unknown"
    loop 3 {
        Sleep 250
        finalState := GetMicrophoneState(hwndTeams)
        if (finalState != "unknown" && finalState != initialState)
            break
    }

    ; On success, play single beep and show overlay
    if (finalState != "unknown" && finalState != initialState) {
        PlayMicrophoneBeep()
        WinActivate(prev)
        if finalState = "muted"
            ShowCenteredOverlay(prev, "🔇 MIC MUTED")
        else
            ShowCenteredOverlay(prev, "🔊 MIC UNMUTED")
        return
    }

    ; On failure, show an error banner and do not beep
    WinActivate(prev)
    ShowCenteredOverlay(prev, "❓ MICROPHONE STATE UNKNOWN", 3000)
}

; =============================================================================
; Meeting: Toggle Camera
; Hotkey: Win+Alt+Shift+4
; Original File: Microsoft Teams - meeting shortcuts.ahk
; =============================================================================
#!+4:: {
    ; Check if Teams is closed and prompt to open if needed
    if (!CheckAndOpenOutlookTeams(false, true)) {
        return  ; User cancelled opening Teams
    }

    prev := WinGetID("A")
    if !ActivateTeamsMeetingWindow()
        return

    hwndTeams := WinGetID("A")

    ; Get initial camera state
    initialState := GetCameraState(hwndTeams)

    ; Toggle camera once
    Send "^+o"
    Sleep 600

    ; Verify the state changed (check only; do not re-toggle)
    finalState := "unknown"
    loop 3 {
        Sleep 250
        finalState := GetCameraState(hwndTeams)
        if (finalState != "unknown")
            break
    }

    WinActivate(prev)

    if (finalState = "on" || finalState = "off") {
        PlayMicrophoneBeep()
        if finalState = "on"
            ShowCenteredOverlay(prev, "📷 CAMERA ON")
        else
            ShowCenteredOverlay(prev, "📷 CAMERA OFF")
        return
    }

    ShowCenteredOverlay(prev, "❓ CAMERA STATE UNKNOWN", 3000)
}

; =============================================================================
; Meeting: Toggle Screen Share  (Win Alt Shift T)
; =============================================================================
global g_TeamsSharePollState := 0

Teams_FinishShareToggle(prev, hwndTeams) {
    try {
        if (prev && WinExist("ahk_id " prev))
            WinActivate("ahk_id " prev)
    } catch {
    }
    PlayMicrophoneBeep()
    ShowCenteredOverlay(prev ? prev : hwndTeams, "🖥 SHARING TOGGLED")
}

Teams_SharePollTick() {
    global g_TeamsSharePollState
    st := g_TeamsSharePollState
    if (!IsObject(st)) {
        SetTimer(Teams_SharePollTick, 0)
        return
    }
    try {
        if (li := FindListItemByNames(st.root, st.texts)) {
            SetTimer(Teams_SharePollTick, 0)
            g_TeamsSharePollState := 0
            try li.Invoke()
            catch {
            }
            Teams_FinishShareToggle(st.prev, st.hwndTeams)
            return
        }
    } catch {
    }
    if (A_TickCount >= st.deadline) {
        SetTimer(Teams_SharePollTick, 0)
        g_TeamsSharePollState := 0
        Teams_FinishShareToggle(st.prev, st.hwndTeams)
    }
}

#!+t:: {
    global g_TeamsSharePollState
    ; Check if Teams is closed and prompt to open if needed
    if (!CheckAndOpenOutlookTeams(false, true)) {
        return  ; User cancelled opening Teams
    }

    prev := WinGetID("A")                 ; remember the window you were in
    if !ActivateTeamsMeetingWindow()
        return

    hwndTeams := WinGetID("A")            ; Teams meeting window
    root := UIA.ElementFromHandle(hwndTeams)
    if !root
        return

    windowListTexts := ["Opens list of", "Abre a lista de"]
    listItem := FindListItemByNames(root, windowListTexts)
    if listItem {
        listItem.Invoke()
        Teams_FinishShareToggle(prev, hwndTeams)
        return
    }

    shareBtn := root.FindFirst(UIA.CreateCondition({ AutomationId: "share-button" }))
    if !shareBtn {
        for pattern in ["Share", "Share content", "Share screen", "Start sharing", "Compartilhar",
            "Compartilhar conteúdo", "Compartilhar tela", "Iniciar compartilhamento", "Present", "Present screen",
            "Apresentar", "Apresentar tela"] {
            shareBtn := root.FindFirst(UIA.CreateCondition({ Name: pattern }))
            if shareBtn
                break
        }
    }
    if !shareBtn
        return
    shareBtn.Invoke()

    g_TeamsSharePollState := { root: root, texts: windowListTexts, prev: prev, hwndTeams: hwndTeams, deadline: A_TickCount +
        1500 }
    SetTimer(Teams_SharePollTick, 80)
}

; =============================================================================
; Meeting: Exit Meeting
; Hotkey: Win+Alt+Shift+2
; Original File: Microsoft Teams - meeting shortcuts.ahk
; =============================================================================
#!+2:: {
    ; Check if Teams is closed and prompt to open if needed
    if (!CheckAndOpenOutlookTeams(false, true)) {
        return  ; User cancelled opening Teams
    }

    if !ActivateTeamsMeetingWindow()
        return
    response := MsgBoxYesNo("Are you sure you want to leave the meeting?", "Leave meeting?", "YesNo Icon!")
    if response = "Yes"
        Send "^+h"
}

; =============================================================================
; Activate Chat Window
; Hotkey: Win+Alt+Shift+E
; Original File: Microsoft Teams - meeting shortcuts.ahk
; =============================================================================
#!+E:: {
    ; Check if Teams is closed and prompt to open if needed
    if (!CheckAndOpenOutlookTeams(false, true)) {
        return  ; User cancelled opening Teams
    }

    if !ActivateTeamsChatWindow() {
        RunTeams()
    }
}

; Resolve Teams launch path: env/registry then fallback to ms-teams.exe (Phase 1.4).
ResolveTeamsPath() {
    global IS_WORK_ENVIRONMENT
    ; 1) Environment-based: WindowsApps alias or Start Menu
    localAppData := EnvGet("LOCALAPPDATA")
    if (localAppData) {
        teamsExe := localAppData "\Microsoft\WindowsApps\ms-teams.exe"
        if (FileExist(teamsExe))
            return teamsExe
    }
    appData := EnvGet("APPDATA")
    if (appData) {
        shortcut := appData "\Microsoft\Windows\Start Menu\Programs\Microsoft Teams.lnk"
        if (FileExist(shortcut))
            return shortcut
    }
    ; 2) Registry: current user packages for MSTeams
    try {
        loop reg "HKCU\SOFTWARE\Classes\Local Settings\Software\Microsoft\Windows\CurrentVersion\AppModel\Repository\Packages",
            "K" {
            if InStr(A_LoopRegName, "MSTeams_") && InStr(A_LoopRegName, "8wekyb3d8bbwe") {
                basePath := "C:\Program Files\WindowsApps\" A_LoopRegName "\ms-teams.exe"
                if (FileExist(basePath))
                    return basePath
            }
        }
    } catch {
    }
    ; 3) Fallback: protocol or executable alias
    return "ms-teams:"
}

RunTeams() {
    path := ResolveTeamsPath()
    try {
        if (path = "ms-teams:")
            Run "ms-teams:"
        else
            Run path
    } catch {
        Run "ms-teams.exe"
    }
}

; =============================================================================
; Activate Meeting Window
; Hotkey: Win+Alt+Shift+3
; Original File: Microsoft Teams - meeting shortcuts.ahk
; =============================================================================
#!+3:: {
    ; Check if Teams is closed and prompt to open if needed
    if (!CheckAndOpenOutlookTeams(false, true)) {
        return  ; User cancelled opening Teams
    }

    if !ActivateTeamsMeetingWindow()
        ShowCenteredOverlay(WinGetID("A"), "⚠ NO ACTIVE MEETING WINDOW", 3000, BANNER_ACCENT_ERROR)
}

; =============================================================================
; Start New Conversation
; Hotkey: Win+Alt+Shift+R
; 1× = WhatsApp jump to chat; 2× within 500ms = Teams jump to chat
; Modal opens immediately on tap 1 (WhatsApp) and switches in-place to Teams on tap 2.
; Original File: Microsoft Teams - New conversation.ahk
; =============================================================================
global Teams_R_DoubleTapArmed := false
global Teams_R_LastPressTick := 0
global Teams_R_DoubleTapThresholdMs := 500
global Teams_R_DoubleTapTimer := 0

class Teams_R_DoubleTapTimerObj {
    static OnSingleTapTimeout() {
        global Teams_R_DoubleTapArmed, Teams_R_DoubleTapTimer, Teams_R_LastPressTick
        global g_ChatFavGui, g_ChatFavGuiHwnd, g_ChatFavAppKey
        if (!Teams_R_DoubleTapArmed)
            return
        Teams_R_DoubleTapArmed := false
        Teams_R_LastPressTick := 0
        Teams_R_DoubleTapTimer := 0
        if (g_ChatFavGuiHwnd && DllCall("IsWindow", "ptr", g_ChatFavGuiHwnd) && g_ChatFavAppKey = "WhatsApp") {
            try g_ChatFavGui.Title := "Jump to Chat — WhatsApp"
            catch {
            }
        }
    }
}

global g_ChatFavGui := 0
global g_ChatFavGuiHwnd := 0
global g_ChatFavEditCtrl := 0
global g_ChatFavPromptCtrl := 0
global g_ChatFavRowCtrls := []
global g_ChatFavAppKey := ""
global g_ChatFavAppLabel := ""
global g_ChatFavTeamsWasClosed := false
global g_ChatFavFocusGuardTimer := 0

ChatFav_IniPath() {
    return A_ScriptDir . "\assets\data\chat_favorites.ini"
}

ChatFav_Load(appKey) {
    ini := ChatFav_IniPath()
    favs := []
    loop 5 {
        val := ""
        if FileExist(ini) {
            try val := Trim(IniRead(ini, appKey, String(A_Index), ""))
            catch {
                val := ""
            }
        }
        favs.Push(val)
    }
    return favs
}

ChatFav_Save(appKey, slot, name) {
    ini := ChatFav_IniPath()
    SplitPath ini, , &dir
    if (dir != "" && !DirExist(dir))
        DirCreate(dir)
    IniWrite(Trim(name), ini, appKey, String(slot))
}

ChatFav_ShouldInterceptDigit(*) {
    global g_ChatFavGuiHwnd, g_ChatFavEditCtrl
    if (!g_ChatFavGuiHwnd || !WinActive("ahk_id " g_ChatFavGuiHwnd))
        return false
    if (!IsObject(g_ChatFavEditCtrl))
        return false
    try return (Trim(g_ChatFavEditCtrl.Value) = "")
    catch {
        return false
    }
}

ChatFav_IsPickerActive(*) {
    global g_ChatFavGuiHwnd
    return (g_ChatFavGuiHwnd && WinActive("ahk_id " g_ChatFavGuiHwnd))
}

ChatFav_RefreshRows() {
    global g_ChatFavAppKey, g_ChatFavRowCtrls
    favs := ChatFav_Load(g_ChatFavAppKey)
    loop 5 {
        if (A_Index <= g_ChatFavRowCtrls.Length && IsObject(g_ChatFavRowCtrls[A_Index])) {
            lbl := (favs[A_Index] != "") ? favs[A_Index] : "(empty — Shift+" . A_Index . " to set)"
            g_ChatFavRowCtrls[A_Index].Text := "[" . A_Index . "]  " . lbl
        }
    }
}

ChatFav_EditSlot(slot, *) {
    global g_ChatFavAppKey, g_ChatFavGui, g_ChatFavGuiHwnd
    if (!g_ChatFavGuiHwnd)
        return
    favs := ChatFav_Load(g_ChatFavAppKey)
    cur := favs[slot]
    try g_ChatFavGui.Opt("-AlwaysOnTop")
    catch {
    }
    ib := InputBox("Enter favorite #" . slot . " for " . g_ChatFavAppKey . " (leave blank to clear):",
        "Edit Favorite #" . slot, , cur)
    try g_ChatFavGui.Opt("+AlwaysOnTop")
    catch {
    }
    if (ib.Result = "Cancel") {
        try WinActivate("ahk_id " g_ChatFavGuiHwnd)
        catch {
        }
        return
    }
    ChatFav_Save(g_ChatFavAppKey, slot, Trim(ib.Value))
    ChatFav_RefreshRows()
    try WinActivate("ahk_id " g_ChatFavGuiHwnd)
    catch {
    }
}

ChatFav_PickSlot(slot, *) {
    global g_ChatFavAppKey
    favs := ChatFav_Load(g_ChatFavAppKey)
    name := favs[slot]
    if (name = "") {
        ChatFav_EditSlot(slot)
        favs := ChatFav_Load(g_ChatFavAppKey)
        name := favs[slot]
        if (name = "")
            return
    }
    ChatFav_Finish(name)
}

ChatFav_SetHotkeys(enable) {
    try {
        HotIf(ChatFav_ShouldInterceptDigit)
        loop 5 {
            n := A_Index
            if (enable)
                Hotkey(String(n), ChatFav_PickSlot.Bind(n), "On")
            else
                try Hotkey(String(n), "Off")
        }
        HotIf(ChatFav_IsPickerActive)
        loop 5 {
            n := A_Index
            if (enable)
                Hotkey("+" . n, ChatFav_EditSlot.Bind(n), "On")
            else
                try Hotkey("+" . n, "Off")
        }
    } finally {
        try HotIf()
        catch {
        }
    }
}

ChatFav_FocusGuard(*) {
    global g_ChatFavGuiHwnd
    if (!g_ChatFavGuiHwnd || !DllCall("IsWindow", "ptr", g_ChatFavGuiHwnd))
        return
    ; If Teams finishes launching in parallel and steals focus, keep the picker on top.
    if (WinActive("ahk_exe ms-teams.exe") && !WinActive("Edit Favorite #")) {
        try WinActivate("ahk_id " g_ChatFavGuiHwnd)
        catch {
        }
    }
}

ChatFav_Cleanup() {
    global g_ChatFavGui, g_ChatFavGuiHwnd, g_ChatFavEditCtrl, g_ChatFavPromptCtrl, g_ChatFavRowCtrls
    global g_ChatFavFocusGuardTimer, g_ChatFavTeamsWasClosed
    if (g_ChatFavFocusGuardTimer) {
        SetTimer(g_ChatFavFocusGuardTimer, 0)
        g_ChatFavFocusGuardTimer := 0
    }
    ChatFav_SetHotkeys(false)
    g_ChatFavGuiHwnd := 0
    g_ChatFavEditCtrl := 0
    g_ChatFavPromptCtrl := 0
    g_ChatFavRowCtrls := []
    g_ChatFavTeamsWasClosed := false
    if (IsObject(g_ChatFavGui)) {
        try g_ChatFavGui.Destroy()
        catch {
        }
    }
    g_ChatFavGui := 0
}

ChatFav_Finish(result) {
    global g_ChatFavAppKey, g_ChatFavTeamsWasClosed
    global Teams_R_DoubleTapArmed, Teams_R_LastPressTick, Teams_R_DoubleTapTimer

    if (Teams_R_DoubleTapTimer) {
        SetTimer(Teams_R_DoubleTapTimer, 0)
        Teams_R_DoubleTapTimer := 0
    }
    Teams_R_DoubleTapArmed := false
    Teams_R_LastPressTick := 0

    appKey := g_ChatFavAppKey
    teamsWasClosed := g_ChatFavTeamsWasClosed
    ; Grant foreground handoff permission before destroying the picker GUI.
    try DllCall("AllowSetForegroundWindow", "UInt", 0xFFFFFFFF)
    catch {
    }
    ChatFav_Cleanup()

    contact := Trim(result)
    if (contact = "")
        return
    if (appKey = "Teams")
        SetTimer((*) => Teams_ExecuteJump(contact, teamsWasClosed), -1)
    else
        SetTimer((*) => WhatsApp_ExecuteJump(contact), -1)
}

ChatFav_ShowPicker(appLabel, appKey, showTapHint := false) {
    global g_ChatFavGui, g_ChatFavGuiHwnd, g_ChatFavEditCtrl, g_ChatFavPromptCtrl, g_ChatFavRowCtrls
    global g_ChatFavAppKey, g_ChatFavAppLabel, g_ChatFavTeamsWasClosed, g_ChatFavFocusGuardTimer

    ChatFav_Cleanup()

    g_ChatFavAppKey := appKey
    g_ChatFavAppLabel := appLabel
    g_ChatFavTeamsWasClosed := false
    g_ChatFavRowCtrls := []

    title := "Jump to Chat — " . appLabel . (showTapHint ? "  (tap again → Teams)" : "")
    g := Gui("+AlwaysOnTop +ToolWindow", title)
    g.SetFont("s10", "Segoe UI")
    g.BackColor := "1E1E1E"
    g.MarginX := 16
    g.MarginY := 12

    g.SetFont("s10 cWhite", "Segoe UI")
    promptCtrl := g.Add("Text", "w380", "Enter a " . appLabel . " contact name, or press 1–5 for a favorite:")
    g.SetFont("s11 cBlack", "Segoe UI")
    ed := g.Add("Edit", "w380 vContactInput")

    g.SetFont("s10 cF1C40F Bold", "Segoe UI")
    g.Add("Text", "w380 y+10", "Favorites (1–5 jump  ·  Shift+1–5 edit)")
    g.SetFont("s10 cE0E0E0 Norm", "Segoe UI")

    favs := ChatFav_Load(appKey)
    loop 5 {
        idx := A_Index
        lbl := (favs[idx] != "") ? favs[idx] : "(empty — Shift+" . idx . " to set)"
        row := g.Add("Text", "w380 h24 y+4 Background2A2A2A +0x200", "  [" . idx . "]  " . lbl)
        row.OnEvent("Click", ChatFav_PickSlot.Bind(idx))
        g_ChatFavRowCtrls.Push(row)
    }

    btnOk := g.Add("Button", "Default w90 y+12", "Go")
    btnCancel := g.Add("Button", "x+8 w90", "Cancel")

    onSubmit := (*) => ChatFav_Finish(ed.Value)
    onCancel := (*) => ChatFav_Finish("")
    btnOk.OnEvent("Click", onSubmit)
    btnCancel.OnEvent("Click", onCancel)
    g.OnEvent("Close", onCancel)
    g.OnEvent("Escape", onCancel)

    g_ChatFavGui := g
    g_ChatFavEditCtrl := ed
    g_ChatFavPromptCtrl := promptCtrl
    g.Show("AutoSize Center")
    g_ChatFavGuiHwnd := g.Hwnd
    ed.Focus()
    ChatFav_SetHotkeys(true)
    if (appKey = "WhatsApp")
        SetTimer((*) => ChatFav_PrewarmWhatsApp(), -1)

    g_ChatFavFocusGuardTimer := ChatFav_FocusGuard
    SetTimer(g_ChatFavFocusGuardTimer, 50)
}

ChatFav_SwitchToTeams() {
    global g_ChatFavGui, g_ChatFavGuiHwnd, g_ChatFavEditCtrl, g_ChatFavPromptCtrl
    global g_ChatFavAppKey, g_ChatFavAppLabel

    if (!g_ChatFavGuiHwnd || !DllCall("IsWindow", "ptr", g_ChatFavGuiHwnd)) {
        ChatFav_ShowPicker("Teams", "Teams", false)
        SetTimer((*) => ChatFav_PrewarmTeams(), -1)
        return
    }

    g_ChatFavAppKey := "Teams"
    g_ChatFavAppLabel := "Teams"
    try g_ChatFavGui.Title := "Jump to Chat — Teams"
    catch {
    }
    if (IsObject(g_ChatFavPromptCtrl)) {
        try g_ChatFavPromptCtrl.Text := "Enter a Teams contact name, or press 1–5 for a favorite:"
        catch {
        }
    }
    ChatFav_RefreshRows()
    try WinActivate("ahk_id " g_ChatFavGuiHwnd)
    catch {
    }
    if (IsObject(g_ChatFavEditCtrl)) {
        try g_ChatFavEditCtrl.Focus()
        catch {
        }
    }
    SetTimer((*) => ChatFav_PrewarmTeams(), -1)
}

Teams_RunDesktopJump(contact, forceColdStart := false) {
    clipSaved := ClipboardAll()
    StandardLoadingBar_Show("⏳ Teams: jumping to " . contact . "…", BANNER_ACCENT_INTERMEDIATE)
    try {
        if (TeamsJumpToChat(contact, false, forceColdStart)) {
            hwnd := TeamsJump_ResolveChatHwnd()
            if (hwnd > 0)
                TeamsJump_ActivateWindowWithRetry(hwnd, 2, 250)
        }
    } finally {
        StandardLoadingBar_Hide(0)
        A_Clipboard := clipSaved
        if (ClipWait(1)) {
        }
    }
}

ChatFav_PrewarmTeams() {
    global g_ChatFavTeamsWasClosed
    if (ChatCDP_IsEnabled("teams"))
        return
    hasVisibleMain := (TeamsJump_ResolveMainHwnd() > 0)
    g_ChatFavTeamsWasClosed := !TeamsJump_IsProcessRunning() || !hasVisibleMain
    if (!TeamsJump_IsProcessRunning())
        CheckAndOpenOutlookTeams(false, true, 0)
    else if (!hasVisibleMain)
        TeamsJump_WakeOrLaunch(false)
}

ChatFav_PrewarmWhatsApp() {
    if (ChatCDP_IsEnabled("whatsapp") && !ChatCDP_IsAppTabOpen("whatsapp"))
        ChatCDP_EnsureAppOpenAsync("whatsapp")
}

Teams_ExecuteJump(contact, teamsWasClosed := false) {
    if (contact = "")
        return
    if (ChatCDP_IsEnabled("teams")) {
        StandardLoadingBar_Show("⏳ Teams: jumping to " . contact . "…", BANNER_ACCENT_INTERMEDIATE)
        res := ChatCDP_Jump("teams", contact, "", "", false, true)
        StandardLoadingBar_Hide(0)
        if (!res.ok)
            ChatCDP_NotifyError("teams", res.error)
        return
    }
    if (!CheckAndOpenOutlookTeams(false, true, 0))
        return
    Teams_RunDesktopJump(contact, teamsWasClosed)
}

WhatsApp_DebugLog(msg) {
    try {
        logPath := A_Temp . "\whatsapp_cdp_jump.log"
        if (FileExist(logPath) && FileGetSize(logPath) > 262144)
            try FileDelete(logPath)
        ts := FormatTime(, "yyyy-MM-dd HH:mm:ss") . "." . Format("{:03}", Mod(A_TickCount, 1000))
        FileAppend(ts . " | AHK | " . msg . "`n", logPath, "UTF-8")
    } catch {
    }
}

global g_WhatsAppPendingJump := 0
global g_WhatsAppPendingJumpTimer := 0

WhatsApp_CleanupTempFiles(tempFiles) {
    if (!IsObject(tempFiles))
        return
    for tmp in tempFiles {
        try {
            if (FileExist(tmp))
                FileDelete(tmp)
        } catch {
        }
    }
}

WhatsApp_ClearPendingJump(deleteTempFiles := true) {
    global g_WhatsAppPendingJump, g_WhatsAppPendingJumpTimer
    if (g_WhatsAppPendingJumpTimer) {
        SetTimer(g_WhatsAppPendingJumpTimer, 0)
        g_WhatsAppPendingJumpTimer := 0
    }
    if (deleteTempFiles && IsObject(g_WhatsAppPendingJump) && g_WhatsAppPendingJump.HasProp("tempFiles"))
        WhatsApp_CleanupTempFiles(g_WhatsAppPendingJump.tempFiles)
    g_WhatsAppPendingJump := 0
}

WhatsApp_RunCdpJumpNow(job) {
    tJump := A_TickCount
    if (job.selfSend)
        StandardLoadingBar_Show("⏳ Opening '" . job.contact . "' & sending…", BANNER_ACCENT_INTERMEDIATE)
    else
        StandardLoadingBar_Show("⏳ WhatsApp: jumping to " . job.contact . "…", BANNER_ACCENT_INTERMEDIATE)
    res := { ok: false, error: "CDP failed" }
    try res := ChatCDP_Jump("whatsapp", job.contact, job.clipText, job.filePaths, job.selfSend, !job.selfSend)
    finally {
        WhatsApp_CleanupTempFiles(job.tempFiles)
        StandardLoadingBar_Hide(0)
    }
    WhatsApp_DebugLog("ChatCDP_Jump done ok=" . (res.ok ? "1" : "0") . " err=" . res.error .
    " elapsedMs=" . (A_TickCount - tJump) . " totalMs=" . (A_TickCount - job.startedAt))
    if (res.ok) {
        if (job.selfSend)
            ShowCenteredOverlay_Utils("✅ Message sent in WhatsApp (CDP)", 1500, BANNER_ACCENT_SUCCESS)
    } else {
        ChatCDP_NotifyError("whatsapp", res.error)
    }
}

WhatsApp_PendingBannerText(job, elapsedSec) {
    verb := job.tabOpen ? "Waiting for WhatsApp Web" : "Opening WhatsApp Web"
    return "⏳ " . verb . " (" . elapsedSec . "s) — will jump to '" . job.contact . "'…"
}

WhatsApp_StartPendingJump(contact, selfSend, clipText, filePaths, tempFiles, initialStage := "") {
    global g_WhatsAppPendingJump, g_WhatsAppPendingJumpTimer
    WhatsApp_ClearPendingJump(true)
    tabOpen := (initialStage = "syncing" || initialStage = "loading") || ChatCDP_IsAppTabOpen("whatsapp")
    g_WhatsAppPendingJump := {
        contact: contact,
        selfSend: selfSend,
        clipText: clipText,
        filePaths: filePaths,
        tempFiles: tempFiles,
        tabOpen: tabOpen,
        startedAt: A_TickCount,
        deadline: A_TickCount + 120000,
        inTick: false,
        lastBannerText: "",
        lastLoggedStage: ""
    }
    if (!tabOpen)
        ChatCDP_EnsureAppOpenAsync("whatsapp")
    initialBanner := WhatsApp_PendingBannerText(g_WhatsAppPendingJump, 0)
    g_WhatsAppPendingJump.lastBannerText := initialBanner
    g_WhatsAppPendingJump.lastLoggedStage := initialStage
    StandardLoadingBar_Show(initialBanner,
    BANNER_ACCENT_INTERMEDIATE, { passive: true, noActivate: true, maxDurationMs: 130000 })
    g_WhatsAppPendingJumpTimer := WhatsApp_PollPendingJump
    SetTimer(g_WhatsAppPendingJumpTimer, 700)
}

WhatsApp_PollPendingJump() {
    global g_WhatsAppPendingJump, g_StandardLoadingBarGui
    job := g_WhatsAppPendingJump
    if (!IsObject(job)) {
        WhatsApp_ClearPendingJump(false)
        return
    }
    if (job.inTick)
        return
    job.inTick := true
    try {
        elapsedSec := Max(0, Round((A_TickCount - job.startedAt) / 1000))
        bannerText := WhatsApp_PendingBannerText(job, elapsedSec)
        if (!IsObject(g_StandardLoadingBarGui)) {
            StandardLoadingBar_Show(bannerText,
            BANNER_ACCENT_INTERMEDIATE, { passive: true, noActivate: true, maxDurationMs: 130000 })
            job.lastBannerText := bannerText
        } else if (bannerText != job.lastBannerText) {
            StandardLoadingBar_Update(bannerText)
            job.lastBannerText := bannerText
        }

        st := ChatCDP_WhatsAppReady(2500)
        if (!IsObject(g_WhatsAppPendingJump) || g_WhatsAppPendingJump != job)
            return

        stageKey := st.ok ? st.stage : ("err:" . st.error)
        if (stageKey != job.lastLoggedStage) {
            job.lastLoggedStage := stageKey
            WhatsApp_DebugLog("PendingJump stage=" . stageKey . " tabOpen=" . (job.tabOpen ? "1" : "0") . " elapsed=" . elapsedSec . "s")
        }

        if (st.authRequired) {
            WhatsApp_ClearPendingJump(true)
            StandardLoadingBar_Hide(0)
            WhatsApp_DebugLog("PendingJump aborted: AUTH_REQUIRED after " . elapsedSec . "s")
            ChatCDP_NotifyError("whatsapp", "AUTH_REQUIRED")
            return
        }

        if (st.ok && st.ready) {
            WhatsApp_ClearPendingJump(false)
            WhatsApp_DebugLog("PendingJump ready after " . elapsedSec . "s contact=" . job.contact)
            WhatsApp_RunCdpJumpNow(job)
            return
        }

        if (st.ok && (st.stage = "syncing" || st.stage = "loading"))
            job.tabOpen := true
        else if (st.stage = "cdp_down" || st.stage = "tab_missing") {
            job.tabOpen := false
            ChatCDP_EnsureAppOpenAsync("whatsapp")
        } else if (!job.tabOpen && ChatCDP_IsAppTabOpen("whatsapp")) {
            job.tabOpen := true
        }

        if (A_TickCount >= job.deadline) {
            WhatsApp_ClearPendingJump(true)
            StandardLoadingBar_Hide(0)
            WhatsApp_DebugLog("PendingJump timed out after " . elapsedSec . "s contact=" . job.contact)
            ChatCDP_NotifyError("whatsapp", "WHATSAPP_SEARCH_NOT_FOUND")
        }
    } finally {
        job.inTick := false
    }
}

WhatsApp_ExecuteJump(contact) {
    if (contact = "")
        return
    useCdp := ChatCDP_IsEnabled("whatsapp")
    WhatsApp_DebugLog("ExecuteJump start contact=" . contact . " useCdp=" . (useCdp ? "1" : "0"))
    if (useCdp) {
        isSelf := D2C_WhatsAppIsSelfContact(contact)
        selfSend := false
        clipText := ""
        filePaths := []
        tempFiles := []
        if (isSelf) {
            if (AiCompanion_GetClipboardPastePayload()) {
                if (D2C_WhatsAppSelfPaste_Confirm()) {
                    StandardLoadingBar_Show("⏳ [2/3] Staging clipboard for '" . contact . "'…", BANNER_ACCENT_INTERMEDIATE)
                    staged := AiCompanion_StageClipboardForCdp(&clipText, &tempFiles)
                    filePaths := (staged != false) ? staged : []
                    if (staged = false || (clipText = "" && filePaths.Length = 0)) {
                        WhatsApp_CleanupTempFiles(tempFiles)
                        StandardLoadingBar_Hide(0)
                        WhatsApp_DebugLog("Aborted: clipboard empty after stage")
                        ShowCenteredOverlay_Utils("⚠ Clipboard is empty — nothing to send.", 2200, BANNER_ACCENT_ERROR)
                        return
                    }
                    selfSend := true
                    WhatsApp_DebugLog("Staged textLen=" . StrLen(clipText) . " files=" . filePaths.Length)
                } else {
                    WhatsApp_DebugLog("Self-paste skipped: jumping to chat without paste")
                }
            } else {
                WhatsApp_DebugLog("Self-chat with empty clipboard: jumping to chat without paste")
            }
        }

        readyState := ChatCDP_WhatsAppReady(2500)
        WhatsApp_DebugLog("Ready check ok=" . (readyState.ok ? "1" : "0") . " ready=" . (readyState.ready ? "1" : "0") .
        " stage=" . readyState.stage . (readyState.error != "" ? " err=" . readyState.error : ""))
        if (readyState.authRequired) {
            WhatsApp_CleanupTempFiles(tempFiles)
            StandardLoadingBar_Hide(0)
            ChatCDP_NotifyError("whatsapp", "AUTH_REQUIRED")
            return
        }
        job := {
            contact: contact,
            selfSend: selfSend,
            clipText: clipText,
            filePaths: filePaths,
            tempFiles: tempFiles,
            startedAt: A_TickCount
        }
        if (readyState.ok && readyState.ready) {
            WhatsApp_ClearPendingJump(true)
            WhatsApp_RunCdpJumpNow(job)
            return
        }
        WhatsApp_StartPendingJump(contact, selfSend, clipText, filePaths, tempFiles, readyState.stage)
        return
    }
    ; Full clipboard (text, image, or other formats) captured before search overwrites it.
    clipSaved := ClipboardAll()
    hasClipPayload := AiCompanion_GetClipboardPastePayload()
    sentSelf := false
    try {
        if (!WhatsAppJumpToChat(contact))
            return
        if (!D2C_WhatsAppIsSelfContact(contact))
            return
        WhatsAppJump_HideLoading()
        if (!hasClipPayload)
            return
        if (!D2C_WhatsAppSelfPaste_Confirm())
            return
        if (!D2C_WhatsAppPastePayload(clipSaved, true))
            return
        sentSelf := true
    } finally {
        try A_Clipboard := clipSaved
        if (ClipWait(1, 1)) {
        }
        if (sentSelf)
            ShowCenteredOverlay_Utils("✅ Message sent in WhatsApp", 1500, BANNER_ACCENT_SUCCESS)
    }
}

#!+r:: {
    global Teams_R_DoubleTapArmed, Teams_R_LastPressTick, Teams_R_DoubleTapThresholdMs,
        Teams_R_DoubleTapTimer, g_ChatFavGuiHwnd, g_ChatFavEditCtrl

    now := A_TickCount
    elapsed := (Teams_R_LastPressTick > 0) ? (now - Teams_R_LastPressTick) : 9999

    if (Teams_R_DoubleTapArmed && elapsed >= 0 && elapsed < Teams_R_DoubleTapThresholdMs) {
        Teams_R_DoubleTapArmed := false
        Teams_R_LastPressTick := 0
        if (Teams_R_DoubleTapTimer) {
            SetTimer(Teams_R_DoubleTapTimer, 0)
            Teams_R_DoubleTapTimer := 0
        }
        ChatFav_SwitchToTeams()
        return
    }

    if (g_ChatFavGuiHwnd && DllCall("IsWindow", "ptr", g_ChatFavGuiHwnd)) {
        try WinActivate("ahk_id " g_ChatFavGuiHwnd)
        catch {
        }
        if (IsObject(g_ChatFavEditCtrl)) {
            try g_ChatFavEditCtrl.Focus()
            catch {
            }
        }
        return
    }

    if (Teams_R_DoubleTapTimer) {
        SetTimer(Teams_R_DoubleTapTimer, 0)
        Teams_R_DoubleTapTimer := 0
    }
    ChatFav_ShowPicker("WhatsApp", "WhatsApp", true)
    Teams_R_LastPressTick := A_TickCount
    Teams_R_DoubleTapArmed := true
    Teams_R_DoubleTapTimer := ObjBindMethod(Teams_R_DoubleTapTimerObj, "OnSingleTapTimeout")
    SetTimer(Teams_R_DoubleTapTimer, -Teams_R_DoubleTapThresholdMs)
}
