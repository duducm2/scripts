; =============================================================================
; Shift keys module: outlook_helpers_01.ahk
; Outlook helper functions (part 1)
; Extracted verbatim from Shift keys.ahk; loaded via #include into the
; Shift keys.ahk process, which remains the entry point / source of truth.
; =============================================================================

;-------------------------------------------------------------------
; Outlook Shortcuts
;-------------------------------------------------------------------

; #HotIf UIA answers, keyed by the foreground window and its title.
; Selecting another message changes the title and drops the entry.
global g_OutlookHotIfCache := Map()

OutlookHotIf_Cached(slot, hwnd, title, &out) {
    global g_OutlookHotIfCache
    if (!hwnd || !g_OutlookHotIfCache.Has(slot))
        return false
    entry := g_OutlookHotIfCache[slot]
    if (entry["hwnd"] != hwnd || entry["title"] != title)
        return false
    out := entry["result"]
    return true
}

OutlookHotIf_Store(slot, hwnd, title, result) {
    global g_OutlookHotIfCache
    g_OutlookHotIfCache[slot] := Map("hwnd", hwnd, "title", title, "result", !!result)
}

; Runs probe once per hwnd+title. TargetError means the control is absent.
; Other failures are not cached, so the next keypress can retry.
OutlookHotIf_Probe(slot, probe) {
    hwnd := WinExist("A")
    title := SafeWinGetTitle()
    cached := false
    if OutlookHotIf_Cached(slot, hwnd, title, &cached)
        return cached
    try {
        found := !!probe.Call(hwnd)
        OutlookHotIf_Store(slot, hwnd, title, found)
        return found
    } catch TargetError {
        OutlookHotIf_Store(slot, hwnd, title, false)
        return false
    } catch {
        return false
    }
}

IsOutlookMessageActive() {
    return (WinActive("ahk_exe OUTLOOK.EXE") || WinActive("ahk_exe olk.exe"))
    && RegExMatch(SafeWinGetTitle(), "i) - Message \(")
}

IsOutlookAppointmentActive() {
    ; Classic Outlook inspector windows use titles like " - Appointment/Meeting/Event".
    ; New Outlook editors often use titles like "New event - Outlook" and run under OUTLOOK.EXE or olk.exe.
    if !(WinActive("ahk_exe OUTLOOK.EXE") || WinActive("ahk_exe olk.exe"))
        return false

    t := SafeWinGetTitle()
    if RegExMatch(t, "i)(Appointment|Meeting|Event)")
        return true

    ; New Outlook: detect by UIA presence of the title field.
    if !IsNewOutlookActive()
        return false

    return OutlookHotIf_Probe("appointment", OutlookAppointment_ProbeTitleField)
}

OutlookAppointment_ProbeTitleField(hwnd) {
    global EFF_OUTLOOK_HOTIF_DEDUP
    root := UIA.ElementFromHandle(hwnd)
    if (IsSet(EFF_OUTLOOK_HOTIF_DEDUP) && EFF_OUTLOOK_HOTIF_DEDUP) {
        ; ControlType: "Edit" and Type: 50004 are identical in UIA; combine with AutomationId 4100 in 1 pass.
        condTitleEdit := UIA.CreateAndCondition(
            UIA.CreatePropertyCondition(UIA.Property.Name, "Add title"),
            UIA.CreatePropertyCondition(UIA.Property.ControlType, UIA.Type.Edit)
        )
        condAid := UIA.CreatePropertyCondition(UIA.Property.AutomationId, "4100")
        if root.FindFirst(UIA.CreateOrCondition(condTitleEdit, condAid))
            return true
        return false
    }
    if root.FindFirst({ Name: "Add title", ControlType: "Edit" })
        return true
    if root.FindFirst({ Name: "Add title", Type: 50004 })
        return true
    if root.FindFirst({ AutomationId: "4100" })
        return true
    return false
}

IsOutlookReminderActive() {
    return (WinActive("ahk_exe OUTLOOK.EXE") || WinActive("ahk_exe olk.exe"))
    && RegExMatch(SafeWinGetTitle(), "i)Reminders?")
}

IsOutlookComposeActive() {
    global EFF_OUTLOOK_HOTIF_DEDUP
    ; New Outlook compose runs inside the main window and doesn't match the classic " - Message (" title.
    if !IsNewOutlookActive()
        return false
    try {
        root := UIA.ElementFromHandle(WinExist("A"))
        if (IsSet(EFF_OUTLOOK_HOTIF_DEDUP) && EFF_OUTLOOK_HOTIF_DEDUP) {
            ; Single tree traversal across all three compose toolbar AutomationIds before Subject+Body fallback.
            c1 := UIA.CreatePropertyCondition(UIA.Property.AutomationId, "popoutCompose")
            c2 := UIA.CreatePropertyCondition(UIA.Property.AutomationId, "discardCompose")
            c3 := UIA.CreatePropertyCondition(UIA.Property.AutomationId, "splitButton-ram0__primaryActionButton")
            if root.FindFirst(UIA.CreateOrCondition(UIA.CreateOrCondition(c1, c2), c3))
                return true
            if root.FindFirst({ Name: "Subject", ControlType: "Edit" }) && root.FindFirst({ Name: "Message body",
                ControlType: "Edit" })
                return true
            return false
        }
        ; Prefer compose-only anchors seen in outlook-mail.md compose capture.
        if root.FindFirst({ AutomationId: "popoutCompose" })
            return true
        if root.FindFirst({ AutomationId: "discardCompose" })
            return true
        if root.FindFirst({ AutomationId: "splitButton-ram0__primaryActionButton" }) ; Send
            return true
        ; Fallback: presence of the compose Subject edit (MSG_*_SUBJECT) + Message body edit
        if root.FindFirst({ Name: "Subject", ControlType: "Edit" }) && root.FindFirst({ Name: "Message body",
            ControlType: "Edit" })
            return true
    } catch {
    }
    return false
}

IsOutlookMainActive() {
    if !(WinActive("ahk_exe OUTLOOK.EXE") || WinActive("ahk_exe olk.exe"))
        return false
    t := SafeWinGetTitle()
    cls := SafeWinGetClass()
    ; Exclude inspectors and reminders
    if RegExMatch(t, "i) - Message \(")
        return false
    if RegExMatch(t, "i)(Appointment|Meeting|Event)")
        return false
    if RegExMatch(t, "i)^New event")
        return false
    if RegExMatch(t, "i)Reminder")
        return false
    ; Prefer the New Outlook shell window.
    if (cls != "" && InStr(cls, "Outlook Host"))
        return true
    if (t != "" && InStr(t, " - Outlook"))
        return true
    return true
}

Outlook_ActivateMainWindow() {
    ; Bring the main Outlook shell (Mail/Calendar) to front.
    try {
        wins := WinGetList("ahk_class Outlook Host")
        for hwnd in wins {
            t := ""
            try t := WinGetTitle("ahk_id " hwnd)
            if RegExMatch(t, "i)^(Mail|Calendar) - .* - Outlook") {
                try WinActivate("ahk_id " hwnd)
                try WinWaitActive("ahk_id " hwnd, , 1)
                return hwnd
            }
        }
    } catch {
    }
    ; Fallback: best-effort activate any Outlook process window.
    try {
        if WinExist("ahk_exe olk.exe")
            return WinActivate("ahk_exe olk.exe")
    } catch {
    }
    try {
        if WinExist("ahk_exe OUTLOOK.EXE")
            return WinActivate("ahk_exe OUTLOOK.EXE")
    } catch {
    }
    return 0
}

Outlook_FocusMainSearch() {
    Outlook_ActivateMainWindow()
    if OutlookMail_TrySaved("Search", true)
        return true
    return OutlookFocusFirst([{ AutomationId: "topSearchInput", ControlType: "ComboBox" }, { AutomationId: "topSearchInput" }])
}

Outlook_SwitchToMail() {
    Outlook_ActivateMainWindow()
    if OutlookMail_TrySaved("Mail")
        return true
    ; Left-rail toggle (see outlook-mail.md): Chromium tree via OutlookMail_* â€” not OutlookClickFirst (ElementFromHandle misses WebView2).
    return OutlookMail_ClickFirst([{ AutomationId: "ddea774c-382b-47d7-aab5-adc2139a802b", ControlType: "Button" }, { Name: "Mail",
        ControlType: "Button" }, { Name: "Mail", Type: 50000 }
    ])
}

Outlook_SwitchToCalendar() {
    Outlook_ActivateMainWindow()
    if OutlookMail_TrySaved("Calendar")
        return true
    return OutlookMail_ClickFirst([{ AutomationId: "8cbeb86f-83e1-43b5-aaba-cd3514322f0b", ControlType: "Button" }, { Name: "Calendar",
        ControlType: "Button" }, { Name: "Calendar", Type: 50000 }
    ])
}

Outlook_IsCalendarViewActive() {
    if IsNewOutlookActive() {
        try {
            root := OutlookMail_RootElement()
            if root {
                searchRoot := root
                try {
                    r := root.FindFirst({ Name: "left-rail-appbar", matchmode: "Substring", ControlType: "Group" })
                    if !r
                        r := root.FindFirst({ Name: "left-rail-appbar", matchmode: "Substring" })
                    if r
                        searchRoot := r
                } catch {
                }
                mailBtn := ""
                calBtn := ""
                try mailBtn := searchRoot.FindFirst({ AutomationId: "ddea774c-382b-47d7-aab5-adc2139a802b",
                    ControlType: "Button" })
                if !mailBtn
                    try mailBtn := searchRoot.FindFirst({ Name: "Mail", ControlType: "Button" })
                try calBtn := searchRoot.FindFirst({ AutomationId: "8cbeb86f-83e1-43b5-aaba-cd3514322f0b",
                    ControlType: "Button" })
                if !calBtn
                    try calBtn := searchRoot.FindFirst({ Name: "Calendar", ControlType: "Button" })
                if mailBtn && calBtn {
                    mailOn := Outlook_RailToggleIsPressed(mailBtn)
                    calOn := Outlook_RailToggleIsPressed(calBtn)
                    if (calOn && !mailOn)
                        return true
                }
            }
        } catch {
        }
    }
    t := ""
    try t := WinGetTitle("A")
    return RegExMatch(t, "i)^Calendar\b") && InStr(t, " - Outlook")
}

Outlook_WaitForCalendarView(timeoutMs := 700) {
    deadline := A_TickCount + timeoutMs
    loop {
        if Outlook_IsCalendarViewActive()
            return true
        if (A_TickCount >= deadline)
            break
        Sleep 50
    }
    return false
}

Outlook_SwitchToCalendarViaNavItem() {
    try {
        Outlook_ActivateMainWindow()
        root := UIA.ElementFromHandle(WinExist("A"))
        if !root
            return false
        calendarItem := UiElements_TrySaved(root, "OUTLOOK.EXE", "Calendar")
        if !calendarItem
            calendarItem := root.FindFirst({ Name: "Calendar", Type: "50007" })
        if !calendarItem
            calendarItem := root.FindFirst({ Name: "Calendar", ClassName: "NetUIListViewItem" })
        if !calendarItem
            calendarItem := root.FindFirst({ Name: "Calendar", Type: "50000" })
        if !calendarItem
            return false
        calendarItem.SetFocus()
        Sleep 50
        try calendarItem.Click()
        catch {
            try calendarItem.Invoke()
            catch {
                return false
            }
        }
        return true
    } catch {
        return false
    }
}

; Gate 1: Chromium left-rail button. Gate 2: rail toggle (when title is not Calendar). Gate 3: classic nav list item.
Outlook_EnsureSwitchToCalendar() {
    Outlook_ActivateMainWindow()
    if Outlook_IsCalendarViewActive()
        return true

    Outlook_SwitchToCalendar()
    if Outlook_WaitForCalendarView()
        return true
    Sleep 120
    if Outlook_IsCalendarViewActive()
        return true

    if IsNewOutlookActive() {
        t := ""
        try t := WinGetTitle("A")
        if !RegExMatch(t, "i)^Calendar\b") {
            Outlook_ToggleMailCalendarRail()
            if Outlook_WaitForCalendarView()
                return true
            Sleep 120
            if Outlook_IsCalendarViewActive()
                return true
        }
    }

    Outlook_SwitchToCalendarViaNavItem()
    if Outlook_WaitForCalendarView()
        return true

    return Outlook_IsCalendarViewActive()
}

; Calendar toolbar: "Go to today April 6, 2026" (dynamic date; caledar.md). WebView2 â€” use Chromium root.
; Loading bar during UIA work: docs/standard_information_display.md (Show â†’ Update â†’ Hide).
OutlookCalendar_ClickGoToToday() {
    try {
        StandardLoadingBar_Show("â³ Outlook: Go to todayâ€¦", BANNER_ACCENT_INTERMEDIATE, { passive: false,
            centerOnHwnd: 0,
            textWidth: 480, fontSize: 17 })
    } catch {
    }
    ok := false
    try {
        Outlook_ActivateMainWindow()
        try StandardLoadingBar_Update("â³ Outlook: Opening Calendarâ€¦")
        if !Outlook_SwitchToCalendar()
            return false
        Sleep 150
        try StandardLoadingBar_Update("â³ Outlook: Finding Go to todayâ€¦")
        if OutlookMail_TrySaved("Today") {
            ok := true
            return true
        }
        el := OutlookMail_FindFirst([{ Name: "Go to today", matchmode: "Substring", ControlType: "Button" }, { Name: "Go to today",
            matchmode: "Substring", Type: 50000 }, { Name: "Today", ControlType: "Button" }, { Name: "Today", matchmode: "Substring",
                ControlType: "Button" }
        ])
        if !el
            return false
        try el.ScrollIntoView()
        Sleep 40
        try el.SetFocus()
        Sleep 50
        try el.Click()
        catch Error {
            try el.Invoke()
            catch Error {
                return false
            }
        }
        ok := true
    } finally {
        try StandardLoadingBar_Hide(0)
        catch {
        }
    }
    return ok
}
