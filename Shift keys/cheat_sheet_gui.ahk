; =============================================================================
; Shift keys module: cheat_sheet_gui.ahk
; Cheat sheet GUI, search, hold detection
; Extracted verbatim from Shift keys.ahk; loaded via #include into the
; Shift keys.ahk process, which remains the entry point / source of truth.
; =============================================================================

; ========== Helper to decide which sheet applies ===========================
; Most specific cheat-sheet key for the foreground window. "" when none applies.
CheatSheet_ResolveActiveKey() {
    global cheatSheets

    exe := WinGetProcessName("A")
    title := WinGetTitle("A")
    hwnd := WinExist("A")

    ; Microsoft Store "new Outlook" runs as olk.exe; use same cheat sheets as OUTLOOK.EXE.
    if (StrLower(exe) = "olk.exe")
        exe := "OUTLOOK.EXE"

    ; Prefer Outlook Reminders over generic File Dialog detection
    if (exe = "OUTLOOK.EXE") {
        if RegExMatch(title, "i)Reminder")
            return cheatSheets.Has("OutlookReminder") ? "OutlookReminder" : ""
    }

    ; Check for file dialog first (works in any app)
    if WinGetClass("ahk_id " hwnd) = "#32770" {
        txt := WinGetText("ahk_id " hwnd)
        if InStr(txt, "Namespace Tree Control") || InStr(txt, "Controle da Ãrvore de Namespace")
            return "FileDialog"
    }

    ; Check for Settings window (both English and Portuguese)
    if (title = "Settings" || title = "ConfiguraÃ§Ãµes")
        return cheatSheets.Has("Settings") ? "Settings" : ""

    ; Check for Command Palette window
    if InStr(title, "Command Palette", false)
        return cheatSheets.Has("Command Palette") ? "Command Palette" : ""

    ; Check for Power BI (by process name or window title)
    if (exe = "PBIDesktop.exe" || InStr(title, "powerbi", false))
        return cheatSheets.Has("Power BI") ? "Power BI" : ""

    ; Special handling for Chrome-based apps that share chrome.exe
    if (exe = "chrome.exe") {
        chromeTitle := ChromeTitleWithoutBrowser(title)
        siteKey := ""
        if (hwnd) {
            try {
                if (GeminiEnterprise_IsEnterpriseHwnd(hwnd, "fast") || GeminiEnterprise_IsEnterpriseHwnd(hwnd, "full")
                || GeminiEnterprise_TryUiaFingerprint(hwnd))
                    siteKey := "Gemini Enterprise"
            } catch {
            }
        }
        if (siteKey = "" && hwnd) {
            try {
                if (CopilotWeb_IsCopilotHwnd(hwnd, "fast") || CopilotWeb_IsCopilotHwnd(hwnd, "full")
                || CopilotWeb_TryUiaFingerprint(hwnd))
                    siteKey := "Copilot Web"
            } catch {
            }
        }
        if (siteKey = "")
            siteKey := PickChromeAppSheetKey(chromeTitle)
        if (siteKey != "" && cheatSheets.Has(siteKey))
            return siteKey
        return cheatSheets.Has("chrome.exe") ? "chrome.exe" : ""
    }

    ; UIA Tree Inspector - check both process and window title
    if (exe = "AutoHotkey64.exe" && InStr(title, "UIATreeInspector"))
        return "UIATreeInspector"

    if (exe = "WebViewHost.exe" && InStr(title, "Microsoft 365 Copilot"))
        return cheatSheets.Has("M365 Copilot") ? "M365 Copilot" : ""

    if (exe = "PowerToys.Peek.UI.exe" || exe = "QuickLook.exe")
        return cheatSheets.Has("Peek") ? "Peek" : ""

    ; Microsoft Teams — differentiate meeting vs chat via helper predicates
    if IsTeamsMeetingActive()
        return cheatSheets.Has("TeamsMeeting") ? "TeamsMeeting" : ""
    if IsTeamsChatActive()
        return cheatSheets.Has("TeamsChat") ? "TeamsChat" : ""
    if IsFileDialogActive()
        return "FileDialog"

    ; Special handling for Outlook-based apps
    if (exe = "OUTLOOK.EXE") {
        if RegExMatch(title, "i)Reminder")
            return cheatSheets.Has("OutlookReminder") ? "OutlookReminder" : "OUTLOOK.EXE"
        if RegExMatch(title, "i) - Message \(")
            return cheatSheets.Has("OutlookMessage") ? "OutlookMessage" : "OUTLOOK.EXE"
        if RegExMatch(title, "i)(Appointment|Meeting|Event)")
            return cheatSheets.Has("OutlookAppointment") ? "OutlookAppointment" : "OUTLOOK.EXE"
        if cheatSheets.Has("OUTLOOK.EXE")
            return "OUTLOOK.EXE"
    }

    if (RegExMatch(exe, "i)^AutoHotkey") && FinanceCheatSheet_MatchTitle(title) && cheatSheets.Has("Finance"))
        return "Finance"

    if cheatSheets.Has(exe)
        return exe

    for key, value in cheatSheets {
        if (StrLower(key) = StrLower(exe))
            return key
    }
    return ""
}

GetCheatSheetText() {
    global cheatSheets
    key := CheatSheet_ResolveActiveKey()
    if (key = "")
        return ""

    exe := ""
    try exe := WinGetProcessName("A")
    catch
        exe := ""
    if (StrLower(exe) = "olk.exe")
        exe := "OUTLOOK.EXE"

    ; Chrome general shortcuts stay above the site sheet.
    if (exe = "chrome.exe" && key != "chrome.exe") {
        chromeShortcuts := cheatSheets.Has("chrome.exe") ? cheatSheets["chrome.exe"] : ""
        appShortcuts := (key = "Tasks · Habits")
            ? TasksHabits_BuildCheatSheetText()
            : (cheatSheets.Has(key) ? cheatSheets[key] : "")
        if (appShortcuts != "" && chromeShortcuts != "")
            return chromeShortcuts "`r`n`r`n" appShortcuts
        if (appShortcuts != "")
            return appShortcuts
        if (chromeShortcuts != "")
            return chromeShortcuts
        return ""
    }

    if (key = "Tasks · Habits")
        return TasksHabits_BuildCheatSheetText()
    return cheatSheets.Has(key) ? cheatSheets[key] : ""
}

ChromeTitleWithoutBrowser(title) {
    t := title
    t := RegExReplace(t, "^\(\d+\)\s+", "")
    ; Profile suffix can sit before or after the browser name.
    t := RegExReplace(t, "i) - Profile [0-9]+$", "")
    t := RegExReplace(t, "i) - Google Chrome$", "")
    t := RegExReplace(t, "i) - Microsoft.?Edge$", "")
    t := RegExReplace(t, "i) - Profile [0-9]+$", "")
    return Trim(t)
}

; Page title after the browser suffix is removed. "Google Chrome" alone is not a search page.
IsGoogleSearchTitle(title) {
    t := ChromeTitleWithoutBrowser(title)
    return (t = "Google" || InStr(t, " - Google Search") || InStr(t, " - Pesquisa Google"))
}

; Same site key the overlay uses, from the focused Chrome/Edge window only.
ActiveChromeSheetKey() {
    if !(WinActive("ahk_exe chrome.exe") || WinActive("ahk_exe msedge.exe"))
        return ""
    try
        title := WinGetTitle("A")
    catch
        title := ""
    return PickChromeAppSheetKey(ChromeTitleWithoutBrowser(title))
}

; Mirrors the former sequential if-chain: later assignments override earlier ones; Shopee/Google only when still unset.
; Chrome PDF Viewer wins immediately so PDFs with site keywords in their title (e.g. "Wikipedia", "Gmail") are not overwritten.
PickChromeAppSheetKey(chromeTitle) {
    if IsChromePdfViewerActive()
        return "Chrome PDF Viewer"
    key := ""
    ; Contact-titled PWA has no "WhatsApp" in the title; same gate as the Shift hotkeys.
    if (IsWhatsAppShiftActive() || InStr(chromeTitle, "WhatsApp"))
        key := "WhatsApp"
    if InStr(chromeTitle, "Gmail")
        key := "Gmail"
    if InStr(chromeTitle, "chatgpt")
        key := "ChatGPT"
    if InStr(chromeTitle, "Mobills")
        key := "Mobills"
    if InStr(chromeTitle, "Google Keep") || InStr(chromeTitle, "keep.google.com")
        key := "Google Keep"
    if InStr(chromeTitle, "YouTube")
        key := "YouTube"
    if InStr(chromeTitle, "UIATreeInspector")
        key := "UIATreeInspector"
    if InStr(chromeTitle, "Settle Up")
        key := "Settle Up"
    if InStr(chromeTitle, "Miro")
        key := "Miro"
    ; Tasks (:8766) — document.title is "Tasks" or "Tasks · …" (Work, Personal, Habits, Important, Groceries).
    if (chromeTitle = "Tasks" || InStr(chromeTitle, "Tasks") = 1) {
        if InStr(chromeTitle, "Groceries", false)
            key := "Groceries"
        else if InStr(chromeTitle, "Habits", false)
            key := "Tasks · Habits"
        else
            key := "Tasks"
    }
    ; Memory Palace (:8767) — title stays "Memory Palace" or "Memory Palace · …", including the study picker.
    if (chromeTitle = "Memory Palace" || InStr(chromeTitle, "Memory Palace") = 1)
        key := "Memory Palace"
    ; Finance cockpit (:8765). The AHK Finance window is matched in CheatSheet_ResolveActiveKey.
    if (chromeTitle = "Finance cockpit" || InStr(chromeTitle, "Finance cockpit") = 1)
        key := "Finance"
    ; Career cockpit (:8770) — openings, portals, companies, profile, people, advice, help, Hiring 2026.
    if (IsCareerCockpitChromeTitle(chromeTitle))
        key := "Career"
    if InStr(chromeTitle, "Wikipedia", false) || InStr(chromeTitle, "wikipedia.org", false)
        key := "Wikipedia"
    if IsMercadoLivreActive()
        key := "Mercado Livre"
    if (key = "" && IsShopeeActive())
        key := "Shopee"
    if InStr(chromeTitle, "Gemini Enterprise", false)
        key := "Gemini Enterprise"
    if (key = "" && IsConsumerGeminiChromeTitle(chromeTitle))
        key := "Gemini"
    if (key = "" && (InStr(chromeTitle, "M365 Copilot", false) || InStr(chromeTitle, "Chat | M365 Copilot", false)))
        key := "Copilot Web"
    if InStr(chromeTitle, "Google Maps")
        key := "Google Maps"
    if (key = "" && IsGoogleSearchTitle(chromeTitle))
        key := "Google"
    ; Belt-and-suspenders: localhost apps when the tab title has not updated yet.
    if (key = "") {
        try {
            url := Mobills_GetActiveBrowserUrl(300)
            if (InStr(url, ":8766") || InStr(url, "localhost:8766") || InStr(url, "127.0.0.1:8766"))
                key := "Tasks"
            else if (InStr(url, ":8767") || InStr(url, "localhost:8767") || InStr(url, "127.0.0.1:8767"))
                key := "Memory Palace"
            else if (InStr(url, ":8765") || InStr(url, "localhost:8765") || InStr(url, "127.0.0.1:8765"))
                key := "Finance"
            else if (InStr(url, ":8770") || InStr(url, "localhost:8770") || InStr(url, "127.0.0.1:8770"))
                key := "Career"
        } catch {
        }
    }
    return key
}

; Career cockpit tabs (:8770). Titles from my-personal-repo/web/*.html.
IsCareerCockpitChromeTitle(chromeTitle) {
    t := Trim(chromeTitle)
    if (t = "")
        return false
    if (InStr(t, "Job openings") = 1)
        return true
    if (InStr(t, "Target companies") = 1)
        return true
    if (t = "Job portals" || InStr(t, "Job portals") = 1)
        return true
    if (InStr(t, "Career profile"))
        return true
    if (InStr(t, "People") = 1)
        return true
    if (t = "Hiring 2026" || InStr(t, "Hiring 2026") = 1)
        return true
    if (t = "Career advice" || InStr(t, "Career advice") = 1)
        return true
    if (InStr(t, "Keyboard shortcuts") = 1)
        return true
    if (InStr(t, "Portfolio") || InStr(t, "Eduardo Figueiredo — Portfolio"))
        return true
    return false
}

; AHK Finance windows (menu and modules). Chrome cockpit is matched by title/port above.
FinanceCheatSheet_MatchTitle(title) {
    t := Trim(title)
    if (t = "")
        return false
    static exact := Map(
        "Finance", true,
        "Finance settings", true,
        "Transactions", true,
        "Accounts", true,
        "Credit cards", true,
        "Budgets", true,
        "Goals", true,
        "Recurring bills", true,
        "Categories", true
    )
    if (exact.Has(t))
        return true
    for prefix in [
        "Pay ",
        "Adjust balance",
        "Add credit card", "Edit credit card",
        "Add transaction", "Edit transaction",
        "Add account", "Edit account",
        "Add category", "Edit category",
        "Add recurring bill", "Edit recurring bill",
        "Add goal", "Edit goal",
        "Edit import row"
    ] {
        if (InStr(t, prefix) = 1)
            return true
    }
    return false
}

; ========== Shared variables for cheat sheet state ========================
global g_helpGui := 0
global g_helpShown := false
global g_globalGui := 0
global g_globalShown := false
global g_helpSearchEdit := 0
global g_helpLv := 0
global g_globalSearchEdit := 0
global g_globalLv := 0
global g_cheatSheetAppFullProcessed := ""
global g_cheatSheetGlobalFullProcessed := ""
global g_cheatSheetAppRows := []
global g_cheatSheetGlobalRows := []
global g_searchAllGui := 0
global g_cheatSheetSuppressFilter := false

; ListView uses system white background; black text for readability.
global CHEAT_SHEET_LV_TEXT := 0x000000    ; black (COLORREF BGR)
global CHEAT_SHEET_WIDTH_FRAC := 0.8      ; overlay width as fraction of monitor work area
global CHEAT_SHEET_HEIGHT_FRAC := 0.8     ; overlay height as fraction of monitor work area
global CHEAT_SHEET_WORKAREA_MARGIN := 12  ; px inset from work-area edges (each side)

CheatSheet_GetOverlayFramePad() {
    ; +Border adds non-client pixels beyond Show w/h (client area).
    return DllCall("GetSystemMetrics", "int", 32, "int")  ; SM_CXDLGFRAME
}

CheatSheet_GetDpiScaleAt(x, y) {
    try {
        pt := (y & 0xFFFFFFFF) << 32 | (x & 0xFFFFFFFF)
        hMon := DllCall("User32.dll\MonitorFromPoint", "int64", pt, "uint", 2, "ptr")
        dpiX := 0, dpiY := 0
        if (DllCall("Shcore.dll\GetDpiForMonitor", "ptr", hMon, "int", 0, "uint*", &dpiX, "uint*", &dpiY, "hresult") =
        0
        && dpiX > 0)
            return dpiX / 96.0
    } catch {
    }
    return 1.0
}

TasksHabits_ParseCsvLine(line) {
    fields := []
    cur := ""
    inQuotes := false
    len := StrLen(line)
    i := 1
    while (i <= len) {
        ch := SubStr(line, i, 1)
        if (inQuotes) {
            if (ch = '"') {
                if (i < len && SubStr(line, i + 1, 1) = '"') {
                    cur .= '"'
                    i += 1
                } else {
                    inQuotes := false
                }
            } else {
                cur .= ch
            }
        } else {
            if (ch = '"') {
                inQuotes := true
            } else if (ch = ",") {
                fields.Push(cur)
                cur := ""
            } else {
                cur .= ch
            }
        }
        i += 1
    }
    fields.Push(cur)
    return fields
}

TasksHabits_ReadCategories() {
    cats := []
    csvPath := A_ScriptDir "\tasks\data\habit_categories.csv"
    if !FileExist(csvPath)
        return cats
    raw := ""
    try raw := FileRead(csvPath, "UTF-8")
    catch {
        return cats
    }
    if (SubStr(raw, 1, 1) = Chr(0xFEFF))
        raw := SubStr(raw, 2)
    raw := StrReplace(raw, "`r`n", "`n")
    raw := StrReplace(raw, "`r", "`n")
    isHeader := true
    for line in StrSplit(raw, "`n") {
        if (Trim(line) = "")
            continue
        if (isHeader) {
            isHeader := false
            continue
        }
        cols := TasksHabits_ParseCsvLine(line)
        if (cols.Length < 2)
            continue
        id := Trim(cols[1])
        title := Trim(cols[2])
        emoji := (cols.Length >= 3) ? Trim(cols[3]) : ""
        sortOrder := 0
        if (cols.Length >= 4 && Trim(cols[4]) != "") {
            try sortOrder := Integer(Trim(cols[4]))
            catch
                sortOrder := 0
        }
        if (title != "")
            cats.Push({ id: id, title: title, emoji: emoji, sortOrder: sortOrder })
    }
    ; Insertion sort: General always first, then numeric sort_order, then id.
    sorted := []
    for c in cats {
        cGen := (StrLower(c.title) = "general") ? 0 : 1
        placed := false
        for idx, ex in sorted {
            exGen := (StrLower(ex.title) = "general") ? 0 : 1
            if (cGen < exGen
                || (cGen = exGen && c.sortOrder < ex.sortOrder)
                || (cGen = exGen && c.sortOrder = ex.sortOrder && StrCompare(c.id, ex.id) < 0)) {
                sorted.InsertAt(idx, c)
                placed := true
                break
            }
        }
        if (!placed)
            sorted.Push(c)
    }
    return sorted
}

TasksHabits_BuildCheatSheetText() {
    global cheatSheets
    out := "Tasks · Habits`n"
        . "Overlay Win+Alt+Shift+A. Habits column (Shift+3) with predefined category filtering.`n`n"
        . "=== Habits Predefined Categories ===`n"
        . "🏷️ [Shift+M] Manage predefined habit categories (add, edit, emoji, reorder, delete)`n"
    cats := TasksHabits_ReadCategories()
    slot := 0
    for c in cats {
        slot += 1
        if (slot > 10)
            break
        keyLabel := (slot = 10) ? "0" : String(slot)
        prefix := (c.emoji != "") ? (c.emoji " ") : "📌 "
        out .= prefix "[Alt+" keyLabel "] Filter: " c.title " (toggle)`n"
    }
    if (cheatSheets.Has("Tasks") && cheatSheets["Tasks"] != "") {
        base := StrReplace(cheatSheets["Tasks"], "`r`n", "`n")
        lines := StrSplit(base, "`n")
        rest := ""
        started := false
        for line in lines {
            if (!started) {
                if (RegExMatch(line, "^\s*===\s*"))
                    started := true
                else
                    continue
            }
            rest .= line "`n"
        }
        if (rest != "")
            out .= "`n" RTrim(rest, "`n")
    }
    return out
}

GetGlobalCheatSheetRawText() {
    global GLOBAL_CHEAT_SHEET_RAW
    provider := GetGlobalAIProviderLabel()
    return StrReplace(GLOBAL_CHEAT_SHEET_RAW, "{AI_PROVIDER}", provider)
}

; Returns Map of context label -> array of matching processed lines. Empty query => empty map.
SearchCheatSheets(query, includeGlobal := true) {
    global cheatSheets
    q := Trim(query)
    results := Map()
    if (q = "")
        return results

    for key, text in cheatSheets {
        if (key = "Tasks · Habits")
            text := TasksHabits_BuildCheatSheetText()
        if (text = "")
            continue
        proc := ProcessCheatSheetText(NormalizeMojibake(text))
        lines := StrSplit(proc, "`n")
        hits := []
        for line in lines {
            if CheatSheet_LineMatchesQuery(line, q)
                hits.Push(line)
        }
        if (hits.Length)
            results[key] := hits
    }

    if includeGlobal {
        proc := ProcessCheatSheetText(NormalizeMojibake(GetGlobalCheatSheetRawText()))
        lines := StrSplit(proc, "`n")
        hits := []
        for line in lines {
            if CheatSheet_LineMatchesQuery(line, q)
                hits.Push(line)
        }
        if (hits.Length)
            results["(Global shortcuts)"] := hits
    }
    return results
}

CheatSheet_ApplyListViewTheme(lv) {
    global CHEAT_SHEET_LV_TEXT
    if !IsObject(lv)
        return
    ; Light theme only: black text on default white ListView (no SetWindowTheme — can block the hotkey thread).
    try SendMessage(0x1024, 0, CHEAT_SHEET_LV_TEXT, lv) ; LVM_SETTEXTCOLOR
}

CheatSheet_ConfigureSheetListViewColumns(lv, guiW := 1000) {
    col1 := Min(200, Max(80, Round(guiW * 0.20)))
    col2 := Min(280, Max(100, Round(guiW * 0.28)))
    lv.ModifyCol(1, col1)
    lv.ModifyCol(2, col2)
    lv.ModifyCol(3, "AutoHdr")
}

CheatSheet_ConfigureSheetListView(lv) {
    CheatSheet_ConfigureSheetListViewColumns(lv)
}

; Parse processed sheet into ListView rows (Section | Shortcut | Description).
CheatSheet_ParseSheetRows(processedText) {
    rows := []
    section := ""
    for line in StrSplit(processedText, "`n", "`r") {
        rawLine := line
        stripped := RegExReplace(line, "^(>>>\s*|---\s*)", "")
        stripped := Trim(stripped, "`r`n `t")
        if (stripped = "")
            continue
        if RegExMatch(stripped, "^\s*===\s*(.+?)\s*===\s*$", &hm) {
            section := Trim(hm[1])
            continue
        }
        if RegExMatch(stripped, "^\s*(.+)\s*\([^)]+\)\s*$") && !InStr(stripped, "[") {
            section := stripped
            continue
        }
        shortcut := ""
        description := ""
        if RegExMatch(stripped, "i)^\[ZMK\s([^\]]+)\]\s*(.+?)\s*>\s*(.*)$", &zm) {
            shortcut := Trim(zm[1]) . " · " . Trim(zm[2])
            description := zm[3]
        } else if RegExMatch(stripped, "^\[(.+?)\]\s*>\s*(.*)$", &m) {
            shortcut := Trim(m[1])
            description := m[2]
        } else if RegExMatch(stripped, "\[(.+?)\]", &m) {
            shortcut := Trim(m[1])
            pos := InStr(stripped, "]")
            description := Trim(SubStr(stripped, pos + 1))
        } else {
            description := stripped
        }
        rows.Push({
            section: section,
            shortcut: shortcut,
            description: description,
            rawLine: rawLine
        })
    }
    return rows
}

CheatSheet_FilterSheetRows(rows, query) {
    q := Trim(query)
    if (q = "")
        return rows
    filtered := []
    for row in rows {
        if CheatSheet_LineMatchesQuery(row.rawLine, q)
            filtered.Push(row)
    }
    return filtered
}

CheatSheet_RefreshSheetListView(lv, rows) {
    if !IsObject(lv)
        return
    lv.Delete()
    for row in rows
        lv.Add("", row.section, row.shortcut, row.description)
}

CheatSheet_ComputeOverlayBounds(&wx, &wy, &wr, &wb, &guiW, &guiH, &lvH, &outerX, &outerY) {
    global CHEAT_SHEET_WIDTH_FRAC, CHEAT_SHEET_HEIGHT_FRAC, CHEAT_SHEET_WORKAREA_MARGIN
    chromePx := 52  ; filter + spacing in Gui.Show/Move units
    margin := CHEAT_SHEET_WORKAREA_MARGIN
    wx := 0, wy := 0, wr := A_ScreenWidth, wb := A_ScreenHeight
    try GetActiveMonitorWorkArea_StandardBar(&wx, &wy, &wr, &wb)
    workW := wr - wx
    workH := wb - wy
    dpiScale := CheatSheet_GetDpiScaleAt(wx + workW // 2, wy + workH // 2)
    framePadPhysical := Max(2, Round(CheatSheet_GetOverlayFramePad() * dpiScale))
    maxOuterW := workW - 2 * margin
    maxOuterH := workH - 2 * margin
    minClientPhysical := Max(320, Round((chromePx + 200) * dpiScale))
    outerW := Max(minClientPhysical + 2 * framePadPhysical, Min(maxOuterW, Round(workW * CHEAT_SHEET_WIDTH_FRAC)))
    outerH := Max(minClientPhysical + 2 * framePadPhysical, Min(maxOuterH, Round(workH * CHEAT_SHEET_HEIGHT_FRAC)))
    outerX := wx + (workW - outerW) / 2
    outerY := wy + (workH - outerH) / 2
    outerX := Max(wx + margin, Min(outerX, wr - outerW - margin))
    outerY := Max(wy + margin, Min(outerY, wb - outerH - margin))
    ; Work area is physical px; Gui.Show w/h are logical — divide before Show/Move.
    guiW := Max(chromePx + 200, Round((outerW - 2 * framePadPhysical) / dpiScale))
    guiH := Max(chromePx + 200, Round((outerH - 2 * framePadPhysical) / dpiScale))
    lvH := guiH - chromePx
}

CheatSheet_ShowSheetListView(gui, lv, filterEdit := 0) {
    wx := 0, wy := 0, wr := 0, wb := 0, guiW := 0, guiH := 0, lvH := 0, outerX := 0, outerY := 0
    CheatSheet_ComputeOverlayBounds(&wx, &wy, &wr, &wb, &guiW, &guiH, &lvH, &outerX, &outerY)
    mx := IsObject(gui) ? gui.MarginX : 10
    bodyW := Max(200, guiW - 2 * mx)
    if IsObject(filterEdit)
        filterEdit.Move(, , bodyW)
    if IsObject(lv) {
        lv.Move(, , bodyW, lvH)
        CheatSheet_ConfigureSheetListViewColumns(lv, bodyW)
    }
    gui.Show("x" Round(outerX) " y" Round(outerY) " w" guiW " h" guiH)
    if IsObject(filterEdit)
        CheatSheet_DeferFocusSearch(filterEdit)
}

CheatSheet_OnSheetListCopy(lv, guiEvent) {
    row := 0
    try
        row := guiEvent.EventInfo
    if !row
        row := lv.GetNext(0, "F")
    if !row
        return
    shortcut := lv.GetText(row, 2)
    description := lv.GetText(row, 3)
    if (shortcut != "" && description != "")
        A_Clipboard := shortcut . " > " . description
    else if (description != "")
        A_Clipboard := description
    else
        A_Clipboard := shortcut
}

CheatSheet_InitSheetOverlayGui(gui, &filterEdit, &lv, onFilter, onEscape, onCopy) {
    gui.MarginX := 10
    gui.MarginY := 6
    gui.BackColor := "FFFFFF"
    gui.SetFont("s10 c000000", "Consolas")
    filterEdit := gui.Add("Edit", "xm w400 Section Limit20 BackgroundFFFFFF c000000", "")
    lv := gui.Add("ListView", "xm w400 h520 Grid -Multi +ReadOnly c000000 BackgroundFFFFFF",
        ["Section", "Shortcut", "Description"])
    filterEdit.OnEvent("Change", onFilter)
    lv.OnEvent("DoubleClick", onCopy)
    gui.OnEvent("Escape", onEscape)
    CheatSheet_ConfigureSheetListViewColumns(lv)
    CheatSheet_ApplyListViewTheme(lv)
}

CheatSheet_DestroySheetOverlayIfStale(&gui, &filterEdit, &lv, &shown) {
    if !IsObject(gui)
        return
    if IsObject(filterEdit) && IsObject(lv)
        return
    try {
        if shown
            gui.Hide()
        gui.Destroy()
    } catch {
    }
    gui := 0
    filterEdit := 0
    lv := 0
    shown := false
}

CheatSheet_EnsureAppSheetGui() {
    global g_helpGui, g_helpSearchEdit, g_helpLv, g_helpShown
    CheatSheet_DestroySheetOverlayIfStale(&g_helpGui, &g_helpSearchEdit, &g_helpLv, &g_helpShown)
    if !IsObject(g_helpGui) {
        g_helpGui := Gui("+AlwaysOnTop -Caption +ToolWindow +Border")
        CheatSheet_InitSheetOverlayGui(g_helpGui, &g_helpSearchEdit, &g_helpLv, CheatSheet_OnAppFilterChanged,
            CheatSheet_OnEscapeApp, (ctrl, guiEvent) => CheatSheet_OnSheetListCopy(ctrl, guiEvent))
    }
}

CheatSheet_EnsureGlobalSheetGui() {
    global g_globalGui, g_globalSearchEdit, g_globalLv, g_globalShown
    CheatSheet_DestroySheetOverlayIfStale(&g_globalGui, &g_globalSearchEdit, &g_globalLv, &g_globalShown)
    if !IsObject(g_globalGui) {
        g_globalGui := Gui("+AlwaysOnTop -Caption +ToolWindow +Border")
        CheatSheet_InitSheetOverlayGui(g_globalGui, &g_globalSearchEdit, &g_globalLv, CheatSheet_OnGlobalFilterChanged,
            CheatSheet_OnEscapeGlobal, (ctrl, guiEvent) => CheatSheet_OnSheetListCopy(ctrl, guiEvent))
    }
}

CheatSheet_OnAppFilterChanged(*) {
    global g_cheatSheetSuppressFilter, g_helpSearchEdit, g_helpLv, g_cheatSheetAppRows, g_helpGui, g_helpShown
    if (g_cheatSheetSuppressFilter || !IsObject(g_helpLv) || !IsObject(g_helpSearchEdit))
        return
    q := Trim(g_helpSearchEdit.Value)
    rows := CheatSheet_FilterSheetRows(g_cheatSheetAppRows, q)
    CheatSheet_RefreshSheetListView(g_helpLv, rows)
    CheatSheet_DeferFocusSearch(g_helpSearchEdit)
}

CheatSheet_OnGlobalFilterChanged(*) {
    global g_cheatSheetSuppressFilter, g_globalSearchEdit, g_globalLv, g_cheatSheetGlobalRows, g_globalGui,
        g_globalShown
    if (g_cheatSheetSuppressFilter || !IsObject(g_globalLv) || !IsObject(g_globalSearchEdit))
        return
    q := Trim(g_globalSearchEdit.Value)
    rows := CheatSheet_FilterSheetRows(g_cheatSheetGlobalRows, q)
    CheatSheet_RefreshSheetListView(g_globalLv, rows)
    CheatSheet_DeferFocusSearch(g_globalSearchEdit)
}

ShowSearchAllCheatSheetsGui() {
    global g_searchAllGui
    static filterEdit := 0, lv := 0

    if !IsObject(g_searchAllGui) {
        g_searchAllGui := Gui("+AlwaysOnTop +Resize +MinSize800x400", "Search cheat sheets")
        g_searchAllGui.SetFont("s10", "Consolas")
        g_searchAllGui.Add("Text", "xm Section",
            "Filter (description text only; space = AND; max 20 chars):")
        filterEdit := g_searchAllGui.Add("Edit", "xs w780 Limit20")
        lv := g_searchAllGui.Add("ListView", "xm w780 h520 Grid", ["Context", "Line"])
        filterEdit.OnEvent("Change", (*) => CheatSheet_RefreshSearchAllList(filterEdit, lv))
        lv.OnEvent("DoubleClick", (ctrl, guiEvent) => CheatSheet_OnSearchAllCopy(ctrl, guiEvent))
        g_searchAllGui.Add("Text", "xm", "Double-click a row to copy the line.")
        g_searchAllGui.OnEvent("Escape", CheatSheet_OnEscapeSearchAll)
    }
    filterEdit.Value := ""
    CheatSheet_RefreshSearchAllList(filterEdit, lv)
    g_searchAllGui.Show("w800 h620")
    CheatSheet_DeferFocusSearch(filterEdit)
}

CheatSheet_RefreshSearchAllList(filterEdit, lv) {
    lv.Delete()
    q := Trim(filterEdit.Value)
    if (q = "") {
        return
    }
    m := SearchCheatSheets(q, true)
    for ctx, lines in m {
        for line in lines {
            lv.Add("", ctx, line)
        }
    }
}

CheatSheet_OnSearchAllCopy(lv, guiEvent) {
    row := 0
    try
        row := guiEvent.EventInfo
    if !row
        row := lv.GetNext(0, "F")
    if !row
        return
    line := lv.GetText(row, 2)
    A_Clipboard := line
}

; ========== GUI creation & showing ========================================
ToggleShortcutHelp() {
    global g_helpGui, g_helpShown, g_helpSearchEdit, g_helpLv
    global g_cheatSheetAppFullProcessed, g_cheatSheetAppRows

    ; Toggle off if currently shown
    if (IsObject(g_helpGui) && g_helpShown) {
        g_helpGui.Hide()
        g_helpShown := false
        return
    }

    text := NormalizeMojibake(GetCheatSheetText())
    if (text = "") {
        exe := WinGetProcessName("A")
        msg := "No cheat-sheet registered for: " exe
        g_cheatSheetAppFullProcessed := msg
        g_cheatSheetAppRows := [{
            section: "",
            shortcut: "",
            description: msg,
            rawLine: msg
        }]
    } else {
        g_cheatSheetAppFullProcessed := ProcessCheatSheetText(text)
        g_cheatSheetAppRows := CheatSheet_ParseSheetRows(g_cheatSheetAppFullProcessed)
    }

    try {
        global g_cheatSheetSuppressFilter
        CheatSheet_EnsureAppSheetGui()
        g_cheatSheetSuppressFilter := true
        g_helpSearchEdit.Value := ""
        g_cheatSheetSuppressFilter := false
        CheatSheet_RefreshSheetListView(g_helpLv, g_cheatSheetAppRows)
        CheatSheet_HideOpeningIndicator()
        CheatSheet_ShowSheetListView(g_helpGui, g_helpLv, g_helpSearchEdit)
        g_helpShown := true
    } catch {
        g_helpShown := false
    }
}

; ========== Global shortcuts cheat sheet (Win+Alt+Shift+key) ===============
ShowGlobalShortcutsHelp() {
    global g_globalGui, g_globalShown, g_globalSearchEdit, g_globalLv
    global g_cheatSheetGlobalFullProcessed, g_cheatSheetGlobalRows

    if (IsObject(g_globalGui) && g_globalShown) {
        g_globalGui.Hide()
        g_globalShown := false
        return
    }

    normalizedText := NormalizeMojibake(GetGlobalCheatSheetRawText())
    processedText := ProcessCheatSheetText(normalizedText)
    g_cheatSheetGlobalFullProcessed := processedText
    g_cheatSheetGlobalRows := CheatSheet_ParseSheetRows(processedText)
    try {
        global g_cheatSheetSuppressFilter
        CheatSheet_EnsureGlobalSheetGui()
        g_cheatSheetSuppressFilter := true
        g_globalSearchEdit.Value := ""
        g_cheatSheetSuppressFilter := false
        CheatSheet_RefreshSheetListView(g_globalLv, g_cheatSheetGlobalRows)
        CheatSheet_HideOpeningIndicator()
        CheatSheet_ShowSheetListView(g_globalGui, g_globalLv, g_globalSearchEdit)
        g_globalShown := true
    } catch {
        g_globalShown := false
    }
}

CheatSheet_ShowOpeningIndicator() {
    try StandardLoadingBar_Show("⏳ Opening cheat sheet...", BANNER_ACCENT_INTERMEDIATE, { passive: false })
}

CheatSheet_HideOpeningIndicator() {
    try StandardLoadingBar_Hide(0)
}

; Win+Alt+Shift+A tap / double-tap / hold (400 ms = AI_QD_DOUBLE_TAP_MS / ZMK tap-dance):
;   1× = app cheat sheet
;   2× = UI element manager for the foreground app
;   hold 700ms+ = global cheat sheet
CHEAT_SHEET_A_HOLD_MS := 700
global g_CheatSheetA_DoubleTapArmed := false
global g_CheatSheetA_LastPressTick := 0
global g_CheatSheetA_DoubleTapTimer := 0

CheatSheetA_EnsureState() {
    global g_CheatSheetA_DoubleTapArmed, g_CheatSheetA_LastPressTick, g_CheatSheetA_DoubleTapTimer
    if !IsSet(g_CheatSheetA_DoubleTapArmed)
        g_CheatSheetA_DoubleTapArmed := false
    if !IsSet(g_CheatSheetA_LastPressTick)
        g_CheatSheetA_LastPressTick := 0
    if !IsSet(g_CheatSheetA_DoubleTapTimer)
        g_CheatSheetA_DoubleTapTimer := 0
}

class CheatSheetA_DoubleTapTimerObj {
    static OnSingleTapTimeout() {
        global g_CheatSheetA_DoubleTapArmed, g_CheatSheetA_DoubleTapTimer
        CheatSheetA_EnsureState()
        if (!g_CheatSheetA_DoubleTapArmed)
            return
        g_CheatSheetA_DoubleTapArmed := false
        g_CheatSheetA_DoubleTapTimer := 0
        try {
            StandardLoadingBar_Update("⏳ Opening app shortcuts...", BANNER_ACCENT_INTERMEDIATE)
            ToggleShortcutHelp()
        } finally {
            CheatSheet_HideOpeningIndicator()
        }
    }
}

CheatSheetA_DisarmDoubleTap() {
    global g_CheatSheetA_DoubleTapArmed, g_CheatSheetA_DoubleTapTimer, g_CheatSheetA_LastPressTick
    CheatSheetA_EnsureState()
    g_CheatSheetA_DoubleTapArmed := false
    g_CheatSheetA_LastPressTick := 0
    if (g_CheatSheetA_DoubleTapTimer) {
        SetTimer(g_CheatSheetA_DoubleTapTimer, 0)
        g_CheatSheetA_DoubleTapTimer := 0
    }
}

CheatSheetA_CloseOpenSheets() {
    global g_helpGui, g_helpShown, g_globalGui, g_globalShown, g_searchAllGui
    closed := false
    if (IsObject(g_helpGui) && g_helpShown) {
        g_helpGui.Hide()
        g_helpShown := false
        closed := true
    }
    if (IsObject(g_globalGui) && g_globalShown) {
        g_globalGui.Hide()
        g_globalShown := false
        closed := true
    }
    if (IsObject(g_searchAllGui)) {
        visible := false
        try visible := DllCall("IsWindowVisible", "Ptr", g_searchAllGui.Hwnd)
        if (visible) {
            g_searchAllGui.Hide()
            closed := true
        }
    }
    return closed
}

; ========== Hotkey with hold detection ====================================
; Win + Alt + Shift + A with hold detection
#!+a::
{
    CheatSheetA_EnsureState()
    global g_CheatSheetA_DoubleTapArmed, g_CheatSheetA_LastPressTick, g_CheatSheetA_DoubleTapTimer

    ; Drop queued auto-repeat ghosts that run after a hold released.
    if !GetKeyState("a", "P")
        return

    ; An open sheet still closes on the first press. Double-tap applies when none is open.
    if (CheatSheetA_CloseOpenSheets()) {
        CheatSheetA_DisarmDoubleTap()
        return
    }

    thresholdMs := 400
    try thresholdMs := AI_QD_DOUBLE_TAP_MS
    catch
        thresholdMs := 400

    pressTime := A_TickCount
    elapsed := (g_CheatSheetA_LastPressTick > 0) ? (pressTime - g_CheatSheetA_LastPressTick) : 9999
    isSecondTap := g_CheatSheetA_DoubleTapArmed && elapsed >= 0 && elapsed < thresholdMs

    if (!isSecondTap)
        CheatSheet_ShowOpeningIndicator()
    KeyWait "a", "T" . (CHEAT_SHEET_A_HOLD_MS / 1000)
    isHold := (A_TickCount - pressTime) >= CHEAT_SHEET_A_HOLD_MS

    if (isHold) {
        CheatSheetA_DisarmDoubleTap()
        try {
            StandardLoadingBar_Update("⏳ Opening global shortcuts...", BANNER_ACCENT_INTERMEDIATE)
            ShowGlobalShortcutsHelp()
        } finally {
            CheatSheet_HideOpeningIndicator()
        }
        KeyWait "a"
        return
    }

    if (isSecondTap) {
        CheatSheetA_DisarmDoubleTap()
        targetHwnd := WinExist("A")
        appKey := ""
        try appKey := CheatSheet_ResolveActiveKey()
        catch
            appKey := ""
        CheatSheet_HideOpeningIndicator()
        try UiElements_OpenManager(targetHwnd, appKey)
        catch
            try ShowCenteredOverlay_Utils("Could not open the UI element list.", 2200, BANNER_ACCENT_ERROR)
        return
    }

    if (g_CheatSheetA_DoubleTapTimer) {
        SetTimer(g_CheatSheetA_DoubleTapTimer, 0)
        g_CheatSheetA_DoubleTapTimer := 0
    }
    g_CheatSheetA_LastPressTick := A_TickCount
    g_CheatSheetA_DoubleTapArmed := true
    g_CheatSheetA_DoubleTapTimer := ObjBindMethod(CheatSheetA_DoubleTapTimerObj, "OnSingleTapTimeout")
    SetTimer(g_CheatSheetA_DoubleTapTimer, -thresholdMs)
}

; Win+Alt+Shift+/ — search all registered cheat sheets (ListView; double-click row copies line)
#!+/::
{
    ShowSearchAllCheatSheetsGui()
}
