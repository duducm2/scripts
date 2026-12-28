; =============================================================================
; Utils module: clip_angel_favorite.ahk
; Clip Angel mark favorite and related flows
; Extracted verbatim from Utils.ahk; loaded via #include into the
; Utils.ahk orchestrator / shared library entry point.
; =============================================================================

; =============================================================================
; Clip Angel: Mark Last Clip as Favorite
; =============================================================================
; Wait after clipboard change before favoriting newest clip (bounded poll cap).
CLIPANGEL_PRE_FAVORITE_INGEST_DELAY_MS := 600
; Settle after row focus, before mark-favorite menu.
CLIPANGEL_FAVORITE_UI_SETTLE_MS := 50
; Bounded poll after native Alt+P open before favoriting (cold start can exceed fixed sleeps).
CLIPANGEL_FAVORITE_OPEN_READY_MS := 1200
CLIPANGEL_INCREMENTAL_PASTE_SETTLE_MS := 250
CLIPANGEL_SEQUENTIAL_PASTE_GAP_MS := 300
CLIPANGEL_UIA_POLL_MS := 30
CLIPANGEL_GRID_WAIT_MS := 400
CLIPANGEL_ROW0_WAIT_MS := 300
CLIPANGEL_ROW0_SELECT_WAIT_MS := 250
CLIPANGEL_MIN_LAYOUT_WIDTH := 300
CLIPANGEL_MIN_LAYOUT_HEIGHT := 200
CLIPANGEL_ALT_P_SETTLE_MS := 200
CLIPANGEL_ALT_P_HWND_WAIT_MS := 800
; Fully transparent during MarkLastClipAsFavorite (WinSetTransparent 0).
CLIPANGEL_FAVORITE_SESSION_OPACITY := 0
; Off-screen parking while suppress is active (UIA still works; no monitor flash).
CLIPANGEL_FAVORITE_OFFSCREEN_X := -32000
CLIPANGEL_FAVORITE_OFFSCREEN_Y := -32000
CLIPANGEL_FAVORITE_OFFSCREEN_W := 900
CLIPANGEL_FAVORITE_OFFSCREEN_H := 700
global g_ClipAngelAutomationBusy := false
global g_ClipAngelFavoriteSuppressActive := false
global g_ClipAngelFavoriteSavedX := 0
global g_ClipAngelFavoriteSavedY := 0
global g_ClipAngelFavoriteSavedW := 0
global g_ClipAngelFavoriteSavedH := 0
global g_ClipAngelFavoriteHadSavedPos := false

; Shortcut flow (matches app): open Clip Angel, ensure list focus (not Window tab),
; select first or last grid row, Send Alt+Q. Optional: target "last" for bottom row.
; UIA-v2 FindFirst throws TargetError when nothing matches - never chain with if !c without try.
ClipAngel_UiaFindFirst(root, conditions) {
    if !root
        return 0
    try return root.FindFirst(conditions)
    catch
        return 0
}

ClipAngel_TrySavedMenu(root, elementId) {
    if !IsObject(root) || elementId = ""
        return 0
    try {
        el := UiElements_TrySaved(root, "ClipAngel.exe", elementId)
        if el
            return el
    } catch {
    }
    return 0
}

ClipAngel_TrySavedMenuOnRoots(roots, elementId) {
    if !(roots is Array)
        return 0
    for root in roots {
        el := ClipAngel_TrySavedMenu(root, elementId)
        if el
            return el
    }
    return 0
}

ClipAngel_FindFavoriteCell(row) {
    if !row
        return 0
    rn := ""
    try rn := row.Name
    catch {
        rn := ""
    }
    suffix := "0"
    if RegExMatch(rn, "i)(?:Row|Linha)\s*(\d+)", &m)
        suffix := m[1]
    else if RegExMatch(rn, "(\d+)\s*$", &m)
        suffix := m[1]
    ; EN + PT-BR column headers seen in Clip Angel / localized WinForms.
    for cand in [
        "Favorite Row " . suffix, "Favourite Row " . suffix, "Favorito Row " . suffix,
        "Favorite Linha " . suffix, "Favorito Linha " . suffix
    ] {
        c := ClipAngel_UiaFindFirst(row, { Type: UIA.Type.CheckBox, Name: cand })
        if c
            return c
        c := ClipAngel_UiaFindFirst(row, { Type: 50002, Name: cand })
        if c
            return c
    }
    try {
        for c in row.FindAll({ Type: 50002 }) {
            try n := c.Name
            catch
                continue
            if RegExMatch(n, "i)favorite|favourite|favorito")
                return c
        }
        boxes := row.FindAll({ Type: 50002 })
        if boxes.Length >= 2
            return boxes[boxes.Length]
    } catch {
    }
    return 0
}

ClipAngel_FavoriteCellIsOn(cell) {
    if !cell
        return false
    try {
        if cell.GetPropertyValue(UIA.Property.IsTogglePatternAvailable)
            return cell.TogglePattern.ToggleState = UIA.ToggleState.On
        ts := cell.GetPropertyValue(UIA.Property.ToggleToggleState)
        if ts != ""
            return ts = UIA.ToggleState.On
    } catch {
    }
    ; Value only for read-only grid cells - Legacy CHECKED (0x10) often false-positives on DataGrid cells.
    try {
        v := cell.Value
        if (v = "true" || v = "True" || v = "1")
            return true
    } catch {
    }
    return false
}

ClipAngel_IsHwndVisibleWin32(hwnd) {
    if !hwnd
        return false
    return DllCall("user32\IsWindowVisible", "ptr", hwnd) != 0
}

; True when ClipAngel is parked off-screen by FastWindowOpen (Top = -10000) or suppress (-32000).
ClipAngel_IsParkedOffScreen(hwnd) {
    if !hwnd
        return true
    rect := Buffer(16, 0)
    if !DllCall("user32\GetWindowRect", "ptr", hwnd, "ptr", rect.Ptr)
        return true
    left := NumGet(rect, 0, "int")
    top := NumGet(rect, 4, "int")
    right := NumGet(rect, 8, "int")
    bottom := NumGet(rect, 12, "int")
    if (left <= -9000 || top <= -9000)
        return true
    if (right <= left || bottom <= top)
        return true
    return false
}

ClipAngel_MainHwnd() {
    prevDetect := A_DetectHiddenWindows
    try {
        DetectHiddenWindows false
        for cand in WinGetList("ahk_exe ClipAngel.exe") {
            if ClipAngel_IsMainWindowIdentity(cand)
                return cand
        }
        DetectHiddenWindows true
        for cand in WinGetList("ahk_exe ClipAngel.exe") {
            if ClipAngel_IsMainWindowIdentity(cand)
                return cand
        }
    } catch {
    } finally {
        DetectHiddenWindows prevDetect
    }
    return 0
}

ClipAngel_IsWindowShown(hwnd) {
    if !hwnd || !DllCall("user32\IsWindow", "ptr", hwnd)
        return false
    if !ClipAngel_IsHwndVisibleWin32(hwnd)
        return false
    if DllCall("user32\IsIconic", "ptr", hwnd)
        return false
    if ClipAngel_IsParkedOffScreen(hwnd)
        return false
    return true
}

; True when minimized, invisible, parked off-screen, missing caption, or shrunk to a tiny bar.
ClipAngel_NeedsLayoutCorrection(hwnd) {
    if !hwnd || !DllCall("user32\IsWindow", "ptr", hwnd)
        return false
    if !ClipAngel_IsWindowShown(hwnd)
        return true
    try {
        style := DllCall("user32\GetWindowLongPtr", "ptr", hwnd, "int", -16, "ptr")
        if !(style & 0x00C00000)  ; WS_CAPTION stripped by FastWindowOpen FormBorderStyle.None
            return true
    } catch {
    }
    rect := Buffer(16, 0)
    if !DllCall("user32\GetWindowRect", "ptr", hwnd, "ptr", rect.Ptr)
        return true
    w := NumGet(rect, 8, "int") - NumGet(rect, 0, "int")
    h := NumGet(rect, 12, "int") - NumGet(rect, 4, "int")
    if (w > 0 && h > 0 && (w < CLIPANGEL_MIN_LAYOUT_WIDTH || h < CLIPANGEL_MIN_LAYOUT_HEIGHT))
        return true
    return false
}

; AHK fallback after native Alt+P: restore, show, move/maximize when needed, optionally activate.
; keepTransparent: favorite suppress — opacity + off-screen; never maximize onto a visible monitor.
ClipAngel_EnsureVisibleAndLayout(hwnd, targetMon := 0, activate := true, keepTransparent := false) {
    if !hwnd
        return false
    if (keepTransparent) {
        ClipAngel_BeginFavoriteSuppress(hwnd)
        return true
    }
    prevDetect := A_DetectHiddenWindows
    DetectHiddenWindows true
    try {
        try {
            mm := WinGetMinMax("ahk_id " hwnd)
            if (mm = -1 || mm = 1)
                WinRestore("ahk_id " hwnd)
        } catch {
        }
        try WinShow("ahk_id " hwnd)
        catch {
        }
    } finally {
        DetectHiddenWindows prevDetect
    }
    if ClipAngel_NeedsLayoutCorrection(hwnd)
        ClipAngel_ApplyLayoutOnMonitor(hwnd, targetMon)
    return activate ? ClipAngel_EnsureWindowActive(hwnd) : true
}

ClipAngel_ShowWindow(hwnd) {
    if !hwnd
        return false
    if WinActive("ahk_id " hwnd) && ClipAngel_IsWindowShown(hwnd) && !ClipAngel_NeedsLayoutCorrection(hwnd)
        return true
    return ClipAngel_EnsureVisibleAndLayout(hwnd, 0, true)
}

; Minimize Clip Angel without letting FastWindowOpen's Main_FormClosing yank foreground focus.
ClipAngel_HideWindow(hwnd) {
    if !hwnd || !DllCall("user32\IsWindow", "ptr", hwnd)
        return false
    fgBefore := DllCall("user32\GetForegroundWindow", "ptr")
    prevDetect := A_DetectHiddenWindows
    DetectHiddenWindows true
    try {
        try WinMinimize("ahk_id " hwnd)
        catch {
            return false
        }
        ok := ClipAngel_WaitUntilHidden(hwnd, 120)
        if !ok {
            try WinMinimize("ahk_id " hwnd)
            catch {
                return false
            }
            ok := ClipAngel_WaitUntilHidden(hwnd, 120)
        }
    } finally {
        DetectHiddenWindows prevDetect
    }
    if (fgBefore && fgBefore != hwnd && DllCall("user32\IsWindow", "ptr", fgBefore)) {
        fgAfter := DllCall("user32\GetForegroundWindow", "ptr")
        if (fgAfter != fgBefore) {
            try DllCall("user32\SetForegroundWindow", "ptr", fgBefore)
            catch {
            }
        }
    }
    return ok
}

; Poll until minimized/hidden (replaces fixed Sleep 50 after WinMinimize).
ClipAngel_WaitUntilHidden(hwnd, timeoutMs := 100) {
    if !hwnd
        return true
    deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        if !ClipAngel_IsWindowShown(hwnd)
            return true
        Sleep 15
    }
    return !ClipAngel_IsWindowShown(hwnd)
}

ClipAngel_WaitForMainHwnd(timeoutMs := CLIPANGEL_ALT_P_HWND_WAIT_MS) {
    deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        if hwnd := ClipAngel_MainHwnd()
            return hwnd
        Sleep CLIPANGEL_UIA_POLL_MS
    }
    return ClipAngel_MainHwnd()
}

; dataGridView (Type 50036, AutomationId dataGridView) — clip-angel.txt.
; Pass root when caller already has UIA.ElementFromHandle(hwnd) to avoid duplicate COM round-trips.
ClipAngel_UiaGetDataGrid(hwnd, root := 0) {
    if !hwnd
        return 0
    if !root {
        root := UIA.ElementFromHandle(hwnd)
        if !root
            return 0
    }
    return ClipAngel_UiaFindFirst(root, { Type: 50036, AutomationId: "dataGridView" })
}

ClipAngel_WaitForDataGrid(hwnd, timeoutMs := CLIPANGEL_GRID_WAIT_MS, root := 0) {
    deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        dataGrid := ClipAngel_UiaGetDataGrid(hwnd, root)
        if dataGrid
            return dataGrid
        if !root {
            root := UIA.ElementFromHandle(hwnd)
            if !root
                return 0
        }
        Sleep CLIPANGEL_UIA_POLL_MS
    }
    return 0
}

ClipAngel_WaitForRow0(dataGrid, timeoutMs := CLIPANGEL_ROW0_WAIT_MS) {
    if !dataGrid
        return 0
    deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        row0 := ClipAngel_UiaFindFirst(dataGrid, { Type: 50025, Name: "Row 0" })
        if row0
            return row0
        Sleep CLIPANGEL_UIA_POLL_MS
    }
    return 0
}

; Invoke List menu when Window tab has focus and dataGridView is missing.
ClipAngel_EnsureListView(hwnd, root := 0) {
    if !hwnd
        return false
    if !root {
        root := UIA.ElementFromHandle(hwnd)
        if !root
            return false
    }
    listItem := ClipAngel_TrySavedMenu(root, "List")
    if !listItem
        listItem := ClipAngel_UiaFindFirst(root, { Type: 50011, Name: "List" })
    if !listItem
        return false
    try {
        if listItem.GetPropertyValue(UIA.Property.IsInvokePatternAvailable)
            listItem.InvokePattern.Invoke()
        else
            listItem.SetFocus()
        return true
    } catch {
        return false
    }
}

; Click MainMenu "Window" removed — Alt menu steal / ribbon recovery caused visible Window flash.
; Row 0 selection uses SelectionItem / ^{Home} only (see UiaEnsureRow0Selected / FastEnsureRow0).

ClipAngel_UiaInvokeElement(el) {
    if !el
        return false
    global g_ClipAngelFavoriteSuppressActive
    try {
        if el.GetPropertyValue(UIA.Property.IsInvokePatternAvailable) {
            el.InvokePattern.Invoke()
            return true
        }
    } catch {
    }
    ; Prefer Expand for menu items over mouse Click (Click can paint the menu bar / Window item).
    try {
        if el.GetPropertyValue(UIA.Property.IsExpandCollapsePatternAvailable) {
            pat := el.ExpandCollapsePattern
            if pat.ExpandCollapseState = UIA.ExpandCollapseState.Collapsed {
                pat.Expand()
                return true
            }
        }
    } catch {
    }
    try {
        if el.GetPropertyValue(UIA.Property.IsTogglePatternAvailable) {
            el.TogglePattern.Toggle()
            return true
        }
    } catch {
    }
    try {
        if el.GetPropertyValue(UIA.Property.IsLegacyIAccessiblePatternAvailable) {
            el.LegacyIAccessiblePattern.DoDefaultAction()
            return true
        }
    } catch {
    }
    if g_ClipAngelFavoriteSuppressActive
        return false
    try {
        el.Click()
        return true
    } catch {
    }
    try {
        el.SetFocus()
        Sleep 40
        Send "{Enter}"
        return true
    } catch {
    }
    return false
}

ClipAngel_UiaOpenSubmenu(menuItem) {
    global g_ClipAngelFavoriteSuppressActive
    if !menuItem
        return false
    try {
        if menuItem.GetPropertyValue(UIA.Property.IsExpandCollapsePatternAvailable) {
            pat := menuItem.ExpandCollapsePattern
            if pat.ExpandCollapseState = UIA.ExpandCollapseState.Collapsed {
                pat.Expand()
                return true
            }
        }
    } catch {
    }
    try {
        if menuItem.GetPropertyValue(UIA.Property.IsLegacyIAccessiblePatternAvailable) {
            menuItem.LegacyIAccessiblePattern.DoDefaultAction()
            return true
        }
    } catch {
    }
    if g_ClipAngelFavoriteSuppressActive
        return false
    try {
        menuItem.SetFocus()
        Sleep 40
        Send "{Right}"
        return true
    } catch {
    }
    return ClipAngel_UiaInvokeElement(menuItem)
}

ClipAngel_UiaFindMenuItem(roots, conditions) {
    for r in roots {
        if !r
            continue
        el := ClipAngel_UiaFindFirst(r, conditions)
        if el
            return el
    }
    return 0
}

ClipAngel_InvokePasteEnterViaKeyboard(hwnd := 0) {
    ClipAngel_ReleaseChordModifiersForSend()
    ClipAngel_SendToHwnd(hwnd, "!c")
    Sleep 80
    ClipAngel_SendToHwnd(hwnd, "{Right}")
    Sleep 80
    ClipAngel_SendToHwnd(hwnd, "{Down 3}")
    Sleep 80
    ClipAngel_SendToHwnd(hwnd, "{Enter}")
    return true
}

; Bounded wait for a menu item under searchRoots (replaces fixed Sleep 120 after menu open).
ClipAngel_UiaWaitMenuItem(searchRoots, names, timeoutMs := 200) {
    if !(names is Array)
        names := [names]
    deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        for name in names {
            item := ClipAngel_UiaFindMenuItem(searchRoots, { Type: 50011, Name: name })
            if item
                return item
        }
        Sleep CLIPANGEL_UIA_POLL_MS
    }
    return 0
}

; Clip > Paste > Paste file — paste selected clip as a file into the prior app (e.g. Explorer).
ClipAngel_InvokePasteEnter(hwnd := 0) {
    if !hwnd
        hwnd := ClipAngel_MainHwnd()
    if !hwnd
        return false
    try {
        root := UIA.ElementFromHandle(hwnd)
        if !root
            return ClipAngel_InvokePasteEnterViaKeyboard(hwnd)
        clipMenu := ClipAngel_TrySavedMenu(root, "Clip")
        if !clipMenu
            clipMenu := ClipAngel_UiaFindFirst(root, { Type: 50011, Name: "Clip" })
        if !clipMenu {
            try {
                ms := root.FindFirst({ AutomationId: "menuStrip1" })
                if ms {
                    for mi in ms.FindAll({ Scope: 2 }) {
                        aid := ""
                        nm := ""
                        try aid := mi.AutomationId
                        try nm := mi.Name
                        if (aid = "clipToolStripMenuItem" || nm = "Clip" || nm = "Recortar") {
                            clipMenu := mi
                            break
                        }
                    }
                }
            } catch {
            }
        }
        if !clipMenu
            return ClipAngel_InvokePasteEnterViaKeyboard(hwnd)
        if !ClipAngel_UiaInvokeElement(clipMenu)
            return ClipAngel_InvokePasteEnterViaKeyboard(hwnd)
        desktop := 0
        try desktop := UIA.GetRootElement()
        searchRoots := [root]
        if desktop
            searchRoots.Push(desktop)
        pasteItem := ClipAngel_TrySavedMenuOnRoots(searchRoots, "Paste")
        if !pasteItem
            pasteItem := ClipAngel_UiaWaitMenuItem(searchRoots, ["Paste"], 200)
        if !pasteItem
            return ClipAngel_InvokePasteEnterViaKeyboard(hwnd)
        if !ClipAngel_UiaOpenSubmenu(pasteItem)
            return ClipAngel_InvokePasteEnterViaKeyboard(hwnd)
        pasteFile := ClipAngel_TrySavedMenuOnRoots(searchRoots, "PasteFile")
        if !pasteFile
            pasteFile := ClipAngel_UiaWaitMenuItem(searchRoots, ["Paste file"], 200)
        if !pasteFile
            pasteFile := ClipAngel_UiaFindFirst(pasteItem, { Type: 50011, Name: "Paste file" })
        if !pasteFile
            return ClipAngel_InvokePasteEnterViaKeyboard(hwnd)
        return ClipAngel_UiaInvokeElement(pasteFile)
    } catch {
        return ClipAngel_InvokePasteEnterViaKeyboard(hwnd)
    }
}

; Clip menu — second-to-last item (Import clips). Opens the file picker; keep ClipAngel open.
ClipAngel_InvokeImportClipsViaKeyboard(hwnd := 0) {
    ClipAngel_ReleaseChordModifiersForSend()
    ClipAngel_SendToHwnd(hwnd, "!c")
    Sleep 80
    ClipAngel_SendToHwnd(hwnd, "{End}")
    Sleep 80
    ClipAngel_SendToHwnd(hwnd, "{Up}")
    Sleep 80
    ClipAngel_SendToHwnd(hwnd, "{Enter}")
    return true
}

; Clip > Import clips
ClipAngel_InvokeImportClips(hwnd := 0) {
    if !hwnd
        hwnd := ClipAngel_MainHwnd()
    if !hwnd
        return false
    try {
        root := UIA.ElementFromHandle(hwnd)
        if !root
            return ClipAngel_InvokeImportClipsViaKeyboard(hwnd)
        clipMenu := ClipAngel_TrySavedMenu(root, "Clip")
        if !clipMenu
            clipMenu := ClipAngel_UiaFindFirst(root, { Type: 50011, Name: "Clip" })
        if !clipMenu {
            try {
                ms := root.FindFirst({ AutomationId: "menuStrip1" })
                if ms {
                    for mi in ms.FindAll({ Scope: 2 }) {
                        aid := ""
                        nm := ""
                        try aid := mi.AutomationId
                        try nm := mi.Name
                        if (aid = "clipToolStripMenuItem" || nm = "Clip" || nm = "Recortar") {
                            clipMenu := mi
                            break
                        }
                    }
                }
            } catch {
            }
        }
        if !clipMenu
            return ClipAngel_InvokeImportClipsViaKeyboard(hwnd)
        if !ClipAngel_UiaInvokeElement(clipMenu)
            return ClipAngel_InvokeImportClipsViaKeyboard(hwnd)
        desktop := 0
        try desktop := UIA.GetRootElement()
        searchRoots := [root]
        if desktop
            searchRoots.Push(desktop)
        importItem := ClipAngel_TrySavedMenuOnRoots(searchRoots, "ImportClips")
        if !importItem
            importItem := ClipAngel_UiaWaitMenuItem(searchRoots, ["Import clips"], 200)
        if !importItem
            return ClipAngel_InvokeImportClipsViaKeyboard(hwnd)
        return ClipAngel_UiaInvokeElement(importItem)
    } catch {
        return ClipAngel_InvokeImportClipsViaKeyboard(hwnd)
    }
}

ClipAngel_UiaResolveRow0(dataGrid) {
    if !dataGrid
        return 0
    row0 := ClipAngel_UiaFindFirst(dataGrid, { Type: 50025, Name: "Row 0" })
    if row0
        return row0
    try {
        rows := dataGrid.FindAll({ Type: 50025 })
        if rows && rows.Length >= 1
            return rows[1]
    } catch {
    }
    return ClipAngel_WaitForRow0(dataGrid)
}

ClipAngel_UiaGridHasSelectionPattern(dataGrid) {
    if !dataGrid
        return false
    try return dataGrid.GetPropertyValue(UIA.Property.IsSelectionPatternAvailable)
    catch
        return false
}

ClipAngel_UiaWaitRow0Selected(row0, dataGrid, timeoutMs := CLIPANGEL_ROW0_SELECT_WAIT_MS) {
    if !row0
        return false
    gridHasSel := ClipAngel_UiaGridHasSelectionPattern(dataGrid)
    deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        if ClipAngel_UiaRow0IsSelected(row0, dataGrid, gridHasSel)
            return true
        Sleep CLIPANGEL_UIA_POLL_MS
    }
    return false
}

ClipAngel_UiaGridSelectionIncludesRow0(dataGrid) {
    if !dataGrid
        return false
    try {
        if dataGrid.GetPropertyValue(UIA.Property.IsSelectionPatternAvailable) {
            for item in dataGrid.SelectionPattern.GetSelection() {
                try n := item.Name
                catch
                    continue
                if RegExMatch(n, "i)^Row\s*0")
                    return true
            }
        }
    } catch {
    }
    return false
}

ClipAngel_UiaRowLegacySelected(row) {
    if !row
        return false
    try {
        state := row.GetPropertyValue(UIA.Property.LegacyIAccessibleState)
        if (state & 0x2)
            return true
    } catch {
    }
    return false
}

; WinForms DataGridView: cheap property checks first; grid SelectionPattern only when available.
ClipAngel_UiaRow0IsSelected(row0, dataGrid := 0, gridHasSelectionPattern := false) {
    if row0 {
        try {
            if row0.GetPropertyValue(UIA.Property.SelectionItemIsSelected)
                return true
        } catch {
        }
        if ClipAngel_UiaRowLegacySelected(row0)
            return true
    }
    if gridHasSelectionPattern && dataGrid && ClipAngel_UiaGridSelectionIncludesRow0(dataGrid)
        return true
    return false
}

ClipAngel_UiaTryLegacySelectRow(row) {
    if !row
        return false
    try {
        if !row.GetPropertyValue(UIA.Property.IsLegacyIAccessiblePatternAvailable)
            return false
        row.LegacyIAccessiblePattern.Select(3)
        return true
    } catch {
        return false
    }
}

; During favorite suppress, keys must target Clip Angel hwnd (foreground stays on prior app).
ClipAngel_SendToHwnd(hwnd, keys) {
    global g_ClipAngelFavoriteSuppressActive
    if (g_ClipAngelFavoriteSuppressActive && hwnd) {
        try {
            ControlSend(keys, , "ahk_id " hwnd)
            return
        } catch {
        }
    }
    Send keys
}

; F10 toggles list vs preview — only send when preview pane has focus, not when grid already focused.
; No ribbon Window-menu recovery on this path (AHK Alt+P/B open must not touch MainMenu).
ClipAngel_UiaEnsureGridListFocus(dataGrid, hwnd, root := 0) {
    global g_ClipAngelFavoriteSuppressActive
    if g_ClipAngelFavoriteSuppressActive
        return true
    if !dataGrid
        return false
    try dataGrid.SetFocus()
    catch {
    }
    deadline := A_TickCount + 200
    while (A_TickCount < deadline) {
        try {
            if dataGrid.HasKeyboardFocus
                return true
        } catch {
        }
        Sleep CLIPANGEL_UIA_POLL_MS
    }
    if !hwnd
        return true
    if !root {
        root := UIA.ElementFromHandle(hwnd)
        if !root
            return true
    }
    preview := ClipAngel_UiaFindFirst(root, { AutomationId: "richTextBox" })
    previewFocused := false
    try previewFocused := preview && preview.HasKeyboardFocus
    catch {
    }
    if previewFocused {
        ClipAngel_ReleaseChordModifiersForSend()
        ClipAngel_SendToHwnd(hwnd, "{F10}")
        deadline := A_TickCount + 150
        while (A_TickCount < deadline) {
            try {
                if dataGrid.HasKeyboardFocus
                    return true
            } catch {
            }
            Sleep CLIPANGEL_UIA_POLL_MS
        }
    } else {
        global g_ClipAngelFavoriteSuppressActive
        if !g_ClipAngelFavoriteSuppressActive {
            try dataGrid.Click()
            catch {
            }
        }
        try dataGrid.SetFocus()
        catch {
        }
    }
    return true
}

; First list row (Row 0 / rows[1]). force=false skips work when Row 0 is already selected.
; Pass root when caller already attached (avoids a second ElementFromHandle).
ClipAngel_UiaEnsureRow0Selected(hwnd, force := false, root := 0) {
    if !hwnd
        return false
    listInvoked := false
    try {
        if !root {
            root := UIA.ElementFromHandle(hwnd)
            if !root
                return false
        }
        dataGrid := ClipAngel_UiaGetDataGrid(hwnd, root)
        if !dataGrid {
            listInvoked := ClipAngel_EnsureListView(hwnd, root)
            dataGrid := ClipAngel_WaitForDataGrid(hwnd, CLIPANGEL_GRID_WAIT_MS, root)
            if !dataGrid
                return false
        }
        row0 := ClipAngel_UiaResolveRow0(dataGrid)
        if !row0 && !listInvoked {
            ClipAngel_EnsureListView(hwnd, root)
            dataGrid := ClipAngel_WaitForDataGrid(hwnd, CLIPANGEL_GRID_WAIT_MS, root)
            if dataGrid
                row0 := ClipAngel_UiaResolveRow0(dataGrid)
        }
        if !row0
            return false
        gridHasSel := ClipAngel_UiaGridHasSelectionPattern(dataGrid)
        if !force && ClipAngel_UiaRow0IsSelected(row0, dataGrid, gridHasSel)
            return true
        try {
            if row0.GetPropertyValue(UIA.Property.IsScrollItemPatternAvailable)
                row0.ScrollItemPattern.ScrollIntoView()
        } catch {
        }
        if ClipAngel_UiaTryLegacySelectRow(row0) && ClipAngel_UiaWaitRow0Selected(row0, dataGrid,
            CLIPANGEL_ROW0_SELECT_WAIT_MS)
            return true
        global g_ClipAngelFavoriteSuppressActive
        try {
            if row0.GetPropertyValue(UIA.Property.IsSelectionItemPatternAvailable)
                row0.SelectionItemPattern.Select()
        } catch {
            if !g_ClipAngelFavoriteSuppressActive {
                try row0.SetFocus()
            }
        }
        if ClipAngel_UiaWaitRow0Selected(row0, dataGrid, CLIPANGEL_ROW0_SELECT_WAIT_MS)
            return true
        if !g_ClipAngelFavoriteSuppressActive {
            ; SelectionItem / ^{Home} only — no Window ribbon click (Alt menu steal recovery removed).
            ClipAngel_UiaEnsureGridListFocus(dataGrid, hwnd, root)
            ClipAngel_ReleaseChordModifiersForSend()
            ClipAngel_SendToHwnd(hwnd, "^{Home}")
            if ClipAngel_UiaWaitRow0Selected(row0, dataGrid, CLIPANGEL_ROW0_SELECT_WAIT_MS)
                return true
            ClipAngel_ReleaseChordModifiersForSend()
            ClipAngel_SendToHwnd(hwnd, "{Home}")
            if ClipAngel_UiaWaitRow0Selected(row0, dataGrid, CLIPANGEL_ROW0_SELECT_WAIT_MS)
                return true
        }
        rn := ""
        try rn := row0.Name
        catch {
            rn := ""
        }
        titleCell := ClipAngel_UiaFindFirst(row0, { Type: 50006, Name: "Title " rn })
        if !titleCell && rn != "Row 0"
            titleCell := ClipAngel_UiaFindFirst(row0, { Type: 50006, Name: "Title Row 0" })
        if titleCell {
            try {
                if titleCell.GetPropertyValue(UIA.Property.IsLegacyIAccessiblePatternAvailable)
                    titleCell.LegacyIAccessiblePattern.Select(3)
                else if !g_ClipAngelFavoriteSuppressActive
                    titleCell.Click()
                if ClipAngel_UiaWaitRow0Selected(row0, dataGrid, CLIPANGEL_ROW0_SELECT_WAIT_MS)
                    return true
            } catch {
            }
        }
        if !g_ClipAngelFavoriteSuppressActive {
            try row0.SetFocus()
            catch {
            }
        }
        return ClipAngel_UiaWaitRow0Selected(row0, dataGrid, CLIPANGEL_ROW0_SELECT_WAIT_MS)
    } catch {
        return false
    }
}

; Macro hotkeys use Ctrl+Alt+Win — release before any Alt chord so Clip Angel sees plain Alt+C (not Win+Alt).
; A lone Alt-up selects the first ribbon item (Window). Mask while Alt is still down, and do not
; inject Alt-up when Alt is already up. If the ribbon still took focus, return to the clip list.
ClipAngel_ReleaseChordModifiersForSend() {
    altDown := GetKeyState("Alt", "P")
    if altDown
        SendInput "{Blind}{vkE8}"
    if altDown
        SendInput "{LWin up}{RWin up}{LShift up}{RShift up}{LControl down}{RControl up}{LAlt up}{RAlt up}{LControl up}"
    else
        SendInput "{LWin up}{RWin up}{LShift up}{RShift up}{LControl up}{RControl up}"
    if (!altDown || !WinActive("ahk_exe ClipAngel.exe"))
        return
    hwnd := ClipAngel_MainHwnd()
    if hwnd
        ClipAngel_ReturnFocusFromMainMenu(hwnd)
}

; True when keyboard focus is the top menu bar or one of its items (Help is the last).
ClipAngel_KeyboardFocusIsMainMenu() {
    el := 0
    try el := UIA.GetFocusedElement()
    catch
        return false
    if !IsObject(el)
        return false
    loop 5 {
        if !IsObject(el)
            return false
        aid := ""
        try aid := el.AutomationId
        if (aid = "MainMenu")
            return true
        try el := el.Parent
        catch
            return false
    }
    return false
}

; Search box text. found is false when the combo cannot be read (caller may still send Backspace).
ClipAngel_SearchStringText(hwnd, &found := false) {
    found := false
    if !hwnd
        return ""
    root := 0
    try root := UIA.ElementFromHandle(hwnd)
    catch
        return ""
    if !IsObject(root)
        return ""
    el := ClipAngel_UiaFindFirst(root, { AutomationId: "comboBoxSearchString" })
    if !el
        return ""
    found := true
    val := ""
    try val := el.Value
    catch
        val := ""
    return Trim(val)
}

; True when keyboard focus is a filter combo or the edit inside it.
; Alt chords from here open the Window menu instead of mark/unmark.
ClipAngel_FocusIsFilterCombo() {
    el := 0
    try el := UIA.GetFocusedElement()
    catch
        return false
    if !IsObject(el)
        return false
    loop 4 {
        if !IsObject(el)
            return false
        aid := ""
        try aid := el.AutomationId
        if (aid = "comboBoxSearchString" || aid = "MarkFilter" || aid = "TypeFilter")
            return true
        try el := el.Parent
        catch
            return false
    }
    return false
}

; Filter combo still focused after a search clear: move to the clip list before Alt+Q / Alt+W.
ClipAngel_FocusGridIfFilterCombo() {
    if !ClipAngel_FocusIsFilterCombo()
        return false
    hwnd := ClipAngel_MainHwnd()
    if !hwnd
        return false
    dataGrid := 0
    try dataGrid := ClipAngel_UiaGetDataGrid(hwnd)
    catch
        return false
    if !dataGrid
        return false
    return ClipAngel_UiaEnsureGridListFocus(dataGrid, hwnd)
}

; Menu-bar focus leaves the clip list. SetFocus on the grid; do not send Escape (that minimizes).
ClipAngel_ReturnFocusFromMainMenu(hwnd) {
    if !hwnd || !ClipAngel_KeyboardFocusIsMainMenu()
        return false
    dataGrid := 0
    try dataGrid := ClipAngel_UiaGetDataGrid(hwnd)
    catch
        dataGrid := 0
    if !dataGrid
        return false
    try {
        dataGrid.SetFocus()
        return true
    } catch {
        return false
    }
}

; Wait for physical release (KeyWait) then synthetic up - chord hotkeys often leave keys logically down.
ClipAngel_WaitChordModifiersReleased() {
    tw := "T0.45"
    KeyWait "Ctrl", tw
    KeyWait "Alt", tw
    KeyWait "Shift", tw
    KeyWait "LWin", tw
    KeyWait "RWin", tw
}

; Legacy native Alt+V send — All Clips view in MergeNonFavoriteClips only.
; Open/paste flows use ClipAngel_ShowWindow or Alt+P (+ Enter) instead.
ClipAngel_SendToggleHotkey() {
    ClipAngel_WaitChordModifiersReleased()
    ClipAngel_ReleaseChordModifiersForSend()
    Send "!v"
}

ClipAngel_EnsureWindowActive(hwnd, timeoutMs := 800) {
    if !hwnd
        return false
    if WinActive("ahk_id " hwnd)
        return true
    endTick := A_TickCount + timeoutMs
    loop 3 {
        try WinActivate("ahk_id " hwnd)
        catch
            return false
        remaining := endTick - A_TickCount
        if (remaining <= 0)
            break
        if WinWaitActive("ahk_id " hwnd, , Max(0.05, remaining / 1000.0))
            return true
        Sleep 50
    }
    return WinActive("ahk_id " hwnd)
}

; True when outer size is a tiny bar (Alt+P toggle) — ignores minimized (caller decides).
ClipAngel_IsTinyLayout(hwnd) {
    if !hwnd || !WinExist("ahk_id " hwnd)
        return false
    try {
        WinGetPos(, , &w, &h, "ahk_id " hwnd)
        if (w > 0 && h > 0 && (w < CLIPANGEL_MIN_LAYOUT_WIDTH || h < CLIPANGEL_MIN_LAYOUT_HEIGHT))
            return true
    } catch {
        return true
    }
    return false
}

; Move to monitor work area and maximize; re-activate if layout steals focus.
; Same-monitor warm path: maximize/activate only (skip MoveWindowToMonitor + Sleep 80).
ClipAngel_ApplyLayoutOnMonitor(hwnd, targetMon := 0) {
    if !hwnd
        return false
    prevDetect := A_DetectHiddenWindows
    DetectHiddenWindows true
    try {
        try WinSetExStyle("-0x08000000", "ahk_id " hwnd)
        catch {
        }
        try WinSetTransparent("Off", "ahk_id " hwnd)
        catch {
        }
        try {
            style := DllCall("user32\GetWindowLongPtr", "ptr", hwnd, "int", -16, "ptr")
            if !(style & 0x00C00000)
                WinSetStyle("+0x00CF0000", "ahk_id " hwnd)
        } catch {
        }
    } finally {
        DetectHiddenWindows prevDetect
    }
    if (!targetMon || targetMon < 1 || targetMon > MonitorGetCount()) {
        try targetMon := GetAhkMonitorIndexFromHwnd(WinGetID("A"))
        catch
            targetMon := 0
    }
    if (!targetMon) {
        try targetMon := MonitorGetPrimary()
        catch
            targetMon := 1
    }
    parkedOffScreen := ClipAngel_IsParkedOffScreen(hwnd)
    curMon := 0
    if !parkedOffScreen {
        try curMon := GetAhkMonitorIndexFromHwnd(hwnd)
        catch
            curMon := 0
    }
    sameMon := (!parkedOffScreen && curMon >= 1 && curMon = targetMon)
    mm := 0
    try mm := WinGetMinMax("ahk_id " hwnd)
    catch
        mm := 0
    iconic := (mm = -1) || DllCall("IsIconic", "ptr", hwnd)

    if (sameMon) {
        ; Already maximized on target — activate only.
        if (mm = 1 && !ClipAngel_IsTinyLayout(hwnd))
            return ClipAngel_EnsureWindowActive(hwnd, 150)
        try {
            if (iconic || mm = 1)
                WinRestore("ahk_id " hwnd)
        } catch {
        }
        try WinShow("ahk_id " hwnd)
        catch {
        }
        ; Tiny after restore → full move path below.
        if (!ClipAngel_IsTinyLayout(hwnd)) {
            TryMaximizeWindow(hwnd)
            return ClipAngel_EnsureWindowActive(hwnd, 150)
        }
    }

    MoveWindowToMonitor(hwnd, targetMon)
    TryMaximizeWindow(hwnd)
    return ClipAngel_EnsureWindowActive(hwnd)
}

ClipAngel_IsListReady(&outHwnd := 0, root := 0) {
    outHwnd := ClipAngel_MainHwnd()
    if !outHwnd
        return false
    dataGrid := ClipAngel_UiaGetDataGrid(outHwnd, root)
    if !dataGrid
        return false
    return ClipAngel_UiaFindFirst(dataGrid, { Type: 50025, Name: "Row 0" }) ? true : false
}

; Poll until dataGridView + Row 0 exist (e.g. after native Alt+P open). Retries row-0 selection at end.
; activateOnRetry: false when paste target must keep foreground (#!+1 / ^!b).
; keepTransparent: favorite suppress — re-layout must not clear WinSetTransparent(0).
ClipAngel_WaitForListReady(timeoutMs := CLIPANGEL_FAVORITE_OPEN_READY_MS, activateOnRetry := true,
    keepTransparent := false) {
    deadline := A_TickCount + timeoutMs
    hwnd := ClipAngel_MainHwnd()
    if (hwnd) {
        ClipAngel_EnsureVisibleAndLayout(hwnd, 0, activateOnRetry, keepTransparent)
    }
    root := 0
    if (hwnd) {
        try root := UIA.ElementFromHandle(hwnd)
        catch
            root := 0
    }
    while (A_TickCount < deadline) {
        if ClipAngel_IsListReady(&hwnd, root) {
            ClipAngel_UiaEnsureRow0Selected(hwnd, false, root)
            return true
        }
        hwnd := ClipAngel_MainHwnd()
        if (hwnd && ClipAngel_NeedsLayoutCorrection(hwnd))
            ClipAngel_EnsureVisibleAndLayout(hwnd, 0, activateOnRetry, keepTransparent)
        if (hwnd && !root) {
            try root := UIA.ElementFromHandle(hwnd)
            catch
                root := 0
        }
        Sleep CLIPANGEL_UIA_POLL_MS
    }
    if hwnd := ClipAngel_MainHwnd() {
        if ClipAngel_NeedsLayoutCorrection(hwnd)
            ClipAngel_EnsureVisibleAndLayout(hwnd, 0, activateOnRetry, keepTransparent)
        if !root {
            try root := UIA.ElementFromHandle(hwnd)
            catch
                root := 0
        }
        ClipAngel_UiaEnsureRow0Selected(hwnd, true, root)
        return ClipAngel_IsListReady(&hwnd, root)
    }
    return false
}

ClipAngel_ResolvePriorHwnd(priorHwnd := 0) {
    if (priorHwnd && WinExist("ahk_id " priorHwnd))
        return priorHwnd
    try {
        activeHwnd := WinGetID("A")
        if (activeHwnd && !WinActive("ahk_exe ClipAngel.exe")
        && !ClipAngel_IsExcludedPasteTarget(activeHwnd))
            return activeHwnd
    } catch {
    }
    ; When Clip Angel is foreground, pick the next visible non-CA window in z-order.
    ; Skip AHK hosts / shell chrome — they often sit above the real paste target.
    try {
        for cand in WinGetList() {
            if !cand || !WinExist("ahk_id " cand)
                continue
            try {
                if ClipAngel_IsExcludedPasteTarget(cand)
                    continue
                if !DllCall("IsWindowVisible", "ptr", cand)
                    continue
                return cand
            } catch {
            }
        }
    } catch {
    }
    return 0
}

; Skip Clip Angel, AHK overlay hosts, and shell chrome when picking a paste target.
ClipAngel_IsExcludedPasteTarget(hwnd) {
    if !hwnd
        return true
    try {
        exe := StrLower(WinGetProcessName("ahk_id " hwnd))
        if (exe = "clipangel.exe")
            return true
        if (exe = "autohotkey64.exe" || exe = "autohotkey32.exe" || exe = "autohotkey.exe"
            || exe = "autohotkey64_u32.exe")
            return true
        cls := WinGetClass("ahk_id " hwnd)
        if (cls = "tooltips_class32" || cls = "Shell_TrayWnd" || cls = "DV2ControlHost"
            || cls = "Progman" || cls = "WorkerW")
            return true
        if (WinGetTitle("ahk_id " hwnd) = "")
            return true
    } catch {
        return true
    }
    return false
}

ClipAngel_RestorePriorFocus(priorHwnd, onlyIfClipAngelActive := false) {
    if (onlyIfClipAngelActive && !WinActive("ahk_exe ClipAngel.exe"))
        return
    if (!priorHwnd || !WinExist("ahk_id " priorHwnd))
        return
    if WinActive("ahk_id " priorHwnd)
        return
    try {
        WinActivate("ahk_id " priorHwnd)
        WinWaitActive("ahk_id " priorHwnd, , 2)
    } catch {
    }
}

ClipAngel_TryAcquireAutomationLock() {
    global g_ClipAngelAutomationBusy
    if (g_ClipAngelAutomationBusy) {
        ShowCenteredOverlay_Utils("⏳ Clip Angel busy.", 1200, BANNER_ACCENT_INTERMEDIATE)
        return false
    }
    g_ClipAngelAutomationBusy := true
    return true
}

ClipAngel_ReleaseAutomationLock() {
    global g_ClipAngelAutomationBusy
    g_ClipAngelAutomationBusy := false
}

ClipAngel_EnsureOpenAndReady(silent := true) {
    if !ActivateClipAngelWithFocusCorrection(silent)
        return false
    return ClipAngel_IsListReady()
}

ClipAngel_SendIncrementalPaste() {
    ClipAngel_WaitChordModifiersReleased()
    ClipAngel_ReleaseChordModifiersForSend()
    ; Native DecrementalPaste = Ctrl+Alt+B (settings); post WM_HOTKEY when possible.
    if !ClipAngel_PostHotkey("b", "ca")
        SendInput "^!b"
    Sleep(CLIPANGEL_INCREMENTAL_PASTE_SETTLE_MS)
}

; End suppress (opacity/geometry) when active, then minimize if shown and restore prior focus.
ClipAngel_CloseAndRestoreFocus(priorHwnd := 0) {
    global g_ClipAngelFavoriteSuppressActive
    hwnd := ClipAngel_MainHwnd()
    if (g_ClipAngelFavoriteSuppressActive)
        ClipAngel_EndFavoriteSuppress(hwnd)
    else if (hwnd && ClipAngel_IsWindowShown(hwnd))
        ClipAngel_HideWindow(hwnd)
    if (priorHwnd)
        ClipAngel_RestorePriorFocus(priorHwnd, true)
}

; Temporary translucency while marking a favorite (mirrors DesktopToRecycle WinSetTransparent).
ClipAngel_ApplyFavoriteSessionOpacity(hwnd) {
    if !hwnd
        return
    try WinSetTransparent(CLIPANGEL_FAVORITE_SESSION_OPACITY, "ahk_id " hwnd)
    catch {
    }
}

ClipAngel_ClearFavoriteSessionOpacity(hwnd := 0) {
    if !hwnd
        hwnd := ClipAngel_MainHwnd()
    if !hwnd
        return
    try WinSetTransparent("Off", "ahk_id " hwnd)
    catch {
    }
}

; Park Clip Angel off-screen at opacity 0 for transient automation (favorite, paste, merge, paste-file).
; Does not activate the window — caller keeps prior focus; UIA / ControlSend / PostHotkey still work.
ClipAngel_BeginFavoriteSuppress(hwnd) {
    global g_ClipAngelFavoriteSuppressActive, g_ClipAngelFavoriteHadSavedPos
    global g_ClipAngelFavoriteSavedX, g_ClipAngelFavoriteSavedY
    global g_ClipAngelFavoriteSavedW, g_ClipAngelFavoriteSavedH
    if !hwnd
        return false
    prevActive := 0
    try prevActive := WinExist("A")
    g_ClipAngelFavoriteSuppressActive := true
    try WinSetExStyle("+0x08000000", "ahk_id " hwnd) ; WS_EX_NOACTIVATE
    catch {
    }
    ; Opacity first while still minimized when possible (avoids opaque paint).
    ClipAngel_ApplyFavoriteSessionOpacity(hwnd)
    if !g_ClipAngelFavoriteHadSavedPos {
        try {
            WinGetPos(&sx, &sy, &sw, &sh, "ahk_id " hwnd)
            if (sw > 0 && sh > 0
                && (sx > CLIPANGEL_FAVORITE_OFFSCREEN_X + 1000 || sy > CLIPANGEL_FAVORITE_OFFSCREEN_Y + 1000)) {
                g_ClipAngelFavoriteSavedX := sx
                g_ClipAngelFavoriteSavedY := sy
                g_ClipAngelFavoriteSavedW := sw
                g_ClipAngelFavoriteSavedH := sh
                g_ClipAngelFavoriteHadSavedPos := true
            }
        } catch {
        }
    }
    w := g_ClipAngelFavoriteHadSavedPos ? Max(CLIPANGEL_MIN_LAYOUT_WIDTH, g_ClipAngelFavoriteSavedW)
        : CLIPANGEL_FAVORITE_OFFSCREEN_W
    h := g_ClipAngelFavoriteHadSavedPos ? Max(CLIPANGEL_MIN_LAYOUT_HEIGHT, g_ClipAngelFavoriteSavedH)
        : CLIPANGEL_FAVORITE_OFFSCREEN_H
    if (w < CLIPANGEL_FAVORITE_OFFSCREEN_W)
        w := CLIPANGEL_FAVORITE_OFFSCREEN_W
    if (h < CLIPANGEL_FAVORITE_OFFSCREEN_H)
        h := CLIPANGEL_FAVORITE_OFFSCREEN_H
    ClipAngel_ApplyFavoriteSessionOpacity(hwnd)
    try {
        mm := WinGetMinMax("ahk_id " hwnd)
        if (mm = -1 || mm = 1)
            DllCall("ShowWindow", "ptr", hwnd, "int", 4)  ; SW_SHOWNOACTIVATE
    } catch {
    }
    try WinMove(CLIPANGEL_FAVORITE_OFFSCREEN_X, CLIPANGEL_FAVORITE_OFFSCREEN_Y, w, h, "ahk_id " hwnd)
    catch {
    }
    ClipAngel_ApplyFavoriteSessionOpacity(hwnd)
    try DllCall("ShowWindow", "ptr", hwnd, "int", 8)  ; SW_SHOWNA
    catch {
    }
    ClipAngel_ApplyFavoriteSessionOpacity(hwnd)
    if (prevActive && prevActive != hwnd && WinActive("ahk_id " hwnd))
        ClipAngel_RestorePriorFocus(prevActive, true)
    return true
}

; Minimize (never WinHide, which clears Form.Visible and breaks native Alt+P/Alt+B) after restoring
; saved bounds at opacity 0; always clear opacity and WS_EX_NOACTIVATE afterward.
ClipAngel_EndFavoriteSuppress(hwnd := 0) {
    global g_ClipAngelFavoriteSuppressActive, g_ClipAngelFavoriteHadSavedPos
    global g_ClipAngelFavoriteSavedX, g_ClipAngelFavoriteSavedY
    global g_ClipAngelFavoriteSavedW, g_ClipAngelFavoriteSavedH
    if !hwnd
        hwnd := ClipAngel_MainHwnd()
    try {
        if (hwnd) {
            ClipAngel_ApplyFavoriteSessionOpacity(hwnd)
            if g_ClipAngelFavoriteHadSavedPos {
                try {
                    WinMove(g_ClipAngelFavoriteSavedX, g_ClipAngelFavoriteSavedY,
                        g_ClipAngelFavoriteSavedW, g_ClipAngelFavoriteSavedH, "ahk_id " hwnd)
                } catch {
                }
            }
            ClipAngel_HideWindow(hwnd)
        }
    } finally {
        if (hwnd) {
            prevDetect := A_DetectHiddenWindows
            DetectHiddenWindows true
            try {
                try WinSetExStyle("-0x08000000", "ahk_id " hwnd)
                catch {
                }
                ClipAngel_ClearFavoriteSessionOpacity(hwnd)
            } finally {
                DetectHiddenWindows prevDetect
            }
        }
        g_ClipAngelFavoriteSuppressActive := false
        g_ClipAngelFavoriteHadSavedPos := false
    }
}

; True when Enter on the clip list pastes into the prior app (not filter combo / preview edit).
ClipAngel_IsListPasteEnterContext(hwnd := 0) {
    if !hwnd
        hwnd := ClipAngel_MainHwnd()
    if !hwnd
        return false
    try {
        focused := UIA.GetFocusedElement()
        if !focused
            return true
        aid := ""
        try aid := focused.AutomationId
        ; If user is actively typing in preview editor, search box, or URL box — not list context.
        if (aid = "richTextBox" || aid = "comboBoxSearchString" || aid = "urlTextBox" || aid = "textBoxSearch")
            return false
        curr := focused
        loop 3 {
            if !curr
                break
            try {
                pAid := curr.AutomationId
                if (pAid = "richTextBox" || pAid = "comboBoxSearchString" || pAid = "textBoxSearch" || pAid =
                    "urlTextBox")
                    return false
            } catch {
            }
            try curr := curr.Parent
            catch
                break
        }
        return true
    } catch {
    }
    return true
}

; Copy the selected list row through ClipAngel itself so every clip type is preserved.
; Fast, non-blocking check with bounded timeout.
ClipAngel_CopyFocusedListClip(hwnd, dataGrid := 0, prep := false) {
    seqBefore := DllCall("GetClipboardSequenceNumber", "uint")
    SendInput "{Shift up}{Ctrl up}^c"
    deadline := A_TickCount + 120
    while (A_TickCount < deadline) {
        seqNow := DllCall("GetClipboardSequenceNumber", "uint")
        if (seqNow && seqNow != seqBefore)
            return true
        Sleep 10
    }
    ; If clipboard already has content, the clip is available to paste.
    try {
        if (A_Clipboard != "")
            return true
    }
    ; Retry copy once after ensuring grid focus if provided
    if dataGrid {
        try dataGrid.SetFocus()
    }
    SendInput "^c"
    deadline := A_TickCount + 150
    while (A_TickCount < deadline) {
        seqNow := DllCall("GetClipboardSequenceNumber", "uint")
        if (seqNow && seqNow != seqBefore)
            return true
        Sleep 10
    }
    try {
        if (A_Clipboard != "")
            return true
    }
    return false
}

; Ctrl+Enter / Shift+Enter: copy focused list clip → unmark favorite → paste into prior app.
; Highly optimized for near-instant execution (<80ms total latency).
ClipAngel_CopyUnfavoriteSelectedClip(hwnd := 0) {
    if !hwnd
        hwnd := ClipAngel_MainHwnd()
    if !hwnd
        return false
    if !ClipAngel_IsListPasteEnterContext(hwnd)
        return false

    ; Resolve prior app before closing ClipAngel
    priorHwnd := ClipAngel_ResolvePriorHwnd(0)

    ; Release modifiers immediately so ^c and unmark hotkeys don't inherit Shift/Ctrl
    SendInput "{Shift up}{Ctrl up}{Alt up}"

    root := 0
    try root := UIA.ElementFromHandle(hwnd)
    catch
        root := 0

    ; 1. Fast copy of selected clip
    if !ClipAngel_CopyFocusedListClip(hwnd) {
        ShowCenteredOverlay_Utils("❌ Clip Angel copy failed; favorite was retained.", 1800, BANNER_ACCENT_ERROR)
        return false
    }

    ; 2. Fast unmark through toolbar button or Alt+Q
    unmarked := ClipAngel_UnmarkSelectedClip(hwnd, root)
    if !unmarked {
        ShowCenteredOverlay_Utils("❌ Could not remove favorite; paste cancelled.", 2000, BANNER_ACCENT_ERROR)
        return false
    }

    ; 3. Minimize ClipAngel and restore prior app
    ClipAngel_CloseAndRestoreFocus(priorHwnd)

    if (!priorHwnd) {
        ShowCenteredOverlay_Utils("✅ Removed from favorites (no paste target).", 1500, BANNER_ACCENT_SUCCESS)
        return true
    }
    if !ClipAngel_EnsureWindowActive(priorHwnd, 300) {
        ShowCenteredOverlay_Utils("✅ Removed from favorites (could not focus paste target).", 1500,
            BANNER_ACCENT_SUCCESS)
        return true
    }
    SendInput "{Shift up}{Ctrl up}^v"
    return true
}

; Down N (optional), native Enter to paste selected clip (Clip Angel natively closes & restores target focus).
ClipAngel_SelectClipPasteThenMinimize(downCount := 0) {
    ; Alt+1–5 leave Alt logically down; without release, Enter becomes Alt+Enter (paste file).
    ClipAngel_WaitChordModifiersReleased()
    ClipAngel_ReleaseChordModifiersForSend()
    hwnd := ClipAngel_MainHwnd()
    if (hwnd) {
        dataGrid := ClipAngel_UiaGetDataGrid(hwnd)
        if (dataGrid)
            ClipAngel_UiaEnsureGridListFocus(dataGrid, hwnd)
    }
    if (downCount > 0) {
        loop downCount
            Send "{Down}"
    }
    Send "{Enter}"
}

; Poll until richTextBox has keyboard focus (after F10 toggle to preview).
ClipAngel_UiaWaitPreviewFocused(hwnd, timeoutMs := 150, root := 0) {
    if !hwnd
        return false
    if !root {
        try root := UIA.ElementFromHandle(hwnd)
        catch
            return false
    }
    if !root
        return false
    deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        preview := ClipAngel_UiaFindFirst(root, { AutomationId: "richTextBox" })
        try {
            if (preview && preview.HasKeyboardFocus)
                return true
        } catch {
        }
        Sleep CLIPANGEL_UIA_POLL_MS
    }
    return false
}

; Down N (optional), F10 → select-all → copy preview text, then minimize Clip Angel.
ClipAngel_SelectClipCopyThenMinimize(downCount := 0) {
    ClipAngel_WaitChordModifiersReleased()
    ClipAngel_ReleaseChordModifiersForSend()
    hwnd := ClipAngel_MainHwnd()
    root := 0
    dataGrid := 0
    if (hwnd) {
        try root := UIA.ElementFromHandle(hwnd)
        catch
            root := 0
        dataGrid := ClipAngel_UiaGetDataGrid(hwnd, root)
        if (dataGrid)
            ClipAngel_UiaEnsureGridListFocus(dataGrid, hwnd, root)
    }
    if (downCount > 0) {
        loop downCount
            Send "{Down}"
        ; Only brief settle if grid lost focus after Down.
        if (dataGrid) {
            focused := false
            try focused := dataGrid.HasKeyboardFocus
            catch {
            }
            if !focused
                Sleep 40
        }
    }
    Send "{F10}"
    if (hwnd)
        ClipAngel_UiaWaitPreviewFocused(hwnd, 150, root)
    Send "^a"
    Sleep 40
    Send "^c"
    try ClipWait(0.3)
    catch {
    }
    ClipAngel_CloseAndRestoreFocus(0)
}

; Open Clip Angel on all marks + Row 0, then restore prior focus for paste.
; suppressVisual (default true): park off-screen like MarkLastClipAsFavorite — no maximize flash.
; Replaces native Alt+P + fixed 200×3 settles.
ClipAngel_ActivateNativeFirstClip(priorHwnd := 0, suppressVisual := true) {
    ClipAngel_WaitChordModifiersReleased()
    ClipAngel_ReleaseChordModifiersForSend()
    targetMon := 0
    if (priorHwnd) {
        try targetMon := GetAhkMonitorIndexFromHwnd(priorHwnd)
        catch
            targetMon := 0
    }
    hwnd := 0
    root := 0
    ClipAngel_OpenForAutomation("all", targetMon, suppressVisual, &hwnd, &root)
    ClipAngel_ReleaseChordModifiersForSend()
    if (priorHwnd && !suppressVisual)
        ClipAngel_EnsureWindowActive(priorHwnd)
}

; Fresh UIA read: all-marks filter and Row 0 is the selected row. Sending ^{Home} is not this check.
ClipAngel_TopRowIsCurrent(hwnd) {
    if !hwnd
        return false
    root := 0
    try root := UIA.ElementFromHandle(hwnd)
    catch
        return false
    if !ClipAngel_MarkFilterMatchesMode(true, ClipAngel_UiaGetMarkFilterValue(hwnd, root))
        return false
    return ClipAngel_UiaIsRow0Selected(hwnd, root)
}

ClipAngel_WaitTopRowCurrent(hwnd, timeoutMs) {
    deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        if ClipAngel_TopRowIsCurrent(hwnd)
            return true
        Sleep CLIPANGEL_UIA_POLL_MS
    }
    return ClipAngel_TopRowIsCurrent(hwnd)
}

; Fast zero-UIA, zero-unpark top-clip paste:
; Sends F9 (ClearFilter(-1) -> GotoLastRow()) in the background, syncs UI thread via WM_NULL,
; then posts WM_HOTKEY Ctrl+Alt+B directly to Clip Angel while priorHwnd stays foreground.
ClipAngel_SendNativeTopItemKeys(priorHwnd := 0, suppressVisual := true) {
    ClipAngel_WaitChordModifiersReleased()
    ClipAngel_ReleaseChordModifiersForSend()
    hwnd := ClipAngel_MainHwnd()
    if (!hwnd) {
        root := 0
        if (!ClipAngel_OpenForAutomation("all", 0, true, &hwnd, &root, true) || !hwnd)
            return false
    }
    if (ClipAngel_IsWindowShown(hwnd)) {
        ClipAngel_HideWindow(hwnd)
        if (priorHwnd && !WinActive("ahk_id " priorHwnd))
            ClipAngel_EnsureWindowActive(priorHwnd)
    }
    prevDetect := A_DetectHiddenWindows
    DetectHiddenWindows true
    try {
        try ControlSend("{F9}", , "ahk_id " hwnd)
        catch {
        }
        try DllCall("user32\SendMessageTimeoutW", "ptr", hwnd, "uint", 0, "ptr", 0, "ptr", 0, "uint", 0x2, "uint", 150, "ptr*", 0)
        catch {
        }
        Sleep 15
    } finally {
        DetectHiddenWindows prevDetect
    }
    ClipAngel_ReleaseChordModifiersForSend()
    if (priorHwnd && !WinActive("ahk_id " priorHwnd))
        ClipAngel_EnsureWindowActive(priorHwnd)
    if !ClipAngel_PostHotkey("b", "ca")
        SendInput "^!b"
    return true
}

; Send top list item via Clip Angel native keys. Minimizes Clip Angel and restores prior focus after paste.
ClipAngel_SendTopListItem(priorHwnd := 0) {
    if !ClipAngel_TryAcquireAutomationLock()
        return false
    priorHwnd := ClipAngel_ResolvePriorHwnd(priorHwnd)
    ok := false
    try {
        ok := ClipAngel_SendNativeTopItemKeys(priorHwnd)
        if !ok
            ShowCenteredOverlay_Utils("❌ Top clip was not selected, so nothing was pasted.", 2000, BANNER_ACCENT_ERROR)
    } catch Error as e {
        ShowCenteredOverlay_Utils("❌ Clip Angel paste failed: " . e.Message, 2500, BANNER_ACCENT_ERROR)
        ok := false
    } finally {
        ClipAngel_CloseAndRestoreFocus(priorHwnd)
        ClipAngel_ReleaseAutomationLock()
    }
    return ok
}

; Paste N top-list items in order. Opens once, incremental paste between items, minimizes + restores prior focus at end.
ClipAngel_SendTopListItemSequential(count, priorHwnd := 0) {
    if (!IsInteger(count))
        return false
    n := Integer(count)
    if (n < 1)
        return false
    if !ClipAngel_TryAcquireAutomationLock()
        return false
    priorHwnd := ClipAngel_ResolvePriorHwnd(priorHwnd)
    ok := false
    try {
        ClipAngel_WaitChordModifiersReleased()
        ClipAngel_ReleaseChordModifiersForSend()
        topOk := true
        loop n {
            if (A_Index = 1) {
                if !ClipAngel_SendNativeTopItemKeys(priorHwnd) {
                    ShowCenteredOverlay_Utils("❌ Top clip was not selected, so nothing was pasted.", 2000,
                        BANNER_ACCENT_ERROR)
                    topOk := false
                    break
                }
            } else {
                Sleep(CLIPANGEL_SEQUENTIAL_PASTE_GAP_MS)
                ClipAngel_ReleaseChordModifiersForSend()
                if !ClipAngel_PostHotkey("b", "ca")
                    SendInput "^!b"
            }
            Sleep(CLIPANGEL_INCREMENTAL_PASTE_SETTLE_MS)
        }
        ok := topOk
    } catch Error as e {
        ShowCenteredOverlay_Utils("❌ Clip Angel sequential paste failed: " . e.Message, 2500, BANNER_ACCENT_ERROR)
        ok := false
    } finally {
        ClipAngel_CloseAndRestoreFocus(priorHwnd)
        ClipAngel_ReleaseAutomationLock()
    }
    return ok
}

; target: "first" = top grid row (Row 0 / newest), "last" = last row returned by UIA FindAll
; (virtualized lists may only expose visible rows - use "first" for reliable top-clip behavior).
ClipAngel_UiaGetMarkFilterElement(hwnd, root := 0) {
    try {
        if !root {
            root := UIA.ElementFromHandle(hwnd)
            if !root
                return 0
        }
        return ClipAngel_UiaFindFirst(root, { AutomationId: "MarkFilter", Type: 50003 })
    } catch {
        return 0
    }
}

ClipAngel_UiaGetMarkFilterValue(hwnd, root := 0) {
    try {
        mf := ClipAngel_UiaGetMarkFilterElement(hwnd, root)
        return mf ? mf.Value : ""
    } catch {
        return ""
    }
}

; MarkFilter combo: leave "favorite" (or any non-all) for "all marks" via dropdown (fast fallback).
ClipAngel_UiaSetMarkFilterAllMarks(hwnd, root := 0) {
    if !hwnd
        return false
    try {
        if !root {
            root := UIA.ElementFromHandle(hwnd)
            if !root
                return false
        }
        mf := ClipAngel_UiaFindFirst(root, { AutomationId: "MarkFilter", Type: 50003 })
        if !mf
            return false
        if (StrLower(Trim(mf.Value)) = "all marks")
            return true
        mf.SetFocus()
        mf.Click()
        Sleep 30
        Send "{Home}"
        Sleep 30
        Send "{Tab}"
        Sleep 30
        return (StrLower(Trim(ClipAngel_UiaGetMarkFilterValue(hwnd, root))) = "all marks")
    } catch {
        return false
    }
}

; MarkFilter combo → favorites (second item after "all marks" in Clip Angel dropdown).
ClipAngel_UiaSetMarkFilterFavorites(hwnd, root := 0) {
    if !hwnd
        return false
    try {
        if !root {
            root := UIA.ElementFromHandle(hwnd)
            if !root
                return false
        }
        mf := ClipAngel_UiaFindFirst(root, { AutomationId: "MarkFilter", Type: 50003 })
        if !mf
            return false
        if InStr(StrLower(Trim(mf.Value)), "favor")
            return true
        mf.SetFocus()
        mf.Click()
        Sleep 30
        Send "{Home}{Down}"
        Sleep 30
        Send "{Enter}"
        Sleep 30
        if InStr(StrLower(Trim(ClipAngel_UiaGetMarkFilterValue(hwnd, root))), "favor")
            return true
        ; List-item pick after expand (dropdown labels vary by locale).
        try {
            if mf.GetPropertyValue(UIA.Property.IsExpandCollapsePatternAvailable)
                mf.ExpandCollapsePattern.Expand()
        } catch {
        }
        Sleep 40
        for item in mf.FindAll({ Type: 50007 }) { ; ListItem
            n := "", v := ""
            try n := item.Name
            catch {
            }
            try v := item.Value
            catch {
            }
            if InStr(StrLower(n . " " . v), "favor") {
                try {
                    if item.GetPropertyValue(UIA.Property.IsSelectionItemPatternAvailable)
                        item.SelectionItemPattern.Select()
                    else
                        item.Click()
                } catch {
                    try item.Click()
                    catch {
                    }
                }
                deadline := A_TickCount + 200
                while (A_TickCount < deadline) {
                    if InStr(StrLower(Trim(ClipAngel_UiaGetMarkFilterValue(hwnd, root))), "favor")
                        return true
                    Sleep CLIPANGEL_UIA_POLL_MS
                }
                break
            }
        }
        return InStr(StrLower(Trim(ClipAngel_UiaGetMarkFilterValue(hwnd, root))), "favor")
    } catch {
        return false
    }
}

; List menu: "Show all marks" / "Show only favorite" (same as Ctrl+1 / Ctrl+2).
ClipAngel_UiaInvokeListMarkFilter(hwnd, wantAll, root := 0) {
    if !hwnd
        return false
    try {
        if !root {
            root := UIA.ElementFromHandle(hwnd)
            if !root
                return false
        }
        listItem := ClipAngel_TrySavedMenu(root, "List")
        if !listItem
            listItem := ClipAngel_UiaFindFirst(root, { Type: 50011, Name: "List" })
        if !listItem || !ClipAngel_UiaInvokeElement(listItem)
            return false
        names := wantAll
            ? ["Show all marks", "all marks"]
                : ["Show only favorite", "Show only favorites", "favorite"]
        item := ClipAngel_TrySavedMenu(root, wantAll ? "ShowAllMarks" : "ShowOnlyFavorite")
        if !item {
            try desktop := UIA.GetRootElement()
            catch
                desktop := 0
            if desktop
                item := ClipAngel_TrySavedMenu(desktop, wantAll ? "ShowAllMarks" : "ShowOnlyFavorite")
        }
        if item
            names := []
        deadline := A_TickCount + 180
        while (A_TickCount < deadline) {
            for name in names {
                item := ClipAngel_UiaFindMenuItem([root], { Type: 50011, Name: name })
                if !item {
                    try desktop := UIA.GetRootElement()
                    catch
                        desktop := 0
                    if desktop
                        item := ClipAngel_UiaFindMenuItem([root, desktop], { Type: 50011, Name: name })
                }
                if item
                    break
            }
            if item
                break
            Sleep CLIPANGEL_UIA_POLL_MS
        }
        if !item {
            ClipAngel_ReleaseChordModifiersForSend()
            ClipAngel_SendToHwnd(hwnd, "{Escape}")
            return false
        }
        if !ClipAngel_UiaInvokeElement(item)
            return false
        deadline := A_TickCount + 220
        while (A_TickCount < deadline) {
            if ClipAngel_MarkFilterMatchesMode(wantAll, ClipAngel_UiaGetMarkFilterValue(hwnd, root))
                return true
            Sleep CLIPANGEL_UIA_POLL_MS
        }
        return ClipAngel_MarkFilterMatchesMode(wantAll, ClipAngel_UiaGetMarkFilterValue(hwnd, root))
    } catch {
        return false
    }
}

; Apply MarkFilter for Alt+P/B. ControlSend alone often fails when Clip Angel is already focused;
; prefer grid-focused SendInput (does not trip Shift-keys HotIf at SendLevel 0), then UIA fallbacks.
ClipAngel_ApplyMarkFilterMode(wantAll, hwnd, root := 0) {
    if !hwnd
        return false
    if !root {
        try root := UIA.ElementFromHandle(hwnd)
        catch
            root := 0
    }
    mf := ClipAngel_UiaGetMarkFilterElement(hwnd, root)
    mfVal() {
        try return mf ? mf.Value : ClipAngel_UiaGetMarkFilterValue(hwnd, root)
        catch
            return ClipAngel_UiaGetMarkFilterValue(hwnd, root)
    }
    if ClipAngel_MarkFilterMatchesMode(wantAll, mfVal())
        return true
    global g_ClipAngelFavoriteSuppressActive
    if g_ClipAngelFavoriteSuppressActive {
        keys := wantAll ? "^1" : "^2"
        try ControlSend(keys, , "ahk_id " hwnd)
        catch {
        }
        deadline := A_TickCount + 150
        while (A_TickCount < deadline) {
            if !mf
                mf := ClipAngel_UiaGetMarkFilterElement(hwnd, root)
            if ClipAngel_MarkFilterMatchesMode(wantAll, mfVal())
                return true
            Sleep CLIPANGEL_UIA_POLL_MS
        }
        if wantAll {
            if ClipAngel_UiaSetMarkFilterAllMarks(hwnd, root)
                return true
        } else if ClipAngel_UiaSetMarkFilterFavorites(hwnd, root) {
            return true
        }
        if ClipAngel_UiaInvokeListMarkFilter(hwnd, wantAll, root)
            return true
        return ClipAngel_MarkFilterMatchesMode(wantAll, mfVal())
    }
    if !WinActive("ahk_id " hwnd)
        ClipAngel_EnsureWindowActive(hwnd, 200)
    try {
        dataGrid := ClipAngel_UiaGetDataGrid(hwnd, root)
        if dataGrid
            try dataGrid.SetFocus()
    } catch {
    }
    ClipAngel_ReleaseChordModifiersForSend()
    keys := wantAll ? "^1" : "^2"
    priorSendLevel := A_SendLevel
    SendLevel 0
    if g_ClipAngelFavoriteSuppressActive
        ClipAngel_SendToHwnd(hwnd, keys)
    else
        SendInput keys
    ClipAngel_ReturnFocusFromMainMenu(hwnd)
    deadline := A_TickCount + CLIPANGEL_MARKFILTER_WAIT_MS
    while (A_TickCount < deadline) {
        if !mf
            mf := ClipAngel_UiaGetMarkFilterElement(hwnd, root)
        if ClipAngel_MarkFilterMatchesMode(wantAll, mfVal()) {
            SendLevel priorSendLevel
            return true
        }
        Sleep CLIPANGEL_UIA_POLL_MS
    }
    SendLevel priorSendLevel
    ; ControlSend retry (cold open / unfocused child).
    try ControlSend(keys, , "ahk_id " hwnd)
    catch {
    }
    deadline := A_TickCount + 150
    while (A_TickCount < deadline) {
        if !mf
            mf := ClipAngel_UiaGetMarkFilterElement(hwnd, root)
        if ClipAngel_MarkFilterMatchesMode(wantAll, mfVal())
            return true
        Sleep CLIPANGEL_UIA_POLL_MS
    }
    if wantAll {
        if ClipAngel_NativeSendShiftP(hwnd, 220, root)
            return true
        if ClipAngel_UiaSetMarkFilterAllMarks(hwnd, root)
            return true
    } else if ClipAngel_UiaSetMarkFilterFavorites(hwnd, root) {
        return true
    }
    if ClipAngel_UiaInvokeListMarkFilter(hwnd, wantAll, root)
        return true
    return ClipAngel_MarkFilterMatchesMode(wantAll, mfVal())
}

; One native Shift+P at SendLevel 0 (OnSubmitO runs under #InputLevel 10; default Send is ignored by ClipAngel).
ClipAngel_NativeSendShiftP(hwnd, timeoutMs := 220, root := 0) {
    global g_ClipAngelFavoriteSuppressActive
    if !root {
        try root := UIA.ElementFromHandle(hwnd)
        catch
            root := 0
    }
    if (StrLower(Trim(ClipAngel_UiaGetMarkFilterValue(hwnd, root))) = "all marks")
        return true
    if !g_ClipAngelFavoriteSuppressActive {
        if !WinActive("ahk_id " hwnd)
            ClipAngel_EnsureWindowActive(hwnd, 200)
    }
    ClipAngel_ReleaseChordModifiersForSend()
    try {
        dataGrid := ClipAngel_UiaGetDataGrid(hwnd, root)
        if dataGrid
            try dataGrid.SetFocus()
    } catch {
    }
    priorSendLevel := A_SendLevel
    SendLevel 0
    if g_ClipAngelFavoriteSuppressActive
        ClipAngel_SendToHwnd(hwnd, "+p")
    else
        SendInput "+p"
    deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        if (StrLower(Trim(ClipAngel_UiaGetMarkFilterValue(hwnd, root))) = "all marks") {
            SendLevel priorSendLevel
            return true
        }
        Sleep 15
    }
    SendLevel priorSendLevel
    return (StrLower(Trim(ClipAngel_UiaGetMarkFilterValue(hwnd, root))) = "all marks")
}

; Select first list row: focus grid when cheap, then Ctrl+Home only (no UIA select/verify).
ClipAngel_FastEnsureRow0(hwnd, root := 0) {
    global g_ClipAngelFavoriteSuppressActive
    if !hwnd
        return false
    if g_ClipAngelFavoriteSuppressActive
        return ClipAngel_UiaEnsureRow0Selected(hwnd, true, root)
    if !root {
        try root := UIA.ElementFromHandle(hwnd)
        catch
            root := 0
    }
    dataGrid := ClipAngel_UiaGetDataGrid(hwnd, root)
    if dataGrid {
        try dataGrid.SetFocus()
        catch {
        }
    }
    priorSendLevel := A_SendLevel
    SendLevel 0
    ClipAngel_ReleaseChordModifiersForSend()
    if g_ClipAngelFavoriteSuppressActive
        ClipAngel_SendToHwnd(hwnd, "^{Home}")
    else
        SendInput "^{Home}"
    SendLevel priorSendLevel
    ClipAngel_ReturnFocusFromMainMenu(hwnd)
    return true
}

; Native Shift+P to leave favorites filter; fast UIA MarkFilter fallback when synthetic Send is ignored.
ClipAngel_LeaveFavoritesFilter(hwnd) {
    global g_ClipAngelFavoriteSuppressActive
    result := Map("method", "none", "ok", false, "before", "", "after", "", "row0Selected", false)
    if !hwnd
        return result
    root := 0
    try root := UIA.ElementFromHandle(hwnd)
    catch
        root := 0
    if g_ClipAngelFavoriteSuppressActive {
        result["before"] := ClipAngel_UiaGetMarkFilterValue(hwnd, root)
        result["ok"] := ClipAngel_ApplyMarkFilterMode(true, hwnd, root)
        result["method"] := "suppressed_apply_mark_filter"
        result["after"] := ClipAngel_UiaGetMarkFilterValue(hwnd, root)
        result["row0Selected"] := ClipAngel_FastEnsureRow0(hwnd, root)
        return result
    }
    result["before"] := ClipAngel_UiaGetMarkFilterValue(hwnd, root)
    if (StrLower(Trim(result["before"])) = "all marks") {
        result["ok"] := true
        result["method"] := "already_all_marks"
        result["after"] := result["before"]
        result["row0Selected"] := ClipAngel_FastEnsureRow0(hwnd, root)
        return result
    }
    if ClipAngel_NativeSendShiftP(hwnd, 220, root) {
        result["ok"] := true
        result["method"] := "native_shift_p"
        result["after"] := ClipAngel_UiaGetMarkFilterValue(hwnd, root)
        result["row0Selected"] := ClipAngel_UiaIsRow0Selected(hwnd, root) || ClipAngel_FastEnsureRow0(hwnd, root)
        return result
    }
    if ClipAngel_UiaSetMarkFilterAllMarks(hwnd, root) {
        result["ok"] := true
        result["method"] := "uia_combo"
        result["after"] := ClipAngel_UiaGetMarkFilterValue(hwnd, root)
        result["row0Selected"] := ClipAngel_FastEnsureRow0(hwnd, root)
        return result
    }
    result["after"] := ClipAngel_UiaGetMarkFilterValue(hwnd, root)
    return result
}

ClipAngel_UiaIsRow0Selected(hwnd, root := 0) {
    try {
        if !root {
            root := UIA.ElementFromHandle(hwnd)
            if !root
                return false
        }
        dataGrid := ClipAngel_UiaGetDataGrid(hwnd, root)
        if !dataGrid
            return false
        row0 := ClipAngel_UiaResolveRow0(dataGrid)
        if !row0
            return false
        return ClipAngel_UiaRow0IsSelected(row0, dataGrid, ClipAngel_UiaGridHasSelectionPattern(dataGrid))
    } catch {
        return false
    }
}

; Force Row 0 selected and grid keyboard focus before mark-favorite.
; force=false (default): skip select work when Row 0 already selected (LeaveFavorites / WaitForListReady).
; Pass root when already attached. During favorite suppress, do not steal foreground.
; Does not call BeginFavoriteSuppress — caller owns suppress once.
ClipAngel_PrepareFavoriteAltQ(hwnd, root := 0) {
    global g_ClipAngelFavoriteSuppressActive
    if !hwnd
        return false
    if !g_ClipAngelFavoriteSuppressActive
        ClipAngel_EnsureWindowActive(hwnd)
    if !root {
        try root := UIA.ElementFromHandle(hwnd)
        catch {
            root := 0
        }
    }
    ClipAngel_UiaEnsureRow0Selected(hwnd, false, root)
    if !g_ClipAngelFavoriteSuppressActive {
        dataGrid := ClipAngel_UiaGetDataGrid(hwnd, root)
        if dataGrid {
            row0 := ClipAngel_UiaResolveRow0(dataGrid)
            if row0 {
                try row0.SetFocus()
                catch {
                }
            }
            ClipAngel_UiaEnsureGridListFocus(dataGrid, hwnd, root)
        }
    }
    if g_ClipAngelFavoriteSuppressActive
        ClipAngel_ApplyFavoriteSessionOpacity(hwnd)
    return true
}

; True when Row 0 favorite checkbox is on (empty/missing cell => false).
ClipAngel_Row0FavoriteIsOn(hwnd) {
    if !hwnd
        return false
    try {
        root := UIA.ElementFromHandle(hwnd)
        if !root
            return false
        dataGrid := ClipAngel_UiaGetDataGrid(hwnd, root)
        if !dataGrid
            return false
        row0 := ClipAngel_UiaResolveRow0(dataGrid)
        if !row0
            return false
        favCell := ClipAngel_FindFavoriteCell(row0)
        return favCell && ClipAngel_FavoriteCellIsOn(favCell)
    } catch {
        return false
    }
}

; Favorite mark often appears only as a star in Title RTF (no Favorite UIA column).
; Pass root when caller already attached to avoid a second ElementFromHandle.
ClipAngel_Row0TitleLooksFavorited(hwnd, root := 0) {
    if !hwnd
        return false
    try {
        if !root {
            root := UIA.ElementFromHandle(hwnd)
            if !root
                return false
        }
        dataGrid := ClipAngel_UiaGetDataGrid(hwnd, root)
        if !dataGrid
            return false
        row0 := ClipAngel_UiaResolveRow0(dataGrid)
        if !row0
            return false
        titleCell := ClipAngel_UiaFindFirst(row0, { Type: 50006, Name: "Title Row 0" })
        if !titleCell
            return false
        val := ""
        try val := titleCell.Value
        catch {
            return false
        }
        if (val = "" || val = "(null)")
            return false
        ; RTF may encode ⭐ as \u11088? or literal; also accept filled star glyphs.
        return RegExMatch(val, "i)(\\u11088|\\u2[Bb]50|⭐|★)")
    } catch {
        return false
    }
}

; Clip menu keyboard open — single Alt+C chord (never bare {Alt}; that highlights Window first).
ClipAngel_OpenClipMenuViaKeyboard(hwnd := 0) {
    ClipAngel_ReleaseChordModifiersForSend()
    ClipAngel_SendToHwnd(hwnd, "!c")
    Sleep 40
    return true
}

; Clip > Mark as favorite is ShortcutKeys Alt+Q. WinForms runs that only while the form is active.
; If Alt lands on the ribbon, put focus back on the list and send the chord once more. No Clip menu.
ClipAngel_SendMarkFavoriteAltQ(hwnd) {
    if !hwnd
        return false
    ClipAngel_ReleaseChordModifiersForSend()
    if !WinActive("ahk_id " hwnd) {
        try WinActivate("ahk_id " hwnd)
        if !WinWaitActive("ahk_id " hwnd, , 0.25)
            return false
    }
    loop 2 {
        Send "!q"
        if !ClipAngel_KeyboardFocusIsMainMenu()
            return true
        ClipAngel_ReturnFocusFromMainMenu(hwnd)
    }
    return false
}

; Clip > Unmark as favorite is ShortcutKeys Alt+W (resetFavouriteToolStripMenuItem).
; Bypasses LoadedClipRowReader check on toolStripButtonMarkFavorite. Fast (<15ms).
ClipAngel_SendUnmarkFavoriteAltW(hwnd) {
    if !hwnd
        return false
    ClipAngel_ReleaseChordModifiersForSend()
    if !WinActive("ahk_id " hwnd) {
        try WinActivate("ahk_id " hwnd)
        if !WinWaitActive("ahk_id " hwnd, , 0.25)
            return false
    }
    loop 2 {
        Send "!w"
        if !ClipAngel_KeyboardFocusIsMainMenu()
            return true
        ClipAngel_ReturnFocusFromMainMenu(hwnd)
    }
    return false
}

; Shared Clip menu item lookup by AutomationId then localized display names.
ClipAngel_UiaWaitMenuItemByIdOrNames(searchRoots, automationId, names, timeoutMs := 200) {
    if (automationId != "") {
        item := ClipAngel_UiaFindMenuItem(searchRoots, { Type: 50011, AutomationId: automationId })
        if item
            return item
    }
    deadline := A_TickCount + timeoutMs
    loop {
        if (automationId != "") {
            item := ClipAngel_UiaFindMenuItem(searchRoots, { Type: 50011, AutomationId: automationId })
            if item
                return item
        }
        for name in names {
            item := ClipAngel_UiaFindMenuItem(searchRoots, { Type: 50011, Name: name })
            if item
                return item
        }
        if (A_TickCount >= deadline)
            break
        Sleep CLIPANGEL_UIA_POLL_MS
    }
    return 0
}

; Clip > Unmark as favorite. Alt+W is the Window menu key and leaves the ribbon focused.
ClipAngel_UiaWaitUnmarkFavoriteMenuItem(searchRoots, timeoutMs := 200) {
    return ClipAngel_UiaWaitMenuItemByIdOrNames(searchRoots, "resetFavouriteToolStripMenuItem",
        ["Unmark as favorite", "Unmark favorite", "Remove favorite", "Desmarcar como favorito",
        "Desmarcar favorito"], timeoutMs)
}

ClipAngel_InvokeClipMenuFavoriteItem(hwnd, savedId, automationId, names, root := 0,
    topMenuSavedId := "Clip", topMenuAutoId := "clipToolStripMenuItem", topMenuNames := 0) {
    global g_ClipAngelFavoriteSuppressActive
    if !hwnd
        return false
    if !IsObject(topMenuNames)
        topMenuNames := ["Clip", "Recortar"]
    try {
        if !root {
            root := UIA.ElementFromHandle(hwnd)
            if !root
                return false
        }
        clipMenu := ClipAngel_TrySavedMenu(root, topMenuSavedId)
        if !clipMenu && topMenuAutoId != ""
            clipMenu := ClipAngel_UiaFindFirst(root, { Type: 50011, AutomationId: topMenuAutoId })
        if !clipMenu {
            for tName in topMenuNames {
                clipMenu := ClipAngel_UiaFindFirst(root, { Type: 50011, Name: tName })
                if clipMenu
                    break
            }
        }
        if !clipMenu {
            try {
                ms := root.FindFirst({ AutomationId: "menuStrip1" })
                if ms {
                    for mi in ms.FindAll({ Scope: 2 }) {
                        aid := ""
                        nm := ""
                        try aid := mi.AutomationId
                        try nm := mi.Name
                        matchedTop := (topMenuAutoId != "" && aid = topMenuAutoId)
                        if !matchedTop {
                            for tName in topMenuNames {
                                if (nm = tName) {
                                    matchedTop := true
                                    break
                                }
                            }
                        }
                        if (matchedTop) {
                            clipMenu := mi
                            break
                        }
                    }
                }
            } catch {
            }
        }
        if clipMenu {
            if !ClipAngel_UiaInvokeElement(clipMenu) {
                if g_ClipAngelFavoriteSuppressActive
                    return false
                if (topMenuAutoId = "clipToolStripMenuItem")
                    ClipAngel_OpenClipMenuViaKeyboard(hwnd)
                else
                    return false
            }
        } else {
            if g_ClipAngelFavoriteSuppressActive
                return false
            if (topMenuAutoId = "clipToolStripMenuItem")
                ClipAngel_OpenClipMenuViaKeyboard(hwnd)
            else
                return false
        }
        item := ClipAngel_TrySavedMenu(root, savedId)
        if !item
            item := ClipAngel_UiaWaitMenuItemByIdOrNames([root], automationId, names, 150)
        if !item {
            ; Check any popup/dropdown window belonging to ClipAngel (fast, isolated to ClipAngel)
            prevDetect := A_DetectHiddenWindows
            DetectHiddenWindows true
            try {
                for popHwnd in WinGetList("ahk_exe ClipAngel.exe") {
                    if (popHwnd != hwnd) {
                        try {
                            popRoot := UIA.ElementFromHandle(popHwnd)
                            item := ClipAngel_UiaWaitMenuItemByIdOrNames([popRoot], automationId, names, 150)
                            if item
                                break
                        }
                    }
                }
            } finally {
                DetectHiddenWindows prevDetect
            }
        }
        if !item {
            desktop := 0
            try desktop := UIA.GetRootElement()
            catch {
            }
            if desktop {
                item := ClipAngel_TrySavedMenu(desktop, savedId)
                if !item
                    item := ClipAngel_UiaWaitMenuItemByIdOrNames([desktop], automationId, names, 150)
            }
        }
        if !item {
            ClipAngel_DismissOpenMenus(hwnd)
            return false
        }
        return ClipAngel_UiaInvokeElement(item)
    } catch {
        ClipAngel_DismissOpenMenus(hwnd)
        return false
    }
}

; Guarantee any open Clip Angel WinForms menu/dropdown (e.g. Clip ribbon tab) is closed without stealing focus.
ClipAngel_DismissOpenMenus(hwnd := 0) {
    global g_ClipAngelFavoriteSuppressActive
    if !hwnd
        hwnd := ClipAngel_MainHwnd()
    prevDetect := A_DetectHiddenWindows
    DetectHiddenWindows true
    try {
        for popHwnd in WinGetList("ahk_exe ClipAngel.exe") {
            if (popHwnd != hwnd) {
                try PostMessage(0x001F, 0, 0, , "ahk_id " popHwnd) ; WM_CANCELMODE
                catch {
                }
            }
        }
    } finally {
        DetectHiddenWindows prevDetect
    }
    if (hwnd) {
        try PostMessage(0x001F, 0, 0, , "ahk_id " hwnd) ; WM_CANCELMODE
        catch {
        }
        if (g_ClipAngelFavoriteSuppressActive) {
            try ControlSend("{Escape}", , "ahk_id " hwnd)
            catch {
            }
        } else {
            ClipAngel_ReleaseChordModifiersForSend()
            ClipAngel_SendToHwnd(hwnd, "{Escape}")
        }
    }
}

ClipAngel_InvokeMarkFavoriteViaMenu(hwnd, root := 0) {
    return ClipAngel_InvokeClipMenuFavoriteItem(hwnd, "MarkFavorite", "setFavouriteToolStripMenuItem",
        ["Mark as favorite", "Mark favorite", "Marcar como favorito"], root)
}

ClipAngel_InvokeUnmarkFavoriteViaMenu(hwnd, root := 0) {
    return ClipAngel_InvokeClipMenuFavoriteItem(hwnd, "UnmarkFavorite", "resetFavouriteToolStripMenuItem",
        ["Unmark as favorite", "Unmark favorite", "Remove favorite", "Desmarcar como favorito",
        "Desmarcar favorito"], root)
}

ClipAngel_InvokeDeleteNonFavoritesViaMenu(hwnd, root := 0) {
    return ClipAngel_InvokeClipMenuFavoriteItem(hwnd, "DeleteNonFavorites",
        "deleteAllNonFavoriteToolStripMenuItem",
        ["Delete all non favorite", "Delete all non-favorite", "Delete all non-favorite clips",
        "Excluir todos os clipes não favoritos"],
        root, "List", "listToolStripMenuItem", ["List", "Lista"])
}

; Trigger ClipAngel.Main.ClearFilter() -> ReloadList() in the background (F7) so
; its in-memory DataTable drops rows deleted directly from db.sqlite.
ClipAngel_TriggerBackgroundReloadList(hwnd := 0) {
    if !hwnd
        hwnd := ClipAngel_MainHwnd()
    if !hwnd
        return false
    prevDetect := A_DetectHiddenWindows
    DetectHiddenWindows true
    try {
        ControlSend("{F7}", , "ahk_id " hwnd)
        return true
    } catch {
        return false
    } finally {
        DetectHiddenWindows prevDetect
    }
}

; Finds the "Yes"/"Sim"/"OK" button hwnd inside a #32770 confirmation dialog (never picks No/Cancel).
ClipAngel_FindYesButtonHwnd(dlgHwnd) {
    fallbackBtn := 0
    try {
        for ctrlHwnd in WinGetControlsHwnd("ahk_id " dlgHwnd) {
            cls := ""
            txt := ""
            try cls := WinGetClass("ahk_id " ctrlHwnd)
            catch {
            }
            if (cls != "Button")
                continue
            try txt := StrLower(Trim(StrReplace(ControlGetText("ahk_id " ctrlHwnd), "&", "")))
            catch {
                txt := ""
            }
            if (txt = "yes" || txt = "sim" || txt = "ok")
                return ctrlHwnd
            if (!fallbackBtn && txt != "no" && txt != "não" && txt != "nao" && txt != "cancel" && txt != "cancelar")
                fallbackBtn := ctrlHwnd
        }
    } catch {
    }
    return fallbackBtn
}

; Single pass to confirm Clip Angel's delete-non-favorites #32770 (or owned) prompt.
; Returns true if a dialog was found and closed.
ClipAngel_TryConfirmDeleteDialogOnce(allowActivateFallback := false) {
    prevDetect := A_DetectHiddenWindows
    DetectHiddenWindows true
    try {
        for dlgHwnd in WinGetList("ahk_exe ClipAngel.exe ahk_class #32770") {
            madeTransparent := false
            try {
                WinSetTransparent(0, "ahk_id " dlgHwnd)
                madeTransparent := true
            } catch {
            }
            try SendMessage(0x0006, 1, 0, , "ahk_id " dlgHwnd, , , , 80) ; WM_ACTIVATE (WA_ACTIVE)
            catch {
            }
            yesHwnd := ClipAngel_FindYesButtonHwnd(dlgHwnd)
            if (yesHwnd) {
                try ControlClick("ahk_id " yesHwnd, , , "Left", 1, "NA")
                catch {
                }
                try SendMessage(0x00F5, 0, 0, , "ahk_id " yesHwnd, , , , 100) ; BM_CLICK
                catch {
                }
                try PostMessage(0x00F5, 0, 0, , "ahk_id " yesHwnd) ; BM_CLICK
                catch {
                }
            }
            try SendMessage(0x0111, 6, yesHwnd, , "ahk_id " dlgHwnd, , , , 100) ; WM_COMMAND IDYES
            catch {
            }
            try SendMessage(0x0111, 1, yesHwnd, , "ahk_id " dlgHwnd, , , , 100) ; WM_COMMAND IDOK
            catch {
            }
            closeDeadline := A_TickCount + 150
            while (A_TickCount < closeDeadline) {
                if !WinExist("ahk_id " dlgHwnd)
                    return true
                Sleep 15
            }
            if (allowActivateFallback && WinExist("ahk_id " dlgHwnd)) {
                try {
                    if (madeTransparent) {
                        WinSetTransparent("Off", "ahk_id " dlgHwnd)
                        madeTransparent := false
                    }
                    WinActivate("ahk_id " dlgHwnd)
                    if WinWaitActive("ahk_id " dlgHwnd, , 0.3) {
                        if (yesHwnd) {
                            try ControlClick("ahk_id " yesHwnd, , , "Left", 1)
                            catch {
                            }
                            Sleep 25
                        }
                        if WinExist("ahk_id " dlgHwnd)
                            SendInput("{Enter}")
                        Sleep 25
                        if WinExist("ahk_id " dlgHwnd)
                            SendInput("!y")
                        Sleep 25
                        if WinExist("ahk_id " dlgHwnd)
                            SendInput("!s")
                    }
                } catch {
                }
                closeDeadline2 := A_TickCount + 250
                while (A_TickCount < closeDeadline2) {
                    if !WinExist("ahk_id " dlgHwnd)
                        return true
                    Sleep 15
                }
            }
            if !WinExist("ahk_id " dlgHwnd)
                return true
            if (madeTransparent) {
                try WinSetTransparent("Off", "ahk_id " dlgHwnd)
                catch {
                }
            }
        }
    } finally {
        DetectHiddenWindows prevDetect
    }
    return false
}

; Confirm Clip Angel's delete-non-favorites #32770 prompt in the background without stealing focus.
; Falls back to brief activation if background messages do not dismiss the modal dialog.
ClipAngel_ConfirmDeleteNonFavoritesDialogBackground(timeoutMs := 1200) {
    deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        remaining := deadline - A_TickCount
        ; Allow brief activation fallback once we are past the initial background-only window.
        if (ClipAngel_TryConfirmDeleteDialogOnce(remaining < 500))
            return true
        Sleep 25
    }
    return false
}

; Unmark the selected clip as favorite via multiple reliable strategies:
; 1. Fast direct Alt+W chord (WinForms shortcut for resetFavouriteToolStripMenuItem).
;    Executes SetRowMark("Favorite", false, true, false).
;    Bypasses LoadedClipRowReader check on toolStripButtonMarkFavorite. Fast (<15ms).
; 2. Clip menu > Unmark as favorite (resetFavouriteToolStripMenuItem via UIA)
; 3. Top toolbar button toolStripButtonMarkFavorite (direct WinForms toggle)
; Verifies unmarking succeeded; returns true if unmark was applied.
ClipAngel_UnmarkSelectedClip(hwnd, root := 0, dataGrid := 0) {
    if !hwnd
        return false
    if !root {
        try root := UIA.ElementFromHandle(hwnd)
        catch
            root := 0
    }

    ; Strategy 1: Direct Alt+W chord (WinForms shortcut for resetFavouriteToolStripMenuItem)
    if ClipAngel_SendUnmarkFavoriteAltW(hwnd) {
        return true
    }

    ; Strategy 2: Clip menu > Unmark as favorite (resetFavouriteToolStripMenuItem)
    if ClipAngel_InvokeUnmarkFavoriteViaMenu(hwnd, root) {
        Sleep 50
        ClipAngel_ReturnFocusFromMainMenu(hwnd)
        return true
    }

    ; Strategy 3: Top toolbar button toolStripButtonMarkFavorite
    favBtn := 0
    if root {
        try {
            for child in root.FindAll({ Scope: 2 }) {
                if (child.AutomationId = "toolStripTop") {
                    for btn in child.FindAll({ Scope: 2 }) {
                        if (btn.AutomationId = "toolStripButtonMarkFavorite") {
                            favBtn := btn
                            break
                        }
                    }
                    break
                }
            }
        } catch {
        }
        if !favBtn {
            try favBtn := root.FindFirst({ AutomationId: "toolStripButtonMarkFavorite" })
        }
    }
    if favBtn {
        ClipAngel_UiaInvokeElement(favBtn)
        Sleep 50
        return true
    }

    return false
}

; Try background UIA mark favorite (toolbar button, Clip > Mark as favorite menu, then ControlSend Alt+Q) without WinActivate.
ClipAngel_TryMarkFavoriteBackgroundUia(hwnd, root, newestId := 0) {
    if (!hwnd || !IsObject(root))
        return false
    ClipAngel_UiaEnsureRow0Selected(hwnd, false, root)
    liveNewest := ClipAngelDb_Newest()
    verifyId := (liveNewest && liveNewest["id"] > 0) ? liveNewest["id"] : newestId
    confirmSaved() {
        if (verifyId > 0) {
            dbRes := ClipAngel_WaitDbFavoriteOn(verifyId, 600)
            if (dbRes = true)
                return true
            if (dbRes = false)
                return false
        }
        return ClipAngel_Row0TitleLooksFavorited(hwnd, root)
    }

    favBtn := 0
    try {
        for child in root.FindAll({ Scope: 2 }) {
            if (child.AutomationId = "toolStripTop") {
                for btn in child.FindAll({ Scope: 2 }) {
                    if (btn.AutomationId = "toolStripButtonMarkFavorite") {
                        favBtn := btn
                        break
                    }
                }
                break
            }
        }
    } catch {
    }
    if (!favBtn) {
        try favBtn := root.FindFirst({ AutomationId: "toolStripButtonMarkFavorite" })
        catch {
            favBtn := 0
        }
    }
    if (favBtn && ClipAngel_UiaInvokeElement(favBtn)) {
        if (confirmSaved())
            return true
    }
    loop 2 {
        if (ClipAngel_InvokeMarkFavoriteViaMenu(hwnd, root)) {
            if (confirmSaved())
                return true
        }
        if (A_Index = 1) {
            Sleep 80
            try root := UIA.ElementFromHandle(hwnd)
            catch {
            }
        }
    }
    ; Background ControlSend fallback (works even if window juggling closes a ToolStripDropDown popup).
    ClipAngel_SendToHwnd(hwnd, "!q")
    if (confirmSaved())
        return true
    OutputDebug("[ClipAngel] Background UIA mark favorite failed: verifyId=" verifyId " favBtn=" (favBtn ? 1 : 0))
    return false
}

; Row 0: Try background UIA invoke first (no focus steal); fall back to Alt+Q only if not suppressed.
ClipAngel_FavoriteAltQSendAndVerify(hwnd, root := 0, knownNewestId := 0) {
    global g_ClipAngelFavoriteSuppressActive
    if !hwnd
        return false
    if !root {
        try root := UIA.ElementFromHandle(hwnd)
        catch {
            root := 0
        }
    }
    ClipAngel_PrepareFavoriteAltQ(hwnd, root)
    newestId := knownNewestId
    if (newestId <= 0) {
        newest := ClipAngelDb_Newest()
        if (newest)
            newestId := newest["id"]
    }
    if ClipAngel_TryMarkFavoriteBackgroundUia(hwnd, root, newestId)
        return true
    if g_ClipAngelFavoriteSuppressActive
        return false
    if !ClipAngel_SendMarkFavoriteAltQ(hwnd)
        return false
    if (newestId > 0 && ClipAngel_WaitDbFavoriteOn(newestId, 400) = true)
        return true
    return ClipAngel_Row0TitleLooksFavorited(hwnd, root)
}

; Bounded wait for Clip Angel to ingest newest clipboard (replaces fixed Sleep 400).
; prevId: MAX(Id) snapshot taken *before* the copy — preferred DB waitnew path.
; When prevId unset, polls DB newest title vs clipboard, then falls back to UIA.
ClipAngel_WaitForClipboardIngest(timeoutMs := CLIPANGEL_PRE_FAVORITE_INGEST_DELAY_MS, prevId := -1) {
    clipPreview := ""
    try clipPreview := SubStr(A_Clipboard, 1, 80)
    catch {
        clipPreview := ""
    }
    ; Fast path: wait until MAX(Id) exceeds pre-copy snapshot.
    if (prevId is Integer && prevId >= 0) {
        if (ClipAngelDb_WaitNew(prevId, timeoutMs) != "")
            return
    } else if (ClipAngelDb_ExePath() != "") {
        ; Post-copy without snapshot: poll newest until title overlaps clipboard.
        deadlineDb := A_TickCount + timeoutMs
        while (A_TickCount < deadlineDb) {
            newest := ClipAngelDb_Newest()
            if (newest) {
                if (clipPreview = "")
                    return
                title := newest["title"]
                if (title != "" && (InStr(title, clipPreview) || InStr(clipPreview, SubStr(title, 1, 40))))
                    return
            }
            Sleep 50
        }
    }
    hwnd := ClipAngel_MainHwnd()
    if !hwnd {
        Sleep Min(timeoutMs, 200)
        return
    }
    deadline := A_TickCount + timeoutMs
    root := 0
    try root := UIA.ElementFromHandle(hwnd)
    catch
        root := 0
    while (A_TickCount < deadline) {
        if ClipAngel_IsListReady(&hwnd, root) {
            if (clipPreview = "")
                return
            dataGrid := ClipAngel_UiaGetDataGrid(hwnd, root)
            row0 := dataGrid ? ClipAngel_UiaResolveRow0(dataGrid) : 0
            if row0 {
                titleCell := ClipAngel_UiaFindFirst(row0, { Type: 50006, Name: "Title Row 0" })
                val := ""
                try val := titleCell ? titleCell.Value : ""
                catch {
                    val := ""
                }
                if (val != "" && val != "(null)" && (InStr(val, clipPreview) || InStr(clipPreview, SubStr(val, 1, 40))))
                    return
            }
        }
        Sleep CLIPANGEL_UIA_POLL_MS
    }
}

; Poll DB Favorite bit after UI toggle (fast confirm). Returns true/false/"" (unknown).
ClipAngel_WaitDbFavoriteOn(id, timeoutMs := 400) {
    if !(id is Integer) || id <= 0
        return ""
    deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        v := ClipAngelDb_IsFav(id)
        if (v = 1)
            return true
        if (v = 0) {
            Sleep 40
            continue
        }
        break
    }
    v := ClipAngelDb_IsFav(id)
    if (v = 1)
        return true
    if (v = 0)
        return false
    return ""
}

MarkLastClipAsFavorite(target := "first", waitForIngest := false, prevId := -1) {
    global g_ClipAngelFavoriteSuppressActive
    if !ClipAngel_TryAcquireAutomationLock()
        return
    priorHwnd := ClipAngel_ResolvePriorHwnd(0)
    StandardLoadingBar_Show("⏳ Marking clip as favorite...", BANNER_ACCENT_INTERMEDIATE, {
        centerOnHwnd: priorHwnd,
        fontSize: 17,
        passive: true,
        noActivate: true
    })
    resultKind := ""
    resultMsg := ""
    didSuppress := false
    try {
        if waitForIngest
            ClipAngel_WaitForClipboardIngest(CLIPANGEL_PRE_FAVORITE_INGEST_DELAY_MS, prevId)
        ; Fast DB-direct path (zero window manipulation, immune to typing / window juggling).
        alreadyFav := false
        dbHandled := false
        if (target != "last" && ClipAngelDb_ExePath() != "") {
            newest := ClipAngelDb_Newest()
            if (newest && newest["favorite"]) {
                clipText := ""
                try clipText := A_Clipboard
                catch
                    clipText := ""
                clipNorm := RegExReplace(Trim(clipText), "\s+", " ")
                titleNorm := RegExReplace(Trim(newest["title"]), "\s+", " ")
                matchesClipboard := (clipNorm = "" || (titleNorm != ""
                    && (InStr(clipNorm, SubStr(titleNorm, 1, 25)) || InStr(titleNorm, SubStr(clipNorm, 1, 25)))))
                if (matchesClipboard) {
                    alreadyFav := true
                    dbHandled := true
                    resultKind := "success"
                    resultMsg := "✅ Newest clip is already a favorite."
                } else {
                    ClipAngel_WaitForClipboardIngest(600, newest["id"])
                    newest := ClipAngelDb_Newest()
                }
            }
            if !alreadyFav {
                favId := 0
                if ClipAngelDb_FavNewest(1, &favId) {
                    dbHandled := true
                    hwnd := ClipAngel_MainHwnd()
                    if (hwnd)
                        ClipAngel_TriggerBackgroundReloadList(hwnd)
                    try ScriptSoundPlay(A_ScriptDir "\assets\sounds\favorite-set.wav")
                    catch {
                    }
                    resultKind := "success"
                    resultMsg := "✅ Marked focused clip as favorite."
                }
            }
        }
        if !alreadyFav && !dbHandled {
            try {
                if (target = "last") {
                    didSuppress := true
                    MarkLastClipAsFavorite_UiaLastRow(&resultKind, &resultMsg)
                } else {
                    didSuppress := true
                    targetMon := 0
                    if (priorHwnd) {
                        try targetMon := GetAhkMonitorIndexFromHwnd(priorHwnd)
                        catch
                            targetMon := 0
                    }
                    hwnd := 0
                    root := 0
                    newestId := 0
                    ; One suppress + open + all-marks + Row 0 (shared automation core).
                    if !ClipAngel_OpenForAutomation("all", targetMon, true, &hwnd, &root) {
                        resultKind := "error"
                        resultMsg := "❌ Clip Angel did not open."
                    } else {
                        hwnd := ClipAngel_MainHwnd()
                        if (hwnd && !root) {
                            try root := UIA.ElementFromHandle(hwnd)
                            catch
                                root := 0
                        }
                        newestAfter := ClipAngelDb_Newest()
                        if (newestAfter && newestAfter["id"] > 0)
                            newestId := newestAfter["id"]
                        ok := ClipAngel_FavoriteAltQSendAndVerify(hwnd, root, newestId)
                        if ok {
                            ; Authoritative DB verification: never report success if DB IsFavorite is 0.
                            dbOk := newestId > 0 ? ClipAngel_WaitDbFavoriteOn(newestId, 500) : ""
                            if (dbOk = false)
                                ok := false
                        }
                        if ok {
                            ScriptSoundPlay(A_ScriptDir "\assets\sounds\favorite-set.wav")
                            resultKind := "success"
                            resultMsg := "✅ Marked focused clip as favorite."
                        } else {
                            resultKind := "error"
                            resultMsg := "❌ Could not mark favorite (not saved in Clip Angel)."
                        }
                    }
                }
            } finally {
                try StandardLoadingBar_Hide(0)
                catch {
                }
            }
        }
    } catch Error as e {
        try StandardLoadingBar_Hide(0)
        catch {
        }
        resultKind := "error"
        resultMsg := "❌ Mark favorite failed: " . e.Message
    } finally {
        if (didSuppress || g_ClipAngelFavoriteSuppressActive) {
            hwndEnd := ClipAngel_MainHwnd()
            ClipAngel_EndFavoriteSuppress(hwndEnd)
            if (priorHwnd)
                ClipAngel_RestorePriorFocus(priorHwnd, true)
        }
        ClipAngel_ReleaseAutomationLock()
    }
    if (resultKind = "success")
        ShowCenteredOverlay_Utils(resultMsg, 1500, BANNER_ACCENT_SUCCESS)
    else if (resultKind = "error")
        ShowCenteredOverlay_Utils(resultMsg, 2500, BANNER_ACCENT_ERROR)
}

; Background UIA path for target="last" only (no callers today; API preserved).
; Optional &resultKind / &resultMsg: when provided, defer banners to caller (after Loading Indication Hide).
MarkLastClipAsFavorite_UiaLastRow(&resultKind := unset, &resultMsg := unset) {
    deferBanner := IsSet(resultKind) && IsSet(resultMsg)
    reportErr(msg) {
        if deferBanner {
            resultKind := "error"
            resultMsg := msg
        } else {
            ShowCenteredOverlay_Utils(msg, 2500, BANNER_ACCENT_ERROR)
        }
    }
    hwnd := 0
    el := 0
    if !ClipAngel_OpenForAutomation("all", 0, true, &hwnd, &el) || !hwnd {
        reportErr("❌ Clip Angel did not open.")
        return
    }
    try {
        if !el {
            try el := UIA.ElementFromHandle(hwnd)
            catch
                el := 0
        }
        if !el {
            reportErr("❌ Clip Angel UI not available.")
            return
        }
        dataGrid := ClipAngel_UiaGetDataGrid(hwnd, el)
        if !dataGrid {
            reportErr("❌ Clip list not found (Window tab may still have focus).")
            return
        }
        rows := 0
        try rows := dataGrid.FindAll({ Type: 50025 })
        catch {
            rows := 0
        }
        if !rows || rows.Length < 1 {
            reportErr("❌ No clips in list.")
            return
        }
        rowTarget := rows[rows.Length]
        try {
            if rowTarget.GetPropertyValue(UIA.Property.IsScrollItemPatternAvailable)
                rowTarget.ScrollItemPattern.ScrollIntoView()
        } catch {
        }
        ClipAngel_UiaTryLegacySelectRow(rowTarget)
        try {
            if rowTarget.GetPropertyValue(UIA.Property.IsSelectionItemPatternAvailable)
                rowTarget.SelectionItemPattern.Select()
        } catch {
        }
        favCell := ClipAngel_FindFavoriteCell(rowTarget)
        if favCell && ClipAngel_FavoriteCellIsOn(favCell) {
            if deferBanner {
                resultKind := "success"
                resultMsg := "✅ Selected clip is already a favorite."
            } else {
                ShowCenteredOverlay_Utils("✅ Selected clip is already a favorite.", 1500, BANNER_ACCENT_SUCCESS)
            }
            return
        }
        marked := ClipAngel_TryMarkFavoriteBackgroundUia(hwnd, el, 0)
        favCell := ClipAngel_FindFavoriteCell(rowTarget)
        if (favCell && ClipAngel_FavoriteCellIsOn(favCell)) || marked {
            ScriptSoundPlay(A_ScriptDir "\assets\sounds\favorite-set.wav")
            if deferBanner {
                resultKind := "success"
                resultMsg := "✅ Marked focused clip as favorite."
            } else {
                ShowCenteredOverlay_Utils("✅ Marked focused clip as favorite.", 1500, BANNER_ACCENT_SUCCESS)
            }
        } else {
            reportErr("❌ Could not confirm favorite (list may not have focus).")
        }
    } finally {
        ClipAngel_EndFavoriteSuppress(hwnd)
    }
}

; =============================================================================
; Clip Angel: Remove favorite status from all currently favorited clips
; =============================================================================
; After MsgBox, restore/activate if the dialog minimized or stole focus.
ClipAngel_ReassertFocusAfterDialog(hwnd, timeoutMs := 1000) {
    if !hwnd || !WinExist("ahk_id " hwnd)
        return false
    ; MsgBox often leaves Clip Angel minimized or behind — restore before activate.
    if !ClipAngel_IsWindowShown(hwnd) || ClipAngel_NeedsLayoutCorrection(hwnd) {
        if !ClipAngel_EnsureVisibleAndLayout(hwnd, 0, true)
            return false
    }
    if !ClipAngel_EnsureWindowActive(hwnd, timeoutMs) {
        ; Second pass: restore + show + activate (covers race after modal close).
        try {
            mm := WinGetMinMax("ahk_id " hwnd)
            if (mm = -1)
                WinRestore("ahk_id " hwnd)
        } catch {
        }
        try WinShow("ahk_id " hwnd)
        catch {
        }
        if !ClipAngel_EnsureWindowActive(hwnd, timeoutMs)
            return false
    }
    return WinActive("ahk_id " hwnd)
}

; Ensure Yes/Sim (Button1) is focused so Enter confirms — Default1 alone can miss after Owner.
ClipAngel_FocusUnfavoriteAllConfirmYes() {
    dlgTitle := "Clip Angel — unfavorite all"
    deadline := A_TickCount + 1500
    while (A_TickCount < deadline) {
        if hwndDlg := WinExist(dlgTitle " ahk_class #32770") {
            try {
                WinActivate("ahk_id " hwndDlg)
                ControlFocus("Button1", "ahk_id " hwndDlg)
            } catch {
            }
            try {
                ; Button1 = Yes/Sim for YesNo; fall back to caption match if needed.
                if (ControlGetFocus("ahk_id " hwndDlg) = "Button1")
                    return
                loop 4 {
                    try {
                        btnText := ControlGetText("Button" . A_Index, "ahk_id " hwndDlg)
                        if RegExMatch(btnText, "i)^(Yes|Sim|&Yes|&Sim)") {
                            ControlFocus("Button" . A_Index, "ahk_id " hwndDlg)
                            return
                        }
                    } catch {
                    }
                }
            } catch {
            }
            return
        }
        Sleep 20
    }
}

; Confirm → show loading bar → DB unfavall (or foreground favorites filter → select all → unmark).
ClipAngel_UnfavoriteAllClips() {
    hwnd := ClipAngel_MainHwnd()
    hasDb := (ClipAngelDb_ExePath() != "")
    if (!hwnd && !hasDb) {
        ShowCenteredOverlay_Utils("❌ Clip Angel window not found.", 2000, BANNER_ACCENT_ERROR)
        return false
    }

    ; MUST lock before MsgBox: auto-minimize-on-deactivate hides Clip Angel when the
    ; dialog steals focus, and Owner'd MsgBox minimizes with its owner.
    if !ClipAngel_TryAcquireAutomationLock()
        return false

    priorHwnd := ClipAngel_ResolvePriorHwnd(0)
    wasShown := hwnd && ClipAngel_IsWindowShown(hwnd)
    ok := false
    errMsg := ""
    loadingShown := false
    try {
        ownerOpt := wasShown ? (" Owner" . hwnd) : ""
        ; Default1 + timer focus so Enter confirms without Tab.
        SetTimer(ClipAngel_FocusUnfavoriteAllConfirmYes, -50)
        response := MsgBoxYesNo(
            "Remove favorite status from ALL currently favorited clips?`n`n"
            . "Clips stay in history; only the favorite mark is cleared.",
            "Clip Angel — unfavorite all",
            "YesNo Icon! Default1" . ownerOpt
        )
        try SetTimer(ClipAngel_FocusUnfavoriteAllConfirmYes, 0)
        catch {
        }
        if (response != "Yes") {
            if (wasShown)
                ClipAngel_ReassertFocusAfterDialog(hwnd, 600)
            return false
        }

        ; Show loading indicator immediately (including during ClipAngelDb_UnfavAll) and keep
        ; Clip Angel in the foreground so the user does not switch focus mid-operation.
        centerTarget := hwnd ? hwnd : priorHwnd
        StandardLoadingBar_Show("⏳ Removing all favorites...", BANNER_ACCENT_INTERMEDIATE, {
            passive: true,
            centerOnHwnd: centerTarget,
            fontSize: 17
        })
        loadingShown := true

        clearedCount := 0
        if (!hwnd && hasDb && ClipAngelDb_UnfavAll(&clearedCount)) {
            ok := true
        } else {
            if !hwnd {
                errMsg := "❌ Clip Angel window not found."
                return false
            }
            ClipAngel_WaitChordModifiersReleased()
            ClipAngel_EnsureWindowActive(hwnd, 600)

            root := 0
            try root := UIA.ElementFromHandle(hwnd)
            catch
                root := 0

            StandardLoadingBar_Update("⏳ Opening favorites...", BANNER_ACCENT_INTERMEDIATE)
            if !ClipAngel_ApplyMarkFilterMode(false, hwnd, root) {
                errMsg := "❌ Could not open favorites filter."
                return false
            }

            StandardLoadingBar_Update("⏳ Unfavoriting all...", BANNER_ACCENT_INTERMEDIATE)
            ClipAngel_FocusGridIfFilterCombo()
            ClipAngel_ReleaseChordModifiersForSend()
            priorSendLevel := A_SendLevel
            SendLevel 0
            try {
                if WinActive("ahk_id " hwnd)
                    SendInput "^a"
                else
                    ControlSend("^a", , "ahk_id " hwnd)
            } finally {
                SendLevel priorSendLevel
            }
            Sleep 80
            if (ClipAngel_SendUnmarkFavoriteAltW(hwnd) || ClipAngel_InvokeUnmarkFavoriteViaMenu(hwnd, root)) {
                ok := true
            } else {
                errMsg := "❌ Could not unmark the selected clips."
                ok := false
            }
        }
    } catch Error as e {
        errMsg := "❌ Unfavorite all failed: " . e.Message
        ok := false
    } finally {
        if loadingShown {
            try StandardLoadingBar_Hide(0)
            catch {
            }
        }
        ClipAngel_ReleaseAutomationLock()
    }

    if ok {
        try ScriptSoundPlay(A_ScriptDir "\assets\sounds\unfavorite-all-success.wav")
        ShowCenteredOverlay_Utils("✅ Favorite marks cleared from selection.", 1500, BANNER_ACCENT_SUCCESS)
    } else if (errMsg != "") {
        ShowCenteredOverlay_Utils(errMsg, 2500, BANNER_ACCENT_ERROR)
    }
    return ok
}
