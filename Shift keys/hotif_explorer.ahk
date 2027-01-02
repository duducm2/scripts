; =============================================================================
; Shift keys module: hotif_explorer.ahk
; Windows Explorer hotkeys
; Extracted verbatim from Shift keys.ahk; loaded via #include into the
; Shift keys.ahk process, which remains the entry point / source of truth.
; =============================================================================

#HotIf WinActive("ahk_exe explorer.exe")

; Explorer-specific helper â€" select first pinned item in the sidebar
SelectExplorerSidebarFirstPinned_EX() {
    try {
        explorerEl := UIA.ElementFromHandle(WinExist("A"))
        navPane := explorerEl.FindFirst({ Type: "Tree" })
        if (navPane) {
            ; If in work environment, prefer selecting the Home tree item directly
            try {
                global IS_WORK_ENVIRONMENT
                if (IS_WORK_ENVIRONMENT) {
                    homeItem := UiElements_TrySaved(explorerEl, "explorer.exe", "Home")
                    if !homeItem
                        homeItem := navPane.FindFirst({ Type: "TreeItem", Name: "Home" })
                    if (homeItem) {
                        homeItem.ScrollIntoView()
                        homeItem.Select()    ; select only, no click
                        homeItem.SetFocus()
                        EnsureFocus()
                        return true
                    }
                }
            } catch Error {
                ; ignore and fallback to previous logic
            }
            pinnedKeywords := ["fixo", "pinned", "pin", "fixado", "fixada", "fixar", "preso"]
            savedPinned := UiElements_TrySaved(explorerEl, "explorer.exe", "Pinned")
            if (savedPinned) {
                savedPinned.ScrollIntoView()
                savedPinned.Select()
                savedPinned.SetFocus()
                EnsureFocus()
                return true
            }
            firstPinnedItem := unset
            for keyword in pinnedKeywords {
                firstPinnedItem := navPane.FindFirst({ Type: "TreeItem", Name: keyword, matchmode: "Substring" })
                if (firstPinnedItem)
                    break
            }
            if (firstPinnedItem) {
                firstPinnedItem.ScrollIntoView()
                firstPinnedItem.Select()
                firstPinnedItem.SetFocus()
                EnsureFocus()
                return true
            }
        }
    } catch Error {
    }
    Send "{F6}"
    Sleep 100
    Send "{Home}"
    return false
}

; Shift + F : Select first file - File
+f:: Explorer_SelectFirstItem()

; Returns the focused child/control HWND for the given window's UI thread (<0.1ms).
Explorer_GetThreadFocusHwnd(hwnd) {
    if !hwnd
        return 0
    try {
        tid := DllCall("user32\GetWindowThreadProcessId", "ptr", hwnd, "ptr", 0, "uint")
        if !tid
            return 0
        gti := Buffer(8 + 6 * A_PtrSize + 16, 0)
        NumPut("uint", gti.Size, gti, 0)
        if !DllCall("user32\GetGUIThreadInfo", "uint", tid, "ptr", gti.Ptr, "int")
            return 0
        return NumGet(gti, 8 + A_PtrSize, "ptr")
    } catch {
        return 0
    }
}

; Resolves the active Explorer tab or Desktop Shell COM context and HWNDs.
; Returns 0 for non-folder explorer.exe windows (Taskbar, Start Menu, dialogs, etc.).
Explorer_GetActiveShellContext(hwnd := 0) {
    hwnd := hwnd ? hwnd : WinExist("A")
    if !hwnd
        return 0

    winClass := ""
    try winClass := WinGetClass(hwnd)
    if !(winClass = "CabinetWClass" || winClass = "ExploreWClass" || winClass = "Progman" || winClass = "WorkerW")
        return 0

    targetWin := 0
    targetSb := 0
    sv := 0
    defViewHwnd := 0

    try {
        shell := ComObject("Shell.Application")
        wins := shell.Windows

        if (winClass = "Progman" || winClass = "WorkerW") {
            ; CSIDL_DESKTOP = 0, SWC_DESKTOP = 8, SWFO_NEEDDISPATCH = 1
            hwndBuf := Buffer(4, 0)
            targetWin := wins.FindWindowSW(0, 0, 8, ComValue(0x4003, hwndBuf.Ptr), 1)
            if targetWin {
                targetSb := ComObjQuery(targetWin, "{4C96BE40-915C-11CF-99D3-00AA004AE837}", "{000214E2-0000-0000-C000-000000000046}")
            }
        } else {
            activeTab := 0
            try activeTab := ControlGetHwnd("ShellTabWindowClass1", "ahk_id " hwnd)
            fallbackWin := 0
            fallbackSb := 0
            for w in wins {
                try {
                    if (!w || Integer(w.hwnd) != hwnd)
                        continue
                    sb := ComObjQuery(w, "{4C96BE40-915C-11CF-99D3-00AA004AE837}", "{000214E2-0000-0000-C000-000000000046}")
                    if !fallbackWin {
                        fallbackWin := w
                        fallbackSb := sb
                    }
                    if activeTab {
                        ComCall(3, sb, "ptr*", &tabHwnd := 0) ; IOleWindow::GetWindow
                        if (tabHwnd = activeTab) {
                            targetWin := w
                            targetSb := sb
                            break
                        }
                    }
                } catch {
                }
            }
            if !targetSb {
                targetWin := fallbackWin
                targetSb := fallbackSb
            }
        }

        if targetSb {
            ComCall(15, targetSb, "ptr*", &svPtr := 0) ; IShellBrowser::QueryActiveShellView
            if svPtr {
                sv := ComValue(13, svPtr) ; VT_UNKNOWN so AHK manages Release()
                ComCall(3, sv, "ptr*", &defViewHwnd := 0) ; IShellView::GetWindow (SHELLDLL_DefView)
            }
        }
    } catch {
    }

    if !defViewHwnd {
        try defViewHwnd := ControlGetHwnd("SHELLDLL_DefView1", "ahk_id " hwnd)
    }

    ; GW_CHILD = 5 -> DirectUIHWND (Explorer) or SysListView32 (Desktop)
    listHwnd := defViewHwnd ? DllCall("user32\GetWindow", "ptr", defViewHwnd, "uint", 5, "ptr") : 0
    return {
        hwnd: hwnd,
        winClass: winClass,
        win: targetWin,
        sb: targetSb,
        sv: sv,
        defViewHwnd: defViewHwnd,
        listHwnd: listHwnd
    }
}

Explorer_IsListFocused(ctx) {
    if !ctx
        return false
    foc := Explorer_GetThreadFocusHwnd(ctx.hwnd)
    return foc != 0 && (foc = ctx.listHwnd || foc = ctx.defViewHwnd)
}

Explorer_FocusListControl(ctx) {
    if !ctx
        return false
    targetCtrl := ctx.listHwnd ? ctx.listHwnd : ctx.defViewHwnd

    ; Attempt 1: fast path (0ms sleep, 0 keystrokes)
    if ctx.sv {
        try ComCall(7, ctx.sv, "uint", 2) ; IShellView::UIActivate(SVUIA_ACTIVATE_FOCUS = 2)
    }
    if targetCtrl {
        try ControlFocus(targetCtrl)
    }
    if Explorer_IsListFocused(ctx)
        return true

    ; Attempt 2: dismiss popup/dropdown/in-place rename that may be holding focus
    Send "{Esc}"
    Sleep 30
    if ctx.sv {
        try ComCall(7, ctx.sv, "uint", 2)
    }
    if targetCtrl {
        try ControlFocus(targetCtrl)
    }
    if Explorer_IsListFocused(ctx)
        return true

    ; Attempt 3: scoped UIA focus on the active list control only
    if targetCtrl {
        try UIA.ElementFromHandle(targetCtrl).SetFocus()
        if Explorer_IsListFocused(ctx)
            return true
    }
    return false
}

Explorer_IsViewGrouped(sv) {
    if !sv
        return false
    try {
        fv2 := ComObjQuery(sv, "{1AF3A467-214F-4298-908E-06B03E0B39F9}") ; IID_IFolderView2
        pkey := Buffer(20, 0)
        ComCall(18, fv2, "ptr", pkey.Ptr, "int*", &asc := 0) ; IFolderView2::GetGroupBy
        return NumGet(pkey, 16, "uint") != 0 ; PROPERTYKEY.pid != 0 means grouped
    } catch {
        return false
    }
}

Explorer_SelectFirstItemViaScopedUia(listHwnd) {
    if !listHwnd
        return false
    try {
        listEl := UIA.ElementFromHandle(listHwnd)
        firstItem := listEl.FindFirst({ Type: "ListItem" })
        if firstItem {
            try firstItem.ScrollIntoView()
            try firstItem.Select()
            try firstItem.SetFocus()
            return true
        }
    } catch {
    }
    return false
}

Explorer_SelectFirstItem() {
    ctx := Explorer_GetActiveShellContext()
    if !ctx
        return

    focused := Explorer_FocusListControl(ctx)

    ; Primary path: native Shell COM IFolderView (fast, no right-click, no F6, no Down+Up flicker)
    if ctx.sv {
        try {
            fv := ComObjQuery(ctx.sv, "{CDE725B0-CCC9-4519-917E-325D72FAB4CE}") ; IID_IFolderView
            ComCall(7, fv, "uint", 2, "int*", &itemCount := -1) ; IFolderView::ItemCount(SVGIO_ALLVIEW = 2)
            if (itemCount = 0)
                return

            ; Grouped views (Downloads/Home/This PC): prefer scoped UIA so visual group order wins
            if Explorer_IsViewGrouped(ctx.sv) && ctx.listHwnd && Explorer_SelectFirstItemViaScopedUia(ctx.listHwnd)
                return

            ; SVSI_DESELECTOTHERS(4) | SVSI_ENSUREVISIBLE(8) | SVSI_FOCUSED(0x10) | SVSI_SELECTIONMARK(0x40)
            ; + SVSI_KEYBOARDSELECT(0x401) = 0x045D; fallback + SVSI_SELECT(1) = 0x005D
            try {
                ComCall(15, fv, "int", 0, "uint", 0x045D) ; IFolderView::SelectItem
            } catch {
                ComCall(15, fv, "int", 0, "uint", 0x005D)
            }
            return
        } catch {
        }
    }

    ; Fallback 1: scoped UIA on the active tab's list HWND only
    if ctx.listHwnd && Explorer_SelectFirstItemViaScopedUia(ctx.listHwnd)
        return

    ; Fallback 2: full-window ItemsView lookup
    try {
        itemsView := Explorer_FindItemsView(UIA.ElementFromHandle(ctx.hwnd))
        if itemsView {
            try itemsView.SetFocus()
            firstItem := itemsView.FindFirst({ Type: "ListItem" })
            if firstItem {
                try firstItem.ScrollIntoView()
                try firstItem.Select()
                try firstItem.SetFocus()
                return
            }
        }
    } catch {
    }

    ; Last resort: only send Home if the list control actually holds focus
    if focused
        Send "{Home}"
}

; Helper to force focus to the ItemsView pane (file list)
EnsureItemsViewFocus() {
    try {
        ctx := Explorer_GetActiveShellContext()
        if (ctx && Explorer_FocusListControl(ctx))
            return
    } catch {
    }
    try {
        root := UIA.ElementFromHandle(WinExist("A"))
        iv := Explorer_FindItemsView(root)
        if iv
            iv.SetFocus()
    } catch {
    }
}

Explorer_FindItemsView(root) {
    if !root
        return 0
    saved := UiElements_TrySaved(root, "explorer.exe", "ItemsView")
    if (saved)
        return saved
    try {
        itemsView := root.FindFirst({ AutomationId: "ItemsView", Type: "List" })
        if itemsView
            return itemsView
    }
    try {
        itemsView := root.FindFirst({ ClassName: "UIItemsView", Type: "List" })
        if itemsView
            return itemsView
    }
    try {
        itemsView := root.FindFirst({ Name: "Items View", Type: "List", matchmode: "Substring" })
        if itemsView
            return itemsView
    }
    return 0
}

Explorer_GetItemsViewSelection(itemsView) {
    if !itemsView
        return []
    try {
        if itemsView.GetPropertyValue(UIA.Property.IsSelectionPatternAvailable)
            return itemsView.SelectionPattern.GetSelection()
    } catch {
    }
    selected := []
    try {
        for item in itemsView.FindAll({ Type: "ListItem" }) {
            try {
                if item.GetPropertyValue(UIA.Property.IsSelected)
                    selected.Push(item)
            } catch {
            }
        }
    } catch {
    }
    return selected
}

Editor_ClipboardHasFileDrop() {
    return Clipboard_HasFileDrop()
}

Editor_WaitForClipboardFileDrop(timeoutMs := 800) {
    return Clipboard_WaitForFileDrop(timeoutMs)
}

Editor_NormalizeFileDropPath(path) {
    return Clipboard_NormalizeFilePath(path)
}

Editor_PathIsExistingFile(path) {
    return Clipboard_PathIsExistingFile(path)
}

Editor_IsPlausibleRevealBasename(raw) {
    s := Editor_NormalizeRevealBasename(raw)
    if (s = "" || StrLen(s) > 180)
        return false
    lower := StrLower(s)
    if InStr(lower, "not accessible") || InStr(lower, "screen reader") || InStr(lower, "agentswindow")
        return false
    if InStr(s, "`n") || InStr(s, "`r")
        return false
    return true
}

Editor_GetBasenameFromEditorTitle(editorHwnd) {
    if !(editorHwnd is Integer) || editorHwnd <= 0
        return ""
    try {
        title := WinGetTitle("ahk_id " editorHwnd)
        if (title = "")
            return ""
        parts := StrSplit(title, " - ", , 2)
        if (parts.Length >= 1 && parts[1] != "") {
            candidate := Editor_NormalizeRevealBasename(Trim(parts[1]))
            if Editor_IsPlausibleRevealBasename(candidate)
                return candidate
        }
    } catch {
    }
    return ""
}

Editor_GetClipboardFilePaths() {
    return Clipboard_GetFilePaths()
}

Editor_ClipboardContainsFilePath(expectedPath) {
    return Clipboard_ContainsFilePath(expectedPath)
}

Editor_SetClipboardFiles(paths) {
    return Clipboard_SetFiles(paths)
}

Explorer_RestoreItemsViewSelection(itemsView, selected) {
    if !itemsView || !selected || selected.Length = 0
        return false
    try {
        first := selected[1]
        try first.Select()
        catch {
            try first.SelectionItemPattern.Select()
            catch
                return false
        }
        if (selected.Length > 1) {
            loop selected.Length - 1 {
                item := selected[A_Index + 1]
                try item.AddToSelection()
                catch {
                    try item.SelectionItemPattern.AddToSelection()
                    catch {
                    }
                }
            }
        }
        try first.SetFocus()
        catch {
        }
        return true
    } catch {
    }
    return false
}

Explorer_RefreshItemsViewFromHwnd(explorerHwnd, itemsView := 0) {
    try {
        root := UIA.ElementFromHandle(explorerHwnd)
        refreshed := Explorer_FindItemsView(root)
        if refreshed
            return refreshed
    } catch {
    }
    return itemsView
}

Explorer_WaitItemsViewKeyboardFocus(explorerHwnd, itemsView, timeoutMs := 400) {
    if !itemsView
        return 0
    deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        itemsView := Explorer_RefreshItemsViewFromHwnd(explorerHwnd, itemsView)
        if (itemsView && itemsView.HasKeyboardFocus)
            return itemsView
        Sleep 40
    }
    return itemsView
}

Explorer_EnsureItemsViewFocusPreserveSelection() {
    explorerHwnd := WinExist("A")
    if !explorerHwnd
        throw Error("No active Explorer window.")

    root := UIA.ElementFromHandle(explorerHwnd)
    if !root
        throw Error("Could not read Explorer UI.")

    itemsView := Explorer_FindItemsView(root)
    if !itemsView
        throw Error("Could not find Items View in Explorer.")

    savedSelection := Explorer_GetItemsViewSelection(itemsView)

    if itemsView.HasKeyboardFocus && savedSelection.Length > 0
        return

    if !itemsView.HasKeyboardFocus {
        try itemsView.SetFocus()
        itemsView := Explorer_WaitItemsViewKeyboardFocus(explorerHwnd, itemsView, 400)
    }

    if (!itemsView || !itemsView.HasKeyboardFocus) {
        loop 6 {
            Send "{F6}"
            itemsView := Explorer_WaitItemsViewKeyboardFocus(explorerHwnd, itemsView, 400)
            if (itemsView && itemsView.HasKeyboardFocus)
                break
        }
    }

    if savedSelection.Length > 0
        Explorer_RestoreItemsViewSelection(itemsView, savedSelection)

    if Explorer_GetItemsViewSelection(itemsView).Length = 0
        throw Error("No file selected in Explorer")
}

; Shift + S : Focus search bar - Search
+s:: Send "^e"

; Shift + A : Focus address bar - Address
+a:: Send "!d"

; Shift + D : Navigate to Desktop - Desktop
+d:: Explorer_NavigateToDesktop()

Explorer_NavigateToDesktop() {
    explorerHwnd := WinExist("A")
    navigated := false
    if explorerHwnd {
        try {
            shell := ComObject("Shell.Application")
            for window in shell.Windows {
                try {
                    if (window.hwnd = explorerHwnd) {
                        window.Navigate(A_Desktop)
                        navigated := true
                        break
                    }
                } catch {
                }
            }
        } catch {
        }
    }

    if !navigated {
        Send "!d"
        Sleep 50
        SendText(A_Desktop)
        Send "{Enter}"
    }

    Sleep 200
    EnsureItemsViewFocus()
}

; Shift + N : New folder - New Folder
+n:: Send("^+n")

; Shift + H : Open Create Shortcut wizard in the current folder (paste URL/path, name, Enter)
+h:: Explorer_OpenCreateShortcutWizard()

Explorer_GetActiveFolderPath() {
    explorerHwnd := WinExist("A")
    if !explorerHwnd
        return ""
    try {
        shell := ComObject("Shell.Application")
        for window in shell.Windows {
            try {
                if (window.hwnd = explorerHwnd)
                    return window.Document.Folder.Self.Path
            } catch {
            }
        }
    } catch {
    }
    return ""
}

Explorer_UniqueNewShortcutPlaceholder(folder) {
    baseName := "New Shortcut"
    candidate := folder "\" baseName ".lnk"
    if !FileExist(candidate)
        return candidate
    i := 2
    loop {
        candidate := folder "\" baseName " (" i ").lnk"
        if !FileExist(candidate)
            return candidate
        i++
    }
}

Explorer_OpenCreateShortcutWizard() {
    folder := Explorer_GetActiveFolderPath()
    if (folder = "" || !DirExist(folder)) {
        MsgBox("Create Shortcut needs a normal filesystem folder (not This PC / Libraries / virtual views).",
            "Shift+H (Create Shortcut)", "IconX")
        return
    }

    placeholder := Explorer_UniqueNewShortcutPlaceholder(folder)
    try {
        ; NewLinkHere needs a true 0-byte placeholder (FileAppend UTF-8 may write a BOM).
        f := FileOpen(placeholder, "w", "UTF-8-RAW")
        if !f
            throw Error("FileOpen failed")
        f.Close()
    } catch as e {
        MsgBox("Could not create placeholder shortcut file:`n" e.Message, "Shift+H (Create Shortcut)", "IconX")
        return
    }

    ; Quote rundll32.exe; never quote the placeholder path (NewLinkHere fails silently if quoted).
    rundll := A_WinDir "\System32\rundll32.exe"
    pid := 0
    try {
        Run('"' rundll '" appwiz.cpl,NewLinkHere ' placeholder, folder, , &pid)
    } catch as e {
        try FileDelete(placeholder)
        MsgBox("Could not open Create Shortcut wizard:`n" e.Message, "Shift+H (Create Shortcut)", "IconX")
        return
    }

    ; Wait for the wizard window from this rundll32; clean up orphan .lnk if it never appears.
    if (!pid || !WinWait("ahk_pid " pid, , 2)) {
        try FileDelete(placeholder)
        MsgBox("Create Shortcut wizard did not open.`nPlaceholder file was removed.",
            "Shift+H (Create Shortcut)", "IconX")
        return
    }
    WinActivate("ahk_pid " pid)
    WinWaitActive("ahk_pid " pid, , 1)
}

; Shift + C : Copy as path - Copy
+c:: Send "^+c"

; Shift + R : Share file via context menu workflow - shaRe
+r::
{
    Explorer_CopyOneDriveShareLink_BoschGroup()
}

Explorer_CopyOneDriveShareLink_BoschGroup() {
    ; Reliable flow using classic Explorer context menu + UIA (no fixed Tab counts).
    ; Workflow:
    ;   1) Classic context menu -> S -> Enter (Share)
    ;   2) Wait for Share dialog main view
    ;   3) Full permissions: Link settings -> "People in Bosch Group" -> Apply
    ;      Limited sharing: skip settings (main banner) or Back from single-option Link settings
    ;   4) Copy link and confirm clipboard changed
    ; Returns true on success, false on failure.

    shareOk := false
    try {
        ; Ensure focus and file selection in ItemsView before opening the context menu.
        Explorer_EnsureItemsViewFocusPreserveSelection()
        Sleep 200
        ShowSmallLoadingIndicator_ChatGPT("Sharing file…")

        ; 1) Open classic context menu and trigger Share via accelerator.
        ; Shift+F10 is the canonical "classic menu" key, more reliable than AppsKey on some keyboards.
        Send "+{F10}"
        Sleep 200
        Send "s"
        Sleep 80
        Send "{Enter}"

        ; 2) Wait for OneDrive Share dialog (WebView2 host) to appear and load main controls.
        shareHwnd := OneDriveShare_WaitForShareDialogHwnd(20000)
        if !shareHwnd
            throw Error("Timed out waiting for the OneDrive Share dialog window.")

        shareRoot := UIA.ElementFromHandle(shareHwnd)

        ; Wait until main footer controls exist (indicates main share view is loaded).
        OneDriveShare_WaitForAutomationId(shareRoot, "Footer-button-settings", 20000, "ShareSettings")
        OneDriveShare_WaitForAutomationId(shareRoot, "copy-button", 20000, "CopyLink")

        ; 3) Configure link scope when permitted; limited sharing copies the existing-access link as-is.
        limited := OneDriveShare_IsLimitedSharingMainView(shareRoot)
        if !limited {
            settingsBtn := OneDriveShare_WaitForAutomationId(shareRoot, "Footer-button-settings", 5000, "ShareSettings"
            )
            OneDriveShare_Click(settingsBtn)
            OneDriveShare_WaitForAutomationId(shareRoot, "od-ModifyPermissions-apply-id", 20000, "Apply")
            OneDriveShare_WaitForLinkSettingsReady(shareRoot, 10000)

            if OneDriveShare_IsLimitedLinkSettings(shareRoot) {
                OneDriveShare_ClickBack(shareRoot)
            } else {
                if (!OneDriveShare_SelectSavedRadio(shareRoot, "BoschGroup") && !
                OneDriveShare_SelectRadioByNameContains(shareRoot, "People in Bosch Group", 5000))
                    throw Error("Could not find 'People in Bosch Group' in Link settings.")
                applyBtn := OneDriveShare_WaitForAutomationId(shareRoot, "od-ModifyPermissions-apply-id", 5000, "Apply"
                )
                OneDriveShare_Click(applyBtn)
                OneDriveShare_WaitForAutomationId(shareRoot, "copy-button", 20000, "CopyLink")
            }
        }

        ; 4) Copy link and verify clipboard changed.
        copyBtn := OneDriveShare_WaitForAutomationId(shareRoot, "copy-button", 5000, "CopyLink")
        oldClip := A_Clipboard
        A_Clipboard := ""
        OneDriveShare_Click(copyBtn)
        if !OneDriveShare_WaitForClipboardChange(oldClip, 10000)
            throw Error("Clipboard did not update after 'Copy link'.")

        Sleep 1000
        try WinClose("ahk_id " shareHwnd)
        catch {
        }
        shareOk := true
    } catch Error as e {
        MsgBox("Share macro failed:`n" e.Message, "Shift+R (Share file)", "IconX")
    } finally {
        HideSmallLoadingIndicator_ChatGPT()
    }
    return shareOk
}

OneDriveShare_WaitForShareDialogHwnd(timeout := 20000) {
    deadline := A_TickCount + timeout
    while (A_TickCount < deadline) {
        for hwnd in WinGetList("ahk_class WebView2") {
            try {
                title := WinGetTitle("ahk_id " hwnd)
                if RegExMatch(title, "i)^Share\b") {
                    return hwnd
                }
            } catch {
            }
        }
        Sleep 100
    }
    return 0
}

OneDriveShare_WaitForAutomationId(root, automationId, timeout := 5000, elementId := "") {
    if !IsObject(root)
        return 0
    if (elementId != "") {
        saved := 0
        try saved := UiElements_TrySaved(root, "explorer.exe", elementId)
        if saved
            return saved
    }

    deadline := A_TickCount + timeout
    while (A_TickCount < deadline) {
        try {
            el := root.FindFirst({ AutomationId: automationId })
            if el
                return el
        } catch {
        }
        Sleep 80
    }
    return 0
}

OneDriveShare_Click(el) {
    if !IsObject(el)
        return false
    try {
        if el.GetPropertyValue(UIA.Property.IsInvokePatternAvailable) {
            el.Invoke()
            return true
        }
    } catch {
    }
    try {
        el.Click()
        return true
    } catch {
    }
    return false
}

OneDriveShare_LimitedSharingNeedles() {
    return [
        "Ask owner to share",
        "Sharing is limited",
        "can't invite anyone new",
        "only copy links for people who have existing access",
        "Options are limited",
        "Only people with existing access"
    ]
}

OneDriveShare_IsLimitedSharing(root) {
    return OneDriveShare_TreeContainsText(root, OneDriveShare_LimitedSharingNeedles())
}

OneDriveShare_WaitForLinkSettingsReady(root, timeout := 10000) {
    if !IsObject(root)
        return false
    deadline := A_TickCount + timeout
    while (A_TickCount < deadline) {
        try {
            if (root.FindAll({ Type: "RadioButton" }).Length >= 1)
                return true
        } catch {
        }
        if OneDriveShare_TreeContainsText(root, ["The link works for", "Link settings"])
            return true
        Sleep 80
    }
    return false
}

OneDriveShare_TreeContainsText(root, needles) {
    if !IsObject(root)
        return false
    try {
        for el in root.FindAll({ Type: 50020 }) {
            n := ""
            try n := el.Name
            if (n = "")
                continue
            for needle in needles {
                if InStr(n, needle, false)
                    return true
            }
        }
    } catch {
    }
    return false
}

OneDriveShare_IsLimitedSharingMainView(root) {
    return OneDriveShare_IsLimitedSharing(root)
}

OneDriveShare_HasRadioByNameContains(root, nameNeedle) {
    if !IsObject(root)
        return false
    try {
        for radio in root.FindAll({ Type: "RadioButton" }) {
            n := ""
            try n := radio.Name
            if (n != "" && InStr(n, nameNeedle, false))
                return true
        }
    } catch {
    }
    return false
}

OneDriveShare_IsLimitedLinkSettings(root) {
    if OneDriveShare_IsLimitedSharing(root)
        return true
    try {
        if (root.FindAll({ Type: "RadioButton" }).Length = 1)
            return true
    } catch {
    }
    if !OneDriveShare_HasRadioByNameContains(root, "People in Bosch Group")
    && OneDriveShare_HasRadioByNameContains(root, "existing access")
        return true
    return false
}

OneDriveShare_ClickBack(root) {
    backBtn := UiElements_TrySaved(root, "explorer.exe", "Back")
    if !backBtn {
        try backBtn := root.FindFirst({ Name: "Back", Type: "50000" })
        catch {
        }
    }
    if !backBtn {
        try backBtn := root.FindFirst({ Name: "Back", Type: "50000", matchmode: "Substring" })
        catch {
        }
    }
    if !backBtn
        throw Error("Could not find Back button in Link settings.")
    OneDriveShare_Click(backBtn)
    if !OneDriveShare_WaitForAutomationId(root, "copy-button", 10000, "CopyLink")
        throw Error("Timed out returning to main Share view after Back.")
    return true
}

OneDriveShare_SelectSavedRadio(root, elementId) {
    radio := 0
    try radio := UiElements_TrySaved(root, "explorer.exe", elementId)
    if !radio
        return false
    try {
        if radio.GetPropertyValue(UIA.Property.IsSelectionItemPatternAvailable) {
            if !radio.SelectionItemPattern.IsSelected
                radio.SelectionItemPattern.Select()
            return true
        }
    } catch {
    }
    return OneDriveShare_Click(radio)
}

OneDriveShare_SelectRadioByNameContains(root, nameNeedle, timeout := 5000) {
    deadline := A_TickCount + timeout
    while (A_TickCount < deadline) {
        try {
            radios := root.FindAll({ Type: "RadioButton" })
            for radio in radios {
                n := ""
                try n := radio.Name
                if (n != "" && InStr(n, nameNeedle)) {
                    try {
                        if radio.GetPropertyValue(UIA.Property.IsSelectionItemPatternAvailable) {
                            if !radio.SelectionItemPattern.IsSelected
                                radio.SelectionItemPattern.Select()
                            return true
                        }
                    } catch {
                    }
                    ; Fallback: invoke/click the radio if SelectionItem isn't available.
                    OneDriveShare_Click(radio)
                    return true
                }
            }
        } catch {
        }
        Sleep 80
    }
    return false
}

OneDriveShare_WaitForClipboardChange(oldClip, timeout := 5000) {
    deadline := A_TickCount + timeout
    while (A_TickCount < deadline) {
        if (A_Clipboard != "" && A_Clipboard != oldClip)
            return true
        Sleep 80
    }
    return false
}

; Shift + P : Select first pinned item in Explorer sidebar - Pinned
+p::
{
    SelectExplorerSidebarFirstPinned_EX()
}

; Shift + L : Select the last item of the Explorer sidebar - Last
+l::
{
    ; First, call the same logic as +P to select the desktop (first pinned item)
    SelectExplorerSidebarFirstPinned_EX()
    Sleep 200

    ; Then press END to go down to the bottom of the tree
    Send "{End}"
    Send "{Up}"
    Send "{Up}"
    Send "{Up}"
    Send "{Up}"
}

; Shift + W : Compress selected items to .zip (WinRAR at home, 7-Zip at work, tar.exe fallback)
+w::
{
    Explorer_ArchiveCompress()
}

; Shift + X : Extract selected archive(s) to current folder (WinRAR at home, 7-Zip at work, tar.exe fallback)
+x::
{
    Explorer_ArchiveExtractHere()
}

; Shift + G : Open folder in IDE — Antigravity (personal) / VS Code (work); always new window
+g::
{
    Explorer_OpenFolderInIde()
}

; Shift + T : Open Windows Terminal in focused/selected folder (new window)
+t::
{
    Explorer_OpenFolderInWindowsTerminal()
}

Explorer_ResolveAntigravityExe() {
    ; Personal install path (user-confirmed). Work PC has no Antigravity.
    localAppData := EnvGet("LOCALAPPDATA")
    if (localAppData = "")
        return ""
    ; Current product name after rename.
    candidate := localAppData "\Programs\Antigravity IDE\Antigravity IDE.exe"
    if FileExist(candidate)
        return candidate
    ; Legacy install folder / exe name.
    candidate := localAppData "\Programs\antigravity\Antigravity.exe"
    if FileExist(candidate)
        return candidate
    return ""
}

Explorer_ResolveVSCodeExe() {
    global VS_CODE_EXE_WORK
    if (IsSet(VS_CODE_EXE_WORK) && VS_CODE_EXE_WORK != "" && FileExist(VS_CODE_EXE_WORK))
        return VS_CODE_EXE_WORK
    localAppData := EnvGet("LOCALAPPDATA")
    if (localAppData = "")
        return ""
    candidate := localAppData "\Programs\Microsoft VS Code\Code.exe"
    if FileExist(candidate)
        return candidate
    return ""
}

; Prefer selected folder; if a file is selected, open its parent; else current Explorer folder.
Explorer_GetFolderPathForIde() {
    explorerHwnd := WinExist("A")
    if !explorerHwnd
        return ""

    try {
        shell := ComObject("Shell.Application")
        for window in shell.Windows {
            try {
                if (!window || Integer(window.hwnd) != explorerHwnd)
                    continue
                selected := window.Document.SelectedItems
                if (selected && Integer(selected.Count) > 0) {
                    loop Integer(selected.Count) {
                        try {
                            item := selected.Item(A_Index - 1)
                            path := item.Path
                            if (path = "")
                                continue
                            if DirExist(path)
                                return path
                            if FileExist(path) {
                                SplitPath(path, , &parent)
                                if (parent != "" && DirExist(parent))
                                    return parent
                            }
                        } catch {
                        }
                    }
                }
                try {
                    folderPath := window.Document.Folder.Self.Path
                    if (folderPath != "" && DirExist(folderPath))
                        return folderPath
                } catch {
                }
                break
            } catch {
            }
        }
    } catch {
    }

    return Explorer_GetActiveFolderPath()
}

Explorer_OpenFolderInIde() {
    global IS_WORK_ENVIRONMENT

    isWork := IsSet(IS_WORK_ENVIRONMENT) && IS_WORK_ENVIRONMENT
    ideName := isWork ? "VS Code" : "Antigravity"
    exe := isWork ? Explorer_ResolveVSCodeExe() : Explorer_ResolveAntigravityExe()
    if (exe = "") {
        ShowCenteredOverlay_Utils("❌ " . ideName . " not found", 2500, BANNER_ACCENT_ERROR)
        return
    }

    folder := Explorer_GetFolderPathForIde()
    if (folder = "" || !DirExist(folder)) {
        ShowCenteredOverlay_Utils("❌ No folder to open in " . ideName, 2500, BANNER_ACCENT_ERROR)
        return
    }

    StandardLoadingBar_Show("⏳ Opening in " . ideName . "...", BANNER_ACCENT_INTERMEDIATE, { passive: false })
    try {
        ; --new-window: always spawn another window (default reuses the single instance).
        Run('"' exe '" --new-window "' folder '"')
        StandardLoadingBar_Update("✅ Opened in " . ideName, BANNER_ACCENT_SUCCESS)
        StandardLoadingBar_Hide(500)
    } catch as e {
        StandardLoadingBar_Hide(0)
        ShowCenteredOverlay_Utils("❌ " . ideName . " open failed: " . e.Message, 2500, BANNER_ACCENT_ERROR)
    }
}

Explorer_ResolveWindowsTerminalExe() {
    ; Per-user WindowsApps stub (Store install); else bare `wt.exe` from PATH.
    localAppData := EnvGet("LOCALAPPDATA")
    if (localAppData != "") {
        candidate := localAppData "\Microsoft\WindowsApps\wt.exe"
        if FileExist(candidate)
            return candidate
    }
    return "wt.exe"
}

Explorer_OpenFolderInWindowsTerminal() {
    folder := Explorer_GetFolderPathForIde()
    if (folder = "" || !DirExist(folder)) {
        ShowCenteredOverlay_Utils("❌ No folder to open in Terminal", 2500, BANNER_ACCENT_ERROR)
        return
    }

    wt := Explorer_ResolveWindowsTerminalExe()
    StandardLoadingBar_Show("⏳ Opening Windows Terminal...", BANNER_ACCENT_INTERMEDIATE, { passive: false })
    try {
        ; -w new: always a new Terminal window; -d: start in folder.
        Run('"' wt '" -w new -d "' folder '"')
        StandardLoadingBar_Update("✅ Opened Windows Terminal", BANNER_ACCENT_SUCCESS)
        StandardLoadingBar_Hide(500)
    } catch as e {
        StandardLoadingBar_Hide(0)
        ShowCenteredOverlay_Utils("❌ Terminal open failed: " . e.Message, 2500, BANNER_ACCENT_ERROR)
    }
}

; Shift + B : Set selected image(s) as desktop background (IDesktopWallpaper COM)
+b::
{
    Explorer_SetAsDesktopBackground()
}

Explorer_ResolveWinRarInfo() {
    for regKey in [
        "HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WinRAR.exe",
        "HKCU\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WinRAR.exe"
    ] {
        try {
            p := Trim(RegRead(regKey, "", ""), '" ')
            if (p != "" && FileExist(p))
                return { kind: "winrar", exe: p, label: "WinRAR" }
        } catch {
        }
    }

    candidates := [A_ProgramFiles "\WinRAR\WinRAR.exe"]
    pf86 := EnvGet("ProgramFiles(x86)")
    if (pf86 != "")
        candidates.Push(pf86 "\WinRAR\WinRAR.exe")

    for c in candidates {
        if FileExist(c)
            return { kind: "winrar", exe: c, label: "WinRAR" }
    }
    return 0
}

Explorer_Resolve7ZipInfo() {
    dirs := []
    for regKey in [
        "HKLM\SOFTWARE\7-Zip",
        "HKCU\SOFTWARE\7-Zip",
        "HKLM\SOFTWARE\WOW6432Node\7-Zip"
    ] {
        try {
            d := RTrim(Trim(RegRead(regKey, "Path", ""), '" '), "\")
            if (d != "")
                dirs.Push(d)
        } catch {
        }
    }

    dirs.Push(A_ProgramFiles "\7-Zip")
    pf86 := EnvGet("ProgramFiles(x86)")
    if (pf86 != "")
        dirs.Push(pf86 "\7-Zip")
    localAppData := EnvGet("LOCALAPPDATA")
    if (localAppData != "")
        dirs.Push(localAppData "\Programs\7-Zip")

    for d in dirs {
        guiExe := d "\7zG.exe"
        if FileExist(guiExe)
            return { kind: "7zg", exe: guiExe, label: "7-Zip" }
        cliExe := d "\7z.exe"
        if FileExist(cliExe)
            return { kind: "7z", exe: cliExe, label: "7-Zip" }
    }
    return 0
}

Explorer_ResolveArchiver() {
    global IS_WORK_ENVIRONMENT
    isWork := IsSet(IS_WORK_ENVIRONMENT) && IS_WORK_ENVIRONMENT

    if isWork {
        arch := Explorer_Resolve7ZipInfo()
        if arch
            return arch
        arch := Explorer_ResolveWinRarInfo()
        if arch
            return arch
    } else {
        arch := Explorer_ResolveWinRarInfo()
        if arch
            return arch
        arch := Explorer_Resolve7ZipInfo()
        if arch
            return arch
    }

    tarExe := A_WinDir "\System32\tar.exe"
    if FileExist(tarExe)
        return { kind: "tar", exe: tarExe, label: "tar" }
    return 0
}

Explorer_NormalizeDirPath(dir) {
    if (dir = "")
        return ""
    trimmed := RTrim(dir, "\")
    if RegExMatch(trimmed, "^[A-Za-z]:$")
        return trimmed "\"
    return trimmed
}

Explorer_BuildUniqueZipPath(outputDir, itemPaths) {
    if (itemPaths.Length = 1) {
        p := RTrim(itemPaths[1], "\")
        SplitPath(p, &fileName, , , &nameNoExt)
        baseName := DirExist(p) ? fileName : (nameNoExt != "" ? nameNoExt : fileName)
    } else {
        trimmedDir := RTrim(outputDir, "\")
        SplitPath(trimmedDir, &folderName)
        baseName := (folderName != "" && !RegExMatch(folderName, "^[A-Za-z]:$")) ? folderName : "Archive"
    }
    if (baseName = "")
        baseName := "Archive"

    dirPrefix := RTrim(outputDir, "\") "\"
    candidate := dirPrefix baseName ".zip"
    if !FileExist(candidate)
        return candidate

    i := 2
    loop {
        candidate := dirPrefix baseName " (" i ").zip"
        if !FileExist(candidate)
            return candidate
        i++
    }
}

Explorer_WriteUtf8ListFile(entries) {
    listPath := A_Temp "\ahk_archive_list_" A_TickCount "_" Random(1000, 99999) ".txt"
    f := FileOpen(listPath, "w", "UTF-8-RAW")
    if !f
        throw Error("Could not create temporary archive list file")
    try {
        for entry in entries
            f.Write(entry "`n")
    } finally {
        f.Close()
    }
    return listPath
}

Explorer_ResolveArchiveFilePath(path) {
    static archiveExts := Map(
        "zip", 1, "zipx", 1, "rar", 1, "7z", 1,
        "tar", 1, "gz", 1, "tgz", 1, "bz2", 1, "tbz2", 1,
        "xz", 1, "txz", 1, "zst", 1, "tzst", 1,
        "cab", 1, "iso", 1, "lz", 1, "lzma", 1,
        "arj", 1, "lzh", 1, "lha", 1, "wim", 1, "swm", 1, "esd", 1,
        "dmg", 1, "deb", 1, "rpm", 1, "cpio", 1, "z", 1, "taz", 1, "001", 1
    )
    if (path = "")
        return ""
    SplitPath(path, , , &ext)
    if (StrLower(ext) = "lnk") {
        target := ""
        try FileGetShortcut(path, &target)
        if (target != "") {
            path := target
            SplitPath(path, , , &ext)
        }
    }
    if (!FileExist(path) || DirExist(path))
        return ""
    return archiveExts.Has(StrLower(ext)) ? path : ""
}

Explorer_ArchiveCompress() {
    sel := Explorer_GetActiveSelection()
    if !sel.supported {
        ShowCenteredOverlay_Utils("❌ Focus File Explorer or Desktop to compress", 2000, BANNER_ACCENT_ERROR)
        return
    }
    if (sel.paths.Length = 0) {
        ShowCenteredOverlay_Utils("❌ No file or folder selected", 2000, BANNER_ACCENT_ERROR)
        return
    }

    validPaths := []
    relNames := []
    parentDirs := []
    seen := Map()
    commonParent := ""
    sameParent := true

    for rawPath in sel.paths {
        p := RTrim(rawPath, "\")
        if (p = "" || RegExMatch(p, "^[A-Za-z]:$"))
            continue
        if !FileExist(p)
            continue
        key := StrLower(p)
        if seen.Has(key)
            continue
        seen[key] := true

        SplitPath(p, &itemName, &parentDir)
        normParent := Explorer_NormalizeDirPath(parentDir)
        if (itemName = "" || normParent = "" || !DirExist(normParent))
            continue

        if (commonParent = "")
            commonParent := normParent
        else if (StrLower(commonParent) != StrLower(normParent))
            sameParent := false

        validPaths.Push(p)
        relNames.Push(itemName)
        parentDirs.Push(normParent)
    }

    if (validPaths.Length = 0) {
        ShowCenteredOverlay_Utils("❌ Selected item cannot be compressed", 2000, BANNER_ACCENT_ERROR)
        return
    }

    arch := Explorer_ResolveArchiver()
    if !arch {
        ShowCenteredOverlay_Utils("❌ No archiver found (WinRAR / 7-Zip / tar)", 2500, BANNER_ACCENT_ERROR)
        return
    }

    if sameParent {
        outputDir := commonParent
        workDir := commonParent
    } else {
        activeDir := Explorer_GetActiveFolderPath()
        outputDir := (activeDir != "" && DirExist(activeDir)) ? Explorer_NormalizeDirPath(activeDir) : parentDirs[1]
        workDir := outputDir
    }

    archivePath := Explorer_BuildUniqueZipPath(outputDir, validPaths)
    SplitPath(archivePath, &arcFileName)

    StandardLoadingBar_Show("⏳ Compressing with " . arch.label . "...", BANNER_ACCENT_INTERMEDIATE, { passive: false })
    listFile := ""
    try {
        if (arch.kind = "winrar") {
            listFile := Explorer_WriteUtf8ListFile(sameParent ? relNames : validPaths)
            switches := sameParent ? "a -afzip -scfl -ibck" : "a -afzip -ep1 -scfl -ibck"
            cmd := '"' arch.exe '" ' switches ' -- "' archivePath '" @"' listFile '"'
            exitCode := RunWait(cmd, workDir)
        } else if (arch.kind = "7zg" || arch.kind = "7z") {
            listFile := Explorer_WriteUtf8ListFile(sameParent ? relNames : validPaths)
            extra := (arch.kind = "7z") ? " -y" : ""
            runOpt := (arch.kind = "7z") ? "Hide" : ""
            cmd := '"' arch.exe '" a -tzip -scsUTF-8' extra ' -- "' archivePath '" @"' listFile '"'
            exitCode := RunWait(cmd, workDir, runOpt)
        } else {
            args := ""
            if sameParent {
                args := "--"
                for name in relNames
                    args .= ' "' name '"'
            } else {
                for i, name in relNames
                    args .= ' -C "' RTrim(parentDirs[i], "\") '" "' name '"'
            }
            cmd := '"' arch.exe '" -a -c -f "' archivePath '" ' Trim(args)
            exitCode := RunWait(cmd, workDir, "Hide")
        }

        if (exitCode = 255) {
            StandardLoadingBar_Hide(0)
            return
        }
        if (exitCode != 0 && !(exitCode = 1 && arch.kind != "tar" && FileExist(archivePath)))
            throw Error(arch.label " exited with code " exitCode)

        StandardLoadingBar_Update("✅ Compressed (" . arch.label . "): " . arcFileName, BANNER_ACCENT_SUCCESS)
        StandardLoadingBar_Hide(600)
    } catch as e {
        StandardLoadingBar_Hide(0)
        ShowCenteredOverlay_Utils("❌ Compress error: " . e.Message, 2500, BANNER_ACCENT_ERROR)
    } finally {
        if (listFile != "")
            try FileDelete(listFile)
    }
}

Explorer_ArchiveExtractHere() {
    sel := Explorer_GetActiveSelection()
    if !sel.supported {
        ShowCenteredOverlay_Utils("❌ Focus File Explorer or Desktop to extract", 2000, BANNER_ACCENT_ERROR)
        return
    }
    if (sel.paths.Length = 0) {
        ShowCenteredOverlay_Utils("❌ No archive selected", 2000, BANNER_ACCENT_ERROR)
        return
    }

    archives := []
    seen := Map()
    for p in sel.paths {
        resolved := Explorer_ResolveArchiveFilePath(p)
        if (resolved = "")
            continue
        key := StrLower(resolved)
        if !seen.Has(key) {
            seen[key] := true
            archives.Push(resolved)
        }
    }

    if (archives.Length = 0) {
        ShowCenteredOverlay_Utils("❌ Selected item is not a supported archive", 2000, BANNER_ACCENT_ERROR)
        return
    }

    arch := Explorer_ResolveArchiver()
    if !arch {
        ShowCenteredOverlay_Utils("❌ No archiver found (WinRAR / 7-Zip / tar)", 2500, BANNER_ACCENT_ERROR)
        return
    }

    StandardLoadingBar_Show("⏳ Extracting with " . arch.label . "...", BANNER_ACCENT_INTERMEDIATE, { passive: false })
    try {
        for arcPath in archives {
            SplitPath(arcPath, &arcName, &parentDir)
            destDir := Explorer_NormalizeDirPath(parentDir)
            if (destDir = "" || !DirExist(destDir))
                throw Error("Destination folder not found for " arcName)

            if (arch.kind = "winrar") {
                cmd := '"' arch.exe '" x -ibck -- "' arcPath '"'
                exitCode := RunWait(cmd, destDir)
            } else if (arch.kind = "7zg" || arch.kind = "7z") {
                extra := (arch.kind = "7z") ? " -y" : ""
                runOpt := (arch.kind = "7z") ? "Hide" : ""
                cmd := '"' arch.exe '" x' extra ' -- "' arcPath '"'
                exitCode := RunWait(cmd, destDir, runOpt)
            } else {
                cmd := '"' arch.exe '" -x -f "' arcPath '"'
                exitCode := RunWait(cmd, destDir, "Hide")
            }

            if (exitCode = 255) {
                StandardLoadingBar_Hide(0)
                return
            }
            if (exitCode != 0 && !(exitCode = 1 && arch.kind != "tar"))
                throw Error(arch.label " exited with code " exitCode " on " arcName)
        }

        if (archives.Length = 1) {
            SplitPath(archives[1], &firstArcName)
            StandardLoadingBar_Update("✅ Extracted (" . arch.label . "): " . firstArcName, BANNER_ACCENT_SUCCESS)
        } else {
            StandardLoadingBar_Update("✅ Extracted " . archives.Length . " archives (" . arch.label . ")", BANNER_ACCENT_SUCCESS)
        }
        StandardLoadingBar_Hide(600)
    } catch as e {
        StandardLoadingBar_Hide(0)
        ShowCenteredOverlay_Utils("❌ Extract error: " . e.Message, 2500, BANNER_ACCENT_ERROR)
    }
}

Explorer_GetActiveSelection() {
    hwnd := WinExist("A")
    if !hwnd
        return { supported: false, paths: [] }

    winClass := ""
    try winClass := WinGetClass(hwnd)
    if (winClass = "")
        return { supported: false, paths: [] }

    supported := false
    targetWin := 0
    paths := []

    try {
        shell := ComObject("Shell.Application")
        wins := shell.Windows

        if (winClass = "Progman" || winClass = "WorkerW") {
            supported := true
            ; CSIDL_DESKTOP = 0, SWC_DESKTOP = 8, SWFO_NEEDDISPATCH = 1
            hwndBuf := Buffer(4, 0)
            targetWin := wins.FindWindowSW(0, 0, 8, ComValue(0x4003, hwndBuf.Ptr), 1)
        } else if (winClass = "CabinetWClass" || winClass = "ExploreWClass") {
            supported := true
            activeTab := 0
            try activeTab := ControlGetHwnd("ShellTabWindowClass1", "ahk_id " hwnd)
            fallbackWin := 0
            for w in wins {
                try {
                    if (!w || Integer(w.hwnd) != hwnd)
                        continue
                    if !fallbackWin
                        fallbackWin := w
                    if activeTab {
                        sb := ComObjQuery(w, "{4C96BE40-915C-11CF-99D3-00AA004AE837}", "{000214E2-0000-0000-C000-000000000046}")
                        ComCall(3, sb, "ptr*", &tabHwnd := 0)
                        if (tabHwnd = activeTab) {
                            targetWin := w
                            break
                        }
                    }
                } catch {
                }
            }
            if !targetWin
                targetWin := fallbackWin
        } else {
            return { supported: false, paths: [] }
        }

        if targetWin {
            selected := targetWin.Document.SelectedItems
            if selected {
                count := Integer(selected.Count)
                loop count {
                    try {
                        item := selected.Item(A_Index - 1)
                        p := item.Path
                        if (p != "")
                            paths.Push(p)
                    } catch {
                    }
                }
            }
        }
    } catch {
    }

    return { supported: supported, paths: paths }
}

Explorer_ResolveWallpaperImagePath(path) {
    static supportedExts := Map(
        "avci", 1, "avcs", 1, "avif", 1, "avifs", 1,
        "bmp", 1, "dib", 1, "gif", 1,
        "heic", 1, "heics", 1, "heif", 1, "heifs", 1, "hif", 1,
        "jfif", 1, "jpe", 1, "jpeg", 1, "jpg", 1, "jxl", 1, "jxr", 1,
        "png", 1, "tif", 1, "tiff", 1, "wdp", 1, "webp", 1
    )
    if (path = "")
        return ""
    SplitPath(path, , , &ext)
    if (StrLower(ext) = "lnk") {
        target := ""
        try FileGetShortcut(path, &target)
        if (target != "") {
            path := target
            SplitPath(path, , , &ext)
        }
    }
    if (!FileExist(path) || DirExist(path))
        return ""
    return supportedExts.Has(StrLower(ext)) ? path : ""
}

Explorer_ApplyDesktopWallpaperSingle(imagePath) {
    try {
        dw := ComObject("{C2CF3110-460E-4fc1-B9D0-8A1C0C9CC4BD}", "{B92B56A9-8B55-4E14-9A89-0199BBB6F93B}")
        ; IDesktopWallpaper::SetWallpaper(NULL, imagePath) — sets all monitors and auto-enables wallpaper.
        ComCall(3, dw, "ptr", 0, "wstr", imagePath)
        return
    } catch as comErr {
        ; SPI_SETDESKWALLPAPER = 0x0014, SPIF_UPDATEINIFILE | SPIF_SENDCHANGE = 0x0003
        ok := DllCall("user32\SystemParametersInfoW", "uint", 0x0014, "uint", 0, "wstr", imagePath, "uint", 0x0003, "int")
        if !ok
            throw Error("IDesktopWallpaper (" comErr.Message ") and SystemParametersInfoW (LastError=" A_LastError ") both failed")
    }
}

Explorer_ApplyDesktopWallpaperSlideshow(imagePaths) {
    dw := ComObject("{C2CF3110-460E-4fc1-B9D0-8A1C0C9CC4BD}", "{B92B56A9-8B55-4E14-9A89-0199BBB6F93B}")
    pidls := []
    itemArray := 0
    try {
        for p in imagePaths {
            pidl := DllCall("shell32\ILCreateFromPathW", "wstr", p, "ptr")
            if pidl
                pidls.Push(pidl)
        }
        if (pidls.Length = 0)
            throw Error("Could not build shell item list for slideshow")

        buf := Buffer(pidls.Length * A_PtrSize, 0)
        for i, pidl in pidls
            NumPut("ptr", pidl, buf, (i - 1) * A_PtrSize)

        hr := DllCall("shell32\SHCreateShellItemArrayFromIDLists", "uint", pidls.Length, "ptr", buf.Ptr, "ptr*", &itemArray, "int")
        if (hr < 0 || !itemArray)
            throw OSError(hr)

        ; IDesktopWallpaper::SetSlideshow(IShellItemArray*)
        ComCall(12, dw, "ptr", itemArray)
    } finally {
        if itemArray
            ObjRelease(itemArray)
        for pidl in pidls
            DllCall("shell32\ILFree", "ptr", pidl)
    }
}

Explorer_SetAsDesktopBackground() {
    sel := Explorer_GetActiveSelection()
    if !sel.supported {
        ShowCenteredOverlay_Utils("❌ Focus File Explorer or Desktop to set wallpaper", 2000, BANNER_ACCENT_ERROR)
        return
    }
    if (sel.paths.Length = 0) {
        ShowCenteredOverlay_Utils("❌ No file selected", 2000, BANNER_ACCENT_ERROR)
        return
    }

    imagePaths := []
    seen := Map()
    for p in sel.paths {
        resolved := Explorer_ResolveWallpaperImagePath(p)
        if (resolved = "")
            continue
        key := StrLower(resolved)
        if !seen.Has(key) {
            seen[key] := true
            imagePaths.Push(resolved)
        }
    }

    if (imagePaths.Length = 0) {
        ShowCenteredOverlay_Utils("❌ Selected item is not a supported image", 2000, BANNER_ACCENT_ERROR)
        return
    }

    StandardLoadingBar_Show("⏳ Setting desktop background...", BANNER_ACCENT_INTERMEDIATE, { passive: false })
    try {
        if (imagePaths.Length = 1) {
            Explorer_ApplyDesktopWallpaperSingle(imagePaths[1])
            SplitPath(imagePaths[1], &fileName)
            StandardLoadingBar_Update("✅ Desktop background set: " . fileName, BANNER_ACCENT_SUCCESS)
        } else {
            Explorer_ApplyDesktopWallpaperSlideshow(imagePaths)
            StandardLoadingBar_Update("✅ Desktop slideshow set (" . imagePaths.Length . " images)", BANNER_ACCENT_SUCCESS)
        }
        StandardLoadingBar_Hide(600)
    } catch as e {
        StandardLoadingBar_Hide(0)
        ShowCenteredOverlay_Utils("❌ Set as background error: " . e.Message, 2500, BANNER_ACCENT_ERROR)
    }
}
