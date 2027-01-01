; =============================================================================
; Utils module: git_push_repos_gui.ahk
; Keyboard-navigable CRUD manager for assets\data\git_push_repos.ini.
; Entry: Win+Alt+Shift+W → [Y] ("Push repos — manage git push list").
; =============================================================================

global g_GitPushReposGui := false
global g_GitPushReposLv := false
global g_GitPushReposSummary := false
global g_GitPushReposHotkeys := []
global g_GitPushReposGuiActive := false
global g_GitPushReposSubDialogOpen := false
global g_GitPushReposPrevEscape := ""
global g_GitPushReposFormGui := false
global g_GitPushReposImportGui := false

GitPushReposGui_IsOpen() {
    global g_GitPushReposGui, g_GitPushReposGuiActive
    if (!g_GitPushReposGuiActive)
        return false
    try return IsObject(g_GitPushReposGui) && WinExist("ahk_id " g_GitPushReposGui.Hwnd)
    catch {
        return false
    }
}

GitPushReposGui_CenterWindow(guiObj, w := 940, h := 520) {
    mon := ""
    try mon := UtilitySelector_ActiveMonitorWorkArea()
    catch {
        MonitorGetWorkArea(MonitorGetPrimary(), &ml, &mt, &mr, &mb)
        mon := { left: ml, top: mt, right: mr, bottom: mb, width: mr - ml, height: mb - mt }
    }
    maxW := Max(620, mon.width - 40)
    maxH := Max(360, mon.height - 40)
    if (w > maxW)
        w := maxW
    if (h > maxH)
        h := maxH
    x := mon.left + (mon.width - w) // 2
    y := mon.top + (mon.height - h) // 2
    guiObj.Show("x" . x . " y" . y . " w" . w . " h" . h)
}

GitPushReposGui_OwnerHwnd() {
    global g_GitPushReposGui
    try {
        if (IsObject(g_GitPushReposGui))
            return g_GitPushReposGui.Hwnd
    } catch {
    }
    return 0
}

GitPushReposGui_OwnerOpt() {
    hwnd := GitPushReposGui_OwnerHwnd()
    return hwnd ? (" Owner" . hwnd) : ""
}

GitPushReposGui_GuiOwner() {
    hwnd := GitPushReposGui_OwnerHwnd()
    return hwnd ? (" +Owner" . hwnd) : ""
}

GitPushReposGui_DialogsBegin() {
    global g_GitPushReposGui, g_GitPushReposSubDialogOpen
    g_GitPushReposSubDialogOpen := true
    try {
        if (IsObject(g_GitPushReposGui))
            g_GitPushReposGui.Opt("-AlwaysOnTop")
    } catch {
    }
}

GitPushReposGui_DialogsEnd() {
    global g_GitPushReposGui, g_GitPushReposSubDialogOpen
    g_GitPushReposSubDialogOpen := false
    try {
        if (IsObject(g_GitPushReposGui) && WinExist("ahk_id " g_GitPushReposGui.Hwnd)) {
            g_GitPushReposGui.Opt("+AlwaysOnTop")
            WinActivate("ahk_id " g_GitPushReposGui.Hwnd)
        }
    } catch {
    }
}

GitPushReposGui_Notify(msg, ms := 1600, accent := "") {
    if (accent = "")
        accent := BANNER_ACCENT_INFO
    try ShowCenteredOverlay_Utils(msg, ms, accent)
    catch {
    }
}

GitPushReposGui_SelectedIndex() {
    global g_GitPushReposLv, g_GitPushRepos
    if (!IsObject(g_GitPushReposLv))
        return 0
    row := 0
    try {
        row := g_GitPushReposLv.GetNext(0, "F")
        if (!row)
            row := g_GitPushReposLv.GetNext(0)
    } catch {
        row := 0
    }
    if (row < 1 || row > g_GitPushRepos.Length)
        return 0
    return row
}

GitPushReposGui_SelectRow(idx) {
    global g_GitPushReposLv, g_GitPushRepos
    if (!IsObject(g_GitPushReposLv) || g_GitPushRepos.Length = 0)
        return
    if (idx < 1)
        idx := 1
    if (idx > g_GitPushRepos.Length)
        idx := g_GitPushRepos.Length
    try {
        g_GitPushReposLv.Modify(0, "-Select -Focus")
        g_GitPushReposLv.Modify(idx, "Select Focus Vis")
    } catch {
    }
}

GitPushReposGui_Refresh(keepIndex := 0) {
    global g_GitPushReposLv, g_GitPushReposSummary, g_GitPushRepos
    list := GitPushRepos_Load(true)
    if (!IsObject(g_GitPushReposLv))
        return

    isWork := GitPushRepos_IsWorkEnv()
    activeCount := GitPushRepos_ActiveForCurrentEnv(list).Length

    try g_GitPushReposLv.Delete()
    catch {
    }

    for i, entry in list {
        enMark := entry.enabled ? "✓" : "—"
        status := GitPushRepos_QuickStatus(entry, isWork)
        g_GitPushReposLv.Add("", i, enMark, entry.name, status, entry.path, entry.workPath)
    }

    if (IsObject(g_GitPushReposSummary)) {
        envName := isWork ? "Work" : "Personal"
        try g_GitPushReposSummary.Value := "Environment: " . envName
            . "   ·   Active: " . activeCount . " / " . list.Length
            . "   ·   assets\data\git_push_repos.ini"
        catch {
        }
    }

    if (list.Length > 0)
        GitPushReposGui_SelectRow(keepIndex > 0 ? keepIndex : 1)
}

GitPushReposGui_HotIf(*) {
    global g_GitPushReposGui, g_GitPushReposGuiActive, g_GitPushReposSubDialogOpen
    if (!g_GitPushReposGuiActive || g_GitPushReposSubDialogOpen || !IsObject(g_GitPushReposGui))
        return false
    try return WinActive("ahk_id " g_GitPushReposGui.Hwnd)
    catch {
        return false
    }
}

GitPushReposGui_UnbindHotkeys() {
    global g_GitPushReposHotkeys
    try HotIf(GitPushReposGui_HotIf)
    catch {
    }
    for key in g_GitPushReposHotkeys {
        try Hotkey(key, "Off")
        catch {
        }
    }
    g_GitPushReposHotkeys := []
    try HotIf()
    catch {
    }
}

GitPushReposGui_BindHotkeys() {
    global g_GitPushReposHotkeys
    GitPushReposGui_UnbindHotkeys()
    pairs := [
        ["a", GitPushReposGui_OnAdd],
        ["A", GitPushReposGui_OnAdd],
        ["Insert", GitPushReposGui_OnAdd],
        ["i", GitPushReposGui_ImportFromProjects],
        ["I", GitPushReposGui_ImportFromProjects],
        ["e", GitPushReposGui_OnEdit],
        ["E", GitPushReposGui_OnEdit],
        ["F2", GitPushReposGui_OnEdit],
        ["Space", GitPushReposGui_OnToggle],
        ["d", GitPushReposGui_OnDelete],
        ["D", GitPushReposGui_OnDelete],
        ["Delete", GitPushReposGui_OnDelete],
        ["u", GitPushReposGui_OnMoveUp],
        ["U", GitPushReposGui_OnMoveUp],
        ["j", GitPushReposGui_OnMoveDown],
        ["J", GitPushReposGui_OnMoveDown],
        ["p", GitPushReposGui_OnPushNow],
        ["P", GitPushReposGui_OnPushNow],
        ["r", GitPushReposGui_OnRefresh],
        ["R", GitPushReposGui_OnRefresh],
        ["Escape", GitPushReposGui_Cleanup]
    ]
    try HotIf(GitPushReposGui_HotIf)
    catch {
        return
    }
    for pair in pairs {
        try {
            Hotkey(pair[1], pair[2], "On")
            g_GitPushReposHotkeys.Push(pair[1])
        } catch {
        }
    }
    try HotIf()
    catch {
    }
}

GitPushReposGui_OnEscape(*) {
    if (GitPushReposGui_IsOpen()) {
        GitPushReposGui_Cleanup()
        return true
    }
    return false
}

GitPushReposGui_Cleanup(*) {
    global g_GitPushReposGui, g_GitPushReposLv, g_GitPushReposSummary
    global g_GitPushReposGuiActive, g_GitPushReposSubDialogOpen
    global g_GitPushReposPrevEscape, g_OnEscapePressed
    global g_GitPushReposFormGui, g_GitPushReposImportGui

    GitPushReposGui_UnbindHotkeys()

    if (IsObject(g_GitPushReposFormGui)) {
        try g_GitPushReposFormGui.Destroy()
        catch {
        }
        g_GitPushReposFormGui := false
    }
    if (IsObject(g_GitPushReposImportGui)) {
        try g_GitPushReposImportGui.Destroy()
        catch {
        }
        g_GitPushReposImportGui := false
    }

    if (IsSet(g_OnEscapePressed) && g_OnEscapePressed = GitPushReposGui_OnEscape) {
        g_OnEscapePressed := g_GitPushReposPrevEscape
    }
    g_GitPushReposPrevEscape := ""

    if (IsObject(g_GitPushReposGui)) {
        try g_GitPushReposGui.Destroy()
        catch {
        }
    }
    g_GitPushReposGui := false
    g_GitPushReposLv := false
    g_GitPushReposSummary := false
    g_GitPushReposGuiActive := false
    g_GitPushReposSubDialogOpen := false
}

GitPushReposGui_FolderBasename(p) {
    clean := GitPushRepos_CleanPath(p)
    if (clean = "")
        return ""
    SplitPath(clean, &name)
    return name
}

GitPushReposGui_OnRefresh(*) {
    sel := GitPushReposGui_SelectedIndex()
    GitPushReposGui_Refresh(sel)
}

GitPushReposGui_OnAdd(*) {
    GitPushReposGui_OpenForm(0)
}

GitPushReposGui_OnEdit(*) {
    idx := GitPushReposGui_SelectedIndex()
    if (!idx) {
        GitPushReposGui_Notify("ℹ Select a repository to edit", 1400, BANNER_ACCENT_INFO)
        return
    }
    GitPushReposGui_OpenForm(idx)
}

GitPushReposGui_OnDoubleClick(*) {
    idx := GitPushReposGui_SelectedIndex()
    if (idx > 0)
        GitPushReposGui_OpenForm(idx)
}

GitPushReposGui_OnToggle(*) {
    global g_GitPushRepos
    idx := GitPushReposGui_SelectedIndex()
    if (!idx)
        return
    list := GitPushRepos_Load(true)
    if (idx < 1 || idx > list.Length)
        return
    list[idx].enabled := !list[idx].enabled
    if (!GitPushRepos_Save(list)) {
        GitPushReposGui_Notify("❌ Could not save git_push_repos.ini", 2000, BANNER_ACCENT_ERROR)
        return
    }
    stateText := list[idx].enabled ? "Enabled" : "Disabled"
    GitPushReposGui_Refresh(idx)
    GitPushReposGui_Notify((list[idx].enabled ? "✅ " : "ℹ ") . stateText . ": " . list[idx].name,
        1200, list[idx].enabled ? BANNER_ACCENT_SUCCESS : BANNER_ACCENT_INFO)
}

GitPushReposGui_OnMoveUp(*) {
    idx := GitPushReposGui_SelectedIndex()
    if (idx <= 1)
        return
    list := GitPushRepos_Load(true)
    if (idx > list.Length)
        return
    tmp := list[idx - 1]
    list[idx - 1] := list[idx]
    list[idx] := tmp
    if (!GitPushRepos_Save(list)) {
        GitPushReposGui_Notify("❌ Could not save order", 2000, BANNER_ACCENT_ERROR)
        return
    }
    GitPushReposGui_Refresh(idx - 1)
}

GitPushReposGui_OnMoveDown(*) {
    idx := GitPushReposGui_SelectedIndex()
    if (!idx)
        return
    list := GitPushRepos_Load(true)
    if (idx >= list.Length)
        return
    tmp := list[idx + 1]
    list[idx + 1] := list[idx]
    list[idx] := tmp
    if (!GitPushRepos_Save(list)) {
        GitPushReposGui_Notify("❌ Could not save order", 2000, BANNER_ACCENT_ERROR)
        return
    }
    GitPushReposGui_Refresh(idx + 1)
}

GitPushReposGui_OnDelete(*) {
    idx := GitPushReposGui_SelectedIndex()
    if (!idx)
        return
    list := GitPushRepos_Load(true)
    if (idx < 1 || idx > list.Length)
        return
    entry := list[idx]
    extra := ""
    scriptsTop := GitCli_RevParseTopLevel(A_ScriptDir)
    activePath := GitPushRepos_EnvPath(entry)
    if (StrLower(entry.name) = "scripts"
        || (scriptsTop != "" && activePath != "" && GitPushRepos_NormalizePathKey(activePath) = GitPushRepos_NormalizePathKey(scriptsTop))) {
        extra := "`n`nNote: Removing the Scripts repo means Scripts exports and auto-push will stop running until you re-add it."
    }

    GitPushReposGui_DialogsBegin()
    answer := "No"
    try {
        answer := MsgBoxYesNo(
            "Remove '" . entry.name . "' from the push list?" . extra
            . "`n`n(This only removes it from the list — files on disk are untouched.)",
            "Push Repositories — Delete",
            "YesNo Icon! Default2" . GitPushReposGui_OwnerOpt()
        )
    } finally {
        GitPushReposGui_DialogsEnd()
    }
    if (answer != "Yes")
        return

    list.RemoveAt(idx)
    if (!GitPushRepos_Save(list)) {
        GitPushReposGui_Notify("❌ Could not save git_push_repos.ini", 2000, BANNER_ACCENT_ERROR)
        return
    }
    nextIdx := (idx <= list.Length) ? idx : list.Length
    GitPushReposGui_Refresh(nextIdx)
    GitPushReposGui_Notify("✅ Removed: " . entry.name, 1400, BANNER_ACCENT_SUCCESS)
}

GitPushReposGui_OnPushNow(*) {
    GitPushReposGui_Cleanup()
    Utility_GitSyncPush()
}

GitPushReposGui_OpenForm(editIndex := 0) {
    global g_GitPushReposFormGui
    if (IsObject(g_GitPushReposFormGui)) {
        try WinActivate("ahk_id " g_GitPushReposFormGui.Hwnd)
        catch {
        }
        return
    }

    list := GitPushRepos_Load(true)
    isEdit := (editIndex >= 1 && editIndex <= list.Length)
    existing := isEdit ? list[editIndex] : { name: "", path: "", workPath: "", enabled: true }

    GitPushReposGui_DialogsBegin()
    savedIndex := 0
    savedName := ""
    formGui := false

    try {
        title := isEdit ? "Edit Push Repository" : "Add Push Repository"
        formGui := Gui("+AlwaysOnTop +ToolWindow" . GitPushReposGui_GuiOwner(), title)
        g_GitPushReposFormGui := formGui
        formGui.SetFont("s10", "Segoe UI")

        formGui.Add("Text", "xm y12 w110", "Name:")
        nameEdit := formGui.Add("Edit", "x+8 yp-3 w460", existing.name)

        formGui.Add("Text", "xm y+14 w110", "Personal Path:")
        pPathEdit := formGui.Add("Edit", "x+8 yp-3 w370", existing.path)
        pBrowseBtn := formGui.Add("Button", "x+6 yp-1 w84", "Browse…")

        formGui.Add("Text", "xm y+14 w110", "Work Path:")
        wPathEdit := formGui.Add("Edit", "x+8 yp-3 w370", existing.workPath)
        wBrowseBtn := formGui.Add("Button", "x+6 yp-1 w84", "Browse…")

        enabledChk := formGui.Add("CheckBox", "xm+118 y+14", "Enabled (include in #!+9 push, #!+W [J] pull, shutdown, and Act)")
        enabledChk.Value := existing.enabled ? 1 : 0

        saveBtn := formGui.Add("Button", "xm+360 y+18 w105 Default", "Save")
        cancelBtn := formGui.Add("Button", "x+8 yp w105", "Cancel")

        closed := false
        ownerOpt := " Owner" . formGui.Hwnd

        onBrowsePersonal(*) {
            startDir := DirExist(pPathEdit.Value) ? ("*" . pPathEdit.Value) : ""
            picked := DirSelect(startDir, 0, "Select Personal Repository Folder")
            if (picked != "") {
                pPathEdit.Value := GitPushRepos_CleanPath(picked)
                if (Trim(nameEdit.Value) = "")
                    nameEdit.Value := GitPushReposGui_FolderBasename(picked)
            }
        }
        onBrowseWork(*) {
            startDir := DirExist(wPathEdit.Value) ? ("*" . wPathEdit.Value) : ""
            picked := DirSelect(startDir, 0, "Select Work Repository Folder")
            if (picked != "") {
                wPathEdit.Value := GitPushRepos_CleanPath(picked)
                if (Trim(nameEdit.Value) = "")
                    nameEdit.Value := GitPushReposGui_FolderBasename(picked)
            }
        }
        pBrowseBtn.OnEvent("Click", onBrowsePersonal)
        wBrowseBtn.OnEvent("Click", onBrowseWork)

        onSave(*) {
            n := Trim(nameEdit.Value)
            pp := GitPushRepos_CleanPath(pPathEdit.Value)
            wp := GitPushRepos_CleanPath(wPathEdit.Value)
            en := (enabledChk.Value = 1)

            if (n = "") {
                MsgBox("Please enter a repository name.", title, "Icon!" . ownerOpt)
                try nameEdit.Focus()
                catch {
                }
                return
            }
            if (pp = "" && wp = "") {
                MsgBox("Please enter at least one path (Personal Path or Work Path).", title, "Icon!" . ownerOpt)
                try pPathEdit.Focus()
                catch {
                }
                return
            }

            dupIdx := GitPushRepos_FindDuplicateIndex(list, pp, wp, isEdit ? editIndex : 0)
            if (dupIdx > 0) {
                MsgBox("A repository with the same path is already in the list:`n`n"
                    . list[dupIdx].name, title, "Icon!" . ownerOpt)
                return
            }

            isWork := GitPushRepos_IsWorkEnv()
            activePath := isWork ? wp : pp
            if (activePath != "") {
                if (!DirExist(activePath)) {
                    ans := MsgBoxYesNo(
                        "This folder does not exist on this PC:`n`n" . activePath
                        . "`n`nSave it anyway? (It will be skipped with a warning until the folder exists.)",
                        title, "YesNo Icon! Default2" . ownerOpt
                    )
                    if (ans != "Yes")
                        return
                } else if (GitCli_RevParseTopLevel(activePath) = "") {
                    ans := MsgBoxYesNo(
                        "This folder does not appear to be a git repository:`n`n" . activePath
                        . "`n`nSave it anyway?",
                        title, "YesNo Icon! Default2" . ownerOpt
                    )
                    if (ans != "Yes")
                        return
                }
            }

            entryObj := { name: n, path: pp, workPath: wp, enabled: en }
            if (isEdit) {
                list[editIndex] := entryObj
                savedIndex := editIndex
            } else {
                list.Push(entryObj)
                savedIndex := list.Length
            }

            if (!GitPushRepos_Save(list)) {
                MsgBox("Failed to write assets\data\git_push_repos.ini.", title, "IconX" . ownerOpt)
                return
            }
            savedName := n
            closed := true
            formGui.Destroy()
        }

        onCancel(*) {
            closed := true
            formGui.Destroy()
        }

        saveBtn.OnEvent("Click", onSave)
        cancelBtn.OnEvent("Click", onCancel)
        formGui.OnEvent("Close", onCancel)
        formGui.OnEvent("Escape", onCancel)

        GitPushReposGui_CenterWindow(formGui, 610, 220)
        try nameEdit.Focus()
        catch {
        }
        try WinWaitClose("ahk_id " formGui.Hwnd)
        catch {
        }
    } finally {
        g_GitPushReposFormGui := false
        GitPushReposGui_DialogsEnd()
    }

    if (savedIndex > 0) {
        GitPushReposGui_Refresh(savedIndex)
        GitPushReposGui_Notify("✅ Saved: " . savedName, 1400, BANNER_ACCENT_SUCCESS)
    }
}

GitPushReposGui_ImportFromProjects(*) {
    global g_GitPushReposImportGui
    if (IsObject(g_GitPushReposImportGui)) {
        try WinActivate("ahk_id " g_GitPushReposImportGui.Hwnd)
        catch {
        }
        return
    }

    existing := GitPushRepos_Load(true)
    projects := []
    try projects := ProjectData_Load(true)
    catch {
        projects := []
    }

    isWork := GitPushRepos_IsWorkEnv()
    candidates := []
    for p in projects {
        pp := p.HasProp("path") ? GitPushRepos_CleanPath(p.path) : ""
        wp := p.HasProp("workPath") ? GitPushRepos_CleanPath(p.workPath) : ""
        if (pp = "" && wp = "")
            continue
        if (GitPushRepos_FindDuplicateIndex(existing, pp, wp) > 0)
            continue
        activePath := isWork ? wp : pp
        gitState := (activePath = "")
            ? "Other env"
            : (!DirExist(activePath) ? "Missing" : (FileExist(activePath . "\.git") ? "Git repo" : "No .git"))
        candidates.Push({
            name: (p.HasProp("name") && Trim(p.name) != "") ? Trim(p.name) : GitPushReposGui_FolderBasename(pp != "" ? pp : wp),
            path: pp,
            workPath: wp,
            gitState: gitState
        })
    }

    if (candidates.Length = 0) {
        GitPushReposGui_Notify("ℹ No new projects available to import", 1800, BANNER_ACCENT_INFO)
        return
    }

    GitPushReposGui_DialogsBegin()
    addedCount := 0
    impGui := false
    try {
        impGui := Gui("+AlwaysOnTop +ToolWindow" . GitPushReposGui_GuiOwner(), "Import from Projects")
        g_GitPushReposImportGui := impGui
        impGui.SetFont("s10", "Segoe UI")
        impGui.Add("Text", "xm y10 w780",
            "Check the projects to add to the push list (only projects not already in the list are shown).")
        impLv := impGui.Add("ListView", "xm y+8 w780 h320 Checked Grid",
            ["Name", "Status", "Personal Path", "Work Path"])
        impLv.ModifyCol(1, 175)
        impLv.ModifyCol(2, 85)
        impLv.ModifyCol(3, 250)
        impLv.ModifyCol(4, 250)

        for c in candidates
            impLv.Add("", c.name, c.gitState, c.path, c.workPath)
        try impLv.Modify(1, "Select Focus Vis")
        catch {
        }

        addBtn := impGui.Add("Button", "xm y+10 w140 Default", "Add Selected")
        cancelBtn := impGui.Add("Button", "x+8 yp w100", "Cancel")

        onAdd(*) {
            chosen := []
            row := 0
            loop {
                row := impLv.GetNext(row, "C")
                if (!row)
                    break
                if (row >= 1 && row <= candidates.Length)
                    chosen.Push(candidates[row])
            }
            if (chosen.Length = 0) {
                focusedRow := impLv.GetNext(0, "F")
                if (focusedRow >= 1 && focusedRow <= candidates.Length)
                    chosen.Push(candidates[focusedRow])
            }
            if (chosen.Length = 0) {
                MsgBox("Check at least one project (or select a row) to import.", "Import from Projects",
                    "Icon! Owner" . impGui.Hwnd)
                return
            }

            list := GitPushRepos_Load(true)
            added := 0
            for c in chosen {
                if (GitPushRepos_FindDuplicateIndex(list, c.path, c.workPath) > 0)
                    continue
                list.Push({ name: c.name, path: c.path, workPath: c.workPath, enabled: true })
                added += 1
            }
            if (added > 0 && !GitPushRepos_Save(list)) {
                MsgBox("Failed to write assets\data\git_push_repos.ini.", "Import from Projects",
                    "IconX Owner" . impGui.Hwnd)
                return
            }
            addedCount := added
            impGui.Destroy()
        }

        onCancel(*) {
            impGui.Destroy()
        }

        addBtn.OnEvent("Click", onAdd)
        cancelBtn.OnEvent("Click", onCancel)
        impGui.OnEvent("Close", onCancel)
        impGui.OnEvent("Escape", onCancel)

        GitPushReposGui_CenterWindow(impGui, 804, 415)
        try impLv.Focus()
        catch {
        }
        try WinWaitClose("ahk_id " impGui.Hwnd)
        catch {
        }
    } finally {
        g_GitPushReposImportGui := false
        GitPushReposGui_DialogsEnd()
    }

    if (addedCount > 0) {
        GitPushReposGui_Refresh(GitPushRepos_Load(true).Length)
        GitPushReposGui_Notify("✅ Added " . addedCount . (addedCount = 1 ? " repo" : " repos"),
            1500, BANNER_ACCENT_SUCCESS)
    }
}

GitPushReposGui_Show(*) {
    global g_GitPushReposGui, g_GitPushReposLv, g_GitPushReposSummary
    global g_GitPushReposGuiActive, g_GitPushReposPrevEscape, g_OnEscapePressed

    if (GitPushReposGui_IsOpen()) {
        try WinActivate("ahk_id " g_GitPushReposGui.Hwnd)
        catch {
        }
        return
    }

    GitPushReposGui_Cleanup()
    g_GitPushReposGuiActive := true
    g_GitPushReposPrevEscape := IsSet(g_OnEscapePressed) ? g_OnEscapePressed : ""

    g_GitPushReposGui := Gui("+AlwaysOnTop +ToolWindow", "Push Repositories — #!+9 / #!+W [J] / Shutdown / Act")
    g_GitPushReposGui.SetFont("s10", "Segoe UI")

    g_GitPushReposSummary := g_GitPushReposGui.Add("Text", "xm y12 w916", "Loading…")
    g_GitPushReposGui.Add("Text", "xm y34 w916 c666666",
        "[A]/Ins Add   [I] From Projects   [E]/F2 Edit   [Space] Toggle   [D]/Del Delete   [U]/[J] Move   [P] Push now   [R] Refresh   Esc Close")

    g_GitPushReposLv := g_GitPushReposGui.Add("ListView", "xm y58 w916 h396 Grid -Multi",
        ["#", "On", "Name", "Status", "Personal Path", "Work Path"])
    g_GitPushReposLv.ModifyCol(1, 36)
    g_GitPushReposLv.ModifyCol(2, 42)
    g_GitPushReposLv.ModifyCol(3, 155)
    g_GitPushReposLv.ModifyCol(4, 118)
    g_GitPushReposLv.ModifyCol(5, 275)
    g_GitPushReposLv.ModifyCol(6, 275)
    g_GitPushReposLv.OnEvent("DoubleClick", GitPushReposGui_OnDoubleClick)

    g_GitPushReposGui.Add("Button", "xm y466 w82", "Add [A]").OnEvent("Click", GitPushReposGui_OnAdd)
    g_GitPushReposGui.Add("Button", "x+6 yp w122", "From Projects [I]").OnEvent("Click", GitPushReposGui_ImportFromProjects)
    g_GitPushReposGui.Add("Button", "x+6 yp w78", "Edit [E]").OnEvent("Click", GitPushReposGui_OnEdit)
    g_GitPushReposGui.Add("Button", "x+6 yp w112", "Toggle [Space]").OnEvent("Click", GitPushReposGui_OnToggle)
    g_GitPushReposGui.Add("Button", "x+6 yp w70", "Up [U]").OnEvent("Click", GitPushReposGui_OnMoveUp)
    g_GitPushReposGui.Add("Button", "x+6 yp w84", "Down [J]").OnEvent("Click", GitPushReposGui_OnMoveDown)
    g_GitPushReposGui.Add("Button", "x+6 yp w96", "Delete [Del]").OnEvent("Click", GitPushReposGui_OnDelete)
    g_GitPushReposGui.Add("Button", "x+6 yp w106", "Push Now [P]").OnEvent("Click", GitPushReposGui_OnPushNow)
    g_GitPushReposGui.Add("Button", "x+6 yp w74", "Close").OnEvent("Click", GitPushReposGui_Cleanup)

    g_GitPushReposGui.OnEvent("Close", GitPushReposGui_Cleanup)
    g_GitPushReposGui.OnEvent("Escape", GitPushReposGui_Cleanup)

    g_OnEscapePressed := GitPushReposGui_OnEscape
    GitPushReposGui_Refresh(1)
    GitPushReposGui_BindHotkeys()
    GitPushReposGui_CenterWindow(g_GitPushReposGui, 940, 512)
    try g_GitPushReposLv.Focus()
    catch {
    }
}
