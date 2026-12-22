; =============================================================================
; Utils module: task_import.ahk
; TASK_PACK Desktop import via Python CLI + Palace-style confirm
; Entry: Import Management [T] (#!+X / Utility [J])
; =============================================================================

Task_ImportPackScript() {
    return Task_PythonDir() . "\task_pack_import.py"
}

Task_ImportAiFixPath() {
    return A_Desktop . "\TASK_AI_FIX.txt"
}

; Palace-style confirm: label ListView + Import / Cancel.
; Ctrl+click a [TASK] row to exclude it (and its info points) from the import.
Task_ImportConfirmPreview(title, labels, &excludeCsv) {
    global g_ImportMgmtGui
    excludeCsv := ""
    chosen := { csv: "" }
    owner := ""
    try {
        if (IsObject(g_ImportMgmtGui))
            owner := " +Owner" . g_ImportMgmtGui.Hwnd
    } catch {
        owner := ""
    }
    try {
        if (IsObject(g_ImportMgmtGui))
            g_ImportMgmtGui.Opt("-AlwaysOnTop")
    } catch {
    }
    g := Gui("+AlwaysOnTop +ToolWindow" . owner, title)
    g.SetFont("s10", "Segoe UI")
    g.Add("Text", "w720", "Ctrl+click a task to exclude it and its info points. Ctrl+click again to put it back.")
    lv := g.Add("ListView", "w720 h400 Grid", ["Row"])
    taskRowToIndex := Map()
    excluded := Map()
    originals := Map()
    taskN := 0
    rowN := 0
    for lab in labels {
        rowN += 1
        lv.Add("", lab)
        originals[rowN] := lab
        if (SubStr(lab, 1, 6) = "[TASK]") {
            taskRowToIndex[rowN] := taskN
            taskN += 1
        }
    }
    lv.ModifyCol(1, "AutoHdr")
    lv.OnEvent("Click", (ctrl, row, *) => Task_ImportToggleTaskExclude(ctrl, row, taskRowToIndex, excluded, originals))
    ok := false
    g.Add("Button", "y+8 w120 Default", "Import").OnEvent("Click", (*) => (
        chosen.csv := Task_ImportExcludedCsv(taskRowToIndex, excluded),
        ok := true,
        g.Destroy()
    ))
    g.Add("Button", "x+8 w100", "Cancel").OnEvent("Click", (*) => g.Destroy())
    g.OnEvent("Escape", (*) => g.Destroy())
    g.Show()
    try WinWaitClose("ahk_id " g.Hwnd)
    catch {
    }
    try {
        if (IsObject(g_ImportMgmtGui))
            g_ImportMgmtGui.Opt("+AlwaysOnTop")
    } catch {
    }
    if (ok)
        excludeCsv := chosen.csv
    return ok
}

Task_ImportToggleTaskExclude(lv, row, taskRowToIndex, excluded, originals) {
    if (!GetKeyState("Ctrl") || row < 1 || !taskRowToIndex.Has(row))
        return
    if (excluded.Has(row)) {
        excluded.Delete(row)
        lv.Modify(row, "", originals[row])
        return
    }
    excluded[row] := true
    lv.Modify(row, "", "EXCLUDED " . originals[row])
}

Task_ImportExcludedCsv(taskRowToIndex, excluded) {
    out := ""
    for row, idx in taskRowToIndex {
        if (!excluded.Has(row))
            continue
        out .= (out = "" ? "" : ",") . idx
    }
    return out
}

Task_ImportReadLabels(path) {
    labels := []
    if (path = "" || !FileExist(path))
        return labels
    text := ""
    try {
        f := FileOpen(path, "r", "UTF-8")
        if (f) {
            text := f.Read()
            f.Close()
            if (SubStr(text, 1, 1) = Chr(0xFEFF))
                text := SubStr(text, 2)
        }
    } catch {
        return labels
    }
    text := StrReplace(text, "`r`n", "`n")
    text := StrReplace(text, "`r", "`n")
    for line in StrSplit(text, "`n") {
        if (Trim(line) != "")
            labels.Push(line)
    }
    return labels
}

Task_WriteAiFix(errorMsg, extraNotes := "", fixDir := "") {
    errorMsg := Trim(errorMsg)
    if (errorMsg = "")
        errorMsg := "TASK_PACK rejected"
    body := "The Desktop Tasks importer rejected my last TASK_PACK.txt. Fix and re-deliver.`r`n`r`n"
        . "IMPORT ERROR`r`n"
        . errorMsg . "`r`n`r`n"
    if (Trim(extraNotes) != "")
        body .= "EXTRA NOTES`r`n" . Trim(extraNotes) . "`r`n`r`n"
    body .= "WHAT YOU MUST DO`r`n"
        . "- Read the IMPORT ERROR above and reframe as one complete, valid TASK_PACK.`r`n"
        . "- Prefer download chip; else one marked fence. Never claim a disk save.`r`n`r`n"
        . "DELIVERY RULES (mandatory)`r`n"
        . "- Deliver one complete TASK_PACK.txt.`r`n"
        . "- Include ===PREVIEW=== and FILE sections for TASK_PROJECTS / TASK_TASKS / TASK_INFO (and optional TASK_HABIT_CATEGORIES).`r`n"
    path := (fixDir != "") ? (fixDir . "\TASK_AI_FIX.txt") : Task_ImportAiFixPath()
    try {
        f := FileOpen(path, "w", "UTF-8")
        if (f) {
            f.Write(body)
            f.Close()
            return path
        }
    } catch {
    }
    return ""
}

Task_ImportFailAi(errorMsg := "", fixDir := "") {
    path := (fixDir != "") ? (fixDir . "\TASK_AI_FIX.txt") : Task_ImportAiFixPath()
    if (!FileExist(path) && errorMsg != "")
        path := Task_WriteAiFix(errorMsg, "", fixDir)
    if (path != "" && FileExist(path))
        return ImportMgmt_OnAiFixReady(path, "TASK_AI_FIX.txt")
    ImportMgmt_PlayOutcomeChime(false)
    if (errorMsg != "")
        Task_Notify(errorMsg, 5000, BANNER_ACCENT_ERROR)
    try ImportMgmt_CloseIfOpen()
    catch {
    }
    return false
}

; Import Management [T]: preview → confirm → commit (no browser).
Task_ImportPackFromDesktop(path := "", *) {
    Task_EnsureData()
    isTemp := (path != "" && InStr(path, A_Temp) = 1)
    fixDir := isTemp ? A_Temp : ""
    pyCmd := Task_FindPythonCmd()
    if (pyCmd = "") {
        ImportMgmt_PlayOutcomeChime(false)
        Task_Notify("Python not found for Task import", 2500, BANNER_ACCENT_ERROR)
        return false
    }
    script := Task_ImportPackScript()
    if (!FileExist(script)) {
        ImportMgmt_PlayOutcomeChime(false)
        Task_Notify("task_pack_import.py not found", 2200, BANNER_ACCENT_ERROR)
        return false
    }
    dataDir := Task_DataDir()
    stamp := A_TickCount
    jsonOut := A_Temp . "\task_import_preview_" . stamp . ".json"
    labelsOut := A_Temp . "\task_import_labels_" . stamp . ".txt"
    fixPath := (fixDir != "") ? (fixDir . "\TASK_AI_FIX.txt") : Task_ImportAiFixPath()
    try FileDelete(jsonOut)
    catch {
    }
    try FileDelete(labelsOut)
    catch {
    }
    try FileDelete(fixPath)
    catch {
    }

    cmdPrev := pyCmd . ' "' . script . '" --data-dir "' . dataDir
        . '" preview --json-out "' . jsonOut . '" --labels-out "' . labelsOut . '"'
    if (path != "")
        cmdPrev .= ' --pack "' . path . '"'
    if (fixDir != "")
        cmdPrev .= ' --fix-dir "' . fixDir . '"'
    try StandardLoadingBar_Show("⏳ Previewing TASK_PACK…", BANNER_ACCENT_INTERMEDIATE, { passive: true })
    catch {
    }
    exitPrev := 1
    try exitPrev := RunWait(cmdPrev, Task_PythonDir(), "Hide")
    catch as e {
        try StandardLoadingBar_Hide(0)
        catch {
        }
        ImportMgmt_PlayOutcomeChime(false)
        Task_Notify("Preview failed: " . e.Message, 2800, BANNER_ACCENT_ERROR)
        return false
    }
    try StandardLoadingBar_Hide(200)
    catch {
    }

    if (!FileExist(jsonOut)) {
        ImportMgmt_PlayOutcomeChime(false)
        Task_Notify("Task preview runner failed (exit " . exitPrev . ")", 3200, BANNER_ACCENT_ERROR)
        try ImportMgmt_CloseIfOpen()
        catch {
        }
        return false
    }
    if (exitPrev != 0) {
        Task_ImportFailAi("TASK_PACK preview failed", fixDir)
        return false
    }

    labels := Task_ImportReadLabels(labelsOut)
    if (!labels.Length)
        labels.Push("(No preview rows — pack may be empty)")
    title := "Import TASK_PACK?"
    excludeCsv := ""
    if (!Task_ImportConfirmPreview(title, labels, &excludeCsv))
        return false

    try FileDelete(fixPath)
    catch {
    }
    cmdCommit := pyCmd . ' "' . script . '" --data-dir "' . dataDir
        . '" commit --pack-json "' . jsonOut . '"'
    if (excludeCsv != "")
        cmdCommit .= ' --exclude "' . excludeCsv . '"'
    try StandardLoadingBar_Show("⏳ Importing TASK_PACK…", BANNER_ACCENT_INTERMEDIATE, { passive: true })
    catch {
    }
    exitCommit := 1
    try exitCommit := RunWait(cmdCommit, Task_PythonDir(), "Hide")
    catch as e {
        try StandardLoadingBar_Hide(0)
        catch {
        }
        ImportMgmt_PlayOutcomeChime(false)
        Task_Notify("Commit failed: " . e.Message, 2800, BANNER_ACCENT_ERROR)
        return false
    }
    try StandardLoadingBar_Hide(200)
    catch {
    }

    ; 0 = full success; 2 = success with partial row errors (fix file written)
    ; preview writes foo.json; commit writes foo.commit.json next to it
    commitResultPath := RegExReplace(jsonOut, "i)\.json$", ".commit.json")
    if (exitCommit = 0) {
        Task_Notify(Task_ImportSuccessMessage(commitResultPath), 3200, BANNER_ACCENT_SUCCESS)
        ImportMgmt_OnImportSuccess()
        return true
    }
    if (exitCommit = 2) {
        Task_Notify(
            Task_ImportSuccessMessage(commitResultPath, true),
            3600,
            BANNER_ACCENT_INTERMEDIATE
        )
        if (FileExist(fixPath))
            ImportMgmt_OnAiFixReady(fixPath, "TASK_AI_FIX.txt")
        else
            ImportMgmt_OnImportSuccess()
        return true
    }
    if (!FileExist(commitResultPath) && !FileExist(fixPath)) {
        ImportMgmt_PlayOutcomeChime(false)
        Task_Notify("Task commit runner failed (exit " . exitCommit . ")", 3200, BANNER_ACCENT_ERROR)
        try ImportMgmt_CloseIfOpen()
        catch {
        }
        return false
    }
    Task_ImportFailAi("TASK_PACK commit failed", fixDir)
    return false
}

; Build toast from commit JSON: counts + where to look (e.g. Habits → Dog).
Task_ImportSuccessMessage(commitJsonPath, withErrors := false) {
    prefix := withErrors ? "Imported with row errors" : "TASK_PACK imported"
    if (commitJsonPath = "" || !FileExist(commitJsonPath))
        return withErrors ? prefix . " — see AI fix" : prefix
    text := ""
    try {
        f := FileOpen(commitJsonPath, "r", "UTF-8")
        if (f) {
            text := f.Read()
            f.Close()
        }
    } catch {
        text := ""
    }
    if (text = "")
        return withErrors ? prefix . " — see AI fix" : prefix
    addedTasks := 0
    addedProj := 0
    addedInfo := 0
    addedHcats := 0
    hintFilt := ""
    hintProj := ""
    if RegExMatch(text, '"tasks"\s*:\s*(\d+)', &m)
        addedTasks := Integer(m[1])
    if RegExMatch(text, '"projects"\s*:\s*(\d+)', &m)
        addedProj := Integer(m[1])
    if RegExMatch(text, '"info"\s*:\s*(\d+)', &m)
        addedInfo := Integer(m[1])
    if RegExMatch(text, '"habit_categories"\s*:\s*(\d+)', &m)
        addedHcats := Integer(m[1])
    if RegExMatch(text, '"hint"\s*:\s*\{[^}]*"filter"\s*:\s*"([^"]*)"', &m)
        hintFilt := m[1]
    if RegExMatch(text, '"hint"\s*:\s*\{[^}]*"project"\s*:\s*"([^"]*)"', &m)
        hintProj := m[1]
    counts := ""
    if (addedTasks || addedProj || addedInfo || addedHcats) {
        parts := []
        if (addedTasks)
            parts.Push(addedTasks . " task(s)")
        if (addedProj)
            parts.Push(addedProj . " project(s)")
        if (addedInfo)
            parts.Push(addedInfo . " info")
        if (addedHcats)
            parts.Push(addedHcats . " habit cat(s)")
        for i, part in parts
            counts .= (i > 1 ? ", " : "") . part
    }
    where := ""
    if (hintFilt != "" || hintProj != "") {
        filtLabel := ""
        if (hintFilt = "habits")
            filtLabel := "Habits"
        else if (hintFilt = "personal")
            filtLabel := "Personal"
        else if (hintFilt = "work")
            filtLabel := "Work"
        else if (hintFilt != "")
            filtLabel := hintFilt
        if (filtLabel != "" && hintProj != "")
            where := filtLabel . " → " . hintProj
        else if (filtLabel != "")
            where := filtLabel
        else
            where := hintProj
    }
    msg := prefix
    if (counts != "")
        msg .= ": " . counts
    if (where != "")
        msg .= " · look in " . where
    if (withErrors)
        msg .= " — see AI fix"
    return msg
}
