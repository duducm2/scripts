; =============================================================================
; Utils module: grocery_import.ahk
; GROCERY_PACK Desktop import via Python CLI + Palace-style confirm
; Entry: Import Management [G] (#!+X / Utility [J])
; =============================================================================

Grocery_ImportPackScript() {
    return Task_PythonDir() . "\grocery_pack_import.py"
}

Grocery_ImportAiFixPath() {
    return A_Desktop . "\GROCERY_AI_FIX.txt"
}

; Palace-style confirm: label ListView + Import / Cancel.
; Ctrl+click an [ITEM] or [BRAND] row to exclude it from the import.
Grocery_ImportConfirmPreview(title, labels, &excludeCsv) {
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
    g.Add("Text", "w720", "Ctrl+click a row to exclude it. Ctrl+click again to put it back.")
    lv := g.Add("ListView", "w720 h400 Grid", ["Row"])
    rowToIndex := Map()
    excluded := Map()
    originals := Map()
    itemN := 0
    rowN := 0
    for lab in labels {
        rowN += 1
        lv.Add("", lab)
        originals[rowN] := lab
        if (SubStr(lab, 1, 6) = "[ITEM]" || SubStr(lab, 1, 7) = "[BRAND]") {
            rowToIndex[rowN] := itemN
            itemN += 1
        }
    }
    lv.ModifyCol(1, "AutoHdr")
    lv.OnEvent("Click", (ctrl, row, *) => Grocery_ImportToggleExclude(ctrl, row, rowToIndex, excluded, originals))
    ok := false
    g.Add("Button", "y+8 w120 Default", "Import").OnEvent("Click", (*) => (
        chosen.csv := Grocery_ImportExcludedCsv(rowToIndex, excluded),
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

Grocery_ImportToggleExclude(lv, row, rowToIndex, excluded, originals) {
    if (!GetKeyState("Ctrl") || row < 1 || !rowToIndex.Has(row))
        return
    if (excluded.Has(row)) {
        excluded.Delete(row)
        lv.Modify(row, "", originals[row])
        return
    }
    excluded[row] := true
    lv.Modify(row, "", "EXCLUDED " . originals[row])
}

Grocery_ImportExcludedCsv(rowToIndex, excluded) {
    out := ""
    for row, idx in rowToIndex {
        if (!excluded.Has(row))
            continue
        out .= (out = "" ? "" : ",") . idx
    }
    return out
}

Grocery_WriteAiFix(errorMsg, extraNotes := "", fixDir := "") {
    errorMsg := Trim(errorMsg)
    if (errorMsg = "")
        errorMsg := "GROCERY_PACK rejected"
    body := "The Desktop Groceries importer rejected my last GROCERY_PACK.txt. Fix and re-deliver.`r`n`r`n"
        . "IMPORT ERROR`r`n"
        . errorMsg . "`r`n`r`n"
    if (Trim(extraNotes) != "")
        body .= "EXTRA NOTES`r`n" . Trim(extraNotes) . "`r`n`r`n"
    body .= "WHAT YOU MUST DO`r`n"
        . "- Read the IMPORT ERROR above and reframe as one complete, valid GROCERY_PACK.`r`n"
        . "- store must be mercado_livre or grocery_store.`r`n"
        . "- recurrence must be weekly | biweekly | monthly | bimonthly | quarterly | biannual | yearly.`r`n"
        . "- price must be a decimal number (e.g. 47.90) or empty.`r`n"
        . "- Prefer download chip; else one marked fence. Never claim a disk save.`r`n`r`n"
        . "DELIVERY RULES (mandatory)`r`n"
        . "- Deliver one complete GROCERY_PACK.txt.`r`n"
        . "- Include ===PREVIEW=== and FILE sections for GROCERY_ITEMS.csv / GROCERY_BRANDS.csv.`r`n"
    path := (fixDir != "") ? (fixDir . "\GROCERY_AI_FIX.txt") : Grocery_ImportAiFixPath()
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

Grocery_ImportFailAi(errorMsg := "", fixDir := "") {
    path := (fixDir != "") ? (fixDir . "\GROCERY_AI_FIX.txt") : Grocery_ImportAiFixPath()
    if (!FileExist(path) && errorMsg != "")
        path := Grocery_WriteAiFix(errorMsg, "", fixDir)
    if (path != "" && FileExist(path))
        return ImportMgmt_OnAiFixReady(path, "GROCERY_AI_FIX.txt")
    ImportMgmt_PlayOutcomeChime(false)
    if (errorMsg != "")
        Task_Notify(errorMsg, 5000, BANNER_ACCENT_ERROR)
    try ImportMgmt_CloseIfOpen()
    catch {
    }
    return false
}

; Import Management [G]: preview -> confirm -> commit (no browser).
Grocery_ImportPackFromDesktop(path := "", *) {
    Task_EnsureData()
    isTemp := (path != "" && InStr(path, A_Temp) = 1)
    fixDir := isTemp ? A_Temp : ""
    pyCmd := Task_FindPythonCmd()
    if (pyCmd = "") {
        ImportMgmt_PlayOutcomeChime(false)
        Task_Notify("Python not found for Grocery import", 2500, BANNER_ACCENT_ERROR)
        return false
    }
    script := Grocery_ImportPackScript()
    if (!FileExist(script)) {
        ImportMgmt_PlayOutcomeChime(false)
        Task_Notify("grocery_pack_import.py not found", 2200, BANNER_ACCENT_ERROR)
        return false
    }
    dataDir := Task_DataDir()
    stamp := A_TickCount
    jsonOut := A_Temp . "\grocery_import_preview_" . stamp . ".json"
    labelsOut := A_Temp . "\grocery_import_labels_" . stamp . ".txt"
    fixPath := (fixDir != "") ? (fixDir . "\GROCERY_AI_FIX.txt") : Grocery_ImportAiFixPath()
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
    try StandardLoadingBar_Show("⏳ Previewing GROCERY_PACK…", BANNER_ACCENT_INTERMEDIATE, { passive: true })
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
        Task_Notify("Grocery preview runner failed (exit " . exitPrev . ")", 3200, BANNER_ACCENT_ERROR)
        try ImportMgmt_CloseIfOpen()
        catch {
        }
        return false
    }
    if (exitPrev != 0) {
        Grocery_ImportFailAi("GROCERY_PACK preview failed", fixDir)
        return false
    }

    labels := Task_ImportReadLabels(labelsOut)
    if (!labels.Length)
        labels.Push("(No preview rows — pack may be empty)")
    excludeCsv := ""
    if (!Grocery_ImportConfirmPreview("Import GROCERY_PACK?", labels, &excludeCsv))
        return false

    try FileDelete(fixPath)
    catch {
    }
    cmdCommit := pyCmd . ' "' . script . '" --data-dir "' . dataDir
        . '" commit --pack-json "' . jsonOut . '"'
    if (excludeCsv != "")
        cmdCommit .= ' --exclude "' . excludeCsv . '"'
    try StandardLoadingBar_Show("⏳ Importing GROCERY_PACK…", BANNER_ACCENT_INTERMEDIATE, { passive: true })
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

    commitResultPath := RegExReplace(jsonOut, "i)\.json$", ".commit.json")
    if (exitCommit = 0) {
        Task_Notify(Grocery_ImportSuccessMessage(commitResultPath), 3200, BANNER_ACCENT_SUCCESS)
        ImportMgmt_OnImportSuccess()
        return true
    }
    if (exitCommit = 2) {
        Task_Notify(
            Grocery_ImportSuccessMessage(commitResultPath, true),
            3600,
            BANNER_ACCENT_INTERMEDIATE
        )
        if (FileExist(fixPath))
            ImportMgmt_OnAiFixReady(fixPath, "GROCERY_AI_FIX.txt")
        else
            ImportMgmt_OnImportSuccess()
        return true
    }
    if (!FileExist(commitResultPath) && !FileExist(fixPath)) {
        ImportMgmt_PlayOutcomeChime(false)
        Task_Notify("Grocery commit runner failed (exit " . exitCommit . ")", 3200, BANNER_ACCENT_ERROR)
        try ImportMgmt_CloseIfOpen()
        catch {
        }
        return false
    }
    Grocery_ImportFailAi("GROCERY_PACK commit failed", fixDir)
    return false
}

Grocery_ImportSuccessMessage(commitJsonPath, withErrors := false) {
    prefix := withErrors ? "Groceries imported with errors" : "GROCERY_PACK imported"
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
    addI := 0, addB := 0, updI := 0, updB := 0
    if RegExMatch(text, '"added"\s*:\s*\{\s*"items"\s*:\s*(\d+)\s*,\s*"brands"\s*:\s*(\d+)', &m) {
        addI := Integer(m[1])
        addB := Integer(m[2])
    }
    if RegExMatch(text, '"updated"\s*:\s*\{\s*"items"\s*:\s*(\d+)\s*,\s*"brands"\s*:\s*(\d+)', &m) {
        updI := Integer(m[1])
        updB := Integer(m[2])
    }
    msg := prefix . ": +" . addI . " item(s), +" . addB . " brand(s)"
    if (updI || updB)
        msg .= ", ~" . updI . "/" . updB . " updated"
    if (withErrors)
        msg .= " — see AI fix"
    return msg
}
