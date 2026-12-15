; =============================================================================
; Utils module: collectible_import.ahk
; Desktop COLLECTIBLE_PACK.txt → held on the avatar until Save writes mnemonics/data/repl/collectibles.json
; AI fix: Desktop COLLECTIBLE_AI_FIX.txt
; =============================================================================

Collectible_DesktopPackPath() {
    path := Palace_DesktopNewestCsvOrTxt("COLLECTIBLE_PACK")
    if (path != "")
        return PackImport_NormalizeDesktopSource(path, "COLLECTIBLE_PACK.txt")
    newest := ""
    newestTime := 0
    dirs := []
    try dirs := ClipAngelExport_DesktopSearchDirs()
    catch {
        dirs := []
    }
    if (!dirs.Length && DirExist(A_Desktop))
        dirs := [A_Desktop]
    for dir in dirs {
        loop files dir . "\gemini-code*.txt", "F" {
            text := Palace_ReadUtf8(A_LoopFileFullPath)
            if (!InStr(text, "FILE: COLLECTIBLE", false))
                continue
            ts := Number(A_LoopFileTimeModified)
            if (ts > newestTime) {
                newestTime := ts
                newest := A_LoopFileFullPath
            }
        }
    }
    if (newest = "")
        return ""
    return PackImport_NormalizeDesktopSource(newest, "COLLECTIBLE_PACK.txt")
}

Collectible_JsonField(text, key) {
    q := Chr(34)
    pattern := q . key . q . "\s*:\s*" . q . "([^" . q . "]*)" . q
    if (!RegExMatch(text, pattern, &m))
        return ""
    return m[1]
}

Collectible_WriteAiFix(errorMsg, extraNotes := "", fixDir := "") {
    errorMsg := Trim(errorMsg)
    if (errorMsg = "")
        return ""
    body := "The Desktop collectible importer rejected my last COLLECTIBLE_PACK. Fix and re-deliver.`r`n`r`n"
        . "IMPORT ERROR`r`n"
        . errorMsg . "`r`n`r`n"
    if (Trim(extraNotes) != "")
        body .= "EXTRA NOTES`r`n" . Trim(extraNotes) . "`r`n`r`n"
    body .= "WHAT YOU MUST DO`r`n"
        . "- Re-emit one COLLECTIBLE_PACK.txt whose only data is ===FILE: COLLECTIBLE.json=== … ===END_FILE===.`r`n"
        . "- Also deliver the trophy picture as its own file. Do not put a filename in the JSON.`r`n"
        . "- The JSON object needs palace_id (unchanged), slot, name, blurb, anim, and anchor.`r`n"
        . "- slot must be trophy. anchor must be pedestal.`r`n"
        . "- anim: bob, sway, flicker, orbit, float.`r`n"
        .
        "- The picture is one whole object on a transparent background, or on flat RGB 255,255,255 if you cannot make it transparent.`r`n"
        .
        "- Openings the hall should show through are that same pure white, even inside the object. I delete every pure-white pixel (red, green, and blue all 250 or higher and almost the same), and a pale gray rim stuck to an opening. A part of the trophy is never pure white; a white-looking part is off-white, such as 245,242,230. Do not outline the trophy in light gray.`r`n"
        . "- Show every edge, including the bottom. The frame must not slice any part off.`r`n"
        . "- No floor, shadow, glow, or pedestal in the picture. Leave empty background under the object.`r`n"
        .
        "- The named look decides the form. Do not default to a cup. Do not make the whole object white, off-white, or pale gray.`r`n"
        . "- Do not send an svg.`r`n"
        . "- If the error is JSON, remove trailing commas and markdown outside the FILE markers.`r`n`r`n"
        . "DELIVERY RULES (mandatory)`r`n"
        . "- Deliver one complete COLLECTIBLE_PACK.txt (download chip preferred; else one marked code fence).`r`n"
        . "- Never claim you saved to Desktop / disk. I save the file myself.`r`n"
        . "- Re-deliver using the exact canonical filename (COLLECTIBLE_PACK.txt).`r`n"
        . "- Never add updated, corrected, v2, or similar suffixes to the filename.`r`n`r`n"
        . "After you fix it, I will save COLLECTIBLE_PACK.txt to Desktop and run Import Management [C] again.`r`n"
    dir := (fixDir != "") ? fixDir : A_Desktop
    path := dir . "\COLLECTIBLE_AI_FIX.txt"
    try {
        Palace_WriteUtf8(path, body)
        return path
    } catch {
        return ""
    }
}

Collectible_Fail(errorMsg, extraNotes := "", fixDir := "") {
    path := Collectible_WriteAiFix(errorMsg, extraNotes, fixDir)
    if (path != "") {
        ImportMgmt_OnAiFixReady(path, "COLLECTIBLE_AI_FIX.txt")
        return true
    }
    ImportMgmt_PlayOutcomeChime(false)
    Palace_Notify(errorMsg, 5000, BANNER_ACCENT_ERROR)
    try ImportMgmt_CloseIfOpen()
    catch {
    }
    return true
}

; Import Management [C] and the Desktop watcher.
Collectible_ImportFromDesktop(path := "", *) {
    Palace_EnsureData()
    isTemp := (path != "" && InStr(path, A_Temp) = 1)
    fixDir := isTemp ? A_Temp : ""
    if (path = "")
        path := Collectible_DesktopPackPath()
    if (path = "" || !FileExist(path)) {
        ImportMgmt_PlayOutcomeChime(false)
        Palace_Notify("No COLLECTIBLE_PACK.txt on Desktop", 2800, BANNER_ACCENT_ERROR)
        Palace_ReturnAfterImport(true)
        return false
    }
    py := Palace_PythonDir() . "\collectibles.py"
    pyCmd := Palace_FindPythonCmd()
    if (!FileExist(py) || pyCmd = "") {
        Collectible_Fail("Collectible importer is missing (collectibles.py).", "", fixDir)
        Palace_ReturnAfterImport(true)
        return false
    }
    outPath := A_Temp . "\collectible_import_result.json"
    hubClosed := ImportMgmt_CloseIfOpen()
    Palace_Notify("Trophy pack is in. Removing the background, then placing it in the hall.", 12000, BANNER_ACCENT_INFO
    )
    cmd := pyCmd . ' "' . py . '" import-desktop --data-dir "' . Palace_DataDir()
    . '" --pack "' . path . '" --desktop "' . A_Desktop . '" > "' . outPath . '" 2>&1'
    try RunWait(A_ComSpec . ' /c "' . cmd . '"', Palace_PythonDir(), "Hide")
    catch as e {
        Collectible_Fail("Could not run the collectible importer: " . e.Message, "", fixDir)
        Palace_ReturnAfterImport(hubClosed)
        return false
    }
    out := Palace_ReadUtf8(outPath)
    if (!InStr(out, '"ok": true') && !InStr(out, '"ok":true')) {
        err := Collectible_JsonField(out, "error")
        if (err = "")
            err := Trim(out) != "" ? Trim(out) : "COLLECTIBLE_PACK could not be imported."
        Collectible_Fail(err, "", fixDir)
        Palace_ReturnAfterImport(hubClosed)
        return false
    }
    name := Collectible_JsonField(out, "name")
    slot := Collectible_JsonField(out, "slot")
    Palace_ArchiveImported(path)
    imagePath := StrReplace(Collectible_JsonField(out, "source_image"), "\\", "\")
    if (imagePath != "" && FileExist(imagePath))
        Palace_ArchiveImported(imagePath)
    label := name != "" ? name : "Relic"
    if (slot != "")
        label .= " (" . slot . ")"
    ImportMgmt_PlayOutcomeChime(true)
    Palace_Notify(label . " is in the trophy hall.", 3200, BANNER_ACCENT_SUCCESS)
    Palace_AfterDataWriteRefreshUi()
    Palace_ReturnAfterImport(hubClosed)
    return true
}

; Leftover queue. Find relic now uses the same companion send as Ask.
; This still delivers a file that was written before that change.
Collectible_SendPendingPrompt() {
    path := Palace_DataDir() . "\collectible_prompt_pending.txt"
    if (!FileExist(path))
        return false
    text := Trim(Palace_ReadUtf8(path))
    try FileDelete(path)
    catch {
    }
    if (text = "")
        return false
    global g_lastExpansion
    g_lastExpansion := 0
    label := "the AI companion"
    try label := GetGlobalAIProviderLabel()
    catch {
    }
    try {
        UtilitySelector_PastePromptToGemini(text, false, false, true, "", "", "send")
    } catch {
        Palace_Notify("Could not send the relic prompt to " . label . " — it is on the clipboard", 4000,
            BANNER_ACCENT_ERROR)
    }
    return true
}
