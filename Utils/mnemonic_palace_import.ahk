; =============================================================================
; Utils module: mnemonic_palace_import.ahk
; Import AI-generated PALACE_PACK / PALACE_*.txt|.csv from Desktop + quick image attach
; Agent docs: docs/prompt-data-output-and-finance-packs.md
; =============================================================================

Palace_DesktopNewest(pattern) {
    newest := ""
    newestTime := 0
    loop files A_Desktop . "\" . pattern, "F" {
        ts := Number(A_LoopFileTimeModified)
        if (ts > newestTime) {
            newestTime := ts
            newest := A_LoopFileFullPath
        }
    }
    return newest
}

Palace_DesktopNewestCsvOrTxt(baseName) {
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
        for ext in ["csv", "txt"] {
            loop files dir . "\" . baseName . "*." . ext, "F" {
                ts := Number(A_LoopFileTimeModified)
                if (ts > newestTime) {
                    newestTime := ts
                    newest := A_LoopFileFullPath
                }
            }
        }
    }
    return newest
}

Palace_ResolveDesktopDir() {
    desktop := ""
    try desktop := GetDesktopToRecyclePath()
    catch
        desktop := A_Desktop
    if (!desktop || !DirExist(desktop))
        desktop := A_Desktop
    return RTrim(desktop, "\")
}

Palace_DesktopNewestImage() {
    newest := ""
    newestTime := 0
    desktop := Palace_ResolveDesktopDir()
    ; Prefer palace Maps captures (Shift+P) over other Desktop images.
    for pat in ["PALACE_QUICK_IMAGE*.png", "PALACE_QUICK_IMAGE*.jpg", "PALACE_QUICK_IMAGE*.jpeg"] {
        loop files desktop . "\" . pat, "F" {
            ts := Number(A_LoopFileTimeModified)
            if (ts > newestTime) {
                newestTime := ts
                newest := A_LoopFileFullPath
            }
        }
    }
    if (newest != "")
        return newest
    for pat in ["*.png", "*.jpg", "*.jpeg"] {
        loop files desktop . "\" . pat, "F" {
            ts := Number(A_LoopFileTimeModified)
            if (ts > newestTime) {
                newestTime := ts
                newest := A_LoopFileFullPath
            }
        }
    }
    return newest
}

; Canonical Desktop name for Import Management [Q] (Palace quick image).
; First capture: PALACE_QUICK_IMAGE.png; further captures while earlier files remain: _02, _03, …
Palace_DesktopNextQuickImagePath() {
    desktop := Palace_ResolveDesktopDir()
    base := "PALACE_QUICK_IMAGE"
    maxSlot := 0
    if FileExist(desktop "\" base ".png")
        maxSlot := 1
    loop files desktop "\" base "_*.png", "F" {
        if RegExMatch(A_LoopFileName, "^PALACE_QUICK_IMAGE_(\d+)\.png$", &m)
            maxSlot := Max(maxSlot, Integer(m[1]))
    }
    next := maxSlot + 1
    if (next = 1)
        return desktop "\" base ".png"
    suffix := (next < 10) ? "_0" . next : "_" . next
    return desktop "\" base suffix ".png"
}

Palace_ArchiveImported(path) {
    if (path = "" || InStr(path, A_Temp) = 1 || !FileExist(path))
        return
    destDir := Palace_DataDir() . "\imported"
    if (!DirExist(destDir))
        DirCreate(destDir)
    SplitPath(path, &name)
    dest := destDir . "\" . FormatTime(, "yyyyMMdd-HHmmss") . "_" . name
    try FileMove(path, dest, 1)
    catch {
        try FileCopy(path, dest, 1)
        catch {
        }
    }
}

; Tell the Python web server to drop its CSV cache. Call after AHK writes CSVs so the
; SPA cannot overwrite fresh data with a stale cached tree.
Palace_InvalidateServerCache(port := 8767) {
    try {
        whr := ComObject("WinHttp.WinHttpRequest.5.1")
        whr.Open("POST", "http://127.0.0.1:" . port . "/api/reload", false)
        whr.SetTimeouts(300, 300, 800, 800)
        whr.Send("{}")
        return (whr.Status = 200)
    } catch {
        return false
    }
}

; Operational rule: after any successful data write, if the Memory Palace Chrome SPA is
; already open, reload that tab so client state shows the new rows (server cache alone is
; not enough — the SPA keeps /api/state in memory until refresh).
; Does not activate the window (Import Manager / companion keep focus).
Palace_RefreshRunningWebApp() {
    hwnd := 0
    try hwnd := Palace_FindExistingWebHwnd()
    catch {
        hwnd := 0
    }
    if (!hwnd)
        return false
    try {
        ControlSend("{F5}", , "ahk_id " hwnd)
        return true
    } catch {
        return false
    }
}

; Invalidate Python CSV cache + reload open SPA. Call after successful imports / attaches.
Palace_AfterDataWriteRefreshUi() {
    Palace_InvalidateServerCache()
    Palace_RefreshRunningWebApp()
}

; Rebuild web/assets/beast-thumb-manifest.json so SPA icon lookup includes new beast IDs.
; Soft-fail: missing Python must not abort a successful import.
Palace_RebuildBeastThumbManifest() {
    py := Palace_PythonDir() . "\rebuild_full_beast_thumb_manifest.py"
    if (!FileExist(py))
        return false
    pyCmd := Palace_FindPythonCmd()
    if (pyCmd = "")
        return false
    cmd := pyCmd . ' "' . py . '"'
    exitCode := 0
    try {
        exitCode := RunWait(A_ComSpec . ' /c ' . cmd, Palace_PythonDir(), "Hide")
    } catch {
        return false
    }
    return (exitCode = 0)
}

; Strip Gemini preambles; find a header that looks like palace CSV.
; When skipNotes is an Array, malformed rows (field count ≠ header) are skipped and noted.
Palace_ReadAiImportCsv(path, headerHint := "beast_id", skipNotes := 0) {
    text := Palace_ReadUtf8(path)
    if (text = "")
        return []
    text := StrReplace(text, "`r`n", "`n")
    text := StrReplace(text, "`r", "`n")
    lines := StrSplit(text, "`n")
    start := 0
    for idx, line in lines {
        t := Trim(line)
        if (t = "")
            continue
        lower := StrLower(t)
        if (InStr(lower, "file:") = 1 || SubStr(t, 1, 1) = "#")
            continue
        if (InStr(lower, headerHint) || (InStr(lower, "id") && InStr(lower, "kind"))) {
            start := idx
            break
        }
        if ((InStr(lower, "palace_id") || InStr(lower, "street_id")) && InStr(lower, "peg_code")) {
            start := idx
            break
        }
        if (InStr(lower, "study_id") && (InStr(lower, "palace_number") || InStr(lower, "street_number"))) {
            start := idx
            break
        }
    }
    if (!start) {
        if (IsObject(skipNotes))
            return Palace_ReadCsv(path, true, skipNotes)
        return Palace_ReadCsv(path)
    }
    cleaned := ""
    loop lines.Length {
        if (A_Index < start)
            continue
        if (cleaned != "")
            cleaned .= "`n"
        cleaned .= lines[A_Index]
    }
    if (IsObject(skipNotes))
        return Palace_ReadCsvFromText(cleaned, true, skipNotes)
    return Palace_ReadCsvFromText(cleaned)
}

Palace_ImportNoteSkip(skipCounts, reason) {
    r := Trim(reason)
    if (r = "")
        return
    if (!skipCounts.Has(r))
        skipCounts[r] := 0
    skipCounts[r] += 1
}

Palace_ImportSkipSummary(skipCounts, csvNotes := 0) {
    parts := []
    if (IsObject(csvNotes)) {
        for note in csvNotes
            parts.Push(note)
    }
    for reason, n in skipCounts
        parts.Push(n . "× " . reason)
    if (!parts.Length)
        return ""
    out := parts[1]
    loop parts.Length - 1
        out .= "; " . parts[A_Index + 1]
    if (StrLen(out) > 180)
        out := SubStr(out, 1, 177) . "..."
    return out
}

; Map legacy street_* column names to palace_* on import rows.
Palace_NormalizePalaceImportRow(r) {
    if (!r.Has("palace_id") && r.Has("street_id"))
        r["palace_id"] := r["street_id"]
    if (!r.Has("palace_number") && r.Has("street_number"))
        r["palace_number"] := r["street_number"]
    if (!r.Has("image_prompt"))
        r["image_prompt"] := ""
    return r
}

; Resolve import row. On create, pushes a stub onto palaces so later rows get the next number.
; Returns packId (original pack id) so caller can build palaceIdRemap when it differs from canon id.
Palace_ResolvePalaceImportRow(r, studies, &palaces) {
    r := Palace_NormalizePalaceImportRow(r)
    rawStudy := r.Has("study_id") ? Trim(r["study_id"]) : ""
    studyId := Palace_ResolveStudyId(rawStudy, studies)
    if (studyId = "")
        return Map("ok", false, "skip", "unknown study_id " . rawStudy)
    r["study_id"] := studyId
    titleP := r.Has("title") ? Trim(r["title"]) : ""
    if (titleP = "")
        return Map("ok", false, "skip", "missing title")

    packId := r.Has("id") ? Trim(r["id"]) : ""
    if (SubStr(packId, 1, 7) = "STREET_")
        packId := "PALACE_" . SubStr(packId, 8)

    existing := false
    if (packId != "") {
        existing := Palace_FindById(palaces, packId)
        if (!IsObject(existing)) {
            rewritten := Palace_RewritePalaceIdForStudy(packId, studyId)
            if (rewritten != "" && rewritten != packId)
                existing := Palace_FindById(palaces, rewritten)
        }
        if (!IsObject(existing)) {
            for p in palaces {
                if (p.Has("study_id") && p["study_id"] = studyId && Palace_PalaceIdsSoftEqual(packId, p["id"])) {
                    existing := p
                    break
                }
            }
        }
    }
    if (!IsObject(existing))
        existing := Palace_FindPalaceByTitle(palaces, studyId, titleP)

    num := ""
    id := ""
    if (IsObject(existing)) {
        num := String(existing["palace_number"])
        id := existing["id"]
    } else {
        packNum := r.Has("palace_number") ? Trim(r["palace_number"]) : ""
        usePackNum := false
        if (packNum != "") {
            try {
                Integer(packNum)
                exceptId := packId
                rewritten := Palace_RewritePalaceIdForStudy(packId, studyId)
                if (rewritten != "")
                    exceptId := rewritten
                if (!Palace_PalaceNumberInUse(palaces, studyId, packNum, exceptId))
                    usePackNum := true
            } catch {
            }
        }
        if (usePackNum)
            num := String(Integer(packNum))
        else
            num := String(Palace_NextPalaceNumber(palaces, studyId))
        id := Palace_CanonPalaceId(studyId, num)
        if (Palace_IdExists(palaces, id))
            id := Palace_SlugId("PALACE_", Palace_StudySlugFromId(studyId) . "_" . num, palaces)
        palaces.Push(Map(
            "id", id,
            "study_id", studyId,
            "palace_number", num,
            "title", titleP,
            "character_name", "",
            "image_rel_path", "",
            "depth_slots_used", "0",
            "image_prompt", "",
            "_import_stub", "1"
        ))
        existing := false
    }
    return Map("ok", true, "skip", "", "studyId", studyId, "title", titleP, "num", num, "id", id,
        "packId", packId, "existing", existing, "row", r)
}

Palace_NormalizeBeastImportRow(r) {
    if (!r.Has("palace_id") && r.Has("street_id"))
        r["palace_id"] := r["street_id"]
    ; Accept legacy STREET_ ids by rewriting to PALACE_
    if (r.Has("palace_id")) {
        pid := Trim(r["palace_id"])
        if (SubStr(pid, 1, 7) = "STREET_")
            r["palace_id"] := "PALACE_" . SubStr(pid, 8)
    }
    return r
}

Palace_ImportConfirmPreview(title, labels) {
    global g_PalaceGui
    owner := ""
    try {
        if (IsObject(g_PalaceGui))
            owner := " +Owner" . g_PalaceGui.Hwnd
    } catch {
        owner := ""
    }
    Palace_DialogsBegin()
    g := Gui("+AlwaysOnTop +ToolWindow" . owner, title)
    g.SetFont("s10", "Segoe UI")
    lv := g.Add("ListView", "w720 h420 Grid", ["Row"])
    for lab in labels
        lv.Add("", lab)
    lv.ModifyCol(1, "AutoHdr")
    ok := false
    g.Add("Button", "y+8 w120 Default", "Import").OnEvent("Click", (*) => (ok := true, g.Destroy()))
    g.Add("Button", "x+8 w100", "Cancel").OnEvent("Click", (*) => g.Destroy())
    g.OnEvent("Escape", (*) => g.Destroy())
    g.Show()
    try WinWaitClose("ahk_id " g.Hwnd)
    catch {
    }
    Palace_DialogsEnd()
    return ok
}

Palace_ResolveDesktopPalacesPath() {
    path := Palace_DesktopNewestCsvOrTxt("PALACE_PALACES")
    if (path = "")
        path := Palace_DesktopNewestCsvOrTxt("PALACE_STREETS")
    return path
}

; Newest PALACE_PACK*.txt/csv, else newest gemini-code*.txt that contains pack FILE markers.
Palace_DesktopNewestPackPath() {
    path := Palace_DesktopNewestCsvOrTxt("PALACE_PACK")
    if (path != "")
        return PackImport_NormalizeDesktopSource(path, "PALACE_PACK.txt")
    newest := ""
    newestTime := 0
    loop files A_Desktop . "\gemini-code*.txt", "F" {
        text := Palace_ReadUtf8(A_LoopFileFullPath)
        if (!InStr(text, "===FILE: PALACE_", false) && !InStr(text, "---FILE: PALACE_", false))
            continue
        ts := Number(A_LoopFileTimeModified)
        if (ts > newestTime) {
            newestTime := ts
            newest := A_LoopFileFullPath
        }
    }
    if (newest = "")
        return ""
    return PackImport_NormalizeDesktopSource(newest, "PALACE_PACK.txt")
}

; Strip chat prose / markdown fences so extract starts at PREVIEW or first PALACE FILE.
Palace_NormalizePackText(text) {
    if (Trim(text) = "")
        return ""
    text := StrReplace(text, "`r`n", "`n")
    text := StrReplace(text, "`r", "`n")
    startPos := 0
    for needle in ["===PREVIEW===", "---PREVIEW---", "===FILE: PALACE_", "---FILE: PALACE_", "===FILE: PLAN",
        "---FILE: PLAN"] {
        p := InStr(text, needle, false)
        if (p && (!startPos || p < startPos))
            startPos := p
    }
    if (startPos > 1)
        text := SubStr(text, startPos)
    ; Three backticks = Chr(96)x3. Literal ``` cannot appear in AHK strings (backtick is escape).
    fence := Chr(96) . Chr(96) . Chr(96)
    if (SubStr(text, 1, 3) = fence) {
        nl := InStr(text, "`n")
        if (nl)
            text := SubStr(text, nl + 1)
    }
    while (RegExMatch(text, "\n" . fence . "[ \t]*$"))
        text := RegExReplace(text, "\n" . fence . "[ \t]*$", "")
    if (Trim(text) = fence)
        return ""
    return Trim(text, "`r`n `t")
}

; True when the first CSV line looks like a complete header for this pack section key.
Palace_PackSectionHeaderOk(key, body) {
    first := ""
    for line in StrSplit(StrReplace(StrReplace(body, "`r`n", "`n"), "`r", "`n"), "`n") {
        t := Trim(line)
        if (t = "")
            continue
        first := StrLower(t)
        break
    }
    if (first = "")
        return false
    if (key = "palaces")
        return InStr(first, "study_id")
        && (InStr(first, "palace_number") || InStr(first, "street_number") || InStr(first, "title"))
    if (key = "beasts")
        return InStr(first, "peg_code")
        && (InStr(first, "palace_id") || InStr(first, "street_id"))
    if (key = "atoms")
        return InStr(first, "beast_id")
    return true
}

Palace_PackTruncationError(fname, sectionSalvaged, laterMissing := "") {
    msg := "Pack truncated mid-" . fname
        . " — re-download/save the full pack (file ends inside this section"
    if (laterMissing != "")
        msg .= "; " . laterMissing . " missing"
    else if (sectionSalvaged)
        msg .= "; incomplete CSV"
    msg .= ")"
    return msg
}

; Write Desktop AI-companion fix note when mnemonic pack import fails. Overwrites prior file.
; Returns path written, or "" on failure.
Palace_WriteAiCompanionImportError(errorMsg, extraNotes := "") {
    errorMsg := Trim(errorMsg)
    if (errorMsg = "")
        return ""
    guidance := Palace_AiCompanionFixGuidance(errorMsg)
    body := "The Desktop Memory Palace importer rejected my last PALACE_PACK. Fix and re-deliver.`r`n`r`n"
        . "IMPORT ERROR`r`n"
        . errorMsg . "`r`n`r`n"
    if (Trim(extraNotes) != "")
        body .= "EXTRA NOTES`r`n" . Trim(extraNotes) . "`r`n`r`n"
    body .= "WHAT YOU MUST DO`r`n"
        . guidance . "`r`n`r`n"
        . "DELIVERY RULES (mandatory)`r`n"
        . "- Deliver one complete PALACE_PACK.txt (download chip preferred; else one marked code fence).`r`n"
        . "- Never claim you saved to Desktop / disk. I save the file myself.`r`n"
        . "- Pack must include ===PREVIEW=== … ===END_PREVIEW=== and all three:`r`n"
        . "  ===FILE: PALACE_PALACES.csv=== … ===END_FILE===`r`n"
        . "  ===FILE: PALACE_BEASTS.csv=== … ===END_FILE===`r`n"
        . "  ===FILE: PALACE_ATOMS.csv=== … ===END_FILE===`r`n"
        .
        "- Each FILE body is pure CSV with a full header + every row. Never truncate mid-header (e.g. never end at id,pa).`r`n"
        .
        "- If length limits cut a FILE section: say so, then continue in the next message with only the remaining FILE blocks.`r`n"
        . "- Do not tell me to save an incomplete fence.`r`n"
        .
        "- Beast packing: fill every non-final pack palace to exactly 5 beasts; only the last pack palace may have 1–4. If that last palace would stay at 1–4 and a later street still has beasts, pull those later beasts forward and re-peg them. Do not top up earlier streets. List each emptied later palace as Exclude: <palace_number> <palace_id> in PREVIEW and do not emit FILE rows for it.`r`n"
        .
        "- Put PREVIEW only inside the pack — do not duplicate PREVIEW/CSV in chat outside the pack artifact.`r`n"
        . "- Re-deliver using the exact canonical filename (PALACE_PACK.txt). Overwrite any prior Desktop copy.`r`n"
        . "- Never add updated, corrected, v2, or similar suffixes to the filename.`r`n`r`n"
        . "After you fix it, I will save PALACE_PACK.txt to Desktop and run Import Management [P] again.`r`n"
    global g_PalaceAiFixDir
    fixDir := (IsSet(g_PalaceAiFixDir) && g_PalaceAiFixDir != "") ? g_PalaceAiFixDir : A_Desktop
    path := fixDir . "\PALACE_AI_FIX.txt"
    try {
        Palace_WriteUtf8(path, body)
        return path
    } catch {
        return ""
    }
}

; Tailored fix bullets from the importer error string.
Palace_AiCompanionFixGuidance(errorMsg) {
    e := StrLower(errorMsg)
    if (InStr(e, "packing error")) {
        return "- Your beast packing is invalid for palaces in this pack.`r`n"
        . "- Rewrite so every pack palace except the highest palace_number in the pack has exactly 5 beasts.`r`n"
        . "- Put any remainder (1–4) only on the last palace in this pack. Never ship patterns like 1+5+5 or 4+5.`r`n"
        .
        "- If that last palace would stay at 1–4 and a later street still has beasts, pull those later beasts forward in peg order and re-peg them (no peg gaps; the new letter takes that letter's beast name).`r`n"
        . "- Do not pull beasts from earlier streets, and do not top up earlier palaces.`r`n"
        .
        "- For each later palace left with zero beasts, list it under Exclude: as <palace_number> <palace_id> (same line or the next line) and omit its FILE rows. A BEAST_ or ATOM_ id under Exclude: deletes that beast and its knowledge atom; a palace left with no beasts is deleted too.`r`n"
        . "- Then re-emit the full pack (PREVIEW + all three FILE sections)."
    }
    if (InStr(e, "truncated") || InStr(e, "missing section") || InStr(e, "incomplete")
    || InStr(e, "incomplete atoms")) {
        return "- The pack file was truncated or a FILE section was incomplete.`r`n"
        .
        "- Re-emit a complete pack in one artifact (or continue remaining ===FILE=== blocks in the next message).`r`n"
        . "- Ensure each CSV header is complete and every row is present before ===END_FILE===.`r`n"
        . "- PALACE_ATOMS.csv must include one atom row per beast (same count as PALACE_BEASTS.csv).`r`n"
        . "- Prefer the download chip over a long fence if the UI truncates."
    }
    if (InStr(e, "empty pack") || InStr(e, "no rows")) {
        return "- The pack parsed but had no usable palace/beast/atom rows.`r`n"
        . "- Re-emit with exact CSV headers and real data rows in all three FILE sections.`r`n"
        . "- PREVIEW must list every atom (Concept | Quote | Story)."
    }
    if (InStr(e, "one knowledge atom") || InStr(e, "zoned")) {
        return "- One beast carries exactly one Knowledge Atom.`r`n"
        . "- Do not merge atoms onto body zones. Do not use kind=zoned or Z1-Z4.`r`n"
        .
        "- A Story Reduction UPDATE already fused listed concepts into that one atom. Do not split it back apart, and do not put the sources on zones.`r`n"
        . "- Give each remaining atom its own beast.`r`n"
        . "- Re-emit a corrected full pack."
    }
    if (InStr(e, "csv line") || InStr(e, "fields, expected")) {
        return "- A CSV row had the wrong number of columns (usually caused by unescaped or backslash-escaped quotes).`r`n"
        . '- Use standard RFC 4180 CSV quoting: escape any double quote inside a quoted field by doubling it (""example""), NEVER with a backslash (\"example\").' . "`r`n"
        . "- Re-emit the complete PALACE_PACK with valid CSV quoting in all three FILE sections."
    }
    if (InStr(e, "group 1 needs two keyword pairs") || InStr(e, "5–6 pairs") || InStr(e, "square-bracket")
    || InStr(e, "infinitive") || InStr(e, "single concrete word") || InStr(e, "bracket groups")) {
        return "- Each atom's concept core and keywords failed the group-to-pair contract.`r`n"
        . "- Formula: pair_count = group_count + 1. 4 bracket groups require 5 pairs; 5 bracket groups require 6 pairs.`r`n"
        . "- Group 1 ([I use {Name} to {verb}]) yields TWO pairs (formal name, then bare infinitive verb). Each later bracket group yields ONE single-word pair in left-to-right order.`r`n"
        . "- Common mistake: emitting 5 pairs for 5 bracket groups (you must emit 6 pairs for 5 groups, or use 4 groups for 5 pairs).`r`n"
        . "- Re-emit the complete PALACE_PACK with matching concept groups and keyword pairs for every atom."
    }
    if (InStr(e, "0 imported")) {
        return "- Rows were present but none imported (likely bad study_id / palace_id / beast_id links).`r`n"
        . "- Re-check ids match the study and cross-link correctly across the three CSV sections.`r`n"
        . "- Re-emit a corrected full pack."
    }
    return "- Read the IMPORT ERROR above and reframe the output as one complete, valid PALACE_PACK.`r`n"
    . "- Do not paste Markdown streets as the primary deliverable."
}

Palace_HasRecentAiFix() {
    for fixFile in ["PALACE_AI_FIX.txt", "COLLECTIBLE_AI_FIX.txt", "PACK_AI_FIX.txt"] {
        fixPath := A_Desktop . "\" . fixFile
        if (!FileExist(fixPath))
            continue
        try {
            modTime := FileGetTime(fixPath, "M")
            nowTime := FormatTime(, "yyyyMMddHHmmss")
            if (DateDiff(nowTime, modTime, "Seconds") < 180)
                return true
        } catch {
            return true
        }
    }
    return false
}

; Write Desktop AI fix note, copy to clipboard, ≥5s toast, close Import Manager if open.
; Returns true (skip launch) so callers never open the Memory Palace app.
Palace_FailAiImport(errorMsg, notifyMs := 3200, extraNotes := "") {
    global g_PalaceAiFixDir
    path := Palace_WriteAiCompanionImportError(errorMsg, extraNotes)
    g_PalaceAiFixDir := ""
    if (path != "") {
        ImportMgmt_OnAiFixReady(path, "PALACE_AI_FIX.txt")
        return true
    }
    ms := notifyMs < 5000 ? 5000 : notifyMs
    ImportMgmt_PlayOutcomeChime(false)
    Palace_Notify(errorMsg, ms, BANNER_ACCENT_ERROR)
    try ImportMgmt_CloseIfOpen()
    catch {
    }
    return true
}

; While Import Manager is still open, leave the Palace menu closed. The hub closes itself when the run ends.
; If there is an AI fix to do, we never open the Memory Palace app.
Palace_ReturnAfterImport(skipLaunch := false) {
    if (skipLaunch || ImportMgmt_IsOpen())
        return
    if (Palace_HasRecentAiFix())
        return
    try {
        if (PackPipeline_IsActive())
            return
    } catch {
    }
    Palace_ShowMainMenu()
}

; Success: refresh open SPA, then close Import Manager when open; otherwise Palace main menu.
Palace_FinishImportSuccess() {
    Palace_RefreshRunningWebApp()
    if (ImportMgmt_IsOpen())
        ImportMgmt_OnImportSuccess()
    else {
        ImportMgmt_PlayOutcomeChime(true)
        Palace_ShowMainMenu()
    }
}

; Build beasts+atoms from PREVIEW outline when FILE CSV sections are truncated.
; preview lines: PALACE N — Title (Char) [PALACE_ID] then [Peg] name — Concept: … | Quote: "…" | Story: …
; Optional legacy `| Sensory:` is accepted but ignored (beast sensory_channel stays empty).
Palace_SynthesizeBeastsAtomsFromPreview(preview, palaceRows := 0) {
    out := Map("ok", false, "beasts", [], "atoms", [], "note", "")
    preview := Trim(preview)
    if (preview = "")
        return out
    beasts := []
    atoms := []
    currentPalaceId := ""
    sortOrder := 0
    for line in StrSplit(StrReplace(StrReplace(preview, "`r`n", "`n"), "`r", "`n"), "`n") {
        t := Trim(line)
        if (t = "")
            continue
        if (RegExMatch(t, "i)PALACE\s+\d+.+\[([^\]]+)\]", &pm)) {
            currentPalaceId := Trim(pm[1])
            sortOrder := 0
            continue
        }
        if (currentPalaceId = "")
            continue
        ; Peg line — em dash or hyphen before Concept
        if (!RegExMatch(t, "i)^\[([A-Za-z]+)\]\s+(.+?)\s+[—\-–]+\s*Concept:\s*(.*)$", &bm))
            continue
        peg := Trim(bm[1])
        name := Trim(bm[2])
        rest := Trim(bm[3])
        character := ""
        if (RegExMatch(rest, "i)\|\s*Character:\s*(.*?)$", &cm)) {
            character := Trim(cm[1])
            rest := Trim(SubStr(rest, 1, cm.Pos - 1))
        }
        concept := rest
        note := ""
        story := ""
        if (RegExMatch(rest, "i)^(.*?)\s*\|\s*(?:Note|Quote):\s*(.*?)\s*\|\s*Story:\s*(.*?)\s*\|\s*Sensory:\s*(.*?)\s*$", &am)) {
            concept := Trim(am[1])
            note := Trim(am[2])
            story := Trim(am[3])
            ; legacy Sensory value intentionally discarded
            if (SubStr(note, 1, 1) = '"' && SubStr(note, -1) = '"')
                note := SubStr(note, 2, StrLen(note) - 2)
            else if (SubStr(note, 1, 1) = '"')
                note := SubStr(note, 2)
        } else if (RegExMatch(rest, "i)^(.*?)\s*\|\s*(?:Note|Quote):\s*(.*?)\s*\|\s*Story:\s*(.*?)\s*$", &am2)) {
            concept := Trim(am2[1])
            note := Trim(am2[2])
            story := Trim(am2[3])
            if (SubStr(note, 1, 1) = '"' && SubStr(note, -1) = '"')
                note := SubStr(note, 2, StrLen(note) - 2)
            else if (SubStr(note, 1, 1) = '"')
                note := SubStr(note, 2)
        } else if (RegExMatch(rest, "i)^(.*?)\s*\|\s*(?:Note|Quote):\s*(.*?)\s*$", &am3)) {
            concept := Trim(am3[1])
            note := Trim(am3[2])
            if (SubStr(note, 1, 1) = '"' && SubStr(note, -1) = '"')
                note := SubStr(note, 2, StrLen(note) - 2)
            else if (SubStr(note, 1, 1) = '"')
                note := SubStr(note, 2)
        }
        if (peg = "" || name = "")
            continue
        sortOrder += 1
        ; Canon id includes palace number: BEAST_COMMUNICATION_06_Ab (matches FILE packs).
        beastId := Palace_CanonBeastId(currentPalaceId, peg)
        if (SubStr(beastId, 1, 6) != "BEAST_") {
            base := RegExReplace(currentPalaceId, "i)^PALACE_", "")
            if (base = "")
                base := "X"
            beastId := "BEAST_" . base . "_" . peg
        }
        beasts.Push(Map(
            "id", beastId,
            "palace_id", currentPalaceId,
            "peg_code", peg,
            "beast_name", name,
            "beast_source", "Lynne Kelly",
            "sensory_channel", "",
            "is_smashed", "0",
            "sort_order", String(sortOrder),
            "beast_notes", ""
        ))
        atoms.Push(Map(
            "id", "",
            "beast_id", beastId,
            "kind", "single",
            "zone", "",
            "zone_label", "",
            "concept", concept,
            "keywords", "",
            "note", note,
            "story", story,
            "ipa", "",
            "sort_order", "1",
            "character", character,
            "justification", ""
        ))
    }
    if (!beasts.Length)
        return out
    out["ok"] := true
    out["beasts"] := beasts
    out["atoms"] := atoms
    out["note"] := "Salvaged " . beasts.Length . " beast(s)/atom(s) from PREVIEW (CSV FILE truncated)"
    return out
}

; Point PREVIEW-salvaged atoms at FILE beast ids (peg + soft id match).
Palace_AlignSalvageAtomsToBeasts(atomRows, beastRows) {
    if (!IsObject(atomRows) || !IsObject(beastRows) || !atomRows.Length || !beastRows.Length)
        return atomRows
    out := []
    for a in atomRows {
        raw := a.Has("beast_id") ? Trim(a["beast_id"]) : ""
        peg := ""
        parts := Palace_ParseBeastIdParts(raw)
        if (IsObject(parts))
            peg := StrUpper(parts["peg"])
        matched := ""
        if (raw != "") {
            for b in beastRows {
                bid := b.Has("id") ? Trim(b["id"]) : ""
                if (bid = "")
                    continue
                if (Palace_BeastIdsSoftEqual(raw, bid)) {
                    matched := bid
                    break
                }
            }
        }
        if (matched = "" && peg != "") {
            for b in beastRows {
                if (StrUpper(Trim(b.Has("peg_code") ? b["peg_code"] : "")) = peg) {
                    matched := Trim(b["id"])
                    break
                }
            }
        }
        if (matched != "")
            a["beast_id"] := matched
        out.Push(a)
    }
    return out
}

; When beasts FILE is complete but ATOMS FILE is truncated/partial, salvage atoms from PREVIEW.
Palace_SplitPackTryPreviewAtomSalvage(&result, &csvNotes, beastRows) {
    preview := result.Has("preview") ? result["preview"] : ""
    palaces := result.Has("palaces") ? result["palaces"] : []
    if (!IsObject(beastRows) || !beastRows.Length || Trim(preview) = "")
        return false
    synth := Palace_SynthesizeBeastsAtomsFromPreview(preview, palaces)
    if (!synth["ok"] || !synth["atoms"].Length)
        return false
    aligned := Palace_AlignSalvageAtomsToBeasts(synth["atoms"], beastRows)
    if (aligned.Length < beastRows.Length)
        return false
    result["atoms"] := aligned
    csvNotes.Push("Salvaged " . aligned.Length . " atom(s) from PREVIEW (ATOMS FILE truncated)")
    return true
}

; When beasts/atoms FILE sections fail, try PREVIEW salvage. Returns true if result filled.
Palace_SplitPackTryPreviewSalvage(&result, &csvNotes, failKey := "") {
    preview := result.Has("preview") ? result["preview"] : ""
    palaces := result.Has("palaces") ? result["palaces"] : []
    if (!IsObject(palaces) || !palaces.Length || Trim(preview) = "")
        return false
    synth := Palace_SynthesizeBeastsAtomsFromPreview(preview, palaces)
    if (!synth["ok"])
        return false
    result["beasts"] := synth["beasts"]
    result["atoms"] := synth["atoms"]
    csvNotes.Push(synth["note"])
    return true
}

; Extract pure CSV body between ===FILE: name=== / ---FILE: name--- and matching END_FILE.
; If END_FILE is missing, salvages until the next FILE marker or EOF (&salvaged set true).
; Also matches fileName without a trailing .csv (e.g. PALACE_ATOMS).
Palace_ExtractPackFileSection(text, fileName, &salvaged := false) {
    salvaged := false
    names := [fileName]
    if (RegExMatch(fileName, "i)\.csv$"))
        names.Push(RegExReplace(fileName, "i)\.csv$", ""))
    else
        names.Push(fileName . ".csv")
    for name in names {
        for style in ["===", "---"] {
            needle := style . "FILE: " . name . style
            endNeedle := style . "END_FILE" . style
            pos := InStr(text, needle, false)
            if (!pos)
                continue
            rest := SubStr(text, pos + StrLen(needle))
            endPos := InStr(rest, endNeedle, false)
            if (endPos)
                return Trim(SubStr(rest, 1, endPos - 1), "`r`n `t")
            ; Truncated pack: cut at next FILE section (either style) or take EOF.
            nextPos := 0
            for style2 in ["===", "---"] {
                n2 := InStr(rest, "`n" . style2 . "FILE:", false)
                if (n2 && (!nextPos || n2 < nextPos))
                    nextPos := n2
            }
            salvaged := true
            if (nextPos)
                return Trim(SubStr(rest, 1, nextPos - 1), "`r`n `t")
            return Trim(rest, "`r`n `t")
        }
    }
    return ""
}

; Extract PREVIEW block (=== or ---). Returns plain text body or "".
Palace_ExtractPackPreview(text) {
    for style in ["===", "---"] {
        needle := style . "PREVIEW" . style
        endNeedle := style . "END_PREVIEW" . style
        pos := InStr(text, needle, false)
        if (!pos)
            continue
        rest := SubStr(text, pos + StrLen(needle))
        endPos := InStr(rest, endNeedle, false)
        if (!endPos)
            continue
        return Trim(SubStr(rest, 1, endPos - 1), "`r`n `t")
    }
    return ""
}

Palace_ExcludeLineStops(t) {
    if (t = "")
        return true
    if (RegExMatch(t, "i)^(Discard|Changes|Scope|Packing|Mode|PALACE\s+\d+)\b"))
        return true
    if (InStr(t, "===") = 1 || InStr(t, "---") = 1)
        return true
    return false
}

; A palace, beast, or atom the companion asked to delete.
; `28 PALACE_…` counts even when it sits on the line after `Exclude:`.
Palace_PushExcludePayload(&found, &seen, payload) {
    num := ""
    for raw in StrSplit(payload, " ") {
        tok := Trim(raw, " ,;")
        if (tok = "")
            continue
        kind := ""
        id := ""
        if (RegExMatch(tok, "i)^PALACE_\S+$")) {
            kind := "palace"
            id := tok
        } else if (RegExMatch(tok, "i)^BEAST_\S+$")) {
            kind := "beast"
            id := tok
        } else if (RegExMatch(tok, "i)^ATOM_\S+$")) {
            kind := "atom"
            id := tok
        } else if (RegExMatch(tok, "^\d+$")) {
            num := tok
            continue
        } else {
            num := ""
            continue
        }
        key := kind . "|" . id
        if (seen.Has(key)) {
            num := ""
            continue
        }
        seen[key] := true
        useNum := kind = "palace" ? num : ""
        found.Push(Map("kind", kind, "num", useNum, "id", id))
        num := ""
    }
}

; PREVIEW `Exclude:` block. A palace id, beast id, or atom id may share the
; Exclude line or sit on the following lines. `N PALACE_ID` anywhere in the
; preview is also a palace delete.
Palace_ParsePreviewExcludes(preview) {
    found := []
    seen := Map()
    if (Trim(preview) = "")
        return found
    text := StrReplace(StrReplace(preview, "`r`n", "`n"), "`r", "`n")
    text := StrReplace(text, "`t", " ")
    inBlock := false
    for line in StrSplit(text, "`n") {
        t := Trim(line)
        if (RegExMatch(t, "i)^Exclude:\s*(.*)$", &m)) {
            inBlock := true
            Palace_PushExcludePayload(&found, &seen, Trim(m[1]))
            continue
        }
        if (inBlock) {
            if (Palace_ExcludeLineStops(t) || !RegExMatch(t, "i)^(\d+\s+)?(PALACE_|BEAST_|ATOM_)\S+")) {
                inBlock := false
            } else {
                Palace_PushExcludePayload(&found, &seen, t)
                continue
            }
        }
        if (RegExMatch(t, "i)^\d+\s+PALACE_\S+\s*$"))
            Palace_PushExcludePayload(&found, &seen, t)
    }
    return found
}

; Match an Exclude ref to a loaded palace. preferStudyIds limits a bare number when set.
Palace_ResolveExcludePalaceId(ref, palaces, preferStudyIds) {
    id := ref.Has("id") ? Trim(ref["id"]) : ""
    if (id != "" && IsObject(Palace_FindById(palaces, id)))
        return id
    num := ref.Has("num") ? Trim(ref["num"]) : ""
    if (num = "")
        return ""
    matches := []
    for p in palaces {
        if (!p.Has("palace_number") || String(p["palace_number"]) != String(num))
            continue
        if (preferStudyIds.Count && p.Has("study_id") && !preferStudyIds.Has(p["study_id"]))
            continue
        matches.Push(p)
    }
    if (matches.Length = 1)
        return matches[1]["id"]
    return ""
}

; Delete excluded palaces, and delete excluded beasts together with their knowledge atoms.
; A palace that is not in this pack and loses its last beast is deleted too.
; Returns how many palace rows were removed. Mutates excludePalaceIds with those emptied palaces.
Palace_ApplyPreviewExcludes(&palaces, &beasts, &atoms, excludePalaceIds, excludeBeastIds, packPalaceIds) {
    if (!IsObject(excludePalaceIds))
        excludePalaceIds := Map()
    if (!IsObject(excludeBeastIds))
        excludeBeastIds := Map()
    if (!IsObject(packPalaceIds))
        packPalaceIds := Map()
    if (!excludePalaceIds.Count && !excludeBeastIds.Count)
        return 0
    dropBeast := Map()
    touchedPalaces := Map()
    for b in beasts {
        bid := b.Has("id") ? Trim(b["id"]) : ""
        pid := b.Has("palace_id") ? Trim(b["palace_id"]) : ""
        drop := (pid != "" && excludePalaceIds.Has(pid)) || (bid != "" && excludeBeastIds.Has(bid))
        if (!drop)
            continue
        if (bid != "")
            dropBeast[bid] := true
        if (pid != "")
            touchedPalaces[pid] := true
    }
    newBeasts := []
    for b in beasts {
        bid := b.Has("id") ? Trim(b["id"]) : ""
        if (bid != "" && dropBeast.Has(bid))
            continue
        newBeasts.Push(b)
    }
    beasts := newBeasts
    newAtoms := []
    for a in atoms {
        bid := a.Has("beast_id") ? Trim(a["beast_id"]) : ""
        if (bid != "" && dropBeast.Has(bid))
            continue
        newAtoms.Push(a)
    }
    atoms := newAtoms
    left := Map()
    for b in beasts {
        pid := b.Has("palace_id") ? Trim(b["palace_id"]) : ""
        if (pid = "")
            continue
        left[pid] := (left.Has(pid) ? left[pid] : 0) + 1
    }
    for pid, _ in touchedPalaces {
        nLeft := left.Has(pid) ? left[pid] : 0
        if (nLeft = 0 && !packPalaceIds.Has(pid))
            excludePalaceIds[pid] := true
    }
    n := 0
    newPalaces := []
    for p in palaces {
        pid := p.Has("id") ? Trim(p["id"]) : ""
        if (pid != "" && excludePalaceIds.Has(pid)) {
            n += 1
            continue
        }
        newPalaces.Push(p)
    }
    palaces := newPalaces
    return n
}

; Split a PALACE_PACK / gemini-code body into row arrays. Requires all three FILE sections.
; result["csvNotes"] lists malformed CSV rows skipped under strict field-count checks.
Palace_SplitPalacePack(path) {
    result := Map("ok", false, "error", "", "preview", "", "palaces", [], "beasts", [], "atoms", [], "csvNotes", [])
    text := Palace_NormalizePackText(Palace_ReadUtf8(path))
    if (text = "") {
        result["error"] := "Empty pack file"
        return result
    }
    result["preview"] := Palace_ExtractPackPreview(text)
    csvNotes := []
    prevSalvaged := false
    specs := [
        ["palaces", "PALACE_PALACES.csv", "palace_number"],
        ["beasts", "PALACE_BEASTS.csv", "peg_code"],
        ["atoms", "PALACE_ATOMS.csv", "beast_id"]
    ]
    for spec in specs {
        key := spec[1]
        fname := spec[2]
        hint := spec[3]
        sectionSalvaged := false
        body := Palace_ExtractPackFileSection(text, fname, &sectionSalvaged)
        if (body = "") {
            if ((key = "beasts" || key = "atoms") && Palace_SplitPackTryPreviewSalvage(&result, &csvNotes, key))
                break
            if (prevSalvaged) {
                prevName := (key = "beasts") ? "PALACE_PALACES.csv" : "PALACE_BEASTS.csv"
                later := (key = "beasts") ? "BEASTS/ATOMS" : "ATOMS"
                result["error"] := Palace_PackTruncationError(prevName, true, later)
            } else
                result["error"] := "Missing section " . fname
            return result
        }
        if (!Palace_PackSectionHeaderOk(key, body)) {
            if ((key = "beasts" || key = "atoms") && Palace_SplitPackTryPreviewSalvage(&result, &csvNotes, key))
                break
            later := ""
            if (key = "palaces")
                later := "BEASTS/ATOMS"
            else if (key = "beasts")
                later := "ATOMS"
            result["csvNotes"] := csvNotes
            result["error"] := Palace_PackTruncationError(fname, sectionSalvaged, later)
            return result
        }
        if (sectionSalvaged)
            csvNotes.Push(fname . ": missing END_FILE; salvaged until next section/EOF")
        tmp := A_Temp . "\palace_pack_" . key . ".csv"
        Palace_WriteUtf8(tmp, body)
        sectionNotes := []
        rows := Palace_ReadAiImportCsv(tmp, hint, sectionNotes)
        if (key = "palaces" && !rows.Length)
            rows := Palace_ReadAiImportCsv(tmp, "street_number", sectionNotes)
        for note in sectionNotes
            csvNotes.Push(fname . ": " . note)
        try FileDelete(tmp)
        catch {
        }
        if (!rows.Length) {
            if ((key = "beasts" || key = "atoms") && Palace_SplitPackTryPreviewSalvage(&result, &csvNotes, key))
                break
            later := ""
            if (key = "palaces")
                later := "BEASTS/ATOMS"
            else if (key = "beasts")
                later := "ATOMS"
            result["csvNotes"] := csvNotes
            result["error"] := Palace_PackTruncationError(fname, sectionSalvaged, later)
            return result
        }
        if (key = "beasts" && sectionSalvaged) {
            atomsBody := Palace_ExtractPackFileSection(text, "PALACE_ATOMS.csv")
            if (atomsBody = "") {
                result["beasts"] := rows
                synth := Palace_SynthesizeBeastsAtomsFromPreview(result["preview"], result["palaces"])
                if (synth["ok"] && synth["atoms"].Length) {
                    result["atoms"] := Palace_AlignSalvageAtomsToBeasts(synth["atoms"], rows)
                    csvNotes.Push("Salvaged " . result["atoms"].Length . " atom(s) from PREVIEW (ATOMS FILE missing)")
                    break
                }
                result["csvNotes"] := csvNotes
                result["error"] := Palace_PackTruncationError(fname, true, "ATOMS")
                return result
            }
        }
        if (key = "atoms") {
            beastRows := result.Has("beasts") ? result["beasts"] : []
            if (!sectionSalvaged && sectionNotes.Length) {
                result["csvNotes"] := csvNotes
                result["error"] := fname . ": " . sectionNotes[1]
                    . ' (check CSV quote escaping: use "" not \" inside quoted fields)'
                return result
            }
            atomsIncomplete := sectionSalvaged
                || (beastRows.Length && rows.Length < beastRows.Length)
            if (atomsIncomplete && beastRows.Length) {
                if (!Palace_SplitPackTryPreviewAtomSalvage(&result, &csvNotes, beastRows)) {
                    result["csvNotes"] := csvNotes
                    result["error"] := "Pack truncated mid-PALACE_ATOMS.csv — got " . rows.Length
                        . " atom row(s), need " . beastRows.Length
                        . " (one per beast); re-download/save the full pack"
                    return result
                }
            } else
                result[key] := rows
        } else
            result[key] := rows
        prevSalvaged := sectionSalvaged
    }
    if (result["beasts"].Length && result["atoms"].Length < result["beasts"].Length) {
        result["csvNotes"] := csvNotes
        result["error"] := "Incomplete atoms: " . result["atoms"].Length . " atom(s) for "
            . result["beasts"].Length . " beast(s) — pack likely truncated"
        return result
    }
    packCheck := Palace_ValidatePackBeastPacking(result["palaces"], result["beasts"])
    if (!packCheck["ok"]) {
        result["csvNotes"] := csvNotes
        result["error"] := packCheck["error"]
        return result
    }
    atomCheck := Palace_ValidateImportAtoms(result["atoms"], result["beasts"])
    if (!atomCheck["ok"]) {
        result["csvNotes"] := csvNotes
        result["error"] := atomCheck["error"]
        return result
    }
    result["csvNotes"] := csvNotes
    result["ok"] := true
    return result
}

; Reject packs where any non-final palace (by palace_number) has 1–4 beasts.
; Only the highest-numbered palace in the pack (per study) may be under-filled.
Palace_ValidatePackBeastPacking(palaceRows, beastRows) {
    out := Map("ok", true, "error", "")
    if (!IsObject(palaceRows) || !IsObject(beastRows) || !palaceRows.Length || !beastRows.Length)
        return out
    metaById := Map()
    for p in palaceRows {
        pid := Trim(p.Has("id") ? p["id"] : "")
        if (pid = "")
            continue
        num := 0
        try num := Integer(p.Has("palace_number") ? p["palace_number"] : 0)
        catch {
            num := 0
        }
        studyId := Trim(p.Has("study_id") ? p["study_id"] : "")
        metaById[pid] := Map("num", num, "study", studyId, "title", Trim(p.Has("title") ? p["title"] : pid))
    }
    counts := Map()
    for b in beastRows {
        pid := Trim(b.Has("palace_id") ? b["palace_id"] : "")
        if (pid = "")
            continue
        if (!counts.Has(pid))
            counts[pid] := 0
        counts[pid] += 1
    }
    ; studyId -> { maxNum, pattern parts sorted later }
    byStudy := Map()
    for pid, meta in metaById {
        nBeasts := counts.Has(pid) ? counts[pid] : 0
        if (nBeasts <= 0)
            continue
        if (nBeasts > 5) {
            out["ok"] := false
            out["error"] := "Packing error: " . meta["title"] . " has " . nBeasts
                . " beasts (max 5)"
            return out
        }
        sid := meta["study"]
        if (sid = "")
            sid := "_"
        if (!byStudy.Has(sid))
            byStudy[sid] := Map("maxNum", -1, "rows", [])
        if (meta["num"] > byStudy[sid]["maxNum"])
            byStudy[sid]["maxNum"] := meta["num"]
        byStudy[sid]["rows"].Push(Map("pid", pid, "num", meta["num"], "n", nBeasts, "title", meta["title"]))
    }
    for sid, info in byStudy {
        maxNum := info["maxNum"]
        pattern := []
        ; Sort rows by palace_number ascending for error pattern
        rows := info["rows"]
        loop {
            swapped := false
            i := 1
            while (i < rows.Length) {
                if (rows[i]["num"] > rows[i + 1]["num"]) {
                    tmp := rows[i]
                    rows[i] := rows[i + 1]
                    rows[i + 1] := tmp
                    swapped := true
                }
                i += 1
            }
            if (!swapped)
                break
        }
        for row in rows {
            pattern.Push(row["n"])
            if (row["n"] < 5 && row["num"] < maxNum) {
                patStr := ""
                for n in pattern
                    patStr .= (patStr = "" ? "" : "+") . n
                ; finish pattern for message
                j := pattern.Length + 1
                while (j <= rows.Length) {
                    patStr .= "+" . rows[j]["n"]
                    j += 1
                }
                out["ok"] := false
                out["error"] := "Packing error: palace " . row["num"] . " (" . row["title"]
                . ") has " . row["n"] . " beast(s) but later palaces exist — only the last"
                . " palace may have <5 (got " . patStr . "; need 5+5+…+remainder on last)"
                return out
            }
        }
    }
    return out
}

; Reject a short last pack palace when a later palace in the same study still has beasts.
; Those later beasts must be pulled forward (up to 5 per palace). Excluded palaces do not count.
Palace_ValidateForwardPull(palaceRows, beastRows, libraryPalaces, libraryBeasts, excludeIds) {
    out := Map("ok", true, "error", "")
    if (!IsObject(palaceRows) || !palaceRows.Length || !IsObject(beastRows) || !beastRows.Length)
        return out
    if (!IsObject(libraryPalaces) || !IsObject(libraryBeasts))
        return out
    if (!IsObject(excludeIds))
        excludeIds := Map()

    packBeastIds := Map()
    for b in beastRows {
        bid := Trim(b.Has("id") ? b["id"] : "")
        if (bid != "")
            packBeastIds[bid] := true
    }
    metaById := Map()
    for p in palaceRows {
        pid := Trim(p.Has("id") ? p["id"] : "")
        if (pid = "")
            continue
        num := 0
        try num := Integer(p.Has("palace_number") ? p["palace_number"] : 0)
        catch {
            num := 0
        }
        studyId := Trim(p.Has("study_id") ? p["study_id"] : "")
        metaById[pid] := Map(
            "num", num,
            "study", studyId,
            "title", Trim(p.Has("title") ? p["title"] : pid)
        )
    }
    counts := Map()
    for b in beastRows {
        pid := Trim(b.Has("palace_id") ? b["palace_id"] : "")
        if (pid = "")
            continue
        if (!counts.Has(pid))
            counts[pid] := 0
        counts[pid] += 1
    }
    lastByStudy := Map()
    for pid, meta in metaById {
        nBeasts := counts.Has(pid) ? counts[pid] : 0
        if (nBeasts <= 0)
            continue
        sid := meta["study"] != "" ? meta["study"] : "_"
        if (!lastByStudy.Has(sid) || meta["num"] > lastByStudy[sid]["num"]) {
            lastByStudy[sid] := Map(
                "num", meta["num"],
                "n", nBeasts,
                "title", meta["title"]
            )
        }
    }
    for sid, last in lastByStudy {
        if (last["n"] >= 5)
            continue
        laterPid := ""
        laterNum := 0
        laterTitle := ""
        laterNames := ""
        for p in libraryPalaces {
            pid := Trim(p.Has("id") ? p["id"] : "")
            studyId := Trim(p.Has("study_id") ? p["study_id"] : "")
            if (pid = "" || studyId != sid || excludeIds.Has(pid))
                continue
            num := 0
            try num := Integer(p.Has("palace_number") ? p["palace_number"] : 0)
            catch {
                num := 0
            }
            if (num <= last["num"])
                continue
            names := ""
            nLeft := 0
            for b in libraryBeasts {
                if (Trim(b.Has("palace_id") ? b["palace_id"] : "") != pid)
                    continue
                bid := Trim(b.Has("id") ? b["id"] : "")
                if (bid != "" && packBeastIds.Has(bid))
                    continue
                nLeft += 1
                beastName := Trim(b.Has("beast_name") ? b["beast_name"] : bid)
                if (beastName = "")
                    continue
                if (names != "")
                    names .= ", "
                names .= beastName
            }
            if (nLeft <= 0)
                continue
            if (laterPid = "" || num < laterNum) {
                laterPid := pid
                laterNum := num
                laterTitle := Trim(p.Has("title") ? p["title"] : pid)
                laterNames := names
            }
        }
        if (laterPid = "")
            continue
        out["ok"] := false
        out["error"] := "Packing error: palace " . last["num"] . " (" . last["title"]
        . ") has " . last["n"] . " beast(s), but later palace " . laterNum
            . " (" . laterTitle . ") still has " . laterNames
            . ". Pull those later beasts forward until every palace except the last one in the study has 5"
            . " (max 5). List each emptied later palace as Exclude: <palace_number> <palace_id>."
        return out
    }
    return out
}

; Validate incoming atom rows: one Knowledge Atom per beast.
Palace_ValidateImportAtoms(atomRows, beastRows := "") {
    out := Map("ok", true, "error", "")
    if (!IsObject(atomRows) || !atomRows.Length)
        return out
    beastIds := Map()
    if (IsObject(beastRows) && beastRows.Length) {
        for b in beastRows {
            bid := Trim(b.Has("id") ? b["id"] : "")
            if (bid != "")
                beastIds[bid] := true
        }
    }
    seen := Map()
    byBeast := Map()
    for r in atomRows {
        bid := Trim(r.Has("beast_id") ? r["beast_id"] : "")
        if (bid = "") {
            out["ok"] := false
            out["error"] := "Atom row missing beast_id"
            return out
        }
        if (IsObject(beastRows) && beastRows.Length && !beastIds.Has(bid)) {
            out["ok"] := false
            out["error"] := "Atom references unknown beast_id " . bid
            return out
        }
        if (seen.Has(bid)) {
            out["ok"] := false
            out["error"] := "Beast " . bid . ": one beast carries one Knowledge Atom"
            return out
        }
        seen[bid] := true
        if (!byBeast.Has(bid))
            byBeast[bid] := []
        byBeast[bid].Push(r)
    }
    for bid, rows in byBeast {
        if (rows.Length > 1) {
            out["ok"] := false
            out["error"] := "Beast " . bid . ": one beast carries one Knowledge Atom"
            return out
        }
        for a in rows {
            k := StrLower(Trim(a.Has("kind") ? a["kind"] : "single"))
            if (k = "subtopic" || k = "zoned") {
                out["ok"] := false
                out["error"] := "Beast " . bid
                    . ": zoned atoms are not allowed. One beast carries one Knowledge Atom."
                return out
            }
        }
    }
    ; New or changed rows must satisfy the two-part contract. An unchanged
    ; stored atom (same id, concept, and keywords) keeps its legacy text.
    storedById := Palace_BuildIdMap(Palace_Load("atoms"))
    for r in atomRows {
        if (!IsObject(r))
            continue
        concept := r.Has("concept") ? r["concept"] : (r.Has("context") ? r["context"] : "")
        kw := r.Has("keywords") ? r["keywords"] : ""
        atomId := r.Has("id") ? Trim(r["id"]) : ""
        if (atomId != "" && storedById.Has(atomId)) {
            stored := storedById[atomId]
            storedConcept := stored.Has("concept") ? stored["concept"] : ""
            storedKw := stored.Has("keywords") ? stored["keywords"] : ""
            if (Trim(concept) = Trim(storedConcept) && Trim(kw) = Trim(storedKw))
                continue
        }
        mnemonicCheck := Palace_ValidateAtomMnemonics(concept, kw)
        if (!mnemonicCheck["ok"]) {
            atomLabel := atomId != "" ? " " . atomId : ""
            out["ok"] := false
            out["error"] := "Atom" . atomLabel . ": " . mnemonicCheck["error"]
            return out
        }
        r["keywords"] := Palace_NormalizeAtomKeywords(kw)
    }
    return out
}

; Resolve newest Desktop PLAN_PACK (or gemini-code with PLANS.csv). Empty if none.
Palace_ResolveDesktopPlanPackPath() {
    pathPlanPack := Palace_DesktopNewestCsvOrTxt("PLAN_PACK")
    if (pathPlanPack != "")
        return PackImport_NormalizeDesktopSource(pathPlanPack, "PLAN_PACK.txt")
    newest := ""
    newestTime := 0
    loop files A_Desktop . "\gemini-code*.txt", "F" {
        text := Palace_ReadUtf8(A_LoopFileFullPath)
        if (!InStr(text, "===FILE: PLANS.csv", false) && !InStr(text, "---FILE: PLANS.csv", false))
            continue
        ts := Number(A_LoopFileTimeModified)
        if (ts > newestTime) {
            newestTime := ts
            newest := A_LoopFileFullPath
        }
    }
    if (newest = "")
        return ""
    return PackImport_NormalizeDesktopSource(newest, "PLAN_PACK.txt")
}

; Import Management [L]: PLAN_PACK only.
Palace_ImportPlanPackFromDesktop(path := "", *) {
    global g_PalaceAiFixDir
    Palace_EnsureData()
    isTemp := (path != "" && InStr(path, A_Temp) = 1)
    g_PalaceAiFixDir := isTemp ? A_Temp : ""
    try {
        pathPlanPack := (path != "") ? path : Palace_ResolveDesktopPlanPackPath()
        if (pathPlanPack = "" || !FileExist(pathPlanPack)) {
            ImportMgmt_PlayOutcomeChime(false)
            Palace_Notify("No PLAN_PACK / gemini-code (PLANS.csv) on Desktop", 2800, BANNER_ACCENT_ERROR)
            Palace_ReturnAfterImport()
            return false
        }
        return Palace_ImportPlansFromDesktop(pathPlanPack)
    } finally {
        g_PalaceAiFixDir := ""
    }
}

; Canon ids for a pack's beast rows. A beast row's own id always wins: a later
; re-peg must not overwrite that id with another beast's new canon id.
; Does not mutate the library.
Palace_PlanImportedBeasts(beastRows, palaces, palaceIdRemap, libraryBeasts) {
    out := Map("ok", true, "error", "", "insertable", [], "remap", Map(), "replacePalaceIds", Map())
    if (!IsObject(beastRows) || !beastRows.Length)
        return out
    insertable := []
    replacePalaceIds := Map()
    for r in beastRows {
        r := Palace_NormalizeBeastImportRow(r)
        rawPalaceId := r.Has("palace_id") ? Trim(r["palace_id"]) : ""
        peg := r.Has("peg_code") ? Trim(r["peg_code"]) : ""
        name := r.Has("beast_name") ? Trim(r["beast_name"]) : ""
        packId := r.Has("id") && Trim(r["id"]) != "" ? Trim(r["id"]) : ""
        palaceId := Palace_ResolvePalaceIdRef(rawPalaceId, palaces, palaceIdRemap)
        if (palaceId = "") {
            out["ok"] := false
            out["error"] := "unknown palace_id " . rawPalaceId
                . (packId != "" ? " (" . packId . ")" : "")
            return out
        }
        if (peg = "" || name = "") {
            out["ok"] := false
            out["error"] := "beast missing peg or name"
            . (packId != "" ? " (" . packId . ")" : "")
            return out
        }
        r["palace_id"] := palaceId
        insertable.Push(r)
        replacePalaceIds[palaceId] := true
    }
    surviving := []
    if (IsObject(libraryBeasts)) {
        for b in libraryBeasts {
            pid := b.Has("palace_id") ? b["palace_id"] : ""
            if (!replacePalaceIds.Has(pid))
                surviving.Push(b)
        }
    }
    beastIdRemap := Map()
    planned := []
    for r in insertable {
        palaceId := Trim(r["palace_id"])
        peg := Trim(r["peg_code"])
        name := Trim(r["beast_name"])
        packId := r.Has("id") && Trim(r["id"]) != "" ? Trim(r["id"]) : ""
        id := Palace_CanonBeastId(palaceId, peg)
        if (Palace_IdExists(surviving, id) || Palace_IdExists(planned, id))
            id := Palace_SlugId("BEAST_", peg . "_" . name, surviving)
        if (Palace_IdExists(planned, id))
            id := Palace_SlugId("BEAST_", peg . "_" . name, planned)
        if (packId != "") {
            if (beastIdRemap.Has(packId) && beastIdRemap[packId] != id) {
                out["ok"] := false
                out["error"] := "Beast id " . packId . " is used by two beasts"
                return out
            }
            beastIdRemap[packId] := id
        }
        r["_canonId"] := id
        planned.Push(Map("id", id))
    }
    ; Do not let a new canon id overwrite an earlier beast's pack id.
    for r in insertable {
        id := r["_canonId"]
        if (!beastIdRemap.Has(id))
            beastIdRemap[id] := id
    }
    out["insertable"] := insertable
    out["remap"] := beastIdRemap
    out["replacePalaceIds"] := replacePalaceIds
    return out
}

; One atom per planned beast, resolved through the pack-id remap. Runs before
; the confirm dialog so a bad pack never opens that dialog.
Palace_PreflightAtomCoverage(atomRows, plan) {
    out := Map("ok", true, "error", "")
    if (!IsObject(atomRows) || !atomRows.Length || !plan["insertable"].Length)
        return out
    remap := plan["remap"]
    counts := Map()
    for r in plan["insertable"]
        counts[r["_canonId"]] := 0
    for r in atomRows {
        raw := r.Has("beast_id") ? Trim(r["beast_id"]) : ""
        atomId := r.Has("id") ? Trim(r["id"]) : "?"
        if (raw = "" || !remap.Has(raw)) {
            out["ok"] := false
            out["error"] := "Atom " . atomId . ": unknown beast_id " . raw
            return out
        }
        canon := remap[raw]
        if (!counts.Has(canon)) {
            out["ok"] := false
            out["error"] := "Atom " . atomId . ": beast_id " . raw . " is not a beast in this pack"
            return out
        }
        counts[canon] += 1
    }
    for r in plan["insertable"] {
        n := counts[r["_canonId"]]
        if (n != 1) {
            peg := r.Has("peg_code") ? r["peg_code"] : "?"
            name := r.Has("beast_name") ? r["beast_name"] : ""
            out["ok"] := false
            out["error"] := "Beast [" . peg . "] " . name . " has " . n
                . " atoms; one beast carries one Knowledge Atom"
            return out
        }
    }
    return out
}

; Import Management [P]: mnemonic PALACE packs only (never PLAN_PACK).
Palace_ImportMnemonicsFromDesktop(path := "", *) {
    global g_PalaceAiFixDir
    Palace_EnsureData()
    isTemp := (path != "" && InStr(path, A_Temp) = 1)
    g_PalaceAiFixDir := isTemp ? A_Temp : ""
    pathPalaces := (path != "") ? "" : Palace_ResolveDesktopPalacesPath()
    pathBeasts := (path != "") ? "" : Palace_DesktopNewestCsvOrTxt("PALACE_BEASTS")
    pathAtoms := (path != "") ? "" : Palace_DesktopNewestCsvOrTxt("PALACE_ATOMS")
    pathPack := ""
    packPreview := ""
    palaceRows := []
    beastRows := []
    atomRows := []
    csvNotes := []

    if (pathPalaces = "" && pathBeasts = "" && pathAtoms = "") {
        pathPack := (path != "") ? path : Palace_DesktopNewestPackPath()
        if (pathPack = "" || !FileExist(pathPack)) {
            g_PalaceAiFixDir := ""
            ImportMgmt_PlayOutcomeChime(false)
            Palace_Notify("No PALACE_PACK / PALACE_*.txt|.csv on Desktop", 2800, BANNER_ACCENT_ERROR)
            Palace_ReturnAfterImport(true)
            return false
        }
        split := Palace_SplitPalacePack(pathPack)
        if (!split["ok"]) {
            notes := ""
            if (split.Has("csvNotes") && IsObject(split["csvNotes"]) && split["csvNotes"].Length) {
                for note in split["csvNotes"]
                    notes .= (notes = "" ? "" : "`r`n") . note
            }
            Palace_ReturnAfterImport(Palace_FailAiImport(split["error"], 3200, notes))
            return false
        }
        palaceRows := split["palaces"]
        beastRows := split["beasts"]
        atomRows := split["atoms"]
        packPreview := split["preview"]
        if (split.Has("csvNotes"))
            csvNotes := split["csvNotes"]
    } else {
        if (pathPalaces != "") {
            notesP := []
            palaceRows := Palace_ReadAiImportCsv(pathPalaces, "palace_number", notesP)
            if (!palaceRows.Length)
                palaceRows := Palace_ReadAiImportCsv(pathPalaces, "street_number", notesP)
            for note in notesP
                csvNotes.Push("palaces: " . note)
        }
        if (pathBeasts != "") {
            notesB := []
            beastRows := Palace_ReadAiImportCsv(pathBeasts, "peg_code", notesB)
            for note in notesB
                csvNotes.Push("beasts: " . note)
        }
        if (pathAtoms != "") {
            notesA := []
            atomRows := Palace_ReadAiImportCsv(pathAtoms, "beast_id", notesA)
            for note in notesA
                csvNotes.Push("atoms: " . note)
        }
    }

    if (!palaceRows.Length && !beastRows.Length && !atomRows.Length) {
        summary := Palace_ImportSkipSummary(Map(), csvNotes)
        msg := "No rows found in Desktop PALACE pack"
        if (summary != "")
            msg .= " — " . summary
        notes := ""
        for note in csvNotes
            notes .= (notes = "" ? "" : "`r`n") . note
        Palace_ReturnAfterImport(Palace_FailAiImport(msg, 3200, notes))
        return false
    }

    packCheck := Palace_ValidatePackBeastPacking(palaceRows, beastRows)
    if (!packCheck["ok"]) {
        Palace_ReturnAfterImport(Palace_FailAiImport(packCheck["error"], 4500))
        return false
    }
    atomCheck := Palace_ValidateImportAtoms(atomRows, beastRows)
    if (!atomCheck["ok"]) {
        Palace_ReturnAfterImport(Palace_FailAiImport(atomCheck["error"], 4500))
        return false
    }

    studies := Palace_Load("studies")
    palaces := Palace_Load("palaces")
    beasts := Palace_Load("beasts")
    atoms := Palace_Load("atoms")

    excludeIds := Map()
    excludeBeastIds := Map()
    preferStudy := Map()
    packPalaceIds := Map()
    packBeastIds := Map()
    for r in palaceRows {
        sid := r.Has("study_id") ? Trim(r["study_id"]) : ""
        if (sid != "")
            preferStudy[sid] := true
        pid := r.Has("id") ? Trim(r["id"]) : ""
        if (pid != "")
            packPalaceIds[pid] := true
    }
    for r in beastRows {
        bid := r.Has("id") ? Trim(r["id"]) : ""
        if (bid != "")
            packBeastIds[bid] := true
    }
    excludeLabels := []
    excludeMiss := []
    for ref in Palace_ParsePreviewExcludes(packPreview) {
        kind := ref.Has("kind") ? ref["kind"] : "palace"
        if (kind = "beast") {
            beast := Palace_FindById(beasts, ref["id"])
            if (!IsObject(beast)) {
                excludeMiss.Push("Beast " . ref["id"] . " is not in the library")
                continue
            }
            if (packBeastIds.Has(ref["id"])) {
                excludeLabels.Push("Skip exclude: " . ref["id"] . " is kept by this pack")
                continue
            }
            if (excludeBeastIds.Has(ref["id"]))
                continue
            excludeBeastIds[ref["id"]] := true
            peg := beast.Has("peg_code") ? beast["peg_code"] : "?"
            name := beast.Has("beast_name") ? beast["beast_name"] : ""
            excludeLabels.Push("Delete beast [" . peg . "] " . name . " and its knowledge atom [" . ref["id"] . "]")
            continue
        }
        if (kind = "atom") {
            atom := Palace_FindById(atoms, ref["id"])
            if (!IsObject(atom)) {
                excludeMiss.Push("Knowledge atom " . ref["id"] . " is not in the library")
                continue
            }
            bid := atom.Has("beast_id") ? Trim(atom["beast_id"]) : ""
            beast := bid != "" ? Palace_FindById(beasts, bid) : false
            if (!IsObject(beast)) {
                excludeMiss.Push("Knowledge atom " . ref["id"] . " has no beast")
                continue
            }
            if (packBeastIds.Has(bid)) {
                excludeLabels.Push("Skip exclude: " . ref["id"] . " stays on " . bid . ", which this pack keeps")
                continue
            }
            if (!excludeBeastIds.Has(bid)) {
                excludeBeastIds[bid] := true
                peg := beast.Has("peg_code") ? beast["peg_code"] : "?"
                name := beast.Has("beast_name") ? beast["beast_name"] : ""
                excludeLabels.Push("Delete knowledge atom " . ref["id"] . " by removing beast [" . peg . "] " . name)
            }
            continue
        }
        resolvedId := Palace_ResolveExcludePalaceId(ref, palaces, preferStudy)
        labelNum := ref["num"] != "" ? ref["num"] : "?"
        if (resolvedId = "") {
            excludeMiss.Push("Memory Palace " . labelNum
                . (ref["id"] != "" ? " [" . ref["id"] . "]" : "") . " is not in the library")
            continue
        }
        if (packPalaceIds.Has(resolvedId)) {
            excludeLabels.Push("Skip exclude: " . resolvedId . " is also in this pack")
            continue
        }
        if (excludeIds.Has(resolvedId))
            continue
        excludeIds[resolvedId] := true
        pObj := Palace_FindById(palaces, resolvedId)
        titleP := IsObject(pObj) && pObj.Has("title") ? pObj["title"] : ""
        num := IsObject(pObj) && pObj.Has("palace_number") ? pObj["palace_number"] : labelNum
        excludeLabels.Push("Delete Memory Palace " . num . ": " . titleP . " [" . resolvedId . "]")
    }
    ; Beasts named above can empty a palace the pack did not list. That palace goes too.
    if (excludeBeastIds.Count) {
        left := Map()
        seenPalace := Map()
        for b in beasts {
            pid := b.Has("palace_id") ? Trim(b["palace_id"]) : ""
            bid := b.Has("id") ? Trim(b["id"]) : ""
            if (pid = "")
                continue
            if (!seenPalace.Has(pid)) {
                seenPalace[pid] := true
                left[pid] := 0
            }
            if (bid != "" && excludeBeastIds.Has(bid))
                continue
            if (excludeIds.Has(pid))
                continue
            left[pid] += 1
        }
        for pid, nLeft in left {
            if (nLeft > 0 || packPalaceIds.Has(pid) || excludeIds.Has(pid))
                continue
            excludeIds[pid] := true
            pObj := Palace_FindById(palaces, pid)
            titleP := IsObject(pObj) && pObj.Has("title") ? pObj["title"] : ""
            num := IsObject(pObj) && pObj.Has("palace_number") ? pObj["palace_number"] : "?"
            excludeLabels.Push("Delete Memory Palace " . num . ": " . titleP . " [" . pid . "] — no beasts left")
        }
    }
    if (excludeMiss.Length) {
        msg := "Exclude could not be applied"
        for line in excludeMiss
            msg .= "`n" . line
        Palace_ReturnAfterImport(Palace_FailAiImport(msg, 4500))
        return false
    }

    forwardCheck := Palace_ValidateForwardPull(palaceRows, beastRows, palaces, beasts, excludeIds)
    if (!forwardCheck["ok"]) {
        Palace_ReturnAfterImport(Palace_FailAiImport(forwardCheck["error"], 4500))
        return false
    }

    labels := []
    if (packPreview != "") {
        labels.Push("--- Human PREVIEW ---")
        for line in StrSplit(StrReplace(StrReplace(packPreview, "`r`n", "`n"), "`r", "`n"), "`n")
            labels.Push(line)
        labels.Push("--- Import rows ---")
    }
    if (excludeLabels.Length) {
        labels.Push("--- Exclude (delete) (" . excludeIds.Count . ") ---")
        for line in excludeLabels
            labels.Push(line)
    }
    if (csvNotes.Length) {
        labels.Push("--- CSV warnings ---")
        for note in csvNotes
            labels.Push(note)
    }
    studiesPreview := studies
    palacesPreview := Palace_ShallowCopyRows(palaces)
    palaceIdRemapPreview := Map()
    nPalaceOk := 0
    if (palaceRows.Length) {
        labels.Push("--- Palaces (" . palaceRows.Length . ") ---")
        for r in palaceRows {
            resolved := Palace_ResolvePalaceImportRow(r, studiesPreview, &palacesPreview)
            if (!resolved["ok"]) {
                labels.Push("Skip: " . resolved["skip"])
                continue
            }
            nPalaceOk += 1
            packPalaceId := resolved.Has("packId") ? Trim(resolved["packId"]) : ""
            if (packPalaceId != "" && packPalaceId != resolved["id"])
                palaceIdRemapPreview[packPalaceId] := resolved["id"]
            palaceIdRemapPreview[resolved["id"]] := resolved["id"]
            studyName := resolved.Has("studyId") && resolved["studyId"] != ""
                ? Palace_StudyTitle(resolved["studyId"]) : "?"
            labels.Push("Memory Palace " . resolved["num"] . ": " . resolved["title"]
                . " [" . resolved["id"] . "] @ " . studyName)
        }
    }
    if (beastRows.Length) {
        labels.Push("--- Beasts (" . beastRows.Length . ") ---")
        for r in beastRows {
            r := Palace_NormalizeBeastImportRow(r)
            labels.Push("[" . (r.Has("peg_code") ? r["peg_code"] : "?") . "] "
            . (r.Has("beast_name") ? r["beast_name"] : "")
            . " @ " . (r.Has("palace_id") ? r["palace_id"] : "?"))
        }
    }
    if (atomRows.Length) {
        labels.Push("--- Atoms (" . atomRows.Length . ") ---")
        for r in atomRows {
            lab := (r.Has("kind") ? r["kind"] : "?") . " · "
            . (r.Has("zone") ? r["zone"] : "") . " · "
            . (r.Has("concept") ? SubStr(r["concept"], 1, 50)
                : (r.Has("context") ? SubStr(r["context"], 1, 50) : ""))
            labels.Push(lab)
        }
    }

    title := "Import pack?  "
        . palaceRows.Length . " palace(s)  ·  "
        . beastRows.Length . " beast(s)  ·  "
        . atomRows.Length . " atom(s)"
    if (excludeIds.Count)
        title .= "  ·  delete " . excludeIds.Count . " palace(s)"
    if (excludeBeastIds.Count)
        title .= "  ·  delete " . excludeBeastIds.Count . " beast(s)"
    ; Every rejection that sends an AI fix happens before the confirm dialog.
    if (beastRows.Length) {
        linkPlan := Palace_PlanImportedBeasts(beastRows, palacesPreview, palaceIdRemapPreview, beasts)
        if (!linkPlan["ok"]) {
            Palace_ReturnAfterImport(Palace_FailAiImport(linkPlan["error"], 4500))
            return false
        }
        if (atomRows.Length) {
            cover := Palace_PreflightAtomCoverage(atomRows, linkPlan)
            if (!cover["ok"]) {
                Palace_ReturnAfterImport(Palace_FailAiImport(cover["error"], 4500))
                return false
            }
        }
    } else if (atomRows.Length) {
        Palace_ReturnAfterImport(Palace_FailAiImport("Atoms with no beasts in this pack", 4500))
        return false
    } else if (!nPalaceOk) {
        Palace_ReturnAfterImport(Palace_FailAiImport("0 imported — no palace or beast rows could be applied", 3500))
        return false
    }
    if (!Palace_ImportConfirmPreview(title, labels)) {
        try ShowCenteredOverlay_Utils("Import cancelled — no data written", 2800, BANNER_ACCENT_INFO)
        catch {
            Palace_Notify("Import cancelled — no data written", 2800, BANNER_ACCENT_INFO)
        }
        ; Do not launch Palace on cancel (avoids “app opened with no import”).
        return false
    }

    nPalaces := 0
    lastAddedPalaceStudyId := ""
    nBeasts := 0
    nAtoms := 0
    nExcluded := 0
    palaceIdRemap := Map()
    beastIdRemap := Map()
    syncStudyIds := Map()
    skipCounts := Map()

    ; --- Palaces: upsert by id / title; auto-assign palace_number when needed ---
    for r in palaceRows {
        resolved := Palace_ResolvePalaceImportRow(r, studies, &palaces)
        if (!resolved["ok"]) {
            Palace_ImportNoteSkip(skipCounts, resolved["skip"])
            continue
        }
        studyId := resolved["studyId"]
        titleP := resolved["title"]
        num := resolved["num"]
        id := resolved["id"]
        packPalaceId := resolved.Has("packId") ? Trim(resolved["packId"]) : ""
        if (packPalaceId != "" && packPalaceId != id)
            palaceIdRemap[packPalaceId] := id
        palaceIdRemap[id] := id
        rowIn := resolved["row"]
        img := rowIn.Has("image_rel_path") ? Trim(rowIn["image_rel_path"]) : ""
        if (img != "") {
            absImg := Palace_ResolveImagePath(img)
            if (absImg = "" || !FileExist(absImg))
                img := ""
        }
        promptIn := rowIn.Has("image_prompt") ? Trim(rowIn["image_prompt"]) : ""
        existing := resolved["existing"]
        if (IsObject(existing)) {
            existing["study_id"] := studyId
            existing["palace_number"] := num
            existing["title"] := titleP
            nameIn := rowIn.Has("mnemonic_name") ? Trim(rowIn["mnemonic_name"]) : ""
            if (nameIn != "")
                existing["mnemonic_name"] := nameIn
            if (rowIn.Has("character_name") && Trim(rowIn["character_name"]) != "")
                existing["character_name"] := rowIn["character_name"]
            if (rowIn.Has("depth_slots_used") && Trim(rowIn["depth_slots_used"]) != "")
                existing["depth_slots_used"] := rowIn["depth_slots_used"]
            if (promptIn != "")
                existing["image_prompt"] := promptIn
            if (img != "")
                existing["image_rel_path"] := img
            if (existing.Has("_import_stub"))
                existing.Delete("_import_stub")
            syncStudyIds[studyId] := true
            nPalaces += 1
        } else {
            ; Stub already pushed by Resolve — fill real fields (or replace stub).
            stub := Palace_FindById(palaces, id)
            if (IsObject(stub)) {
                stub["study_id"] := studyId
                stub["palace_number"] := num
                stub["title"] := titleP
                stub["mnemonic_name"] := rowIn.Has("mnemonic_name") ? Trim(rowIn["mnemonic_name"]) : ""
                stub["character_name"] := rowIn.Has("character_name") ? rowIn["character_name"] : ""
                stub["image_rel_path"] := img
                stub["depth_slots_used"] := rowIn.Has("depth_slots_used") ? rowIn["depth_slots_used"] : "0"
                stub["image_prompt"] := promptIn
                if (stub.Has("_import_stub"))
                    stub.Delete("_import_stub")
            } else {
                palaces.Push(Map(
                    "id", id,
                    "study_id", studyId,
                    "palace_number", num,
                    "title", titleP,
                    "mnemonic_name", rowIn.Has("mnemonic_name") ? Trim(rowIn["mnemonic_name"]) : "",
                    "character_name", rowIn.Has("character_name") ? rowIn["character_name"] : "",
                    "image_rel_path", img,
                    "depth_slots_used", rowIn.Has("depth_slots_used") ? rowIn["depth_slots_used"] : "0",
                    "image_prompt", promptIn
                ))
            }
            syncStudyIds[studyId] := true
            lastAddedPalaceStudyId := studyId
            nPalaces += 1
        }
    }

    ; Strip any leftover preview stubs (should not remain after create fill)
    cleanedPalaces := []
    for p in palaces {
        if (p.Has("_import_stub"))
            continue
        cleanedPalaces.Push(p)
    }
    palaces := cleanedPalaces

    ; Delete excluded palaces and beasts before the pack rows are inserted,
    ; so a moved knowledge atom keeps its id instead of being minted again.
    if (excludeIds.Count || excludeBeastIds.Count) {
        for pid, _ in excludeIds {
            pObj := Palace_FindById(palaces, pid)
            if (IsObject(pObj) && pObj.Has("study_id") && Trim(pObj["study_id"]) != "")
                syncStudyIds[pObj["study_id"]] := true
        }
        nExcluded := Palace_ApplyPreviewExcludes(&palaces, &beasts, &atoms, excludeIds, excludeBeastIds, packPalaceIds)
    }

    ; --- Beasts: wipe only palaces with at least one insertable row; remap colliding ids ---
    priorBeastNotes := Map()
    for b in beasts {
        if (b.Has("id") && b.Has("beast_notes") && Trim(b["beast_notes"]) != "")
            priorBeastNotes[b["id"]] := b["beast_notes"]
    }
    replacePalaceIds := Map()
    if (beastRows.Length) {
        linkPlan := Palace_PlanImportedBeasts(beastRows, palaces, palaceIdRemap, beasts)
        if (!linkPlan["ok"]) {
            Palace_ReturnAfterImport(Palace_FailAiImport(linkPlan["error"], 4500))
            return false
        }
        insertable := linkPlan["insertable"]
        beastIdRemap := linkPlan["remap"]
        replacePalaceIds := linkPlan["replacePalaceIds"]
        if (replacePalaceIds.Count) {
            removeBeastIds := Map()
            for b in beasts {
                if (replacePalaceIds.Has(b["palace_id"]))
                    removeBeastIds[b["id"]] := true
            }
            newAtoms := []
            for a in atoms {
                if (!removeBeastIds.Has(a["beast_id"]))
                    newAtoms.Push(a)
            }
            atoms := newAtoms
            newBeasts := []
            for b in beasts {
                if (!replacePalaceIds.Has(b["palace_id"]))
                    newBeasts.Push(b)
            }
            beasts := newBeasts
        }
        for r in insertable {
            palaceId := Trim(r["palace_id"])
            peg := Trim(r["peg_code"])
            name := Trim(r["beast_name"])
            packId := r.Has("id") && Trim(r["id"]) != "" ? Trim(r["id"]) : ""
            id := r["_canonId"]
            keptNotes := r.Has("beast_notes") ? r["beast_notes"] : ""
            if (Trim(keptNotes) = "" && priorBeastNotes.Has(id))
                keptNotes := priorBeastNotes[id]
            if (Trim(keptNotes) = "" && packId != "" && priorBeastNotes.Has(packId))
                keptNotes := priorBeastNotes[packId]
            beasts.Push(Map(
                "id", id,
                "palace_id", palaceId,
                "peg_code", peg,
                "beast_name", name,
                "beast_source", r.Has("beast_source") ? r["beast_source"] : "",
                "sensory_channel", r.Has("sensory_channel") ? r["sensory_channel"] : "",
                "is_smashed", "0",
                "sort_order", r.Has("sort_order") ? r["sort_order"] : "1",
                "beast_notes", keptNotes
            ))
            sid := Palace_StudyIdForPalace(palaceId)
            if (sid != "")
                syncStudyIds[sid] := true
            nBeasts += 1
        }
    }

    ; --- Atoms: validate groups first; wipe+insert only for groups that pass ---
    if (atomRows.Length) {
        usedAtomIds := Map()
        scratchAtoms := []
        for a in atoms {
            usedAtomIds[a["id"]] := true
            scratchAtoms.Push(a)
        }
        pendingByBeast := Map()
        for r in atomRows {
            rawBeastId := r.Has("beast_id") ? Trim(r["beast_id"]) : ""
            beastId := Palace_ResolveBeastIdRef(rawBeastId, beasts, beastIdRemap)
            if (beastId = "") {
                Palace_ImportNoteSkip(skipCounts, "unknown beast_id " . rawBeastId)
                Palace_Notify("Skip atom: unknown beast_id " . rawBeastId, 2200, BANNER_ACCENT_ERROR)
                continue
            }
            kind := "single"
            id := r.Has("id") && Trim(r["id"]) != "" ? Trim(r["id"]) : ""
            if (id = "" || usedAtomIds.Has(id))
                id := Palace_NextId("ATOM_", scratchAtoms, 4)
            usedAtomIds[id] := true
            scratchAtoms.Push(Map("id", id))
            concept := r.Has("concept") ? r["concept"] : (r.Has("context") ? r["context"] : "")
            story := r.Has("story") ? r["story"] : (r.Has("narrative") ? r["narrative"] : "")
            keywords := Palace_NormalizeAtomKeywords(r.Has("keywords") ? r["keywords"] : "")
            row := Map(
                "id", id,
                "beast_id", beastId,
                "kind", kind,
                "zone", "",
                "zone_label", "",
                "concept", concept,
                "keywords", keywords,
                "note", r.Has("note") ? r["note"] : (r.Has("quote") ? r["quote"] : ""),
                "story", story,
                "ipa", r.Has("ipa") ? r["ipa"] : "",
                "sort_order", r.Has("sort_order") ? r["sort_order"] : "1",
                "character", r.Has("character") ? r["character"] : "",
                "justification", r.Has("justification") ? r["justification"] : ""
            )
            if (!pendingByBeast.Has(beastId))
                pendingByBeast[beastId] := []
            pendingByBeast[beastId].Push(row)
        }
        okBeastIds := Map()
        for beastId, proposed in pendingByBeast {
            err := Palace_ValidateBeastAtoms(beastId, proposed)
            if (err != "") {
                Palace_ImportNoteSkip(skipCounts, "atoms " . beastId . ": " . err)
                Palace_Notify("Skip atoms for " . beastId . ": " . err, 2800, BANNER_ACCENT_ERROR)
                continue
            }
            okBeastIds[beastId] := true
        }
        if (okBeastIds.Count) {
            kept := []
            for a in atoms {
                if (!okBeastIds.Has(a["beast_id"]))
                    kept.Push(a)
            }
            atoms := kept
            for beastId, proposed in pendingByBeast {
                if (!okBeastIds.Has(beastId))
                    continue
                for row in proposed {
                    atoms.Push(row)
                    nAtoms += 1
                    sid := Palace_StudyIdForBeast(beastId)
                    if (sid != "")
                        syncStudyIds[sid] := true
                }
            }
        }
    }

    ; Orphan guard: replaced palace has beasts but 0 atoms after a pack that included atom rows.
    if (replacePalaceIds.Count && atomRows.Length) {
        for palaceId, _ in replacePalaceIds {
            beastIdsOnPalace := Map()
            nB := 0
            for b in beasts {
                if (b.Has("palace_id") && b["palace_id"] = palaceId) {
                    beastIdsOnPalace[b["id"]] := true
                    nB += 1
                }
            }
            nA := 0
            for a in atoms {
                if (a.Has("beast_id") && beastIdsOnPalace.Has(a["beast_id"]))
                    nA += 1
            }
            if (nB > 0 && nA = 0) {
                label := palaceId
                pObj := Palace_FindById(palaces, palaceId)
                if (IsObject(pObj) && pObj.Has("palace_number"))
                    label := "palace " . pObj["palace_number"] . " (" . palaceId . ")"
                msg := label . ": " . nB . " beasts, 0 atoms — beast_id mismatch"
                Palace_ImportNoteSkip(skipCounts, msg)
                Palace_Notify(msg, 3500, BANNER_ACCENT_ERROR)
            }
        }
    }

    ; Reject before any save. The confirm dialog already required these checks;
    ; this is the same gate if a row still fails while applying.
    if (nPalaces + nBeasts + nAtoms + nExcluded = 0) {
        summary := Palace_ImportSkipSummary(skipCounts, csvNotes)
        msg := "0 imported — Desktop files kept"
        if (summary != "")
            msg .= " — " . summary
        notes := ""
        for note in csvNotes
            notes .= (notes = "" ? "" : "`r`n") . note
        Palace_ReturnAfterImport(Palace_FailAiImport(msg, 3500, notes))
        return false
    }
    if (atomRows.Length && nBeasts > 0 && nAtoms < nBeasts && replacePalaceIds.Count) {
        summary := Palace_ImportSkipSummary(skipCounts, csvNotes)
        msg := (nAtoms = 0)
            ? "Beasts imported with 0 atoms — Desktop pack kept"
            : "Partial atoms: " . nAtoms . " of " . nBeasts . " beasts — Desktop pack kept"
        if (summary != "")
            msg .= " — " . summary
        Palace_ReturnAfterImport(Palace_FailAiImport(msg, 4000, notes))
        return false
    }

    if (nPalaces || nExcluded)
        Palace_Save("palaces", palaces)
    if (nBeasts || nExcluded || excludeBeastIds.Count) {
        Palace_Save("beasts", beasts)
        Palace_Save("atoms", atoms)
    } else if (nAtoms) {
        Palace_Save("atoms", atoms)
    }

    ; Force the Python web server to drop its CSV cache so the next SPA read cannot
    ; overwrite our freshly written rows with a stale in-memory tree.
    Palace_InvalidateServerCache()

    ; Verify the CSV rows we just wrote are actually on disk (catches silent
    ; Google-Drive / permission failures without waiting for the SPA).
    savedPalaces := Palace_Load("palaces")
    savedBeasts := Palace_Load("beasts")
    savedAtoms := Palace_Load("atoms")
    if (savedPalaces.Length != palaces.Length
        || savedBeasts.Length != beasts.Length
        || savedAtoms.Length != atoms.Length) {
        msg := "Import verification failed: CSV row count mismatch after save."
            . " P: " . palaces.Length . "→" . savedPalaces.Length
            . " B: " . beasts.Length . "→" . savedBeasts.Length
            . " A: " . atoms.Length . "→" . savedAtoms.Length
            . " — Desktop files kept"
        ImportMgmt_PlayOutcomeChime(false)
        Palace_Notify(msg, 5000, BANNER_ACCENT_ERROR)
        Palace_ReturnAfterImport()
        return false
    }

    if (lastAddedPalaceStudyId != "") {
        try Palace_SetSetting("General", "LastStudyId", lastAddedPalaceStudyId)
        catch {
        }
    }

    g_PalaceAiFixDir := ""
    if (pathPack != "")
        Palace_ArchiveImported(pathPack)
    else {
        if (pathPalaces != "")
            Palace_ArchiveImported(pathPalaces)
        if (pathBeasts != "")
            Palace_ArchiveImported(pathBeasts)
        if (pathAtoms != "")
            Palace_ArchiveImported(pathAtoms)
    }

    syncIds := []
    for sid, _ in syncStudyIds
        syncIds.Push(sid)
    ; Practice export used to be the only Quick Recall trigger, and only after
    ; that export succeeded. Import always refreshes Quick Recall itself.
    if (syncIds.Length)
        Palace_SyncPracticeMd(syncIds, "", false)
    qrIds := []
    qrSeen := Map()
    for _, canonId in palaceIdRemap {
        id := Trim(String(canonId))
        if (id != "" && !qrSeen.Has(id) && IsObject(Palace_FindById(palaces, id))) {
            qrSeen[id] := true
            qrIds.Push(id)
        }
    }
    for palaceId, _ in replacePalaceIds {
        id := Trim(String(palaceId))
        if (id != "" && !qrSeen.Has(id) && IsObject(Palace_FindById(palaces, id))) {
            qrSeen[id] := true
            qrIds.Push(id)
        }
    }
    if (!Palace_SyncQuickRecallMd(false, qrIds))
        Palace_Notify("Quick Recall was not updated", 2800, BANNER_ACCENT_ERROR)
    ; Point StudyLink practice (A4) at this study's practice MD on GitHub so
    ; MacroDroid Get Practice opens it (Favorite A3 untouched).
    if (syncIds.Length) {
        if (!Palace_PushPracticeMdLink(syncIds))
            Palace_Notify("Practice study link was not updated", 2800, BANNER_ACCENT_ERROR)
    }
    ; SPA thumbs are keyed by beast id in the JSON catalog, and also computed
    ; from peg + name on each /api/state read. Rebuild before {F5} so a reload
    ; still matches new ids if the page is on an older script.
    if (nBeasts || nExcluded || excludeBeastIds.Count) {
        if (!Palace_RebuildBeastThumbManifest())
            Palace_Notify("Beast icon catalog was not rebuilt", 2800, BANNER_ACCENT_ERROR)
    }
    doneMsg := "Imported " . nPalaces . " palace(s), " . nBeasts . " beast(s), " . nAtoms . " atom(s)"
    if (nExcluded)
        doneMsg .= ", deleted " . nExcluded . " palace(s)"
    Palace_Notify(doneMsg, 2800, BANNER_ACCENT_SUCCESS)
    Palace_FinishImportSuccess()
    return true
}

Palace_PalacesMissingImage() {
    palaces := Palace_Load("palaces")
    missing := []
    for p in palaces {
        pid := Trim(p.Has("id") ? p["id"] : "")
        if (pid = "" || InStr(pid, "PALACE_") != 1)
            continue
        img := Trim(p.Has("image_rel_path") ? p["image_rel_path"] : "")
        abs := (img = "") ? "" : Palace_ResolveImagePath(img)
        if (abs = "" || !FileExist(abs))
            missing.Push(p)
    }
    ; Sort by study title then palace_number
    loop {
        swapped := false
        i := 1
        while (i < missing.Length) {
            a := missing[i]
            b := missing[i + 1]
            sa := StrLower(Palace_StudyTitle(a.Has("study_id") ? a["study_id"] : ""))
            sb := StrLower(Palace_StudyTitle(b.Has("study_id") ? b["study_id"] : ""))
            na := 0
            nb := 0
            try na := Integer(a.Has("palace_number") ? a["palace_number"] : 0)
            catch {
            }
            try nb := Integer(b.Has("palace_number") ? b["palace_number"] : 0)
            catch {
            }
            if (StrCompare(sa, sb) > 0 || (sa = sb && na > nb)) {
                missing[i] := b
                missing[i + 1] := a
                swapped := true
            }
            i += 1
        }
        if (!swapped)
            break
    }
    return missing
}

; Returns selected palace Map, or false if cancelled / empty.
Palace_PickPalaceMissingImage() {
    global g_PalaceGui
    missing := Palace_PalacesMissingImage()
    if (!missing.Length)
        return false
    owner := ""
    try {
        if (IsObject(g_PalaceGui))
            owner := " +Owner" . g_PalaceGui.Hwnd
    } catch {
        owner := ""
    }
    Palace_DialogsBegin()
    g := Gui("+AlwaysOnTop +ToolWindow" . owner, "Attach image — palaces without image")
    g.SetFont("s10", "Segoe UI")
    g.Add("Text", "w560", "Select a Memory Palace (Study · # · Name). Enter / double-click confirms.")
    lv := g.Add("ListView", "w560 h320 Grid", ["Study", "#", "Name"])
    try Palace_StyleDarkListView(lv)
    catch {
    }
    for p in missing {
        studyLab := Palace_StudyTitle(p.Has("study_id") ? p["study_id"] : "")
        num := p.Has("palace_number") ? p["palace_number"] : ""
        title := p.Has("title") ? p["title"] : ""
        lv.Add("", studyLab, num, title)
    }
    lv.ModifyCol(1, 180)
    lv.ModifyCol(2, 50)
    lv.ModifyCol(3, 300)
    if (missing.Length > 0)
        lv.Modify(1, "Select Focus Vis")
    chosen := false
    PickOk(*) {
        row := lv.GetNext()
        if (!row || row > missing.Length)
            return
        chosen := missing[row]
        g.Destroy()
    }
    g.Add("Button", "y+8 w100 Default", "OK").OnEvent("Click", PickOk)
    g.Add("Button", "x+8 w100", "Cancel").OnEvent("Click", (*) => g.Destroy())
    g.OnEvent("Escape", (*) => g.Destroy())
    lv.OnEvent("DoubleClick", PickOk)
    g.Show()
    try lv.Focus()
    catch {
    }
    try WinWaitClose("ahk_id " g.Hwnd)
    catch {
    }
    Palace_DialogsEnd()
    return chosen
}

Palace_LastPalaceForQuickImage() {
    lastStudy := Trim(Palace_Setting("General", "LastStudyId", ""))
    palaces := Palace_Load("palaces")
    best := Palace_PickHighestPalace(palaces, lastStudy)
    if (!IsObject(best) && lastStudy != "")
        best := Palace_PickHighestPalace(palaces, "")
    return best
}

Palace_PickHighestPalace(palaces, studyId) {
    best := false
    bestNum := -1
    bestId := ""
    for p in palaces {
        if (studyId != "" && p["study_id"] != studyId)
            continue
        try
            num := Integer(p["palace_number"])
        catch
            continue
        pid := p.Has("id") ? p["id"] : ""
        if (num > bestNum || (num = bestNum && pid > bestId)) {
            best := p
            bestNum := num
            bestId := pid
        }
    }
    return best
}

; Copy src image onto palace's canonical practice path and update palaces.csv.
; Returns {ok: true, rel: "..."} or {ok: false, err: "..."}.
Palace_AttachImageFileToPalace(palace, src) {
    if (!IsObject(palace) || Trim(src) = "" || !FileExist(src))
        return { ok: false, err: "Invalid palace or image file" }
    studies := Palace_Load("studies")
    study := Palace_FindById(studies, palace["study_id"])
    if (!IsObject(study))
        return { ok: false, err: "Study missing for palace" }
    slug := Trim(study["notes_rel_path"])
    if (slug = "")
        return { ok: false, err: "Study has no notes path" }
    SplitPath(src, , , &ext)
    ext := StrLower(Trim(ext))
    if (ext = "")
        ext := "png"
    slugNorm := StrReplace(slug, "\", "/")
    rel := "practice/images/" . slugNorm . "/" . palace["palace_number"] . "." . ext
    practiceDestDir := Palace_PracticeDir() . "\images\" . StrReplace(slugNorm, "/", "\")
    if (!DirExist(practiceDestDir)) {
        try DirCreate(practiceDestDir)
        catch {
            return { ok: false, err: "Could not create practice images folder" }
        }
    }
    absDest := practiceDestDir . "\" . palace["palace_number"] . "." . ext
    try FileCopy(src, absDest, 1)
    catch as e {
        return { ok: false, err: "Copy failed: " . e.Message }
    }
    palaces := Palace_Load("palaces")
    existing := Palace_FindById(palaces, palace["id"])
    if (!IsObject(existing))
        return { ok: false, err: "Palace row vanished" }
    existing["image_rel_path"] := rel
    Palace_Save("palaces", palaces)
    Palace_AfterDataWriteRefreshUi()
    Palace_SyncPracticeMd([palace["study_id"]])
    return { ok: true, rel: rel }
}

; [Q] Pick a palace without image, then copy newest Desktop PNG/JPG onto it.
Palace_QuickAttachDesktopImage(*) {
    Palace_EnsureData()
    if (!Palace_PalacesMissingImage().Length) {
        ImportMgmt_PlayOutcomeChime(false)
        Palace_Notify("All Memory Palaces already have an image", 2500, BANNER_ACCENT_ERROR)
        return false
    }
    palace := Palace_PickPalaceMissingImage()
    if (!IsObject(palace))
        return false
    src := Palace_DesktopNewestImage()
    if (src = "") {
        ImportMgmt_PlayOutcomeChime(false)
        Palace_Notify("No PNG/JPG on Desktop", 2200, BANNER_ACCENT_ERROR)
        return false
    }
    result := Palace_AttachImageFileToPalace(palace, src)
    if (!result.ok) {
        ImportMgmt_PlayOutcomeChime(false)
        Palace_Notify(result.err, 2800, BANNER_ACCENT_ERROR)
        return false
    }
    if (FileExist(src)) {
        try FileRecycle(src)
        catch {
        }
    }
    ImportMgmt_PlayOutcomeChime(true)
    Palace_Notify("Attached image → " . palace["title"] . " (" . result.rel . ")", 2800, BANNER_ACCENT_SUCCESS)
    return true
}

; --- Study plan pack import (PLAN_PACK.txt) ---

Palace_WriteTempCsvFromSection(body) {
    tmp := A_Temp . "\palace_plan_import_" . A_TickCount . ".csv"
    Palace_WriteUtf8(tmp, body)
    return tmp
}

Palace_WritePlanAiFix(errorMsg, extraNotes := "") {
    errorMsg := Trim(errorMsg)
    if (errorMsg = "")
        errorMsg := "PLAN_PACK rejected"
    body := "The Desktop study plan importer rejected my last PLAN_PACK. Fix and re-deliver.`r`n`r`n"
        . "IMPORT ERROR`r`n"
        . errorMsg . "`r`n`r`n"
    if (Trim(extraNotes) != "")
        body .= "EXTRA NOTES`r`n" . Trim(extraNotes) . "`r`n`r`n"
    body .= "WHAT YOU MUST DO`r`n"
        . "- Re-emit one complete, valid PLAN_PACK.txt with ===FILE: PLANS.csv=== and ===FILE: PLAN_ITEMS.csv=== sections.`r`n"
        . "- Optional section: ===FILE: PLAN_RESOURCES.csv===.`r`n"
        . "- Ensure headers and fields match expected plan columns.`r`n`r`n"
        . "DELIVERY RULES (mandatory)`r`n"
        . "- Deliver one complete PLAN_PACK.txt.`r`n"
        . "- Never claim you saved to Desktop / disk. I save the file myself.`r`n"
        . "- Re-deliver using the exact canonical filename (PLAN_PACK.txt).`r`n"
        . "- Never add updated, corrected, v2, or similar suffixes.`r`n`r`n"
        . "After you fix it, I will save PLAN_PACK.txt to Desktop and run Import Management [L] again.`r`n"
    path := A_Desktop . "\PACK_AI_FIX.txt"
    try {
        Palace_WriteUtf8(path, body)
        return path
    } catch {
        return ""
    }
}

Palace_FailPlanAiImport(errorMsg, notifyMs := 3200, extraNotes := "") {
    path := Palace_WritePlanAiFix(errorMsg, extraNotes)
    if (path != "")
        return ImportMgmt_OnAiFixReady(path, "PACK_AI_FIX.txt")
    ms := notifyMs < 5000 ? 5000 : notifyMs
    ImportMgmt_PlayOutcomeChime(false)
    Palace_Notify(errorMsg, ms, BANNER_ACCENT_ERROR)
    try ImportMgmt_CloseIfOpen()
    catch {
    }
    return false
}

Palace_ImportPlansFromDesktop(pathPack) {
    text := Palace_NormalizePackText(Palace_ReadUtf8(pathPack))
    if (text = "") {
        Palace_ReturnAfterImport(Palace_FailPlanAiImport("Empty PLAN_PACK", 2200))
        return false
    }
    plansBody := Palace_ExtractPackFileSection(text, "PLANS.csv")
    itemsBody := Palace_ExtractPackFileSection(text, "PLAN_ITEMS.csv")
    resBody := Palace_ExtractPackFileSection(text, "PLAN_RESOURCES.csv")
    if (plansBody = "" || itemsBody = "") {
        Palace_ReturnAfterImport(Palace_FailPlanAiImport("PLAN_PACK needs PLANS.csv + PLAN_ITEMS.csv sections", 3000))
        return false
    }
    tmpP := Palace_WriteTempCsvFromSection(plansBody)
    tmpI := Palace_WriteTempCsvFromSection(itemsBody)
    planRows := Palace_ReadAiImportCsv(tmpP, "study_id")
    itemRows := Palace_ReadAiImportCsv(tmpI, "plan_id")
    resRows := []
    if (resBody != "") {
        tmpR := Palace_WriteTempCsvFromSection(resBody)
        resRows := Palace_ReadAiImportCsv(tmpR, "plan_id")
        try FileDelete(tmpR)
        catch {
        }
    }
    try FileDelete(tmpP)
    catch {
    }
    try FileDelete(tmpI)
    catch {
    }

    if (!planRows.Length) {
        Palace_ReturnAfterImport(Palace_FailPlanAiImport("No plan rows in PLAN_PACK", 2200))
        return false
    }

    preview := Palace_ExtractPackPreview(text)
    labels := []
    if (preview != "") {
        labels.Push("--- Human PREVIEW ---")
        for line in StrSplit(StrReplace(StrReplace(preview, "`r`n", "`n"), "`r", "`n"), "`n")
            labels.Push(line)
        labels.Push("--- Import rows ---")
    }
    labels.Push("--- Plans (" . planRows.Length . ") ---")
    for r in planRows
        labels.Push((r.Has("id") ? r["id"] : "?") . " · " . (r.Has("title") ? r["title"] : "")
        . " @ " . (r.Has("study_id") ? r["study_id"] : "?"))
    labels.Push("--- Items (" . itemRows.Length . ") ---")
    nShow := 0
    for r in itemRows {
        if (nShow >= 40) {
            labels.Push("… +" . (itemRows.Length - nShow) . " more")
            break
        }
        labels.Push((r.Has("section_path") ? r["section_path"] : "?") . " · "
        . SubStr(r.Has("text") ? r["text"] : "", 1, 60))
        nShow += 1
    }
    if (resRows.Length)
        labels.Push("--- Resources (" . resRows.Length . ") ---")
    if (!Palace_ImportConfirmPreview("Import PLAN_PACK", labels)) {
        try ShowCenteredOverlay_Utils("Import cancelled — no data written", 2800, BANNER_ACCENT_INFO)
        catch {
            Palace_Notify("Import cancelled — no data written", 2800, BANNER_ACCENT_INFO)
        }
        return false
    }

    studies := Palace_Load("studies")
    plans := Palace_Load("plans")
    items := Palace_Load("plan_items")
    resources := Palace_Load("plan_resources")
    syncIds := []
    nPlans := 0
    nItems := 0

    for pr in planRows {
        studyId := pr.Has("study_id") ? Trim(pr["study_id"]) : ""
        if (studyId = "" || !Palace_FindById(studies, studyId)) {
            Palace_Notify("Skip plan: unknown study_id " . studyId, 2500, BANNER_ACCENT_ERROR)
            continue
        }
        packPlanId := pr.Has("id") ? Trim(pr["id"]) : ""
        ; Replace existing active plan for this study
        oldIds := Map()
        keptPlans := []
        for p in plans {
            if (p["study_id"] = studyId) {
                oldIds[p["id"]] := true
            } else {
                keptPlans.Push(p)
            }
        }
        plans := keptPlans
        keptItems := []
        for it in items {
            if (!oldIds.Has(it["plan_id"]))
                keptItems.Push(it)
        }
        items := keptItems
        keptRes := []
        for r in resources {
            if (!oldIds.Has(r["plan_id"]))
                keptRes.Push(r)
        }
        resources := keptRes

        planId := packPlanId != "" ? packPlanId : Palace_NextId("PLAN_", plans, 4)
        if (Palace_FindById(plans, planId))
            planId := Palace_NextId("PLAN_", plans, 4)
        plans.Push(Map(
            "id", planId,
            "study_id", studyId,
            "title", pr.Has("title") ? Trim(pr["title"]) : "Study Plan",
            "sort_order", pr.Has("sort_order") ? pr["sort_order"] : "1",
            "active", pr.Has("active") ? pr["active"] : "1"
        ))
        nPlans += 1
        syncIds.Push(studyId)

        packIdToReal := Map()
        if (packPlanId != "")
            packIdToReal[packPlanId] := planId
        packIdToReal[planId] := planId

        for ir in itemRows {
            pid := ir.Has("plan_id") ? Trim(ir["plan_id"]) : ""
            if (pid = "")
                continue
            if (packIdToReal.Has(pid))
                pid := packIdToReal[pid]
            else if (pid != planId && packPlanId != "" && pid = packPlanId)
                pid := planId
            else if (pid != planId)
                continue
            iid := ir.Has("id") && Trim(ir["id"]) != "" ? Trim(ir["id"]) : Palace_NextId("PITEM_", items, 4)
            if (Palace_FindById(items, iid))
                iid := Palace_NextId("PITEM_", items, 4)
            checked := ir.Has("checked") ? Trim(ir["checked"]) : "0"
            if (checked = "true" || checked = "yes" || checked = "x" || checked = "✅")
                checked := "1"
            if (checked != "1")
                checked := "0"
            items.Push(Map(
                "id", iid,
                "plan_id", planId,
                "section_path", ir.Has("section_path") ? Trim(ir["section_path"]) : "Backlog",
                "text", ir.Has("text") ? Trim(ir["text"]) : "",
                "checked", checked,
                "sort_order", ir.Has("sort_order") ? ir["sort_order"] : String(nItems + 1)
            ))
            nItems += 1
        }
        for rr in resRows {
            pid := rr.Has("plan_id") ? Trim(rr["plan_id"]) : ""
            if (packIdToReal.Has(pid))
                pid := packIdToReal[pid]
            else if (pid != planId)
                continue
            rid := rr.Has("id") && Trim(rr["id"]) != "" ? Trim(rr["id"]) : Palace_NextId("PRES_", resources, 4)
            if (Palace_FindById(resources, rid))
                rid := Palace_NextId("PRES_", resources, 4)
            resources.Push(Map(
                "id", rid,
                "plan_id", planId,
                "section_path", rr.Has("section_path") ? Trim(rr["section_path"]) : "",
                "line", rr.Has("line") ? rr["line"] : "",
                "sort_order", rr.Has("sort_order") ? rr["sort_order"] : "1"
            ))
        }
    }

    if (!nPlans) {
        Palace_ReturnAfterImport(Palace_FailPlanAiImport("Import produced no plans", 2500))
        return false
    }

    Palace_Save("plans", plans)
    Palace_Save("plan_items", items)
    Palace_Save("plan_resources", resources)
    Palace_InvalidateServerCache()
    Palace_ArchiveImported(pathPack)
    Palace_SyncPlansMd(syncIds)
    Palace_Notify("Imported " . nPlans . " plan(s), " . nItems . " item(s)", 2800, BANNER_ACCENT_SUCCESS)
    Palace_FinishImportSuccess()
    return true
}
