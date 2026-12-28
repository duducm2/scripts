; =============================================================================
; Utils module: clip_angel_export_desktop.ahk
; Copy clipboard or Clip Angel Row 0 to Desktop, then prompt to rename from a persisted name list.
; Also hosts HotkeyCopy_ShowIntentBanner (#!+p 1×/2× destination menu before copy).
; Utility Shortcuts: #!+U → Macros → [c]
; =============================================================================

global CLIPANGEL_EXPORT_CLIPBOARD_FIRST := true

global g_ClipAngelNameGui := false
global g_ClipAngelNameLv := false
global g_ClipAngelNameHint := false
global g_ClipAngelNameRows := []
global g_ClipAngelNameHotkeys := []
global g_ClipAngelNameLetterJump := ""
global g_ClipAngelNameSourcePath := ""
global g_ClipAngelNameFinalPath := ""
global g_ClipAngelNamePicked := false
global g_ClipAngelNameExt := "txt"
global g_ClipAngelNameOrigExt := ""
global g_ClipAngelNameOnClose := unset
; True while InputBox / child dialogs are up — disables rename picker hotkeys (Enter / Shift+X).
global g_ClipAngelNameDialogOpen := false
; Pre-copy name pick (#!+p [Y]): no staging file yet — ApplyName only stores name/ext.
global g_ClipAngelNamePickOnly := false
global g_ClipAngelNamePickedName := ""
global g_ClipAngelNamePickedExt := ""

ClipAngelExport_NamesCsvPath() {
    return A_ScriptDir "\assets\data\clipangel_desktop_names.csv"
}

ClipAngelExport_CsvEscape(val) {
    s := String(val)
    if (InStr(s, ",") || InStr(s, '"') || InStr(s, "`n") || InStr(s, "`r"))
        return '"' . StrReplace(s, '"', '""') . '"'
    return s
}

ClipAngelExport_SplitCsvLine(line) {
    fields := []
    i := 1
    len := StrLen(line)
    if (len && SubStr(line, len, 1) = "`r") {
        line := SubStr(line, 1, len - 1)
        len := StrLen(line)
    }
    while (i <= len) {
        if (SubStr(line, i, 1) = '"') {
            i += 1
            val := ""
            while (i <= len) {
                c := SubStr(line, i, 1)
                if (c = '"') {
                    if (i < len && SubStr(line, i + 1, 1) = '"') {
                        val .= '"'
                        i += 2
                        continue
                    }
                    i += 1
                    break
                }
                val .= c
                i += 1
            }
            fields.Push(val)
            if (i <= len && SubStr(line, i, 1) = ",")
                i += 1
            continue
        }
        j := i
        while (j <= len && SubStr(line, j, 1) != ",")
            j += 1
        fields.Push(SubStr(line, i, j - i))
        i := j + 1
    }
    return fields
}

ClipAngelExport_LoadNames() {
    path := ClipAngelExport_NamesCsvPath()
    rows := []
    if (!FileExist(path))
        return rows
    try text := ReadUtf8File(path)
    catch {
        return rows
    }
    if (text = "")
        return rows
    if (SubStr(text, 1, 1) = Chr(0xFEFF))
        text := SubStr(text, 2)
    text := StrReplace(text, "`r`n", "`n")
    text := StrReplace(text, "`r", "`n")
    headers := []
    for line in StrSplit(text, "`n") {
        if (Trim(line) = "")
            continue
        fields := ClipAngelExport_SplitCsvLine(line)
        if (headers.Length = 0) {
            for h in fields
                headers.Push(Trim(h))
            continue
        }
        row := Map()
        loop headers.Length {
            key := headers[A_Index]
            row[key] := (A_Index <= fields.Length) ? fields[A_Index] : ""
        }
        if (!row.Has("emoji"))
            row["emoji"] := ""
        if (row.Has("name") && Trim(row["name"]) != "")
            rows.Push(row)
    }
    return rows
}

ClipAngelExport_SaveNames(rows) {
    path := ClipAngelExport_NamesCsvPath()
    dir := ""
    SplitPath(path, , &dir)
    if (dir != "" && !DirExist(dir))
        DirCreate(dir)
    out := "id,emoji,name`n"
    for row in rows {
        id := row.Has("id") ? row["id"] : ""
        emoji := row.Has("emoji") ? Trim(row["emoji"]) : ""
        name := row.Has("name") ? row["name"] : ""
        out .= ClipAngelExport_CsvEscape(id) "," ClipAngelExport_CsvEscape(emoji) "," ClipAngelExport_CsvEscape(name) "`n"
    }
    WriteUtf8File(path, out)
}

; ListView / toast label: emoji + bare filename (same pattern as ImportMgmt_DisplayName).
ClipAngelExport_DisplayName(row) {
    if (!IsObject(row))
        return ""
    name := row.Has("name") ? row["name"] : ""
    emoji := row.Has("emoji") ? Trim(row["emoji"]) : ""
    if (emoji = "" && name != "") {
        split := PromptData_SplitLeadingEmoji(name)
        if (split.emoji != "")
            return split.emoji . " " . split.name
    }
    if (emoji != "")
        return emoji . " " . name
    return name
}

ClipAngelExport_NormalizeEmoji(val) {
    return Trim(val)
}

ClipAngelExport_Unaccent(s) {
    pairs := [["á", "a"], ["à", "a"], ["â", "a"], ["ã", "a"], ["ä", "a"], ["é", "e"], ["ê", "e"], ["è", "e"],
    ["í", "i"], ["ó", "o"], ["ô", "o"], ["õ", "o"], ["ö", "o"], ["ú", "u"], ["ü", "u"], ["ç", "c"],
    ["Á", "A"], ["À", "A"], ["Â", "A"], ["Ã", "A"], ["É", "E"], ["Ê", "E"], ["Í", "I"], ["Ó", "O"],
    ["Ô", "O"], ["Õ", "O"], ["Ú", "U"], ["Ü", "U"], ["Ç", "C"]]
    for p in pairs
        s := StrReplace(s, p[1], p[2])
    return s
}

ClipAngelExport_Slug(name) {
    s := ClipAngelExport_Unaccent(Trim(name))
    s := StrUpper(s)
    out := ""
    loop parse s {
        c := Ord(A_LoopField)
        if ((c >= 65 && c <= 90) || (c >= 48 && c <= 57))
            out .= A_LoopField
    }
    if (StrLen(out) > 8)
        out := SubStr(out, 1, 8)
    if (out = "")
        out := "X"
    return out
}

ClipAngelExport_IdExists(rows, id) {
    for row in rows {
        if (row.Has("id") && row["id"] = id)
            return true
    }
    return false
}

ClipAngelExport_SlugId(name, existing) {
    base := ClipAngelExport_Slug(name)
    id := "NAME_" base
    if (!ClipAngelExport_IdExists(existing, id))
        return id
    n := 2
    loop {
        cand := id . n
        if (!ClipAngelExport_IdExists(existing, cand))
            return cand
        n += 1
    }
}

ClipAngelExport_SanitizeFileName(name) {
    s := Trim(name)
    for ch in ["\", "/", ":", "*", "?", '"', "<", ">", "|"]
        s := StrReplace(s, ch, "")
    s := Trim(s)
    while (InStr(s, "  "))
        s := StrReplace(s, "  ", " ")
    return s
}

ClipAngelExport_SanitizeExt(ext) {
    s := Trim(ext)
    while (SubStr(s, 1, 1) = ".")
        s := SubStr(s, 2)
    s := ClipAngelExport_SanitizeFileName(s)
    s := StrReplace(s, " ", "")
    if (s = "")
        return ""
    return StrLower(s)
}

; Split "name.ext" into base + ext. Returns true if an extension was found.
ClipAngelExport_SplitNameExt(raw, &baseOut, &extOut) {
    s := Trim(raw)
    baseOut := s
    extOut := ""
    dot := InStr(s, ".", false, -1)
    if (!dot || dot = 1 || dot = StrLen(s))
        return false
    baseCand := SubStr(s, 1, dot - 1)
    extCand := ClipAngelExport_SanitizeExt(SubStr(s, dot + 1))
    if (extCand = "" || ClipAngelExport_SanitizeFileName(baseCand) = "")
        return false
    baseOut := baseCand
    extOut := extCand
    return true
}

; Extension from source path only (no content guessing).
ClipAngelExport_ExtFromPath(path) {
    if (path = "")
        return ""
    srcExt := ""
    try SplitPath(path, , , &srcExt)
    catch {
        srcExt := ""
    }
    return ClipAngelExport_SanitizeExt(srcExt)
}

ClipAngelExport_FormatExtLabel(ext) {
    return ext != "" ? "." . ext : "(no ext)"
}

; Human-readable session extension for hints (pick-only empty = keep downloaded/source type).
ClipAngelExport_SessionExtLabel() {
    global g_ClipAngelNameExt, g_ClipAngelNamePickOnly
    if (g_ClipAngelNameExt != "")
        return "." . g_ClipAngelNameExt
    if (g_ClipAngelNamePickOnly)
        return "auto (keep file type)"
    return "(no ext)"
}

; Shared hotkeys for PromptRename / PromptPickName (not the names manager).
ClipAngelExport_BindRenamePickerHotkeys() {
    ClipAngelExport_BindHotkeys([
        ["Enter", (*) => ClipAngelExport_UseSelected()],
        ["+t", (*) => ClipAngelExport_UseSelectedTxt()],
        ["+x", (*) => ClipAngelExport_SetExt()],
        ["+n", (*) => ClipAngelExport_UseTyped()],
        ["+a", (*) => ClipAngelExport_Add()],
        ["Insert", (*) => ClipAngelExport_Add()],
        ["+e", (*) => ClipAngelExport_Edit()],
        ["Delete", (*) => ClipAngelExport_Delete()],
        ["Escape", (*) => ClipAngelExport_Cancel()]
    ])
}

; Base name for list picks: strip a trailing .ext from registry entries (e.g. PALACE_QUICK_IMAGE.png).
ClipAngelExport_ListBaseName(name) {
    base := name
    ext := ""
    if ClipAngelExport_SplitNameExt(name, &base, &ext)
        return base
    return name
}

ClipAngelExport_UniqueNamedPath(desktopDir, baseName, ext) {
    if (ext = "")
        path := desktopDir "\" baseName
    else
        path := desktopDir "\" baseName "." ext
    if !FileExist(path)
        return path
    i := 2
    loop {
        if (ext = "")
            path := desktopDir "\" baseName "-" i
        else
            path := desktopDir "\" baseName "-" i "." ext
        if !FileExist(path)
            return path
        i += 1
    }
}

ClipAngelExport_UniqueStagingPath(desktopDir, ext) {
    ext := ClipAngelExport_SanitizeExt(ext)
    if (ext = "")
        ext := "txt"
    stamp := FormatTime(, "yyyyMMdd-HHmmss")
    base := "clipangel-last-" stamp
    path := desktopDir "\" base "." ext
    if !FileExist(path)
        return path
    i := 2
    loop {
        path := desktopDir "\" base "-" i "." ext
        if !FileExist(path)
            return path
        i += 1
    }
}

; Write clipboard to Desktop (image / file drop / text). No ClipAngel UI. Returns path or "".
ClipAngelExport_SaveClipboardToDesktop(&errMsg := "") {
    errMsg := ""
    desktopPath := AiQuickDownload_ResolveDesktopPath()
    if (desktopPath = "" || !DirExist(desktopPath)) {
        errMsg := "Desktop folder not found"
        return ""
    }
    savedClip := ClipboardAll()
    try {
        isImage := false
        try isImage := Task_ClipboardHasImage()
        catch {
            isImage := false
        }
        if (isImage) {
            outPath := ClipAngelExport_UniqueStagingPath(desktopPath, "png")
            if (!Task_SaveClipboardImage(outPath)) {
                errMsg := "Could not save image to Desktop"
                return ""
            }
            return outPath
        }
        hasDrop := false
        try hasDrop := Clipboard_HasFileDrop()
        catch {
            hasDrop := false
        }
        if (hasDrop) {
            paths := Clipboard_GetFilePaths()
            if (!paths || paths.Length < 1) {
                errMsg := "No file in clipboard"
                return ""
            }
            firstDest := ""
            for src in paths {
                if (src = "" || !FileExist(src))
                    continue
                dest := DesktopCutNewest_UniqueDestPath(desktopPath, src)
                if (dest = "")
                    continue
                try {
                    if DirExist(src)
                        DirCopy(src, dest)
                    else
                        FileCopy(src, dest)
                    if (FileExist(dest) || DirExist(dest)) {
                        if (firstDest = "")
                            firstDest := dest
                    }
                } catch {
                }
            }
            if (firstDest = "") {
                errMsg := "Failed to copy file to Desktop"
                return ""
            }
            return firstDest
        }
        content := Trim(A_Clipboard)
        if (content != "") {
            outPath := ClipAngelExport_UniqueStagingPath(desktopPath, "txt")
            WriteUtf8File(outPath, content)
            if !FileExist(outPath) {
                errMsg := "Could not write text to Desktop"
                return ""
            }
            return outPath
        }
        errMsg := "Clipboard empty"
        return ""
    } finally {
        try A_Clipboard := savedClip
        catch {
        }
    }
}

ClipAngelExport_FindDesktopExplorerHwnd() {
    hwnd := WinExist("Área de Trabalho ahk_class CabinetWClass")
    if (hwnd)
        return hwnd
    return WinExist("Desktop ahk_class CabinetWClass")
}

; True when hwnd can receive ClipAngel "Paste file" (Explorer, Desktop shell, Cursor/VS Code).
ClipAngelExport_IsPasteFileTarget(hwnd) {
    if !(hwnd is Integer) || hwnd <= 0
        return false
    try {
        if !WinExist("ahk_id " hwnd)
            return false
        cls := WinGetClass("ahk_id " hwnd)
        if (cls = "CabinetWClass" || cls = "ExploreWClass" || cls = "Progman" || cls = "WorkerW")
            return true
        exe := WinGetProcessName("ahk_id " hwnd)
        if (exe = "Cursor.exe" || exe = "Code.exe"
            || exe = "Antigravity IDE.exe" || exe = "Antigravity.exe")
            return true
    } catch {
    }
    return false
}

ClipAngelExport_GetExplorerFolderPath(explorerHwnd) {
    if !(explorerHwnd is Integer) || explorerHwnd <= 0
        return ""
    try {
        shell := ComObject("Shell.Application")
        for window in shell.Windows {
            try {
                if (!window || Integer(window.hwnd) != explorerHwnd)
                    continue
                path := window.Document.Folder.Self.Path
                return path != "" ? path : ""
            } catch {
            }
        }
    } catch {
    }
    return ""
}

; Short label for overlays (#!+7 hold).
ClipAngelExport_DescribePasteTarget(hwnd) {
    if !ClipAngelExport_IsPasteFileTarget(hwnd)
        return "Desktop"
    try {
        cls := WinGetClass("ahk_id " hwnd)
        if (cls = "Progman" || cls = "WorkerW")
            return "Desktop"
        if (cls = "CabinetWClass" || cls = "ExploreWClass") {
            path := ClipAngelExport_GetExplorerFolderPath(hwnd)
            if (path != "") {
                SplitPath(path, &name)
                if (name != "")
                    return name
                return path
            }
            return "Explorer"
        }
        exe := WinGetProcessName("ahk_id " hwnd)
        if (exe = "Cursor.exe")
            return "Cursor Explorer"
        if (exe = "Code.exe")
            return "VS Code Explorer"
        if (exe = "Antigravity IDE.exe" || exe = "Antigravity.exe")
            return "Antigravity Explorer"
    } catch {
    }
    return "folder"
}

; Activate target and, for Cursor/VS Code, focus the Files Explorer sidebar for paste.
; Returns prepared hwnd or 0.
ClipAngelExport_PreparePasteTarget(hwnd) {
    if !ClipAngelExport_IsPasteFileTarget(hwnd)
        return 0
    try {
        if (WinGetMinMax("ahk_id " hwnd) = -1)
            WinRestore("ahk_id " hwnd)
        WinActivate("ahk_id " hwnd)
        if !WinWaitActive("ahk_id " hwnd, , 1)
            return 0
    } catch {
        return 0
    }
    try {
        exe := WinGetProcessName("ahk_id " hwnd)
        if (exe = "Cursor.exe" || exe = "Code.exe"
            || exe = "Antigravity IDE.exe" || exe = "Antigravity.exe") {
            if !DesktopCutNewest_EnsureFilesExplorerSidebarFocused(hwnd)
                return 0
        }
    } catch {
        return 0
    }
    return hwnd
}

; Activate Explorer showing Desktop (fallback when no Explorer/editor folder target).
ClipAngelExport_ActivateDesktopForPaste() {
    hwnd := ClipAngelExport_FindDesktopExplorerHwnd()
    if (hwnd) {
        try {
            if (WinGetMinMax("ahk_id " hwnd) = -1)
                WinRestore("ahk_id " hwnd)
            WinActivate("ahk_id " hwnd)
            if WinWaitActive("ahk_id " hwnd, , 1)
                return hwnd
        } catch {
        }
    }
    desktopPath := AiQuickDownload_ResolveDesktopPath()
    if (desktopPath = "" || !DirExist(desktopPath))
        return 0
    try Run('explorer.exe "' desktopPath '"')
    catch {
        return 0
    }
    deadline := A_TickCount + 3000
    while (A_TickCount < deadline) {
        hwnd := ClipAngelExport_FindDesktopExplorerHwnd()
        if (hwnd) {
            try {
                WinActivate("ahk_id " hwnd)
                if WinWaitActive("ahk_id " hwnd, , 1)
                    return hwnd
            } catch {
            }
        }
        Sleep 50
    }
    return 0
}

; ClipAngel Clip > Paste > Paste file into an already-prepared pasteHwnd.
; Opens Clip Angel suppressed (off-screen/transparent); paste target keeps focus.
ClipAngelExport_PasteFirstClipIntoHwnd(pasteHwnd) {
    if !(pasteHwnd is Integer) || pasteHwnd <= 0
        return false
    ClipAngel_ActivateNativeFirstClip(pasteHwnd, true)
    hwnd := ClipAngel_MainHwnd()
    if (!hwnd)
        return false
    if !ClipAngel_WaitForListReady(CLIPANGEL_FAVORITE_OPEN_READY_MS, false, true)
        return false
    if !ClipAngel_InvokePasteEnter(hwnd)
        return false
    ClipAngel_CloseAndRestoreFocus(pasteHwnd)
    return true
}

; Paste top clip into focused Explorer / Cursor·VS Code Files Explorer, or silently to Desktop.
; Desktop (including Progman/WorkerW) writes directly in the background without stealing focus.
ClipAngelExport_PasteFirstClipToActiveTarget(targetHwnd := 0) {
    isDesktopShell := false
    if (targetHwnd) {
        try {
            cls := WinGetClass("ahk_id " targetHwnd)
            isDesktopShell := (cls = "Progman" || cls = "WorkerW")
        } catch {
            isDesktopShell := false
        }
    }

    if (targetHwnd && !isDesktopShell && ClipAngelExport_IsPasteFileTarget(targetHwnd)) {
        pasteHwnd := ClipAngelExport_PreparePasteTarget(targetHwnd)
        if (!pasteHwnd)
            return false
        return ClipAngelExport_PasteFirstClipIntoHwnd(pasteHwnd)
    }

    ; Desktop target/fallback: write directly to Desktop in the background without activating Explorer.
    errMsg := ""
    outPath := ClipAngelExport_SaveClipboardToDesktop(&errMsg)
    return (outPath != "")
}

; ClipAngel Clip > Paste > Paste file onto Desktop; returns path or "".
ClipAngelExport_PasteFirstClipToDesktop() {
    desktopPath := AiQuickDownload_ResolveDesktopPath()
    if (desktopPath = "" || !DirExist(desktopPath))
        return ""
    prevHwnd := 0
    try prevHwnd := WinGetID("A")
    catch {
        prevHwnd := 0
    }
    desktopHwnd := ClipAngelExport_ActivateDesktopForPaste()
    if (!desktopHwnd)
        return ""
    try {
        beforeSnap := AiQuickDownload_SnapshotDesktop(desktopPath)
        if !ClipAngelExport_PasteFirstClipIntoHwnd(desktopHwnd)
            return ""
        outPath := ""
        try outPath := AiQuickDownload_WaitForNewDesktopFile(desktopPath, beforeSnap)
        catch {
            outPath := ""
        }
        return (outPath != "" && FileExist(outPath)) ? outPath : ""
    } finally {
        if (prevHwnd && prevHwnd != desktopHwnd && WinExist("ahk_id " prevHwnd)) {
            try WinActivate("ahk_id " prevHwnd)
            catch {
            }
        }
    }
}

ClipAngelExport_CenterGui(guiObj, w := 420, h := 420) {
    MonitorGetWorkArea(MonitorGetPrimary(), &L, &T, &R, &B)
    x := L + ((R - L) - w) // 2
    y := T + ((B - T) - h) // 2
    guiObj.Show("x" . x . " y" . y . " w" . w . " h" . h)
}

ClipAngelExport_HotIfActive(*) {
    global g_ClipAngelNameGui, g_ClipAngelNameDialogOpen
    try {
        if (g_ClipAngelNameDialogOpen)
            return false
        if (!IsObject(g_ClipAngelNameGui))
            return false
        if !WinActive("ahk_id " g_ClipAngelNameGui.Hwnd)
            return false
        focused := ""
        try focused := g_ClipAngelNameGui.FocusedCtrl
        catch {
            focused := ""
        }
        if (IsObject(focused) && focused.Type = "Edit")
            return false
        return true
    } catch {
        return false
    }
}

; True only for plain letter action keys (e.g. "x"). Shift+X ("+x") leaves "x" free for letter jump.
ClipAngelExport_IsPlainLetterHotkey(hk, ch) {
    s := StrLower(Trim(hk))
    while (s != "" && InStr("$*~", SubStr(s, 1, 1)))
        s := SubStr(s, 2)
    return s = ch
}

; First word of the name (emoji stripped), unaccented — letter jump uses its first character.
ClipAngelExport_NameForLetterJump(row) {
    if (!IsObject(row))
        return ""
    name := row.Has("name") ? Trim(row["name"]) : ""
    if (name = "")
        return ""
    split := PromptData_SplitLeadingEmoji(name)
    if (split.name != "")
        name := Trim(split.name)
    name := Trim(RegExReplace(name, "[ \t]+", " "))
    if (name = "")
        return ""
    word := StrSplit(name, " ")[1]
    return ClipAngelExport_Unaccent(word)
}

ClipAngelExport_LetterJumpStop() {
    global g_ClipAngelNameLetterJump
    if (!IsObject(g_ClipAngelNameLetterJump) || !g_ClipAngelNameLetterJump.HasProp("chars")) {
        g_ClipAngelNameLetterJump := ""
        return
    }
    try HotIf(ClipAngelExport_HotIfActive)
    catch {
        g_ClipAngelNameLetterJump := ""
        return
    }
    for ch in g_ClipAngelNameLetterJump.chars {
        try Hotkey(ch, "Off")
        catch {
        }
        try Hotkey(StrUpper(ch), "Off")
        catch {
        }
    }
    try HotIf()
    catch {
    }
    g_ClipAngelNameLetterJump := ""
}

ClipAngelExport_LetterJumpMakeHandler(char) {
    return (*) => ClipAngelExport_LetterJumpHandle(char)
}

ClipAngelExport_LetterJumpHandle(char) {
    global g_ClipAngelNameLv, g_ClipAngelNameRows
    if (!IsObject(g_ClipAngelNameLv) || !IsObject(g_ClipAngelNameRows))
        return
    after := 0
    try after := g_ClipAngelNameLv.GetNext()
    catch {
        after := 0
    }
    rowNum := ModalList_FindNextByStartingLetter(g_ClipAngelNameRows, char, after, ClipAngelExport_NameForLetterJump)
    if (rowNum > 0)
        ListView_SelectRowFocused(g_ClipAngelNameLv, rowNum)
}

ClipAngelExport_LetterJumpStart() {
    global g_ClipAngelNameLetterJump, g_ClipAngelNameGui, g_ClipAngelNameHotkeys
    ClipAngelExport_LetterJumpStop()
    if (!IsObject(g_ClipAngelNameGui))
        return
    chars := []
    try HotIf(ClipAngelExport_HotIfActive)
    catch {
        return
    }
    loop 26 {
        ch := Chr(96 + A_Index)
        skip := false
        for hk in g_ClipAngelNameHotkeys {
            ; Only plain letter action keys block jump; Shift+N/T/X/A/E leave those letters free.
            if (ClipAngelExport_IsPlainLetterHotkey(hk, ch)) {
                skip := true
                break
            }
        }
        if (skip)
            continue
        handler := ClipAngelExport_LetterJumpMakeHandler(ch)
        try {
            Hotkey(ch, handler, "On")
            Hotkey(StrUpper(ch), handler, "On")
            chars.Push(ch)
        } catch {
        }
    }
    try HotIf()
    catch {
    }
    g_ClipAngelNameLetterJump := { chars: chars }
}

ClipAngelExport_UnbindHotkeys() {
    global g_ClipAngelNameHotkeys
    ClipAngelExport_LetterJumpStop()
    try HotIf(ClipAngelExport_HotIfActive)
    catch {
        try HotIf()
        catch {
        }
        g_ClipAngelNameHotkeys := []
        return
    }
    for key in g_ClipAngelNameHotkeys {
        try Hotkey(key, "Off")
        catch {
        }
    }
    try HotIf()
    catch {
    }
    g_ClipAngelNameHotkeys := []
}

ClipAngelExport_BindHotkeys(pairs) {
    global g_ClipAngelNameGui, g_ClipAngelNameHotkeys
    ClipAngelExport_UnbindHotkeys()
    if (!IsObject(g_ClipAngelNameGui))
        return
    try HotIf(ClipAngelExport_HotIfActive)
    catch {
        return
    }
    for p in pairs {
        try {
            Hotkey(p[1], p[2], "On")
            g_ClipAngelNameHotkeys.Push(p[1])
        } catch {
        }
    }
    try HotIf()
    catch {
    }
    ClipAngelExport_LetterJumpStart()
}

ClipAngelExport_CloseGui() {
    global g_ClipAngelNameGui, g_ClipAngelNameLv, g_ClipAngelNameHint, g_ClipAngelNameRows
    global g_ClipAngelNameDialogOpen
    ClipAngelExport_UnbindHotkeys()
    g_ClipAngelNameDialogOpen := false
    try {
        if (IsObject(g_ClipAngelNameGui))
            g_ClipAngelNameGui.Destroy()
    } catch {
    }
    g_ClipAngelNameGui := false
    g_ClipAngelNameLv := false
    g_ClipAngelNameHint := false
    g_ClipAngelNameRows := []
}

ClipAngelExport_Refresh() {
    global g_ClipAngelNameLv, g_ClipAngelNameRows
    if (!IsObject(g_ClipAngelNameLv))
        return
    rows := ClipAngelExport_LoadNames()
    g_ClipAngelNameLv.Delete()
    g_ClipAngelNameRows := []
    for r in rows {
        g_ClipAngelNameRows.Push(r)
        g_ClipAngelNameLv.Add("", ClipAngelExport_DisplayName(r))
    }
    g_ClipAngelNameLv.ModifyCol(1, "AutoHdr")
    if (g_ClipAngelNameRows.Length > 0)
        g_ClipAngelNameLv.Modify(1, "Select Focus Vis")
}

ClipAngelExport_Selected() {
    global g_ClipAngelNameLv, g_ClipAngelNameRows
    if (!IsObject(g_ClipAngelNameLv))
        return false
    row := g_ClipAngelNameLv.GetNext()
    if (!row || row > g_ClipAngelNameRows.Length)
        return false
    return g_ClipAngelNameRows[row]
}

ClipAngelExport_DialogsBegin() {
    global g_ClipAngelNameGui, g_ClipAngelNameDialogOpen
    g_ClipAngelNameDialogOpen := true
    try {
        if (IsObject(g_ClipAngelNameGui))
            g_ClipAngelNameGui.Opt("-AlwaysOnTop")
    } catch {
    }
}

ClipAngelExport_DialogsEnd() {
    global g_ClipAngelNameGui, g_ClipAngelNameDialogOpen
    g_ClipAngelNameDialogOpen := false
    try {
        if (IsObject(g_ClipAngelNameGui))
            g_ClipAngelNameGui.Opt("+AlwaysOnTop")
    } catch {
    }
}

ClipAngelExport_OwnerOpt() {
    global g_ClipAngelNameGui
    hwnd := 0
    try {
        if (IsObject(g_ClipAngelNameGui))
            hwnd := g_ClipAngelNameGui.Hwnd
    } catch {
        hwnd := 0
    }
    return hwnd ? " Owner" . hwnd : ""
}

ClipAngelExport_Confirm(msg) {
    ClipAngelExport_DialogsBegin()
    result := MsgBoxYesNo(msg, "ClipAngel names", "YesNo Icon?" . ClipAngelExport_OwnerOpt())
    ClipAngelExport_DialogsEnd()
    return result = "Yes"
}

ClipAngelExport_Alert(msg) {
    ClipAngelExport_DialogsBegin()
    MsgBox(msg, "ClipAngel names", "Icon!" . ClipAngelExport_OwnerOpt())
    ClipAngelExport_DialogsEnd()
}

ClipAngelExport_NameForm(existing) {
    global g_ClipAngelNameGui
    isEdit := IsObject(existing)
    ClipAngelExport_DialogsBegin()
    owner := ""
    try {
        if (IsObject(g_ClipAngelNameGui))
            owner := " +Owner" . g_ClipAngelNameGui.Hwnd
    } catch {
        owner := ""
    }
    g := Gui("+AlwaysOnTop +ToolWindow" . owner, isEdit ? "Edit name" : "Add name")
    g.SetFont("s10", "Segoe UI")
    emojiVal := ""
    nameVal := ""
    if (isEdit) {
        emojiVal := existing.Has("emoji") ? Trim(existing["emoji"]) : ""
        nameVal := existing.Has("name") ? existing["name"] : ""
        if (emojiVal = "" && nameVal != "") {
            split := PromptData_SplitLeadingEmoji(nameVal)
            if (split.emoji != "") {
                emojiVal := split.emoji
                nameVal := split.name
            }
        }
    }
    g.Add("Text", "w48 Section", "Emoji")
    eEmoji := g.Add("Edit", "yp w56", emojiVal)
    g.Add("Text", "x+16 yp w40", "Name")
    eName := g.Add("Edit", "yp w220", nameVal)
    saved := false
    resultEmoji := ""
    resultName := ""
    g.Add("Button", "xs y+16 w100 Default", "Save").OnEvent("Click", SaveName)
    g.Add("Button", "x+8 w100", "Cancel").OnEvent("Click", (*) => g.Destroy())
    g.OnEvent("Escape", (*) => g.Destroy())
    g.Show()
    try WinWaitClose("ahk_id " g.Hwnd)
    catch {
    }
    ClipAngelExport_DialogsEnd()
    if (!saved)
        return
    rows := ClipAngelExport_LoadNames()
    row := Map(
        "id", isEdit ? existing["id"] : ClipAngelExport_SlugId(resultName, rows),
    "emoji", resultEmoji,
    "name", resultName)
    if (isEdit) {
        out := []
        for r in rows {
            if (r["id"] = existing["id"])
                out.Push(row)
            else
                out.Push(r)
        }
        rows := out
    } else {
        rows.Push(row)
    }
    ClipAngelExport_SaveNames(rows)
    ClipAngelExport_Refresh()

    SaveName(*) {
        emoji := ClipAngelExport_NormalizeEmoji(eEmoji.Value)
        name := Trim(eName.Value)
        if (emoji = "" && name != "") {
            split := PromptData_SplitLeadingEmoji(name)
            if (split.emoji != "") {
                emoji := split.emoji
                name := split.name
            }
        }
        if (name = "") {
            ClipAngelExport_Alert("Name is required.")
            return
        }
        if (ClipAngelExport_SanitizeFileName(name) = "") {
            ClipAngelExport_Alert("Name has no valid filename characters.")
            return
        }
        resultEmoji := emoji
        resultName := name
        saved := true
        g.Destroy()
    }
}

ClipAngelExport_Add(*) {
    ClipAngelExport_NameForm(false)
}

ClipAngelExport_Edit(*) {
    sel := ClipAngelExport_Selected()
    if (!sel) {
        try ShowCenteredOverlay_Utils("Select a name", 1200, BANNER_ACCENT_ERROR)
        catch {
        }
        return
    }
    ClipAngelExport_NameForm(sel)
}

ClipAngelExport_Delete(*) {
    sel := ClipAngelExport_Selected()
    if (!sel)
        return
    if (!ClipAngelExport_Confirm("Delete " . ClipAngelExport_DisplayName(sel) . "?"))
        return
    out := []
    for r in ClipAngelExport_LoadNames() {
        if (r["id"] != sel["id"])
            out.Push(r)
    }
    ClipAngelExport_SaveNames(out)
    ClipAngelExport_Refresh()
}

ClipAngelExport_ApplyName(name, extOverride := unset) {
    global g_ClipAngelNameSourcePath, g_ClipAngelNameFinalPath, g_ClipAngelNamePicked, g_ClipAngelNameExt
    global g_ClipAngelNamePickOnly, g_ClipAngelNamePickedName, g_ClipAngelNamePickedExt
    clean := ClipAngelExport_SanitizeFileName(name)
    if (clean = "") {
        ClipAngelExport_Alert("Name is not a valid filename.")
        return false
    }
    if (IsSet(extOverride)) {
        ext := extOverride != "" ? ClipAngelExport_SanitizeExt(extOverride) : ""
    } else {
        ext := g_ClipAngelNameExt
    }
    if (g_ClipAngelNamePickOnly) {
        g_ClipAngelNamePickedName := clean
        g_ClipAngelNamePickedExt := ext
        g_ClipAngelNamePicked := true
        ClipAngelExport_CloseGui()
        return true
    }
    SplitPath(g_ClipAngelNameSourcePath, , &desktopDir)
    dest := ClipAngelExport_UniqueNamedPath(desktopDir, clean, ext)
    if (dest = g_ClipAngelNameSourcePath) {
        g_ClipAngelNameFinalPath := g_ClipAngelNameSourcePath
        g_ClipAngelNamePicked := true
        ClipAngelExport_CloseGui()
        return true
    }
    try {
        FileMove(g_ClipAngelNameSourcePath, dest)
        g_ClipAngelNameFinalPath := dest
        g_ClipAngelNamePicked := true
        ClipAngelExport_CloseGui()
        return true
    } catch Error as e {
        ClipAngelExport_Alert("Could not rename: " . e.Message)
        return false
    }
}

ClipAngelExport_UseSelected(*) {
    global g_ClipAngelNameExt
    sel := ClipAngelExport_Selected()
    if (!sel) {
        try ShowCenteredOverlay_Utils("Select a name", 1200, BANNER_ACCENT_ERROR)
        catch {
        }
        return
    }
    ; Session ext (starts as original; Shift+X may change it). Empty = keep source ext at rename time.
    ClipAngelExport_ApplyName(ClipAngelExport_ListBaseName(sel["name"]), g_ClipAngelNameExt)
}

; Shift+T — save/rename selected list name as a .txt file (Text).
ClipAngelExport_UseSelectedTxt(*) {
    sel := ClipAngelExport_Selected()
    if (!sel) {
        try ShowCenteredOverlay_Utils("Select a name", 1200, BANNER_ACCENT_ERROR)
        catch {
        }
        return
    }
    try ShowCenteredOverlay_Utils("ℹ As .txt", 900, BANNER_ACCENT_INFO)
    catch {
    }
    ClipAngelExport_ApplyName(ClipAngelExport_ListBaseName(sel["name"]), "txt")
}

ClipAngelExport_OrigExt() {
    global g_ClipAngelNameOrigExt, g_ClipAngelNameSourcePath
    if (g_ClipAngelNameOrigExt != "")
        return g_ClipAngelNameOrigExt
    if (g_ClipAngelNameSourcePath != "")
        return ClipAngelExport_ExtFromPath(g_ClipAngelNameSourcePath)
    return ""
}

; Shift+N — one-shot typed name (not saved to the CSV list).
; "name" uses current session ext; "name.ext" overrides ext for this file only.
ClipAngelExport_UseTyped(*) {
    global g_ClipAngelNameExt
    extLbl := ClipAngelExport_SessionExtLabel()
    ClipAngelExport_DialogsBegin()
    ib := InputBox(
        "Type a file name for this file only (not added to the list).`n`n"
        . "• name        → uses current ext: " . extLbl . "`n"
        . "• name.md     → overrides ext for this file`n`n"
        . "Tip: Shift+T saves the list pick as .txt; Shift+X changes the session ext.",
        "Type a name (Shift+N)", "w420", "")
    ClipAngelExport_DialogsEnd()
    if (ib.Result != "OK")
        return
    raw := Trim(ib.Value)
    if (raw = "") {
        ClipAngelExport_Alert("Name is required.")
        return
    }
    base := raw
    ext := ""
    if ClipAngelExport_SplitNameExt(raw, &base, &ext)
        ClipAngelExport_ApplyName(base, ext)
    else
        ClipAngelExport_ApplyName(raw)
}

ClipAngelExport_UpdateHint() {
    global g_ClipAngelNameHint, g_ClipAngelNamePickOnly
    if (!IsObject(g_ClipAngelNameHint))
        return
    extLbl := ClipAngelExport_SessionExtLabel()
    escHint := g_ClipAngelNamePickOnly ? "Esc cancel" : "Esc keep temp name"
    ; Multi-line: current state first, then commit keys, then list/edit keys.
    g_ClipAngelNameHint.Value :=
        "Ext: " . extLbl . "  ·  " . escHint . "`n"
        . "Enter  apply with that ext     Shift+T  save as .txt     Shift+X  change ext…`n"
        . "Shift+N  type a name (once)    letter  jump list    Shift+A add  Shift+E edit  Del"
}

; Shift+X — change session extension (eXtension). Does not commit; Enter / Shift+T still needed.
; Pick-only blank = keep downloaded/source type. Post-rename blank = restore original.
ClipAngelExport_SetExt(*) {
    global g_ClipAngelNameExt, g_ClipAngelNamePickOnly
    ClipAngelExport_DialogsBegin()
    ib := InputBox(
        "Change the extension used when you press Enter (session only).`n`n"
        . "Examples: png  md  csv  json`n`n"
        . (g_ClipAngelNamePickOnly
            ? "Leave blank = keep the downloaded file’s type (auto).`n"
                : "Leave blank = restore the original extension.`n")
        . "`nDoes not save yet — press Enter afterward to apply.`n"
        . "Shift+T still forces .txt in one step.",
        "Change extension (Shift+X)", "w420", g_ClipAngelNameExt)
    ClipAngelExport_DialogsEnd()
    if (ib.Result != "OK")
        return
    ext := ClipAngelExport_SanitizeExt(ib.Value)
    if (ext = "" && !g_ClipAngelNamePickOnly)
        ext := ClipAngelExport_OrigExt()
    g_ClipAngelNameExt := ext
    ClipAngelExport_UpdateHint()
    try ShowCenteredOverlay_Utils(ext != "" ? "ℹ Ext set to ." . ext . " — Enter to apply" :
        "ℹ Ext: auto (keep file type) — Enter to apply", 1400, BANNER_ACCENT_INFO)
    catch {
    }
}

ClipAngelExport_Cancel(*) {
    ClipAngelExport_CloseGui()
}

ClipAngelExport_CopySelected(*) {
    sel := ClipAngelExport_Selected()
    if (!sel) {
        try ShowCenteredOverlay_Utils("Select a name", 1200, BANNER_ACCENT_ERROR)
        catch {
        }
        return false
    }
    A_Clipboard := sel["name"]
    try ShowCenteredOverlay_Utils("Copied: " . sel["name"], 1200, BANNER_ACCENT_SUCCESS)
    catch {
    }
    return true
}

ClipAngelExport_MdFence() {
    bt := Chr(96)
    return bt . bt . bt
}

; True when text is a pack body the importers accept.
; Canonical: ===FILE: / ===PREVIEW=== or --- variants. Also =FILE: name= / =END_FILE= (single =).
ClipAngelExport_LooksLikePack(text) {
    lower := StrLower(text)
    if (InStr(lower, "===file:") || InStr(lower, "---file:")
    || InStr(lower, "===preview===") || InStr(lower, "---preview---"))
        return true
    ; Line-start single-equals markers (AI sometimes emits =FILE: …= … =END_FILE=)
    if (RegExMatch(lower, "m)^\s*=file:\s*") || RegExMatch(lower, "m)^\s*=preview\s*=")
    || RegExMatch(lower, "m)^\s*=end_file\s*="))
        return true
    return false
}

; Drop a leading ```lang line and a closing fence. text is already newline-normalized.
ClipAngelExport_UnwrapOneFence(text) {
    fence := ClipAngelExport_MdFence()
    nl := InStr(text, "`n")
    inner := nl ? SubStr(text, nl + 1) : ""
    inner := Trim(inner, "`n `t")
    if (StrLen(inner) >= 3 && SubStr(inner, -3) = fence)
        inner := Trim(SubStr(inner, 1, StrLen(inner) - 3), "`n `t")
    return inner
}

; Plain clipboard text, or the inner pack when the clip is a markdown code fence.
ClipAngelExport_ExtractPackBody(text) {
    fence := ClipAngelExport_MdFence()
    text := StrReplace(text, "`r`n", "`n")
    text := StrReplace(text, "`r", "`n")
    trimmed := Trim(text, "`n `t")
    if (!InStr(trimmed, fence))
        return trimmed
    pos := 1
    while (pos := InStr(trimmed, fence, false, pos)) {
        afterOpen := pos + 3
        nl := InStr(trimmed, "`n", false, afterOpen)
        contentStart := nl ? nl + 1 : afterOpen
        closePos := InStr(trimmed, fence, false, contentStart)
        if (!closePos)
            break
        inner := Trim(SubStr(trimmed, contentStart, closePos - contentStart), "`n `t")
        if (ClipAngelExport_LooksLikePack(inner))
            return inner
        pos := closePos + 3
    }
    if (SubStr(trimmed, 1, 3) = fence) {
        inner := ClipAngelExport_UnwrapOneFence(trimmed)
        if (inner != "")
            return inner
    }
    return trimmed
}

ClipAngelExport_ClipboardAsPackText(&errMsg := "") {
    errMsg := ""
    text := ""
    try text := A_Clipboard
    catch {
        errMsg := "Clipboard unavailable"
        return ""
    }
    if (SubStr(text, 1, 1) = Chr(0xFEFF))
        text := SubStr(text, 2)
    body := ClipAngelExport_ExtractPackBody(text)
    if (body = "") {
        errMsg := "Clipboard empty"
        return ""
    }
    return body
}

ClipAngelExport_DesktopSearchDirs() {
    dirs := []
    seen := Map()
    rawDirs := []
    try rawDirs.Push(AiQuickDownload_ResolveDesktopPath())
    catch {
    }
    rawDirs.Push(A_Desktop)
    for raw in rawDirs {
        dir := RTrim(Trim(raw), "\")
        if (dir = "" || !DirExist(dir))
            continue
        key := StrLower(dir)
        if (seen.Has(key))
            continue
        seen[key] := true
        dirs.Push(dir)
    }
    return dirs
}

; Exact filename matches on the Desktop folders this script uses. Not name-2 variants.
ClipAngelExport_SameNameDesktopPaths(fileName) {
    found := []
    if (fileName = "")
        return found
    for dir in ClipAngelExport_DesktopSearchDirs() {
        path := dir . "\" . fileName
        if (FileExist(path) && !DirExist(path))
            found.Push(path)
    }
    return found
}

ClipAngelExport_OverwriteUtf8(path, content) {
    f := FileOpen(path, "w", "UTF-8")
    if (!f)
        throw Error("Could not open " . path)
    f.Write(content)
    f.Close()
}

; Put a known pack on A_Desktop under its canonical name so the domain importer can discover it.
ClipAngelExport_PlaceCanonicalPack(outPath, fileName) {
    canon := ""
    try canon := PackImport_CanonicalDesktopPath(fileName)
    catch {
        canon := A_Desktop . "\" . fileName
    }
    if (canon = "" || StrLower(RTrim(outPath, "\")) = StrLower(RTrim(canon, "\")))
        return outPath
    try {
        FileMove(outPath, canon, 1)
        return canon
    } catch {
        try {
            FileCopy(outPath, canon, 1)
            return canon
        } catch {
            return outPath
        }
    }
}

global g_ClipAngelExportPendingImport := ""

ClipAngelExport_RunPendingImport(*) {
    global g_ClipAngelExportPendingImport
    runFn := g_ClipAngelExportPendingImport
    g_ClipAngelExportPendingImport := ""
    if (!HasMethod(runFn, "Call"))
        return
    try runFn.Call()
    catch as e {
        try ShowCenteredOverlay_Utils("Import failed: " . e.Message, 2800, BANNER_ACCENT_ERROR)
        catch {
        }
    }
}

; Shift+T (names manager): clipboard → Desktop\{selected name}.txt, overwrite.
; A markdown fence around a pack is unwrapped; plain text is written as-is.
; A catalog pack name (FINANCE_DAILY.txt, …) then runs that import and closes.
ClipAngelExport_SaveSelectedClipboardTxt(*) {
    sel := ClipAngelExport_Selected()
    if (!sel) {
        try ShowCenteredOverlay_Utils("Select a name", 1200, BANNER_ACCENT_ERROR)
        catch {
        }
        return
    }
    base := ClipAngelExport_SanitizeFileName(ClipAngelExport_ListBaseName(sel["name"]))
    if (base = "") {
        try ShowCenteredOverlay_Utils("Name is empty", 1200, BANNER_ACCENT_ERROR)
        catch {
        }
        return
    }
    errMsg := ""
    body := ClipAngelExport_ClipboardAsPackText(&errMsg)
    if (body = "") {
        try ShowCenteredOverlay_Utils(errMsg != "" ? errMsg : "Clipboard empty", 1600, BANNER_ACCENT_ERROR)
        catch {
        }
        return
    }
    desktopPath := AiQuickDownload_ResolveDesktopPath()
    if (desktopPath = "" || !DirExist(desktopPath)) {
        try ShowCenteredOverlay_Utils("Desktop folder not found", 1600, BANNER_ACCENT_ERROR)
        catch {
        }
        return
    }
    fileName := base . ".txt"
    matches := ClipAngelExport_SameNameDesktopPaths(fileName)
    ; One existing file with this name: replace that file. Do not add a second copy.
    if (matches.Length = 1)
        outPath := matches[1]
    else
        outPath := desktopPath "\" fileName
    try ClipAngelExport_OverwriteUtf8(outPath, body)
    catch {
        try ShowCenteredOverlay_Utils("Could not write " . fileName, 2000, BANNER_ACCENT_ERROR)
        catch {
        }
        return
    }
    if !FileExist(outPath) {
        try ShowCenteredOverlay_Utils("Could not write " . base . ".txt", 2000, BANNER_ACCENT_ERROR)
        catch {
        }
        return
    }
    runFn := ""
    try runFn := ImportMgmt_RunnerForFileName(fileName)
    catch {
        runFn := ""
    }
    if (HasMethod(runFn, "Call")) {
        outPath := ClipAngelExport_PlaceCanonicalPack(outPath, fileName)
        try ImportWatcher_ClaimPath(outPath)
        catch {
        }
    }
    toast := HasMethod(runFn, "Call") ? ("Importing " . fileName) : ("Desktop " . fileName)
    try ShowCenteredOverlay_Utils(toast, 1600, BANNER_ACCENT_SUCCESS)
    catch {
    }
    ; File is on the Desktop — dismiss the names list and do not reopen Import Management.
    global g_ClipAngelNameOnClose, g_ClipAngelExportPendingImport
    g_ClipAngelNameOnClose := unset
    ClipAngelExport_CloseGui()
    try ImportMgmt_CloseIfOpen()
    catch {
    }
    if (HasMethod(runFn, "Call")) {
        g_ClipAngelExportPendingImport := runFn
        SetTimer(ClipAngelExport_RunPendingImport, -150)
    }
}

; Shift+C: name is on the clipboard, so dismiss this list and skip the return-to-hub callback.
ClipAngelExport_CopySelectedAndClose(*) {
    if (!ClipAngelExport_CopySelected())
        return
    global g_ClipAngelNameOnClose
    g_ClipAngelNameOnClose := unset
    ClipAngelExport_CloseGui()
}

ClipAngelExport_ManagerClose(*) {
    global g_ClipAngelNameOnClose
    cb := g_ClipAngelNameOnClose
    g_ClipAngelNameOnClose := unset
    ClipAngelExport_CloseGui()
    if (IsSet(cb) && cb) {
        try cb.Call()
        catch {
        }
    }
}

ClipAngelExport_UpdateManagerHint() {
    global g_ClipAngelNameHint
    if (!IsObject(g_ClipAngelNameHint))
        return
    g_ClipAngelNameHint.Value :=
        "Letter  jump in list`n"
        . "Enter  copy name     Shift+C  copy and close`n"
        . "Shift+T  clipboard → name.txt, import if known, close`n"
        . "Shift+A  add     Shift+E  edit     Delete  remove     Esc / Backspace  back"
}

; Standalone CRUD + copy for clipangel_desktop_names.csv (Import Management [N]; same list as #!+9 rename picker).
ClipAngelExport_ShowNamesManager(onClose := unset) {
    global g_ClipAngelNameGui, g_ClipAngelNameLv, g_ClipAngelNameHint, g_ClipAngelNameOnClose
    if (IsObject(g_ClipAngelNameGui)) {
        try WinActivate("ahk_id " g_ClipAngelNameGui.Hwnd)
        catch {
        }
        return
    }
    ClipAngelExport_CloseGui()
    g_ClipAngelNameOnClose := onClose
    g_ClipAngelNameGui := Gui("+AlwaysOnTop +ToolWindow", "Quick Download — file names")
    g_ClipAngelNameGui.SetFont("s10", "Segoe UI")
    g_ClipAngelNameHint := g_ClipAngelNameGui.Add("Text", "x12 y10 w420 h72")
    ClipAngelExport_UpdateManagerHint()
    g_ClipAngelNameLv := g_ClipAngelNameGui.Add("ListView", "x12 y90 w420 h292 Grid -Multi", ["Name"])
    g_ClipAngelNameLv.OnEvent("DoubleClick", (*) => ClipAngelExport_CopySelected())
    g_ClipAngelNameGui.OnEvent("Close", (*) => ClipAngelExport_ManagerClose())
    g_ClipAngelNameGui.OnEvent("Escape", (*) => ClipAngelExport_ManagerClose())
    ClipAngelExport_Refresh()
    ClipAngelExport_BindHotkeys([
        ["Enter", (*) => ClipAngelExport_CopySelected()],
        ["+c", (*) => ClipAngelExport_CopySelectedAndClose()],
        ["+t", (*) => ClipAngelExport_SaveSelectedClipboardTxt()],
        ["+a", (*) => ClipAngelExport_Add()],
        ["Insert", (*) => ClipAngelExport_Add()],
        ["+e", (*) => ClipAngelExport_Edit()],
        ["Delete", (*) => ClipAngelExport_Delete()],
        ["Backspace", (*) => ClipAngelExport_ManagerClose()],
        ["Escape", (*) => ClipAngelExport_ManagerClose()]
    ])
    ClipAngelExport_CenterGui(g_ClipAngelNameGui, 450, 430)
    try g_ClipAngelNameLv.Focus()
    catch {
    }
}

; Shows rename picker. Returns final path (renamed or original if Esc/close).
; Enter = apply session ext (starts as source); Shift+T = .txt; Shift+X = change ext; Shift+N = type name.
ClipAngelExport_PromptRename(sourcePath) {
    global g_ClipAngelNameGui, g_ClipAngelNameLv, g_ClipAngelNameHint, g_ClipAngelNameSourcePath
    global g_ClipAngelNameFinalPath, g_ClipAngelNamePicked, g_ClipAngelNameExt, g_ClipAngelNameOrigExt
    global g_ClipAngelNamePickOnly
    g_ClipAngelNamePickOnly := false
    g_ClipAngelNameSourcePath := sourcePath
    g_ClipAngelNameFinalPath := sourcePath
    g_ClipAngelNamePicked := false
    g_ClipAngelNameOrigExt := ClipAngelExport_ExtFromPath(sourcePath)
    g_ClipAngelNameExt := g_ClipAngelNameOrigExt

    ClipAngelExport_CloseGui()
    g_ClipAngelNameGui := Gui("+AlwaysOnTop +ToolWindow", "Name Desktop file")
    g_ClipAngelNameGui.SetFont("s10", "Segoe UI")
    g_ClipAngelNameHint := g_ClipAngelNameGui.Add("Text", "x12 y10 w420 h72")
    ClipAngelExport_UpdateHint()
    g_ClipAngelNameLv := g_ClipAngelNameGui.Add("ListView", "x12 y90 w420 h298 Grid -Multi", ["Name"])
    g_ClipAngelNameLv.OnEvent("DoubleClick", (*) => ClipAngelExport_UseSelected())
    g_ClipAngelNameGui.OnEvent("Close", (*) => ClipAngelExport_Cancel())
    g_ClipAngelNameGui.OnEvent("Escape", (*) => ClipAngelExport_Cancel())
    ClipAngelExport_Refresh()
    ClipAngelExport_BindRenamePickerHotkeys()
    ClipAngelExport_CenterGui(g_ClipAngelNameGui, 450, 440)
    try g_ClipAngelNameLv.Focus()
    catch {
    }
    try WinWaitClose("ahk_id " g_ClipAngelNameGui.Hwnd)
    catch {
    }
    ClipAngelExport_UnbindHotkeys()
    return g_ClipAngelNameFinalPath
}

; Pre-copy name pick for #!+p [Y] / #!+9. Returns { name, ext } or false if cancelled.
; defaultExt "" = Enter keeps name only; rename later uses the real downloaded/source extension.
ClipAngelExport_PromptPickName(defaultExt := "") {
    global g_ClipAngelNameGui, g_ClipAngelNameLv, g_ClipAngelNameHint, g_ClipAngelNameSourcePath
    global g_ClipAngelNameFinalPath, g_ClipAngelNamePicked, g_ClipAngelNameExt, g_ClipAngelNameOrigExt
    global g_ClipAngelNamePickOnly, g_ClipAngelNamePickedName, g_ClipAngelNamePickedExt
    g_ClipAngelNamePickOnly := true
    g_ClipAngelNameSourcePath := ""
    g_ClipAngelNameFinalPath := ""
    g_ClipAngelNamePicked := false
    g_ClipAngelNamePickedName := ""
    g_ClipAngelNamePickedExt := ""
    g_ClipAngelNameOrigExt := ClipAngelExport_SanitizeExt(defaultExt)
    g_ClipAngelNameExt := g_ClipAngelNameOrigExt

    ClipAngelExport_CloseGui()
    g_ClipAngelNameGui := Gui("+AlwaysOnTop +ToolWindow", "Name Desktop file")
    g_ClipAngelNameGui.SetFont("s10", "Segoe UI")
    g_ClipAngelNameHint := g_ClipAngelNameGui.Add("Text", "x12 y10 w420 h72")
    ClipAngelExport_UpdateHint()
    g_ClipAngelNameLv := g_ClipAngelNameGui.Add("ListView", "x12 y90 w420 h298 Grid -Multi", ["Name"])
    g_ClipAngelNameLv.OnEvent("DoubleClick", (*) => ClipAngelExport_UseSelected())
    g_ClipAngelNameGui.OnEvent("Close", (*) => ClipAngelExport_Cancel())
    g_ClipAngelNameGui.OnEvent("Escape", (*) => ClipAngelExport_Cancel())
    ClipAngelExport_Refresh()
    ClipAngelExport_BindRenamePickerHotkeys()
    ClipAngelExport_CenterGui(g_ClipAngelNameGui, 450, 440)
    try g_ClipAngelNameLv.Focus()
    catch {
    }
    try WinWaitClose("ahk_id " g_ClipAngelNameGui.Hwnd)
    catch {
    }
    ClipAngelExport_UnbindHotkeys()
    g_ClipAngelNamePickOnly := false
    if (!g_ClipAngelNamePicked || g_ClipAngelNamePickedName = "")
        return false
    return { name: g_ClipAngelNamePickedName, ext: g_ClipAngelNamePickedExt }
}

; Rename a staging Desktop file to baseName+ext (no GUI). Returns final path or "".
ClipAngelExport_RenameStaging(sourcePath, baseName, ext := "") {
    clean := ClipAngelExport_SanitizeFileName(baseName)
    if (clean = "" || sourcePath = "" || !FileExist(sourcePath))
        return ""
    ext := ClipAngelExport_SanitizeExt(ext)
    SplitPath(sourcePath, , &desktopDir)
    dest := ClipAngelExport_UniqueNamedPath(desktopDir, clean, ext)
    if (dest = sourcePath)
        return sourcePath
    try {
        FileMove(sourcePath, dest)
        return dest
    } catch {
        return ""
    }
}

; True when the Desktop name pick is Palace quick image (registry PALACE_QUICK_IMAGE).
ClipAngelExport_IsPalaceQuickImageName(name) {
    bare := ClipAngelExport_ListBaseName(ClipAngelExport_SanitizeFileName(name))
    if (bare = "")
        return false
    ; Exact registry name, or UniqueNamedPath / Maps batch suffixes (_02, -2).
    return RegExMatch(StrUpper(bare), "^PALACE_QUICK_IMAGE(_\d+|-\d+)?$")
}

; After a successful Desktop save as PALACE_QUICK_IMAGE → Import Management [Q].
ClipAngelExport_MaybeRunPalaceQuickImage(baseName) {
    if (!ClipAngelExport_IsPalaceQuickImageName(baseName))
        return
    ; Defer so ClipAngel lock / success toast finish before the palace picker.
    SetTimer((*) => ImportMgmt_RunQuickImage(), -150)
}

; #!+p intent-flow context: destination keys at gesture time; copy starts only after choice.
; choice: "" until P/D/Y/F/I/R/W/O; "cancel" on N/Esc/timeout. copyDone/copyOk set by Gemini worker.
; gen: increments each flow so a stale copy worker cannot touch a newer session.
global g_HotkeyCopy_FlowGen := 0
global g_HotkeyCopy_Flow := {
    active: false,
    gen: 0,
    isCode: false,
    originHwnd: 0,
    companion: "",
    choice: "",
    copyDone: false,
    copyOk: false,
    copyErr: "",
    wPickDone: false,
    yPickDone: false,
    targetHwnd: 0,
    autoSend: false,
    desktopName: "",
    desktopExt: ""
}
; Back-compat alias used by destination handlers (origin / companion / isCode).
global g_HotkeyCopy_PostCopyContext := g_HotkeyCopy_Flow
; Set by Gemini\hotkey_read_copy.ahk to (isCode, gen) => run copy worker. Empty when Utils hosts alone.
global g_HotkeyCopy_StartCopyCb := ""
; Double-tap state lives here so cancel/choice can disarm it. The #!+p hotkey is in Gemini.
global g_HotkeyCopy_DoubleTapArmed := false
global g_HotkeyCopy_DoubleTapTimer := 0
global g_HotkeyCopy_BlockCodeUpgrade := false

; Stop treating a second #!+p as "copy code" after the user picks or dismisses.
HotkeyCopy_DisarmDoubleTap() {
    global g_HotkeyCopy_DoubleTapArmed, g_HotkeyCopy_DoubleTapTimer, g_HotkeyCopy_BlockCodeUpgrade
    g_HotkeyCopy_DoubleTapArmed := false
    g_HotkeyCopy_BlockCodeUpgrade := true
    if (g_HotkeyCopy_DoubleTapTimer) {
        try SetTimer(g_HotkeyCopy_DoubleTapTimer, 0)
        catch {
        }
        g_HotkeyCopy_DoubleTapTimer := 0
    }
}

HotkeyCopy_FlowReset(isCode := false, originHwnd := 0, companion := "") {
    global g_HotkeyCopy_Flow, g_HotkeyCopy_PostCopyContext, g_HotkeyCopy_FlowGen
    g_HotkeyCopy_FlowGen += 1
    g_HotkeyCopy_Flow := {
        active: true,
        gen: g_HotkeyCopy_FlowGen,
        isCode: isCode,
        originHwnd: originHwnd,
        companion: companion,
        choice: "",
        copyDone: false,
        copyOk: false,
        copyErr: "",
        wPickDone: false,
        yPickDone: false,
        targetHwnd: 0,
        autoSend: false,
        desktopName: "",
        desktopExt: ""
    }
    g_HotkeyCopy_PostCopyContext := g_HotkeyCopy_Flow
    return g_HotkeyCopy_Flow.gen
}

HotkeyCopy_ClosePostCopyBanner() {
    try StandardLoadingBar_CloseKeysOverlay()
    catch {
    }
    try StandardLoadingBar_Hide(0)
    catch {
    }
}

HotkeyCopy_OnIntentCancel(*) {
    global g_HotkeyCopy_Flow
    HotkeyCopy_DisarmDoubleTap()
    if (g_HotkeyCopy_Flow.active && g_HotkeyCopy_Flow.choice = "")
        g_HotkeyCopy_Flow.choice := "cancel"
    g_HotkeyCopy_Flow.active := false
    HotkeyCopy_ClosePostCopyBanner()
}

; Record destination choice, then start copy (async). Dispatch runs from OnCopyWorkerDone.
; Must return quickly — a Sleep-wait on the F/Y/… hotkey thread would interrupt the copy worker.
; [Y]/[W]: interactive UI first (Desktop name / paste window), then copy, then act.
HotkeyCopy_FinalizeIntent(choice) {
    global g_HotkeyCopy_Flow, g_HotkeyCopy_PostCopyContext
    HotkeyCopy_DisarmDoubleTap()
    if (!g_HotkeyCopy_Flow.active)
        return
    if (g_HotkeyCopy_Flow.choice != "" && g_HotkeyCopy_Flow.choice != choice)
        return
    g_HotkeyCopy_Flow.choice := choice
    HotkeyCopy_ClosePostCopyBanner()

    if (choice = "Y") {
        SetTimer((*) => HotkeyCopy_YRunNameThenCopy(), -1)
        return
    }
    if (choice = "W") {
        SetTimer((*) => HotkeyCopy_WRunPickerThenCopy(), -1)
        return
    }

    if (g_HotkeyCopy_Flow.copyDone) {
        HotkeyCopy_DispatchChoice()
        return
    }

    StandardLoadingBar_Show("⏳ Copying...", BANNER_ACCENT_INTERMEDIATE)
    HotkeyCopy_StartCopyForCurrentFlow()
}

; Schedule companion copy via callback registered by Gemini (Func("name") throws "Invalid base" in v2).
HotkeyCopy_StartCopyForCurrentFlow() {
    global g_HotkeyCopy_Flow, g_HotkeyCopy_StartCopyCb
    gen := g_HotkeyCopy_Flow.gen
    isCode := g_HotkeyCopy_Flow.isCode
    if (g_HotkeyCopy_StartCopyCb = "") {
        g_HotkeyCopy_Flow.copyDone := true
        g_HotkeyCopy_Flow.copyOk := false
        g_HotkeyCopy_Flow.copyErr := "Copy failed – Gemini.ahk not loaded"
        HotkeyCopy_DispatchChoice()
        return
    }
    try {
        cb := g_HotkeyCopy_StartCopyCb
        SetTimer((*) => cb(isCode, gen), -1)
    } catch {
        g_HotkeyCopy_Flow.copyDone := true
        g_HotkeyCopy_Flow.copyOk := false
        g_HotkeyCopy_Flow.copyErr := "Copy failed – Gemini.ahk not loaded"
        HotkeyCopy_DispatchChoice()
    }
}

; Run destination (or error) after choice + copy outcome are both known.
HotkeyCopy_DispatchChoice() {
    global g_HotkeyCopy_Flow, g_HotkeyCopy_PostCopyContext
    choice := g_HotkeyCopy_Flow.choice
    if (choice = "" || choice = "cancel") {
        g_HotkeyCopy_Flow.active := false
        return
    }
    try StandardLoadingBar_Hide(0)
    catch {
    }
    if (!g_HotkeyCopy_Flow.copyOk) {
        err := g_HotkeyCopy_Flow.copyErr != "" ? g_HotkeyCopy_Flow.copyErr : "Copy failed"
        ShowCenteredOverlay_Utils("❌ " err, 2500, BANNER_ACCENT_ERROR)
        g_HotkeyCopy_Flow.active := false
        return
    }

    g_HotkeyCopy_PostCopyContext := g_HotkeyCopy_Flow
    try {
        switch choice {
            case "P":
                HotkeyCopy_DoCopyOnly()
            case "D":
                HotkeyCopy_DoDisplay()
            case "Y":
                HotkeyCopy_DoConfirmDesktop()
            case "F":
                HotkeyCopy_DoFavoriteClip()
            case "R":
                HotkeyCopy_DoRead()
            case "W":
                HotkeyCopy_DoPasteWindow()
            case "O":
                HotkeyCopy_DoClipAngelEdit()
            case "I":
                HotkeyCopy_DoImport()
            case "7":
                HotkeyCopy_DoPasteDesktop7()
        }
    } finally {
        g_HotkeyCopy_Flow.active := false
    }
}

; Called from Gemini copy worker when companion copy finishes (success or fail).
; gen: flow generation captured when the worker started; ignore if a newer flow replaced it.
HotkeyCopy_OnCopyWorkerDone(ok, err := "", gen := 0) {
    global g_HotkeyCopy_Flow
    if (gen && g_HotkeyCopy_Flow.gen != gen)
        return
    g_HotkeyCopy_Flow.copyDone := true
    g_HotkeyCopy_Flow.copyOk := ok
    g_HotkeyCopy_Flow.copyErr := err

    if (g_HotkeyCopy_Flow.choice = "W") {
        if (g_HotkeyCopy_Flow.wPickDone)
            HotkeyCopy_WTryFinishPaste()
        return
    }
    if (g_HotkeyCopy_Flow.choice = "Y") {
        if (g_HotkeyCopy_Flow.yPickDone)
            HotkeyCopy_YTryFinishExport()
        return
    }

    if (g_HotkeyCopy_Flow.choice != "" && g_HotkeyCopy_Flow.choice != "cancel") {
        HotkeyCopy_DispatchChoice()
        return
    }

    ; No destination (cancelled / timed out before choice) — drop result quietly.
    g_HotkeyCopy_Flow.active := false
}

ClipAngelExport_OnCancelDesktop(*) {
    HotkeyCopy_OnIntentCancel()
}

; [P] Copy to clipboard only (no Desktop / Favorite / Read / paste / Clip Angel / Import).
HotkeyCopy_OnCopyOnly(*) {
    HotkeyCopy_FinalizeIntent("P")
}

; [I] Copy, then run the Import Management workflow whose FILE sections match the pack.
HotkeyCopy_OnImport(*) {
    HotkeyCopy_FinalizeIntent("I")
}

HotkeyCopy_DoImport() {
    try ScriptSoundPlay(A_ScriptDir . "\assets\sounds\copy.wav")
    catch {
    }
    try ImportMgmt_RunClassifiedClipboard()
    catch as e {
        ShowCenteredOverlay_Utils("❌ Import failed: " (e.Message ? e.Message : "unknown"), 2800, BANNER_ACCENT_ERROR)
    }
}

HotkeyCopy_DoCopyOnly() {
    global g_HotkeyCopy_PostCopyContext
    try ScriptSoundPlay(A_ScriptDir . "\assets\sounds\copy.wav")
    ShowCenteredOverlay_Utils("✅ Copied", 800, BANNER_ACCENT_SUCCESS)
    originHwnd := g_HotkeyCopy_PostCopyContext.originHwnd
    if (originHwnd && WinExist("ahk_id " originHwnd)) {
        WinActivate("ahk_id " originHwnd)
        if (!WinActive("ahk_id " originHwnd))
            WinWaitActive("ahk_id " originHwnd, , 0.5)
    }
}

; [D] Copy, restore origin window, show full reply banner (same UX as #!+8 / D2C [D]).
HotkeyCopy_OnDisplay(*) {
    global g_HotkeyCopy_Flow
    ; The prompt may have followed the user off the companion. Remember that screen
    ; before FinalizeIntent closes the prompt and the copy focuses the companion.
    try g_HotkeyCopy_Flow.displayWork := ShowCopiedResponse_CapturePromptWorkArea()
    catch {
    }
    HotkeyCopy_FinalizeIntent("D")
}

HotkeyCopy_DoDisplay() {
    global g_HotkeyCopy_PostCopyContext
    try ScriptSoundPlay(A_ScriptDir . "\assets\sounds\copy.wav")
    originHwnd := g_HotkeyCopy_PostCopyContext.originHwnd
    if (originHwnd && WinExist("ahk_id " originHwnd)) {
        WinActivate("ahk_id " originHwnd)
        if (!WinActive("ahk_id " originHwnd))
            WinWaitActive("ahk_id " originHwnd, , 0.5)
    }
    ; Defer so any pending KeyWrapper CloseKeysOverlay cannot tear down the result banner.
    bt := A_Clipboard
    place := ""
    try place := g_HotkeyCopy_PostCopyContext.displayWork
    catch {
    }
    if (!IsObject(place) || place = "")
        place := originHwnd
    SetTimer((*) => ShowCopiedResponseBanner(bt, place), -1)
}

ClipAngelExport_OnConfirmDesktop(*) {
    HotkeyCopy_FinalizeIntent("Y")
}

HotkeyCopy_OnPasteDesktop7(*) {
    HotkeyCopy_FinalizeIntent("7")
}

HotkeyCopy_DoPasteDesktop7() {
    errMsg := ""
    outPath := ClipAngelExport_SaveClipboardToDesktop(&errMsg)
    if (outPath = "") {
        ClipAngel_WaitForClipboardIngest()
        outPath := ClipAngelExport_PasteFirstClipToDesktop()
    }
    if (outPath = "") {
        msg := errMsg != "" ? errMsg : "Paste file to Desktop failed"
        ShowCenteredOverlay_Utils("❌ " . msg, 2500, BANNER_ACCENT_ERROR)
        return
    }
    SplitPath(outPath, &name)
    if (StrLen(name) > 48)
        name := SubStr(name, 1, 45) "..."
    ShowCenteredOverlay_Utils("📎 Pasted to Desktop: " . name, 2000, BANNER_ACCENT_SUCCESS)
    try ScriptSoundPlay(A_ScriptDir . "\assets\sounds\clip-paste-desktop.mp3")
    catch {
    }
}

ClipAngelExport_OnFavoriteClip(*) {
    HotkeyCopy_FinalizeIntent("F")
}

HotkeyCopy_DoConfirmDesktop() {
    ClipAngel_WaitForClipboardIngest()
    ClipAngel_ExportLastClipToDesktop()
}

; [Y] Name Desktop file first, then copy, then save+rename (no companion focus during name UI).
; PALACE_QUICK_IMAGE → then Import Management [Q] (Palace quick image).
; Same auto-import after #!+9 Quick Download rename (ClickSeqScript_DesktopCut skips cut).
HotkeyCopy_YRunNameThenCopy() {
    global g_HotkeyCopy_Flow, g_HotkeyCopy_PostCopyContext
    if (!g_HotkeyCopy_Flow.active || g_HotkeyCopy_Flow.choice != "Y")
        return
    defaultExt := ""
    picked := ClipAngelExport_PromptPickName(defaultExt)
    if (!IsObject(picked)) {
        g_HotkeyCopy_Flow.active := false
        g_HotkeyCopy_Flow.choice := "cancel"
        return
    }
    g_HotkeyCopy_Flow.desktopName := picked.name
    g_HotkeyCopy_Flow.desktopExt := picked.ext
    g_HotkeyCopy_Flow.yPickDone := true
    g_HotkeyCopy_PostCopyContext := g_HotkeyCopy_Flow
    if (g_HotkeyCopy_Flow.copyDone) {
        HotkeyCopy_YTryFinishExport()
        return
    }
    StandardLoadingBar_Show("⏳ Copying...", BANNER_ACCENT_INTERMEDIATE)
    HotkeyCopy_StartCopyForCurrentFlow()
}

HotkeyCopy_YTryFinishExport() {
    global g_HotkeyCopy_Flow
    if (!g_HotkeyCopy_Flow.active || g_HotkeyCopy_Flow.choice != "Y")
        return
    if (!g_HotkeyCopy_Flow.yPickDone || !g_HotkeyCopy_Flow.copyDone)
        return
    try StandardLoadingBar_Hide(0)
    catch {
    }
    if (!g_HotkeyCopy_Flow.copyOk) {
        err := g_HotkeyCopy_Flow.copyErr != "" ? g_HotkeyCopy_Flow.copyErr : "Copy failed"
        ShowCenteredOverlay_Utils("❌ " err, 2500, BANNER_ACCENT_ERROR)
        g_HotkeyCopy_Flow.active := false
        return
    }
    g_HotkeyCopy_Flow.active := false
    desktopName := g_HotkeyCopy_Flow.desktopName
    desktopExt := g_HotkeyCopy_Flow.desktopExt
    if !ClipAngel_TryAcquireAutomationLock()
        return
    savedClip := ClipboardAll()
    savedOk := false
    try {
        StandardLoadingBar_Show("⏳ Clip Angel: exporting...", BANNER_ACCENT_INTERMEDIATE, { passive: true, fontSize: 17 })
        ClipAngel_WaitForClipboardIngest()
        errMsg := ""
        outPath := ClipAngelExport_SaveClipboardToDesktop(&errMsg)
        if (outPath = "")
            outPath := ClipAngelExport_PasteFirstClipToDesktop()
        if (outPath = "") {
            msg := errMsg != "" ? errMsg : "Paste file to Desktop failed"
            ShowCenteredOverlay_Utils("❌ " . msg, 2500, BANNER_ACCENT_ERROR)
            return
        }
        ; desktopExt from picker: "" = keep staging type; "txt" (Shift+T) forces .txt; Shift+X sets other.
        finalExt := desktopExt
        if (finalExt = "")
            finalExt := ClipAngelExport_ExtFromPath(outPath)
        finalPath := ClipAngelExport_RenameStaging(outPath, desktopName, finalExt)
        if (finalPath = "")
            finalPath := outPath
        try StandardLoadingBar_Hide(0)
        catch {
        }
        SplitPath(finalPath, &name)
        if (StrLen(name) > 48)
            name := SubStr(name, 1, 45) "..."
        ShowCenteredOverlay_Utils("✅ Saved: " name, 2200, BANNER_ACCENT_SUCCESS)
        try ScriptSoundPlay(A_ScriptDir . "\assets\sounds\copy.wav")
        savedOk := true
    } catch Error as e {
        ShowCenteredOverlay_Utils("❌ Clip Angel export failed: " . e.Message, 2500, BANNER_ACCENT_ERROR)
    } finally {
        try A_Clipboard := savedClip
        catch {
        }
        try StandardLoadingBar_Hide(0)
        catch {
        }
        ClipAngel_ReleaseAutomationLock()
    }
    if (savedOk)
        ClipAngelExport_MaybeRunPalaceQuickImage(desktopName)
}

HotkeyCopy_DoFavoriteClip() {
    clip := Trim(A_Clipboard)
    if (clip = "" || StrLen(clip) < 10) {
        ShowCenteredOverlay_Utils("❌ Nothing to favorite - clipboard empty or too short", 2000, BANNER_ACCENT_ERROR)
        return
    }
    MarkLastClipAsFavorite("first", true)
}

; [R] Read aloud already-copied message (1× only; skip for code / Enterprise).
; Uses Gemini.ahk IPC (same as D2C DoCopyCore) so Utils need not call Gemini-only functions.
HotkeyCopy_OnRead(*) {
    HotkeyCopy_FinalizeIntent("R")
}

HotkeyCopy_DoRead() {
    global g_HotkeyCopy_PostCopyContext
    companion := g_HotkeyCopy_PostCopyContext.companion
    if (companion = "enterprise") {
        ShowCenteredOverlay_Utils("❌ Read aloud not supported for Gemini Enterprise", 2500, BANNER_ACCENT_ERROR)
        return
    }
    originHwnd := g_HotkeyCopy_PostCopyContext.originHwnd
    WM_TRIGGER_READ_ALOUD := 0x8004
    WM_TRIGGER_COPILOT_READ_ALOUD := 0x8006
    wmRead := (companion = "copilot") ? WM_TRIGGER_COPILOT_READ_ALOUD : WM_TRIGGER_READ_ALOUD
    targetHwnd := GetGeminiScriptMsgTargetHwnd()
    if (!targetHwnd) {
        ShowCenteredOverlay_Utils("❌ Gemini.ahk not running", 2000, BANNER_ACCENT_ERROR)
        return
    }
    prevDH := A_DetectHiddenWindows
    DetectHiddenWindows true
    try {
        ; wParam=1: already copied; skip internal Copy. lParam: origin for focus restore.
        SendMessage(wmRead, 1, originHwnd, , "ahk_id " targetHwnd, , , , 120000)
    } catch {
        ShowCenteredOverlay_Utils("❌ Read aloud failed or timed out", 4000, BANNER_ACCENT_ERROR)
    } finally {
        DetectHiddenWindows prevDH
    }
}

; [W] Paste clipboard to a picked visible window (same as D2C Send dictation? W / #!+L).
HotkeyCopy_OnPasteWindow(*) {
    HotkeyCopy_FinalizeIntent("W")
}

; [W] Pick window first (no companion focus steal), then copy, then paste.
HotkeyCopy_WRunPickerThenCopy() {
    global g_HotkeyCopy_Flow, g_HotkeyCopy_PostCopyContext
    if (!g_HotkeyCopy_Flow.active || g_HotkeyCopy_Flow.choice != "W")
        return
    originHwnd := g_HotkeyCopy_Flow.originHwnd
    if (!originHwnd)
        try originHwnd := WinGetID("A")
    picked := D2C_FlowManager.GetInstance().PickVisiblePasteTargetAndAutoSend(originHwnd)
    if (!picked) {
        g_HotkeyCopy_Flow.active := false
        g_HotkeyCopy_Flow.choice := "cancel"
        return
    }
    g_HotkeyCopy_Flow.targetHwnd := picked.targetHwnd
    g_HotkeyCopy_Flow.autoSend := picked.autoSend
    g_HotkeyCopy_Flow.wPickDone := true
    g_HotkeyCopy_PostCopyContext := g_HotkeyCopy_Flow
    if (g_HotkeyCopy_Flow.copyDone) {
        HotkeyCopy_WTryFinishPaste()
        return
    }
    StandardLoadingBar_Show("⏳ Copying...", BANNER_ACCENT_INTERMEDIATE)
    HotkeyCopy_StartCopyForCurrentFlow()
}

HotkeyCopy_WTryFinishPaste() {
    global g_HotkeyCopy_Flow
    if (!g_HotkeyCopy_Flow.active || g_HotkeyCopy_Flow.choice != "W")
        return
    if (!g_HotkeyCopy_Flow.wPickDone || !g_HotkeyCopy_Flow.copyDone)
        return
    try StandardLoadingBar_Hide(0)
    catch {
    }
    if (!g_HotkeyCopy_Flow.copyOk) {
        err := g_HotkeyCopy_Flow.copyErr != "" ? g_HotkeyCopy_Flow.copyErr : "Copy failed"
        ShowCenteredOverlay_Utils("❌ " err, 2500, BANNER_ACCENT_ERROR)
        g_HotkeyCopy_Flow.active := false
        return
    }
    targetHwnd := g_HotkeyCopy_Flow.targetHwnd
    autoSend := g_HotkeyCopy_Flow.autoSend
    originHwnd := g_HotkeyCopy_Flow.originHwnd
    g_HotkeyCopy_Flow.active := false
    try {
        D2C_FlowManager.GetInstance()._FinishDeferredPaste(targetHwnd, "", autoSend, originHwnd)
    } catch as e {
        ShowCenteredOverlay_Utils("❌ Paste failed: " (e.Message ? e.Message : "unknown"), 2500, BANNER_ACCENT_ERROR)
    }
}

HotkeyCopy_DoPasteWindow() {
    global g_HotkeyCopy_PostCopyContext
    originHwnd := g_HotkeyCopy_PostCopyContext.originHwnd
    D2C_FlowManager.GetInstance().PasteClipboardToVisibleWindow(originHwnd)
}

; [O] Open Clip Angel on newest clip and Edit text (F4) — same path as D2C Send dictation? O.
HotkeyCopy_OnClipAngelEdit(*) {
    HotkeyCopy_FinalizeIntent("O")
}

HotkeyCopy_DoClipAngelEdit() {
    global g_HotkeyCopy_PostCopyContext
    if !ClipAngel_TryAcquireAutomationLock()
        return

    StandardLoadingBar_Show("⏳ Clip Angel: opening...", BANNER_ACCENT_INTERMEDIATE)
    try {
        originHwnd := g_HotkeyCopy_PostCopyContext.originHwnd
        if (!originHwnd)
            try originHwnd := WinGetID("A")
        originMon := GetAhkMonitorIndexFromHwnd(originHwnd)

        if (!ClipAngel_OpenNative("p", originMon, false)) {
            StandardLoadingBar_Update("❌ Clip Angel: window not found", BANNER_ACCENT_ERROR)
            return
        }
        clipHwnd := ClipAngel_MainHwnd()
        if (!clipHwnd || !WinWaitActive("ahk_id " clipHwnd, , 0.5)) {
            StandardLoadingBar_Update("❌ Clip Angel: failed to activate", BANNER_ACCENT_ERROR)
            return
        }

        StandardLoadingBar_Update("⏳ Clip Angel: opening editor...", BANNER_ACCENT_INTERMEDIATE)
        priorSendLevel := A_SendLevel
        SendLevel 0
        SendInput "{F4}"
        SendLevel priorSendLevel

        StandardLoadingBar_Update("✅ Clip Angel: ready", BANNER_ACCENT_SUCCESS)
    } finally {
        StandardLoadingBar_Hide(350)
        ClipAngel_ReleaseAutomationLock()
    }
}

; At #!+p 1×/2× gesture confirm: 5s destination banner; copy starts only after P/D/Y/F/I/R/W/O.
; isCode: true for double-tap code copy (omits Read aloud). Returns flow gen for the copy worker.
HotkeyCopy_ShowIntentBanner(isCode := false, originHwnd := 0, companion := "") {
    global g_HotkeyCopy_Flow, g_HotkeyCopy_PostCopyContext
    if (!isCode && companion = "") {
        try companion := ResolveGlobalAICompanionFast()
        catch {
            companion := ""
        }
    }
    gen := HotkeyCopy_FlowReset(isCode, originHwnd, companion)
    g_HotkeyCopy_PostCopyContext := g_HotkeyCopy_Flow

    keyCallbacks := Map(
        "P", HotkeyCopy_OnCopyOnly,
        "D", HotkeyCopy_OnDisplay,
        "Y", ClipAngelExport_OnConfirmDesktop,
        "7", HotkeyCopy_OnPasteDesktop7,
        "F", ClipAngelExport_OnFavoriteClip,
        "I", HotkeyCopy_OnImport,
        "W", HotkeyCopy_OnPasteWindow,
        "O", HotkeyCopy_OnClipAngelEdit,
        "N", HotkeyCopy_OnIntentCancel,
        "Escape", HotkeyCopy_OnIntentCancel)

    ; Read aloud only for full message (1×); Enterprise has no read-aloud path yet.
    if (!isCode && companion != "enterprise")
        keyCallbacks["R"] := HotkeyCopy_OnRead

    if (isCode) {
        title := "❓ Copy code — what next? (5s)"
        pk := "[P] Copy  [D] Display  [Y] Desktop  [7] Paste Desktop  [F] Favorite  [I] Import  [W] Paste window  [O] Clip Angel  [N] No"
    } else if (companion = "enterprise") {
        title := "❓ Copy message — what next? (5s)"
        pk := "[P] Copy  [D] Display  [Y] Desktop  [7] Paste Desktop  [F] Favorite  [I] Import  [W] Paste window  [O] Clip Angel  [N] No"
    } else {
        title := "❓ Copy message — what next? (5s)"
        pk :=
            "[P] Copy  [D] Display  [Y] Desktop  [7] Paste Desktop  [F] Favorite  [I] Import  [R] Read  [W] Paste window  [O] Clip Angel  [N] No"
    }

    timeoutMs := 5000
    try timeoutMs := D2C_SUBMIT_MENU_TIMEOUT_MS
    catch {
        timeoutMs := 5000
    }

    StandardLoadingBar_ShowWithKeys(
        title,
        keyCallbacks,
        timeoutMs,
        0,
        HotkeyCopy_OnIntentCancel,
        BANNER_ACCENT_INTERMEDIATE,
        900,
        17,
        "",
        false,
        pk,
        true,
        true)
    return gen
}

; Upgrade an active 1x message banner to 2x code mode in place (no GUI destroy/recreate).
HotkeyCopy_UpgradeIntentBannerToCode() {
    global g_HotkeyCopy_Flow, g_HotkeyCopy_PostCopyContext, g_StandardLoadingBarIsKeysOverlay
    if (!g_HotkeyCopy_Flow.active || g_HotkeyCopy_Flow.choice != "" || !g_StandardLoadingBarIsKeysOverlay)
        return false
    g_HotkeyCopy_Flow.isCode := true
    g_HotkeyCopy_PostCopyContext.isCode := true
    timeoutMs := 5000
    try timeoutMs := D2C_SUBMIT_MENU_TIMEOUT_MS
    catch {
        timeoutMs := 5000
    }
    title := "❓ Copy code — what next? (5s)"
    pk := "[P] Copy  [D] Display  [Y] Desktop  [7] Paste Desktop  [F] Favorite  [I] Import  [W] Paste window  [O] Clip Angel  [N] No"
    return StandardLoadingBar_UpdateKeysOverlay(title, pk, ["R", "r"], timeoutMs)
}

; Back-compat name → intent banner (copy still starts only after a destination key).
HotkeyCopy_ShowPostCopyBanner(isCode := false, originHwnd := 0) {
    return HotkeyCopy_ShowIntentBanner(isCode, originHwnd)
}

; Back-compat aliases.
ClipAngelExport_PromptAfterHotkeyCopy() {
    HotkeyCopy_ShowIntentBanner(false)
}

ClipAngelExport_PromptAfterCodeCopy() {
    HotkeyCopy_ShowIntentBanner(true)
}

ClipAngel_ExportLastClipToDesktop() {
    if !ClipAngel_TryAcquireAutomationLock()
        return
    savedClip := ClipboardAll()
    savedOk := false
    savedBaseName := ""
    try {
        StandardLoadingBar_Show("⏳ Clip Angel: exporting...", BANNER_ACCENT_INTERMEDIATE, { passive: true, fontSize: 17 })
        outPath := ""
        errMsg := ""
        clipboardFirst := true
        try clipboardFirst := CLIPANGEL_EXPORT_CLIPBOARD_FIRST
        catch {
            clipboardFirst := true
        }
        if (clipboardFirst)
            outPath := ClipAngelExport_SaveClipboardToDesktop(&errMsg)
        if (outPath = "")
            outPath := ClipAngelExport_PasteFirstClipToDesktop()
        if (outPath = "") {
            msg := errMsg != "" ? errMsg : "Paste file to Desktop failed"
            ShowCenteredOverlay_Utils("❌ " . msg, 2500, BANNER_ACCENT_ERROR)
            return
        }
        try StandardLoadingBar_Hide(0)
        catch {
        }
        finalPath := ClipAngelExport_PromptRename(outPath)
        SplitPath(finalPath, &name)
        savedBaseName := ClipAngelExport_ListBaseName(name)
        if (StrLen(name) > 48)
            name := SubStr(name, 1, 45) "..."
        ShowCenteredOverlay_Utils("✅ Saved: " name, 2200, BANNER_ACCENT_SUCCESS)
        try ScriptSoundPlay(A_ScriptDir . "\assets\sounds\copy.wav")
        savedOk := true
    } catch Error as e {
        ShowCenteredOverlay_Utils("❌ Clip Angel export failed: " . e.Message, 2500, BANNER_ACCENT_ERROR)
    } finally {
        try A_Clipboard := savedClip
        catch {
        }
        try StandardLoadingBar_Hide(0)
        catch {
        }
        ClipAngel_ReleaseAutomationLock()
    }
    if (savedOk)
        ClipAngelExport_MaybeRunPalaceQuickImage(savedBaseName)
}

RegisterMacro(ClipAngel_ExportLastClipToDesktop, "📎 ClipAngel last clip → Desktop", "c")