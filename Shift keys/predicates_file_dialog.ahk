; =============================================================================
; Shift keys module: predicates_file_dialog.ahk
; IsFileDialogActive predicate
; Extracted verbatim from Shift keys.ahk; loaded via #include into the
; Shift keys.ahk process, which remains the entry point / source of truth.
; =============================================================================

global g_FileDialog_CacheHwnd := 0
global g_FileDialog_CacheTitle := ""
global g_FileDialog_CacheResult := false

IsFileDialogActive() {
    global EFF_CACHE_FILE_DIALOG_HOTIF
    if (!IsSet(EFF_CACHE_FILE_DIALOG_HOTIF) || !EFF_CACHE_FILE_DIALOG_HOTIF)
        return IsFileDialogActive_Legacy()

    HookTiming_Begin("IsFileDialogActive")
    try
        return IsFileDialogActive_CachedRun()
    finally
        HookTiming_End("IsFileDialogActive")
}

IsFileDialogActive_CachedRun() {
    global g_FileDialog_CacheHwnd, g_FileDialog_CacheTitle, g_FileDialog_CacheResult
    hwnd := WinActive("A")
    if !hwnd
        return false

    winClass := ""
    try winClass := WinGetClass("ahk_id " hwnd)
    if (winClass != "#32770")
        return false

    winTitle := ""
    try winTitle := WinGetTitle("ahk_id " hwnd)

    if (hwnd = g_FileDialog_CacheHwnd && winTitle = g_FileDialog_CacheTitle && WinExist("ahk_id " hwnd))
        return g_FileDialog_CacheResult

    result := IsFileDialogActive_Probe(hwnd, winTitle)
    g_FileDialog_CacheHwnd := hwnd
    g_FileDialog_CacheTitle := winTitle
    g_FileDialog_CacheResult := result
    return result
}

IsFileDialogActive_Probe(hwnd, winTitle) {
    winExe := ""
    try winExe := WinGetProcessName("ahk_id " hwnd)

    ; Exclude Outlook Reminders which can share dialog-like traits (classic + new Outlook / olk.exe)
    try {
        if (winExe = "OUTLOOK.EXE" || StrLower(winExe) = "olk.exe") {
            if RegExMatch(winTitle, "i)Reminder")
                return false
        }
    } catch Error {
    }

    try {
        root := UIA.ElementFromHandle(hwnd)
        rootType := ""
        rootLocalizedType := ""
        rootName := ""
        try rootType := root.Type
        try rootLocalizedType := root.LocalizedType
        try rootName := root.Name

        if (rootType = UIA.Type.Window && rootLocalizedType = "dialog")
            return true

        if (rootType = UIA.Type.Window) {
            fileDialogNames := ["Save As", "Open", "Browse", "Select File", "Choose File",
                "Salvar como", "Abrir", "Procurar", "Selecionar arquivo",
                "Guardar como", "Guardar", "Explorar"]
            for dialogName in fileDialogNames {
                if (InStr(rootName, dialogName, false))
                    return true
            }
        }

        try {
            txt := WinGetText("ahk_id " hwnd)
            if InStr(txt, "Namespace Tree Control") || InStr(txt, "Controle da Ãrvore de Namespace")
                return true
        } catch {
        }
        return false
    } catch Error as e {
        return false
    }
}

IsFileDialogActive_Legacy() {
    hwnd := WinActive("A")
    if !hwnd {
        return false
    }

    winClass := ""
    winTitle := ""
    winExe := ""
    try winClass := WinGetClass("ahk_id " hwnd)
    try winTitle := WinGetTitle("ahk_id " hwnd)
    try winExe := WinGetProcessName("ahk_id " hwnd)
    if winClass != "#32770" {
        return false
    }

    ; Exclude Outlook Reminders which can share dialog-like traits (classic + new Outlook / olk.exe)
    try {
        if (winExe = "OUTLOOK.EXE" || StrLower(winExe) = "olk.exe") {
            if RegExMatch(winTitle, "i)Reminder") {
                return false
            }
        }
    } catch Error {
    }

    try {
        root := UIA.ElementFromHandle(hwnd)

        ; Check UIA properties: Type = Window (50032) and LocalizedType = "dialog"
        rootType := ""
        rootLocalizedType := ""
        rootName := ""
        try rootType := root.Type
        try rootLocalizedType := root.LocalizedType
        try rootName := root.Name

        ; Primary check: Type must be Window and LocalizedType must be "dialog"
        if (rootType = UIA.Type.Window && rootLocalizedType = "dialog") {
            return true
        }

        ; Fallback 1: Check if window name matches common file dialog names
        ; This handles cases where LocalizedType might vary by language/application
        if (rootType = UIA.Type.Window) {
            fileDialogNames := ["Save As", "Open", "Browse", "Select File", "Choose File",
                "Salvar como", "Abrir", "Procurar", "Selecionar arquivo",
                "Guardar como", "Guardar", "Explorar"]
            for dialogName in fileDialogNames {
                if (InStr(rootName, dialogName, false)) {
                    return true
                }
            }
        }

        ; Fallback 2: Check for file dialog characteristic elements (Namespace Tree Control, file lists, etc.)
        ; This is a last resort if UIA properties don't match but it's still a file dialog
        try {
            ; Check for Namespace Tree Control in window text (original method as backup)
            txt := WinGetText("ahk_id " hwnd)
            if InStr(txt, "Namespace Tree Control") || InStr(txt, "Controle da Ãrvore de Namespace") {
                return true
            }
        } catch {
            ; Window text check failed, continue
        }

        ; If we get here, it's not a file dialog
        return false
    } catch Error as e {
        return false
    }
}
