; =============================================================================
; Shift keys module: hotif_clipangel.ahk
; ClipAngel hotkeys and filter selector
; Extracted verbatim from Shift keys.ahk; loaded via #include into the
; Shift keys.ahk process, which remains the entry point / source of truth.
; =============================================================================

;-------------------------------------------------------------------
; ClipAngel Shortcuts
;-------------------------------------------------------------------

; Global variables for ClipAngel filter selector
global g_ClipAngelFilterSelectorGui := false
global g_ClipAngelFilterSelectorActive := false
global g_ClipAngelFilterCharMap := Map()  ; Maps character to file type info
global g_ClipAngelFilterHotkeyHandlers := []  ; Store hotkey handlers for cleanup

; File type list (filtered to essential types only)
global g_ClipAngelFileTypes := [{ name: "img", index: 1, navKey: "I", navCount: 1 }, { name: "file", index: 2, navKey: "F",
    navCount: 1 }, { name: "text", index: 3, navKey: "T", navCount: 1 }, { name: "*url", index: 10, navKey: "*",
        navCount: 5 }, { name: "*filename", index: 13, navKey: "*", navCount: 8 }
]

; Character sequence for file type assignment (5 types)
global g_ClipAngelFilterCharSequence := ["1", "2", "3", "4", "5"]

#HotIf WinActive("ahk_exe ClipAngel.exe")

; Copy the focused clip's filtered content and return focus to the list.
; The clipboard sequence check prevents callers from changing favorite state after a failed copy.
ClipAngel_CopyFocusedFilteredContent() {
    Send "{Tab}"
    Sleep 100
    Send "{Tab}"
    Sleep 300
    Send "^a"  ; Select all
    Sleep 100
    seqBefore := DllCall("GetClipboardSequenceNumber", "uint")
    Send "^c"  ; Copy
    copied := false
    deadline := A_TickCount + 500
    while (A_TickCount < deadline) {
        seqNow := DllCall("GetClipboardSequenceNumber", "uint")
        if (seqNow && seqNow != seqBefore) {
            copied := true
            break
        }
        Sleep 15
    }
    Send "{F10}"
    Sleep 50
    return copied
}

; Shift + C : Select filtered content, copy, minimize, and paste.
+c:: {
    ClipAngel_CopyFocusedFilteredContent()
    Send "{Escape}"
    Sleep 50
    Send "^v"
}

; Shift + T : Switch focus between list and text (Toggle) (F10)
+t:: Send "{F10}"

; Shift + D : Delete all non-favorite (Ctrl+Alt+K)
+d:: Send "^!k"

; Shift + X : Clear filters (F7)
+x:: Send "{F7}"

; Shift + F : Mark the selected clip as favorite (Clip Angel Alt+Q).
+f:: {
    ClipAngel_FocusGridIfFilterCombo()
    hwnd := ClipAngel_MainHwnd()
    if hwnd
        ClipAngel_SendMarkFavoriteAltQ(hwnd)
    if hwnd
        ClipAngel_ReturnFocusFromMainMenu(hwnd)
}

; Shift + U : Unmark the selected clip as favorite (Clip Angel Alt+W).
+u:: {
    ClipAngel_FocusGridIfFilterCombo()
    hwnd := ClipAngel_MainHwnd()
    if hwnd
        ClipAngel_SendUnmarkFavoriteAltW(hwnd)
    if hwnd
        ClipAngel_ReturnFocusFromMainMenu(hwnd)
}

; Shift + R : Remove favorite status from ALL favorited clips (confirm → favorites → Ctrl+A → Alt+W)
+r:: ClipAngel_UnfavoriteAllClips()

; Shift + E : Edit text (F4)
+e:: Send "{F4}"

; Shift + O : Copy selected text clip → prepend "OK " at top (F4) → save/exit (F4) → minimize & paste ^v (keeps favorite)
$+o:: ClipAngel_HotkeyMarkClipOkOrPassthrough()

; Shift + S : Save as file (Ctrl+S)
+s:: Send "^s"

; Shift + M : Merge clips
+m:: Send "^!j"

; Shift + I : Clip > Import clips (opens file picker; keep ClipAngel open)
+i:: {
    ClipAngel_WaitChordModifiersReleased()
    ClipAngel_ReleaseChordModifiersForSend()
    if !ClipAngel_InvokeImportClips()
        ShowCenteredOverlay_Utils("❌ Clip Angel Import clips failed", 1500, BANNER_ACCENT_ERROR)
}

; Alt + 1–5 : Move down (N-1), Enter to paste selected clip into prior text field, then minimize.
!1:: {
    if ClipAngel_ConstantPaste_IsActive() || ClipAngel_ConstantPaste_IsDelimiterPromptActive()
        return
    ClipAngel_SelectClipPasteThenMinimize(0)
}
!2:: {
    if ClipAngel_ConstantPaste_IsActive() || ClipAngel_ConstantPaste_IsDelimiterPromptActive()
        return
    ClipAngel_SelectClipPasteThenMinimize(1)
}
!3:: {
    if ClipAngel_ConstantPaste_IsActive() || ClipAngel_ConstantPaste_IsDelimiterPromptActive()
        return
    ClipAngel_SelectClipPasteThenMinimize(2)
}
!4:: {
    if ClipAngel_ConstantPaste_IsActive() || ClipAngel_ConstantPaste_IsDelimiterPromptActive()
        return
    ClipAngel_SelectClipPasteThenMinimize(3)
}
!5:: {
    if ClipAngel_ConstantPaste_IsActive() || ClipAngel_ConstantPaste_IsDelimiterPromptActive()
        return
    ClipAngel_SelectClipPasteThenMinimize(4)
}

; Enter : handled natively by Clip Angel (closes & pastes into prior window); only block during Constant Paste.
$Enter:: {
    if ClipAngel_ConstantPaste_IsActive() || ClipAngel_ConstantPaste_IsDelimiterPromptActive()
        return
    Send "{Enter}"
}

; Alt + Enter : Paste file — Clip > Paste > Paste file; then minimize (process stays running).
!Enter:: {
    if ClipAngel_ConstantPaste_IsActive() || ClipAngel_ConstantPaste_IsDelimiterPromptActive()
        return
    ClipAngel_WaitChordModifiersReleased()
    ClipAngel_ReleaseChordModifiersForSend()
    try {
        if !ClipAngel_InvokePasteEnter()
            ShowCenteredOverlay_Utils("❌ Clip Angel Paste file failed", 1500, BANNER_ACCENT_ERROR)
    } finally {
        ClipAngel_CloseAndRestoreFocus(0)
    }
}

; Ctrl+Alt+B / Ctrl+Alt+V are handled natively by Clip Angel (PasteAndSelectNext already closes/restores target focus).

; Ctrl+Enter / Shift+Enter on a list clip: copy to OS clipboard → unmark favorite → minimize → paste.
; When in list context or filter combo, always execute the copy+unfavorite flow.
; Never fall back to nativeChord in list context, because native Shift+Enter pastes without unfavoriting!
; Outside list context (search bar, text preview), pass through native chord.
ClipAngel_HotkeyCopyUnfavoriteOrPassthrough(nativeChord) {
    if ClipAngel_ConstantPaste_IsActive() || ClipAngel_ConstantPaste_IsDelimiterPromptActive() {
        SendInput nativeChord
        return
    }
    hwnd := ClipAngel_MainHwnd()
    if !hwnd {
        SendInput nativeChord
        return
    }
    if (ClipAngel_FocusIsFilterCombo() || ClipAngel_IsListPasteEnterContext(hwnd)) {
        ClipAngel_CopyUnfavoriteSelectedClip(hwnd)
        return
    }
    SendInput nativeChord
}

$^Enter:: ClipAngel_HotkeyCopyUnfavoriteOrPassthrough("^Enter")
$+Enter:: ClipAngel_HotkeyCopyUnfavoriteOrPassthrough("+Enter")

; Escape : minimize (process stays running). Fallback when I10 global Escape is off.
Escape:: {
    if ClipAngel_ConstantPaste_IsDelimiterPromptActive()
        return
    if ClipAngel_ConstantPaste_IsActive()
        return
    ClipAngel_EscapeMinimize()
}

; Ctrl + 1–5 : Down N, F10, Select All, Copy, then minimize.
^1:: ClipAngel_SelectClipCopyThenMinimize(0)
^2:: ClipAngel_SelectClipCopyThenMinimize(1)
^3:: ClipAngel_SelectClipCopyThenMinimize(2)
^4:: ClipAngel_SelectClipCopyThenMinimize(3)
^5:: ClipAngel_SelectClipCopyThenMinimize(4)

; =============================================================================
; ClipAngel Filter Selector Functions
; =============================================================================

; Navigate ClipAngel ComboBox to select a specific file type
NavigateClipAngelComboBox(typeIndex) {
    try {
        ; Ensure ClipAngel window is active
        win := WinExist("A")
        WinActivate("ahk_id " win)
        WinWaitActive("ahk_id " win, , 1)
        Sleep 50 ; Brief settle after activation

        root := UIA.ElementFromHandle(win)
        Sleep 50 ; Brief settle for UIA

        ; Find the file type filter ComboBox
        typeFilterCombo := UiElements_TrySaved(root, "ClipAngel.exe", "Filter")
        if !typeFilterCombo
            typeFilterCombo := root.FindFirst({ AutomationId: "TypeFilter", Type: 50003 })

        ; Fallback strategies
        if !typeFilterCombo {
            typeFilterCombo := root.FindFirst({ AutomationId: "TypeFilter", Type: "ComboBox" })
        }
        if !typeFilterCombo {
            typeFilterCombo := root.FindFirst({ Name: "all types", Type: 50003 })
        }
        if !typeFilterCombo {
            typeFilterCombo := root.FindFirst({ AutomationId: "TypeFilter" })
        }

        if !typeFilterCombo {
            return ; Silently fail if element not found
        }

        ; Get file type info first to show banner
        if (typeIndex < 0 || typeIndex >= g_ClipAngelFileTypes.Length) {
            return ; Invalid index
        }

        fileType := g_ClipAngelFileTypes[typeIndex + 1] ; +1 because arrays are 1-indexed

        ; Format display name for banner
        displayName := fileType.name
        if (displayName = "img") {
            displayName := "Image"
        } else if (displayName = "file") {
            displayName := "File"
        } else if (displayName = "text") {
            displayName := "Text"
        } else if (displayName = "*url") {
            displayName := "URL"
        } else if (displayName = "*filename") {
            displayName := "Filename"
        }

        ; Show banner notification
        ShowCenteredOverlay_Utils("📌 Selecting: " . displayName, 800, BANNER_ACCENT_INTERMEDIATE)

        ; Set focus and click to open dropdown
        try {
            typeFilterCombo.SetFocus()
            Sleep 30
        } catch {
            ; Continue if SetFocus fails
        }

        typeFilterCombo.Click()
        Sleep 150 ; Reduced delay after click

        ; Ensure focus is maintained
        try {
            typeFilterCombo.SetFocus()
            Sleep 100 ; Reduced delay after SetFocus
        } catch {
            typeFilterCombo.Click()
            Sleep 100 ; Reduced delay for retry
        }

        ; Reset to "all types" first - use Home key to physically anchor at top
        Send "{Home}"
        Sleep 200 ; Reduced delay after Home

        ; Navigate to target type
        if (fileType.navKey = "*") {
            ; For asterisk items, send asterisk multiple times
            loop fileType.navCount {
                Send "*"
                Sleep 100 ; Reduced delay between keystrokes
            }
        } else {
            ; For letter-based items, send the letter
            Send fileType.navKey
            Sleep 100 ; Reduced delay after navigation character
        }

        Sleep 100 ; Reduced pause after navigation

        ; Send Tab to confirm selection (NOT Enter)
        Send "{Tab}"
        Sleep 100 ; Reduced delay after TAB

        ; Return focus to clipboard list using Shift+T logic
        Send "{F10}"
        Sleep 100 ; Reduced delay after F10

        ; Send CTRL+HOME to force focus to very first item in sidebar list
        Send "^{Home}"
        Sleep 50 ; Reduced delay after CTRL+HOME
    } catch Error as e {
        ; Silently fail on error
    }
}

; Handler for character key press in filter selector
HandleClipAngelFilterChar(char) {
    global g_ClipAngelFilterSelectorActive, g_ClipAngelFilterCharMap

    ; Only process if selector is active
    if (!g_ClipAngelFilterSelectorActive) {
        return
    }

    ; Get file type info for this character
    fileTypeInfo := g_ClipAngelFilterCharMap.Get(char, "")
    if (fileTypeInfo = "") {
        ; Try lowercase if uppercase
        fileTypeInfo := g_ClipAngelFilterCharMap.Get(StrLower(char), "")
    }

    if (fileTypeInfo != "") {
        ; Cleanup selector first (closes GUI, disables hotkeys)
        CleanupClipAngelFilterSelector()

        ; Small delay to ensure ClipAngel window has focus
        Sleep 150

        ; Navigate to selected file type - use array index, not ComboBox index
        ; Find the array index by searching for matching fileType
        arrayIndex := -1
        for idx, ft in g_ClipAngelFileTypes {
            if (ft.name = fileTypeInfo.name) {
                arrayIndex := idx - 1 ; Convert to 0-based index
                break
            }
        }

        if (arrayIndex >= 0) {
            NavigateClipAngelComboBox(arrayIndex)
        }
    }
}

; Factory function to create a handler that properly captures the character
CreateClipAngelFilterCharHandler(char) {
    return (*) => HandleClipAngelFilterChar(char)
}

; Handler for Escape key (filter selector Hotkey replaces I10; also minimize)
HandleClipAngelFilterEscape(*) {
    ClipAngel_EscapeMinimize()
}

; Cleanup function for ClipAngel filter selector
CleanupClipAngelFilterSelector() {
    global g_ClipAngelFilterSelectorActive, g_ClipAngelFilterSelectorGui, g_ClipAngelFilterHotkeyHandlers
    global g_ClipAngelFilterCharMap

    ; Disable active flag
    g_ClipAngelFilterSelectorActive := false

    ; Disable all character hotkeys
    for handler in g_ClipAngelFilterHotkeyHandlers {
        try {
            char := handler.char
            ; Handle special VK codes
            if (char = ",") {
                Hotkey("vkBC", "Off")
            } else if (char = ".") {
                Hotkey("vkBE", "Off")
            } else {
                Hotkey(char, "Off")
                ; Also disable uppercase for lowercase letters
                if (RegExMatch(char, "^[a-z]$")) {
                    Hotkey(StrUpper(char), "Off")
                }
            }
        } catch {
            ; Silently ignore errors
        }
    }

    ; Disable Escape hotkey, then restore I10 global handler
    try {
        Hotkey("Escape", "Off")
    } catch {
        ; Ignore
    }
    Utils_EnsureGlobalEscapeHotkey()

    ; Clear handlers array
    g_ClipAngelFilterHotkeyHandlers := []

    ; Close and destroy GUI
    if (IsObject(g_ClipAngelFilterSelectorGui)) {
        try {
            g_ClipAngelFilterSelectorGui.Destroy()
        } catch {
            ; Ignore
        }
        g_ClipAngelFilterSelectorGui := false
    }

    ; Clear char map
    g_ClipAngelFilterCharMap := Map()
}

; Show ClipAngel filter selector GUI
ShowClipAngelFilterSelector() {
    global g_ClipAngelFilterSelectorGui, g_ClipAngelFilterSelectorActive, g_ClipAngelFilterCharMap
    global g_ClipAngelFilterHotkeyHandlers, g_ClipAngelFileTypes, g_ClipAngelFilterCharSequence

    ; Close existing GUI if open
    if (g_ClipAngelFilterSelectorActive && IsObject(g_ClipAngelFilterSelectorGui)) {
        CleanupClipAngelFilterSelector()
        Sleep 50
    }

    ; Build character mapping
    g_ClipAngelFilterCharMap := Map()
    charIndex := 0
    for fileType in g_ClipAngelFileTypes {
        if (charIndex < g_ClipAngelFilterCharSequence.Length) {
            char := g_ClipAngelFilterCharSequence[charIndex + 1] ; +1 for 1-indexed array
            g_ClipAngelFilterCharMap[char] := fileType
            charIndex++
        }
    }

    if (g_ClipAngelFilterCharMap.Count = 0) {
        TrayTip("ClipAngel Filter Selector", "No file types found.", "IconX")
        SetTimer(() => TrayTip(), -5000)
        return
    }

    ; Get monitor dimensions
    activeWin := 0
    try {
        activeWin := WinGetID("A")
    } catch {
        activeWin := 0
    }

    ; Default to primary monitor work area
    MonitorGetWorkArea(1, &monitorLeft, &monitorTop, &monitorRight, &monitorBottom)
    monitorWidth := monitorRight - monitorLeft
    monitorHeight := monitorBottom - monitorTop

    ; If we have an active window, find which monitor contains its center
    if (activeWin && activeWin != 0) {
        rect := Buffer(16, 0)
        if (DllCall("GetWindowRect", "ptr", activeWin, "ptr", rect)) {
            winLeft := NumGet(rect, 0, "int")
            winTop := NumGet(rect, 4, "int")
            winRight := NumGet(rect, 8, "int")
            winBottom := NumGet(rect, 12, "int")

            centerX := winLeft + (winRight - winLeft) // 2
            centerY := winTop + (winBottom - winTop) // 2

            monitorCount := MonitorGetCount()
            loop monitorCount {
                idx := A_Index
                MonitorGetWorkArea(idx, &l, &t, &r, &b)
                if (centerX >= l && centerX <= r && centerY >= t && centerY <= b) {
                    monitorLeft := l
                    monitorTop := t
                    monitorRight := r
                    monitorBottom := b
                    monitorWidth := r - l
                    monitorHeight := b - t
                    break
                }
            }
        }
    }

    ; Create GUI
    g_ClipAngelFilterSelectorGui := Gui("+AlwaysOnTop +ToolWindow +E0x08000000", "ClipAngel File Type Filter")
    fontSize := (monitorHeight < 800) ? 9 : 10
    g_ClipAngelFilterSelectorGui.SetFont("s" . fontSize, "Segoe UI")
    g_ClipAngelFilterSelectorGui.MarginX := 10
    g_ClipAngelFilterSelectorGui.MarginY := 5

    ; Build display text
    displayText := "ClipAngel File Type Filter`n`n"
    charIndex := 0
    for fileType in g_ClipAngelFileTypes {
        if (charIndex < g_ClipAngelFilterCharSequence.Length) {
            char := g_ClipAngelFilterCharSequence[charIndex + 1]
            ; Format display name for better readability
            displayName := fileType.name
            if (displayName = "img") {
                displayName := "Image"
            } else if (displayName = "file") {
                displayName := "File"
            } else if (displayName = "text") {
                displayName := "Text"
            } else if (displayName = "*url") {
                displayName := "URL"
            } else if (displayName = "*filename") {
                displayName := "Filename"
            }
            displayText .= "[" . char . "] " . displayName . "`n"
            charIndex++
        }
    }

    ; Calculate GUI size
    baseWidth := 300
    textControlHeight := Min(400, (g_ClipAngelFileTypes.Length * 20) + 60)
    textControlWidth := baseWidth - 20

    ; Add text control with display
    g_ClipAngelFilterSelectorGui.AddEdit("w" . textControlWidth . " h" . textControlHeight . " ReadOnly VScroll",
        displayText)

    ; Add Close button
    closeBtn := g_ClipAngelFilterSelectorGui.AddButton("w100 Default Center", "Close")
    closeBtn.OnEvent("Click", (*) => CleanupClipAngelFilterSelector())

    ; Calculate total height
    totalHeight := 10 + textControlHeight + 40 + 10
    guiWidth := baseWidth

    ; Calculate center position
    marginX := 20
    marginY := 20
    guiX := monitorLeft + (monitorWidth - guiWidth) // 2
    guiY := monitorTop + (monitorHeight - totalHeight) // 2

    ; Ensure GUI stays within monitor bounds
    if (guiX < monitorLeft + marginX)
        guiX := monitorLeft + marginX
    if (guiY < monitorTop + marginY)
        guiY := monitorTop + marginY
    if (guiX + guiWidth > monitorLeft + monitorWidth - marginX)
        guiX := monitorLeft + monitorWidth - guiWidth - marginX
    if (guiY + totalHeight > monitorTop + monitorHeight - marginY)
        guiY := monitorTop + monitorHeight - totalHeight - marginY

    ; Show GUI centered on the active window's monitor
    g_ClipAngelFilterSelectorGui.Show("NA w" . guiWidth . " h" . totalHeight . " x" . guiX . " y" . guiY)

    ; Set active flag
    g_ClipAngelFilterSelectorActive := true

    ; Clear handlers array
    g_ClipAngelFilterHotkeyHandlers := []

    ; Enable hotkeys for all assigned characters
    charIndex := 0
    for fileType in g_ClipAngelFileTypes {
        if (charIndex < g_ClipAngelFilterCharSequence.Length) {
            char := g_ClipAngelFilterCharSequence[charIndex + 1]

            ; Create handler
            handler := CreateClipAngelFilterCharHandler(char)

            ; Store handler for cleanup
            g_ClipAngelFilterHotkeyHandlers.Push({ char: char, handler: handler })

            ; Enable hotkey (both uppercase and lowercase)
            try {
                if (char = ",") {
                    Hotkey("vkBC", handler, "On")
                } else if (char = ".") {
                    Hotkey("vkBE", handler, "On")
                } else {
                    Hotkey(char, handler, "On")
                    if (RegExMatch(char, "^[a-z]$")) {
                        Hotkey(StrUpper(char), handler, "On")
                    }
                }
            } catch {
                ; Silently ignore if we can't create hotkey
            }

            charIndex++
        }
    }

    ; Enable Escape hotkey
    Hotkey("Escape", HandleClipAngelFilterEscape, "On")
}

; Sticky fallback when TypeFilter UIA read fails (keeps all ↔ images alternating).
global g_ClipAngelImagesOnlyToggle := false

ClipAngel_GetTypeFilterCombo(hwnd := 0) {
    if !hwnd
        hwnd := WinExist("A")
    if !hwnd
        return 0
    try {
        root := UIA.ElementFromHandle(hwnd)
        combo := UiElements_TrySaved(root, "ClipAngel.exe", "Filter")
        if !combo
            combo := root.FindFirst({ AutomationId: "TypeFilter" })
        if !combo
            combo := root.FindFirst({ AutomationId: "TypeFilter", Type: 50003 })
        return combo ? combo : 0
    } catch {
    }
    return 0
}

; Returns Map("ok", bool, "imagesOnly", bool) — ok false means combo value unavailable.
ClipAngel_ReadImagesOnlyTypeFilter() {
    out := Map("ok", false, "imagesOnly", false)
    try {
        combo := ClipAngel_GetTypeFilterCombo()
        if !combo
            return out
        val := ""
        try val := combo.Value
        if (val = "") {
            try val := combo.Name
        }
        val := Trim(val)
        if (val = "")
            return out
        out["ok"] := true
        ; ClipAngel TypeFilter uses short names like "img" (not always "image").
        out["imagesOnly"] := RegExMatch(val, "i)^(img|images?)$")
    } catch {
    }
    return out
}

; Apply via TypeFilter ComboBox (Home = all types, I = img). Avoids Alt+1/2 paste remaps.
ClipAngel_ApplyTypeFilterAllOrImages(wantImages) {
    combo := ClipAngel_GetTypeFilterCombo()
    if !combo
        return false
    try {
        try combo.SetFocus()
        catch {
        }
        combo.Click()
        Sleep 120
        Send "{Home}"
        Sleep 120
        if wantImages {
            Send "i"
            Sleep 80
        }
        Send "{Tab}"
        Sleep 50
        Send "{F10}"
        return true
    } catch {
    }
    return false
}

; Fallback: List menu Alt+1 / Alt+2 with our paste remaps suspended.
; Must run after chord modifiers are released — Shift still down turns this into Alt+Shift+N.
ClipAngel_SendNativeTypeFilter(digit) {
    hk := "!" digit
    try Hotkey(hk, "Off")
    try {
        SendInput("!" digit)
    } finally {
        try Hotkey(hk, "On")
    }
}

; Toggle List filter: all types ↔ only images.
ClipAngel_ToggleAllVsImagesTypeFilter() {
    global g_ClipAngelImagesOnlyToggle
    ; Shift+Y leaves Shift down; releasing first is required for Alt+N / combo type-ahead.
    ClipAngel_WaitChordModifiersReleased()
    ClipAngel_ReleaseChordModifiersForSend()

    state := ClipAngel_ReadImagesOnlyTypeFilter()
    imagesOnly := state["ok"] ? state["imagesOnly"] : g_ClipAngelImagesOnlyToggle
    wantImages := !imagesOnly

    if !ClipAngel_ApplyTypeFilterAllOrImages(wantImages)
        ClipAngel_SendNativeTypeFilter(wantImages ? "2" : "1")

    g_ClipAngelImagesOnlyToggle := wantImages
    Sleep 60
    after := ClipAngel_ReadImagesOnlyTypeFilter()
    if after["ok"]
        g_ClipAngelImagesOnlyToggle := after["imagesOnly"]

    if g_ClipAngelImagesOnlyToggle
        ShowCenteredOverlay_Utils("Images only", 700, BANNER_ACCENT_INTERMEDIATE)
    else
        ShowCenteredOverlay_Utils("All types", 700, BANNER_ACCENT_INTERMEDIATE)
}

; Shift + Y : Toggle type filter — all clips ↔ images only
+y:: ClipAngel_ToggleAllVsImagesTypeFilter()

; =============================================================================
; ClipAngel Stamp "OK " (Shift+O)
; =============================================================================

ClipAngel_RichTextIsEditable(richHwnd := 0, previewEl := 0) {
    if (richHwnd && DllCall("user32\IsWindow", "ptr", richHwnd)) {
        if !DllCall("user32\IsWindowVisible", "ptr", richHwnd)
            return false
        try {
            style := DllCall("user32\GetWindowLongPtr", "ptr", richHwnd, "int", -16, "ptr")
            return !(style & 0x0800) ; ES_READONLY
        } catch {
        }
    }
    if IsObject(previewEl) {
        try return (previewEl.GetPropertyValue(30046) = 0) ; UIA_ValueIsReadOnlyPropertyId
        catch {
        }
    }
    return false
}

ClipAngel_GetRichTextContent(richHwnd := 0, previewEl := 0) {
    txt := ""
    if (richHwnd && DllCall("user32\IsWindow", "ptr", richHwnd)) {
        try txt := ControlGetText(richHwnd)
        catch {
            txt := ""
        }
    }
    if (txt = "" && IsObject(previewEl)) {
        try txt := previewEl.Value
        catch {
            txt := ""
        }
    }
    return txt
}

ClipAngel_TextStartsWithOkPrefix(txt) {
    trimmed := LTrim(txt, " `t`r`n")
    return (SubStr(trimmed, 1, 3) == "OK ")
}

ClipAngel_FindRichTextBox(hwnd, &root := 0, &richHwnd := 0) {
    richHwnd := 0
    if !hwnd
        return 0
    if !IsObject(root) {
        try root := UIA.ElementFromHandle(hwnd)
        catch {
            root := 0
        }
    }
    preview := IsObject(root) ? ClipAngel_UiaFindFirst(root, { AutomationId: "richTextBox" }) : 0
    if IsObject(preview) {
        try richHwnd := preview.NativeWindowHandle
        catch {
            richHwnd := 0
        }
    }
    return preview
}

ClipAngel_IsPreviewFocused(hwnd, richHwnd := 0, previewEl := 0) {
    if (hwnd && richHwnd) {
        try {
            if (ControlGetFocus("ahk_id " hwnd) = richHwnd)
                return true
        } catch {
        }
    }
    if IsObject(previewEl) {
        try {
            if previewEl.HasKeyboardFocus
                return true
        } catch {
        }
    }
    return false
}

ClipAngel_SendF4ToActive(hwnd) {
    if (!hwnd || !WinActive("ahk_id " hwnd))
        return false
    priorSendLevel := A_SendLevel
    SendLevel 0
    try {
        SendInput("{F4}")
        return true
    } finally {
        SendLevel priorSendLevel
    }
}

ClipAngel_WaitRichTextEditableState(hwnd, wantEditable, &root, &preview, &richHwnd, timeoutMs := 600) {
    deadline := A_TickCount + timeoutMs
    while (A_TickCount < deadline) {
        if (!IsObject(preview) || !richHwnd || !DllCall("user32\IsWindow", "ptr", richHwnd))
            preview := ClipAngel_FindRichTextBox(hwnd, &root, &richHwnd)
        if (ClipAngel_RichTextIsEditable(richHwnd, preview) = wantEditable)
            return true
        Sleep 15
    }
    if (!IsObject(preview) || !richHwnd || !DllCall("user32\IsWindow", "ptr", richHwnd))
        preview := ClipAngel_FindRichTextBox(hwnd, &root, &richHwnd)
    return (ClipAngel_RichTextIsEditable(richHwnd, preview) = wantEditable)
}

ClipAngel_ShouldPassthroughShiftO(hwnd) {
    el := 0
    try el := UIA.GetFocusedElement()
    catch {
        return false
    }
    if !IsObject(el)
        return false
    curr := el
    loop 4 {
        if !IsObject(curr)
            break
        aid := ""
        try aid := curr.AutomationId
        if (aid = "comboBoxSearchString" || aid = "textBoxSearch" || aid = "urlTextBox")
            return true
        if (aid = "richTextBox") {
            rHwnd := 0
            try rHwnd := curr.NativeWindowHandle
            catch {
                rHwnd := 0
            }
            return ClipAngel_RichTextIsEditable(rHwnd, curr)
        }
        try curr := curr.Parent
        catch {
            break
        }
    }
    return false
}

ClipAngel_HotkeyMarkClipOkOrPassthrough() {
    if (ClipAngel_ConstantPaste_IsActive() || ClipAngel_ConstantPaste_IsDelimiterPromptActive()) {
        SendText("O")
        return
    }
    hwnd := ClipAngel_MainHwnd()
    if (!hwnd || ClipAngel_ShouldPassthroughShiftO(hwnd)) {
        SendText("O")
        return
    }
    ClipAngel_MarkSelectedClipOk(hwnd)
}

ClipAngel_RichTextGetSel(richHwnd, &selStart := 0, &selEnd := 0) {
    selStart := 0
    selEnd := 0
    if !(richHwnd && DllCall("user32\IsWindow", "ptr", richHwnd))
        return false
    try {
        bStart := Buffer(4, 0)
        bEnd := Buffer(4, 0)
        SendMessage(0x00B0, bStart.Ptr, bEnd.Ptr, richHwnd) ; EM_GETSEL
        selStart := NumGet(bStart, 0, "UInt")
        selEnd := NumGet(bEnd, 0, "UInt")
        return true
    } catch {
        return false
    }
}

ClipAngel_CopyRichTextAll(hwnd, richHwnd, previewEl, curText := "") {
    seqBefore := DllCall("GetClipboardSequenceNumber", "uint")

    if (richHwnd && DllCall("user32\IsWindow", "ptr", richHwnd)) {
        try {
            SendMessage(0x00B1, 0, -1, richHwnd) ; EM_SETSEL(0, -1)
            SendMessage(0x0301, 0, 0, richHwnd)  ; WM_COPY
            SendMessage(0x00B1, 0, 0, richHwnd)  ; EM_SETSEL(0, 0)
            deadline := A_TickCount + 150
            while (A_TickCount < deadline) {
                seqNow := DllCall("GetClipboardSequenceNumber", "uint")
                if (seqNow && seqNow != seqBefore)
                    return true
                Sleep 10
            }
        } catch {
            try SendMessage(0x00B1, 0, 0, richHwnd)
            catch {
            }
        }
    }

    if (curText != "" && WinActive("ahk_id " hwnd) && ClipAngel_IsPreviewFocused(hwnd, richHwnd, previewEl)) {
        priorSendLevel := A_SendLevel
        SendLevel 0
        try {
            SendInput("^a")
            Sleep 25
            SendInput("^c")
            deadline := A_TickCount + 200
            copied := false
            while (A_TickCount < deadline) {
                seqNow := DllCall("GetClipboardSequenceNumber", "uint")
                if (seqNow && seqNow != seqBefore) {
                    copied := true
                    break
                }
                Sleep 10
            }
            SendInput("^{Home}")
            Sleep 25
            return copied
        } finally {
            SendLevel priorSendLevel
        }
    }

    return false
}

ClipAngel_MarkSelectedClipOk(hwnd := 0) {
    global g_ClipAngelWasFg
    if !hwnd
        hwnd := ClipAngel_MainHwnd()
    if (!hwnd || !WinActive("ahk_id " hwnd))
        return false
    if !ClipAngel_TryAcquireAutomationLock()
        return false

    priorHwnd := ClipAngel_ResolvePriorHwnd(0)
    try {
        ClipAngel_WaitChordModifiersReleased()
        ClipAngel_ReleaseChordModifiersForSend()

        if !WinActive("ahk_id " hwnd) {
            ShowCenteredOverlay_Utils("❌ Clip Angel: lost focus", 1800, BANNER_ACCENT_ERROR)
            return false
        }

        ClipAngel_FocusGridIfFilterCombo()
        ClipAngel_ReturnFocusFromMainMenu(hwnd)

        root := 0
        richHwnd := 0
        preview := ClipAngel_FindRichTextBox(hwnd, &root, &richHwnd)

        if !ClipAngel_RichTextIsEditable(richHwnd, preview) {
            if !ClipAngel_SendF4ToActive(hwnd) {
                ShowCenteredOverlay_Utils("❌ Clip Angel: lost focus", 1800, BANNER_ACCENT_ERROR)
                return false
            }
            if !ClipAngel_WaitRichTextEditableState(hwnd, true, &root, &preview, &richHwnd, 600) {
                ShowCenteredOverlay_Utils("❌ Selected clip is not editable text", 1800, BANNER_ACCENT_ERROR)
                return false
            }
        }

        curText := ClipAngel_GetRichTextContent(richHwnd, preview)
        alreadyOk := ClipAngel_TextStartsWithOkPrefix(curText)
        copied := ClipAngel_CopyRichTextAll(hwnd, richHwnd, preview, curText)

        if !alreadyOk {
            focused := false
            focusDeadline := A_TickCount + 250
            while (A_TickCount < focusDeadline) {
                if ClipAngel_IsPreviewFocused(hwnd, richHwnd, preview) {
                    focused := true
                    break
                }
                Sleep 15
            }
            if !focused {
                if (richHwnd && DllCall("user32\IsWindow", "ptr", richHwnd)) {
                    try ControlFocus(richHwnd)
                    catch {
                    }
                }
                if IsObject(preview) {
                    try preview.SetFocus()
                    catch {
                    }
                }
                retryDeadline := A_TickCount + 150
                while (A_TickCount < retryDeadline) {
                    if ClipAngel_IsPreviewFocused(hwnd, richHwnd, preview) {
                        focused := true
                        break
                    }
                    Sleep 15
                }
            }
            if !focused {
                ClipAngel_SendF4ToActive(hwnd)
                ShowCenteredOverlay_Utils("❌ Could not focus clip editor", 1800, BANNER_ACCENT_ERROR)
                return false
            }

            if (richHwnd && DllCall("user32\IsWindow", "ptr", richHwnd)) {
                try SendMessage(0x00B1, 0, 0, richHwnd) ; EM_SETSEL to start (0, 0)
                catch {
                    SendInput("^{Home}")
                    Sleep 25
                }
                selStart := 0
                selEnd := 0
                if (ClipAngel_RichTextGetSel(richHwnd, &selStart, &selEnd) && (selStart != 0 || selEnd != 0)) {
                    priorSendLevel := A_SendLevel
                    SendLevel 0
                    try SendInput("^{Home}")
                    finally SendLevel priorSendLevel
                    Sleep 25
                    ClipAngel_RichTextGetSel(richHwnd, &selStart, &selEnd)
                }
                if (selStart != selEnd) {
                    ClipAngel_SendF4ToActive(hwnd)
                    ShowCenteredOverlay_Utils("❌ Could not clear editor selection", 1800, BANNER_ACCENT_ERROR)
                    return false
                }
            } else {
                SendInput("^{Home}")
                Sleep 25
            }

            if !WinActive("ahk_id " hwnd) {
                ShowCenteredOverlay_Utils("❌ Clip Angel: lost focus", 1800, BANNER_ACCENT_ERROR)
                return false
            }

            priorSendLevel := A_SendLevel
            SendLevel 0
            try SendText("OK ")
            finally SendLevel priorSendLevel

            stampOk := false
            stampDeadline := A_TickCount + 300
            while (A_TickCount < stampDeadline) {
                if ClipAngel_TextStartsWithOkPrefix(ClipAngel_GetRichTextContent(richHwnd, preview)) {
                    stampOk := true
                    break
                }
                Sleep 15
            }
            if !stampOk
                Sleep 40
        }

        ClipAngel_SendF4ToActive(hwnd)
        if !ClipAngel_WaitRichTextEditableState(hwnd, false, &root, &preview, &richHwnd, 800) {
            retried := false
            if IsObject(root) {
                editBtn := ClipAngel_UiaFindFirst(root, { Type: 50000, Name: "Edit clip text" })
                if IsObject(editBtn)
                    retried := ClipAngel_UiaInvokeElement(editBtn)
            }
            if !retried
                ClipAngel_SendF4ToActive(hwnd)
            if !ClipAngel_WaitRichTextEditableState(hwnd, false, &root, &preview, &richHwnd, 600) {
                ShowCenteredOverlay_Utils("❌ Could not exit Clip Angel edit mode", 2000, BANNER_ACCENT_ERROR)
                return false
            }
        }

        g_ClipAngelWasFg := false
        ClipAngel_CloseAndRestoreFocus(priorHwnd)
        if !copied {
            ShowCenteredOverlay_Utils(alreadyOk ? "✅ Clip already marked OK (copy failed)" : "✅ Clip marked OK (copy failed)", 1200, BANNER_ACCENT_SUCCESS)
            return true
        }
        if !priorHwnd {
            ShowCenteredOverlay_Utils(alreadyOk ? "✅ Copied (already marked OK; no paste target)" : "✅ Copied & marked OK (no paste target)", 1200, BANNER_ACCENT_SUCCESS)
            return true
        }
        if !ClipAngel_EnsureWindowActive(priorHwnd, 300) {
            ShowCenteredOverlay_Utils(alreadyOk ? "✅ Copied (already marked OK; could not focus target)" : "✅ Copied & marked OK (could not focus target)", 1200, BANNER_ACCENT_SUCCESS)
            return true
        }
        priorSendLevel := A_SendLevel
        SendLevel 0
        try SendInput("{Shift up}{Ctrl up}^v")
        finally SendLevel priorSendLevel
        ShowCenteredOverlay_Utils(alreadyOk ? "✅ Pasted (already marked OK)" : "✅ Pasted & marked OK", 900, BANNER_ACCENT_SUCCESS)
        return true
    } finally {
        ClipAngel_ReleaseAutomationLock()
    }
}

#HotIf

; Constant Pasting: Shift+P ↓ = Ctrl+Alt+B (paste+previous), Shift+B ↑ = Ctrl+Alt+V (paste+next).
; Delimiter ListView before start; either key stops while active (focus stays on paste target).
#HotIf WinActive("ahk_exe ClipAngel.exe") || ClipAngel_ConstantPaste_IsActive() ||
ClipAngel_ConstantPaste_IsDelimiterPromptActive()
#MaxThreadsPerHotkey 2
+p:: ClipAngel_ConstantPaste_ToggleDown()
+b:: ClipAngel_ConstantPaste_ToggleUp()
#MaxThreadsPerHotkey 1
#HotIf

; Hook hotkeys ($!, no Win32 RegisterHotKey collision): synchronously capture GetForegroundWindow()
; monitor BEFORE posting Clip Angel's native WM_HOTKEY (zero UIA / zero post-processing).
$!p:: ClipAngel_TriggerNativeOnActiveMonitor("p")
$!b:: ClipAngel_TriggerNativeOnActiveMonitor("b")

; Only Shift keys owns this hook (Utils is shared across processes).
ClipAngel_InitAutoMinimizeOnDeactivate()