; =============================================================================
; WindowManagement module: audio_bt_menu.ahk
; Win+Alt+Shift+9 tap-dance:
;   1× Push scripts (Utility Shortcuts [G]); task markdown stays in tasks\output
;   2× Bluetooth audio / Windows sound devices menu
;   hold 700ms+ AI Quick Download (name pick → click sequences → Desktop wait → rename → cut)
; Root picker -> Bluetooth / Input / Output / Help / Ignored submenus.
; While the menu is open: Shift+O Common, Shift+P Full PC, Shift+H Headphones, Shift+A disconnect all Bluetooth.
; Shift+O/P/H automatically disconnect all Bluetooth devices first (Shift+A) as a standard.
; Each profile isolates one input and one output together (output first, then input).
; Device lists: M marks a custom emoji label (persisted in assets\data\audio_bt_emoji.ini).
; Loaded via #include into the WindowManagement.ahk process.
; Backend: infra\tools\AudioBt.ps1 (Core Audio IPolicyConfig + BluetoothAPIs).
; =============================================================================

global g_AudioBtGui := false
global g_AudioBtLv := false
global g_AudioBtHint := false
global g_AudioBtStatus := false
global g_AudioBtActive := false
global g_AudioBtHotkeysBound := false
global g_AudioBtHotkeyHandlers := []
global g_AudioBtLetterJump := ""
global g_AudioBtRows := []
global g_AudioBtAllRows := []
global g_AudioBtBusy := false
global g_AudioBtMode := "root"  ; root | BT | In | Out | help | ignore
global g_AudioBtIgnoreItems := []
global g_AudioBtIgnoreIds := Map()
global g_AudioBtEmojiItems := []
global g_AudioBtEmojiMap := Map()
global g_AudioBtOpenFile := A_ScriptDir "\.cursor\wm_audio_bt_open"
global g_AudioBtCloseRequestFile := A_ScriptDir "\.cursor\wm_audio_bt_close_request"
global g_AudioBtCloseCheckTimer := ""

AudioBt_RootItems() {
    return [{ key: "1", kind: "BT", title: "Bluetooth", detail: "Paired audio devices — connect / disconnect" }, { key: "2",
        kind: "In", title: "Input", detail: "Recording devices — default / enable / isolate" }, { key: "3", kind: "Out",
            title: "Output", detail: "Playback devices — default / enable / isolate" }, { key: "4", kind: "help",
                title: "Help", detail: "Command meanings" }, { key: "5", kind: "ignore", title: "Ignored",
                    detail: "Hidden devices — restore" }
    ]
}

AudioBt_HelpRows() {
    return [{ key: "1 / B", command: "Bluetooth", meaning: "Bluetooth submenu: paired audio devices; connect/disconnect." }, { key: "2 / I",
        command: "Input", meaning: "Input submenu: recording devices; default / enable / isolate." }, { key: "3 / O",
            command: "Output", meaning: "Output submenu: playback devices; default / enable / isolate." }, { key: "4 / H",
                command: "Help", meaning: "This help list." }, { key: "5 / G", command: "Ignored",
                    meaning: "Open hidden devices and restore them to the lists." }, { key: "Enter", command: "Open",
                        meaning: "Open the highlighted root item." }, { key: "Esc",
                            command: "Close", meaning: "Close the menu." }, { key: "1-9 / 0", command: "Select",
                                meaning: "Select that row in a device submenu." }, { key: "Enter",
                                    command: "Default", meaning: "Set the selected device as the Windows default (playback or recording)." }, { key: "Shift+D",
                                        command: "Disable", meaning: "Disable/block it (Sound Settings Disable)." }, { key: "Shift+E",
                                            command: "Enable", meaning: "Enable/unblock it." }, { key: "Shift+C",
                                                command: "Connect",
                                                meaning: "Connect a paired Bluetooth audio device (A2DP/HFP). Disconnects other connected Bluetooth audio first so this one can own the radio link." }, { key: "Shift+X",
                                                    command: "Disconnect", meaning: "Disconnect that Bluetooth radio link (does not unpair)." }, { key: "Shift+A",
                                                        command: "Disconnect all", meaning: "Disconnect every connected device on the Bluetooth list (the first menu item) in one step. Skips ignored devices and does not unpair." }, { key: "Shift+I",
                                                            command: "Isolate", meaning: "Make this the only device for that flow: connect if needed (dropping other Bluetooth audio), set it default, disable other active devices of the same flow (output, input, or both). On a Bluetooth row, isolate that headset's matching endpoints. Isolated rows show ★ plus 🔊 (output) and/or 🎤 (input)." }, { key: "Shift+O",
                                                                command: "Common", meaning: "Profile. Input Maono PD200X and output Office, on the personal PC and the work laptop. Disconnects all Bluetooth audio first (Shift+A), isolates output (connects Office), then isolates the mic." }, { key: "Shift+P",
                                                                    command: "Full PC", meaning: "Profile. Built-in devices only. Disconnects all Bluetooth audio first (Shift+A). Personal PC: Realtek mic (Grupo de microfones) and Realtek speakers (Alto-falantes). Work laptop: integrated mic (Microphone Array / Intel Smart Sound, or the input marked 💻) and integrated speakers (Speakers / Realtek, or the output marked 💻)." }, { key: "Shift+H",
                                                                        command: "Headphones", meaning: "Profile. Input Maono PD200X and output JBL Live 460NC headphones (not the hands-free or headset endpoint). Disconnects all Bluetooth audio first (Shift+A). Works from any page of this menu. Plain H still opens Help." }, { key: "Shift+R",
                                                                            command: "Refresh", meaning: "Reload the device list from Windows." }, { key: "a-z",
                                                                                command: "Jump", meaning: "Select the next row whose first word starts with that letter." }, { key: "Shift+N",
                                                                                    command: "Ignore", meaning: "Hide the selected device from the current list only (Input, Output, or Bluetooth)." }, { key: "Shift+M",
                                                                                        command: "Mark", meaning: "Set or clear a custom emoji label for the selected device (saved across sessions). Empty input clears." }, { key: "Enter",
                                                                                            command: "Restore", meaning: "In the Ignored list, put that row back on its original list only." }, { key: "Shift+U",
                                                                                                command: "Restore",
                                                                                                meaning: "In the Ignored list, same as Enter — restore the selected row." }, { key: "Esc",
                                                                                                    command: "Back",
                                                                                                    meaning: "Back to the root menu." }
    ]
}

AudioBt_ProfileHint() {
    return "Shift+O Common   Shift+P Full PC   Shift+H Headphones   Shift+A all Bluetooth off"
}

AudioBt_HintText() {
    global g_AudioBtMode
    profiles := AudioBt_ProfileHint()
    if (g_AudioBtMode = "root")
        return "1/B Bluetooth   2/I Input   3/O Output   4/H Help   5/G Ignored   Enter open   Esc close   " . profiles
    if (g_AudioBtMode = "help")
        return "Esc back   " . profiles
    if (g_AudioBtMode = "ignore")
        return "Enter restore   letter jump   Shift+M mark   Shift+U restore   Esc back   " . profiles
    return "1-9/0 select   letter jump   Enter default   Shift+C/X connect/disconnect   Shift+D/E disable/enable   Shift+I isolate   Shift+N ignore   Shift+M mark   Shift+R refresh   Esc back   " .
    profiles
}

AudioBt_ModeTitle() {
    global g_AudioBtMode
    switch g_AudioBtMode {
        case "BT": return "Bluetooth devices"
        case "In": return "Input devices"
        case "Out": return "Output devices"
        case "help": return "Help"
        case "ignore": return "Ignored devices"
        default: return "Audio / Bluetooth"
    }
}

AudioBt_Ps1Path() {
    return A_ScriptDir "\infra\tools\AudioBt.ps1"
}

AudioBt_IgnoreIniPath() {
    return A_ScriptDir "\assets\data\audio_bt_ignore.ini"
}

AudioBt_IgnoreEnvSection() {
    global IS_WORK_ENVIRONMENT
    if (IsSet(IS_WORK_ENVIRONMENT) && IS_WORK_ENVIRONMENT)
        return "Ignore_work"
    return "Ignore_personal"
}

AudioBt_IgnoreEntryKey(id, kind) {
    return StrLower(Trim(id)) "`t" Trim(kind)
}

AudioBt_IgnoreSanitize(text) {
    s := Trim(text)
    s := StrReplace(s, "`r", " ")
    s := StrReplace(s, "`n", " ")
    return s
}

AudioBt_IgnoreParseIni(raw, sectionName) {
    target := "[" StrLower(Trim(sectionName)) "]"
    fields := Map()
    count := 0
    inSection := false
    for line in StrSplit(raw, "`n", "`r") {
        line := Trim(line)
        if (line = "" || SubStr(line, 1, 1) = ";")
            continue
        if (SubStr(line, 1, 1) = "[") {
            inSection := (StrLower(line) = target)
            continue
        }
        if (!inSection)
            continue
        eq := InStr(line, "=")
        if (eq < 2)
            continue
        key := StrLower(Trim(SubStr(line, 1, eq - 1)))
        val := Trim(SubStr(line, eq + 1))
        if (key = "count") {
            try count := Integer(val)
            catch {
                count := 0
            }
            continue
        }
        fields[key] := val
    }
    return { count: count, fields: fields }
}

AudioBt_IgnoreItemsFromParsed(parsed) {
    items := []
    seen := Map()
    loop parsed.count {
        idx := A_Index
        id := parsed.fields.Has("id" idx) ? Trim(parsed.fields["id" idx]) : ""
        kind := parsed.fields.Has("kind" idx) ? Trim(parsed.fields["kind" idx]) : ""
        name := parsed.fields.Has("name" idx) ? Trim(parsed.fields["name" idx]) : ""
        if (id = "")
            continue
        key := AudioBt_IgnoreEntryKey(id, kind)
        if (key = "`t" || seen.Has(key))
            continue
        seen[key] := true
        items.Push({ id: id, kind: kind, name: name })
    }
    return items
}

AudioBt_IgnoreApplyItems(items) {
    global g_AudioBtIgnoreItems, g_AudioBtIgnoreIds
    g_AudioBtIgnoreItems := []
    g_AudioBtIgnoreIds := Map()
    for item in items {
        key := AudioBt_IgnoreEntryKey(item.id, item.kind)
        if (key = "`t" || g_AudioBtIgnoreIds.Has(key))
            continue
        g_AudioBtIgnoreIds[key] := true
        g_AudioBtIgnoreItems.Push({ id: item.id, kind: item.kind, name: item.name })
    }
}

AudioBt_IgnoreSectionLines(sectionName, items) {
    lines := ["[" sectionName "]", "Count=" items.Length]
    for item in items {
        idx := A_Index
        lines.Push("Id" idx "=" AudioBt_IgnoreSanitize(item.id))
        lines.Push("Kind" idx "=" AudioBt_IgnoreSanitize(item.kind))
        lines.Push("Name" idx "=" AudioBt_IgnoreSanitize(item.name))
    }
    return lines
}

AudioBt_IgnoreLoad() {
    global g_AudioBtIgnoreItems, g_AudioBtIgnoreIds
    g_AudioBtIgnoreItems := []
    g_AudioBtIgnoreIds := Map()
    path := AudioBt_IgnoreIniPath()
    if !FileExist(path)
        return
    raw := ""
    try raw := FileRead(path, "UTF-8")
    catch {
        return
    }
    section := AudioBt_IgnoreEnvSection()
    items := AudioBt_IgnoreItemsFromParsed(AudioBt_IgnoreParseIni(raw, section))
    ; One-time: legacy [Ignore] becomes personal when that section is empty.
    if (items.Length = 0 && section = "Ignore_personal") {
        legacy := AudioBt_IgnoreItemsFromParsed(AudioBt_IgnoreParseIni(raw, "Ignore"))
        if (legacy.Length > 0)
            items := legacy
    }
    AudioBt_IgnoreApplyItems(items)
}

AudioBt_IgnoreSave() {
    global g_AudioBtIgnoreItems
    path := AudioBt_IgnoreIniPath()
    try DirCreate(A_ScriptDir "\assets\data")
    catch {
    }
    raw := ""
    if FileExist(path) {
        try raw := FileRead(path, "UTF-8")
        catch {
            raw := ""
        }
    }
    personalItems := AudioBt_IgnoreItemsFromParsed(AudioBt_IgnoreParseIni(raw, "Ignore_personal"))
    workItems := AudioBt_IgnoreItemsFromParsed(AudioBt_IgnoreParseIni(raw, "Ignore_work"))
    if (personalItems.Length = 0) {
        legacy := AudioBt_IgnoreItemsFromParsed(AudioBt_IgnoreParseIni(raw, "Ignore"))
        if (legacy.Length > 0)
            personalItems := legacy
    }
    section := AudioBt_IgnoreEnvSection()
    if (section = "Ignore_work")
        workItems := g_AudioBtIgnoreItems
    else
        personalItems := g_AudioBtIgnoreItems
    lines := []
    for line in AudioBt_IgnoreSectionLines("Ignore_personal", personalItems)
        lines.Push(line)
    lines.Push("")
    for line in AudioBt_IgnoreSectionLines("Ignore_work", workItems)
        lines.Push(line)
    text := ""
    for line in lines
        text .= line "`n"
    try FileDelete(path)
    catch {
    }
    FileAppend(text, path, "UTF-8")
}

AudioBt_IsIgnored(id, kind) {
    global g_AudioBtIgnoreIds
    if !IsObject(g_AudioBtIgnoreIds)
        AudioBt_IgnoreLoad()
    key := AudioBt_IgnoreEntryKey(id, kind)
    return Trim(id) != "" && g_AudioBtIgnoreIds.Has(key)
}

AudioBt_IgnoreAdd(row) {
    global g_AudioBtIgnoreItems, g_AudioBtIgnoreIds
    if !IsObject(row)
        return false
    if (Trim(row.id) = "")
        return false
    key := AudioBt_IgnoreEntryKey(row.id, row.kind)
    if (g_AudioBtIgnoreIds.Has(key))
        return false
    g_AudioBtIgnoreIds[key] := true
    g_AudioBtIgnoreItems.Push({ id: row.id, kind: row.kind, name: row.name })
    AudioBt_IgnoreSave()
    return true
}

AudioBt_IgnoreRemove(id, kind) {
    global g_AudioBtIgnoreItems, g_AudioBtIgnoreIds
    key := AudioBt_IgnoreEntryKey(id, kind)
    if (Trim(id) = "" || !g_AudioBtIgnoreIds.Has(key))
        return false
    g_AudioBtIgnoreIds.Delete(key)
    kept := []
    for item in g_AudioBtIgnoreItems {
        if (AudioBt_IgnoreEntryKey(item.id, item.kind) != key)
            kept.Push(item)
    }
    g_AudioBtIgnoreItems := kept
    AudioBt_IgnoreSave()
    return true
}

AudioBt_EmojiIniPath() {
    return A_ScriptDir "\assets\data\audio_bt_emoji.ini"
}

AudioBt_EmojiEnvSection() {
    global IS_WORK_ENVIRONMENT
    if (IsSet(IS_WORK_ENVIRONMENT) && IS_WORK_ENVIRONMENT)
        return "Emoji_work"
    return "Emoji_personal"
}

AudioBt_EmojiItemsFromParsed(parsed) {
    items := []
    seen := Map()
    loop parsed.count {
        idx := A_Index
        id := parsed.fields.Has("id" idx) ? Trim(parsed.fields["id" idx]) : ""
        kind := parsed.fields.Has("kind" idx) ? Trim(parsed.fields["kind" idx]) : ""
        name := parsed.fields.Has("name" idx) ? Trim(parsed.fields["name" idx]) : ""
        emoji := parsed.fields.Has("emoji" idx) ? Trim(parsed.fields["emoji" idx]) : ""
        if (id = "" || emoji = "")
            continue
        key := AudioBt_IgnoreEntryKey(id, kind)
        if (key = "`t" || seen.Has(key))
            continue
        seen[key] := true
        items.Push({ id: id, kind: kind, name: name, emoji: emoji })
    }
    return items
}

AudioBt_EmojiApplyItems(items) {
    global g_AudioBtEmojiItems, g_AudioBtEmojiMap
    g_AudioBtEmojiItems := []
    g_AudioBtEmojiMap := Map()
    for item in items {
        key := AudioBt_IgnoreEntryKey(item.id, item.kind)
        if (key = "`t" || g_AudioBtEmojiMap.Has(key) || Trim(item.emoji) = "")
            continue
        g_AudioBtEmojiMap[key] := item.emoji
        g_AudioBtEmojiItems.Push({ id: item.id, kind: item.kind, name: item.name, emoji: item.emoji })
    }
}

AudioBt_EmojiSectionLines(sectionName, items) {
    lines := ["[" sectionName "]", "Count=" items.Length]
    for item in items {
        idx := A_Index
        lines.Push("Id" idx "=" AudioBt_IgnoreSanitize(item.id))
        lines.Push("Kind" idx "=" AudioBt_IgnoreSanitize(item.kind))
        lines.Push("Name" idx "=" AudioBt_IgnoreSanitize(item.name))
        lines.Push("Emoji" idx "=" AudioBt_IgnoreSanitize(item.emoji))
    }
    return lines
}

AudioBt_EmojiLoad() {
    global g_AudioBtEmojiItems, g_AudioBtEmojiMap
    g_AudioBtEmojiItems := []
    g_AudioBtEmojiMap := Map()
    path := AudioBt_EmojiIniPath()
    if !FileExist(path)
        return
    raw := ""
    try raw := FileRead(path, "UTF-8")
    catch {
        return
    }
    section := AudioBt_EmojiEnvSection()
    items := AudioBt_EmojiItemsFromParsed(AudioBt_IgnoreParseIni(raw, section))
    AudioBt_EmojiApplyItems(items)
}

AudioBt_EmojiSave() {
    global g_AudioBtEmojiItems
    path := AudioBt_EmojiIniPath()
    try DirCreate(A_ScriptDir "\assets\data")
    catch {
    }
    raw := ""
    if FileExist(path) {
        try raw := FileRead(path, "UTF-8")
        catch {
            raw := ""
        }
    }
    personalItems := AudioBt_EmojiItemsFromParsed(AudioBt_IgnoreParseIni(raw, "Emoji_personal"))
    workItems := AudioBt_EmojiItemsFromParsed(AudioBt_IgnoreParseIni(raw, "Emoji_work"))
    section := AudioBt_EmojiEnvSection()
    if (section = "Emoji_work")
        workItems := g_AudioBtEmojiItems
    else
        personalItems := g_AudioBtEmojiItems
    lines := []
    for line in AudioBt_EmojiSectionLines("Emoji_personal", personalItems)
        lines.Push(line)
    lines.Push("")
    for line in AudioBt_EmojiSectionLines("Emoji_work", workItems)
        lines.Push(line)
    text := ""
    for line in lines
        text .= line "`n"
    try FileDelete(path)
    catch {
    }
    FileAppend(text, path, "UTF-8")
}

AudioBt_EmojiGet(id, kind) {
    global g_AudioBtEmojiMap
    if !IsObject(g_AudioBtEmojiMap)
        AudioBt_EmojiLoad()
    key := AudioBt_IgnoreEntryKey(id, kind)
    if (Trim(id) = "" || !g_AudioBtEmojiMap.Has(key))
        return ""
    return g_AudioBtEmojiMap[key]
}

AudioBt_EmojiSet(row, emoji) {
    global g_AudioBtEmojiItems, g_AudioBtEmojiMap
    if !IsObject(row)
        return false
    if (Trim(row.id) = "")
        return false
    key := AudioBt_IgnoreEntryKey(row.id, row.kind)
    emoji := AudioBt_IgnoreSanitize(emoji)
    if !IsObject(g_AudioBtEmojiMap)
        g_AudioBtEmojiMap := Map()
    if !IsObject(g_AudioBtEmojiItems)
        g_AudioBtEmojiItems := []
    kept := []
    for item in g_AudioBtEmojiItems {
        if (AudioBt_IgnoreEntryKey(item.id, item.kind) != key)
            kept.Push(item)
    }
    g_AudioBtEmojiItems := kept
    if (g_AudioBtEmojiMap.Has(key))
        g_AudioBtEmojiMap.Delete(key)
    if (emoji != "") {
        g_AudioBtEmojiMap[key] := emoji
        g_AudioBtEmojiItems.Push({ id: row.id, kind: row.kind, name: row.name, emoji: emoji })
    }
    AudioBt_EmojiSave()
    return true
}

AudioBt_EmojiPrefix(row) {
    if !IsObject(row)
        return ""
    emoji := AudioBt_EmojiGet(row.id, row.kind)
    if (emoji = "")
        return ""
    return emoji . " "
}

AudioBt_FindDefaultRow(kind) {
    global g_AudioBtAllRows
    for row in g_AudioBtAllRows {
        if (row.kind = kind && row.isDefault)
            return row
    }
    return ""
}

AudioBt_DeviceDisplayName(row) {
    if !IsObject(row)
        return "(none)"
    return AudioBt_EmojiPrefix(row) . row.name
}

AudioBt_FormatRootStatus() {
    inName := AudioBt_DeviceDisplayName(AudioBt_FindDefaultRow("In"))
    outName := AudioBt_DeviceDisplayName(AudioBt_FindDefaultRow("Out"))
    return "🎤 Input: " . inName . "`n🔊 Output: " . outName
}

AudioBt_UpdateRootStatus(showError := false) {
    global g_AudioBtStatus, g_AudioBtMode, g_AudioBtAllRows
    if (g_AudioBtMode != "root" || !IsObject(g_AudioBtStatus))
        return
    if (g_AudioBtAllRows.Length = 0 && !AudioBt_FetchAll(showError)) {
        try g_AudioBtStatus.Value := "❌ Could not load active devices"
        catch {
        }
        return
    }
    try g_AudioBtStatus.Value := AudioBt_FormatRootStatus()
    catch {
    }
}

AudioBt_LoadRootStatus(*) {
    global g_AudioBtActive, g_AudioBtMode
    if (!g_AudioBtActive || g_AudioBtMode != "root")
        return
    AudioBt_UpdateRootStatus(false)
}

AudioBt_OnEscape(*) {
    global g_AudioBtActive, g_AudioBtMode
    if (!g_AudioBtActive)
        return false
    if (g_AudioBtMode != "root") {
        AudioBt_ShowRoot()
        return true
    }
    AudioBt_Cleanup()
    return true
}

AudioBt_CheckCloseRequest() {
    global g_AudioBtActive, g_AudioBtOpenFile, g_AudioBtCloseRequestFile
    if (!g_AudioBtActive) {
        try FileDelete(g_AudioBtOpenFile)
        catch {
        }
        try FileDelete(g_AudioBtCloseRequestFile)
        catch {
        }
        return
    }
    if (FileExist(g_AudioBtCloseRequestFile)) {
        try FileDelete(g_AudioBtCloseRequestFile)
        catch {
        }
        AudioBt_Cleanup()
    }
}

AudioBt_UnbindModalHotkeys() {
    global g_AudioBtGui, g_AudioBtHotkeyHandlers, g_AudioBtHotkeysBound
    AudioBt_LetterJumpStop()
    hwnd := 0
    try {
        if (IsObject(g_AudioBtGui))
            hwnd := g_AudioBtGui.Hwnd
    } catch {
        hwnd := 0
    }
    if (hwnd) {
        try HotIfWinActive("ahk_id " hwnd)
        catch {
        }
    }
    for handler in g_AudioBtHotkeyHandlers {
        try Hotkey(handler.key, "Off")
        catch {
        }
    }
    if (hwnd) {
        try HotIf()
        catch {
        }
    }
    g_AudioBtHotkeyHandlers := []
    g_AudioBtHotkeysBound := false
}

AudioBt_BindOne(key, handler) {
    global g_AudioBtHotkeyHandlers
    try {
        Hotkey(key, handler, "On")
        g_AudioBtHotkeyHandlers.Push({ key: key, handler: handler })
    } catch {
    }
}

AudioBt_BindModalHotkeys() {
    global g_AudioBtGui, g_AudioBtHotkeysBound, g_AudioBtMode
    AudioBt_UnbindModalHotkeys()
    hwnd := 0
    try {
        if (IsObject(g_AudioBtGui))
            hwnd := g_AudioBtGui.Hwnd
    } catch {
        hwnd := 0
    }
    if (!hwnd)
        return
    try HotIfWinActive("ahk_id " hwnd)
    catch {
        return
    }

    if (g_AudioBtMode = "root") {
        AudioBt_BindOne("1", AudioBt_OpenSubmenu.Bind("BT"))
        AudioBt_BindOne("Numpad1", AudioBt_OpenSubmenu.Bind("BT"))
        AudioBt_BindOne("b", AudioBt_OpenSubmenu.Bind("BT"))
        AudioBt_BindOne("B", AudioBt_OpenSubmenu.Bind("BT"))
        AudioBt_BindOne("2", AudioBt_OpenSubmenu.Bind("In"))
        AudioBt_BindOne("Numpad2", AudioBt_OpenSubmenu.Bind("In"))
        AudioBt_BindOne("i", AudioBt_OpenSubmenu.Bind("In"))
        AudioBt_BindOne("I", AudioBt_OpenSubmenu.Bind("In"))
        AudioBt_BindOne("3", AudioBt_OpenSubmenu.Bind("Out"))
        AudioBt_BindOne("Numpad3", AudioBt_OpenSubmenu.Bind("Out"))
        AudioBt_BindOne("o", AudioBt_OpenSubmenu.Bind("Out"))
        AudioBt_BindOne("O", AudioBt_OpenSubmenu.Bind("Out"))
        AudioBt_BindOne("4", AudioBt_ShowHelp)
        AudioBt_BindOne("Numpad4", AudioBt_ShowHelp)
        AudioBt_BindOne("h", AudioBt_ShowHelp)
        AudioBt_BindOne("H", AudioBt_ShowHelp)
        AudioBt_BindOne("5", AudioBt_ShowIgnored)
        AudioBt_BindOne("Numpad5", AudioBt_ShowIgnored)
        AudioBt_BindOne("g", AudioBt_ShowIgnored)
        AudioBt_BindOne("G", AudioBt_ShowIgnored)
        AudioBt_BindOne("Enter", AudioBt_OnRootActivate)
        AudioBt_BindOne("NumpadEnter", AudioBt_OnRootActivate)
    } else if (g_AudioBtMode = "help") {
        AudioBt_BindOne("Backspace", AudioBt_OnEscape)
    } else if (g_AudioBtMode = "ignore") {
        loop 9 {
            dig := String(A_Index)
            AudioBt_BindOne(dig, AudioBt_SelectDigit.Bind(A_Index))
            AudioBt_BindOne("Numpad" . dig, AudioBt_SelectDigit.Bind(A_Index))
        }
        AudioBt_BindOne("0", AudioBt_SelectDigit.Bind(10))
        AudioBt_BindOne("Numpad0", AudioBt_SelectDigit.Bind(10))
        AudioBt_BindOne("Enter", AudioBt_OnUnignore)
        AudioBt_BindOne("NumpadEnter", AudioBt_OnUnignore)
        AudioBt_BindOne("Delete", AudioBt_OnUnignore)
        AudioBt_BindOne("+u", AudioBt_OnUnignore)
        AudioBt_BindOne("+m", AudioBt_OnMarkEmoji)
        AudioBt_BindOne("Backspace", AudioBt_OnEscape)
    } else {
        loop 9 {
            dig := String(A_Index)
            AudioBt_BindOne(dig, AudioBt_SelectDigit.Bind(A_Index))
            AudioBt_BindOne("Numpad" . dig, AudioBt_SelectDigit.Bind(A_Index))
        }
        AudioBt_BindOne("0", AudioBt_SelectDigit.Bind(10))
        AudioBt_BindOne("Numpad0", AudioBt_SelectDigit.Bind(10))
        AudioBt_BindOne("Enter", AudioBt_OnDefault)
        AudioBt_BindOne("NumpadEnter", AudioBt_OnDefault)
        AudioBt_BindOne("+d", AudioBt_OnDisable)
        AudioBt_BindOne("+e", AudioBt_OnEnable)
        AudioBt_BindOne("+i", AudioBt_OnIsolate)
        AudioBt_BindOne("+r", AudioBt_OnRefresh)
        AudioBt_BindOne("+c", AudioBt_OnConnect)
        AudioBt_BindOne("+x", AudioBt_OnDisconnect)
        AudioBt_BindOne("+n", AudioBt_OnIgnore)
        AudioBt_BindOne("+m", AudioBt_OnMarkEmoji)
        AudioBt_BindOne("Backspace", AudioBt_OnEscape)
    }
    for prof in AudioBt_ProfileDefs()
        AudioBt_BindOne(prof.key, AudioBt_OnProfile.Bind(prof.key))
    AudioBt_BindOne("+a", AudioBt_OnDisconnectAll)
    AudioBt_BindOne("Escape", AudioBt_OnEscape)

    try HotIf()
    catch {
    }
    g_AudioBtHotkeysBound := true
    if (g_AudioBtMode = "BT" || g_AudioBtMode = "In" || g_AudioBtMode = "Out" || g_AudioBtMode = "ignore")
        AudioBt_LetterJumpStart()
}

; True when hk is a plain letter key (optional $*~ only). Shift/Ctrl/Alt/Win (+^!#) do not count —
; those leave the bare letter free for typeahead.
AudioBt_IsPlainLetterHotkey(hk, ch) {
    s := StrLower(Trim(hk))
    while (s != "" && InStr("$*~", SubStr(s, 1, 1)))
        s := SubStr(s, 2)
    return s = ch
}

AudioBt_Unaccent(s) {
    pairs := [["á", "a"], ["à", "a"], ["â", "a"], ["ã", "a"], ["ä", "a"], ["é", "e"], ["ê", "e"], ["è", "e"],
    ["í", "i"], ["ó", "o"], ["ô", "o"], ["õ", "o"], ["ö", "o"], ["ú", "u"], ["ü", "u"], ["ç", "c"],
    ["Á", "A"], ["À", "A"], ["Â", "A"], ["Ã", "A"], ["É", "E"], ["Ê", "E"], ["Í", "I"], ["Ó", "O"],
    ["Ô", "O"], ["Õ", "O"], ["Ú", "U"], ["Ü", "U"], ["Ç", "C"]]
    for p in pairs
        s := StrReplace(s, p[1], p[2])
    return s
}

; First word of the name (emoji stripped), unaccented — letter jump uses its first character.
AudioBt_NameForLetterJump(row) {
    if (!IsObject(row))
        return ""
    name := row.HasProp("name") ? Trim(row.name) : ""
    if (name = "")
        return ""
    try {
        split := PromptData_SplitLeadingEmoji(name)
        if (split.name != "")
            name := Trim(split.name)
    } catch {
    }
    name := Trim(RegExReplace(name, "[ \t]+", " "))
    if (name = "")
        return ""
    word := StrSplit(name, " ")[1]
    return AudioBt_Unaccent(word)
}

AudioBt_LetterJumpStop() {
    global g_AudioBtLetterJump, g_AudioBtGui
    if (!IsObject(g_AudioBtLetterJump) || !g_AudioBtLetterJump.HasProp("chars")) {
        g_AudioBtLetterJump := ""
        return
    }
    hwnd := 0
    try {
        if (IsObject(g_AudioBtGui))
            hwnd := g_AudioBtGui.Hwnd
    } catch {
        hwnd := 0
    }
    if (hwnd) {
        try HotIfWinActive("ahk_id " hwnd)
        catch {
            g_AudioBtLetterJump := ""
            return
        }
    }
    for ch in g_AudioBtLetterJump.chars {
        try Hotkey(ch, "Off")
        catch {
        }
        try Hotkey(StrUpper(ch), "Off")
        catch {
        }
    }
    if (hwnd) {
        try HotIf()
        catch {
        }
    }
    g_AudioBtLetterJump := ""
}

AudioBt_LetterJumpMakeHandler(char) {
    return (*) => AudioBt_LetterJumpHandle(char)
}

AudioBt_LetterJumpHandle(char) {
    global g_AudioBtLv, g_AudioBtRows, g_AudioBtActive, g_AudioBtBusy
    if (!g_AudioBtActive || g_AudioBtBusy || !IsObject(g_AudioBtLv) || !IsObject(g_AudioBtRows))
        return
    after := 0
    try after := g_AudioBtLv.GetNext()
    catch {
        after := 0
    }
    rowNum := ModalList_FindNextByStartingLetter(g_AudioBtRows, char, after, AudioBt_NameForLetterJump)
    if (rowNum > 0)
        ListView_SelectRowFocused(g_AudioBtLv, rowNum)
}

AudioBt_LetterJumpStart() {
    global g_AudioBtLetterJump, g_AudioBtGui, g_AudioBtHotkeyHandlers
    AudioBt_LetterJumpStop()
    if (!IsObject(g_AudioBtGui))
        return
    hwnd := 0
    try hwnd := g_AudioBtGui.Hwnd
    catch {
        return
    }
    if (!hwnd)
        return
    chars := []
    try HotIfWinActive("ahk_id " hwnd)
    catch {
        return
    }
    loop 26 {
        ch := Chr(96 + A_Index)
        skip := false
        for handler in g_AudioBtHotkeyHandlers {
            ; Only plain letter action keys block jump; Shift+C etc. leave "c" free.
            if (AudioBt_IsPlainLetterHotkey(handler.key, ch)) {
                skip := true
                break
            }
        }
        if (skip)
            continue
        handler := AudioBt_LetterJumpMakeHandler(ch)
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
    g_AudioBtLetterJump := { chars: chars }
}

AudioBt_DestroyGui() {
    global g_AudioBtGui, g_AudioBtLv, g_AudioBtHint, g_AudioBtStatus
    AudioBt_UnbindModalHotkeys()
    if (IsObject(g_AudioBtGui)) {
        try g_AudioBtGui.Destroy()
        catch {
        }
        g_AudioBtGui := false
    }
    g_AudioBtLv := false
    g_AudioBtHint := false
    g_AudioBtStatus := false
}

AudioBt_Cleanup() {
    global g_AudioBtActive, g_AudioBtRows, g_AudioBtAllRows
    global g_AudioBtOpenFile, g_AudioBtCloseRequestFile, g_AudioBtCloseCheckTimer
    global g_OnEscapePressed, g_AudioBtBusy, g_AudioBtMode

    g_AudioBtActive := false
    g_AudioBtBusy := false
    g_AudioBtMode := "root"
    SetTimer(AudioBt_CheckCloseRequest, 0)
    g_AudioBtCloseCheckTimer := ""
    try FileDelete(g_AudioBtOpenFile)
    catch {
    }
    try FileDelete(g_AudioBtCloseRequestFile)
    catch {
    }

    AudioBt_BusyHide()
    AudioBt_DestroyGui()
    if (g_OnEscapePressed = AudioBt_OnEscape)
        g_OnEscapePressed := ""
    try Utils_EnsureGlobalEscapeHotkey()
    catch {
    }
    g_AudioBtRows := []
    g_AudioBtAllRows := []
}

AudioBt_WorkArea(&monitorLeft, &monitorTop, &monitorRight, &monitorBottom) {
    MonitorGetWorkArea(1, &monitorLeft, &monitorTop, &monitorRight, &monitorBottom)
    activeWin := 0
    try activeWin := WinGetID("A")
    catch {
        activeWin := 0
    }
    if (!activeWin)
        return
    rect := Buffer(16, 0)
    if !DllCall("GetWindowRect", "ptr", activeWin, "ptr", rect)
        return
    winLeft := NumGet(rect, 0, "int")
    winTop := NumGet(rect, 4, "int")
    winRight := NumGet(rect, 8, "int")
    winBottom := NumGet(rect, 12, "int")
    centerX := winLeft + (winRight - winLeft) // 2
    centerY := winTop + (winBottom - winTop) // 2
    loop MonitorGetCount() {
        idx := A_Index
        MonitorGetWorkArea(idx, &l, &t, &r, &b)
        if (centerX >= l && centerX <= r && centerY >= t && centerY <= b) {
            monitorLeft := l
            monitorTop := t
            monitorRight := r
            monitorBottom := b
            break
        }
    }
}

AudioBt_CreateGui(lvHeight := 360) {
    global g_AudioBtGui, g_AudioBtLv, g_AudioBtHint, g_AudioBtStatus, g_AudioBtMode

    AudioBt_DestroyGui()
    AudioBt_WorkArea(&monitorLeft, &monitorTop, &monitorRight, &monitorBottom)
    monitorWidth := monitorRight - monitorLeft
    monitorHeight := monitorBottom - monitorTop

    g_AudioBtGui := Gui("+AlwaysOnTop +ToolWindow", AudioBt_ModeTitle())
    g_AudioBtGui.SetFont("s10", "Segoe UI")
    g_AudioBtHint := g_AudioBtGui.Add("Text", "w720", AudioBt_HintText())
    if (g_AudioBtMode = "help")
        lvCols := ["Key", "Command", "Meaning"]
    else if (g_AudioBtMode = "ignore")
        lvCols := ["#", "Name", "Kind"]
    else
        lvCols := ["#", "Name", "State"]
    g_AudioBtLv := g_AudioBtGui.Add("ListView", "w720 h" lvHeight " -Multi", lvCols)
    g_AudioBtLv.SetFont("s14", "Segoe UI")
    g_AudioBtLv.OnEvent("DoubleClick", AudioBt_OnListActivate)
    if (g_AudioBtMode = "BT" || g_AudioBtMode = "In" || g_AudioBtMode = "Out")
        AudioBt_LvEnableRowColors(g_AudioBtLv)
    statusExtra := 0
    if (g_AudioBtMode = "root") {
        g_AudioBtGui.SetFont("s15 Bold", "Segoe UI")
        g_AudioBtStatus := g_AudioBtGui.Add("Text", "w720 r2 Section", "⏳ Loading active devices…")
        g_AudioBtGui.SetFont("s10", "Segoe UI")
        statusExtra := 56
    } else {
        g_AudioBtStatus := false
    }
    g_AudioBtGui.Add("Button", "w100 Section", (g_AudioBtMode = "root") ? "Close" : "Back").OnEvent("Click",
        AudioBt_OnEscape)
    g_AudioBtGui.OnEvent("Close", (*) => AudioBt_Cleanup())
    g_AudioBtGui.OnEvent("Escape", AudioBt_OnEscape)

    guiW := 750
    guiH := lvHeight + 100 + statusExtra
    guiX := monitorLeft + (monitorWidth - guiW) // 2
    guiY := monitorTop + (monitorHeight - guiH) // 2
    if (guiX < monitorLeft + 20)
        guiX := monitorLeft + 20
    if (guiY < monitorTop + 20)
        guiY := monitorTop + 20

    g_AudioBtGui.Show("x" . guiX . " y" . guiY)
    try g_AudioBtLv.Focus()
    catch {
    }
    AudioBt_BindModalHotkeys()
}

AudioBt_Run(action, id := "") {
    ps1 := AudioBt_Ps1Path()
    if !FileExist(ps1)
        return { ok: false, text: "Missing AudioBt.ps1" }
    outFile := A_Temp "\audiobt-out-" A_TickCount ".txt"
    cmd := 'powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "' ps1 '" -Action ' action
    if (id != "")
        cmd .= ' -Id "' id '"'
    cmd .= ' -OutFile "' outFile '"'
    pid := 0
    try Run(cmd, , "Hide", &pid)
    catch {
        pid := 0
    }
    if (pid) {
        deadline := A_TickCount + 25000
        while (ProcessExist(pid) && A_TickCount < deadline)
            Sleep 30
    }
    text := ""
    try {
        if FileExist(outFile)
            text := Trim(FileRead(outFile, "UTF-8"), "`r`n")
    } catch {
    }
    try FileDelete(outFile)
    catch {
    }
    ok := (text != "" && SubStr(text, 1, 4) != "ERR`t")
    return { ok: ok, text: text, exitCode: ok ? 0 : 1 }
}

AudioBt_ParseList(text) {
    rows := []
    if (text = "" || SubStr(text, 1, 4) = "ERR`t")
        return rows
    for line in StrSplit(text, "`n", "`r") {
        line := Trim(line)
        if (line = "")
            continue
        parts := StrSplit(line, "`t")
        if (parts.Length < 6)
            continue
        if (A_Index = 1 && StrLower(parts[1]) = "id")
            continue
        rows.Push({
            id: parts[1],
            kind: parts[2],
            name: parts[3],
            state: parts[4],
            isDefault: parts[5] = "1",
            canConnect: parts[6] = "1",
            iso: (parts.Length >= 7) ? parts[7] : ""
        })
    }
    return rows
}

AudioBt_FilterRows(allRows, kind) {
    rows := []
    for row in allRows {
        if (row.kind = kind && !AudioBt_IsIgnored(row.id, row.kind))
            rows.Push(row)
    }
    return rows
}

AudioBt_DigitLabel(index) {
    if (index >= 1 && index <= 9)
        return String(index)
    if (index = 10)
        return "0"
    return ""
}

AudioBt_IsolatePrefix(row) {
    iso := ""
    if (IsObject(row) && row.HasProp("iso"))
        iso := row.iso
    if (iso = "" && IsObject(row) && InStr(row.state, "Isolated")) {
        if (row.kind = "Out")
            iso := "Out"
        else if (row.kind = "In")
            iso := "In"
        else
            iso := "InOut"
    }
    if (iso = "")
        return ""
    icons := "★"
    if (iso = "Out" || iso = "InOut")
        icons .= " 🔊"
    if (iso = "In" || iso = "InOut")
        icons .= " 🎤"
    return icons . " "
}

AudioBt_PopulateRootLv() {
    global g_AudioBtLv
    if (!IsObject(g_AudioBtLv))
        return
    g_AudioBtLv.Delete()
    for item in AudioBt_RootItems() {
        g_AudioBtLv.Add("", item.key, item.title, item.detail)
    }
    try g_AudioBtLv.ModifyCol(1, 40)
    try g_AudioBtLv.ModifyCol(2, 140)
    try g_AudioBtLv.ModifyCol(3, 520)
    ListView_SelectRowFocused(g_AudioBtLv, 1)
}

AudioBt_PopulateHelpLv() {
    global g_AudioBtLv
    if (!IsObject(g_AudioBtLv))
        return
    g_AudioBtLv.Delete()
    for row in AudioBt_HelpRows() {
        g_AudioBtLv.Add("", row.key, row.command, row.meaning)
    }
    try g_AudioBtLv.ModifyCol(1, 90)
    try g_AudioBtLv.ModifyCol(2, 110)
    try g_AudioBtLv.ModifyCol(3, 500)
    ListView_SelectRowFocused(g_AudioBtLv, 1)
}

AudioBt_PopulateDeviceLv(keepName := "") {
    global g_AudioBtLv, g_AudioBtRows
    if (!IsObject(g_AudioBtLv))
        return
    g_AudioBtLv.Delete()
    selectRow := 1
    for row in g_AudioBtRows {
        idx := A_Index
        prefix := AudioBt_EmojiPrefix(row) . AudioBt_IsolatePrefix(row)
        g_AudioBtLv.Add("", AudioBt_DigitLabel(idx), prefix . row.name, AudioBt_StateDisplay(row))
        if (keepName != "" && row.name = keepName)
            selectRow := idx
    }
    try g_AudioBtLv.ModifyCol(1, 40)
    try g_AudioBtLv.ModifyCol(2, 460)
    try g_AudioBtLv.ModifyCol(3, 200)
    if (g_AudioBtRows.Length > 0)
        ListView_SelectRowFocused(g_AudioBtLv, selectRow)
    try DllCall("InvalidateRect", "ptr", g_AudioBtLv.Hwnd, "ptr", 0, "int", 1)
    catch {
    }
}

; Device lists: soft green = isolated, gray = everything else. ◆ marks isolated for colorblind reading.
AudioBt_LvEnableRowColors(lv) {
    if (!IsObject(lv))
        return
    try hwnd := lv.Hwnd
    catch {
        return
    }
    if (!hwnd)
        return
    ; LVS_EX_DOUBLEBUFFER reduces flicker while custom-drawing row backgrounds.
    try SendMessage(0x1036, 0x010000, 0x010000, hwnd) ; LVM_SETEXTENDEDLISTVIEWSTYLE
    catch {
    }
    ; Clear Explorer theme so clrTextBk from custom draw is honored.
    try DllCall("uxtheme\SetWindowTheme", "ptr", hwnd, "wstr", "", "wstr", "")
    catch {
    }
    try lv.OnNotify(-12, AudioBt_LvCustomDraw) ; NM_CUSTOMDRAW
    catch {
    }
}

AudioBt_RowIsIsolated(row) {
    if !IsObject(row)
        return false
    if row.HasProp("iso") && row.iso != ""
        return true
    return InStr(row.state, "Isolated")
}

AudioBt_StateDisplay(row) {
    if !IsObject(row)
        return ""
    if AudioBt_RowIsIsolated(row)
        return "◆ " . row.state
    return row.state
}

AudioBt_LvRowBkColor(row) {
    ; COLORREF is BGR. Isolated soft green #E3F5DC → 0xDCF5E3; general gray #D6D6D6.
    if !IsObject(row)
        return ""
    if AudioBt_RowIsIsolated(row)
        return 0xDCF5E3
    return 0xD6D6D6
}

AudioBt_LvCustomDraw(LV, L) {
    global g_AudioBtMode, g_AudioBtRows
    Critical -1
    static SizeNMHDR := A_PtrSize * 3
    static SizeNCD := SizeNMHDR + 16 + (A_PtrSize * 5)
    static OffItem := SizeNMHDR + 16 + (A_PtrSize * 2)
    static OffCT := SizeNCD
    static OffCB := OffCT + 4
    if (g_AudioBtMode != "BT" && g_AudioBtMode != "In" && g_AudioBtMode != "Out")
        return 0
    drawStage := NumGet(L + SizeNMHDR, "UInt")
    if (drawStage = 0x000001) ; CDDS_PREPAINT
        return 0x20 ; CDRF_NOTIFYITEMDRAW
    if (drawStage != 0x010001) ; CDDS_ITEMPREPAINT
        return 0
    row := NumGet(L + OffItem, "UPtr") + 1
    item := row - 1
    ; Keep system selection highlight so the focused row stays obvious.
    try {
        if DllCall("SendMessage", "ptr", LV.Hwnd, "uint", 0x102C, "ptr", item, "ptr", 0x0002, "uint") ; LVIS_SELECTED
            return 0
    } catch {
    }
    if (row < 1 || row > g_AudioBtRows.Length)
        return 0
    bk := AudioBt_LvRowBkColor(g_AudioBtRows[row])
    if (bk = "")
        return 0
    NumPut("UInt", 0x000000, L + OffCT) ; text
    NumPut("UInt", bk, L + OffCB)
    return 0x02 ; CDRF_NEWFONT
}

AudioBt_PopulateIgnoredLv() {
    global g_AudioBtLv, g_AudioBtRows, g_AudioBtIgnoreItems
    g_AudioBtRows := g_AudioBtIgnoreItems
    if (!IsObject(g_AudioBtLv))
        return
    g_AudioBtLv.Delete()
    for row in g_AudioBtRows {
        idx := A_Index
        kind := row.kind
        if (kind = "BT")
            kind := "Bluetooth"
        else if (kind = "In")
            kind := "Input"
        else if (kind = "Out")
            kind := "Output"
        g_AudioBtLv.Add("", AudioBt_DigitLabel(idx), AudioBt_EmojiPrefix(row) . row.name, kind)
    }
    try g_AudioBtLv.ModifyCol(1, 40)
    try g_AudioBtLv.ModifyCol(2, 480)
    try g_AudioBtLv.ModifyCol(3, 180)
    if (g_AudioBtRows.Length > 0)
        ListView_SelectRowFocused(g_AudioBtLv, 1)
}

AudioBt_SelectedIndex() {
    global g_AudioBtLv, g_AudioBtRows, g_AudioBtMode
    if (!IsObject(g_AudioBtLv))
        return 0
    rowNum := g_AudioBtLv.GetNext(0, "Focused")
    if (rowNum < 1)
        rowNum := g_AudioBtLv.GetNext(0)
    if (g_AudioBtMode = "root") {
        if (rowNum < 1 || rowNum > AudioBt_RootItems().Length)
            return 0
        return rowNum
    }
    if (rowNum < 1 || rowNum > g_AudioBtRows.Length)
        return 0
    return rowNum
}

AudioBt_SelectedRow() {
    global g_AudioBtRows, g_AudioBtMode
    if (g_AudioBtMode = "root")
        return ""
    idx := AudioBt_SelectedIndex()
    if (idx < 1)
        return ""
    return g_AudioBtRows[idx]
}

AudioBt_SetHint(text) {
    global g_AudioBtHint
    if (IsObject(g_AudioBtHint)) {
        try g_AudioBtHint.Value := text
        catch {
        }
    }
}

AudioBt_BusyShow(state) {
    StandardLoadingBar_CloseKeysOverlay()
    StandardLoadingBar_Show(state, BANNER_ACCENT_INTERMEDIATE, { passive: false, centerOnHwnd: 0 })
}

AudioBt_BusyHide() {
    try StandardLoadingBar_Hide(0)
    catch {
    }
}

AudioBt_RefocusLv() {
    global g_AudioBtLv
    try g_AudioBtLv.Focus()
    catch {
    }
}

AudioBt_ActionBusyText(action, row) {
    verb := ""
    switch action {
        case "disconnect": verb := "Disconnecting"
        case "connect": verb := "Connecting"
        case "default": verb := "Setting default"
        case "enable": verb := "Enabling"
        case "disable": verb := "Disabling"
        case "isolate":
            verb := InStr(row.state, "Disconnected") ? "Connecting and isolating" : "Isolating"
        default: verb := "Working"
    }
    return "⏳ " . verb . " " . row.name . "…"
}

AudioBt_StripResult(text) {
    msg := text
    if (SubStr(msg, 1, 3) = "OK`t")
        msg := SubStr(msg, 4)
    else if (SubStr(msg, 1, 4) = "ERR`t")
        msg := SubStr(msg, 5)
    return Trim(msg)
}

AudioBt_FetchAll(showError := true) {
    global g_AudioBtAllRows, g_AudioBtBusy
    result := AudioBt_Run("list")
    if (!result.ok) {
        g_AudioBtBusy := false
        AudioBt_SetHint(AudioBt_HintText())
        if (showError) {
            msg := result.text
            if (SubStr(msg, 1, 4) = "ERR`t")
                msg := SubStr(msg, 5)
            if (msg = "")
                msg := "Failed to list audio devices"
            if (SubStr(msg, 1, 1) != "❌")
                msg := "❌ " . msg
            ShowNotification_WM(msg)
        }
        return false
    }
    g_AudioBtAllRows := AudioBt_ParseList(result.text)
    return true
}

AudioBt_Refresh(keepName := "", showError := true) {
    global g_AudioBtRows, g_AudioBtAllRows, g_AudioBtBusy, g_AudioBtMode
    if (g_AudioBtMode = "root" || g_AudioBtMode = "help" || g_AudioBtMode = "ignore") {
        g_AudioBtBusy := false
        return true
    }
    if (!AudioBt_FetchAll(showError))
        return false
    g_AudioBtRows := AudioBt_FilterRows(g_AudioBtAllRows, g_AudioBtMode)
    AudioBt_PopulateDeviceLv(keepName)
    AudioBt_SetHint(AudioBt_HintText())
    g_AudioBtBusy := false
    return true
}

AudioBt_SelectDigit(index, *) {
    global g_AudioBtLv, g_AudioBtRows, g_AudioBtBusy, g_AudioBtMode
    if (g_AudioBtBusy || !IsObject(g_AudioBtLv) || g_AudioBtMode = "root" || g_AudioBtMode = "help")
        return
    if (index < 1 || index > g_AudioBtRows.Length)
        return
    ListView_SelectRowFocused(g_AudioBtLv, index)
}

AudioBt_OpenSubmenu(kind, *) {
    global g_AudioBtMode, g_AudioBtBusy, g_AudioBtActive, g_AudioBtRows, g_AudioBtAllRows
    if (!g_AudioBtActive)
        return
    g_AudioBtMode := kind
    AudioBt_CreateGui(360)
    AudioBt_SetHint(AudioBt_HintText())
    g_AudioBtBusy := true
    needFetch := (g_AudioBtAllRows.Length = 0)
    fetchFailed := false
    if (needFetch)
        AudioBt_BusyShow("⏳ Loading " . StrLower(AudioBt_ModeTitle()) . "…")
    try {
        if (needFetch && !AudioBt_FetchAll(false))
            fetchFailed := true
        else {
            g_AudioBtRows := AudioBt_FilterRows(g_AudioBtAllRows, kind)
            AudioBt_PopulateDeviceLv()
            AudioBt_SetHint(AudioBt_HintText())
        }
    } finally {
        g_AudioBtBusy := false
        if (needFetch)
            AudioBt_BusyHide()
        AudioBt_RefocusLv()
    }
    if (fetchFailed)
        ShowNotification_WM("❌ Failed to list audio devices")
}

AudioBt_OnRootActivate(*) {
    global g_AudioBtMode
    if (g_AudioBtMode != "root")
        return
    idx := AudioBt_SelectedIndex()
    items := AudioBt_RootItems()
    if (idx < 1 || idx > items.Length)
        return
    kind := items[idx].kind
    if (kind = "help")
        AudioBt_ShowHelp()
    else if (kind = "ignore")
        AudioBt_ShowIgnored()
    else
        AudioBt_OpenSubmenu(kind)
}

AudioBt_ShowHelp(*) {
    global g_AudioBtMode, g_AudioBtBusy, g_AudioBtActive, g_AudioBtRows
    if (!g_AudioBtActive)
        return
    g_AudioBtMode := "help"
    g_AudioBtBusy := false
    g_AudioBtRows := []
    AudioBt_CreateGui(360)
    AudioBt_PopulateHelpLv()
    AudioBt_SetHint(AudioBt_HintText())
    AudioBt_RefocusLv()
}

AudioBt_ShowIgnored(*) {
    global g_AudioBtMode, g_AudioBtBusy, g_AudioBtActive, g_AudioBtRows
    if (!g_AudioBtActive)
        return
    AudioBt_IgnoreLoad()
    g_AudioBtMode := "ignore"
    g_AudioBtBusy := false
    AudioBt_CreateGui(360)
    AudioBt_PopulateIgnoredLv()
    AudioBt_SetHint(AudioBt_HintText())
    AudioBt_RefocusLv()
    if (g_AudioBtRows.Length = 0)
        ShowCenteredOverlay_Utils("Ignore list is empty", 1400, BANNER_ACCENT_INTERMEDIATE)
}

AudioBt_OnIgnore(*) {
    global g_AudioBtBusy, g_AudioBtActive, g_AudioBtMode, g_AudioBtAllRows
    if (!g_AudioBtActive || g_AudioBtBusy || g_AudioBtMode = "root" || g_AudioBtMode = "help" || g_AudioBtMode =
        "ignore")
        return
    row := AudioBt_SelectedRow()
    if (!IsObject(row)) {
        ShowNotification_WM("Select a device first")
        return
    }
    if (AudioBt_IsIgnored(row.id, row.kind)) {
        ShowNotification_WM("Already ignored")
        return
    }
    if !AudioBt_IgnoreAdd(row) {
        ShowNotification_WM("Could not ignore that device")
        return
    }
    g_AudioBtRows := AudioBt_FilterRows(g_AudioBtAllRows, g_AudioBtMode)
    AudioBt_PopulateDeviceLv()
    AudioBt_RefocusLv()
    ShowCenteredOverlay_Utils("Ignored: " . row.name, 1400, BANNER_ACCENT_SUCCESS)
}

AudioBt_OnMarkEmoji(*) {
    global g_AudioBtBusy, g_AudioBtActive, g_AudioBtMode, g_AudioBtGui
    if (!g_AudioBtActive || g_AudioBtBusy || g_AudioBtMode = "root" || g_AudioBtMode = "help")
        return
    row := AudioBt_SelectedRow()
    if (!IsObject(row)) {
        ShowNotification_WM("Select a device first")
        return
    }
    current := AudioBt_EmojiGet(row.id, row.kind)
    prompt := "Emoji for:`n" . row.name . "`n`nPaste or type an emoji. Leave empty to clear."
    try {
        if (IsObject(g_AudioBtGui))
            g_AudioBtGui.Opt("-AlwaysOnTop")
    } catch {
    }
    try
        result := InputBox(prompt, "Mark device emoji", "w420 h180", current)
    finally {
        try {
            if (IsObject(g_AudioBtGui))
                g_AudioBtGui.Opt("+AlwaysOnTop")
        } catch {
        }
    }
    if (result.Result != "OK") {
        AudioBt_RefocusLv()
        return
    }
    emoji := AudioBt_IgnoreSanitize(result.Value)
    if !AudioBt_EmojiSet(row, emoji) {
        ShowNotification_WM("Could not save emoji")
        AudioBt_RefocusLv()
        return
    }
    keepName := row.name
    if (g_AudioBtMode = "ignore")
        AudioBt_PopulateIgnoredLv()
    else
        AudioBt_PopulateDeviceLv(keepName)
    AudioBt_RefocusLv()
    if (emoji = "")
        ShowCenteredOverlay_Utils("Emoji cleared: " . row.name, 1400, BANNER_ACCENT_INTERMEDIATE)
    else
        ShowCenteredOverlay_Utils(emoji . " " . row.name, 1400, BANNER_ACCENT_SUCCESS)
}

AudioBt_OnUnignore(*) {
    global g_AudioBtBusy, g_AudioBtActive, g_AudioBtMode
    if (!g_AudioBtActive || g_AudioBtBusy || g_AudioBtMode != "ignore")
        return
    row := AudioBt_SelectedRow()
    if (!IsObject(row)) {
        ShowNotification_WM("Select a device first")
        return
    }
    name := row.name
    if !AudioBt_IgnoreRemove(row.id, row.kind) {
        ShowNotification_WM("Could not restore that device")
        return
    }
    AudioBt_PopulateIgnoredLv()
    AudioBt_RefocusLv()
    ShowCenteredOverlay_Utils("Restored: " . name, 1400, BANNER_ACCENT_SUCCESS)
}

AudioBt_SettingsDeviceName(row) {
    global g_AudioBtAllRows
    if !IsObject(row)
        return ""
    if (row.kind = "BT")
        return row.name
    best := ""
    for bt in g_AudioBtAllRows {
        if (bt.kind != "BT" || Trim(bt.name) = "")
            continue
        if InStr(row.name, bt.name) && StrLen(bt.name) >= StrLen(best)
            best := bt.name
    }
    if (best != "")
        return best
    if RegExMatch(row.name, "\(([^)]+)\)", &m)
        return m[1]
    return row.name
}

AudioBt_ShouldSettingsFallback(action, row, result) {
    if (action != "connect" && action != "isolate")
        return false
    if !IsObject(row)
        return false
    if (row.canConnect != true && row.kind != "BT")
        return false
    msg := AudioBt_StripResult(IsObject(result) ? result.text : "")
    if InStr(msg, "SetDefault failed")
        return false
    if InStr(msg, "Not a paired Bluetooth audio device")
        return false
    if InStr(msg, "Bluetooth device not found")
        return false
    return true
}

AudioBt_MergeSettingsErr(priorText, extra) {
    base := AudioBt_StripResult(priorText)
    extra := Trim(extra)
    if (extra = "")
        return (SubStr(priorText, 1, 4) = "ERR`t") ? priorText : "ERR`t" base
    if (base = "")
        return "ERR`tSettings: " extra
    return "ERR`t" base "; Settings: " extra
}

AudioBt_TrySettingsFallback(action, row, prior) {
    global g_AudioBtGui
    btName := AudioBt_SettingsDeviceName(row)
    AudioBt_BusyHide()
    hidden := false
    try {
        if IsObject(g_AudioBtGui) {
            g_AudioBtGui.Hide()
            hidden := true
        }
    } catch {
    }
    ui := { ok: false, err: "Settings connect failed" }
    try {
        ui := AudioBt_SettingsUiConnect(btName)
    } finally {
        if hidden {
            try g_AudioBtGui.Show()
            catch {
            }
            try WinActivate("ahk_id " g_AudioBtGui.Hwnd)
            catch {
            }
        }
    }
    if (!IsObject(ui) || !ui.ok)
        return { ok: false, text: AudioBt_MergeSettingsErr(prior.text, IsObject(ui) ? ui.err : ""), exitCode: 1 }
    AudioBt_BusyShow("⏳ Confirming " . btName . "…")
    confirm := AudioBt_Run("confirm", row.id)
    if (!confirm.ok)
        return { ok: false, text: AudioBt_MergeSettingsErr(prior.text, AudioBt_StripResult(confirm.text)),
            exitCode: 1 }
    if (action = "isolate")
        return AudioBt_Run("isolate", row.id)
    return confirm
}

AudioBt_DoAction(action, requireBt := false) {
    global g_AudioBtBusy, g_AudioBtActive, g_AudioBtMode
    if (!g_AudioBtActive || g_AudioBtBusy || g_AudioBtMode = "root" || g_AudioBtMode = "help" || g_AudioBtMode =
        "ignore")
        return
    row := AudioBt_SelectedRow()
    if (!IsObject(row)) {
        ShowNotification_WM("Select a device first")
        return
    }
    if (requireBt && row.canConnect != true && row.kind != "BT") {
        ShowNotification_WM("Not a Bluetooth audio device")
        return
    }
    g_AudioBtBusy := true
    AudioBt_BusyShow(AudioBt_ActionBusyText(action, row))
    result := ""
    try {
        result := AudioBt_Run(action, row.id)
        if (!result.ok && AudioBt_ShouldSettingsFallback(action, row, result)) {
            AudioBt_BusyShow("⏳ Trying Settings connect " . AudioBt_SettingsDeviceName(row) . "…")
            result := AudioBt_TrySettingsFallback(action, row, result)
        }
        StandardLoadingBar_Update("⏳ Refreshing devices…", BANNER_ACCENT_INTERMEDIATE)
        AudioBt_Refresh(row.name, false)
    } finally {
        g_AudioBtBusy := false
        AudioBt_BusyHide()
        AudioBt_RefocusLv()
    }
    msg := AudioBt_StripResult(IsObject(result) ? result.text : "")
    if (IsObject(result) && result.ok) {
        ShowCenteredOverlay_Utils("✅ " . (msg = "" ? "Done" : msg), 1400, BANNER_ACCENT_SUCCESS)
        if (action = "isolate" || action = "disconnect")
            AudioBt_Cleanup()
    } else {
        ShowNotification_WM("❌ " . (msg = "" ? "Action failed" : msg))
    }
}

AudioBt_OnDefault(*) {
    AudioBt_DoAction("default")
}

AudioBt_OnDisable(*) {
    AudioBt_DoAction("disable")
}

AudioBt_OnEnable(*) {
    AudioBt_DoAction("enable")
}

AudioBt_OnConnect(*) {
    AudioBt_DoAction("connect", true)
}

AudioBt_OnDisconnect(*) {
    AudioBt_DoAction("disconnect", true)
}

; Connected rows on the Bluetooth list (menu item 1). Ignored devices stay hidden and are left alone.
; "Disconnected" contains the letters of "Connected", so that word has to be excluded first.
AudioBt_BtListRowIsConnected(row) {
    if (!IsObject(row) || row.kind != "BT")
        return false
    if AudioBt_IsIgnored(row.id, row.kind)
        return false
    if InStr(row.state, "Disconnected")
        return false
    return InStr(row.state, "Connected")
}

AudioBt_JoinNames(names) {
    text := ""
    for name in names
        text .= (text = "" ? "" : ", ") . name
    return text
}

AudioBt_DisconnectAllBluetooth(&dropped, &failed) {
    global g_AudioBtAllRows, g_AudioBtBusy
    dropped := []
    failed := []
    AudioBt_BusyShow("⏳ Disconnecting Bluetooth audio…")
    if (!AudioBt_FetchAll(false))
        return false
    g_AudioBtBusy := true
    targets := []
    for row in g_AudioBtAllRows {
        if AudioBt_BtListRowIsConnected(row)
            targets.Push(row)
    }
    for row in targets {
        AudioBt_BusyShow("⏳ Disconnecting " . row.name . "…")
        result := AudioBt_Run("disconnect", row.id)
        if (IsObject(result) && result.ok)
            dropped.Push(row.name)
        else
            failed.Push(row.name)
    }
    return true
}

AudioBt_OnDisconnectAll(*) {
    global g_AudioBtActive, g_AudioBtBusy
    if (!g_AudioBtActive || g_AudioBtBusy)
        return
    g_AudioBtBusy := true
    dropped := []
    failed := []
    ; Set before Cleanup. Cleanup hides the loading bar, which would erase a banner shown first.
    doneMsg := ""
    try {
        if (!AudioBt_DisconnectAllBluetooth(&dropped, &failed)) {
            ShowNotification_WM("❌ Could not list Bluetooth devices")
            return
        }
        if (dropped.Length = 0 && failed.Length = 0)
            doneMsg := "✅ Bluetooth audio is off"
        else if (failed.Length = 0)
            doneMsg := "✅ Disconnected " . AudioBt_JoinNames(dropped)
        else {
            AudioBt_FetchAll(false)
            AudioBt_ProfileRefreshUi()
            if (dropped.Length = 0)
                ShowNotification_WM("❌ Could not disconnect " . AudioBt_JoinNames(failed))
            else
                ShowNotification_WM("Disconnected " . AudioBt_JoinNames(dropped) . ". Failed: " . AudioBt_JoinNames(
                    failed))
        }
    } catch Error as err {
        ShowNotification_WM("❌ Disconnect all: " . err.Message)
        return
    } finally {
        g_AudioBtBusy := false
        AudioBt_BusyHide()
        if (doneMsg != "") {
            AudioBt_Cleanup()
            ShowCenteredOverlay_Utils(doneMsg, 1800, BANNER_ACCENT_SUCCESS)
        } else if (g_AudioBtActive)
            AudioBt_RefocusLv()
    }
}

AudioBt_OnIsolate(*) {
    AudioBt_DoAction("isolate")
}

; Profiles apply only while this menu is open.
; Shift+O Common: Maono PD200X in, Office out (both PCs).
; Shift+P Full PC: personal Realtek mic + speakers; work laptop integrated mic + speakers.
; Shift+H Headphones: Maono PD200X in, JBL Live 460NC headphone out.
; Automatically disconnects all Bluetooth devices first (same as Shift+A) as a standard.
; Output is isolated first so a Bluetooth speaker can connect and drop the other radio.
; Input is isolated after that, so a headset microphone does not stay default.
AudioBt_ProfileIsWork() {
    global IS_WORK_ENVIRONMENT
    return IsSet(IS_WORK_ENVIRONMENT) && IS_WORK_ENVIRONMENT
}

AudioBt_ProfileDefs() {
    work := AudioBt_ProfileIsWork()
    pd200x := { kind: "In", needles: ["PD200X"], prefer: ["Podcast"] }
    avoidBtJunk := ["Hands-Free", "Handsfree", "Headset", "AUX"]
    if (work) {
        pcIn := { kind: "In", computer: true, integrated: true,
            needles: ["Microphone Array", "Smart Sound", "Internal Microphone"],
            prefer: ["Microphone Array", "Smart Sound"],
            avoid: ["PD200X", "JBL", "Webcam", "C270", "Stereo Mix", "Mixagem", "External", "Externo",
                "Hands-Free", "Handsfree", "Headset", "Maono"] }
        pcOut := { kind: "Out", computer: true, integrated: true,
            needles: ["Speakers", "Alto-falante"],
            prefer: ["Realtek", "Speakers"],
            avoid: ["Headphones", "Fones", "Headset", "JBL", "Office", "PD200X", "NVIDIA", "Display Audio",
                "Hands-Free", "Handsfree", "AUX"] }
    } else {
        pcIn := { kind: "In", integrated: true,
            ids: ["{0.0.1.00000000}.{9236f67f-79b6-4c55-a573-df6e0f8399c3}"],
            needles: ["Grupo de microfones"],
            prefer: ["Grupo de microfones", "Realtek"],
            avoid: ["Externo", "External", "Mixagem", "Stereo Mix", "PD200X", "JBL", "Webcam", "C270",
                "Maono", "Headset", "Hands-Free", "Handsfree"] }
        pcOut := { kind: "Out", integrated: true,
            ids: ["{0.0.0.00000000}.{d2cda8f3-6330-4d0b-b560-d788366b7240}"],
            needles: ["Alto-falante"],
            prefer: ["Alto-falantes", "Realtek"],
            avoid: ["Fones", "Headphones", "Headset", "PD200X", "JBL", "Office", "NVIDIA", "Display Audio",
                "Hands-Free", "Handsfree", "AUX"] }
    }
    return [{ key: "+o", label: "Common", input: pd200x,
        output: { kind: "Out", needles: ["Office"], prefer: ["Headphones", "Fones", "Alto-falante"],
            avoid: avoidBtJunk, fallbackBt: ["Office"] } }, { key: "+p", label: "Full PC", input: pcIn, output: pcOut }, { key: "+h",
                label: "Headphones", input: pd200x,
                output: { kind: "Out", needles: ["JBL"],
                    prefer: ["Fones de ouvido", "Headphones", "LIVE460", "LIVE 460"],
                    avoid: avoidBtJunk, fallbackBt: ["JBL LIVE460NC", "JBL LIVE 460", "JBL"] } }
    ]
}

AudioBt_ProfileByKey(profileKey) {
    want := StrLower(Trim(profileKey))
    for prof in AudioBt_ProfileDefs() {
        if (StrLower(prof.key) = want)
            return prof
    }
    return ""
}

AudioBt_ProfileListHas(text, list) {
    if (!IsObject(list))
        return false
    for needle in list {
        if (needle != "" && InStr(text, needle))
            return true
    }
    return false
}

AudioBt_ProfileIdHit(row, spec) {
    if (!spec.HasProp("ids"))
        return false
    id := StrLower(Trim(row.id))
    for want in spec.ids {
        if (id = StrLower(Trim(want)))
            return true
    }
    return false
}

AudioBt_ProfileIsComputer(row) {
    return AudioBt_EmojiGet(row.id, row.kind) = "💻"
}

; Personal Realtek endpoints and the work laptop's built-in mic/speakers.
; Headphone, headset, and external-jack names are rejected by the profile avoid list.
AudioBt_NameLooksIntegrated(row) {
    name := row.name
    if (row.kind = "In") {
        hasMic := InStr(name, "Microfone") || InStr(name, "Microphone")
        hasChip := InStr(name, "Realtek") || InStr(name, "Smart Sound") || InStr(name, "Microphone Array")
        || InStr(name, "Intel")
        return hasMic && hasChip
    }
    if (row.kind = "Out") {
        hasSpk := InStr(name, "Alto-falante") || InStr(name, "Speaker")
        hasChip := InStr(name, "Realtek") || InStr(name, "Smart Sound") || InStr(name, "Intel")
        return hasSpk && hasChip
    }
    return false
}

AudioBt_ProfileRowIsDead(row) {
    for dead in ["Disabled", "Unplugged", "Disconnected", "Not present"] {
        if InStr(row.state, dead)
            return true
    }
    return false
}

AudioBt_ProfileRowScore(row, spec) {
    if (!IsObject(row) || row.kind != spec.kind)
        return "no"
    if AudioBt_ProfileListHas(row.name, spec.HasProp("avoid") ? spec.avoid : [])
        return "no"
    idHit := AudioBt_ProfileIdHit(row, spec)
    needleHit := AudioBt_ProfileListHas(row.name, spec.HasProp("needles") ? spec.needles : [])
    computerHit := spec.HasProp("computer") && spec.computer && AudioBt_ProfileIsComputer(row)
    integratedHit := spec.HasProp("integrated") && spec.integrated && AudioBt_NameLooksIntegrated(row)
    if !(idHit || needleHit || computerHit || integratedHit)
        return "no"
    score := 0
    if (idHit)
        score += 40
    if (computerHit)
        score += 24
    if (needleHit)
        score += 12
    if (integratedHit)
        score += 8
    if AudioBt_ProfileRowIsDead(row)
        score -= 30
    else
        score += 20
    if (row.isDefault)
        score += 8
    if InStr(row.state, "Isolated")
        score += 4
    if (spec.HasProp("prefer")) {
        for needle in spec.prefer {
            if (needle != "" && InStr(row.name, needle))
                score += 6
        }
    }
    if !AudioBt_IsIgnored(row.id, row.kind)
        score += 2
    return score
}

AudioBt_ResolveBtByNames(names) {
    global g_AudioBtAllRows
    best := ""
    bestScore := -100000
    for row in g_AudioBtAllRows {
        if (row.kind != "BT")
            continue
        hit := 0
        for needle in names {
            if (needle != "" && InStr(row.name, needle) && StrLen(needle) > hit)
                hit := StrLen(needle)
        }
        if (hit = 0)
            continue
        score := hit
        if AudioBt_ProfileRowIsDead(row)
            score -= 30
        else
            score += 20
        if InStr(row.state, "Connected") && !InStr(row.state, "Disconnected")
            score += 5
        if (score > bestScore) {
            best := row
            bestScore := score
        }
    }
    return best
}

AudioBt_ResolveProfileTarget(spec) {
    global g_AudioBtAllRows
    best := ""
    bestScore := -100000
    for row in g_AudioBtAllRows {
        score := AudioBt_ProfileRowScore(row, spec)
        if (score = "no")
            continue
        if (score > bestScore) {
            best := row
            bestScore := score
        }
    }
    if IsObject(best)
        return best
    if (spec.HasProp("fallbackBt"))
        return AudioBt_ResolveBtByNames(spec.fallbackBt)
    return ""
}

AudioBt_ProfileTargetLabel(spec) {
    parts := []
    if (spec.HasProp("needles")) {
        for needle in spec.needles
            parts.Push(needle)
    }
    if (parts.Length = 0 && spec.HasProp("fallbackBt")) {
        for needle in spec.fallbackBt
            parts.Push(needle)
    }
    text := ""
    for part in parts {
        if (A_Index > 3)
            break
        text .= (text = "" ? "" : " / ") . part
    }
    if (spec.HasProp("computer") && spec.computer)
        text .= (text = "" ? "built-in" : " / built-in")
    if (text = "")
        return spec.kind
    return text
}

AudioBt_ProfileFailText(result) {
    msg := AudioBt_StripResult(IsObject(result) ? result.text : "")
    if (msg = "")
        return "failed"
    return msg
}

AudioBt_ProfileRefreshUi() {
    global g_AudioBtMode
    if (g_AudioBtMode = "In" || g_AudioBtMode = "Out" || g_AudioBtMode = "BT")
        AudioBt_Refresh("", false)
    else if (g_AudioBtMode = "root")
        AudioBt_UpdateRootStatus(false)
}

AudioBt_IsolateResolved(row) {
    result := AudioBt_Run("isolate", row.id)
    if (!result.ok && AudioBt_ShouldSettingsFallback("isolate", row, result)) {
        AudioBt_BusyShow("⏳ Trying Settings connect " . AudioBt_SettingsDeviceName(row) . "…")
        result := AudioBt_TrySettingsFallback("isolate", row, result)
    }
    return result
}

AudioBt_IsolateProfileSide(spec, &row) {
    result := AudioBt_IsolateResolved(row)
    if (IsObject(result) && result.ok)
        return result
    if (row.kind = "BT" || !spec.HasProp("fallbackBt"))
        return result
    bt := AudioBt_ResolveBtByNames(spec.fallbackBt)
    if (!IsObject(bt) || bt.id = row.id)
        return result
    row := bt
    AudioBt_BusyShow("⏳ Connecting " . bt.name . "…")
    return AudioBt_IsolateResolved(bt)
}

global g_AudioBtProfileRunning := false

AudioBt_ProfileFailAndReopen(profLabel, errMsg) {
    try StandardLoadingBar_Hide(0)
    catch {
    }
    try AudioBt_Show()
    catch {
    }
    try ShowCenteredOverlay_Utils("❌ " . profLabel . ": " . errMsg, 3000, BANNER_ACCENT_ERROR)
    catch {
    }
}

AudioBt_OnProfile(profileKey, *) {
    global g_AudioBtActive, g_AudioBtBusy, g_AudioBtProfileRunning
    if (!g_AudioBtActive || g_AudioBtBusy || g_AudioBtProfileRunning)
        return
    prof := AudioBt_ProfileByKey(profileKey)
    if (!IsObject(prof))
        return
    g_AudioBtProfileRunning := true
    ; Close the modal immediately so the user can continue working while Bluetooth/audio switches in parallel.
    AudioBt_Cleanup()
    SetTimer((*) => AudioBt_RunProfileParallel(prof), -1)
}

AudioBt_RunProfileParallel(prof) {
    global g_AudioBtProfileRunning
    outRow := ""
    inRow := ""
    outResult := ""
    inResult := ""
    errMsg := ""
    try {
        StandardLoadingBar_Show("⏳ " . prof.label . "…", BANNER_ACCENT_INTERMEDIATE, { passive: true,
            noActivate: true, centerOnHwnd: 0, textWidth: 500, fontSize: 17 })
        btDropped := []
        btFailed := []
        AudioBt_DisconnectAllBluetooth(&btDropped, &btFailed)
        if (!AudioBt_FetchAll(false)) {
            errMsg := "could not list audio devices"
            return
        }
        outRow := AudioBt_ResolveProfileTarget(prof.output)
        inRow := AudioBt_ResolveProfileTarget(prof.input)
        if (!IsObject(outRow) || !IsObject(inRow)) {
            missing := ""
            if (!IsObject(outRow))
                missing .= "output " . AudioBt_ProfileTargetLabel(prof.output)
            if (!IsObject(inRow))
                missing .= (missing = "" ? "" : " and ") . "input " . AudioBt_ProfileTargetLabel(prof.input)
            errMsg := "no " . missing
            return
        }
        StandardLoadingBar_Update("⏳ Isolating output " . outRow.name . "…")
        outResult := AudioBt_IsolateProfileSide(prof.output, &outRow)
        if (!IsObject(outResult) || !outResult.ok) {
            errMsg := "output: " . AudioBt_ProfileFailText(outResult)
            return
        }
        if (!AudioBt_FetchAll(false)) {
            errMsg := "output switched, then the device list failed"
            return
        }
        freshOut := AudioBt_ResolveProfileTarget(prof.output)
        if (IsObject(freshOut))
            outRow := freshOut
        inRow := AudioBt_ResolveProfileTarget(prof.input)
        if (!IsObject(inRow)) {
            errMsg := "output switched, input " . AudioBt_ProfileTargetLabel(prof.input) . " was not found"
            return
        }
        StandardLoadingBar_Update("⏳ Isolating input " . inRow.name . "…")
        inResult := AudioBt_IsolateProfileSide(prof.input, &inRow)
        if (!IsObject(inResult) || !inResult.ok) {
            errMsg := "input: " . AudioBt_ProfileFailText(inResult)
            return
        }
    } catch Error as err {
        errMsg := err.Message
    } finally {
        g_AudioBtProfileRunning := false
        try StandardLoadingBar_Hide(0)
        catch {
        }
    }
    if (errMsg != "") {
        AudioBt_ProfileFailAndReopen(prof.label, errMsg)
        return
    }
    if (IsObject(outResult) && outResult.ok && IsObject(inResult) && inResult.ok) {
        ShowCenteredOverlay_Utils("✅ " . prof.label . ": " . inRow.name . " + " . outRow.name, 1800,
            BANNER_ACCENT_SUCCESS)
    }
}

AudioBt_OnRefresh(*) {
    global g_AudioBtBusy, g_AudioBtActive, g_AudioBtMode, g_AudioBtAllRows
    if (!g_AudioBtActive || g_AudioBtBusy || g_AudioBtMode = "root" || g_AudioBtMode = "help" || g_AudioBtMode =
        "ignore")
        return
    row := AudioBt_SelectedRow()
    keep := IsObject(row) ? row.name : ""
    g_AudioBtBusy := true
    g_AudioBtAllRows := []
    AudioBt_BusyShow("⏳ Refreshing devices…")
    try {
        AudioBt_Refresh(keep)
    } finally {
        g_AudioBtBusy := false
        AudioBt_BusyHide()
        AudioBt_RefocusLv()
    }
}

AudioBt_OnListActivate(*) {
    global g_AudioBtMode
    if (g_AudioBtMode = "root")
        AudioBt_OnRootActivate()
    else if (g_AudioBtMode = "ignore")
        AudioBt_OnUnignore()
    else if (g_AudioBtMode != "help")
        AudioBt_OnDefault()
}

AudioBt_ShowRoot() {
    global g_AudioBtMode, g_AudioBtBusy, g_AudioBtRows, g_AudioBtAllRows
    g_AudioBtMode := "root"
    g_AudioBtBusy := false
    g_AudioBtRows := []
    AudioBt_CreateGui(220)
    AudioBt_PopulateRootLv()
    AudioBt_SetHint(AudioBt_HintText())
    if (g_AudioBtAllRows.Length = 0)
        SetTimer(AudioBt_LoadRootStatus, -50)
    else
        AudioBt_UpdateRootStatus(false)
    try g_AudioBtLv.Focus()
    catch {
    }
}

AudioBt_Show() {
    global g_AudioBtActive, g_AudioBtGui, g_AudioBtAllRows
    global g_OnEscapePressed, g_AudioBtOpenFile, g_AudioBtCloseCheckTimer, g_AudioBtBusy

    if (g_AudioBtActive && IsObject(g_AudioBtGui)) {
        AudioBt_Cleanup()
        Sleep 50
    }

    g_AudioBtAllRows := []
    g_AudioBtBusy := false
    g_AudioBtActive := true
    g_OnEscapePressed := AudioBt_OnEscape
    try {
        DirCreate(A_ScriptDir "\.cursor")
        FileAppend "", g_AudioBtOpenFile
    } catch {
    }
    g_AudioBtCloseCheckTimer := SetTimer(AudioBt_CheckCloseRequest, 120)
    AudioBt_IgnoreLoad()
    AudioBt_EmojiLoad()
    AudioBt_ShowRoot()
}

; Win+Alt+Shift+9 tap / double-tap / hold (400 ms = AI_QD_DOUBLE_TAP_MS / ZMK tap-dance):
;   1× = Utility_GitSyncPush configured repos (Utility Shortcuts [G], list managed in #!+W [Y]); when Scripts is included: task markdown → tasks\output & refresh mnemonics\output\entertainment.md
;   2× = Audio / Bluetooth quick selector (toggle)
;   hold 700ms+ = AI Companion Quick Download (#!+P name list first → click sequences → Desktop wait → rename → cut)
AUDIO_BT_HOLD_MS := 700
global g_AudioBt_DoubleTapArmed := false
global g_AudioBt_LastPressTick := 0
global g_AudioBt_DoubleTapTimer := 0

class AudioBt_DoubleTapTimerObj {
    static OnSingleTapTimeout() {
        global g_AudioBt_DoubleTapArmed, g_AudioBt_DoubleTapTimer
        if (!g_AudioBt_DoubleTapArmed)
            return
        g_AudioBt_DoubleTapArmed := false
        g_AudioBt_DoubleTapTimer := 0
        Utility_GitSyncPush()
    }
}

AudioBt_DisarmDoubleTap() {
    global g_AudioBt_DoubleTapArmed, g_AudioBt_DoubleTapTimer
    global g_AudioBt_LastPressTick
    g_AudioBt_DoubleTapArmed := false
    g_AudioBt_LastPressTick := 0
    if (g_AudioBt_DoubleTapTimer) {
        SetTimer(g_AudioBt_DoubleTapTimer, 0)
        g_AudioBt_DoubleTapTimer := 0
    }
}

#!+9:: {
    global g_AudioBt_DoubleTapArmed, g_AudioBt_LastPressTick, g_AudioBt_DoubleTapTimer
    global g_AudioBtActive, g_AudioBtGui

    ; Hotkey fires on key-down. Drop queued auto-repeat ghosts that run after a hold
    ; released (those start with 9 already up and would otherwise arm single-tap push).
    if !GetKeyState("9", "P")
        return

    thresholdMs := 400
    try thresholdMs := AI_QD_DOUBLE_TAP_MS
    catch {
        thresholdMs := 400
    }

    ; Detect double-tap on key-down (before KeyWait) so a slow release cannot miss the window.
    pressTime := A_TickCount
    elapsed := (g_AudioBt_LastPressTick > 0) ? (pressTime - g_AudioBt_LastPressTick) : 9999
    isSecondTap := g_AudioBt_DoubleTapArmed && elapsed >= 0 && elapsed < thresholdMs

    KeyWait "9", "T" . (AUDIO_BT_HOLD_MS / 1000)
    isHold := (A_TickCount - pressTime) >= AUDIO_BT_HOLD_MS

    if (isHold) {
        AudioBt_DisarmDoubleTap()
        AiQuickDownload_Run()
        ; Stay in this thread until physical release so a repeat cannot start mid-hold
        ; and arm single-tap after we return.
        KeyWait "9"
        return
    }

    if (isSecondTap) {
        AudioBt_DisarmDoubleTap()
        if (g_AudioBtActive && IsObject(g_AudioBtGui)) {
            AudioBt_Cleanup()
        } else {
            AudioBt_Show()
        }
        return
    }

    ; Arm after quick release: window starts now (matches #!+8 / #!+O).
    if (g_AudioBt_DoubleTapTimer) {
        SetTimer(g_AudioBt_DoubleTapTimer, 0)
        g_AudioBt_DoubleTapTimer := 0
    }
    g_AudioBt_LastPressTick := A_TickCount
    g_AudioBt_DoubleTapArmed := true
    g_AudioBt_DoubleTapTimer := ObjBindMethod(AudioBt_DoubleTapTimerObj, "OnSingleTapTimeout")
    SetTimer(g_AudioBt_DoubleTapTimer, -thresholdMs)
}

#include %A_ScriptDir%\WindowManagement\audio_bt_settings_ui.ahk