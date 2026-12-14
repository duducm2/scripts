; =============================================================================
; Shift keys module: mobills_hotkeys_fallback.ahk
; Mobills URL-scoped month nav hotkeys
; Extracted verbatim from Shift keys.ahk; loaded via #include into the
; Shift keys.ahk process, which remains the entry point / source of truth.
; =============================================================================

; =============================================================================
; Mobills hotkeys fallback for mobile/device mode
; - Some Chrome "mobile device" views do not keep "Mobills" in the window title,
;   which prevents the WinActive("Mobills") context from matching.
; - This fallback scopes K/L (+Shift variants) to the Mobills Transactions URL only.
; =============================================================================
global g_MobillsUrlCacheTick := 0
global g_MobillsUrlCacheUrl := ""
global g_MobillsUrlCacheHwnd := 0

Mobills_GetActiveBrowserUrl(cacheMs := 250) {
    global g_MobillsUrlCacheTick, g_MobillsUrlCacheUrl, g_MobillsUrlCacheHwnd
    hwnd := WinExist("A")
    now := A_TickCount

    if (hwnd && g_MobillsUrlCacheHwnd = hwnd && g_MobillsUrlCacheTick && (now - g_MobillsUrlCacheTick) < cacheMs)
        return g_MobillsUrlCacheUrl

    g_MobillsUrlCacheTick := now
    g_MobillsUrlCacheHwnd := hwnd
    g_MobillsUrlCacheUrl := ""

    try {
        if !(WinActive("ahk_exe chrome.exe") || WinActive("ahk_exe msedge.exe"))
            return ""
        uia := UIA_Browser("ahk_id " hwnd)
        if uia {
            try g_MobillsUrlCacheUrl := StrLower(uia.GetCurrentURL())
        }
    } catch {
        g_MobillsUrlCacheUrl := ""
    }

    return g_MobillsUrlCacheUrl
}

Mobills_IsTransactionsUrlActive(cacheMs := 250) {
    url := Mobills_GetActiveBrowserUrl(cacheMs)
    return InStr(url, "web.mobills.com.br") && InStr(url, "/transactions")
}

; FAB / description / sidebar keys: focused Mobills tab only.
; Title/sheet key wins so Tasks (and Gmail, Keep, …) never inherit a Mobills URL
; from another Chrome window, a stale cache, or UIA's topmost chrome.exe match.
Mobills_ShouldHandleAppKeys() {
    if !(WinActive("ahk_exe chrome.exe") || WinActive("ahk_exe msedge.exe"))
        return false
    try
        title := WinGetTitle("A")
    catch
        title := ""
    if (Chrome_IsAiCompanionTitle(title))
        return false
    if (InStr(title, "Mobills", false))
        return true
    return false
}

; Previous/Next month: same site gate as app keys (never Tasks / other Chrome apps).
; Never while typing in a field (fixes bare k/l stealing keys and +k/+l from long-press).
Mobills_ShouldHandleMonthNavKeys() {
    if !(WinActive("ahk_exe chrome.exe") || WinActive("ahk_exe msedge.exe"))
        return false
    try
        title := WinGetTitle("A")
    catch
        title := ""
    if (!InStr(title, "Mobills", false))
        return false
    if Mobills_IsWebTextInputFocused()
        return false
    return true
}

global g_MobillsFocusCacheHwnd := 0
global g_MobillsFocusCacheTick := 0
global g_MobillsFocusCacheResult := false

; True when Chrome/Edge UIA focus is in a text-editable control (typing must not trigger month nav).
; Omit ControlType Document: the web root is often Document and would block K/L when the list has focus.
Mobills_IsWebTextInputFocused() {
    global EFF_MOBILLS_FOCUS_CACHE, g_MobillsFocusCacheHwnd, g_MobillsFocusCacheTick, g_MobillsFocusCacheResult
    useCache := IsSet(EFF_MOBILLS_FOCUS_CACHE) && EFF_MOBILLS_FOCUS_CACHE
    hwnd := 0
    if (useCache) {
        hwnd := WinExist("A")
        now := A_TickCount
        priorKey := ""
        try priorKey := A_PriorKey
        ; Only reuse short burst cache during uninterrupted alphanumeric typing when mouse is idle
        ; (never across Tab/Enter/Escape/mouse click, which can move focus into or out of inputs).
        if (hwnd && hwnd = g_MobillsFocusCacheHwnd && (now - g_MobillsFocusCacheTick) < 120
            && A_TimeIdleMouse >= 200 && RegExMatch(priorKey, "i)^([a-z0-9]|Space|BackSpace)$")) {
            return g_MobillsFocusCacheResult
        }
    }
    res := false
    try {
        fe := UIA.GetFocusedElement()
        if fe {
            ct := fe.GetPropertyValue(UIA.Property.ControlType)
            if (ct = UIA.Type.Edit || ct = 50004 || ct = UIA.Type.ComboBox || ct = 50003 || ct = 50023)
                res := true
        }
    } catch {
        res := false
    }
    if (useCache && hwnd) {
        g_MobillsFocusCacheHwnd := hwnd
        g_MobillsFocusCacheTick := A_TickCount
        g_MobillsFocusCacheResult := res
    }
    return res
}

#HotIf Mobills_ShouldHandleMonthNavKeys()

k:: Mobills_Navigate("Prev")
l:: Mobills_Navigate("Next")
+k:: Mobills_Navigate("Prev")
+l:: Mobills_Navigate("Next")

#HotIf