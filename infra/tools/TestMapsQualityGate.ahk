; =============================================================================
; TestMapsQualityGate.ahk — Synthetic GDI+ quality gate tests for Google Maps
; Tests Maps_GdipSampleCode (0=pass, 2=blank/black, 6=black stripe, 7=blurry).
; =============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Force
#Warn All, Off

global g_GateOut := A_Temp "\ahk_gate_res.txt"
try FileDelete(g_GateOut)
OnError((e, mode) => (FileAppend("ERR: " e.Message " (line " e.Line ")`n", g_GateOut), ExitApp(2), 1))

; Minimal stubs for helpers referenced in other functions of hotif_google_maps.ahk
SafeWinGetTitle(*) => ""
UiElements_TrySaved(*) => 0
UIA_Browser(*) => 0
StandardLoadingBar_Show(*) => ""
StandardLoadingBar_Update(*) => ""
StandardLoadingBar_Hide(*) => ""
Palace_ResolveDesktopDir(*) => A_Desktop
Palace_DesktopNextQuickImagePath(*) => A_Desktop "\PALACE_QUICK_IMAGE.png"
EnvGet_IsWork(*) => false
if !IsSet(UIA)
    global UIA := { Property: { IsInvokePatternAvailable: 30031 } }
if !IsSet(BANNER_ACCENT_INTERMEDIATE)
    global BANNER_ACCENT_INTERMEDIATE := 0x0078D4
if !IsSet(BANNER_ACCENT_SUCCESS)
    global BANNER_ACCENT_SUCCESS := 0x107C10
if !IsSet(BANNER_ACCENT_ERROR)
    global BANNER_ACCENT_ERROR := 0xD13438

CreateTestBitmap(w, h, mode) {
    if !Maps_GdipStartup()
        throw Error("GdiplusStartup failed")
    pBitmap := 0
    status := DllCall("gdiplus\GdipCreateBitmapFromScan0", "int", w, "int", h, "int", 0, "int", 0x26200A, "ptr", 0,
        "ptr*", &pBitmap)
    if (status != 0 || !pBitmap)
        throw Error("GdipCreateBitmapFromScan0 failed: " status)

    rect := Buffer(16, 0)
    NumPut("int", w, rect, 8)
    NumPut("int", h, rect, 12)
    bd := Buffer(48, 0)
    status := DllCall("gdiplus\GdipBitmapLockBits", "ptr", pBitmap, "ptr", rect, "uint", 2, "int", 0x26200A, "ptr", bd)
    if (status != 0) {
        DllCall("gdiplus\GdipDisposeImage", "ptr", pBitmap)
        throw Error("LockBits write failed: " status)
    }
    stride := NumGet(bd, 8, "int")
    scan0 := NumGet(bd, 16, "ptr")
    stripeW := Floor(w * 0.15)
    y := 0
    while (y < h) {
        rowPtr := scan0 + (y * stride)
        yb := y // 8
        x := 0
        while (x < w) {
            if (mode = "black") {
                argb := 0xFF040404
            } else if (mode = "stripe" && x < stripeW) {
                argb := 0xFF020202
            } else if (mode = "blur") {
                rr := Integer(Round(128 + 100 * Sin(x / 40.0)))
                gg := Integer(Round(128 + 90 * Cos(y / 35.0)))
                bb := Integer(Round(128 + 80 * Sin((x + y) / 50.0)))
                argb := (255 << 24) | (rr << 16) | (gg << 8) | bb
            } else {
                argb := (((x // 8) + yb) & 1) ? 0xFFD7DCE1 : 0xFF2D3C55
            }
            NumPut("uint", argb, rowPtr, x * 4)
            x++
        }
        y++
    }
    DllCall("gdiplus\GdipBitmapUnlockBits", "ptr", pBitmap, "ptr", bd)
    return pBitmap
}

RunGateCase(name, pBitmap, w, h, expectedCode) {
    global g_GateOut
    err := ""
    metrics := Map()
    code := Maps_GdipSampleCode(pBitmap, w, h, &err, &metrics)
    DllCall("gdiplus\GdipDisposeImage", "ptr", pBitmap)
    if (code != expectedCode) {
        metricStr := ""
        for k, v in metrics
            metricStr .= k "=" v " "
        FileAppend("FAIL " name ": expected=" expectedCode " got=" code " err='" err "' " metricStr "`n", g_GateOut)
        return false
    }
    FileAppend("PASS " name ": code=" code "`n", g_GateOut)
    return true
}

w := 200
h := 150
allOk := true

; 1. Sharp scene (high-contrast crisp edges + detail) -> 0
allOk &= RunGateCase("sharp_scene", CreateTestBitmap(w, h, "sharp"), w, h, 0)

; 2. Blank / black image -> 2
allOk &= RunGateCase("blank_black", CreateTestBitmap(w, h, "black"), w, h, 2)

; 3. Sharp scene with 15% solid-black stripe on the left -> 6
allOk &= RunGateCase("left_black_stripe", CreateTestBitmap(w, h, "stripe"), w, h, 6)

; 4. Heavily blurred / upscaled gradient (large macro contrast, near-zero 1-px step) -> 7
allOk &= RunGateCase("blurry_low_res", CreateTestBitmap(w, h, "blur"), w, h, 7)

ExitApp(allOk ? 0 : 1)

#Include ..\..\Shift keys\hotif_google_maps.ahk
