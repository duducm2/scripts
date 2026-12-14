; =============================================================================
; Utils module: ai_response_nav.ahk
; Shift+Arrows (Left/Up = previous, Right/Down = next) navigation across AI answers (Gemini Personal & Enterprise).
; Primary path: CDP bridge POST /navigate_response (exact DOM viewport scroll).
; Fallback path: UIA + ScrollIntoView / WM_MOUSEWHEEL for non-CDP Chrome/Edge.
; =============================================================================

AiCompanion_NavigateResponse(companionId, direction := 1) {
    hwnd := WinExist("A")
    if (!hwnd)
        return false

    activeTitle := ""
    try activeTitle := WinGetTitle("ahk_id " hwnd)
    catch {
        activeTitle := ""
    }
    dir := (direction < 0) ? -1 : 1

    if (AiCompanionCDP_IsHwndCdpChrome(hwnd)) {
        res := AiCompanionCDP_NavigateResponse(companionId, dir, activeTitle)
        if (res.ok) {
            if (res.boundary = "first") {
                try ShowCenteredOverlay_Utils("⬆ First answer (1/" . res.count . ")", 700, BANNER_ACCENT_INFO)
                catch {
                }
            } else if (res.boundary = "last") {
                try ShowCenteredOverlay_Utils("⬇ Last answer (" . res.count . "/" . res.count . ")", 700, BANNER_ACCENT_INFO)
                catch {
                }
            } else if (Abs(res.landedTop - res.anchorY) > 40) {
                try ShowCenteredOverlay_Utils("Answer " . (res.index + 1) . " / " . res.count, 700, BANNER_ACCENT_INFO)
                catch {
                }
            }
            return true
        }
        if (res.error = "NO_RESPONSE_FOUND") {
            try ShowCenteredOverlay_Utils("No AI answers in this chat yet", 1100, BANNER_ACCENT_INFO)
            catch {
            }
            return false
        }
    }

    return AiCompanion_NavigateResponseUiaFallback(hwnd, companionId, dir)
}

_AiRespNav_SortByTop(entries) {
    n := entries.Length
    loop n - 1 {
        i := A_Index
        j := i + 1
        while (j <= n) {
            if (entries[j].top < entries[i].top) {
                tmp := entries[i]
                entries[i] := entries[j]
                entries[j] := tmp
            }
            j++
        }
    }
    deduped := []
    lastTop := -999999
    for item in entries {
        if (deduped.Length = 0 || Abs(item.top - lastTop) >= 8) {
            deduped.Push(item)
            lastTop := item.top
        }
    }
    return deduped
}

_AiRespNav_NudgeToAnchor(hwnd, el, anchorY, vp) {
    static WM_MOUSEWHEEL := 0x020A
    rw := 0
    try rw := ControlGetHwnd("Chrome_RenderWidgetHostHWND1", "ahk_id " hwnd)
    target := rw ? rw : hwnd

    cx := Integer((vp.l + vp.r) // 2)
    cy := Integer((vp.t + vp.b) // 2)
    pt := Buffer(8, 0)
    NumPut("int", cx, pt, 0)
    NumPut("int", cy, pt, 4)
    DllCall("ScreenToClient", "ptr", target, "ptr", pt)
    lParam := (NumGet(pt, 4, "int") << 16) | (NumGet(pt, 0, "int") & 0xFFFF)

    loop 12 {
        try br := el.BoundingRectangle
        catch
            break
        diff := br.t - anchorY
        if (Abs(diff) <= 35)
            break
        ; Positive wheel delta scrolls up (moves content down); negative scrolls down (moves content up).
        notches := (diff > 0) ? -Max(1, Min(6, Round(Abs(diff) / 100))) : Max(1, Min(6, Round(Abs(diff) / 100)))
        wParam := (120 * notches) << 16
        try PostMessage(WM_MOUSEWHEEL, wParam, lParam, , "ahk_id " target)
        Sleep 25
    }
}

AiCompanion_NavigateResponseUiaFallback(hwnd, companionId, dir := 1) {
    static navState := Map()
    try {
        root := UIA.ElementFromHandle(hwnd)
        if (!IsObject(root))
            return false

        vp := ReadingMode_GetViewport(hwnd)
        if (!IsObject(vp)) {
            WinGetPos(&wx, &wy, &ww, &wh, "ahk_id " hwnd)
            vp := { l: wx, t: wy + 80, r: wx + ww, b: wy + wh, h: wh - 80 }
        }
        anchorY := vp.t + 20

        entries := []
        comp := StrLower(Trim(companionId))
        global EFF_UIA_BULK_CACHE_REQUEST
        useBulkCache := IsSet(EFF_UIA_BULK_CACHE_REQUEST) && EFF_UIA_BULK_CACHE_REQUEST
        static sBtnCacheReq := 0, sGrpCacheReq := 0

        if (comp = "enterprise" || comp = "geminienterprise") {
            buttons := 0
            if (useBulkCache) {
                if (!sBtnCacheReq)
                    sBtnCacheReq := UIA.CreateCacheRequest(["Name", "BoundingRectangle"])
                buttons := root.FindAllBuildCache(sBtnCacheReq, { Type: 50000 })
            } else {
                buttons := root.FindAll({ Type: 50000 })
            }
            if (IsObject(buttons)) {
                for btn in buttons {
                    nm := ""
                    try nm := useBulkCache ? btn.CachedName : btn.Name
                    if (!GeminiEnterprise_IsCopyResponseButton(nm))
                        continue
                    chosen := btn
                    cur := btn
                    loop 4 {
                        try cur := cur.Parent
                        catch
                            break
                        if (!IsObject(cur))
                            break
                        try {
                            br := cur.BoundingRectangle
                            if ((br.b - br.t) >= 40 && (br.r - br.l) >= 120)
                                chosen := cur
                        } catch {
                        }
                    }
                    try {
                        br := (chosen == btn && useBulkCache) ? btn.CachedBoundingRectangle : chosen.BoundingRectangle
                        if ((br.r - br.l) >= 20 && (br.b - br.t) >= 12)
                            entries.Push({ el: chosen, top: br.t })
                    } catch {
                    }
                }
            }
        } else {
            groups := 0
            if (useBulkCache) {
                if (!sGrpCacheReq)
                    sGrpCacheReq := UIA.CreateCacheRequest(["AutomationId", "BoundingRectangle"])
                groups := root.FindAllBuildCache(sGrpCacheReq, { Type: 50026 })
            } else {
                groups := root.FindAll({ Type: 50026 })
            }
            if (IsObject(groups)) {
                for grp in groups {
                    aid := ""
                    try aid := useBulkCache ? grp.CachedAutomationId : grp.AutomationId
                    if (InStr(aid, "model-response-message-content") != 1)
                        continue
                    try {
                        br := useBulkCache ? grp.CachedBoundingRectangle : grp.BoundingRectangle
                        if ((br.r - br.l) >= 40 && (br.b - br.t) >= 12)
                            entries.Push({ el: grp, top: br.t })
                    } catch {
                    }
                }
            }
        }

        items := _AiRespNav_SortByTop(entries)
        n := items.Length
        if (n = 0) {
            try ShowCenteredOverlay_Utils("No AI answers in this chat yet", 1100, BANNER_ACCENT_INFO)
            catch {
            }
            return false
        }

        targetIdx := 0
        boundary := ""
        if (navState.Has(hwnd)) {
            st := navState[hwnd]
            if (st.count = n && (A_TickCount - st.tick) <= 5000 && st.idx >= 1 && st.idx <= n) {
                rawNext := st.idx + dir
                if (rawNext < 1) {
                    targetIdx := 1
                    boundary := "first"
                } else if (rawNext > n) {
                    targetIdx := n
                    boundary := "last"
                } else {
                    targetIdx := rawNext
                }
            }
        }

        if (targetIdx = 0) {
            eps := 60
            if (dir < 0) {
                idx := n
                while (idx >= 1) {
                    if (items[idx].top < anchorY - eps) {
                        targetIdx := idx
                        break
                    }
                    idx--
                }
                if (targetIdx = 0) {
                    targetIdx := 1
                    boundary := "first"
                }
            } else {
                for idx, item in items {
                    if (item.top > anchorY + eps) {
                        targetIdx := idx
                        break
                    }
                }
                if (targetIdx = 0) {
                    targetIdx := n
                    boundary := "last"
                }
            }
        }

        targetEl := items[targetIdx].el
        try targetEl.ScrollIntoView()
        catch {
        }
        Sleep 30
        _AiRespNav_NudgeToAnchor(hwnd, targetEl, anchorY, vp)

        navState[hwnd] := { idx: targetIdx, count: n, tick: A_TickCount }
        landedTop := anchorY
        try landedTop := targetEl.BoundingRectangle.t
        catch {
        }

        if (boundary = "first") {
            try ShowCenteredOverlay_Utils("⬆ First answer (1/" . n . ")", 700, BANNER_ACCENT_INFO)
            catch {
            }
        } else if (boundary = "last") {
            try ShowCenteredOverlay_Utils("⬇ Last answer (" . n . "/" . n . ")", 700, BANNER_ACCENT_INFO)
            catch {
            }
        } else if (Abs(landedTop - anchorY) > 40) {
            try ShowCenteredOverlay_Utils("Answer " . targetIdx . " / " . n, 700, BANNER_ACCENT_INFO)
            catch {
            }
        }
        return true
    } catch {
        return false
    }
}
