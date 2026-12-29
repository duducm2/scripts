; =============================================================================
; Utils module: ai_response_nav.ahk
; Shift+Arrows (Left/Up = previous, Right/Down = next) navigation across AI answers (Gemini Personal & Enterprise, plus Shift+Left/Right in Antigravity IDE).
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

; =============================================================================
; Antigravity IDE Agent conversation navigation (Shift+Left / Shift+Right)
; Uses UIA "Conversation Log" container + sr-only "Agent said"/"Agent working" anchors
; and exact UIA ScrollPattern positioning (with ScrollIntoView + WM_MOUSEWHEEL fallback).
; =============================================================================

; True when keyboard focus is on any element inside the Antigravity Agent sidebar or AI tab webview.
Antigravity_IsAgentPaneFocused() {
    try {
        fe := UIA.GetFocusedElement()
        if (!IsObject(fe))
            return false
        cur := fe
        loop 60 {
            if (!IsObject(cur))
                break
            ct := 0
            cls := ""
            try ct := cur.ControlType
            catch
                ct := 0
            try cls := cur.ClassName
            catch
                cls := ""

            ; Fast positive hits inside the Antigravity React app
            if (ct = 50026 && (InStr(cls, "theme-standalone") || InStr(cls, "agy-sheet") || InStr(cls, "surface-composer-card")))
                return true

            if (ct = 50030) {
                aid := "", nm := "", val := ""
                try aid := cur.AutomationId
                catch
                    aid := ""
                try nm := cur.Name
                catch
                    nm := ""
                if (aid = "jetski-frame" || (aid = "active-frame" && StrLower(Trim(nm)) = "agent"))
                    return true
                try val := cur.Value
                catch
                    val := ""
                if (InStr(val, "hostVariant=antigravity", false) || InStr(val, "extensionView=true", false))
                    return true
                if ((InStr(val, "http://127.0.0.1:") = 1 || InStr(val, "http://localhost:") = 1) && InStr(nm, "Antigravity"))
                    return true
                ; Outer VS Code workbench Document — stop walking immediately
                if (InStr(val, "vscode-file://", false) = 1)
                    return false
            }

            ; Early exit at workbench pane or top-level window (never walk into OS/Electron chrome)
            if (ct = 50033 && InStr(cls, "monaco-workbench"))
                return false
            if (ct = 50032)
                return false

            try cur := cur.Parent
            catch
                break
        }
    } catch {
    }
    return false
}

_Antigravity_FindConversationContainer(root) {
    if (!IsObject(root))
        return 0

    ; Fast primary path: [Text] Name="Conversation Log" -> walk up RawView parents to the overflow-y-auto scroller
    logEl := 0
    try logEl := root.FindFirst({ Type: 50020, Name: "Conversation Log" })
    catch
        logEl := 0
    if (IsObject(logEl)) {
        cur := logEl
        firstScrollable := 0
        loop 8 {
            try cur := cur.Parent
            catch
                break
            if (!IsObject(cur))
                break
            cls := ""
            try cls := cur.ClassName
            catch
                cls := ""
            if (InStr(cls, "overflow-y-auto") && (InStr(cls, "scrollbar-hide") || InStr(cls, "md-table-bleed")))
                return cur
            if (!IsObject(firstScrollable)) {
                try {
                    if (cur.GetPropertyValue(UIA.Property.IsScrollPatternAvailable) && cur.ScrollPattern.VerticallyScrollable)
                        firstScrollable := cur
                } catch {
                }
            }
        }
        if (IsObject(firstScrollable))
            return firstScrollable
    }

    ; Fallback 1: Antigravity webview Document -> overflow-y-auto scrollbar container
    agDoc := 0
    try {
        docs := root.FindAll({ Type: 50030 })
        if (IsObject(docs)) {
            for d in docs {
                nm := "", aid := ""
                try nm := d.Name
                try aid := d.AutomationId
                if (InStr(nm, "Antigravity") || aid = "active-frame")
                    agDoc := d
            }
        }
    } catch {
        agDoc := 0
    }
    if (IsObject(agDoc)) {
        try {
            groups := agDoc.FindAll({ Type: 50026 })
            if (IsObject(groups)) {
                for g in groups {
                    cls := ""
                    try cls := g.ClassName
                    if (InStr(cls, "overflow-y-auto") && (InStr(cls, "scrollbar-hide") || InStr(cls, "md-table-bleed")))
                        return g
                }
            }
        } catch {
        }
    }

    ; Fallback 2: Message history / Agent Conversation container
    for nm in ["Message history", "Agent Conversation"] {
        el := 0
        try el := root.FindFirst({ Name: nm, matchmode: "Substring" })
        catch
            el := 0
        if (IsObject(el))
            return el
    }
    return 0
}

_Antigravity_IsValidRect(br) {
    if (!IsObject(br))
        return false
    if (br.r < br.l || br.b < br.t)
        return false
    if (br.l = 0 && br.t = 0 && br.r = 0 && br.b = 0)
        return false
    return true
}

_Antigravity_CollectMarkerAnchors(convContainer, scope, useBulkCache, cacheReq) {
    srOnlyEntries := []
    plainEntries := []
    texts := 0
    try {
        if (useBulkCache && IsObject(cacheReq))
            texts := convContainer.FindAllBuildCache(cacheReq, { Type: 50020 }, scope)
        else
            texts := convContainer.FindAll({ Type: 50020 }, scope)
    } catch {
        texts := 0
    }
    if (!IsObject(texts))
        return []
    for el in texts {
        nm := "", cls := "", br := 0
        try nm := useBulkCache ? el.CachedName : el.Name
        catch
            continue
        low := StrLower(Trim(nm))
        if (low != "agent said" && low != "agent working")
            continue
        try cls := useBulkCache ? el.CachedClassName : el.ClassName
        catch
            cls := ""
        try br := useBulkCache ? el.CachedBoundingRectangle : el.BoundingRectangle
        catch
            continue
        ; Do NOT filter out small widths/heights: sr-only markers are ~2px x 2px at response top Y.
        if (!_Antigravity_IsValidRect(br))
            continue
        entry := { el: el, top: br.t }
        if (InStr(cls, "sr-only"))
            srOnlyEntries.Push(entry)
        else
            plainEntries.Push(entry)
    }
    return srOnlyEntries.Length ? srOnlyEntries : plainEntries
}

_Antigravity_CollectAnswerAnchors(convContainer) {
    global EFF_UIA_BULK_CACHE_REQUEST
    useBulkCache := IsSet(EFF_UIA_BULK_CACHE_REQUEST) && EFF_UIA_BULK_CACHE_REQUEST
    static sAgTxtCacheReq := 0, sAgBtnCacheReq := 0

    if (useBulkCache && !IsObject(sAgTxtCacheReq))
        sAgTxtCacheReq := UIA.CreateCacheRequest(["Name", "ClassName", "BoundingRectangle"])

    ; Primary: direct children of Conversation Log container
    entries := _Antigravity_CollectMarkerAnchors(convContainer, UIA.TreeScope.Children, useBulkCache, sAgTxtCacheReq)

    ; Fallback 1: descendants strictly inside Conversation Log container
    if (entries.Length = 0)
        entries := _Antigravity_CollectMarkerAnchors(convContainer, UIA.TreeScope.Descendants, useBulkCache, sAgTxtCacheReq)

    ; Fallback 2: "Good response" buttons inside Conversation Log container
    if (entries.Length = 0) {
        if (useBulkCache && !IsObject(sAgBtnCacheReq))
            sAgBtnCacheReq := UIA.CreateCacheRequest(["Name", "BoundingRectangle"])
        btns := 0
        try {
            if (useBulkCache && IsObject(sAgBtnCacheReq))
                btns := convContainer.FindAllBuildCache(sAgBtnCacheReq, { Type: 50000, Name: "Good response" }, UIA.TreeScope.Descendants)
            else
                btns := convContainer.FindAll({ Type: 50000, Name: "Good response" }, UIA.TreeScope.Descendants)
        } catch {
            btns := 0
        }
        if (IsObject(btns)) {
            for btn in btns {
                br := 0
                try br := useBulkCache ? btn.CachedBoundingRectangle : btn.BoundingRectangle
                catch
                    continue
                if (!_Antigravity_IsValidRect(br))
                    continue
                entries.Push({ el: btn, top: br.t })
            }
        }
    }

    return _AiRespNav_SortByTop(entries)
}

_Antigravity_GetScrollPatternMetrics(convContainer, &sp, &vPct, &vViewSize) {
    sp := 0
    vPct := -1
    vViewSize := 0
    try {
        if (!convContainer.GetPropertyValue(UIA.Property.IsScrollPatternAvailable))
            return false
        sp := convContainer.ScrollPattern
        if (!IsObject(sp) || !sp.VerticallyScrollable)
            return false
        vPct := sp.VerticalScrollPercent
        vViewSize := sp.VerticalViewSize
        if (vViewSize <= 0 || vViewSize >= 99.9) {
            vPct := -1
            return false
        }
        return true
    } catch {
        sp := 0
        vPct := -1
        vViewSize := 0
        return false
    }
}

_Antigravity_ScrollTargetToAnchor(hwnd, convContainer, targetEl, anchorY, vp) {
    sp := 0
    curPct := -1
    vViewSize := 0
    if (_Antigravity_GetScrollPatternMetrics(convContainer, &sp, &curPct, &vViewSize)) {
        try {
            loop 5 {
                liveView := sp.VerticalViewSize
                if (liveView <= 0 || liveView >= 99.9)
                    break
                maxScrollPx := vp.h * (100.0 - liveView) / liveView
                if (maxScrollPx <= 1)
                    break
                curTop := targetEl.BoundingRectangle.t
                livePct := Max(0.0, Min(100.0, sp.VerticalScrollPercent))
                deltaPx := curTop - anchorY
                if (Abs(deltaPx) <= 12)
                    break
                newPct := Max(0.0, Min(100.0, livePct + (deltaPx / maxScrollPx) * 100.0))
                if (Abs(newPct - livePct) < 0.05)
                    break
                ; Descolada UIA-v2 SetScrollPercent(verticalPercent, horizontalPercent) takes VERTICAL first.
                sp.SetScrollPercent(newPct)
                Sleep 30
            }
            return true
        } catch {
        }
    }

    ; Fallback: ScrollIntoView + WM_MOUSEWHEEL using SCREEN coordinates in lParam
    static WM_MOUSEWHEEL := 0x020A
    try targetEl.ScrollIntoView()
    catch {
    }
    Sleep 30

    rw := 0
    try rw := ControlGetHwnd("Chrome_RenderWidgetHostHWND1", "ahk_id " hwnd)
    target := rw ? rw : hwnd

    cx := Integer((vp.l + vp.r) // 2)
    cy := Integer((vp.t + vp.b) // 2)
    lParam := ((cy & 0xFFFF) << 16) | (cx & 0xFFFF)

    loop 12 {
        try br := targetEl.BoundingRectangle
        catch
            break
        diff := br.t - anchorY
        if (Abs(diff) <= 35)
            break
        notches := (diff > 0) ? -Max(1, Min(6, Round(Abs(diff) / 100))) : Max(1, Min(6, Round(Abs(diff) / 100)))
        wParam := (120 * notches) << 16
        try PostMessage(WM_MOUSEWHEEL, wParam, lParam, , "ahk_id " target)
        Sleep 25
    }
    return true
}

Antigravity_NavigateResponse(direction := 1) {
    static navState := Map()
    hwnd := WinExist("A")
    if (!hwnd)
        return false
    dir := (direction < 0) ? -1 : 1

    try {
        root := UIA.ElementFromHandle(hwnd)
        convContainer := _Antigravity_FindConversationContainer(root)
        if (!IsObject(convContainer)) {
            try ShowCenteredOverlay_Utils("No Agent conversation open", 1100, BANNER_ACCENT_INFO)
            catch {
            }
            return false
        }

        cbr := 0
        try cbr := convContainer.BoundingRectangle
        catch
            cbr := 0
        if (!_Antigravity_IsValidRect(cbr)) {
            try ShowCenteredOverlay_Utils("No Agent conversation open", 1100, BANNER_ACCENT_INFO)
            catch {
            }
            return false
        }
        vp := { l: cbr.l, t: cbr.t, r: cbr.r, b: cbr.b, h: cbr.b - cbr.t }
        if (vp.h <= 40 || (vp.r - vp.l) <= 40) {
            try ShowCenteredOverlay_Utils("No Agent conversation open", 1100, BANNER_ACCENT_INFO)
            catch {
            }
            return false
        }
        anchorY := vp.t + 16

        items := _Antigravity_CollectAnswerAnchors(convContainer)
        n := items.Length
        if (n = 0) {
            try ShowCenteredOverlay_Utils("No AI answers in this chat yet", 1100, BANNER_ACCENT_INFO)
            catch {
            }
            return false
        }

        sp := 0
        curPct := -1
        vViewSize := 0
        _Antigravity_GetScrollPatternMetrics(convContainer, &sp, &curPct, &vViewSize)

        targetIdx := 0
        boundary := ""
        if (navState.Has(hwnd)) {
            st := navState[hwnd]
            scrollStable := true
            if (curPct >= 0 && st.vPct >= 0 && Abs(curPct - st.vPct) > 2.5)
                scrollStable := false
            if (scrollStable && st.count = n && (A_TickCount - st.tick) <= 5000 && st.idx >= 1 && st.idx <= n) {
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
        _Antigravity_ScrollTargetToAnchor(hwnd, convContainer, targetEl, anchorY, vp)

        landedTop := anchorY
        try landedTop := targetEl.BoundingRectangle.t
        catch {
        }
        finalPct := -1
        _Antigravity_GetScrollPatternMetrics(convContainer, &sp, &finalPct, &vViewSize)
        navState[hwnd] := { idx: targetIdx, count: n, tick: A_TickCount, vPct: finalPct }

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
