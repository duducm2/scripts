; =============================================================================
; Gemini module: gemini_delayed_submit.ahk
; GeminiDelayedSubmitMonitor and start/stop helpers
; Extracted verbatim from Gemini.ahk; loaded via #include into the
; Gemini.ahk process, which remains the entry point / source of truth.
; =============================================================================

; =============================================================================
; GeminiDelayedSubmitMonitor – background completion monitor for Ctrl+Alt+Win+L
; Reuses #!+8 completion detection; on completion shows "Copy response?" (Y copy, N no, I import, R read, F favorite).
; =============================================================================
class GeminiDelayedSubmitMonitor {
    __New() {
        this.OriginalHwnd := 0
        this.GeminiHwnd := 0
        this.TimerCallback := ""
        this.RetryCount := 0
        this.MaxRetries := 300   ; 300 * 500ms = 150s timeout (covers Gemini Pro deep thinking)
        this.ButtonEverFound := false
        this.CopyBannerGui := ""
        this.CopyTimeoutTimer := ""
        this.HasCopiedForThisResponse := false
        this.AutoCopiedClipSeq := 0
        this.CopyBannerShownForThisResponse := false
    }

    Start(originalHwnd, geminiHwnd) {
        if (!originalHwnd || !geminiHwnd)
            return
        this.OriginalHwnd := originalHwnd
        this.GeminiHwnd := geminiHwnd
        this.RetryCount := 0
        this.ButtonEverFound := false
        this.HasCopiedForThisResponse := false
        this.AutoCopiedClipSeq := 0
        this.CopyBannerShownForThisResponse := false
        GeminiBackgroundSetTimer(this, this.CheckCompletion.Bind(this), GEMINI_ASYNC_POLL_MS)
    }

    ; Stop polling; used when user chose S or N at 6s so "Copy response?" is never shown for this flow.
    Stop() {
        GeminiBackgroundStopTimer(this)
    }

    CheckCompletion() {
        state := GeminiMonitorStreamingTransition(this, this.OnStreamingCompleted.Bind(this))
        if (state = "timeout")
            return
    }

    OnStreamingCompleted() {
        autoCopied := false
        try autoCopied := this.DoCopyCore(false, false, false)
        catch
            autoCopied := false
        if (!autoCopied) {
            try {
                ScriptSoundPlay(A_ScriptDir . "\assets\sounds\gemini-completion.wav")
            } catch {
                PlayCopyCompletedChime()
            }
        }
        if (autoCopied && ImportMgmt_TryAutoImportClipboard((*) => (this.CopyBannerShownForThisResponse := true)))
            return
        this.ShowCopyDecisionBanner(autoCopied)
    }

    ShowCopyDecisionBanner(autoCopied := false) {
        if (this.CopyBannerShownForThisResponse)
            return
        this.CopyBannerShownForThisResponse := true
        this.CopyBannerGui := ""
        this.CopyTimeoutTimer := ""
        copyKeyCallbacks := Map("N", this.CancelCopy.Bind(this), "Y", this.DoCopyOnly.Bind(this), "I", this.CopyAndImport
        .Bind(this), "R", this.CopyAndReadAloud.Bind(this), "F", this.CopyAndFavorite.Bind(this))
        bannerPrompt := autoCopied ? "✅ Copy response? (copied)" : "❓ Copy response?"
        StandardLoadingBar_ShowWithKeys(bannerPrompt, copyKeyCallbacks, 5000, 0, this.DoCopyOnTimeout
            .Bind(this), BANNER_ACCENT_INTERMEDIATE, 760, 17, "", false,
            "[Y] Copy  [N] No  [I] Import  [R] Copy+Read  [F] Copy+Favorite",
            true)
    }

    ; Y key: force a fresh copy of the latest response, then close banner and restore focus.
    DoCopyOnly(*) {
        this.CleanupCopyBanner()
        this.DoCopyCore(false, false, true)
    }

    ; Shared cleanup: clear Gemini-side state only. Key/timer unregister and overlay hide are handled by Utils.
    CleanupCopyBanner() {
        this.CopyBannerGui := ""
        this.CopyTimeoutTimer := ""
    }

    ; N key: close overlay and stop (no copy/read). Explicitly close Utils overlay so cancel always takes effect.
    CancelCopy(*) {
        try StandardLoadingBar_CloseKeysOverlay()
        catch {
        }
        try StandardLoadingBar_Hide(0)
        catch {
        }
        this.CleanupCopyBanner()
    }

    DoCopyCore(readAloud := false, skipRestoreFocus := false, forceCopy := false) {
        alreadyCopiedValid := !forceCopy && this.HasCopiedForThisResponse
            && (this.AutoCopiedClipSeq > 0 && Clipboard_GetSequenceNumber() = this.AutoCopiedClipSeq)
            && StrLen(Trim(A_Clipboard)) >= 10
        if (alreadyCopiedValid) {
            if (!readAloud)
                return true
            if !WinExist("ahk_id " this.GeminiHwnd) {
                if (WinExist("ahk_id " this.OriginalHwnd))
                    WinActivate("ahk_id " this.OriginalHwnd)
                return false
            }
            if !WinActive("ahk_id " this.GeminiHwnd) {
                try WinActivate("ahk_id " this.GeminiHwnd)
                catch {
                    if (WinExist("ahk_id " this.OriginalHwnd))
                        WinActivate("ahk_id " this.OriginalHwnd)
                    return false
                }
                if !WinWaitActive("ahk_exe chrome.exe", , 0.5) {
                    if (WinExist("ahk_id " this.OriginalHwnd))
                        WinActivate("ahk_id " this.OriginalHwnd)
                    return false
                }
            }
            GeminiTriggerReadAloud(false, false, { originalHwnd: this.OriginalHwnd, geminiHwnd: this.GeminiHwnd,
                alreadyActive: true, verifyMaxRetries: GEMINI_DICTATION_READ_ALOUD_MAX_RETRIES })
            return true
        }
        GeminiState.Invalidate()
        if !WinExist("ahk_id " this.GeminiHwnd) {
            if (WinExist("ahk_id " this.OriginalHwnd))
                WinActivate("ahk_id " this.OriginalHwnd)
            return false
        }
        ; If Gemini is not active when the monitor fires, activate it now.
        if !WinActive("ahk_id " this.GeminiHwnd) {
            try {
                WinActivate("ahk_id " this.GeminiHwnd)
            } catch {
                if (WinExist("ahk_id " this.OriginalHwnd))
                    WinActivate("ahk_id " this.OriginalHwnd)
                return false
            }
            if !WinWaitActive("ahk_exe chrome.exe", , 0.5) {
                if (WinExist("ahk_id " this.OriginalHwnd))
                    WinActivate("ahk_id " this.OriginalHwnd)
                return false
            }
        }
        copyOpt := { restoreWindow: false, playChimeAndNotify: false, alreadyActive: true }
        copied := false
        if CopyLastGeminiMessageWithRetry(copyOpt, this.GeminiHwnd) {
            this.HasCopiedForThisResponse := true
            this.AutoCopiedClipSeq := Clipboard_GetSequenceNumber()
            PlayCopyCompletedChime()
            copied := true
        }
        if (readAloud) {
            GeminiTriggerReadAloud(false, false, { originalHwnd: this.OriginalHwnd, geminiHwnd: this.GeminiHwnd,
                alreadyActive: true, verifyMaxRetries: GEMINI_DICTATION_READ_ALOUD_MAX_RETRIES })
            ; Do not WinActivate(original) here: async read-aloud must keep Gemini foreground until Pause is found.
        } else if (WinActive("ahk_id " this.GeminiHwnd))
            FocusGeminiAskFieldForHwnd(this.GeminiHwnd, false)
        ; Gemini/Clipboard → Original: return transitions are immediate (no warning).
        if (!skipRestoreFocus && !readAloud && WinExist("ahk_id " this.OriginalHwnd)) {
            GeminiRestoreWindow(this.OriginalHwnd, 1000, true)
        }
        return copied
    }

    DoCopyOnTimeout(*) {
        this.CleanupCopyBanner()
        if (!this.HasCopiedForThisResponse)
            this.DoCopyCore(false)
    }

    ; R key: copy last message and read it aloud, then restore focus (same tab as delayed submit).
    CopyAndReadAloud(*) {
        this.CleanupCopyBanner()
        this.DoCopyCore(true)
    }

    ; F key: copy last response, then mark the new top clip as favorite in Clip Angel (same as MarkLastClipAsFavorite).
    CopyAndFavorite(*) {
        this.CleanupCopyBanner()
        this.DoCopyCore(false)
        clipRaw := A_Clipboard
        clip := Trim(clipRaw)
        if (clip = "" || StrLen(clip) < GEMINI_TRANSFER_MIN_CLIPBOARD_LENGTH) {
            ShowCenteredOverlay_Utils("❌ Copy failed or empty – try again", 2000, BANNER_ACCENT_ERROR)
            if (WinExist("ahk_id " this.OriginalHwnd))
                WinActivate("ahk_id " this.OriginalHwnd)
            return
        }
        MarkLastClipAsFavorite("first", true)
    }

    ; I key: copy the reply, then run the import whose FILE sections match that text.
    CopyAndImport(*) {
        this.CleanupCopyBanner()
        if (!this.DoCopyCore(false)) {
            ShowCenteredOverlay_Utils("❌ Copy failed or empty – try again", 2000, BANNER_ACCENT_ERROR)
            if (WinExist("ahk_id " this.OriginalHwnd))
                WinActivate("ahk_id " this.OriginalHwnd)
            return
        }
        try ImportMgmt_RunClassifiedClipboard()
        catch as e {
            ShowCenteredOverlay_Utils("❌ Import failed: " (e.Message ? e.Message : "unknown"), 2800,
            BANNER_ACCENT_ERROR)
        }
    }
}

; Current monitor instance so we can stop it when user chooses S or N at 6s (no copy follow-up).
global g_GeminiDelayedSubmitMonitor := ""

; Callable from Utils.ahk after successful auto-send (Ctrl+Alt+Win+L).
GeminiDelayedSubmitMonitorStart(originalHwnd, geminiHwnd) {
    global g_GeminiDelayedSubmitMonitor
    g_GeminiDelayedSubmitMonitor := GeminiDelayedSubmitMonitor()
    g_GeminiDelayedSubmitMonitor.Start(originalHwnd, geminiHwnd)
}

; Stop any running monitor so "Copy response?" does not show (e.g. after S or N at 6s dictation confirm).
GeminiDelayedSubmitMonitorStop() {
    global g_GeminiDelayedSubmitMonitor
    if (g_GeminiDelayedSubmitMonitor)
        try g_GeminiDelayedSubmitMonitor.Stop()
    g_GeminiDelayedSubmitMonitor := ""
}
