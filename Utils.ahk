#Requires AutoHotkey v2.0+
#SingleInstance Force
#include %A_ScriptDir%\env.ahk
#include %A_ScriptDir%\Utils\efficiency_flags.ahk
#include %A_ScriptDir%\lib\python_port_runtime.ahk
#include %A_ScriptDir%\Utils\process_ownership.ahk
#include %A_ScriptDir%\lib\study\StudyLinkHelpers.ahk
#include %A_ScriptDir%\Utils\git_cli.ahk
#include %A_ScriptDir%\Utils\confirm_yes_no.ahk

global g_StudyLinkSubmenuGui := ""

#include vendor\UIA-v2\Lib\UIA.ahk
#include vendor\UIA-v2\Lib\UIA_Browser.ahk
#include %A_ScriptDir%\lib\Media.ahk
#include %A_ScriptDir%\lib\SpotifyWASAPI.ahk
#include %A_ScriptDir%\infra\ipc\ClipboardFiles.ahk

; UIA ControlType constants (Button=50000). Shared with Gemini.ahk focus helpers.
global UIA_ControlType_Button := 50000

; -----------------------------------------------------------------------------
; MODULE MAP - Utils.ahk stays the runnable entry point / shared library and
; #includes each module below. For a given feature, open just its small module.
; Early BANNER_ACCENT_* and GEMINI_PROMPT_* globals stay here (must load first).
; lib\CopilotWeb.ahk #include stays inline before d2c_flow_manager module.
; See Utils/MODULARIZATION_PROGRESS.md for the full module list.
; Pack imports (Finance, Memory Palace, Tasks): docs/prompt-data-output-and-finance-packs.md
; -----------------------------------------------------------------------------

; -----------------------------------------------------------------------------
; Timing and window utilities for performance measurement and lightweight checks
; -----------------------------------------------------------------------------
; StartTimer() -> returns a timer object { start: A_TickCount }
StartTimer() {
    return { start: A_TickCount }
}

; EndTimer(timer, message := "") -> returns elapsed ms; optional message is appended to chrome_detach.log
EndTimer(timer, message := "") {
    elapsed := A_TickCount - timer.start
    if (message != "") {
        try {
            FileAppend(message . ": " . elapsed . " ms`n", A_ScriptDir . "\chrome_detach.log")
        } catch {
            ; swallow logging errors
        }
    }
    return elapsed
}

; WindowExists(windowTitle) - Checks if window exists without waiting
; Returns: True if window exists, false otherwise
WindowExists(windowTitle) {
    prev := A_TitleMatchMode
    SetTitleMatchMode(2)
    exists := !!WinExist(windowTitle)
    SetTitleMatchMode(prev)
    return exists
}

; [Utils module] Safe WinGetTitle/Class + IsPowerBIActive for #HotIf (never throw)
#include %A_ScriptDir%\Utils\safe_window.ahk

; =============================================================================
; Semantic banner accents (must be defined early)
; Some startup/update helpers call ShowCenteredOverlay_Utils / StandardLoadingBar_Show
; before the later globals block is reached.
; =============================================================================
global BANNER_ACCENT_SUCCESS := "27AE60"      ; Dark green: positive / success
global BANNER_ACCENT_ERROR := "C0392B"        ; Red: negative / error
global BANNER_ACCENT_INTERMEDIATE := "F1C40F" ; Yellow: loading, actionable, neutral
global BANNER_ACCENT_INFO := "2980B9"         ; Blue: info / alternate mode

; Possible Gemini prompt field names (EN and PT) for work/personal env. Used by FindGeminiPromptField.
global GEMINI_PROMPT_FIELD_NAMES := ["Ask Gemini", "Pergunte ao Gemini", "Enter a prompt for Gemini",
    "Enter a prompt here",
    "Digite um prompt para o Gemini", "Digite um prompt aqui", "Ask anything", "Pergunte qualquer coisa"]
global GEMINI_PROMPT_FOCUS_POLL_MS := 25
global GEMINI_PROMPT_FOCUS_TIMEOUT_MS := 300
global GEMINI_OPEN_FAST_SETTLE_MS := 0

; [Utils module] Timing helpers and FindGeminiPromptField -> Utils\helpers_timing_gemini.ahk
#include %A_ScriptDir%\Utils\helpers_timing_gemini.ahk
; [Utils module] F11 fullscreen detection and toggle -> Utils\f11_fullscreen.ahk
#include %A_ScriptDir%\Utils\f11_fullscreen.ahk
; [Utils module] Chrome detach helpers (part 1) -> Utils\chrome_detach_01.ahk
#include %A_ScriptDir%\Utils\chrome_detach_01.ahk
; [Utils module] Chrome detach context menu phases (part 2) -> Utils\chrome_detach_02.ahk
#include %A_ScriptDir%\Utils\chrome_detach_02.ahk

; [Utils module] Chrome detach tab (part 3) and detach entry -> Utils\chrome_detach_03.ahk
#include %A_ScriptDir%\Utils\chrome_detach_03.ahk

; [Utils module] Gemini mode picker mouse + UIA -> Utils\gemini_mode_picker.ahk
#include %A_ScriptDir%\Utils\gemini_mode_picker.ahk

; -----------------------------------------------------------------------------
; This script consolidates various utility hotkeys.
; -----------------------------------------------------------------------------

; [Utils module] Hotstrings core (InsertText, prompt file helpers) -> Utils\hotstrings_core.ahk
#include %A_ScriptDir%\Utils\hotstrings_core.ahk
; [Utils module] Strip prompt human reminders after --- (Shift+H Copilot/Gemini)
#include %A_ScriptDir%\Utils\prompt_strip_reminders.ahk
; [Utils module] Files and links quick-open (InitQuickOpenFiles) -> Utils\files_links.ahk
#include %A_ScriptDir%\Utils\files_links.ahk
; [Utils module] Pinned quick-open link (Macros [4] open; Shift+E set from clipboard) -> Utils\pinned_quick_link.ahk
#include %A_ScriptDir%\Utils\pinned_quick_link.ahk
; [Utils module] Macros system RegisterMacro and assignments -> Utils\macros_system.ahk
#include %A_ScriptDir%\Utils\macros_system.ahk
; [Utils module] Clip Angel SQLite read helper (ClipAngelDb.exe) -> Utils\clip_angel_db.ahk
#include %A_ScriptDir%\Utils\clip_angel_db.ahk
; [Utils module] Clip Angel merge non-favorite clips -> Utils\clip_angel_merge.ahk
#include %A_ScriptDir%\Utils\clip_angel_merge.ahk
; [Utils module] Clip Angel activate with focus correction -> Utils\clip_angel_activate.ahk
#include %A_ScriptDir%\Utils\clip_angel_activate.ahk
; [Utils module] Clip Angel mark favorite and related flows -> Utils\clip_angel_favorite.ahk
#include %A_ScriptDir%\Utils\clip_angel_favorite.ahk
; [Utils module] Clip Angel Constant Pasting toggle loop -> Utils\clip_angel_constant_paste.ahk
#include %A_ScriptDir%\Utils\clip_angel_constant_paste.ahk

; [Utils module] Handy AI model configuration map and persistence -> Utils\handy_ai_model_config.ahk
#include %A_ScriptDir%\Utils\handy_ai_model_config.ahk
; [Utils module] ShowAiModelSelector GUI -> Utils\handy_ai_model_gui.ahk
#include %A_ScriptDir%\Utils\handy_ai_model_gui.ahk

; [Utils module] Gemini-to-Cursor transfer numeric window selector -> Utils\gemini_cursor_transfer.ahk
#include %A_ScriptDir%\Utils\gemini_cursor_transfer.ahk

; [Utils module] Cursor AI text field focus and VS Code chat helpers -> Utils\cursor_composer_focus.ahk
#include %A_ScriptDir%\Utils\cursor_composer_focus.ahk

; [Utils module] Language flag indicator and status banners -> Utils\language_flag_indicator.ahk
#include %A_ScriptDir%\Utils\language_flag_indicator.ahk

; [Utils module] Handy UIA helper functions and ShowAiModelSelector support -> Utils\handy_uia_helpers.ahk
#include %A_ScriptDir%\Utils\handy_uia_helpers.ahk

; [Utils module] Send dictation? [R] Handy History last recording Play -> Utils\handy_replay_last.ahk
#include %A_ScriptDir%\Utils\handy_replay_last.ahk

; [Utils module] Send dictation? [B] toggle model + History re-transcribe + copy -> Utils\handy_retranscribe_last.ahk
#include %A_ScriptDir%\Utils\handy_retranscribe_last.ahk

; [Utils module] SelectAiModelInHandy entry and ShowCenteredOverlay_Utils -> Utils\handy_selector_entry.ahk
#include %A_ScriptDir%\Utils\handy_selector_entry.ahk

; [Utils module] Standard loading bar show/update/hide lifecycle -> Utils\standard_loading_bar.ahk
#include %A_ScriptDir%\Utils\standard_loading_bar.ahk

; [Utils module] RichEdit mnemonic emphasis for selector modals -> Utils\mnemonic_rich.ahk
#include %A_ScriptDir%\Utils\mnemonic_rich.ahk

; [Utils module] Hotstring Gemini banner and D2C preset helpers -> Utils\hotstring_gemini_banner.ahk
#include %A_ScriptDir%\Utils\hotstring_gemini_banner.ahk

; [Utils module] Gemini navigate/focus/paste helpers (D2C, legacy dictation) -> Utils\gemini_paste_helpers.ahk
#include %A_ScriptDir%\Utils\gemini_paste_helpers.ahk

; [Lib] Chrome chat feed scroll-to-bottom (JS-first) — before companion libs that call it
#include %A_ScriptDir%\lib\ChromeChatScroll.ahk

; [Utils module] Hook-lag predicate timing (no-op until HookLagProbe.ahk is running)
#include %A_ScriptDir%\Utils\hook_timing.ahk

#include %A_ScriptDir%\lib\CopilotWeb.ahk
#include %A_ScriptDir%\lib\GeminiEnterprise.ahk
#include %A_ScriptDir%\lib\AiCompanionCDP.ahk
#include %A_ScriptDir%\lib\ChatCDP.ahk

; [Lib] Per-companion Fast/Deep/Models INI + apply helpers
#include %A_ScriptDir%\lib\AiCompanionModels.ahk
; [Lib] Per-companion saved New Chat / Menu / Search UIA targets
#include %A_ScriptDir%\lib\AiCompanionButtons.ahk
; [Lib] Saved UIA targets for every cataloged control (ui_elements.ini)
#include %A_ScriptDir%\lib\UiElementCatalog.ahk
#include %A_ScriptDir%\lib\UiElements.ahk
; [Lib] Personal Gemini Tools drawer (Shift+I Create image) shared with Shift keys
#include %A_ScriptDir%\lib\gemini_tools.ahk
; [Utils] Shared Shift+L AI companion model list selector
#include %A_ScriptDir%\Utils\ai_companion_model_selector.ahk

; [Utils module] AutoSlot user ignore list (#!+L R/I) -> Utils\autoslot_user_excludes.ahk
#include %A_ScriptDir%\Utils\autoslot_user_excludes.ahk

; [Utils module] Post-dictation visible-window paste picker -> Utils\dictation_visible_paste.ahk
#include %A_ScriptDir%\Utils\dictation_visible_paste.ahk

; [Utils module] Paste field mapping (dynamic app -> text field focus) -> Utils\paste_field_mapping.ahk
#include %A_ScriptDir%\Utils\paste_field_mapping.ahk

; [Utils module] ChatGPT stop/copy/read so D2C can call them from every host
#include %A_ScriptDir%\Utils\chatgpt_response.ahk

; [Utils module] Shared companion Stop-button cache -> Utils\ai_generating_watcher.ahk
#include %A_ScriptDir%\Utils\ai_generating_watcher.ahk
; [Utils module] D2C_FlowManager dictation-Gemini-Cursor state machine -> Utils\d2c_flow_manager.ahk
#include %A_ScriptDir%\Utils\d2c_flow_manager.ahk

; [Utils module] Deprecated dictation Gemini confirm banner -> Utils\dictation_legacy.ahk
#include %A_ScriptDir%\Utils\dictation_legacy.ahk
; [Utils module] Global sound toggle and script audio helpers -> Utils\global_sound_audio.ahk
#include %A_ScriptDir%\Utils\global_sound_audio.ahk

; [Utils module] ToggleOutlookAndTeams macro -> Utils\toggle_outlook_teams.ahk
#include %A_ScriptDir%\Utils\toggle_outlook_teams.ahk

; [Utils module] Email note macro (Outlook work / Gmail personal) -> Utils\email_note_macro.ahk
#include %A_ScriptDir%\Utils\email_note_macro.ahk

; [Utils module] CheckAndOpenOutlookTeams prompt helper -> Utils\outlook_teams_check.ahk
#include %A_ScriptDir%\Utils\outlook_teams_check.ahk

; [Utils module] Shared Jump-to-Chat logic for Teams -> Utils\teams_jump_to_chat.ahk
; After outlook_teams_check (uses CheckAndOpenOutlookTeams). No TeamsContext include.
#include %A_ScriptDir%\Utils\teams_jump_to_chat.ahk

; [Utils module] Shared Jump-to-Chat logic for WhatsApp -> Utils\whatsapp_jump_to_chat.ahk
#include %A_ScriptDir%\Utils\whatsapp_jump_to_chat.ahk

; [Utils module] Spotify Immersion (Shift+I + D2C [P]) -> Utils\spotify_immerse.ahk
#include %A_ScriptDir%\Utils\spotify_immerse.ahk

; [Utils module] Dictation → Spotify search + immerse -> Utils\spotify_dictation_play.ahk
#include %A_ScriptDir%\Utils\spotify_dictation_play.ahk

; [Utils module] Google Search first-result click (Shift+U + D2C [C]) -> Utils\google_search_first_result.ahk
#include %A_ScriptDir%\Utils\google_search_first_result.ahk

; [Utils module] Send dictation? [C] new Chrome window, paste address bar, Enter -> Utils\chrome_dictation_navigate.ahk
#include %A_ScriptDir%\Utils\chrome_dictation_navigate.ahk

; [Utils module] Dictation clipboard cleanup countdown -> Utils\dictation_cleanup.ahk
#include %A_ScriptDir%\Utils\dictation_cleanup.ahk

; [Utils module] Dictation merge non-favorite clips countdown -> Utils\dictation_merge.ahk
#include %A_ScriptDir%\Utils\dictation_merge.ahk

; [Utils module] Clean clipboard countdown macro -> Utils\cleanclipboard.ahk
#include %A_ScriptDir%\Utils\cleanclipboard.ahk

; [Utils module] Project data for Cursor window focus selector -> Utils\project_data_cursor.ahk
#include %A_ScriptDir%\Utils\project_data_cursor.ahk
; [Utils module] Prompt registry for Utility Shortcuts -> Utils\prompt_data.ahk
#include %A_ScriptDir%\Utils\prompt_data.ahk
; [Utils module] Prompt render-at-paste variables and includes -> Utils\prompt_render.ahk
#include %A_ScriptDir%\Utils\prompt_render.ahk
; [Utils module] Prompt structural lint on save -> Utils\prompt_lint.ahk
#include %A_ScriptDir%\Utils\prompt_lint.ahk
; [Utils module] Prompt-aware git history and commit -> Utils\prompt_git.ahk
#include %A_ScriptDir%\Utils\prompt_git.ahk
; [Utils module] Prompt usage log -> Utils\prompt_usage.ahk
#include %A_ScriptDir%\Utils\prompt_usage.ahk
; [Utils module] Context file presets for prompt editor -> Utils\prompt_context_presets.ahk
#include %A_ScriptDir%\Utils\prompt_context_presets.ahk
#include %A_ScriptDir%\Utils\hotstring_data.ahk

; [Utils module] Global AI generation state U macro -> Utils\ai_generation_state.ahk
#include %A_ScriptDir%\Utils\ai_generation_state.ahk

; [Utils module] Jump mouse to window center #!+Q -> Utils\jump_mouse_middle.ahk
#include %A_ScriptDir%\Utils\jump_mouse_middle.ahk

; [Utils module] Handy AI model selector hotkey #!+C -> Utils\handy_selector_hotkey.ahk
#include %A_ScriptDir%\Utils\handy_selector_hotkey.ahk

; [Utils module] Desktop to Recycle Bin macro -> Utils\desktop_recycle.ahk
#include %A_ScriptDir%\Utils\desktop_recycle.ahk
; [Utils module] Cached Desktop file index -> Utils\desktop_mtime_index.ahk
#include %A_ScriptDir%\Utils\desktop_mtime_index.ahk
; [Utils module] Clipboard save/restore scope -> Utils\clipboard_scope.ahk
#include %A_ScriptDir%\Utils\clipboard_scope.ahk

; [Utils module] Cut newest Desktop item (#!+O) -> Utils\desktop_cut_newest.ahk
#include %A_ScriptDir%\Utils\desktop_cut_newest.ahk

; [Utils module] Click sequence data (#!+U Sequences / #!+9 runner) -> Utils\click_sequence_data.ahk
#include %A_ScriptDir%\Utils\click_sequence_data.ahk
; [Utils module] Click sequence UIA runner -> Utils\click_sequence_runner.ahk
#include %A_ScriptDir%\Utils\click_sequence_runner.ahk
; [Utils module] Click sequence CRUD GUI -> Utils\click_sequence_gui.ahk
#include %A_ScriptDir%\Utils\click_sequence_gui.ahk
; [Utils module] AI Companion Quick Download (#!+9 hold) -> Utils\ai_quick_download.ahk
#include %A_ScriptDir%\Utils\ai_quick_download.ahk
; [Utils module] AI Companion Shift+Arrows answer navigation -> Utils\ai_response_nav.ahk
#include %A_ScriptDir%\Utils\ai_response_nav.ahk
; [Utils module] Click sequence Hardcoded Script registry -> Utils\click_sequence_scripts.ahk
#include %A_ScriptDir%\Utils\click_sequence_scripts.ahk

; [Utils module] Mouse jump helpers and prediction squares -> Utils\mouse_jump_arrows.ahk
#include %A_ScriptDir%\Utils\mouse_jump_arrows.ahk

; [Utils module] Square selector mouse jump (part 1) -> Utils\square_selector_mouse_jump_01.ahk
#include %A_ScriptDir%\Utils\square_selector_mouse_jump_01.ahk
; [Utils module] Square selector mouse jump (part 2) -> Utils\square_selector_mouse_jump_02.ahk
#include %A_ScriptDir%\Utils\square_selector_mouse_jump_02.ahk

; [Utils module] Win+Alt+Shift+Arrow five-step hotkeys -> Utils\mouse_jump_hotkeys.ahk
#include %A_ScriptDir%\Utils\mouse_jump_hotkeys.ahk

; [Utils module] Cross-process AutoSlot place request (Study Topic QuickLook) -> Utils\autoslot_place_ipc.ahk
#include %A_ScriptDir%\Utils\autoslot_place_ipc.ahk

; [Utils module] Peek PDF / QuickLook study helpers (part 1) -> Utils\peek_pdf_study_01.ahk
#include %A_ScriptDir%\Utils\peek_pdf_study_01.ahk
; [Utils module] Peek PDF / QuickLook study helpers (part 2) -> Utils\peek_pdf_study_02.ahk
#include %A_ScriptDir%\Utils\peek_pdf_study_02.ahk

; [Utils module] Peek PDF / QuickLook study helpers (part 3) -> Utils\peek_pdf_study_03.ahk
#include %A_ScriptDir%\Utils\peek_pdf_study_03.ahk

; [Utils module] Win+Alt+Shift+X → Import Management (also Utility Shortcuts [J]) -> Utils\study_hotkey_x.ahk
#include %A_ScriptDir%\Utils\study_hotkey_x.ahk

; [Utils module] Modal ListView letter jump helpers -> Utils\modal_list_letter_jump.ahk
#include %A_ScriptDir%\Utils\modal_list_letter_jump.ahk

; [Utils module] Hotstring selector system core -> Utils\hotstring_selector_core.ahk
#include %A_ScriptDir%\Utils\hotstring_selector_core.ahk

; [Utils module] Context file browser (Win+Alt+Shift+N) -> Utils\context_file_browser.ahk
#include %A_ScriptDir%\Utils\context_file_browser.ahk

; [Utils module] CleanupHotstringSelector -> Utils\hotstring_selector_cleanup.ahk
#include %A_ScriptDir%\Utils\hotstring_selector_cleanup.ahk

; [Utils module] HandleHotstringChar and Gemini paste helpers -> Utils\hotstring_selector_handlers_01.ahk
#include %A_ScriptDir%\Utils\hotstring_selector_handlers_01.ahk

; [Utils module] Hotstring selector utility category handlers -> Utils\hotstring_selector_handlers_02.ahk
#include %A_ScriptDir%\Utils\hotstring_selector_handlers_02.ahk

; [Utils module] ShowHotstringSelector GUI and category view -> Utils\hotstring_selector_gui.ahk
#include %A_ScriptDir%\Utils\hotstring_selector_gui.ahk

; [Utils module] Single-form Add/Edit prompt dialog -> Utils\prompt_editor_gui.ahk
#include %A_ScriptDir%\Utils\prompt_editor_gui.ahk
; [Utils module] Context preset manager GUI -> Utils\prompt_context_presets_gui.ahk
#include %A_ScriptDir%\Utils\prompt_context_presets_gui.ahk

; [Utils module] Local finance app (Utility Shortcuts [F])
#include %A_ScriptDir%\Utils\finance_helpers.ahk
#include %A_ScriptDir%\Utils\finance_launcher.ahk
#include %A_ScriptDir%\Utils\finance_transactions.ahk
#include %A_ScriptDir%\Utils\finance_categories.ahk
#include %A_ScriptDir%\Utils\finance_accounts.ahk
#include %A_ScriptDir%\Utils\finance_credit_card.ahk
#include %A_ScriptDir%\Utils\finance_budgets.ahk
#include %A_ScriptDir%\Utils\finance_goals.ahk
#include %A_ScriptDir%\Utils\finance_recurring.ahk
; [Utils module] Canonical Desktop pack paths for AI imports -> Utils\pack_import_desktop.ahk
#include %A_ScriptDir%\Utils\pack_import_desktop.ahk
#include %A_ScriptDir%\Utils\finance_import.ahk
; [Utils module] Win+Alt+Shift+D tap-dance → Tasks / Finance / Memory Palace -> Utils\finance_hotkey_d.ahk
#include %A_ScriptDir%\Utils\finance_hotkey_d.ahk

; [Utils module] Memory Palace — web launcher (:8767), CSV helpers, import
#include %A_ScriptDir%\Utils\mnemonic_palace_helpers.ahk
#include %A_ScriptDir%\Utils\mnemonic_palace_practice_md.ahk
#include %A_ScriptDir%\Utils\mnemonic_palace_launcher.ahk
#include %A_ScriptDir%\Utils\mnemonic_palace_import.ahk
#include %A_ScriptDir%\Utils\collectible_import.ahk

; [Utils module] Tasks (Utility Shortcuts [T] → web app on :8766)
#include %A_ScriptDir%\Utils\task_helpers.ahk
#include %A_ScriptDir%\Utils\task_launcher.ahk
#include %A_ScriptDir%\Utils\task_import.ahk
#include %A_ScriptDir%\Utils\grocery_import.ahk
; CRUD lives in tasks/web + task_server.py; pack import is Import Management [T]

; Persistent keep-alive: Tasks (:8766), Memory Palace (:8767), Finance (:8765).
; #SingleInstance Force — skip spawn when warmup PID is already live (EFF_GUARD_WARMUP_SPAWN).
if (Utils_ShouldSpawnWebWarmup()) {
    try Run('"' . A_AhkPath . '" /ErrorStdOut "' . A_ScriptDir . '\Utils\web_servers_warmup.ahk"', , "Hide")
    catch {
    }
}

; [Utils module] Dynamic prompt context picker -> Utils\prompt_context_picker.ahk
#include %A_ScriptDir%\Utils\prompt_context_picker.ahk

; [Utils module] ClipAngel clipboard-first → Desktop export + rename -> Utils\clip_angel_export_desktop.ahk
#include %A_ScriptDir%\Utils\clip_angel_export_desktop.ahk
; [Utils module] Import Management hub (#!+X / Utility [J] / #!+F×2) -> Utils\import_mgmt_launcher.ahk
; Pack-import agent docs -> docs\prompt-data-output-and-finance-packs.md
#include %A_ScriptDir%\Utils\import_mgmt_launcher.ahk
; [Utils module] Desktop AI-fix → active companion paste (no submit) -> Utils\import_watcher_companion.ahk
#include %A_ScriptDir%\Utils\import_watcher_companion.ahk
; [Utils module] Always-on Desktop pack watcher (AppLaunchers only) -> Utils\import_watcher.ahk
#include %A_ScriptDir%\Utils\import_watcher.ahk
; [Utils module] Pack pipeline (auto companion fetch off; manual save + import) -> Utils\pack_pipeline.ahk
#include %A_ScriptDir%\Utils\pack_pipeline.ahk
; [Utils module] Configurable git push repos list & CRUD (#!+W [Y]) -> Utils\git_push_repos_data.ahk / gui
#include %A_ScriptDir%\Utils\git_push_repos_data.ahk
#include %A_ScriptDir%\Utils\git_push_repos_gui.ahk
; [Utils module] Fault-isolated stash/fetch/pull/apply for configured repos (Act.ahk & #!+W [J]) -> Utils\act_repos_sync.ahk
#include %A_ScriptDir%\Utils\act_repos_sync.ahk
; [Utils module] Utility Shortcuts [G] / #!+9 / shutdown background push (+ Tasks/Palace MD export) -> Utils\utility_git_push.ahk
#include %A_ScriptDir%\Utils\utility_git_push.ahk
; [Utils module] Main Repos status window (#!+Y 2×) -> Utils\utility_git_status.ahk
#include %A_ScriptDir%\Utils\utility_git_status.ahk
; [Utils module] Soft Reset / Wipe heavy apps (#!+W -> W) -> Utils\soft_reset_wipe.ahk
#include %A_ScriptDir%\Utils\soft_reset_wipe.ahk
; [Utils module] Utility shortcuts #!+U / #!+W Macros ([Q] companion paste, [A] companion send) and ^!# secondary triggers -> Utils\utility_shortcuts.ahk
#include %A_ScriptDir%\Utils\utility_shortcuts.ahk

; [Utils module] Reading Mode macro (#!+W → k) Left/Right→PgUp/PgDn + line highlight -> Utils\reading_mode.ahk
#include %A_ScriptDir%\Utils\reading_mode.ahk

; [Utils module] Focus mode (#!+Y 1×) + Main Repos (#!+Y 2×) -> Utils\focus_mode.ahk
#include %A_ScriptDir%\Utils\focus_mode.ahk

; [Utils module] Print Screen chime, global Escape hotkey -> Utils\print_screen_escape.ahk
#include %A_ScriptDir%\Utils\print_screen_escape.ahk

; [Utils module] Dictation indicator, $#!+0 hotkey, ToggleDictationMode -> Utils\dictation_toggle.ahk
#include %A_ScriptDir%\Utils\dictation_toggle.ahk

; Quick Update: restart Tasks (:8766) so the new task_server.py is what the banner refers to.
; Warmup leaves an already-healthy Python process running, which kept the old export code.
if (A_Args.Length > 0 && A_Args[1] = "/Updated") {
    try QuickUpdate_RefreshTasksServer()
    catch {
    }
    try QuickUpdate_RefreshCdpServer()
    catch {
    }
    try ShowCenteredOverlay_Utils("✅ Scripts updated and relaunched", 6500, BANNER_ACCENT_SUCCESS)
    catch {
    }
}

; Handy model/dictation hotkeys and language flag: AppLaunchers.ahk only (after $#!+0 / ^!#4 are registered).
HandyAi_ConfigureProcessOwnership()
; Shared Utils global/#HotIf hotkeys and idle I10 Escape: single owner per chord (EFF_SINGLE_OWNER_UTILS_HOTKEYS).
Utils_ConfigureProcessOwnership()
; Desktop import watcher: AppLaunchers only (see ImportWatcher_IsOwnerProcess).
try ImportWatcher_Init()
catch {
}
