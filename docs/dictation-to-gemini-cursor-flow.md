# Dictation → Companion AI → Cursor Flow

> **Companion routing:** At work the paste/submit target may be **Gemini Enterprise** or **M365 Copilot**, not only consumer Gemini. See [global-ai-companion-routing.md](global-ai-companion-routing.md). Banner labels use `{AI_PROVIDER}` / `GetGlobalAIProviderLabel()`.

1. **Start dictation** with **Win+Alt+Shift+0** (`~#!+0`).
2. **Finish dictating** (second press of `~#!+0` or stop manually).
3. **After dictation stops (Gemini path):** `dictation-selection-menu.wav` plays, then a **2-second** standard loading bar fills **linearly from 0% to 100%** (buffer against accidental keys), then **Send dictation?** appears.
4. **First banner — Send dictation? (Two-container layout)**  
   - **Top container (Commands):** Dark banner with all action keys and the auto-submit countdown bar:  
     **D** / **H** = Display / Here: paste and auto-send like **Y**, then when the companion finishes, copy the reply, return to the window that started dictation, and show the full reply in a banner (no **Response ready** menu; same result as `#\!+8` / `#\!+p` **D**). **Y** = paste and auto-send (Enter) to Gemini (Ctrl+V of the current clipboard). **G** / **A** / **T** / **U** = Utility Shortcuts prompts by char (`1` grammar / `3` aiopt / **`k` Convert to Task pack** → `TASK_PACK.txt` / **`o` Outlook Calendar Event** → `.ics` appointment file) via Prompt Manager (metadata + optional context attach), plus dictated text, then auto-send. **I** = Finance daily (char `d` / `finance-daily-transactions.txt`) via Prompt Manager — applies `ExpectsDataOutput` / `DataOutputFormat` (injected DATA OUTPUT CONTRACT), attaches context CSVs, shows a Loading Indication while attaching and waiting until Send is enabled, then auto-sends (**send-only**; finish download/import manually). **S** = paste only to Gemini (Ctrl+V of the current clipboard, no Enter). **V** = paste dictated text into the window active when **V** is pressed (**Ctrl+V**) and end the flow. **W** = open a **visible windows** modal: a fixed **4 monitors × 2 panes** grid (left-to-right monitor columns; row 0 = left/top pane, row 1 = right/bottom), live DWM previews, grid keys **A/S/D/F** (row 0) and **Z/X/C/V** (row 1) per monitor, extra windows below keyed **1, 2, 3…**, pick one, activate it, paste the OS clipboard (**Ctrl+V**), and end the flow. **O** = open Clip Angel with focus on the newest clip (Row 0), then open **Edit text** (**F4**, same as **Shift+E** when `Shift keys.ahk` Clip Angel hotkeys are active); flow ends. **B** = toggle Handy transcription model (Parakeet Unified EN ↔ Cohere Transcribe), re-transcribe the newest History entry, copy the corrected text to the clipboard, then re-open this menu. **J** = Dictate again: dismiss this banner and immediately start Handy dictation again using the active model. **X** = **Expand & Pause**: stops the auto-submit countdown timer and expands the bottom preview container to show the full dictated text while keeping all other command keys active. **N** = cancel (flow ends).  
   - **Bottom container (Dictated text preview):** High-contrast light card (`#F8FAFC` background, `#0F172A` text, `#0284C7` blue border) positioned directly below the command container so you can quickly read what was just dictated. Text longer than **240 characters** is truncated at a word boundary with `...`; pressing **X** stops the countdown and expands this container to display the full text (scrollable if taller than the monitor).  
   If no action is taken within the menu timeout (and **X** was not pressed), **Y** (yes) is selected by default—the same as pressing **Y** (clipboard paste, not the **G**, **A**, **T**, or **I** preset path). The script then moves focus from the original window to Gemini to perform this paste.

5. **If the flow sent your text to Gemini** (you chose **Y**, **G**, **A**, **T**, or let the first banner time out), after Gemini responds you see **Response ready — what next?** (same destination keys as `#\!+P` intent banner).  
   (**D** / **H** does not show this banner: it copies the reply, returns to the dictation window, and shows the full text.)  
   (**I** does not show this banner: send-only; finish manually.)  
   Each destination key **copies the reply first**, then runs the same action as `#\!+p`: **P** = Copy only, **D** / **H** = Display / Here (copy, return to the window that started dictation, show the full reply in a banner — same result as `#\!+8` / `#\!+p` **D**; matches Send dictation **D** / **H**), **Y** = Desktop export, **F** = Favorite, **R** = Read aloud (omitted for Gemini Enterprise), **W** = Paste to a visible window, **O** = Clip Angel Edit, **N** / **Esc** / timeout = dismiss with **no** copy.  
   Copy success requires the same quality gates as `#\!+P` / bridge: clipboard change, min length ≥ 10, and (for Gemini/Copilot IPC) `gemini_copy_result.txt` = `1`.  
   Pressing a destination key runs `DoCopyCore` immediately (same as other copy paths).  
   If no action is taken within the menu timeout, the flow ends with **no** copy (aligned with `#\!+P`; not auto-copy).

Pressing **N** at any banner terminates the whole flow.

**Multi-monitor UI:** While **Send dictation?**, **Response ready**, or the **visible-window paste picker** (**W**) is open, banners and the picker stay on the monitor that contains the **current foreground window**. If you switch focus to a window on another screen, the visible prompt moves to that monitor so it remains in view (implemented via `trackActiveMonitor` on standard bars in `Utils.ahk` / `Gemini.ahk`).

## High-level flow

```mermaid
flowchart TB
    H0["~#!+0 first press"]
    H0 --> StartDict["Start dictation"]
    StartDict --> H0Stop["~#!+0 second press"]
    H0Stop --> SetPending["Set pending Gemini if active"]
    SetPending --> ToggleMode["ToggleDictationMode, clipboard fills"]
    ToggleMode --> WaitClip["ChimeOrWait clipboard"]
    WaitClip --> PlayChime["PlayDictationCompletionChime"]
    PlayChime --> Branch["Branch by action"]
    Branch --> |"Paste"| PasteOnly["^v, hide indicator"]
    Branch --> |"pendingGemini"| PreMenu["Selection sound plus 2s linear loading bar"]
    PreMenu --> ShowAndWait["Send dictation? 6s"]
    ShowAndWait --> User6s{"H / G / A / T / Y / S / V / W / E / F / O / N / timeout"}
    User6s --> |"N"| Stop6s["Flow ends"]
    User6s --> |"O"| ClipAngelOpen["Clip Angel Row0 plus Edit F4, flow ends"]
    User6s --> |"V"| PasteOrig["Activate active window, ^v, flow ends"]
    User6s --> |"W"| VisiblePick["Visible windows modal"]
    VisiblePick --> PasteVisible["Activate picked window, ^v, flow ends"]
    User6s --> |"timeout"| Finalize["FinalizeSubmit like Y"]
    User6s --> |"D"|"H"| FinalizeHere["Send like Y, then auto Display/Here banner"]
    User6s --> |"Y"| Finalize
    User6s --> |"G"| FinalizePreset["Preset grammar plus dictation"]
    User6s --> |"A"| FinalizeAiopt["Preset AI opt plus dictation"]
    User6s --> |"T"| FinalizeTaskPack["Preset Convert to Task pack (char k) plus dictation"]
    User6s --> |"I"| FinalizeFinance["Finance daily plus CSVs"]
    User6s --> |"U"| FinalizeOutlook["Preset Outlook Calendar Event (.ics, char o) plus dictation"]
    FinalizePreset --> PasteGemini
    FinalizeAiopt --> PasteGemini
    FinalizeTaskPack --> PasteGemini
    FinalizeFinance --> PasteGemini
    FinalizeOutlook --> PasteGemini
    User6s --> |"S"| PasteOnly6s["Paste only, no Enter"]
    User6s --> |"E"| PasteSendHere["Foreground paste Enter, flow ends"]
    User6s --> |"F"| FavoriteClip["Favorite clip, flow ends"]
    Finalize --> PasteGemini["Focus Gemini, paste"]
    PasteGemini --> WaitContent["Wait content max 5s"]
    WaitContent --> SendEnter["Send Enter"]
    SendEnter --> StartMonitor["MonitorStart"]
    StartMonitor --> ResponseDone["Response done"]
    FinalizeHere --> PasteGemini
    ResponseDone --> |"H"| ShowHere["Copy, restore origin, reply banner"]
    ResponseDone --> BannerCopy["Response ready 5s"]
    ResponseDone --> WaitFinance["D only: Quick Download no cut"]
    WaitFinance --> ImportDaily["Auto-import daily CSV"]
    BannerCopy --> UserCopy{"P / H / Y / F / R / W / O / N / Esc / timeout"}
    UserCopy --> |"N_Esc_timeout"| StopCopy["Flow ends no copy"]
    UserCopy --> |"H"| DoHere["DoCopyCore + origin banner"]
    UserCopy --> |"P"| DoCopyOnly["DoCopyCore copy-only"]
    UserCopy --> |"Y"| DoDesktop["DoCopyCore + Desktop"]
    UserCopy --> |"F"| DoFavorite["DoCopyCore + Favorite"]
    UserCopy --> |"R"| DoCopyRead["DoCopyCore + read"]
    UserCopy --> |"W"| DoPasteWin["DoCopyCore + visible paste"]
    UserCopy --> |"O"| DoClipAngel["DoCopyCore + Clip Angel Edit"]
```

## Instructions for AIB

- After paste + Enter into a selected target window (e.g. via `CursorTransfer_ActivateFocusPaste`), the script waits briefly so the target can apply the paste and process Enter (`CURSOR_TRANSFER_POST_PASTE_BEFORE_ENTER_MS`, `CURSOR_TRANSFER_POST_ENTER_BEFORE_RESTORE_MS` in `Utils.ahk`) before **OS focus returns** to the **anchored window** (`OriginHwnd` / `OriginalHwnd`) when a restore hwnd was supplied.
- **Do not** assume the user stays in the target chat window.
- Prefer **minimal** changes to automation code when adjusting this behavior; avoid broad refactors.

## Where the user can stop the flow

| Step | Banner                               | Actions                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          | Effect                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| ---- | ------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| 1    | **Send dictation?** (two-container banner) | **Top container (Commands):** **D** / **H** = Display / Here: send like **Y**, then on reply copy it back to the dictation window and show the full text (no second menu). **Y** or timeout = send (clipboard Ctrl+V). **G** / **A** / **T** / **U** = Prompt Manager prompts by char (`1`/`3`/`k`/`o` — Outlook `.ics` event) + dictated text, then send. **I** = Finance daily (char `d`) via Prompt Manager (data-output contract + context attach) + dictated text; waits for Send enabled, then send-only (no Copy response?; finish download/import manually). **S** = paste only (clipboard Ctrl+V, no Enter). **V** = paste dictated text into the window active when **V** is pressed (**Ctrl+V**) then end. **W** = pick a visible window from a **4×2 monitor/pane grid** (**A/S/D/F** + **Z/X/C/V**, overflow **1, 2, 3…**, live DWM previews); after pick, **Y** = paste+Enter, **Esc** = abort (restore this menu), timeout = paste only; then activate, paste OS clipboard (**Ctrl+V**), flow ends. **O** = open Clip Angel (Row 0), **Edit text** (**F4**), flow ends. **M** = prompt for Teams contact, jump to chat, paste dictated text (no Enter). **K** = activate Teams chat, focus composer (UIA), paste dictated text (no Enter). **Z** = prompt for WhatsApp contact, jump to chat, paste dictated text (no Enter). **P** = open Spotify, Ctrl+K search, paste dictated text, Enter, then Immersion (header Play + fullscreen). **R** = open Handy, switch to History, click Play on the last recording (Handy stays open). **B** = toggle Handy model Parakeet Unified EN ↔ Cohere Transcribe, re-transcribe newest History entry, copy corrected text to clipboard, then re-open this menu. **J** = Dictate again (dismiss banner and immediately start Handy dictation again using the active model). **L** = email note (Outlook or Gmail, both inboxes), dictated text as Subject (not sent). **C** = new Chrome window, paste dictated text into the address bar, Enter, then open the first Google result (same as Shift+U). **X** = **Expand & Pause**: stops the countdown timer and expands the bottom preview container to show the full dictated text while keeping all other keys active. **N** = cancel. **Bottom container:** high-contrast preview of the dictated text (truncated at 240 chars with `...` until **X** is pressed). | N ends flow; **X** pauses timer and expands preview (all other keys remain active); O ends in Clip Angel editor; V/W/M/K/Z/P/R/J/L/C end flow after action; **B** continues (menu re-opens with updated clipboard); S = paste only (Gemini, no Enter); **D** / **H** = paste + Enter, then on reply copy it back to the dictation window and show the full text (no second menu); Y/timeout = paste + Enter; G/A/T = Prompt Manager preset + dictation + Enter then Copy response?; I = send-only (finish manually). |
| 2    | **Response ready — what next?** (5s) | **P** Copy, **D** Display / **H** Here (return to the dictation window and show the reply banner), **Y** Desktop, **F** Favorite, **R** Read (omit Enterprise), **W** Paste window, **O** Clip Angel, **N** / **Esc** / timeout = No. Each destination copies the reply first (`DoCopyCore` with `#\!+P`-style quality gates), then the destination action.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | N / Esc / timeout end with no copy. Destination keys copy then act. **D** / **H** restores the original window and shows the full reply.                                                                                                                                                                                                                                                                                                    |

## Hotkeys

| Hotkey                  | Role                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| ----------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `~#!+0`                 | Start dictation (first press); stop dictation (second press). If stopped manually, sets “Send dictation?” path.                                                                                                                                                                                                                                                                                                                                                                                                                      |
| `Ctrl+Alt+Win+L`        | Direct paste+Enter to Gemini (no dictation).                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| `#!+L`                  | Paste OS clipboard (`^v`) to a picked visible window (same as D2C submit menu **[W]**). Shows `⏳ Scanning visible windows...` while building the picker, then after pick: **Y** = paste + Enter, **Esc** = abort, ~3s timeout = paste only; loading bar through activate/focus/paste/send, then a completion hold (`✅ Pasted` / `✅ Sent`) until safe to continue. Focuses a learned main text field when saved; otherwise prompts **Y**/**N** to persist the focused field. See [paste-field-mapping.md](paste-field-mapping.md). |
| `#!+U` then **L** twice | Same from hotstring selector.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |

## Files and entry points

- **Utils.ahk**: `~#!+0`, `DictationGeminiConfirm_*`, `GeminiDelayedSubmitFlow`, `GeminiFinalizeSubmit`, `Dictation_ShowVisiblePasteSelector`, `CursorTransfer_ActivateFocusPaste` (optional second arg restores focus to the anchored window after paste + Enter).
- **Gemini.ahk**: `GeminiDelayedSubmitMonitor` (response done detection), legacy “Copy response?” banner, Copy/Read/Favorite actions.
- **Utils/d2c_flow_manager.ahk**: D2C **Response ready** banner (`PromptForResponseAction`) aligned with `#\!+P` destinations.

## Related

- [paste-field-mapping.md](paste-field-mapping.md) — learn-and-persist main text field for `#!+L` / D2C **[W]**.
- [prompt-data-output-and-finance-packs.md](prompt-data-output-and-finance-packs.md) — Prompt Manager `ExpectsDataOutput` / `DataOutputFormat`, injected AIB delivery contract, finance/mnemonic `.txt` packs, import pipeline, partial-import AI fix recovery (`*_AI_FIX.txt` on Desktop). Send dictation **[I]/[G]/[A]/[T]** load prompts by char and honor that metadata (file vs code is not controlled by `.txt` body prose alone). Import Management **[J]** delegates to finance and palace imports.

## Happy path (no cancel)

```mermaid
sequenceDiagram
    participant User
    participant AHK as Utils.ahk
    participant Gemini as Gemini.ahk

    User->>AHK: ~#!+0 start
    AHK->>User: Indicator on
    User->>AHK: ~#!+0 stop
    AHK->>AHK: Chime
    AHK->>User: Send dictation? 6s
    User->>AHK: Y
    AHK->>AHK: Paste, Enter
    AHK->>Gemini: Monitor start
    Gemini->>Gemini: Poll until done
    Gemini->>User: Response ready 5s
    User->>Gemini: P Copy
    Gemini->>AHK: DoCopyCore
    AHK->>User: Copied
```
