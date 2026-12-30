; =============================================================================
; Shift keys module: cheat_sheet_registry.ahk
; Canonical registry for all cheat sheet strings (per-app cheatSheets map +
; GLOBAL_CHEAT_SHEET_RAW). Loaded via #include into Shift keys.ahk.
; =============================================================================
cheatSheets := Map()

; --- Mercado Livre (Brazil) -----------------------------------------------
cheatSheets["Mercado Livre"] := "
(
    Mercado Livre (Shift)
    [S] Focus search field
    [C] Carrinho de compras (cart)
    [P] Compras feitas (purchases)
    [Y] Filtro Chegará amanhã
    [F] Filtro Full
    [I] Filtro Internacional
    [N] Filtro Envio local / Nacional
    [G] Filtro Frete grátis
    [O] Ordenar por (menu)
    [R] Faixa de preço (Mín/Máx)
    [L] Seguinte (paginação)
    [K] Anterior (paginação)
    [A] Adicionar ao carrinho
    [V] Favoritos (coração)
    [J] Continuar (fluxo compra/endereço)
)"  ; end Mercado Livre

; --- Shopee (Brazil) -------------------------------------------------------
cheatSheets["Shopee"] := "
(
    Shopee (Shift)
    [S] Buscar na Shopee (campo de busca)
    [C] Carrinho de compras
    [P] Minhas compras / Pedidos (especulativo)
    [Y] Filtro Entrega Rápida (analogia Chegará amanhã)
    [F] Filtro Promoções / Full (especulativo)
    [I] Filtro Internacional
    [N] Filtro Envio Nacional
    [G] Filtro Frete grátis (especulativo)
    [O] Ordenar por (menu)
    [R] Faixa de preço (Mín/Máx)
    [L] Seguinte (paginação) – especulativo
    [K] Anterior (paginação) – especulativo
    [A] Adicionar ao carrinho (página do produto)
    [V] Favoritar produto (coração)
    [J] Continuar (carrinho/checkout, incl. \"Fazer pedido\")
)"  ; end Shopee

;---------------------------------------- Shift + keys ----------------------------------------------
; ----- Assignment policy: use Shift + <key> first. When all Shift slots in the sequence are consumed, continue with Ctrl + Alt + <key> in the same order.
; ----- You can have repeated keys, depending on the software.
; ----- Preferred key sequence (most important first): Y U I O P H J K L N M , . W E R T D F G C V B
; ----- Ctrl + Alt sequence (fallback, same order):    Y U I O P H J K L N M , . W E R T D F G C V B
; ----- Shift + D (Teams chat) -> Fold chat sections (🩶 grey)

; --- WhatsApp desktop -------------------------------------------------------
cheatSheets["WhatsApp"] := "
(
    WhatsApp (Shift)
    🎤 [V]Toggle [V]oice message
    🔍 [S][S]earch chats
    ↩️ [R][R]eply
    😀 [E][E]moji panel
    📬 [U]Toggle [U]nread filter
    💬 [F][F]ocus current chat
    ✅ [M][M]ark as read/unread
    📌 [P][P]in chat or unpin
)"  ; end WhatsApp

; --- Outlook main window ----------------------------------------------------
cheatSheets["OUTLOOK.EXE"] := "
(
    Outlook (Shift)
    📧 [G]Send to [G]eneral
    📰 [N]Send to [N]ewsletter
    📥 [I]Go to [I]nbox
    🥇 [J][J]ump to first mail
    ◧ [H]Toggle high [H] navigation pane
    📝 [S][S]ubject / Title
    👥 [T][T]o / Required
    📝 [B][B]ody (Subject → Body)
    🎯 [F][F]ocused / Other
    🔀 [K]Cycle bac[K]ward pane
    🔀 [L]Cyc[L]e forward pane
    📋 [M]Toggle Mail / Calendar
    📅 [W]eek view
    📅 M[o]nth view
    🪟 [P][P]op Out (Type 50000, Name Pop Out, LocalizedType button, Path {T:33,CN:rctrl_renwnd32}, {T:33}, {T:33}, {T:21}, {T:0, i:-1})
    
    📅 Meeting request (reading pane or popped-out invitation - same shortcuts)
    ✅ [A][A]ccept meeting invitation
    ❌ [D][D]ecline meeting silently (no email; confirmation first)
    📌 [Alt+F] Follow (updates from organizer)
    ❓ [T][T]entative (More options …) - when a meeting request is open, runs before [T]o / Required
    
    📅 Canceled meeting (organizer canceled — Remove event)
    🗑️ [E]Remove event (no confirmation)
    
    Outlook (Ctrl+Alt)
    📌 Ribbon actions select the Home tab first when needed (e.g. View or Help was active).
    🔎 [Ctrl+Alt+F] Search
    📮 [Ctrl+Alt+M] Mail view
    📅 [Ctrl+Alt+G] Calendar view
    📃 [Ctrl+Alt+L] Focus message list
    📖 [Ctrl+Alt+P] Focus reading pane
    
    ↩️ [Ctrl+Alt+R] Reply
    👥 [Ctrl+Alt+A] Reply all
    ➡️ [Ctrl+Alt+W] Forward
    🗑️ [Ctrl+Alt+D] Delete
    🗄️ [Ctrl+Alt+E] Archive
    ✅ [Ctrl+Alt+U] Read/Unread
    🏷️ [Ctrl+Alt+C] Categorize
    📁 [Ctrl+Alt+V] Move
    🧪 [Ctrl+Alt+I] Filter menu
    ↕️ [Ctrl+Alt+S] Sort menu
    
    🆕 [Ctrl+Alt+N] New (Calendar: New event / Mail: new message)
    🧭 [Ctrl+Alt+T] Today (Calendar)
)"  ; end Outlook

; --- Outlook Reminder window -------------------------------------------------
cheatSheets["OutlookReminder"] := "
(
    Outlook - Reminders (Shift)
    ⏰ [H]Snooze 1 [H]our
    ⏰ [F]Snooze [F]our hours
    ⏰ [T]Snooze 10 minu[T]es
    ⏰ [Y]Snooze 1 da[Y]
    ⏰ [W]Snooze 1 [W]eek
    ✅ [D][D]ismiss reminder (selected item)
    ❌ [X]Dismiss all reminders (confirm)
    🌐 [J][J]oin online (selected item)
)"  ; end Outlook Reminder

; --- Outlook Appointment window ---------------------------------------------
cheatSheets["OutlookAppointment"] := "
(
    Outlook - Appointment (Shift)
    💾 [S][S]ave / Send (current Send label; confirms the click landed)
    📅 [D]Start [D]ate (popover)
    🕐 [T]Start [T]ime (popover)
    🕐 [E][E]nd time (popover)
    ☑️ [A][A]ll-day toggle (popover)
    🔄 [C]Re[C]urring / Series (popover)
    🕒 [1]Time suggestion 1
    🕒 [2]Time suggestion 2
    
    📝 [I]T[I]tle field
    👥 [R][R]equired attendees
    📍 [O]L[o]cation / Add a room
    📝 [B][B]ody (main details)
    
    🎥 [M]Tea[M]s meeting
    🧬 [U]Series (recurring)
    📶 A[V]ailability (Free/Busy...)
    ⏰ Reminder (fre[Q]uency)
    🏷️ Cate[G]ory
    🔒 [P]rivate / Not private
    
    🗓️ Prev day [K] / Next day [L]
    🧭 [Y]Today
    📆 [F]Date header
    🧑‍🤝‍🧑 Sc[H]eduler / Scheduling assistant
    ⚙️ Optio[N]s (scheduler view)
    🌐 Time [Z]one
    ➕ [J]Add required attendee
    ➕ [Alt+O]Add optional attendee
    
    ↩️ [Backspace] Back (scheduler view)
    🧙 [W][W]izard (configure)
)"  ; end Outlook Appointment

; --- Outlook Message window ---------------------------------------------------
cheatSheets["OutlookMessage"] := "
(
    Outlook - Message (Shift)
    📅 Meeting invitation (same shortcuts as main Mail reading pane)
    ✅ [A][A]ccept meeting invitation
    ❌ [D][D]ecline meeting silently (no email; confirmation first)
    📌 [Alt+F] Follow (updates from organizer)
    ❓ [T][T]entative (More options …) - when a meeting request is open, runs before [T]o / Required
    📅 Canceled meeting (Remove event)
    🗑️ [E]Remove event (no confirmation)
    📝 [S][S]ubject / Title
    👥 [T][T]o / Required
    📝 [B][B]ody (Location → Body)
)"  ; end Outlook Message

; --- Microsoft Teams â€" meeting window --------------------------------------
cheatSheets["TeamsMeeting"] := "
(
    Teams - Meeting (Shift)
    💬 [C]Open [C]hat pane1
    ⛶ [M]aximize [M]eeting window
    👍 [R]eact / [R]eagir
    🎥 [J][J]oin now (camera + mic on)
    🔊 [A][A]udio settings
)"  ; end TeamsMeeting

; --- Microsoft Teams â€" chat window -----------------------------------------
cheatSheets["TeamsChat"] := "
(
    Teams - Chat (Shift)
    🔙 [K]Back (toolbar)
    ⏩ [L]Forward (toolbar)
    ↩️ [R][R]eply
    📬 [U]View all [U]nread items
    📌 [P][P]in chat
    ✏️ [E][E]dit message
    📎 [A][A]ttach file
    📜 [H][H]istory menu
    📬 [M][M]ark unread
    📌 [X]Unpin (e[X]it pin)
    📁 [C][C]ollapse all folders
    ℹ️ [I][I]nfo / Details panel
    🪟 [.]Detach chat (new [.]window)
    👥 [T][T]eam / Add participants
    📞 [V][V]ideo call
    🩶 [F][F]old chat sections
    👍 [Y] Like reaction
    ❤️ [G][G]ive heart reaction
    😂 [J][J]oke reaction (😂)
    
    --- Search Field (Top) ---
    🔍 [Alt+1]Select 1st search result (↓↓ Enter)
    🔍 [Alt+2]Select 2nd search result (↓↓↓ Enter)
    🔍 [Alt+3]Select 3rd search result (↓↓↓↓ Enter)
    🔍 [Alt+4]Select 4th search result (↓↓↓↓↓ Enter)
    🔍 [Alt+5]Select 5th search result (↓↓↓↓↓↓ Enter)
    
    --- Built-in Shortcuts ---
    Geral:
    [Ctrl + .] > Show keyboard shortcuts
    [Ctrl + E] > Open search
    [Ctrl + /] > Show commands
    [Ctrl + G] > Go to a chat or channel
    [Ctrl + N] > Start new chat
    [Ctrl + Shift + N] > Open a new chat
    [Ctrl + Shift + F] > Open filter
    [Ctrl + ,] > Open Settings
    [F1] > Open Help
    [Ctrl + =] > Zoom in
    [Ctrl + -] > Zoom out
    [Ctrl + 0] > Reset zoom level
    [Ctrl + O] > Open existing conversation in new window
    
    Navegação:
    [Ctrl + 1-9] > Open 1st-9th App in App Bar
    [Ctrl + L] > Move focus to left rail item
    [Ctrl + M] > Move focus to messages panel
    [Ctrl + Alt + T] > Move focus to top system notification
    [Alt + Left] > Back
    [Alt + Right] > Forward
    [Ctrl + H] > Open history menu
    [Ctrl + R] > Go to text box
    [Ctrl + Alt + Enter] > Focus on resizable divider
    [Ctrl + Shift + Enter] > Reset slots to default size
    [Win + Shift + Y] > Move focus to notification
    
    Redigir:
    [Ctrl + Shift + X] > Expand text box
    [Ctrl + Enter] > Send (expanded text box)
    [Alt + Shift + O] > Attach file (Upload from this device)
    [Shift + Enter] > Start new line
    [Ctrl + B] > Apply bold style
    [Ctrl + I] > Apply italic style
    [Ctrl + U] > Apply underline style
    [Alt + A] > Rewrite with Copilot
    [Alt + Shift + E] > Open video recorder
    [Ctrl + Alt + L] > Add a Loop paragraph
    [Ctrl + Shift + I] > Mark message as important
    [Ctrl + K] > Insert link
    [Ctrl + Alt + Shift + C] > Insert embedded code
    [Ctrl + Alt + Shift + B] > Insert code block
    
    Mensagens:
    [Alt + Q] > Collapse all conversation folders
    [Ctrl + J] > Go to last read/new message
    [Ctrl + Alt + R] > React to last message
    [Alt + P] > Activate/deactivate details panel
    [Alt + Shift + R] > Reply to last message
    [Alt + 1-9] > Open 1st-9th Tab in Chat Panel Header
    [Ctrl + Alt + Z] > Clear all filters
    [Ctrl + Alt + U] > View all unread items
    [Ctrl + Alt + B] > View all meeting items
    [Ctrl + Alt + C] > View all chat conversations
    [Ctrl + Alt + A] > View all channel conversations
    [Ctrl + F] > Search current Chat/Channel messages
    [Alt + T] > Open Threads List
)"  ; end TeamsChat

; --- Spotify ---------------------------------------------------------------
cheatSheets["Spotify.exe"] := "
(
    Spotify (Shift)
    🔗 [C][C]onnect to device
    ⛶ [F][F]ullscreen
    🔍 [S][S]earch
    📋 [P][P]laylists
    🎤 [A][A]rtists
    💿 [B]Al[B]ums
    🏠 [H][H]ome
    🎵 [N][N]ow Playing
    🎯 [M][M]ade For You
    🆕 [R]New [R]eleases
    📊 [X]E[X]plore Charts
    🎵 [V][V]iew (Now Playing)
    📚 [L][L]ibrary sidebar
    ⛶ [E][E]xpand Library
    🌊 [I][I]mmerse (header Play + fullscreen)
    🎤 [Y]L[Y]rics
    ⏯️ [T][T]oggle Play/Pause
)"  ; end Spotify

; --- OneNote ---------------------------------------------------------------
cheatSheets["ONENOTE.EXE"] := "
(
    OneNote (Shift)
    📈 [Y]Expand [Y]section
    📉 [U]Collapse ([U]nfold reverse)
    📉 [I]Collapse All ([I]nward)
    📈 [O][O]pen All (Expand)
    📝 [P]Select [P]aragraph (line + children)
    🗑️ [D][D]elete line and children
    🗑️ [S][S]ingle delete (keep children)
    🔍 [F][F]ind Advanced (with quotes)
)"  ; end OneNote

; --- Chrome general shortcuts ----------------------------------------------
cheatSheets["chrome.exe"] := "
(
    Chrome (Shift)
    🪟 [W]Pop current tab to new [W]indow
    📑 [Ctrl+Alt+D] [D]uplicate URL to new tab and jump to it (original keeps history)
    🏷️ [Ctrl+Alt+Y] [N]ame ChatGPT Window as "ChatGPT"
    ❌ [Ctrl+Alt+C] [C]ancel "Restore pages?" (bubble X if no Cancel); Ctrl+W only if a new tab opened
)"  ; end Chrome

; --- Google Maps (Chrome) ---------------------------------------------------
cheatSheets["Google Maps"] := "
(
    Google Maps (Shift)
    🔍 [S][S]earch box (place / query)
    📍 [L][L]at/long (copy coordinates to clipboard)
    📉 [C][C]ollapse side panel
    🖼️ [P][P]NG capture (clean map / Street View → Desktop)
)"  ; end Google Maps

; --- Chrome PDF Viewer ------------------------------------------------------
cheatSheets["Chrome PDF Viewer"] := "
(
    Chrome PDF Viewer (Shift)
    ⬇️ [D] [D]ownload PDF
    📏 [F] [F]it to page (zoom to fit)
    🔢 [P] [P]age number field (focus + select)
    🔄 [R] [R]efresh PDF (keep current page)
    🗂️ [T] [T]humbnails sidebar (toggle)
    🔲 [2] Two-page view ([2] pages)
    🎬 [E] Present mode (pr[E]sent)
)"  ; end Chrome PDF Viewer

; --- Cursor ------------------------------------------------------
cheatSheets["Cursor.exe"] := "
(
    Cursor
    
    === Ctrl (no other modifiers) ===
    🎯 [1] Remove clustering and focus on the code (ahk)
    📁 [2] Copy path — Explorer then Ctrl+2 (ahk)
    ⚡ [G]Kill terminal ([G]o away)
    📉 [Y]Fold all (tuck awa[Y])
    📈 [U] [U]nfold all
    📋 [O]Open Paste As... ([O]pen)
    📁 [H]Smart nav: Editor→Explorer / Explorer→Reveal (s[H]ow)
    🔲 [J]Select to Bracket (ad[J]acent)
    💬 [.] Toggle chat or agent
    🤖 [E] Maximize chat size — native Cursor (`workbench.action.maximizeChatSize`; user keybinding)
    📂 [R]File open [R]ecent
    🔍 [T]Go to [T]ype symbol in workspace
    💬 [N] [N]ew chat tab (replacing current)
    ➕ [Enter] [I]nsert line below
    🔍 [P]Open [P]roject
    💬 [;] Insert comment
    📝 [D]Duplicate selection to next find match
    🔍 [F] [F]ind
    ↩️ [Z]Undo (common [Z])
    📊 [B]Toggle [B]ar (primary sidebar)
    
    === Shift ===
    📉 [F][F]old (ahk)
    📈 [U][U]nfold (ahk)
    📄 [M][M]arkdown preview (cursor)
    🪟 [W][W]indow (move editor) (cursor)
    💻 [T][T]erminal (ahk)
    💻 [N][N]ew Terminal (ahk)
    📁 [E][E]xplorer (ahk)
    📄🪟 [K] Mar[K]down + window (ahk)
    ⌨️ [C][C]ommand palette (ahk)
    📈 [X] E[X]pand selection (ahk)
    ⚡ [S][S]ymbol in access view (cursor)
    💬 [H][H]istory (chat) (ahk)
    🖼️ [I][I]mage (paste) (cursor)
    🔍 [Q][Q]uery Search (ahk)
    🍞 [R]B[R]eadcrumbs menu (ahk)
    🌿 [D]Git section ([D]iff) (ahk)
    ❌ [Z]Close all editors (end [Z]one) (ahk)
    🤖 [A][A]I models switch (ahk)
    🧘 [Y]Zen mode (tranquilit[Y]) (cursor)
    ⬇️ [P][P]ull or Sync (Git) (ahk)
    ✅ [V]Commit (Git sa[V]e) (cursor)
    ⬆️ [B]Push (Git pu[B]lish) (cursor)
    ✅ [J] Quick commit — generic timestamp, commit + push (ahk)
    
    === Alt (ahk = AutoHotkey) ===
    📉 [x] Shri[X]nk selection (ahk)
    📉 [,] Classical Markdown Preview
    📉 [Y] Paste image to Markdown
    ⬇️ [U] Scroll AI feed to bottom (ahk-based)
    📋 [M] Quick shortcut menu (ahk)
    📌 [Q] Unpin current tab
    📌 [.] [P]in current tab
    📋 [I] Reveal in Explorer + copy file (ahk)
    📂 [H] Reveal in Explorer + open file (ahk)
    📤 [6] Share in OneDrive — Reveal + share link (ahk)
    📄 [R] Refresh preview
    📄 [E] File: Op[E]n File (ahk)
    📄 [F] File: New [F]ile
    📂 [O] File: New F[O]lder
    🔀 [W] Focus other side (compare editor)
    💾 [S][S]tash and Pull (Git) (ahk)
    
    === Ctrl+Shift ===
    📝 [Ctrl+Shift+L] Select all identical words ([L]ines)
    🐛 [Ctrl+Shift+D] [D]ebugging
    
    === Ctrl+Alt ===
    📄 [Ctrl+Alt+L] Markdown Preview Enhanced: Toggle Live Update
    📄 [Ctrl+Alt+T] Markdown Preview Enhanced: Toggle Scroll Sync
    ⬆️ [Ctrl+Alt+Up] Go to [P]arent Fold
    ⬅️ [Ctrl+Alt+Left] Go to sibling fold [P]revious
    ➡️ [Ctrl+Alt+Right] Go to sibling fold [N]ext
    ⬆️ [Ctrl+Alt+↑] Add cursor [A]bove
    ⬇️ [Ctrl+Alt+↓] Add cursor [B]elow
    
    === Alt+Shift ===
    ⬆️ [Shift+Alt+↑] [C]opy line Up
    ⬇️ [Shift+Alt+↓] [C]opy line Down
    
    === Alt (other chords) ===
    👁️ [Alt+F12] [P]eek Definition
    ⬆️ [Alt+↑] [M]ove line Up
    ⬇️ [Alt+↓] [M]ove line Down
    👆 [Alt+Click] [M]ulti-cursor by click
    🔄 [Alt+Z] Toggle word [W]rap
    ⬇️ [Alt+J] Jump to [N]ext review
    ⬆️ [Alt+K] [P]revious review (bac[K])
    
    === Function keys & misc ===
    ✏️ [F2] [R]ename symbol
    🔍 [F8] [N]avigate problems
    🗑️ [Shift+Delete] [D]elete line
)"  ; end Cursor

cheatSheets["Code.exe"] := "
(
    VS Code
    
    === Ctrl (no other modifiers) ===
    🎯 [1] Remove clustering and focus on the code (ahk)
    📁 [2] Copy path — Explorer then Ctrl+2 (ahk)
    ⚡ [G]Kill terminal ([G]o away)
    📉 [Y]Fold all (tuck awa[Y])
    📈 [U] [U]nfold all
    📋 [O]Open Paste As... ([O]pen)
    📁 [H]Smart nav: Editor→Explorer / Explorer→Reveal (s[H]ow)
    🔲 [J]Select to Bracket (ad[J]acent)
    💬 [.] Copilot Agent Modes
    🤖 [E] VS Code default behavior (Cursor custom maximize removed)
    📂 [R]File open [R]ecent
    🔍 [T]Go to [T]ype symbol in workspace
    💬 [N] Copilot chat session workflow (pending dedicated remap)
    ➕ [Enter] [I]nsert line below
    🔍 [P]VS Code quick open / project search
    💬 [;] Insert comment
    📝 [D]Duplicate selection to next find match
    🔍 [F] [F]ind
    ↩️ [Z]Undo (common [Z])
    📊 [B]Toggle [B]ar (primary sidebar)
    
    === Shift ===
    📉 [F][F]old (ahk)
    📈 [U][U]nfold (ahk)
    📄 [M][M]arkdown preview (VS Code migration pending)
    🪟 [W][W]indow (move editor) (VS Code migration pending)
    💻 [T][T]erminal (ahk)
    💻 [N][N]ew Terminal (ahk)
    📁 [E][E]xplorer (ahk)
    📄🪟 [K] Mar[K]down + window (ahk)
    ⌨️ [C][C]ommand palette (ahk)
    📈 [X] E[X]pand selection (ahk)
    ⚡ [S][S]ymbol in access view (VS Code migration pending)
    💬 [H][H]istory (chat) (ahk)
    🖼️ [I][I]mage (paste) (VS Code migration pending)
    🔍 [Q][Q]uery Search (ahk)
    🍞 [R]B[R]eadcrumbs menu (ahk)
    🌿 [D]Git section ([D]iff) (ahk)
    ❌ [Z]Close all editors (end [Z]one) (ahk)
    🤖 [A][A]I models switch (ahk)
    🧘 [Y]Zen mode (tranquilit[Y])
    ⬇️ [P][P]ull or Sync (Git) (ahk)
    ✅ [V]Commit (Git)
    ⬆️ [B]Push (Git)
    ✅ [J] Quick commit — generic timestamp, commit + push (ahk)
    📁 [L]Co[L]lapse all folders in Explorer (open + fold)
    
    === Alt (ahk = AutoHotkey) ===
    📉 [x] Shri[X]nk selection (ahk)
    📉 [,] Classical Markdown Preview
    📉 [Y] Paste image to Markdown
    ⬇️ [U] Scroll AI feed to bottom (ahk-based)
    📋 [M] Quick shortcut menu (ahk)
    ➕ [C] Add Context picker (VS Code chat) (ahk)
    📌 [Q] Unpin current tab
    📌 [.] [P]in current tab
    📋 [I] Reveal in Explorer + copy file (ahk)
    📂 [H] Reveal in Explorer + open file (ahk)
    📤 [6] Share in OneDrive — Reveal + share link (ahk)
    📄 [R] Refresh preview
    📄 [E] File: Op[E]n File (ahk)
    📄 [F] File: New [F]ile
    📂 [O] File: New F[O]lder
    🔀 [W] Focus other side (compare editor)
    💾 [S][S]tash and Pull (Git) (ahk)
    
    === Ctrl+Shift ===
    📝 [Ctrl+Shift+L] Select all identical words ([L]ines)
    🐛 [Ctrl+Shift+D] [D]ebugging
    
    === Ctrl+Alt ===
    📄 [Ctrl+Alt+L] Markdown Preview Enhanced: Toggle Live Update
    📄 [Ctrl+Alt+T] Markdown Preview Enhanced: Toggle Scroll Sync
    ⬆️ [Ctrl+Alt+Up] Go to [P]arent Fold
    ⬅️ [Ctrl+Alt+Left] Go to sibling fold [P]revious
    ➡️ [Ctrl+Alt+Right] Go to sibling fold [N]ext
    ⬆️ [Ctrl+Alt+↑] Add cursor [A]bove
    ⬇️ [Ctrl+Alt+↓] Add cursor [B]elow
    
    === Alt+Shift ===
    ⬆️ [Shift+Alt+↑] [C]opy line Up
    ⬇️ [Shift+Alt+↓] [C]opy line Down
    
    === Alt (other chords) ===
    👁️ [Alt+F12] [P]eek Definition
    ⬆️ [Alt+↑] [M]ove line Up
    ⬇️ [Alt+↓] [M]ove line Down
    👆 [Alt+Click] [M]ulti-cursor by click
    🔄 [Alt+Z] Toggle word [W]rap
    ⬇️ [Alt+J] Jump to [N]ext review
    ⬆️ [Alt+K] [P]revious review (bac[K])
    
    === Function keys & misc ===
    ✏️ [F2] [R]ename symbol
    🔍 [F8] [N]avigate problems
    🗑️ [Shift+Delete] [D]elete line
)"  ; end VS Code

; Antigravity IDE — VS Code family (same AHK gates as Code; AI chords use Code-family handlers)
cheatSheets["Antigravity IDE.exe"] := "
(
    Antigravity IDE
    
    === Ctrl (no other modifiers) ===
    🎯 [1] Remove clustering and focus on the code (ahk)
    📁 [2] Copy path — Explorer then Ctrl+2 (ahk)
    ⚡ [G]Kill terminal ([G]o away)
    📉 [Y]Fold all (tuck awa[Y])
    📈 [U] [U]nfold all
    📋 [O]Open Paste As... ([O]pen)
    📁 [H]Smart nav: Editor→Explorer / Explorer→Reveal (s[H]ow)
    🔲 [J]Select to Bracket (ad[J]acent)
    📂 [R]File open [R]ecent
    🔍 [T]Go to [T]ype symbol in workspace
    ➕ [Enter] [I]nsert line below
    🔍 [P]Quick open / project search
    💬 [;] Insert comment
    📝 [D]Duplicate selection to next find match
    🔍 [F] [F]ind
    ↩️ [Z]Undo (common [Z])
    📊 [B]Toggle [B]ar (primary sidebar)
    
    === Shift ===
    📉 [F][F]old (ahk)
    📈 [U][U]nfold (ahk)
    📄 [M][M]arkdown preview
    🪟 [W][W]indow (move editor)
    💻 [T][T]erminal (ahk)
    💻 [N][N]ew Terminal (ahk)
    📁 [E][E]xplorer (ahk)
    📄🪟 [K] Mar[K]down + window (ahk)
    ⌨️ [C][C]ommand palette (ahk)
    📈 [X] E[X]pand selection (ahk)
    ⚡ [S][S]ymbol in access view
    💬 [H][H]istory (Agent) (ahk)
    🖼️ [I][I]mage (paste)
    🔍 [Q][Q]uery Search (ahk)
    🍞 [R]B[R]eadcrumbs menu (ahk)
    🌿 [D]Git section ([D]iff) (ahk)
    ❌ [Z]Close all editors (end [Z]one) (ahk)
    🤖 [A][A]I models switch (ahk — Code-family)
    🧘 [Y]Zen mode (tranquilit[Y])
    ⬇️ [P][P]ull or Sync (Git) (ahk)
    ✅ [V]Commit (Git)
    ⬆️ [B]Push (Git)
    ✅ [J] Quick commit — generic timestamp, commit + push (ahk)
    📁 [L]Co[L]lapse all folders in Explorer (open + fold)
    ⬅️➡️ [Shift+Left/Right · Shift+Up/Down] Previous / Next AI answer — Agent pane (ahk)
    
    === Alt (ahk = AutoHotkey) ===
    📉 [x] Shri[X]nk selection (ahk)
    📉 [,] Classical Markdown Preview
    📉 [Y] Paste image to Markdown
    ⬇️ [U] Scroll Agent feed to bottom (ahk)
    📋 [M] Quick shortcut menu (ahk — Code-family)
    ➕ [C] Add Context picker (chat) (ahk — Code-family)
    📌 [Q] Unpin current tab
    📌 [.] [P]in current tab
    📋 [I] Reveal in Explorer + copy file (ahk)
    📂 [H] Reveal in Explorer + open file (ahk)
    📤 [6] Share in OneDrive — Reveal + share link (ahk)
    📄 [R] Refresh preview
    📄 [E] File: Op[E]n File (ahk)
    📄 [F] File: New [F]ile
    📂 [O] File: New F[O]lder
    🔀 [W] Focus other side (compare editor)
    💾 [S][S]tash and Pull (Git) (ahk)
    
    === Ctrl+Shift ===
    📝 [Ctrl+Shift+L] Select all identical words ([L]ines) — Ctrl+L is agent line-ref
    🐛 [Ctrl+Shift+D] [D]ebugging
    
    === Ctrl+Alt ===
    📄 [Ctrl+Alt+L] Markdown Preview Enhanced: Toggle Live Update
    📄 [Ctrl+Alt+T] Markdown Preview Enhanced: Toggle Scroll Sync
    ⬆️ [Ctrl+Alt+Up] Go to [P]arent Fold
    ⬅️ [Ctrl+Alt+Left] Go to sibling fold [P]revious
    ➡️ [Ctrl+Alt+Right] Go to sibling fold [N]ext
    ⬆️ [Ctrl+Alt+↑] Add cursor [A]bove
    ⬇️ [Ctrl+Alt+↓] Add cursor [B]elow
    
    === Alt+Shift ===
    ⬆️ [Shift+Alt+↑] [C]opy line Up
    ⬇️ [Shift+Alt+↓] [C]opy line Down
    
    === Alt (other chords) ===
    👁️ [Alt+F12] [P]eek Definition
    ⬆️ [Alt+↑] [M]ove line Up
    ⬇️ [Alt+↓] [M]ove line Down
    👆 [Alt+Click] [M]ulti-cursor by click
    🔄 [Alt+Z] Toggle word [W]rap
    ⬇️ [Alt+J] Jump to [N]ext review
    ⬆️ [Alt+K] [P]revious review (bac[K])
    
    === Function keys & misc ===
    ✏️ [F2] [R]ename symbol
    🔍 [F8] [N]avigate problems
    🗑️ [Shift+Delete] [D]elete line
)"  ; end Antigravity IDE

; Legacy Antigravity.exe process name → same sheet as Antigravity IDE.exe
cheatSheets["Antigravity.exe"] := cheatSheets["Antigravity IDE.exe"]

; --- Windows Explorer ------------------------------------------------------
cheatSheets["explorer.exe"] := "
(
    Explorer (Shift)
    📄 [F]Select first [F]ile
    🔍 [S][S]earch bar
    📍 [A][A]ddress bar
    🖥️ [D]Go to [D]esktop
    📁 [N][N]ew Folder²
    🔗 [H]Create s[H]ortcut wizard (paste URL/path)
    📋 [C][C]opy as path
    📤 [R]Sha[R]e file
    📌 [P][P]inned item (first in sidebar)
    📌 [L][L]ast item (sidebar)
    📦 [X] WinRAR e[X]tract here (personal); work: 7-Zip extract
    📦 [W] WinRAR add to archive / compact (personal); work: 7-Zip add to archive / compress
    🖼️ [B] Set as desktop [B]ackground (PT/EN locale-flexible)
    🚀 [G] Open folder — Anti[G]ravity (personal) / VS Code (work); new window each time
    💻 [T] Open Windows [T]erminal here — new window (selected folder / parent / current)
)"  ; end Explorer

; --- Microsoft Paint ------------------------------------------------------
cheatSheets["mspaint.exe"] := "
(
    MS Paint (Shift)
    📏 [R][R]esize and Skew (Ctrl+W)
    
    --- Common Shortcuts ---
    [Ctrl+N] > 📄 New
    [Ctrl+O] > 📂 Open
    [Ctrl+S] > 💾 Save
    [F12] > 💾 Save As
    [Ctrl+P] > 🖨️ Print
    [Ctrl+Z] > ↩️ Undo
    [Ctrl+Y] > ↪️ Redo
    [Ctrl+A] > 📄 Select all
    [Ctrl+C] > 📋 Copy
    [Ctrl+X] > ✂️ Cut
    [Ctrl+V] > 📋 Paste
    [Ctrl+W] > 📏 Resize and Skew
    [Ctrl+E] > ℹ️ Image properties
    [Ctrl+R] > 📏 Toggle rulers
    [Ctrl+G] > 🔲 Toggle gridlines
    [Ctrl+I] > 🔄 Invert colors
    [F11] > 🖥️ Fullscreen view
    [Ctrl++] > 🔍 Zoom in
    [Ctrl+-] > 🔍 Zoom outd
)"  ; end MS Paint

; --- ClipAngel -------------------------------------------------------------
cheatSheets["ClipAngel.exe"] := "
(
    ClipAngel (Shift)
    📋 [C][C]opy filtered content
    🔄 [T][T]oggle focus list/text
    🗑️ [D][D]elete all non-favorite
    🧹 [X]E[X]it filters (Clear)
    ⭐ [F]Mark as [F]avorite
    ⭐ [U][U]nmark as favorite
    ⭐ [R][R]emove all favorites (confirm → filter → select all → unmark)
    ✏️ [E][E]dit Text (F4)
    ✅ [O]Mark clip [O]K (copy, prepend "OK ", save, minimize & paste; keep favorite)
    💾 [S][S]ave as file
    🔗 [M][M]erge clips
    📥 [I][I]mport clips
    🖼️ [Y]Toggle all clips ↔ images onl[Y]
    🔁 [P]Constant [P]asting ↓ (delimiter; native Ctrl+Alt+B paste+previous; toggle stop)
    🔁 [B]Constant pasting ↑ ([B]ottom-up; delimiter; native Ctrl+Alt+V paste+next; toggle stop)
    ⌨️ [Esc] Minimize window
    📋 [Enter] Paste selected clip (retain favorite)
    ⭐ [Ctrl+Enter / Shift+Enter] Copy clip → unmark favorite → paste into prior app
    ⌨️ [Alt+1] Paste current item, then minimize
    ⌨️ [Alt+2] Down 1, paste, then minimize
    ⌨️ [Alt+3] Down 2, paste, then minimize
    ⌨️ [Alt+4] Down 3, paste, then minimize
    ⌨️ [Alt+5] Down 4, paste, then minimize
    📋 [Alt+Enter] Paste [F]ile (Clip menu)
    📋 [Ctrl+1] F10, Select All, Copy, then minimize
    📋 [Ctrl+2] Down 1, F10, Select All, Copy, then minimize
    📋 [Ctrl+3] Down 2, F10, Select All, Copy, then minimize
    📋 [Ctrl+4] Down 3, F10, Select All, Copy, then minimize
    📋 [Ctrl+5] Down 4, F10, Select All, Copy, then minimize
)"  ; end ClipAngel

; --- Figma -----------------------------------------------------------------
cheatSheets["Figma.exe"] := "
(
    Figma (Shift)
    👁️ [U]Toggle [U]I visibility
    🔍 [S][S]earch component
    ⬆️ [P]Select [P]arent
    🧩 [C]reate [C]omponent
    🔗 [D][D]etach instance
    📐 [A]dd [A]uto layout
    📐 [R][R]emove auto layout
    💡 [S][S]uggest auto layout
    📤 [E][E]xport
    🖼️ [C][C]opy as PNG
    ⚡ [A][A]ctions...
    ⬅️ [L]Align [L]eft
    ➡️ [R]Align [R]ight
    📏 [V]Distribute [V]ertical spacing
    🧹 [T][T]idy up
    ⬆️ [T]Align [T]op
    ⬇️ [B]Align [B]ottom
    ↔️ [H]Align center [H]orizontal
    ↕️ [V]Align center [V]ertical
    📏 [H]Distribute [H]orizontal spacing
)"  ; end Figma

; --- Gmail ---------------------------------------------------------------
cheatSheets["Gmail"] := "
(
    Gmail (Shift)
    📥 [I][I]nbox
    📰 [U][U]pdates
    💬 [F][F]orums
    📬 [R]Toggle [R]ead status
    📬 [E]Select all visible + mark r[E]ad + deselect
    ⬅️ [P][P]revious conversation
    ➡️ [N][N]ext conversation
    📦 [A][A]rchive conversation
    ✅ [S][S]elect conversation
    ↩️ [Y]Repl[Y]
    ↩️ [G]Reply to [G]roup (all)
    ➡️ [W]For[W]ard
    ⭐ [T]S[T]ar toggle
    🗑️ [D][D]elete
    🚫 [X]Spam (e[X]clude)
    ✍️ [C][C]ompose new email
    🔍 [Q][Q]uery mail (Search)
    📁 [M][M]ove to folder
    ⌨️ [H][H]elp (keyboard shortcuts)
    📬 [B]Inbox [B]utton
    
    --- Built-in Shortcuts (Windows) ---
    
    Compose & chat:
    [p] > Previous message in an open conversation
    [n] > Next message in an open conversation
    [Shift + Esc] > Focus main window
    [Esc] > Focus latest chat or compose
    [Ctrl + .] > Advance to the next chat or compose
    [Ctrl + ,] > Advance to previous chat or compose
    [Ctrl + Enter] > Send
    [Ctrl + Shift + c] > Add cc recipients
    [Ctrl + Shift + b] > Add bcc recipients
    [Ctrl + Shift + f] > Access custom from
    [Ctrl + k] > Insert a link
    [Ctrl + m] > Open spelling suggestions
    
    Formatting text:
    [Ctrl + Shift + 5] > Previous font
    [Ctrl + Shift + 6] > Next font
    [Ctrl + Shift + -] > Decrease text size
    [Ctrl + Shift + +] > Increase text size
    [Ctrl + b] > Bold
    [Ctrl + i] > Italics
    [Ctrl + u] > Underline
    [Ctrl + Shift + 7] > Numbered list
    [Ctrl + Shift + 8] > Bulleted list
    [Ctrl + Shift + 9] > Quote
    [Ctrl + []] > Indent less
    [Ctrl + ]] > Indent more
    [Ctrl + Shift + l] > Align left
    [Ctrl + Shift + e] > Align center
    [Ctrl + Shift + r] > Align right
    [Ctrl + \] > Remove formatting
    
    Actions (shortcuts on):
    [,] > Move focus to toolbar
    [x] > Select conversation
    [s] > Toggle star/rotate among superstars
    [e] > Archive
    [m] > Mute conversation
    [!] > Report as spam
    [#] > Delete
    [r] > Reply
    [Shift + r] > Reply in a new window
    [a] > Reply all
    [Shift + a] > Reply all in a new window
    [f] > Forward
    [Shift + f] > Forward in a new window
    [Shift + n] > Update conversation
    [] or []] > Archive conversation and go previous/next
    [z] > Undo last action
    [Shift + i] > Mark as read
    [Shift + u] > Mark as unread
    [_] > Mark unread from the selected message
    [+ or =] > Mark as important
    [-] > Mark as not important
    [b] > Snooze (not available in classic Gmail)
    [;] > Expand entire conversation
    [:] > Collapse entire conversation
    [Shift + t] > Add conversation to Tasks
    
    Jumping (shortcuts on):
    [g + i] > Go to Inbox
    [g + s] > Go to Starred conversations
    [g + b] > Go to Snoozed conversations
    [g + t] > Go to Sent messages
    [g + d] > Go to Drafts
    [g + a] > Go to All mail
    [Ctrl + Alt + ,] > Switch to left sidebar (Calendar/Keep/Tasks)
    [Ctrl + Alt + .] > Switch to right (back to inbox)
    [g + k] > Go to Tasks
    [g + l] > Go to label
    
    Threadlist selection (shortcuts on):
    [* + a] > Select all conversations
    [* + n] > Deselect all conversations
    [* + r] > Select read conversations
    [* + u] > Select unread conversations
    [* + s] > Select starred conversations
    [* + t] > Select unstarred conversations
    
    Navigation (shortcuts on):
    [g + n] > Go to next page
    [g + p] > Go to previous page
    [u] > Back to threadlist
    [k] > Newer conversation
    [j] > Older conversation
    [o or Enter] > Open conversation
    [`] > Go to next Inbox section
    [~] > Go to previous Inbox section
    
    Application (shortcuts on):
    [c] > Compose
    [d] > Compose in a new tab
    [/] > Search mail
    [q] > Search chat contacts
    [.] > Open ""more actions"" menu
    [v] > Open ""move to"" menu
    [l] > Open ""label as"" menu
    [?] > Open keyboard shortcut help
)"  ; end Gmail

; --- Google Keep ---------------------------------------------------------------
cheatSheets["Google Keep"] := "
(
    Google Keep (Shift)
    🔍 [S][S]earch and select Note
    📋 [M]Toggle [M]ain menu
)"  ; end Google Keep

; --- File Dialog ---------------------------------------------------------------
cheatSheets["FileDialog"] := "
(
    File Dialog (Shift)
    📄 [F]Select first [F]ile
    🔍 [S][S]earch bar
    📍 [A][A]ddress bar
    🖥️ [D]Go to [D]esktop
    📁 [N][N]ew Folder
    📌 [P][P]inned item (first in sidebar)
    💻 [T][T]his PC (sidebar)
    📝 [M]File na[M]e field
    💾 [U]Save CSV [U]TF-8
    📥 [I][I]mport CSV (Load or PQ Close & Load → format → shade)
    ✅ [O][O]pen/Save button
    ❌ [C][C]ancel button
)"

; --- Settings Window -------------------------------------------------
cheatSheets["Settings"] := "(Settings (Shift))`r`n🔊 [V]Set input [V]olume to 100%"

; --- Command Palette -------------------------------------------------
cheatSheets["Command Palette"] := "
(
    Command Palette (Shift)
    ⌨️ [Ctrl+H] Reveal in file explorer
    ⌨️ [C][C]opy file Path
    ⌨️ [B]Go [H]ome
    ⌨️ [S]Precise [S]earch
    ⌨️ [I][I]nsert Favorite (Add)
    ⌨️ [D][E]xclude Favorite
    ✏️ [E][E]dit Favorite
    📌 [P]Toggle [P]in to home
    🌐 [Enter] Open web bookmark in new Chrome window
    ⌨️ [Ctrl+1] [S]elect current item
    ⌨️ [Ctrl+2] [M]ove down once and select
    ⌨️ [Ctrl+3] [M]ove down twice and select
    ⌨️ [Ctrl+4] [M]ove down three times and select
    ⌨️ [Ctrl+5] [M]ove down four times and select
    ⌨️ [Ctrl+6] [M]ove down five times and select
    ⌨️ [Alt+1] [S]elect current item
    ⌨️ [Alt+2] [M]ove down once and select
    ⌨️ [Alt+3] [M]ove down twice and select
    ⌨️ [Alt+4] [M]ove down three times and select
    ⌨️ [Alt+5] [M]ove down four times and select
)"

; --- Excel ------------------------------------------------------------
cheatSheets["EXCEL.EXE"] := "
(
    Excel (Shift)
    ⚪ [W]Select [W]hite Color
    ✏️ [E]Enable [E]diting
    📥 [I][I]mport CSV (From Text/CSV → format → shade → auto [N] fit window → save UTF-8)
    📊 [C][C]SV to columns (semicolon delimited)
    📐 [N]Cycle layout pillars (Balanced·Scan·Narrative·Reference·Titles·Triage·Immersive)
    🌐 [L]Open cell [L]ink in new Chrome
    🔢 [F][F]ill series down to last table/used row (confirm · may clear undo)
    📐 [O][O]rganize (select all · center · font 11)
    🔍 [R][R]ead active cell (dark modal · Esc / Shift+R closes)
)"

; --- PowerPoint --------------------------------------------------------
cheatSheets["POWERPNT.EXE"] := "
(
    PowerPoint (Shift)
    📄 [P]Save as [P]DF on Desktop (COM)
    🔍 [O]F[O]cus current slide (windowed From Current ↔ Esc)
    🔍 [Z]oom slide to window (center + fill)
    🎯 [C]enter on slide (center + middle)
    ⬅️ [L]Align [L]eft
    ➡️ [R]Align [R]ight
    ⬆️ [T]Align [T]op
    ⬇️ [B]Align [B]ottom
    ↔️ [H]Align center [H]orizontal
    ↕️ [V]Align center [V]ertical
    📏 [D][D]istribute horizontal
    📏 [Y]Distribute verticall[Y]
    🔗 [G][G]roup
    🔓 [U][U]ngroup
    ⬆️ [F]Bring to [F]ront
    ⬇️ [K]Send to bac[K]
    ☝️ [E]Bring forward (on[E] step)
    👇 [W]Send back[W]ard
    📋 [Q]Duplicate (clo[Q]ne)
)"
; --- Power BI ------------------------------------------------------------
cheatSheets["Power BI"] := "
(
    Power BI (Shift)
    📊 [I]Report v[I]ew
    📊 [O]Table view ([O]verview)
    📋 [Z]Copy cell Val
    📊 [P]Model view ([P]lan)
    📊 [C]Get data ([C]onnect)
    📊 [T][T]ransform Data
    📊 [U][U]pdate (Close and Apply)
    📊 [E]New M[E]asure
    🔄 [Y]Refresh (read[Y])
    📤 [Q][Q]uick Publish
    📊 [H]Build visual ([H]andle)
    📊 [J]Format visual (ad[J]ust)
    ⬆️ [B][B]ring forward
    ⬇️ [D]Sen[D] backward
    📐 [K]Keep [A]lign straight
    📄 [V]Fit to Page ([V]iew)
    🎨 [M]Format painter ([M]atch format)
    🔗 [N]Group visuals (Groupi[N]g)
    🖱️ [A][A]ll pages button
    ➕ [W]Ne[W] Page
    📕 [F]Close All Drawers ([F]old)
    📖 [G]Open All Drawers (un[G]roup)
    📁 [R]Collapse Fields ([R]educe)
    🔍 [S][S]earch edit field
    ✅ [L]Confirm moda[L] button (OK)
    ❌ [X]Cancel/E[X]it modal button
)"

; --- UIA Tree Inspector -------------------------------------------------
cheatSheets["UIATreeInspector"] :=
"(UIA Tree Inspector (Shift))`r`n🔄 [R][R]efresh List`r`n🔍 [F]ocus [F]ilter field`r`n🔍 [S]elect [S]earch tree item`r`n📋 [C]Copy full UI tree"
cheatSheets["handy.exe"] :=
"(Handy)`r`nGeneral`r`nLanguage`r`nModel`r`nAdvanced`r`nAdd a word`r`nHistory`r`nPlay`r`nRe-transcribe`r`nCopy transcription"
cheatSheets["M365 Copilot"] := "(Microsoft 365 Copilot)`r`nStop generating`r`nMessage Copilot`r`nSend"
cheatSheets["Peek"] := "(Peek)`r`nPage view`r`nTwo page"
; --- SettleUp Shortcuts -----------------------------------------------------
cheatSheets["Settle Up"] := "
(
    Settle Up (Shift)
    ➕ [A][A]dd Transaction
    📝 [N]Focus expense [N]ame field
    💰 [V]Focus expense [V]alue field
)"

; --- Miro Shortcuts -----------------------------------------------------
cheatSheets["Miro"] := "
(
    Miro (Shift)
    📋 [F][F]rame List
    🔗 [G][G]roup
    🔗 [U][U]ngroup
    🔒 [L][L]ock/Unlock
    🔗 [K]Add/Edit Lin[K]
    ❌ [X]Close sidebar (e[X]it)
    --- Built-in Shortcuts (Windows) ---
    Tools:
    [V / H] > Select tool / Hand
    [T] > Text
    [N] > Sticky notes
    [S] > Shapes
    [R] > Rectangle
    [O] > Oval
    [L] > Connection line / Arrow
    [D] > Card
    [P] > Pen
    [E] > Eraser
    [C] > Comment
    [F] > Frame
    [M] > Minimap
    [Ctrl + K] > Command palette
    [Enter (bulk)] > New sticky note
    [Esc (bulk)] > Exit sticky note bulk mode
    [Ctrl + Shift + Enter] > Open card panel
    [Shift + C] > Show/hide comments
    
    General:
    [Ctrl + C / Ctrl + V] > Copy / Paste
    [Ctrl + X] > Cut
    [Ctrl + D] > Duplicate
    [Alt + drag] > Duplicate by drag
    Alt + â†â†’â†‘â†“        â†’  Duplicate horizontally/vertically
    [Ctrl + click] > Select multiple
    [Ctrl + A] > Select all
    [Enter] > Edit selected
    [Esc] > Deselect / quit edit
    [Backspace] > Delete
    [Ctrl + G] > Group
    [Ctrl + Shift + G] > Ungroup
    [Ctrl + Shift + L] > Lock / Unlock
    [Ctrl + Shift + P] > Protected lock / Unprotected lock
    [PgUp] > Bring to front
    [Shift + PgUp] > Bring forward
    [PgDn] > Send to back
    [Shift + PgDn] > Send backward
    [Ctrl + Shift + K] > Create board in new tab
    [Alt + Ctrl + K] > Add/Edit link to object
    [Ctrl + Backspace] > Clear object contents
    
    Navigation:
    â†â†'â†'              â†'  Move items/canvas
    [Ctrl + +] > Zoom in
    [Ctrl + -] > Zoom out
    [Ctrl + 0] > Zoom to 100%
    [Alt + 1] > Zoom to fit
    [Alt + 2] > Zoom to selected item
    [Space + drag] > Move canvas
    [G] > Toggle grid
    [Ctrl + F] > Search
    
    Text: 
    [Ctrl + B] > Bold
    [Ctrl + I] > Italic
    [Ctrl + U] > Underline
    
    Board navigation:
    [Tab] > Move forwards through objects (TL > BR)
    [Shift + Tab] > Move backwards through objects (TL > BR)
    Ctrl + â†'/+â†"/â†/â†'    â†'  Move through board objects
    [Ctrl + Shift + ↓/↑] > Move in/out of container (e.g., frame)
    [Esc] > Back to menu
    [Enter] > Edit an object
    [Esc] > Stop editing an object
    
    Toolbar navigation:
    [Tab / Shift + Tab] > Move between toolbars
    [Arrow keys] > Move between toolbar items
    [Enter / Space] > Activate a menu item
    
    Desktop app:
    [Ctrl + R] > Reload the tab
    [Ctrl + W] > Close the tab
    [Ctrl + Q] > Exit the app
    [Ctrl + Shift + L] > Copy board link
)"

; --- Tasks (localhost :8766; Chrome title "Tasks" or "Tasks · …") ----------
cheatSheets["Tasks"] := "
(
    Tasks
    Overlay Win+Alt+Shift+A. Tab title always starts with Tasks (e.g. Tasks · Habits).
    
    === Function keys & misc ===
    ⬆️ [Up] Previous item
    ⬇️ [Down] Next item
    ⬆️ [Shift+Up] Move selected project, section, or task up (clear search/filter first)
    ⬇️ [Shift+Down] Move selected project, section, or task down
    ⬅️ [Left] Collapse, or move to parent
    ➡️ [Right] Expand, or move into first child
    🏠 [Home] First visible item
    🔚 [End] Last visible item
    🔤 [a-z 0-9] Jump to next title starting with that character
    ⏎ [Enter] Edit selected project, section, or task (not General)
    🗑️ [Delete] Delete selected project, section, or task (not General). Deleting a section also deletes the tasks inside it
    🏠 [Esc] Close overlay first (inline field, image, Info, modal)
    🏠 [Esc] Exit project focus (Shift+Z), then clear selection
    🏠 [Esc] Clear selection — stay on Work/Personal/Habits focus (search + emoji filter stay)
    🏠 [Esc][Esc] Home — env default column (Work or Personal); clear search (400 ms = AI_QD_DOUBLE_TAP_MS / ZMK)
    🏠 [Esc] Info form — back to list
    🏠 [Esc] Info list — close and keep dashboard selection and category filter
    ⬆️ [Up] Info list — previous info
    ⬇️ [Down] Info list — next info
    🏠 [Home] / [Ctrl+Home] Info list — first info
    🔚 [End] / [Ctrl+End] / [Ctrl+F] Info list — last info
    🔤 [a-z 0-9] Info list — jump to next info whose first word starts with that character
    ⬆️ [Shift+Up] Info list — move highlighted info up
    ⬇️ [Shift+Down] Info list — move highlighted info down
    ⏎ [Enter / Shift+E] Info list — edit highlighted info
    ➕ [Shift+A] Info list — add info
    🔗 [Shift+Enter / Ctrl+Enter] Info list — open highlighted info link
    📋 [Ctrl+C] Info list — copy highlighted info point
    📋 [Ctrl+V] A copied or cut task pastes into the selected project or section, even when the clipboard holds an image. Otherwise a clipboard image or text becomes an info point on the selected task or project, or in the open info list. A copied info point pastes as a full row. A selected section does not receive images.
    🗑️ [Delete] Info list — delete highlighted info
    🗂️ [Shift+B] Info list — toggle list / bento layout
    ⛶ [Shift+F] Info list — toggle fullscreen
    🏷️ [Shift+K] Info list — assign category (pick existing or create new)
    ⏎ [Enter] Category picker — select highlighted / first match
    ➕ [Shift+Enter] Category picker — create new (uses typed text if any)
    ⬆️⬇️ [Up/Down] Category picker — move highlight
    1️⃣ [Shift+1] Info list — show all (clear category filter)
    2️⃣ [Shift+2–9] Info list — filter by category pill
    ⋯ [Shift+0] Info list — more categories picker
    ⬅️ [Backspace] Step back when focus is not in a text field
    ⬅️ [Shift+Backspace] Step back while typing (search, modal, inline create)
    
    === Ctrl ===
    💾 [Enter] Save open form (info, task, project, section) or inline create field
    🔗 [Enter] Info list — open highlighted info link
    📋 [C] Copy selected or hovered task
    ✂️ [X] Cut selected or hovered task (paste moves it; close Info first)
    📋 [V] Copied or cut task → selected project or section, even if the clipboard holds an image. Otherwise clipboard image or text → info on the selected task or project (a section does not receive it).
    
    === Shift ===
    💼 [1] Work column only (toggle)
    👤 [2] Personal column only (toggle)
    🔁 [3] Habits column only (toggle)
    🛒 [4] Groceries view — Mercado Livre & Grocery Store (toggle)
    🗂️ [5] All three columns (Personal, Work, Habits)
    🎯 [Z] Focus selected project — sections as bento (toggle)
    Default column follows environment (work PC → Work, personal → Personal); Esc Esc returns there
    🎯 [J] First search hit, or first item in the other of Personal/Work
    ➕ [A] Inline new task if a column or project is in context; otherwise inline new project
    📁 [P] Inline new project
    📑 [B] Inline new section (select a project, section, or task first)
    ✅ [C] Mark hovered or selected task done (not habits)
    ➡️ [D] Copy selected habit into Personal · General
    📝 [N] Open Info for the selected project or task
    📄 [X] JSON — selected task (info points included), the selected section only, or the whole project when the project is selected
    ✅ [K] Convert to Task prompt — copy for the hovered or selected project (or section); pins TARGET PROJECT for TASK_PACK import
    🖼️ [H] Project icon — open Commons picker and auto-suggest top 5
    🖼️ [V] Paste clipboard image as an info point on the selected task or project, or in the Info window (not onto a section)
    📂 [E] Expand all projects and sections, or collapse all projects
    🧹 [F] Clear emoji filter
    ⚡ [T] Important — tag hovered or selected task, or filter the list if none targeted
    ⏳ [Q] Waiting — tag hovered or selected task, or filter if none targeted
    🔲 [G] General — tag hovered or selected task, or filter if none targeted
    ❓ [U] Doubt — DOUBT badge on the hovered or selected task (click the badge to clear), or filter if no task is targeted
    ⚡ [I] Important on the hovered or selected task only (does not filter)
    
    === Alt ===
    🔍 [S] Show search field (toggle; Esc closes when empty)
    📄 [G] Open personal tasks on GitHub (main/punctual.md); habits at main/habits.md (#!+9 1× writes both under tasks/output in scripts; never work)
    ⚡ [Shift+T] Important (⚡) from Personal, Work, and Habits together (toggle; restores the previous column)
)"

; --- Tasks · Habits (dynamic body built from habit_categories.csv + Tasks sheet) ---
cheatSheets["Tasks · Habits"] := "Tasks · Habits"

; --- Groceries (localhost :8766; Chrome title "Tasks · Groceries") ----------
cheatSheets["Groceries"] := "
(
    Groceries
    Overlay Win+Alt+Shift+A. Open from Tasks with Shift+4. Always starts in Short view with one store at a time.

    === Views & Navigation ===
    👁️ [Shift+V] Toggle Short ↔ Extended view
    🏪 [Shift+G] Toggle Mercado Livre ↔ Grocery Store (one store at a time)
    💼 [Shift+1] Work · 👤 [Shift+2] Personal · 🔁 [Shift+3] Habits · 🗂️ [Shift+5] All columns
    🛒 [Shift+4] Leave Groceries view (toggle)
    🏠 [Esc] Close modal / search bar, or return to default Tasks column

    === Groceries Shortcuts ===
    ↕️ [Shift+S] Toggle brand sort (Health ↓ ↔ Default)
    🩺 [Shift+M] Open Guide, Legend & Health Score Method modal
    ✨ [Shift+D] Open Healthy & Yummy Item Discovery modal (tailored picks + add to catalog)
    ➕ [Shift+A] Add grocery item
    📋 [Shift+K] Copy Groceries AI prompt + current catalog
    📂 [Shift+E] Expand/collapse recurrence sections (Extended view)
    🔍 [Alt+S] Search grocery items & brands (Esc closes when empty)
    💾 [Ctrl+Enter] Save open item or brand form

    === Mouse & Updates ===
    🛒 Short view: click item icon → toggle blue-bordered highlighted brand in Cart · hover to enlarge & see name
    📋 Cart icon / row click → copy item + brand search string & cross out (click ✓ to uncross)
    🎨 Extended view: click ○/● to pick blue-bordered highlighted brand · ♥ = healthiest · click price to edit · click score badge for breakdown
    🤖 AI updates: Utility Prompts [b] → Import Management [G] (GROCERY_PACK.txt) · Utility Push [G] to persist
)"

; --- Memory Palace (localhost :8767, Chrome title Memory Palace) ----------
cheatSheets["Memory Palace"] := "
(
    Memory Palace
    Overlay Win+Alt+Shift+A. Open: Utility [N] or Win+Alt+Shift+D hold. Packs / quick image: Import Management (#!+X / Utility [J] → [P]/[L]/[Q]).
    
    === Navigation ===
    🏠 [Esc] Close study switcher / palace overlay / leave Browse / return to Practice
    📚 [Shift+S] Open study switcher (type first letter to focus · Enter confirms)
    🔁 [Shift+P] Toggle Practice ↔ Plans
    📁 [Shift+J] Toggle Practice ↔ Projects
    ⬇️ [Shift+N] First empty task in the phases (skips done, for-later, and backlog)
    ⬆️ [Shift+Up] Move the phase in view up and renumber (↑ on the phase)
    ⬇️ [Shift+Down] Move the phase in view down and renumber (↓ on the phase)
    🎬 [Shift+E] Entertainment topics
    🖼 [Shift+I] Image backlog (ordered study snapshots)
    🆕 [Shift+L] Open latest palace for the selected study
    📖 [Shift+M] Method
    🏆 [Shift+T] / [Alt+W] Trophy Hall (view or remove trophies)
    🎭 [Alt+C] Characters (PAO catalog & CRUD)
    🗂 [Shift+B] Browse
    ▶ [Shift+Y] YouTube playlists (letter jumps to a title; Enter opens a new window)
    🔗 [Shift+1] Links (study video / article / favorite)
    ❓ [Shift+H] Help (glossary · Practice / Plans GitHub)
    
    === Study switcher (Shift+S) ===
    🔤 [a-z] Focus study by first letter (press again to cycle matches)
    ⬆️⬇️⬅️➡️ Arrows move highlight
    ⏎ [Enter] / [Space] Confirm study → switch study (latest palace or Plans)
    ⎋ [Esc] Close study switcher
    
    === Search ===
    🔍 [Alt+S] Focus Knowledge Atom search
    ⏎ [Enter] (while search results open) Select first match → open palace
    
    === Practice grid ===
    ☑ [Ctrl+Click] Toggle palace selection (does not open)
    🗑 [Delete] Delete selected palace(s)
    
    === Story Reduction ===
    ✂️ [Shift+R] Toggle Story Reduction (Practice overview or palace overlay)
    🟧 Drag overlay beasts into Delete (REMOVE) or Merge groups (SMASH · max 4)
    📋 Generate Prompt — context (README · characters · bestiary · prior study) + filled story-reduction prompt
    
    === Ask ===
    ❓ [Shift+Q] Toggle Ask (Practice overview or palace overlay)
    🟧 Drag knowledge atoms into the panel (the list stays when you change palaces)
    📋 Generate Prompt — copies the atoms and your question, pastes them into the open AI companion, and sends
    
    === Study links (anywhere in the app) ===
    🎬 [Shift+V] Open stored video in Chrome (new window)
    📄 [Shift+A] Open stored article in Chrome (new window)
    ⭐ [Shift+F] Open stored favorite in Chrome (new window)
    🎬 [Alt+V] Set video from clipboard
    📄 [Alt+A] Set article from clipboard
    ⭐ [Alt+F] Set favorite from clipboard
    
    === Entertainment (Shift+E) ===
    ➡️ [→] Expand a topic, or step into the first item inside it
    ⬅️ [←] Collapse a topic, or step back to its parent
    ⬆️⬇️ [↑] [↓] Move through visible rows
    🔤 Type a letter to jump to the next visible title (The / A / An are skipped; keep typing to narrow)
    🖱 Click a title to mark it watched, click again to clear it
    🔢 Click 1–10 to score a title and mark it watched; click the same number to clear the score
    📋 [Ctrl+C] Copy the selected title
    ➕ Add topic / Add inside / Edit / Delete on the selected row
    🏠 [Esc] Cancel an edit, or return to Practice
    🎬 [Shift+E] Return to Practice
    
    === Projects (Shift+J) ===
    ⬅️➡️ [Shift+←] / [Shift+→] Previous / next activity (1.1 → 1.1.1 → 1.1.2 → …)
    ☑ [Space] Toggle focused step or sub-activity checkbox
    🤖 [Shift+Q] Stage focused step context in AI companion composer (no send — ready for your question)
    🧭 [Shift+R] Copy repo reference for focused step to clipboard (for agentic AIs — paste manually & add question)
    📁 [Shift+J] Return to Practice
    
    === Palace overlay ===
    🖼 [Shift+Z] Toggle snapshot full-screen
    📝 [Shift+D] Toggle Quote & Story (default = Concept only)
    📋 [Shift+C] Toggle image generation, then send compose prompt plus the newest Desktop image
    🎁 [Shift+G] Find a relic themed to this palace
    ⬅️ [←] Older palace
    ➡️ [→] Newer palace
    🏠 [Esc] Exit full-screen first, then close overlay
)"

; --- Finance (AHK menu + Chrome cockpit :8765, title "Finance cockpit") ------
cheatSheets["Finance"] := "
(
    Finance
    Overlay Win+Alt+Shift+A. Menu: Utility [F] or Win+Alt+Shift+D twice. Cockpit tab title is Finance cockpit.
    
    === Menu ===
    📊 [D] Dashboard (cockpit in Chrome)
    💸 [T] Transactions
    🏦 [A] Accounts
    💳 [C] Credit cards
    📈 [B] Budgets
    🎯 [G] Goals
    🔁 [L] Recurring bills
    🏷️ [K] Categories
    ⚙️ [S] Settings
    ⬅️ [Backspace] Utility Shortcuts
    🏠 [Esc] Close
    
    === Lists ===
    ➕ [Shift+A] Add (on Categories, Shift+A is All — add is Shift+I)
    ✏️ [Shift+E] Edit the selected row
    🗑️ [Delete] Delete the selected row
    ⬅️ [Backspace] Main menu
    🏠 [Esc] Main menu (Transactions: Esc closes the category filter first)
    
    === Transactions ===
    📋 [Shift+G] All
    💸 [Shift+X] Expenses
    💳 [Shift+C] Card
    💰 [Shift+N] Income
    🔁 [Shift+T] Transfers
    🔍 [Shift+F] Category filter (first letters, Esc closes)
    ⬅️ [,] Previous month
    ➡️ [.] Next month
    
    === Accounts ===
    ⚖️ [Shift+J] Adjust balance
    ⭐ [Shift+R] Set primary
    
    === Credit cards ===
    💳 [Shift+P] Pay the selected card
    ⭐ [Shift+R] Set primary
    
    === Budgets ===
    ⬅️ [,] Previous month
    ➡️ [.] Next month
    
    === Categories ===
    📋 [Shift+A] All
    💸 [Shift+X] Expense
    💰 [Shift+N] Income
    ➕ [Shift+I] Add
    
    === Goals ===
    1️⃣ [1] Sort by name
    2️⃣ [2] Sort by date
    3️⃣ [3] Sort by percent
    
    === Settings ===
    🔄 [Shift+R] Rebuild balances
    ⬅️ [Backspace] Main menu
    🏠 [Esc] Main menu
    
    === Cockpit ===
    ⬅️ [Backspace] Leave a category chart and return to the dashboard
)"

; --- Career cockpit (localhost :8770; Chrome titles below) --------------------
cheatSheets["Career"] := "
(
    Career cockpit
    Overlay Win+Alt+Shift+A. Local server :8770 (openings · portals · companies · profile · people · advice · help · Hiring 2026).
    
    === Navigation (not typing) ===
    🏠 [Shift+G] Job openings (home)
    🌐 [Shift+J] Job portals
    🏢 [Shift+C] Target companies (on openings: open selected company careers portal instead)
    👤 [Shift+P] Career profile
    👥 [Shift+O] People
    💡 [Shift+A] Career advice
    ❔ [Shift+H] Keyboard shortcuts help
    🏠 [Esc] Close modal, then clear search, then clear filters, then openings home (openings stop after filters)
    
    === Search & filters ===
    🔍 [Alt+S] Show / hide search (profile map filters; closing search focuses first card)
    🎛️ [Alt+F] Filters ↔ cards / fields (portals · companies · profile)
    🎛️ [Alt+Shift+F] Filters ↔ cards (openings; Alt+F is the form prompt there)
    🗂️ [Alt+Shift+K] Collapse / expand filter bar
    ⬅️➡️⬆️⬇️ Move between cards, or filter chips when a filter is focused
    🔤 [A–Z] [0–9] Jump by first letter (cards or filter chips)
    
    === Language & profile display ===
    🇧🇷 [Shift+1] Portuguese field values
    🇺🇸 [Shift+2] English field values
    🔀 [Shift+0] Show both languages
    📝 [Shift+D] Summary / detail (profile)
    📦 [Shift+E] Collapse / expand all profile sections
    🏠 [Home] First card / record (openings · portals · companies · profile)
    🎓 [Alt+Shift+U] Jump to first Education field
    💼 [Alt+Shift+X] Jump to first Experience field
    📌 [Alt+M] Pin / unpin the focused profile record
    
    === Openings ===
    ➕ [Alt+N] Add opening
    📋 [Alt+R] Generate openings prompt and send it. Import box opens after the send. Keeps every IT title.
    📥 [Alt+Shift+R] Bulk paste unstructured multi-company openings (LinkedIn / mixed text) from anywhere in Career Cockpit.
    🔖 [Shift+S] Filter saved (toggle)
    📌 [Shift+R] Filter subscribed (toggle)
    📝 [Alt+F] Form prompt for the focused card or open dossier. Type the Chrome tab title. Import box opens after the send.
    ✉️ [Alt+C] Cover letter prompt for the focused card or open dossier. Import box opens after the send.
    🏢 [Shift+C] Open company careers portal (focused, open dossier, or one bulk-selected card)
    🔗 [Ctrl+Enter] Open focused job URL when no modal is open. Close the open dossier when one is open.
    ⏎ [Ctrl+Enter] or [Shift+Enter] Send the open prompt, or import the JSON. Import opens after a successful send.
    ☑️ [Ctrl+click] Bulk select
    🖱️ Right-click a card to set status. A bulk selection changes every selected opening.
    📌 [Alt+M] Pin / unpin inside the status group
    🗑️ [Delete] Exclude the bulk selection (more than one opening). Excluded openings are removed.
    🗑️ [Alt+Delete] Delete the focused card or open dossier (asks first)
    
    === Companies & portals ===
    📋 [Alt+R] Generate openings prompt for the focused company. Import box opens after the send.
    🔗 [Ctrl+Enter] Open the focused careers page or portal URL
    🖱️ [Ctrl+click] Open company careers
    ➕ [Shift+N] Add a company or a portal
    🗑️ [Shift+Delete] Delete the open dossier
    📌 [Alt+M] Pin / unpin
    ⬆️⬇️ [Alt+↑] [Alt+↓] Move recommendation rank on a ranked company
    
    === People ===
    👥 [Shift+O] Open People. Hiring is someone hiring at a company. Network is someone in your network. Both can keep a company.
    🔄 [Alt+T] Toggle focused person contact status (To contact ↔ Contacted; preserves Replied and Paused)
    ➕ [Alt+N] or [Shift+N] Add person
    🎛️ [Alt+F] Filters ↔ cards
    🗂️ [Alt+Shift+K] Collapse / expand filter bar
    📋 [Alt+R] Prompt to import a pasted LinkedIn profile. Pick Hiring or Network first. Import box opens after the send.
    ⏎ [Ctrl+Enter] or [Shift+Enter] Send that prompt, or import the JSON
    🏠 [Esc] Close modal, then clear filters, then openings home
)"

; --- Wikipedia ---------------------------------------------------------------
cheatSheets["Wikipedia"] := "
(
    Wikipedia (Shift)
    🔍 [S][S]earch button click
    💾 [P]Save scroll [P]osition
)"

; --- YouTube ---------------------------------------------------------------
cheatSheets["YouTube"] := "
(
    YouTube (Shift)
    🔍 [S]Focus [S]earch box
    🎬 [U]Focus first video (filter res[U]lts)
    🎬 [I]Focus first v[I]deo via Explore
    🏠 [H]Navigate to [H]ome
    📜 [R]Navigate to histo[R]y
    📋 [P]Navigate to [P]laylists
)"

; --- Google Search ---------------------------------------------------------------
cheatSheets["Google"] := "
(
    Google (Shift)
    🔍 [S][S]earch box focus
    🥇 [U][U]se first result
    🖼️ [I][I]mages / Imagens tab
)"

; --- ChatGPT ---------------------------------------------------------------
cheatSheets["ChatGPT"] := "
(
    ChatGPT (Shift)
    📂 [I]Toggle s[I]debar
    🔄 [O]Re-send rules ([O]rder again)
    📋 [C][C]opy code block
    ⬇️ [J]Go down ([J]ump)
    🤖 [L]Send and show AI P[L]anner
)"

; --- Gemini (web, Chrome) -----------------------------------------------
cheatSheets["Gemini"] := "
(
    Gemini (Shift)
    📂 [D]Toggle the[D]rawer
    💬 [N][N]ew chat
    🔍 [S][S]earch
    🔄 [M]Select [M]Deep model (no-op if already active)
    ⚡ [Q]Select Fast / [Q]uick model (no-op if already active)
    📃 [L]Model [L]ist (1-9/letters; Insert/a add; E edit; Delete remove; f/d Fast/Deep; Shift+N/D/S/G map New Chat/Menu/Search/Send)
    🛠️ [T][T]ools
    🖼️ [I]Create [I]mage (Tools menu; opens if needed)
    🔬 [E]Deep r[E]search (Tools menu; opens if needed)
    ⌨️ [P]Focus[P]rompt field
    📋 [C][C]opy last message
    🔊 [R][R]ead aloud last message
    🤖 [G]Send[G]emini prompt text
    ⛶ [F][F]ullscreen input
    ✂️ [H]Strip [H]uman reminders (keep --- + blank lines)
    🔔 [Enter / Ctrl+Enter]Send and notify on completion
    ⬅️➡️ [Shift+Left/Right · Shift+Up/Down] Previous / Next AI answer
    
    === Alt (ahk) ===
    ⬇️ [U] Scroll AI feed to bottom — same idea as Cursor
    ⚡ [Win+Alt+Q] / 🔄 [Win+Alt+M] Global Fast / Deep (same roles; any app)
)"

; --- Gemini Enterprise (web, Chrome) — same Shift mnemonics where UI maps ---
cheatSheets["Gemini Enterprise"] := "
(
    Gemini Enterprise (Shift)
    📂 [D]Toggle nav [D]rawer (Menu)
    💬 [N][N]ew chat
    🔍 [S][S]earch
    🔄 [M]Select [M]Deep model (no-op if already active)
    ⚡ [Q]Select Fast / [Q]uick model (no-op if already active)
    📃 [L]Model [L]ist (1-9/letters; Insert/a add; E edit; Delete remove; f/d Fast/Deep; Shift+N/D/S/G map New Chat/Menu/Search/Send)
    🎨 [A][A]rt: Deep + Create images + bosch-brand-image (strip reminders)
    🛠️ [T]Select [T]ools
    🖼️ [I]Create images (Tools menu; opens if needed)
    🔬 [E]Deep r[E]search (Tools menu; opens if needed)
    ⌨️ [P]Focus[P]rompt field
    ✂️ [H]Strip [H]uman reminders (keep --- + blank lines)
    🔔 [Enter / Ctrl+Enter]Submit (chime if Stop control appears)
    ⬅️➡️ [Shift+Left/Right · Shift+Up/Down] Previous / Next AI answer
    
    === Alt (ahk) ===
    ⬇️ [U] Scroll AI feed to bottom — same idea as Cursor
    ⚡ [Win+Alt+Q] / 🔄 [Win+Alt+M] Global Fast / Deep (same roles; any app)
)"

; --- M365 Copilot web (Chrome) — same Shift keys as Gemini -----------------
cheatSheets["Copilot Web"] := "
(
    Copilot Web (Shift)
    📂 [D]Toggle nav [D]rawer
    💬 [N][N]ew chat
    🔍 [S][S]earch (nav drawer)
    🔄 [M]Select [M]Deep model (no-op if already active)
    ⚡ [Q]Select Fast / [Q]uick model (no-op if already active)
    📃 [L]Model [L]ist (1-9/letters; Insert/a add; E edit; Delete remove; f/d Fast/Deep; Shift+N/D/S/G map New Chat/Menu/Search/Send)
    🎨 [A][A]rt: Deep + Generate image + bosch-brand-image (strip reminders)
    🛠️ [T]Add/manage sources (Tools menu)
    🖼️ [I]Add capabilities → Generate an image
    🔬 [E]Add capabilities → Research a topic
    📋 [C][C]opy last response
    🔊 [R][R]ead aloud last message
    🎙️ [V]Toggle [V]oice chat (start / end)
    ⛶ [F][F]ullscreen input (expand composer)
    ✂️ [H]Strip [H]uman reminders (keep --- + blank lines)
    🔔 [Enter / Ctrl+Enter]Send and notify on completion
    
    === Alt (ahk) ===
    ⬇️ [U] Scroll AI feed to bottom — same idea as Cursor
    ⚡ [Win+Alt+Q] / 🔄 [Win+Alt+M] Global Fast / Deep (same roles; any app)
)"

; --- Mobills ---------------------------------------------------------------
cheatSheets["Mobills"] := "
(
    Mobills (Shift)
    
    --- Navigation ---
    📊 [D][D]ashboard
    💳 [A][A]ccounts (Contas)
    💰 [T][T]ransactions (Transações)
    💳 [C]redit [C]ards (Cartões)
    📅 [P][P]lanning (Planejamento)
    📈 [R][R]eports (Relatórios)
    ⚙️ [M]ore [M]enu (Mais opções)
    ⬅️ [K]Previous month (bac[K])
    ➡️ [L]Next month (cyc[L]e)
    
    --- Actions ---
    🚫 [I][I]gnore transaction
    ✏️ [N][N]ame Field
    💸 [E]New [E]xpense
    💵 [Y]New Incom[Y]
    💳 [X]Credit card e[X]pense
    🔄 [F]Funds trans[F]er
    🔘 [W][W]indow (Open button + type MAIN)
)"

; Raw text for long-hold global cheat sheet (also used by SearchCheatSheets).
GLOBAL_CHEAT_SHEET_RAW := "
(
    [Win+Alt+Shift] - PRIMARY triple modifier (most used for system-wide shortcuts)
        [Ctrl+Alt+Win] - SECONDARY triple modifier
    
    === AVAILABLE SECONDARY (Ctrl+Alt+Win) SLOTS ===
    [Ctrl+Alt+Win+N] > TEMPORARY — M365 Copilot auto-continue: send "continue", wait for Stop generating, loop (toggle off with same chord)
    [Ctrl+Alt+Win+O] > Evidence search loop — CSV row substring → PDF find; stop saves not-found rows to data/evidence_not_found.csv + 10s report (VSCodeEvidenceSearch.ahk; toggle)
    Letters available: T, L, B, J, 7, 9
    [Ctrl+Alt+Win+L] > available for future use (removed D2C direct submit)
    [Ctrl+Alt+Win+Y] > RESERVED — PowerToys Command Palette bookmarks (show); not bound in AHK
    Shift+CAW: A/S/D/F/Q/W/E/R (+B debug, +Z/+G/+Numpad1 fallbacks) — see === WINDOW MANAGEMENT === below
    [Ctrl+Alt+Win+G] > RESERVED — Handy: cancel dictation (define in Handy only; not bound in AHK)
    [Ctrl+Alt+Win+0] > Project Quick Selector (opens project folder in Cursor)
    [Ctrl+Alt+Win+2] > Quick Update to Your Scripts
    [Ctrl+Alt+Win+3] > Toggle Outlook and Teams
    [Ctrl+Alt+Win+5] > Clean the Clipboard
    [Ctrl+Alt+Win+4] > Handy dictation (ZMK 2-tap: Personal = Voxtral Mini 3B thorough slot 2 · Work = Nemotron Streaming 3.5 live slot 1; starts dictation, or stops & finishes if dictating)
    [Ctrl+Alt+Win+7] > available for future use (empty)
    [Ctrl+Alt+Win+8] > Moves Desktop to Recycle Bin
    
    === AVAILABLE Alt+Shift SLOTS ===
    Letters available: W
    [Alt+Shift+W] > available (not bound in AHK; freed from former CAW+Y placeholder)
    
    === MAIN KEY COMBINATIONS ===
    [Symbol Layer] Win+Alt+Shift - Primary combination
    [Window Management] Ctrl+Alt+Win - Secondary combination
    
    [Alt+P] Clip Angel: native reset / all-marks hotkey (handled directly by Clip Angel).
    [Alt+B] Clip Angel: native favorites hotkey (handled directly by Clip Angel).
    [Esc] (Clip Angel focused) Minimize
    
    === CURSOR ===
    [Win+Alt+Shift+N] > Context file browser (paste path)
    
    [Win+Alt+Shift+J] > Fast Copy: tap on/off (count Ctrl+C / PrtSc / Alt+PrtSc, then paste N); hold 700ms+ repeats last N (Clip Angel)
    
    === SPOTIFY ===
    [Win+Alt+Shift+S] > Opens or activates Spotify
    
    === CLIP ANGEL ===
    [Alt+P] Native Clip Angel reset / all-marks hotkey (no AHK post-processing).
    [Alt+B] Native Clip Angel favorites hotkey (no AHK post-processing).
    [Esc] (Clip Angel focused) Minimize
    [Win+Alt+Shift+C] > Mark Last Clip as Favorite
    [Win+Alt+Shift+1] > Send top list item from Clip Angel
    [Win+Alt+Shift+7] > Clip Angel: tap = Paste file into focused Explorer / Cursor·VS Code Files Explorer (Desktop fallback), then hide; hold 200ms+ = Edit Text (F4)
    
    === AI CHAT (Chrome) ===
    [Win+Alt+Shift+I] > {AI_PROVIDER}: open/focus
    [Win+Alt+Shift+8] > Pronunciation lookup ({AI_PROVIDER}): 1× English, 2× German, hold = EN/DE/PT ListView
    [Win+Alt+Shift+P] > {AI_PROVIDER}: 1× copy last message; 2× (within 400ms) copy last code; then 5s [Y] Desktop [F] Favorite [R] Read (1× only) [W] Paste window [O] Clip Angel [N] No
    
    === DESKTOP ===
    [Win+Alt+Shift+O] > Newest Desktop item: 1× cut (return to previous window); 2× open; 3× paste copy to Desktop (clipboard file, Explorer selection, or Cursor/VS Code active editor file); hold 700ms+ copy path as text
    
    === HANDY DICTATION ===
    [Win+Alt+Shift+0] > Handy dictation (ZMK 1-tap: Personal = Nemotron Streaming 3.5 live slot 1 · Work = Voxtral Mini 3B thorough slot 2; skips switch if active & starts; stops & finishes if dictating)
    [Ctrl+Alt+Win+G] > Cancel dictation (Handy — user-defined; reserved in cheat sheet, not in AHK)
    [Ctrl+Alt+Win+4] > Handy dictation (ZMK 2-tap: Personal = Voxtral Mini 3B thorough slot 2 · Work = Nemotron Streaming 3.5 live slot 1; skips switch if active & starts; stops & finishes if dictating)
    [Win+Alt+Shift+U] then [C] > AI model picker (Handy): 1 Nemotron Streaming 3.5, 2 Voxtral Mini 3B
    [Send dictation? B] > Toggle Nemotron Streaming 3.5 ↔ Voxtral Mini 3B, re-transcribe newest History entry, copy to clipboard, re-open menu
    [Send dictation? T] > Convert to Task pack (prompt char k → TASK_PACK.txt)
    
    === PROMPTS ===
    [Win+Alt+Shift+H] > Utility Shortcuts → Prompts (prompt manager; same as #!+U then R)
    [k] > Convert to Task pack (TASK_PACK.txt; filters work|personal|habits); dictation Send [T] uses same
    [t] > Fill CSV (unrelated to Tasks pack)
    
    === GOOGLE ===
    [Win+Alt+Shift+F] > Opens Google
    
    === CURSOR ===
    [Win+Alt+Shift+,] > Opens or activates Cursor
    
    === OUTLOOK ===
    [Win+Alt+Shift+B] > Open mail
    [Win+Alt+Shift+V] > Open Reminder
    [Win+Alt+Shift+G] > Open calendar
    [Win+Alt+Shift+D] > Voice aloud the email
    
    === MICROSOFT TEAMS ===
    [Win+Alt+Shift+R] > 1× WhatsApp jump / 2× Teams jump
    [Win+Alt+Shift+5] > Toggle Mute (meeting)
    [Win+Alt+Shift+4] > Toggle camera (meeting)
    [Win+Alt+Shift+T] > Screen share (meeting)
    [Win+Alt+Shift+2] > Exit meeting
    [Win+Alt+Shift+E] > Select the chats window
    [Win+Alt+Shift+3] > Select the meeting window
    
    === WHATSAPP ===
    [Win+Alt+Shift+Z] > Opens WhatsApp
    
    === WINDOWS ===
    [Win+Alt+Shift+6] > Minimizes windows
    [Win+Alt+Shift+9] > 1× Push scripts (Utility [G]; task markdown stays in tasks/output) · 2× Audio / Bluetooth (1/B BT, 2/I Input, 3/O Output, 4/H Help, 5/G Ignored; letter jump; Enter default; Shift+D/E disable/enable; Shift+C/X connect/disconnect; Shift+I isolate; Shift+A disconnect every connected device on the Bluetooth list; Shift+O Common = Maono PD200X + Office; Shift+P Full PC = built-in mic/speakers, Realtek on the personal PC and integrated audio on the work laptop; Shift+H Headphones = Maono PD200X + JBL Live 460NC; Shift+N ignore; Esc back) · hold 700ms+ AI Quick Download (name Desktop file first, then configured click sequences → Desktop → rename → cut; manage via Win+Alt+Shift+U → Sequences)
    [Win+Alt+Shift+M] > Maximizes the current window
    [Win+Alt+Shift+Y] > 1× Focus Mode (black out other monitors) · 2× Main Repos (scripts + notes dirty files; [G]/[P] push like Utility [G] / #!+9 tap; [D] discard via reset --hard + clean -fd after MsgBox; [R] refresh; Esc close)
    [Ctrl+Alt+Shift+B] > Switch to previous window (Alt+Tab once; MEH+B; WindowManagement.ahk)
    [Ctrl+Alt+Shift+C] > Switch to second previous window (Alt+Tab twice; MEH+C; WindowManagement.ahk)
    
    === WINDOW MANAGEMENT (Ctrl+Alt+Win) ===
    Canonical list for WindowManagement.ahk — see also === WINDOWS === for Win+Alt+Shift equivalents
    [Ctrl+Alt+Win+V] > Maximize active window (also Win+Alt+Shift+M; ZMK hold on minimize/close key)
    [Ctrl+Alt+Win+X] > Snap 50/50: half-width active window + pair recent window in other half
    [Ctrl+Alt+Win+Z] > Window tools [1]: maximize lone visible window per monitor
    [Ctrl+Alt+Win+6] > Window tools [3]: fill free AutoSlot slots from background (AutoSlot ON; slotted windows stay); else tile bg ≤2/mon skipping slotted
    [Ctrl+Alt+Win+U] > Window tools [2]: hidden background list — open into free AutoSlot half/empty (AutoSlot ON) or restore in place (OFF); close mode arms with list UI
    [Ctrl+Alt+Win+P] > Window tools [4]: exit F11 fullscreen
    [Ctrl+Alt+Win+A] > Move window to monitor 1 (left-most)
    [Ctrl+Alt+Win+S] > Move window to monitor 2
    [Ctrl+Alt+Win+D] > Move window to monitor 3
    [Ctrl+Alt+Win+F] > Move window to monitor 4
    [Ctrl+Alt+Win+Shift+A] > Close window on monitor 1
    [Ctrl+Alt+Win+Shift+S] > Close window on monitor 2
    [Ctrl+Alt+Win+Shift+D] > Close window on monitor 3
    [Ctrl+Alt+Win+Shift+F] > Close window on monitor 4
    [Ctrl+Alt+Win+Shift+Z] > Close window on monitor 1 (fallback when digit-1 chord fails)
    [Ctrl+Alt+Win+Shift+G] > Close window on monitor 1 (fallback from center/IDE display)
    [Ctrl+Alt+Win+Shift+Numpad1] > Close window on monitor 1 (numpad fallback)
    [Win+Ctrl+Alt+Shift+1] > Close window on monitor 1 (fallback when Win+ is swallowed)
    [Win+Ctrl+Alt+Shift+G] > Close window on monitor 1 (fallback when Win+ is swallowed)
    [Ctrl+Alt+Win+Q] > Cycle windows on monitor 1
    [Ctrl+Alt+Win+W] > Cycle windows on monitor 2
    [Ctrl+Alt+Win+E] > Cycle windows on monitor 3
    [Ctrl+Alt+Win+R] > Cycle windows on monitor 4
    [Ctrl+Alt+Win+Shift+Q] > Minimize window on monitor 1
    [Ctrl+Alt+Win+Shift+W] > Minimize window on monitor 2
    [Ctrl+Alt+Win+Shift+E] > Minimize window on monitor 3
    [Ctrl+Alt+Win+Shift+R] > Minimize window on monitor 4
    [Ctrl+Alt+Win+Shift+B] > DEV: log taskbar-minimized background window scan (WindowManagement.ahk)
    
    === MOUSEMASTER (Ctrl+Alt+Win+C) ===
    [Ctrl+Alt+Win+C] > 1× foreground hints across all 4 monitors (M1 AA..FZ · M2 GA..LZ · M3 MA..RZ · M4 SA..XZ · overflow YAA..ZZZ) · 2× active-window text-range search
    [Letters] > Left-click element (cascades)
    [Ctrl] (1×) + Letters > Click + paste Ctrl+V (tap or hold Ctrl; pauses timer; cascades)
    [Ctrl 2×] + Letters > Click + Delete key with Y/N confirm (tap Ctrl twice; pauses timer; cascades)
    [Shift] (1×) + Letters > Click + copy Ctrl+C (tap or hold Shift; pauses timer; cascades)
    [Shift 2×] + Letters > Click + cut Ctrl+X (tap Shift twice; pauses timer; cascades)
    [Alt] (1×) + Letters > Right-click context menu (tap or hold Alt; pauses timer; cascades)
    [Alt 2×] + Letters > Swap active window with target window's exact slot/50% half (tap Alt twice; pauses timer; cascades)
    [Tab] (1×) + Letters > Double left-click (tap or hold Tab; pauses timer; cascades)
    [Tab 2×] + Letters > Middle-click / mouse wheel press (tap Tab twice; pauses timer; cascades)
    [PgUp] + Letters > Move mouse & Page Up / scroll up one page (tap or hold PgUp; pauses timer; cascades)
    [PgDn] + Letters > Move mouse & Page Down / scroll down one page (tap or hold PgDn; pauses timer; cascades)
    [Home] + Letters > Move mouse & Home / scroll to top (tap or hold Home; pauses timer; cascades)
    [End] + Letters > Move mouse & End / scroll to bottom (tap or hold End; pauses timer; cascades)
    [CapsLock] (1× or Alt+Shift) + Letters > Move cursor only / no click (keeps CapsLock case; pauses timer; cascades)
    [CapsLock 2×] + Letters > Move cursor to element & Focus Monitor (#!+Y blackout other monitors; pauses timer; cascades)
    [Backspace / Esc / Move mouse] > Undo last letter / cancel & exit (while paused, Esc or mouse move closes)
    
    === COMMAND PALETTE BOOKMARKS ===
    [Ctrl+Alt+Win+Y] > Show bookmarks (PowerToys Command Palette; not bound in AHK)
    [Ctrl+Alt+Win+M] > Add bookmark (Command Palette Bookmark extension)
    
    === GENERAL ===
    [Win+Alt+Shift+U] > Utility Shortcuts (Prompts, Projects, Macros, Hotstrings, Sequences, Finance, Memory Palace, Push [G] scripts+notes, [C] Handy AI Models)
    [Win+Alt+Shift+W] > Utility Shortcuts → Macros (same as #!+U then M); [1]/[2]/[3] set video/article/favorite from clipboard; [4] open pinned link (URL/file/other); select [4] then Shift+E = set pinned link from clipboard; [V]/[A]/[F] open stored video/article/favorite in new Chrome; [Q]/[M] Shift+L Fast/Deep for the current AI companion; [N] open companion + new chat (same as Shift+N); [B] open new AI companion tab; [U] Release stuck Control; [P] Turn off PC (confirm, commit & push scripts; aborts on failure); [J] Pull repos (stash, pull & apply all); [Y] Manage repo list
    [Win+Alt+Shift+L] > Paste OS clipboard (^v) to window (visible picker; [Q] close mode: slot key closes that window, [Q] leaves close mode, Esc closes the picker; after pick: Y=paste+Enter, N=paste only, Esc=abort, timeout=paste; focus learned main field if saved; Y/N to save when unknown; then return to previous window; same as D2C [W])
    [Win+Alt+Q] > AI companion Quick / Fast model (global; resolved companion)
    [Win+Alt+M] > AI companion Deep model (global; resolved companion)
    [Win+Alt+Shift+Q] > Jump mouse on the middle
    [Win+Alt+Shift+X] > Import Management (same as Utility Shortcuts [J]; [Q]=Palace quick image)
    [Win+Alt+Shift+D] > tap=Tasks :8766 · 2×=Finance · hold=Memory Palace :8767 ([T]/[F]/[N])

    === MEMORY PALACE (:8767) ===
    Launch: Utility Shortcuts [N] · Win+Alt+Shift+D hold (≥700 ms) · Chrome titled Memory Palace
    Import Management (#!+X / Utility [J] / #!+F×2): [P] PALACE_PACK · [C] COLLECTIBLE_PACK · [L] PLAN_PACK · [Q] quick image (Desktop PNG/JPG → palace missing image) · [T] TASK_PACK (filters work|personal|habits) · [G] GROCERY_PACK
    Markdown (practice+plans): Utility Shortcuts Push [G] when mnemonics/data is dirty (then commit+push)
    App sheet: Win+Alt+Shift+A while Memory Palace is focused (same keys below).
    [Alt+S] > Focus Knowledge Atom search
    [Shift+V] > Open study video in Chrome (new window)
    [Shift+A] > Open study article in Chrome (new window)
    [Shift+F] > Open favorite link in Chrome (new window)
    [Shift+R] > Toggle Story Reduction (Practice overview or palace overlay)
    [Alt+V] > Set study video from clipboard
    [Alt+A] > Set study article from clipboard
    [Alt+F] > Set favorite link from clipboard
    [Shift+S] > Open study switcher (type first letter + Enter)
    [Shift+P] > Toggle Practice ↔ Plans
    [Shift+J] > Toggle Practice ↔ Projects
    [Shift+N] > First empty task in the phases (skips done, for-later, and backlog)
    [Shift+Up] / [Shift+Down] > Move the phase in view up or down and renumber; next task is recalculated
    [Shift+E] > Entertainment topics
    [Shift+I] > Image backlog (ordered study snapshots)
    [Shift+L] > Latest palace (selected study)
    [Shift+M] > Method
    [Shift+T] / [Alt+W] > Trophy Hall (view or remove trophies)
    [Alt+C] > Characters (PAO catalog & CRUD)
    [Shift+B] > Browse
    [Shift+1] > Links
    [Shift+H] > Help (glossary · Practice / Plans GitHub)
    Entertainment: type a letter to jump to the next visible title (The / A / An skipped; keep typing to narrow) · Ctrl+C copies the title · click 1–10 to score and mark watched
    Study switcher (Shift+S): [a-z] focus by first letter (press again to cycle) · arrows move · Enter/Space confirm · Esc close
    Practice grid: [Ctrl+Click] toggle selection (does not open) · [Delete] delete selected palace(s)
    Projects (Shift+J): [Shift+←/→] previous/next activity (1.1, 1.1.1, …) · [Space] toggle checkbox · [Shift+Q] stage focused step context in AI companion (draft only) · [Shift+R] copy repo reference for agentic AI (clipboard only)
    Story Reduction: [Shift+R] toggle (Practice overview or palace overlay) · drag beasts to Delete/Merge (max 4/group) · Generate Prompt (context + filled prompt)
    Overlay: [Shift+Z] full-screen snapshot · [Shift+D] toggle Quote/Story (default Concept-only) · [Shift+C] toggle image generation, then send compose prompt plus the newest Desktop image · [Shift+G] find a relic themed to this palace · ← older · → newer
    Overlay Esc: exit full-screen first, then close overlay; Esc elsewhere returns toward Practice
    [Win+Alt+Shift+→] > Show square selector (right direction)
    [Win+Alt+Shift+←] > Show square selector (left direction)
    [Win+Alt+Shift+↓] > Show square selector (down direction)
    [Win+Alt+Shift+↑] > Show square selector (up direction)
    [Win+Alt+Shift+.] > Clip Angel (copy, paste, and quit)
    
    === COMMAND PALETTE ===
    [Shift+D] > Command Palette (active): exclude current bookmark (confirm)
    [Shift+E] > Command Palette (active): edit favorite (Ctrl+K → Editar favorito / Edit bookmark)
    [Shift+P] > Command Palette (active): toggle pin to home (Ctrl+K → Pin/Unpin from home)
    
    === SHORTCUTS ===
    [Win+Alt+Shift+A] > Show app-specific shortcuts (quick press; waits 400 ms)
    [Win+Alt+Shift+A] > UI elements for the foreground app (double-tap within 400 ms)
    [Win+Alt+Shift+A] > Show global shortcuts (hold 700ms+)
    [Win+Alt+Shift+/] > Search all cheat sheets (cross-context)
    
    === ZMK KEYBOARD (eyelash_sofle.keymap) ===
    Source: eyelash_sofle.keymap — Sofle split; layers 0–4
    Legend: L0=base, L1=hold left thumb, L2=hold right thumb, L3=sticky (from L2·W), L4=auto when L2+L3
    Tap-dance: 1× / 2× / 3× = single/double/triple tap within tapping-term
    
    --- ZMK Layer 0 (base) ---
    [ZMK L0 · ↑] > Up Arrow
    [ZMK L0 · ↓] > Down Arrow
    [ZMK L0 · ←] > Left Arrow
    [ZMK L0 · →] > Right Arrow
    [ZMK L0 · P] hold > Alt+Shift+S
    [ZMK L0 · P] tap 1× > Alt+Shift+Q — jump mouse to middle
    [ZMK L0 · P] tap 2× > Ctrl+Alt+Win+Y — PowerToys Command Palette bookmarks (show)
    [ZMK L0 · P] tap 3× > Ctrl+Alt+Win+M — Command Palette bookmark
    [ZMK L0 · L] hold > available (formerly Ctrl+Alt+Win+L)
    [ZMK L0 · L] tap 1× > Win+Alt+Shift+0 — Handy dictation (Personal: Live slot 1 · Work: Thorough slot 2; start/stop)
    [ZMK L0 · L] tap 2× > Ctrl+Alt+Win+4 — Handy dictation (Personal: Thorough slot 2 · Work: Live slot 1; start/stop)
    [ZMK L0 · L] tap 3× > available (formerly Ctrl+Alt+Win+7)
    [ZMK L0 · ;] hold > Ctrl+Shift+V — paste plain text
    [ZMK L0 · ;] tap 1× > Win+Alt+Shift+1 — Clip Angel top item
    [ZMK L0 · ;] tap 2× > Ctrl+Alt+B
    [ZMK L0 · ;] tap 3× > Ctrl+Alt+V
    [ZMK L0 · .] hold > Ctrl+Alt+Win+V — maximize active window (WindowManagement.ahk)
    [ZMK L0 · .] tap 1× > Win+Alt+Shift+6 — minimize windows
    [ZMK L0 · .] tap 2× > Alt+F4 — close window
    [ZMK L0 · Left thumb] hold > Layer 1 (ONE)
    [ZMK L0 · Left thumb] tap 1× > Ctrl+Alt+Win+0 — Project Quick Selector
    [ZMK L0 · Right thumb] hold > Layer 2 (TWO)
    [ZMK L0 · Right thumb] tap 1× > Win+Alt+Shift+U — quick string shortcuts
    [ZMK L0 · Right thumb] tap 2× > Win+Alt+Shift+Y — Focus Mode toggle
    [ZMK L0 · Win+Alt+Shift key] > Win+Alt+Shift (modifier chord)
    [ZMK L0 · X thumb] hold > Win+Alt+Shift+X — Import Management
    [ZMK L0 · X thumb] tap 1× > Win+Alt+Shift+I — open {AI_PROVIDER}
    [ZMK L0 · X thumb] tap 2× > Ctrl+Alt+Win+6 — window tools [3]
    [ZMK L0 · X thumb] tap 3× > Ctrl+Alt+Win+U — window tools [2]
    [ZMK L0 · E thumb] hold > Win+Shift+E
    [ZMK L0 · E thumb] tap 1× > Context menu
    [ZMK L0 · E thumb] tap 2× > (reassigned to Ctrl+Alt+Win+4)
    [ZMK L0 · E thumb] tap 3× > (available — formerly Ctrl+Alt+Win+7)
    
    --- ZMK Layer 1 (ONE) — hold left thumb ---
    [ZMK L1 · Esc] > F11
    [ZMK L1 · 2] > F2
    [ZMK L1 · 5] > F5
    [ZMK L1 · ↑] default > mouse move up (slow)
    [ZMK L1 · ↑] +Ctrl > quick jump up (~32767 px)
    [ZMK L1 · ↑] +Shift > Win+Alt+Shift+↑ — square selector up
    [ZMK L1 · ↓] default > mouse move down (slow)
    [ZMK L1 · ↓] +Ctrl > quick jump down (~32767 px)
    [ZMK L1 · ↓] +Shift > Win+Alt+Shift+↓ — square selector down
    [ZMK L1 · ←] default > mouse move left (slow)
    [ZMK L1 · ←] +Ctrl > quick jump left (~32767 px)
    [ZMK L1 · ←] +Shift > Win+Alt+Shift+← — square selector left
    [ZMK L1 · →] default > mouse move right (slow)
    [ZMK L1 · →] +Ctrl > quick jump right (~32767 px)
    [ZMK L1 · →] +Shift > Win+Alt+Shift+→ — square selector right
    [ZMK L1 · 6] > F6
    [ZMK L1 · 7] > Ctrl+A then Ctrl+C (select all + copy)
    [ZMK L1 · 8] > Ctrl+Alt+Win+Z — window tools [1]
    [ZMK L1 · 9] > Ctrl+Alt+Win+P — exit F11 fullscreen
    [ZMK L1 · 0] > F10
    [ZMK L1 · Bksp] > F12
    [ZMK L1 · Q] > Ctrl+Alt+Win+Q then Ctrl+Alt+Win+X — snap 50/50 (monitor 1 pair)
    [ZMK L1 · W] > Ctrl+Alt+Win+W then Ctrl+Alt+Win+X — snap 50/50 (monitor 2 pair)
    [ZMK L1 · E] > Ctrl+Alt+Win+E then Ctrl+Alt+Win+X — snap 50/50 (monitor 3 pair)
    [ZMK L1 · R] > Ctrl+Alt+Win+R then Ctrl+Alt+Win+X — snap 50/50 (monitor 4 pair)
    [ZMK L1 · A] > Ctrl+Alt+Win+A — move window to monitor 1
    [ZMK L1 · S] > Ctrl+Alt+Win+S — move window to monitor 2
    [ZMK L1 · D] > Ctrl+Alt+Win+D — move window to monitor 3
    [ZMK L1 · F] > Ctrl+Alt+Win+F — move window to monitor 4
    [ZMK L1 · T] > Ctrl+Alt+W — cycle windows monitor 2
    [ZMK L1 · ]] > ]
    [ZMK L1 · \] > \
    [ZMK L1 · /] > /
    [ZMK L1 · ;] > ;
    [ZMK L1 · -] > -
    [ZMK L1 · =] > =
    [ZMK L1 · `] > `
    [ZMK L1 · [] > [
    [ZMK L1 · '] > '
    [ZMK L1 · N] > mouse left click
    [ZMK L1 · Shift+'] > Shift+'
    [ZMK L1 · Shift+[] > Shift+[
    [ZMK L1 · Non-US \] > Non-US backslash
    [ZMK L1 · encoder] > Ctrl+Shift+= / Ctrl+- (zoom-style inc/dec)
    
    --- ZMK Layer 2 (TWO) — hold right thumb ---
    [ZMK L2 · Esc] > Ctrl+Alt+Win+2 — Quick Update to Your Scripts
    [ZMK L2 · 1] > Bluetooth select profile 0
    [ZMK L2 · 2] > Bluetooth select profile 3
    [ZMK L2 · 3] > Bluetooth select profile 2
    [ZMK L2 · 5] > Ctrl+Alt+Win+X — snap 50/50
    [ZMK L2 · ↑] > 5× Up Arrow
    [ZMK L2 · ↑] +Ctrl > Page Down
    [ZMK L2 · ↓] > 5× Down Arrow
    [ZMK L2 · ↓] +Ctrl > Page Up
    [ZMK L2 · ←] > 5× Left Arrow
    [ZMK L2 · →] > 5× Right Arrow
    [ZMK L2 · Home slot] hold > Ctrl+Shift+Home then Delete
    [ZMK L2 · Home slot] tap > Shift+Home then Delete
    [ZMK L2 · End slot] hold > Ctrl+Shift+End then Delete
    [ZMK L2 · End slot] tap > Shift+End then Delete
    [ZMK L2 · Home] hold > Ctrl+Home
    [ZMK L2 · Home] tap > Home
    [ZMK L2 · End] hold > Ctrl+End
    [ZMK L2 · End] tap > End
    [ZMK L2 · Tab] > Ctrl+Alt+Win+8 — Moves Desktop to Recycle Bin
    [ZMK L2 · W] > Sticky Layer 3 (RAPID-AIB)
    [ZMK L2 · T] > Win+Ctrl+.
    [ZMK L2 · Y] > Alt+PrtSc
    [ZMK L2 · U] > Up Arrow
    [ZMK L2 · I] > Page Up
    [ZMK L2 · O] > Page Down
    [ZMK L2 · H] > Left Arrow
    [ZMK L2 · J] > Down Arrow
    [ZMK L2 · K] > Right Arrow
    [ZMK L2 · PgUp slot] hold > Ctrl+Shift+Page Up
    [ZMK L2 · PgUp slot] tap > Ctrl+Page Up
    [ZMK L2 · PgDn slot] hold > Ctrl+Shift+Page Down
    [ZMK L2 · PgDn slot] tap > Ctrl+Page Down
    [ZMK L2 · A] > Ctrl+Alt+Win+5 — Clean the Clipboard
    [ZMK L2 · S] > Ctrl+Alt+Win+3 — Toggle Outlook and Teams
    [ZMK L2 · D] > Ctrl+Shift+V — paste plain text
    [ZMK L2 · F] > Ctrl+Alt+C
    [ZMK L2 · G] > Ctrl+Win+Alt+C
    [ZMK L2 · Z] > Win+Alt+Shift+4 — toggle camera (Teams meeting)
    [ZMK L2 · /] > Win+Alt+Shift+5 — toggle mute (Teams meeting)
    [ZMK L2 · Bottom-left] > Bluetooth clear all
    [ZMK L2 · ,] > Shift+,
    [ZMK L2 · .] > Shift+.
    [ZMK L2 · Bottom-right] > Ctrl+A then Delete (select all + delete)
    [ZMK L2 · encoder] > Page Down / Page Up
    
    --- ZMK Layer 3 (RAPID-AIB) — sticky from L2·W ---
    [ZMK L3 · ↑] > 5× Up Arrow
    [ZMK L3 · ↓] > 5× Down Arrow
    [ZMK L3 · ←] > 5× Left Arrow
    [ZMK L3 · →] > 5× Right Arrow
    
    --- ZMK Layer 4 — auto when L2+L3 both active ---
    [ZMK L4 · U] > 5× Up Arrow (overrides L2 single Up on this key)
    [ZMK L4 · H] > 5× Left Arrow
    [ZMK L4 · J] > 5× Down Arrow
    [ZMK L4 · K] > 5× Right Arrow
    
    === WIKIPEDIA ===
    [Win+Alt+Shift+K] > Opens or activates Wikipedia
)"