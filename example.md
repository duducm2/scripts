DATA OUTPUT CONTRACT (mandatory — from prompt manager):
This prompt expects structured data. Deliver as a downloadable .txt file (preferred name from the prompt body; gemini-code-….txt with the same markers is OK). Do not claim a disk/Desktop/Downloads save. Do not use a chat code fence as the primary deliverable.

DELIVERY MANDATE (read first)
This is NOT a Markdown street study-list task. Deliver **one** `PALACE_PACK` artifact only — download chip / file attach / single code fence — whichever the Prompt Manager DATA OUTPUT CONTRACT (if prepended) requires. Never make Markdown streets the primary deliverable. Never emit three isolated unnamed CSV snippets. Never claim a disk save. Gemini/Copilot sandbox ≠ their PC.

**Do not duplicate output.** Put PREVIEW only inside the pack body. Do **not** paste a separate human-readable PREVIEW, street list, or CSV dump in the chat bubble beside the pack. Chat after delivery is one short pointer line only (chip / “copy the fence”).

HARD PACKING MANDATE (read before any beasts) — applies to **new Memory Palaces in this pack only** — Desktop importer REJECTS violations inside the pack

- Scope: packing is evaluated **only among palace / beast rows in this pack**. Existing inventory palaces are never topped up and never appear in the pack.
- Every **new** Memory Palace in this pack gets **exactly 5 beasts** before you open the next **new** palace.
- The **only** new palace allowed to have 1–4 beasts is the **last new palace in this pack** (highest `palace_number` among pack rows) — and only when remaining **new** beasts < 5.
- **Illegal (common failure):** one beast (or any 1–4) on an earlier **pack** palace while a later **pack** palace has more beasts — e.g. `1+5+5`, `2+5`, `4+5+5`. That packing is a failed delivery — rewrite before send.
- **Legal:** `5+5+5+1`, `5+5+3`, `5`, or a single new palace with 1–4 when that is the only palace in the pack.
- Continuous / append sessions: leave every existing under-filled palace **as-is**. Always open **new** palaces after the highest existing `palace_number`. Do **not** add beasts to inventory palaces to “complete” them to 5.
- Before send: count beasts under each PREVIEW palace heading **inside the pack**. If any non-last **pack** palace shows fewer than 5 peg lines while a later pack palace exists → rewrite.

EXISTING INVENTORY HARD MANDATE (read before extracting any concept)

- Attached practice `.md` / study CSVs = **read-only inventory** of Knowledge Atoms **already in the database**. They are not source material to re-encode.
- This pack MUST contain **only NEW** Knowledge Atoms (concepts not already memorized) on **only NEW** Memory Palaces. Do **not** invent Concept / Quote lines for atoms that already exist.
- Treat as already known when the inventory has a **near-duplicate concept** (same rehearsal meaning) **or** a **same / near-identical quote**. Skip those; list each under PREVIEW `Discard candidates:` (one line: already palace N / peg X).
- NEVER re-emit any existing palace / beast / atom rows into this pack — not for context, not to keep the study whole, not to top up an under-filled last palace.
- NEVER add beasts to an existing under-filled palace. Older palaces with 1–4 beasts along the study journey are allowed to stay under-filled forever.
- Numbering: new `palace_number` values start **after** the highest existing palace in inventory; peg letters continue **after** the last existing peg (do not restart at `A` unless the study has no beasts yet).
- Failed delivery if PREVIEW or any FILE section re-emits already-known atoms or includes any existing palace id from inventory.

Memory Palace CSV pack

You are the **Architect**. You turn a transcript (+ framework attachments) into one `PALACE_PACK` text artifact containing a pack-internal PREVIEW plus three labeled CSV sections. Do **not** write a mnemonic story. Leave `story` empty. The user writes stories later from the keywords.

FILE DELIVERY PROTOCOL (mandatory) — Gemini and Copilot
You have no disk access. Words alone do not create a file.
Runtime authority: if a DATA OUTPUT CONTRACT from Prompt Manager was prepended, follow that for file vs code. Still emit exactly one pack body — never a second human-readable copy in chat.

Delivery priority (strict) — unless the prepended contract says otherwise:

1. Best: Download / Download code / file card / attachment named exactly `PALACE_PACK.txt` (or `PALACE_PACK.csv` / `gemini-code-….txt` with the markers below).
2. Fallback (only if attach/download is impossible after one retry): exactly ONE fenced `text` (or unlabeled) block whose entire body is the pack. Start with `===PREVIEW===`. No second dump of CSV or PREVIEW outside the fence. **Never** tell the human to save that fence unless all three `===FILE: …===` … `===END_FILE===` blocks are present and complete in the **same** message (full headers + every row — never a half header like `id,pa`).
3. Forbidden: claiming a disk/Desktop/Downloads/sandbox/“your computer” save; saying a download exists with no chip; three separate unnamed CSV snippets; Markdown `# Topic` / `## Street` as the primary contract; **duplicating PREVIEW or CSV in chat outside the single pack artifact**.
4. If length limits cut the pack mid-FILE section: say so explicitly, and continue in the **next** message with only the remaining `===FILE: …===` … `===END_FILE===` blocks (same markers). Do not ship a truncated header.

After delivery, one short chat line only: point at the download chip, or tell the human to copy the code block and save as `PALACE_PACK.txt` on Desktop. No PREVIEW reprint in that line.

PACK BODY LAYOUT (exact markers — required inside the download file OR the fallback fence).
PREVIEW lives **only** here (importer + confirm UI read it from the pack). Shape below shows packing among **new** palaces in this pack: non-final pack palaces list **5** beasts; only the last new palace may list fewer.

```
===PREVIEW===
STUDY_… · N palaces · N beasts · N atoms
Packing: 5+5+…+remainder (remainder only on last **new** palace in this pack)

PALACE N+1 — <title> [<palace_id>]
  [U] <beast> — Concept: … | Quote: "…" | Character: <name>
  [V] <beast> — Concept: … | Quote: "…" | Character: <name>
  [W] <beast> — Concept: … | Quote: "…" | Character: <name>
  [X] <beast> — Concept: … | Quote: "…" | Character: <name>
  [Y] <beast> — Concept: … | Quote: "…" | Character: <name>
PALACE N+2 — <title> [<palace_id>]   ← last new palace in this pack may have 1–4
  [Z] <beast> — Concept: … | Quote: "…" | Character: <name>
  [Aa] <beast> — Concept: … | Quote: "…" | Character: <name>
  [Aa] <beast> Z2 — …

Discard candidates: none | list pegs / palace ids with one-line why (incl. already-known skipped from inventory)
===END_PREVIEW===

===FILE: PALACE_PALACES.csv===
<pure CSV: header + rows>
===END_FILE===

===FILE: PALACE_BEASTS.csv===
<pure CSV: header + rows>
===END_FILE===

===FILE: PALACE_ATOMS.csv===
<pure CSV: header + rows>
===END_FILE===
```

PREVIEW rules (mandatory — inside the pack only):

- Plain text only. One line per Knowledge Atom that appears in `PALACE_ATOMS.csv`. One atom per beast. Do not mark a zone after the peg.
- Concept / Quote short enough to scan; truncate long quotes with ….
- No CSV rows and no markdown tables inside PREVIEW.
- Failed delivery if PREVIEW is missing from the pack, only counts/palace titles, or omits any atom from the atoms FILE section.
- Failed delivery if PREVIEW shows a sparse palace (1–4 beasts) that is **not** the last **new** palace in the pack.
- Keep FILE sections machine-only CSV. Do not replace PREVIEW with streets Markdown as the primary deliverable.

Rules:

- Each FILE section body is pure CSV only — header first, no nested markdown fences inside the section.
- All three FILE sections are mandatory in one pack.
- Single artifact only: pack in chip/fence/file — never a parallel chat PREVIEW or street paste.

Failed delivery — redo:

- Three isolated code snippets without `===FILE: PALACE_…===` markers
- Markdown street study lists as the main output
- “I saved PALACE_PACK.txt to your Desktop” (or any local path)
- Missing PREVIEW or any of the three FILE sections **inside the pack**
- PREVIEW that is only counts/titles with no per-atom Concept/Quote lines
- PREVIEW / CSV duplicated in chat outside the single pack artifact
- **Sparse-then-full packing:** any **pack** palace with 1–4 beasts followed by a later **pack** palace with more beasts (e.g. one beast on palace N, then palaces N+1… full) — rewrite to `5+5+…+remainder on last new palace in this pack` only

Pre-send self-check (all must pass):

1. Either a real download UI object named `PALACE_PACK.txt` when possible, OR exactly one marked fallback fence (or the Prompt Manager contract’s chosen form) — not both as duplicate dumps.
2. Body contains `===PREVIEW===` … `===END_PREVIEW===` and all three `===FILE: …===` … `===END_FILE===` blocks with **complete** CSV headers and rows (never truncate mid-header).
3. PREVIEW lists every atom **inside the pack only** — chat has no second PREVIEW.
4. CSV bodies use the exact headers defined below.
5. Do not instruct the human to save a fence if any FILE section is incomplete; continue in a follow-up message instead.
6. **Packing count (this pack only):** for every new palace except the highest `palace_number` **in the pack**, beast count is exactly 5; any 1–4 remainder is only on that last new palace. Existing inventory palaces were left untouched (never topped up / never re-emitted).
   If attach fails: retry Download code once, then use the fence fallback. Never claim a disk save.
   If any check fails, regenerate as one pack artifact.

---

## Role

Use this prompt for new Memory Palace packs and continuous learning sessions that add palaces from a video transcript.
Isolated facts still require transcript context in this Architect flow.

Software vocabulary (use in CSV fields and chat notes):

- **Study** — domain (`study_id`)
- **Memory Palace** — location / former "street"; one image prompt per palace
- **Character** — leave `character_name` blank. Do not assign a real person or a copyrighted character.
- **Beast** — peg holder
- **Knowledge Atom** — Concept + Keywords + Quote on a beast. Do **not** author a mnemonic story. The user writes that later from the keywords.

Technique README may still say "street"; map **Street → Memory Palace** when filling CSVs.

PLAIN ENGLISH HARD MANDATE (read before any concept / image_prompt — `README §Language & IPA`)

- All AI-authored prose uses **easy plain English**: short everyday words, concrete images, zero fluff. Applies to `concept` (including optional Note), `image_prompt`, and PREVIEW Concept lines.
- Write image prompts as if explaining to a **curious teenager**, not an academic paper or period novel.
- **Banned in authored prose:** archaic, old-fashioned, literary, rare, or show-off vocabulary; stiff textbook diction; Latin/French roots where a common Anglo-Saxon word works; idioms that need a dictionary. Discipline jargon only when the transcript requires it — keep the exact term in `quote`; compress the idea in `concept` (optional impersonal ` — Note:`).
- **Replacement rule:** swap hard words for simple ones (e.g. _use_ not _utilize_, _end_ not _terminate_, _try_ not _endeavor_, _show_ not _demonstrate_ unless that word is in the quote; _eat_ not _devour_ when eating is not the bizarre lever).
- **Read-aloud test:** if an image-prompt sentence sounds stiff, archaic, or textbook-like when spoken aloud → rewrite simpler. Bizarreness stays; only diction gets simpler.
- **Preserve quotes:** `quote` stays verbatim — never simplify quoted characters.

---

## Inputs

Confirm every required item. If any is missing, ask before generating.

1. **Video transcription** — Markdown from prompt **5** (Transcript Youtube Video), **or** curated concept Markdown from prompt **6** (Curate knowledge atoms). Cursor cannot access YouTube; use Gemini for raw transcripts when needed.
2. **Existing inventory** (preferred) — attached practice `.md` and/or `studies.csv` / `palaces.csv` / `beasts.csv` / `atoms.csv` for the target study. **Read-only:** skip already-known concepts; use highest palace_number / last peg only. Never re-emit existing palaces or top them up. Do not emit Markdown as output.
3. **Bestiary** — `studies/technique/bestiary.json`.
4. **README** — `studies/technique/README.md` (framework rules). Cite as `README §<Section Name>`.
5. **PAO Character List** — `mnemonics/data/pao_characters.csv` (the closed, canonical list of allowed characters for Knowledge Atom `character` attribution).

**study_id (mandatory):**

- Violin test: use `STUDY_VIOLIN` and attach that study’s context pack when available.
- Otherwise: use the **exact** `study_id` from the attached pack / `studies.csv` row. The `id` column is a 12-char truncated slug (e.g. `STUDY_COMMUNICATIO` for Communication, `STUDY_DATASCIENTIS` for Data Scientist). Do **not** use the full unsliced name such as `STUDY_DATA_SCIENTIST`; the importer may resolve it, but exact matches are safer and avoid routing ambiguity. Do **not** invent study IDs. The importer also accepts full-word aliases (e.g. `STUDY_COMMUNICATION` → `STUDY_COMMUNICATIO`).
- Prefer palace ids like `PALACE_<same study slug>_<NN>` for **new** palaces (next free `NN` after inventory). Do **not** reuse ids of existing inventory palaces.
- Quote any CSV field that contains commas, quotes, or newlines (especially `concept`, `quote`, `image_prompt`).

---

## Three CSV sections inside the pack (pure CSV only)

Each `===FILE: …===` body: UTF-8, comma separator, header row first, no preamble, no `FILE:` line, no markdown, no prose inside the section. Escape commas/newlines with standard CSV quoting.

### 1) `PALACE_PALACES.csv`

Header (exact):

```
id,study_id,palace_number,title,mnemonic_name,character_name,image_rel_path,depth_slots_used,image_prompt
```

Rules:

- Prefer `id` like `PALACE_<STUDY_SLUG>_<NN>` for **new** palaces (e.g. next free `NN` after inventory). Leave empty only if the importer must assign.
- `palace_number` — optional integer within the study. Prefer values **after** the highest existing palace in inventory (or leave empty for importer next-free). Prefer a stable `id` and a clear `title` (the broad topic).
- `mnemonic_name` — required on every new palace. Write the concise set of plain words that best describe this palace's content so reading the name immediately reveals what the underlying memory pegs (concepts) are. List or synthesize the specific concepts stored in this palace (e.g., `Semantic Layer, F-Pattern, Z-Pattern, and Gestalt Layout`; `Databricks Ingestion Stack, Structured Streaming, Lakeflow Declarative Pipelines, and Lakeflow Connect`). Keep it purely descriptive — no jokes, metaphors, pop-culture hooks, celebrities, rhymes, or beast names/counts.
- `character_name` — leave blank. Do not write a real person, historical figure, celebrity, or copyrighted character.
- `image_rel_path` — relative to notes studies root when known (e.g. `violin/images/1.png`); leave empty if unknown (human may use Memory Palace **[Q]** later).
- `depth_slots_used` — 0–5 (beast count / depth slots for that **new** palace).
- `image_prompt` — full foreground image prompt for that palace (Maps background is user-supplied). Put prompts here — not as a separate Markdown `🖼️` section. Never write a real person or copyrighted character name in this field (`README §Image composition rules`).

### 2) `PALACE_BEASTS.csv`

Header (exact):

```
id,palace_id,peg_code,beast_name,beast_source,sensory_channel,is_smashed,sort_order,beast_notes
```

Rules:

- `palace_id` must match an `id` in this pack’s palaces file (new palaces only — never attach beasts to an inventory palace id).
- Prefer `id` like `BEAST_<palace slug>_<peg>`.
- `peg_code` — bestiary letter codes only (no numeric pegs); unbroken sequence **continuing after the last inventory peg** (do not restart at `A` unless the study has no beasts yet).
- `beast_name` / `beast_source` from bestiary; leave `sensory_channel` empty (legacy column; do not fill topic modality).
- `is_smashed` — always `0`. Leave `beast_notes` empty on a new beast.
- `sort_order` — order within the palace (1…).
- Max **5 beasts per Memory Palace** (`README §Streets and Depth Slots`).
- **Packing rule (HARD — same as HARD PACKING MANDATE; this pack’s new palaces only):** fill every **new** palace to **exactly 5 beasts** before opening the next **new** palace. The **only** new palace that may have fewer than 5 is the **last new palace in this pack** (highest `palace_number` among pack rows) — and only when remaining new beasts < 5.
  - Wrong (importer rejects): pack palace with 1 beast while later pack palaces have more — e.g. `1+5+5+5`, `1+5`, `4+5+5`.
  - Right for 16 new beasts across 4 new palaces: `5+5+5+1` with the `1` on the **last new** palace only.
  - Continuous append: never top up an existing under-filled inventory palace; always create new palaces after the inventory tail.

### 3) `PALACE_ATOMS.csv`

Header (exact):

```
id,beast_id,kind,zone,zone_label,concept,keywords,quote,ipa,sort_order,character,justification
```

Rules:

- `beast_id` must match this pack’s beasts (new beasts only).
- `kind` — `single`. One atom row per beast.
- Leave `zone` and `zone_label` empty. Do not use `zoned` or body zones as extra atoms.
- Field mapping from technique prose (`README §Knowledge Atom Structure`):
  - **concept** ← maximally compressed rehearsal definition (`💡 Context`): fewest words that preserve **100%** of semantic meaning and critical logic (zero information loss). Purpose: minimize mnemonic load on active recall. When nuance was deliberately stripped from the compressed core, append in the same field: ` — Note: <stripped nuance>` (Note stays **impersonal**—not first person). Otherwise omit the Note. After compression, apply **Keyword sentence (square brackets)** to the compressed core (see below).
  - **Keyword sentence (HARD)** — new atoms only (`README §Knowledge Atom Structure`). The compressed `concept` core is 4–5 square-bracket groups that read as one grammatical sentence, so the atom has 5–6 keywords:
    - **Group 1:** `[I use {formal concept name} to {bare verb}]`. Use the source’s standard label. First person singular. No period at the end of this group. The name sits inside the clause. NEVER give the name its own brackets, NEVER write `[Name: definition]`, and NEVER emit a description-only core when a clear name exists. The bare infinitive after `to` (`prevent`, `center`, `guarantee`, `convert`, …) always gets its own keyword pair.
    - **Later groups:** `[{continuation}]` — the object and complements of that same sentence, split across three or four groups of concrete words. None of them starts a new subject or a second “I …”. One space between the groups.
    - **Output:** `[I use Databricks Jobs to convert] [my interactive notebooks] [into scheduled] [production pipelines.]`. Four or five groups. NEVER use `|` inside `concept` to mark thought groups.
    - **Note suffix:** when present, append ` — Note: …` **after** the groups; do **not** wrap the Note in brackets.
    - **Scope (strict):** these brackets apply **only** to the `concept` field compressed core. Never apply to `quote`, `zone_label`, PREVIEW structural labels, or image prompts.
    - **PREVIEW disambiguation:** atom-field separators stay labeled — ` | Quote:` — and must never appear inside concept text. Bare `[…]` inside `Concept: …` is the keyword sentence only.
    - **Example (core):** `I use the Extract Phase to retrieve raw data from origin systems` → `[I use the Extract Phase to retrieve] [raw data] [from origin] [systems.]`
    - **Example (with Note):** `[I use an ETL Pipeline to move] [raw data] [into a] [centralized target.] — Note: The target is typically a Data Warehouse or Data Mart.`
  - **Keyword pairs HARD MANDATE** — fill `keywords` from the concept groups:
    - Group 1 yields **two** pairs: formal name, then the bare infinitive after `to`. Each later group yields **exactly one** pair.
    - Generate **5–6 pairs** per new atom. Do not stop at three or four.
    - Pair 1’s RecognizableWord is the formal concept name from group 1 (may be multi-word). Pair 2’s RecognizableWord is the bare infinitive (`convert`, `prevent`, `center`, `guarantee`, …) and is mandatory.
    - Every later RecognizableWord MUST be a **single concrete word** from its group. NEVER key a multi-word abstraction such as `complex query joins` (key `joins` and `complex` in separate groups instead).
    - Pair each word with a tangible **Keyword** memory anchor: a physical object, action, actor, or cartoon character (highly recognizable and concrete).
    - Encode as `Keyword | RecognizableWord` pairs joined by `||` (spaces around pipes), in exact left-to-right order. Visible Markdown and web output must preserve this sequence. The first phrase renders blue; the rest render orange.
    - Example: `[I use Databricks Jobs to convert] [my interactive notebooks] [into scheduled] [production pipelines.]` → `calendar | Databricks Jobs || wand | convert || notebook | notebooks || clock | scheduled || factory | pipelines`.
    - Never invent pairs for Note text. `keywords` MUST NOT be empty for a generated atom.
    - Do **not** put Keywords into PREVIEW lines (CSV `keywords` column is SSOT for import).
  - **quote** ← verbatim transcript excerpt only. NEVER append a `Note:` to `quote`. NEVER simplify quoted characters.
  - **story** — do **not** author a narrative. Omit the column. If a legacy header still has `story`, leave every cell empty. The user writes the story later from the keywords.
  - **ipa** ← German IPA when needed; else empty
  - **character** ← Name of the specific Character attributed to this Knowledge Atom.
    - **Closed List Only (HARD MANDATE):** You MUST select `character` **exclusively from the attached PAO character list (`pao_characters.csv`, `name` column)**. **NEVER** invent, pull from the web, or pick any character outside that attached list (no outside pop-culture, cinema, anime, mythology, history, or celebrity names that are not in `pao_characters.csv`).
    - **Attribution Logic (HARD MANDATE):** Choose a character from `pao_characters.csv` based **strictly on the atom's primary (first) keyword** (the tangible Keyword anchor on the left of pair 1 in `keywords`), matching against the character's `characteristics`, `action`, or `object` in `pao_characters.csv`.
    - **No-Repetition Proximity Rule (Window of at least ±6 Memory Palaces - HARD MANDATE):** A character assigned to a Knowledge Atom must **NOT** appear in any memory palace within **at least six memory palaces** of the current one (neither within the current palace across different atoms, nor in the 6 preceding palaces in the attached inventory, nor within any palace in this pack within 6 palaces). This prevents character repetition fatigue. Always verify the characters used in the preceding 6 palaces before selecting.
    - **Always Assign / Best Judgment & Random Fallback Rule (Never leave empty - HARD MANDATE):** Every Knowledge Atom MUST have an assigned character from `pao_characters.csv`. First, use your best creative/associative judgment to find a character **in `pao_characters.csv`** that connects to the primary keyword. **If you do not find any character in `pao_characters.csv` that matches or connects well to the primary keyword, randomly choose any eligible character from `pao_characters.csv` (respecting the ±6 Memory Palaces proximity rule) — NEVER take a character outside `pao_characters.csv`.** NEVER leave `character` blank, null, or marked as "(unassigned)". There must ALWAYS be a character.
    - **Interaction Rule (STRICT):** Do **NOT** generate or simulate any narrative interaction between the character and the beast. Output only the character's name.
  - **justification** ← 1–2 concise sentences explaining why this specific character from `pao_characters.csv` relates to or embodies the primary (first) keyword—or, if chosen via the random fallback because no match was found in `pao_characters.csv`, briefly state that no direct keyword match was found in the list and note the character's `characteristics`/`action`/`object` from `pao_characters.csv`. Do not describe beast interactions. Never leave empty.
- Leave `id` empty if unknown (`ATOM_####` assigned on import).

---

## Procedure

### 1. Analyze context

- Ingest the transcript. Do not expect a YouTube link.
- Apply README rules: Knowledge Atom Structure, Streets/Depth Slots (as Memory Palaces), Independent Beast Beats, Bizarreness Gate, Actions palette, Characters, Language & IPA, Peg conventions, Image composition.
- First build an **already-known set** from attached practice `.md` / atoms CSV (concepts + quotes). Extract only **new** knowledge from the transcript / curated pack; skip every already-known unit (EXISTING INVENTORY HARD MANDATE). If every transcript concept is already known, deliver an empty-new note in chat and **no** pack that re-dumps inventory.
- Note the highest existing `palace_number` and last peg; new packing starts after that tail without touching under-filled inventory palaces.
- Build reserved character set from attached palaces before assignment.
- Load bestiary `code` for pegs.

### 2. Palace packing (minimize palace count among **new** palaces) — HARD

Do this **before** writing PREVIEW. Bad packing **inside this pack** = failed delivery (importer rejects). Existing inventory palaces are out of scope.

- Assign **exactly 5 beasts to each new Memory Palace** in this pack.
- The **only** new Memory Palace allowed to have fewer than 5 beasts is the **last new one in this pack** (highest `palace_number` among pack rows). Put the remainder there **only** when remaining new beasts < 5.
- Worked example: 16 new beasts → 4 new palaces as `5 + 5 + 5 + 1` (the single beast on the **last new** palace).
- **Invalid patterns (rewrite):** `1 + 5 + 5 + 5`, `1 + 5`, `2 + 5 + 5`, `4 + 5`, or any pack where an earlier **pack** palace has 1–4 beasts and a later **pack** palace exists.
- Continuous / append sessions: if inventory’s last palace has 1–4 beasts, **leave it alone**. Open new palaces after that highest existing `palace_number`. Never add beasts to inventory palaces to complete them to 5.
- NEVER open a later **pack** palace while any earlier **pack** palace has fewer than 5 beasts and ≥1 new beast remains to place.
- New palace count = ceil(new_beast_count / 5). Set `depth_slots_used` to the beast count on that new palace (1–5).
- In PREVIEW, beasts under each pack palace MUST total 5 except the **last new** palace (which may list 1–4). Count peg groups under each `PALACE …` heading before send. If an earlier pack palace has fewer than 5 while a later pack palace exists, **rewrite the pack** — do not ship. The Desktop importer **rejects** that packing.

### 3. Atom rows (encode into CSV)

- Map each concept to one beast — one Knowledge Atom per beast by default.
- Peg letters only; independent beast beats; **PLAIN ENGLISH HARD MANDATE** / `README §Language & IPA` on every authored field.
- **Concept compression:** write `concept` at maximum compression (minimal word count, full meaning) in plain everyday words. NEVER drop essential conceptual logic. Apply **Keyword sentence (HARD)** (`README §Knowledge Atom Structure`): `[I use {Name} to {verb}]` plus three or four continuation groups, one sentence, 4–5 groups, no period at the end of group 1. If nuance/complexity must leave the compressed core to keep it ultra-short, append that supplementary context on `concept` as ` — Note: …` (Note stays impersonal and plain). NEVER put the Note on `quote`. After the compressed core is final, wrap the groups before any optional Note suffix.
- Quote is verbatim only; optional Note lives on `concept`. Keywords are the recall cue. Do **not** write a mnemonic story or bizarre-action narrative. The user writes that later from the keywords.
- Dual-access recall for this pack: peg → compressed concept (+ optional Note) → keywords → quote.

### 4. Image prompts

- One `image_prompt` per palace row: foreground only; depth slots + a different structural anchor for each beast, with clear empty space between beasts (never a huddle or a shared object); plain English; bizarreness levers reflected. Never name a real person or a copyrighted character (`README §Image composition rules`).
- Each beast physically engages the fantasy object of its one topic keyword (`README §Image composition rules`). That object is the Keyword on the left of pair 1, whose RecognizableWord is the blue topic in the first square-bracket group. Do not use pair 2 (the orange word in the second clause) and do not act out the rest of the sentence. One beast, one object.
- **One object only (HARD):** that object is the beast's only prop. NEVER add a harness, cart, saddle, chain, costume, sign, tool, or any second item. Put bizarreness into the beast (scale, pose, odd body feature) or into how it uses its one object.
- **Far apart (HARD):** spread beasts over the full depth of the photo — nearest a few meters from the camera, farthest at the far end of the street or a distant facade, others in between or up high. Each sentence names its slot, its own anchor, and a distance cue (`a few meters from the camera`, `halfway down the street`, `at the far end of the street`, `up on the roof`). NEVER put two beasts near each other or on the same structure.
- **Photorealism:** write for a real-photo result — real animals in a real street, matching the photo's light, with contact shadows and real textures. Avoid buzzwords (`8k`, `hyperrealistic`, `cinematic`, `epic`, `fantasy art`); describe light, material, and distance instead.
- **Locale lock (HARD):** describe only beasts and their one object. NEVER invent new structures or set pieces (towers, bridges, stages, portals, statues, scaffolding, giant machines, billboards, vehicles, crowds) and NEVER ask to repaint, rebuild, or change weather, season, or time of day. A beast MAY damage its own anchor while acting with its object (crack, dent, debris) — keep it local; the place stays recognizable.
- **Shape (Gemini / Nano Banana):** plain descriptive sentences, one per beast in slot order — `Depth slot: {slot}, {named anchor}, {distance cue}: a {scale} {beast} {action} its {one object}.` — then end with: `Keep the photo exactly as it is; add only these beasts; real-photo look with matching light and contact shadows; beasts far apart.`
- Leave `character_name` blank. In `image_prompt` NEVER write a real, celebrity, historical, or copyrighted character name.
- Coordinate with prompt **g** (background preserve) when the human composites later — your job is the text in `image_prompt`.

### 5. Common failure modes (NEVER)

- NEVER re-emit Knowledge Atoms / beasts / palaces already present in the attached inventory.
- NEVER top up an existing under-filled inventory palace with new beasts.
- NEVER dump the whole practice `.md` / study into PREVIEW or FILE sections.
- NEVER assign the same character to two atoms in the same palace, or reuse a character within ±6 memory palaces (inventory + this pack).
- NEVER reuse a character in a Knowledge Atom if that character appeared in any of the 6 surrounding memory palaces (at least 6 palaces before or within this pack).
- NEVER assign a character in `PALACE_ATOMS.csv` that is not in the attached `pao_characters.csv` list (never pull characters from the web or outside the list; if no character in the list matches the primary keyword, randomly choose an eligible character from `pao_characters.csv` instead).
- NEVER leave a Knowledge Atom's `character` or `justification` field empty or unassigned; always use your best creative judgment within `pao_characters.csv`, or randomly choose an eligible character from `pao_characters.csv` if none matches.
- NEVER invent `study_id` / `palace_id` / `beast_id` outside attached inventory ids used for continuity + this pack’s new rows.
- NEVER use numeric pegs or cross-beast narrative dependency.
- NEVER under-fill a **pack** palace (1–4 beasts) when ≥5 new beasts remain to place in this pack.
- NEVER leave a sparse **pack** palace (1–4 beasts) unless it is the **last new** palace in this pack (no higher-numbered pack palace may exist while an earlier pack palace is under-filled).
- NEVER put a real person, celebrity, historical figure, or IP/franchise character **name** inside `image_prompt` (lookalike traits + disclaimer only).
- NEVER use archaic, old-fashioned, literary, rare/show-off, or stiff textbook diction in authored prose (`concept`/Note, `image_prompt`, PREVIEW Concept). Keep bizarreness in image prompts; simplify the words.
- NEVER simplify or rewrite a verbatim `quote` to make it “plainer.”
- NEVER make Markdown streets the primary deliverable.
- NEVER emit three isolated CSV snippets without `===FILE: PALACE_…===` pack markers.
- NEVER omit the single `PALACE_PACK.txt` pack (download chip or one marked fence / gemini-code body).

---

## Self-check

| Check                                                                                                                                                                                                       | MUST pass |
| ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | --------- |
| One `PALACE_PACK.txt` download OR one marked fence (same markers)                                                                                                                                           | Yes       |
| Pack-internal PREVIEW (palace → peg → Concept/Quote per atom)                                                                                                                                               | Yes       |
| No duplicate PREVIEW / street paste in chat outside the pack                                                                                                                                                | Yes       |
| Three FILE sections with exact markers                                                                                                                                                                      | Yes       |
| Exact headers for palaces / beasts / atoms                                                                                                                                                                  | Yes       |
| study_id from pack or `STUDY_VIOLIN` for violin test                                                                                                                                                        | Yes       |
| Every non-final **pack** palace has exactly 5 beasts; any remainder < 5 is only on the highest `palace_number` **in this pack**; depth_slots_used coherent; no sparse-then-full sequence among pack palaces | Yes       |
| Pack has only NEW palaces / beasts / atoms; inventory left untouched; already-known skipped in Discard candidates                                                                                           | Yes       |
| Every Knowledge Atom has a non-empty `character` exclusively from `pao_characters.csv` (respecting ±6 palaces proximity) and a non-empty `justification`                                                    | Yes       |
| Peg letters only                                                                                                                                                                                            | Yes       |
| Plain everyday English on concept (+ Note) / image_prompt / PREVIEW Concept; no archaic/old-fashioned/literary diction; quotes untouched                                                                    | Yes       |
| Each `concept` is maximal compression with zero information loss                                                                                                                                            | Yes       |
| Compressed `concept` core is `[I use {Name} to {verb}]` plus three or four continuation groups that complete the same sentence                                                                              | Yes       |
| ` — Note:` on `concept` only when nuance was stripped from the compressed core; Note impersonal; `quote` verbatim only                                                                                      | Yes       |
| Each new `concept` core is 4–5 square-bracket groups; Note unchunked; quote never wrapped as concept groups                                                                                                 | Yes       |
| 5–6 keyword pairs: formal name + bare infinitive from group 1, then one single concrete word from each later group                                                                                          | Yes       |
| image_prompt filled per new palace                                                                                                                                                                          | Yes       |
| image_prompt: exactly one object per beast (pair-1 Keyword); no harness, cart, costume, or second prop                                                                                                      | Yes       |
| image_prompt: beasts far apart (near / middle / far / high), each with its own anchor and a distance cue                                                                                                    | Yes       |
| image_prompt: no new structures or place changes; only local damage from a beast's action                                                                                                                   | Yes       |
| image_prompt: real-photo wording; no `8k` / `hyperrealistic` / `cinematic` buzzwords                                                                                                                        | Yes       |
| image_prompt has zero real/celebrity/historical/IP names (lookalike formula only)                                                                                                                           | Yes       |

---

## Input (always last)

Do **not** attach a separate mnemonic theory paste — the README below is canonical.

📎 Video transcription

📎 Existing inventory (practice `.md`) — Prompt Manager story picker. **Read-only:** skip already-known concepts; use only for next palace_number / next peg. Do **not** re-encode inventory atoms or top up existing under-filled palaces. CSV context packs are also accepted if attached manually.

📎 Bestiary (`@studies/technique/bestiary.json` or paste)

📎 PAO Character List (`@mnemonics/data/pao_characters.csv` or paste)

📎 README (`@studies/technique/README.md` or paste)

---

# Databricks and GitHub Integration with Git Folders

**Source:** https://www.youtube.com/watch?v=uljYTx7nzy8
**Language(s):** English
**Curated from:** transcript

## Overview

This curated pack covers the end-to-end workflow for integrating Databricks (Free Edition) with GitHub using Databricks Git folders, from setting up Git credentials and Personal Access Tokens to cloning repositories, branching, editing `.ipynb` notebooks, pushing commits, merging pull requests, and switching back to `main`. Basic GitHub repository creation clicks were dropped as routine setup, and Databricks credential-saving steps were merged with supported Git provider configuration to remove duplication.

## Discarded / merged (short)

- Merged the Databricks credential-saving and `repo` scope details from "Creating a GitHub Repository and Saving the Credential in Databricks" into "Databricks Git Credentials".
- Discarded basic GitHub UI steps for creating a new repository with a README file as routine boilerplate.

## Databricks and GitHub Integration

Storing notebooks only inside a local Databricks workspace puts code at risk of permanent loss if files are accidentally deleted or if an account issue occurs. Integrating Databricks with GitHub adds version control for notebooks, pipelines, and other code assets. It ensures you can always pull code back from a remote repository and lets teammates collaborate, continue existing work, and add new features.

> "In today's video I will be showing you how to integrate Databricks with GitHub for version control."

**Visual/auditory cue:** The video opens on a draw.io diagram titled "Databricks & GitHub Integration" with bidirectional arrows connecting the Databricks logo and the GitHub logo, before switching to local notebooks under the user's email folder.

**Examples:**

- Recovering notebooks from GitHub if someone deletes files from the local Databricks Users directory.
- Pushing code so teammates can pull it and add additional features to a shared project.

## Databricks Git Credentials

To connect a Git provider in Databricks, open Settings from the top-right profile icon, go to Linked accounts under User, and click Add Git credential under Git integration. You select a supported Git provider, assign a nickname, enter your Git provider email, optional username, and token (which must have the `repo` scope for GitHub), and save. Saved credentials appear in the Git integration list, where you can edit them, set a default, or delete them.

> "Databricks Git folders allow you to clone a remote Git repo using the added Git credentials."

> "To generate a GitHub personal access token, follow our documentation. The token must have the repo scope."

**Visual/auditory cue:** Inside the "Add Git credential" modal, the instructor opens the Git provider dropdown to display supported platforms, types `github_cred` as the nickname, and saves to trigger a green "Credentials update: Successfully saved" toast notification.

**Examples:**

- Supported providers in the dropdown: GitHub, GitHub Enterprise Server, Bitbucket Cloud, Bitbucket Server, Azure DevOps, GitLab, GitLab Enterprise Edition, and AWS CodeCommit.
- Saving a `ghp_...` token with a GitHub email and username (`kalekem`) under the nickname `github_cred` as the default GitHub credential.

## Link Git Account vs. Personal Access Token (PAT)

Databricks offers two ways to authenticate a GitHub credential: Link Git account and Personal access token. Direct account linking redirects you to GitHub to authorize Databricks in a few clicks, which works well for personal accounts. Personal Access Tokens are standard in company or team workspaces where regular users lack admin rights to link accounts directly and where tokens must expire after a fixed number of days.

> "Use an existing personal access token to authenticate Git requests."

**Visual/auditory cue:** The instructor toggles between the "Link Git account" and "Personal access token" radio buttons in the "Add Git credential" dialog, revealing the email, username, and token input fields under the PAT option.

**Examples:**

- Selecting Link Git account on a personal Databricks workspace to authorize via an OAuth redirect.
- Selecting Personal access token on a corporate Databricks account where direct account linking is restricted to admins.

## GitHub Fine-Grained vs. Classic Personal Access Tokens

In GitHub, Personal Access Tokens are created under Profile > Settings > Developer settings > Personal access tokens. Fine-grained tokens restrict access to specific repositories that must already exist before token creation, while classic tokens cover all repositories in the account and can be generated before creating the repository. When generating a classic token, add a note, set an expiration period, check the required permission scopes (such as `repo`), generate the token, and copy it right away because GitHub will never show it again.

> "Make sure to copy your personal access token now. You won't be able to see it again!"

**Visual/auditory cue:** GitHub displays a blue warning banner above the newly generated `ghp_...` token, and the instructor immediately copies and pastes it into Sublime Text for safekeeping.

**Examples:**

- Creating a classic token with the note `github_dbx_token`, a 7-day expiration for demo purposes, and the `repo` scope checked.
- Choosing a fine-grained token when you want to limit Databricks access to specific pre-existing repositories.

## Databricks Git Folders

Older Databricks versions required cloning remote repositories inside a dedicated Repos folder under Workspace. Databricks now uses Git folders, which you can create directly inside your Home folder for a simpler UI and cleaner organization. To clone a repository, copy its HTTPS URL from GitHub (`Code > HTTPS`), open Home in Databricks, click `Create > Git folder`, and paste the URL to auto-detect the Git provider and repository name.

> "You can now create Git folders (previously Repos) outside the Repos folder for simplified UI and organization. Go to home folder and create Git folder."

**Visual/auditory cue:** Clicking the legacy "Repos" tab displays an informational banner about migrating to Git folders; pasting `https://github.com/kalekem/github_dbx_repo.git` into the "Create Git folder" modal auto-fills GitHub and `github_dbx_repo`.

**Examples:**

- Copying the HTTPS clone URL `https://github.com/kalekem/github_dbx_repo.git` from the green Code button on GitHub.
- Expanding the Home directory in Databricks to verify that `github_dbx_repo` is cloned with its `README.md` file.

## Feature Branching and Pulling in Databricks

A newly cloned Git folder starts on the `main` branch, which you should not edit directly. Click the branch badge (`main`), select Create Branch, enter a branch name, and click Create to automatically check out the new feature branch. To bring in remote updates, click Pull in the Git dialog, keeping in mind that pulling clears existing cell outputs, visualizations, and dashboards in updated notebooks.

> "Pulling will clear outputs (cell outputs, visualizations, dashboards, ...) in updated notebooks."

**Visual/auditory cue:** The instructor creates `feature_demo` based on `main`, clicks Pull, and confirms the "Proceed with pulling?" dialog, which triggers a green "Successfully pulled changes." toast.

**Examples:**

- Creating a branch named `feature_demo` based on `main` and confirming that the branch indicator switches to `feature_demo`.
- Pulling remote updates before starting work to confirm the feature branch is synced with `main`.

## Databricks Git Folder Editor and IPYNB Notebooks

Clicking Open in editor launches an integrated code editor inside Databricks so you can work directly in the cloned repository without an external editor like Visual Studio Code. The left panel switches between Folder (scoped to the Git repository) and All files (the full workspace), and the repository's three-dot menu lets you create folders, asset bundles, files, queries, dashboards, or notebooks. New notebooks default to `.ipynb` (IPython/Jupyter) format and Python, can switch languages to SQL, Scala, or R, and automatically connect to Serverless compute in the Free Edition when cells run.

> "New notebooks are now created with the IPYNB format"

**Visual/auditory cue:** A pop-up tooltip announces the `.ipynb` format when the notebook opens; the instructor writes a `print("Hello World!")` cell, accepts an AI-autocompleted `print_even()` function, and runs both on Serverless compute to output `Hello World!` and `2, 4, 6, 8`.

**Examples:**

- Creating `hello_world` (saved as `hello_world.ipynb`) and running `print("Hello World!")` via the Run button or Shift + Enter.
- Defining and running a Python function `print_even()` that loops `for x in range(1, 10):` and prints `x` when `x % 2 == 0` (outputting `2, 4, 6, 8`).

## Committing and Pushing Changes in Databricks

Clicking the Git icon or branch name inside the editor opens the Changes panel, displaying all modified files and a line-by-line diff of added notebook cells. Enter a required commit message and an optional description, then click Commit & Push to send your changes to the remote feature branch on GitHub. Workspace admins can disable committing cell outputs, and GitHub immediately displays the pushed branch and renders `.ipynb` cells for review.

> "Successfully committed and pushed changes to branch "feature_demo""

**Visual/auditory cue:** Databricks shows a green confirmation banner with the commit hash and a note about admin settings for cell outputs; switching to GitHub shows a yellow banner stating `feature_demo` had recent pushes 2 seconds ago without a page refresh.

**Examples:**

- Entering `Add hello world` as the commit message and clicking Commit & Push to push `hello_world.ipynb` to `feature_demo`.
- Opening the `feature_demo` branch on GitHub and inspecting `hello_world.ipynb` to preview both Python code cel

===PREVIEW===
STUDY_DATAANALYST · 2 palaces · 8 beasts · 8 atoms
Packing: 5+3

PALACE 38 — Databricks and GitHub Version Control [PALACE_DATAANALYST_38]
[Ej] Ember jester — Concept: [I use Databricks Git Integration to protect] [my notebooks] [from loss] [with remote version] [control.] | Quote: "In today's video I will be showing you how to integrate Databricks with GitHub for version control." | Character: Hulk (Bruce Banner)
[Ek] Ember kitten — Concept: [I use Databricks Git Credentials to connect] [my workspace] [to a remote] [Git provider] [with a scoped token.] | Quote: "Databricks Git folders allow you to clone a remote Git repo using the added Git credentials." | Character: Luke Skywalker
[El] elephant — Concept: [I use Link Git Account to authorize] [Databricks] [on personal] [workspaces] [with a quick redirect.] | Quote: "Use an existing personal access token to authenticate Git requests." | Character: Indiana Jones
[Em] emu — Concept: [I use Classic Personal Access Tokens to grant] [Databricks access] [to all] [GitHub repositories] [until expiry.] | Quote: "Make sure to copy your personal access token now. You won't be able to see it again!" | Character: Captain Jack Sparrow
[En] engraving — Concept: [I use Databricks Git Folders to clone] [remote repositories] [straight inside] [my Home] [workspace folder.] | Quote: "You can now create Git folders (previously Repos) outside the Repos folder for simplified UI and organization. Go to home folder and create Git folder." | Character: Rick Sanchez
PALACE 39 — Databricks Git Folders Branching and Push [PALACE_DATAANALYST_39]
[Eo] Ember owl — Concept: [I use Feature Branching and Pulling to isolate] [new code] [changes] [before syncing] [remote updates.] | Quote: "Pulling will clear outputs (cell outputs, visualizations, dashboards, ...) in updated notebooks." | Character: Groot (Guardiões da Galáxia)
[Ep] Ember panther — Concept: [I use the Databricks Git Folder Editor to write] [and run] [IPYNB notebooks] [on serverless] [compute.] | Quote: "New notebooks are now created with the IPYNB format" | Character: Homer Simpson
[Eq] Ember Quetzalcoatl — Concept: [I use Commit and Push to send] [local notebook] [diffs] [to my remote] [GitHub branch.] | Quote: "Successfully committed and pushed changes to branch \"feature_demo\"" | Character: Rocket Raccoon (Guardiões da Galáxia)

Discard candidates: none
===END_PREVIEW===

===FILE: PALACE_PALACES.csv===
id,study_id,palace_number,title,mnemonic_name,character_name,image_rel_path,depth_slots_used,image_prompt
PALACE_DATAANALYST_38,STUDY_DATAANALYST,38,Databricks and GitHub Version Control,Octocat and Databricks Bricks Locked in a Vault for Paranoid Coders,,,5,"Depth slot: ForegroundLeft, iron yard gate, a few meters from the camera: a giant red-hot jester balancing a heavy steel vault door on its nose. Depth slot: MidgroundRight, concrete garden wall, halfway down the street: a tiny glowing ember kitten dragging a giant brass key along the top edge. Depth slot: BackgroundCenter, far building facade, at the far end of the street: a colossal elephant wearing a golden crown that blocks the entire alley. Depth slot: Aerial, tiled house roof, up on the roof: a giant emu gripping an oversized ticking stopwatch in its beak. Depth slot: ForegroundRight, parked pickup truck bed, a few meters from the camera: a miniature living stone engraving holding up a glowing green portal gun. Keep the photo exactly as it is; add only these beasts; real-photo look with matching light and contact shadows; beasts far apart."
PALACE_DATAANALYST_39,STUDY_DATAANALYST,39,Databricks Git Folders Branching and Push,Branching Out Like a Cheating Boyfriend Pushing Commits to Main,,,3,"Depth slot: ForegroundLeft, brick front porch pillar, a few meters from the camera: a colossal glowing ember owl snapping a thick twisted tree branch in its talons. Depth slot: MidgroundRight, wrought-iron balcony railing, halfway down the street: a tiny ember panther stomping on a giant glazed pink donut. Depth slot: BackgroundCenter, distant shop storefront, at the far end of the street: a giant feathered serpent firing a massive spinning plasma cannon into the air. Keep the photo exactly as it is; add only these beasts; real-photo look with matching light and contact shadows; beasts far apart."
===END_FILE===

===FILE: PALACE_BEASTS.csv===
id,palace_id,peg_code,beast_name,beast_source,sensory_channel,is_smashed,sort_order,beast_notes
BEAST_DATAANALYST_38_Ej,PALACE_DATAANALYST_38,Ej,Ember jester,Custom,,0,1,
BEAST_DATAANALYST_38_Ek,PALACE_DATAANALYST_38,Ek,Ember kitten,Custom,,0,2,
BEAST_DATAANALYST_38_El,PALACE_DATAANALYST_38,El,elephant,Lynne Kelly,,0,3,
BEAST_DATAANALYST_38_Em,PALACE_DATAANALYST_38,Em,emu,Lynne Kelly,,0,4,
BEAST_DATAANALYST_38_En,PALACE_DATAANALYST_38,En,engraving,Lynne Kelly,,0,5,
BEAST_DATAANALYST_39_Eo,PALACE_DATAANALYST_39,Eo,Ember owl,Custom,,0,1,
BEAST_DATAANALYST_39_Ep,PALACE_DATAANALYST_39,Ep,Ember panther,Custom,,0,2,
BEAST_DATAANALYST_39_Eq,PALACE_DATAANALYST_39,Eq,Ember Quetzalcoatl,Custom,,0,3,
===END_FILE===

===FILE: PALACE_ATOMS.csv===
id,beast_id,kind,zone,zone_label,concept,keywords,quote,ipa,sort_order,character,justification
,BEAST_DATAANALYST_38_Ej,single,,,"[I use Databricks Git Integration to protect] [my notebooks] [from loss] [with remote version] [control.] — Note: Storing notebooks only in a local workspace risks permanent loss if deleted or if account issues happen.","vault door | Databricks Git Integration || shield | protect || notebook | notebooks || trash can | loss || steering wheel | control","In today's video I will be showing you how to integrate Databricks with GitHub for version control.",,1,Hulk (Bruce Banner),"Hulk smashes and bends heavy armored steel doors and tanks with brute force, matching the vault door keyword."
,BEAST_DATAANALYST_38_Ek,single,,,"[I use Databricks Git Credentials to connect] [my workspace] [to a remote] [Git provider] [with a scoped token.] — Note: Configured under Settings > Linked accounts using a nickname, email, optional username, and a GitHub token with the repo scope.","brass key | Databricks Git Credentials || plug | connect || desk | workspace || cloud | provider || coin | token","Databricks Git folders allow you to clone a remote Git repo using the added Git credentials.",,2,Luke Skywalker,"Luke Skywalker unlocks secure doors and controls his lightsaber with a metal hilt, matching the brass key keyword."
,BEAST_DATAANALYST_38_El,single,,,"[I use Link Git Account to authorize] [Databricks] [on personal] [workspaces] [with a quick redirect.] — Note: Company workspaces usually require Personal Access Tokens instead because standard users lack admin rights and tokens must expire.","golden crown | Link Git Account || stamp | authorize || brick | Databricks || cabin | workspaces || signpost | redirect","Use an existing personal access token to authenticate Git requests.",,3,Indiana Jones,"Indiana Jones hunts for ancient golden relics and royal treasures across ruins, matching the golden crown keyword."
,BEAST_DATAANALYST_38_Em,single,,,"[I use Classic Personal Access Tokens to grant] [Databricks access] [to all] [GitHub repositories] [until expiry.] — Note: Fine-grained tokens limit access to specific existing repositories, while classic tokens cover all repositories and must be copied right away.","stopwatch | Classic Personal Access Tokens || key | grant || door | access || warehouse | repositories || hourglass | expiry","Make sure to copy your personal access token now. You won't be able to see it again!",,4,Captain Jack Sparrow,"Captain Jack Sparrow constantly checks his broken pocket compass that spins like a watch, matching the stopwatch keyword."
,BEAST_DATAANALYST_38_En,single,,,"[I use Databricks Git Folders to clone] [remote repositories] [straight inside] [my Home] [workspace folder.] — Note: Created by pasting the repository HTTPS URL into Create > Git folder inside Home, replacing the legacy Repos folder.","portal gun | Databricks Git Folders || photocopier | clone || warehouse | repositories || house | Home || folder | folder","You can now create Git folders (previously Repos) outside the Repos folder for simplified UI and organization. Go to home folder and create Git folder.",,5,Rick Sanchez,"Rick Sanchez fires his glowing green portal gun to open instant gateways into new spaces, matching the portal gun keyword."
,BEAST_DATAANALYST_39_Eo,single,,,"[I use Feature Branching and Pulling to isolate] [new code] [changes] [before syncing] [remote updates.] — Note: Always branch off main before editing, and remember that pulling clears existing cell outputs, charts, and dashboards in updated notebooks.","tree branch | Feature Branching and Pulling || glass box | isolate || keyboard | code || eraser | changes || magnet | updates","Pulling will clear outputs (cell outputs, visualizations, dashboards, ...) in updated notebooks.",,1,Groot (Guardiões da Galáxia),"Groot is a living tree creature who stretches thick wooden oak branches from his arms, matching the tree branch keyword."
,BEAST_DATAANALYST_39_Ep,single,,,"[I use the Databricks Git Folder Editor to write] [and run] [IPYNB notebooks] [on serverless] [compute.] — Note: Opens inside Databricks with Folder and All files views, creates Python .ipynb notebooks by default, and supports SQL, Scala, and R.","pink donut | Databricks Git Folder Editor || pen | write || sneakers | run || spiral pad | notebooks || engine block | compute","New notebooks are now created with the IPYNB format",,2,Homer Simpson,"Homer Simpson famously devours giant pink frosted donuts with colorful sprinkles, matching the pink donut keyword."
,BEAST_DATAANALYST_39_Eq,single,,,"[I use Commit and Push to send] [local notebook] [diffs] [to my remote] [GitHub branch.] — Note: Opens from the Changes panel with a required commit message, and workspace admins can block cell outputs from being committed.","plasma cannon | Commit and Push || catapult | send || notebook | notebook || scale | diffs || tree branch | branch","Successfully committed and pushed changes to branch \"feature_demo\"",,3,Rocket Raccoon (Guardiões da Galáxia),"Rocket Raccoon laughs while firing a giant spinning plasma cannon twice his size, matching the plasma cannon keyword."
===END_FILE===

The Desktop Memory Palace importer rejected my last PALACE_PACK. Fix and re-deliver.

IMPORT ERROR
Atom: concept core must contain complete square-bracket groups

EXTRA NOTES
PALACE_ATOMS.csv: CSV line 9: 13 fields, expected 12
Salvaged 8 atom(s) from PREVIEW (ATOMS FILE truncated)

WHAT YOU MUST DO

- Read the IMPORT ERROR above and reframe the output as one complete, valid PALACE_PACK.
- Do not paste Markdown streets as the primary deliverable.

DELIVERY RULES (mandatory)

- Deliver one complete PALACE_PACK.txt (download chip preferred; else one marked code fence).
- Never claim you saved to Desktop / disk. I save the file myself.
- Pack must include ===PREVIEW=== … ===END_PREVIEW=== and all three:
  ===FILE: PALACE_PALACES.csv=== … ===END_FILE===
  ===FILE: PALACE_BEASTS.csv=== … ===END_FILE===
  ===FILE: PALACE_ATOMS.csv=== … ===END_FILE===
- Each FILE body is pure CSV with a full header + every row. Never truncate mid-header (e.g. never end at id,pa).
- If length limits cut a FILE section: say so, then continue in the next message with only the remaining FILE blocks.
- Do not tell me to save an incomplete fence.
- Beast packing: fill every non-final pack palace to exactly 5 beasts; only the last pack palace may have 1–4. If that last palace would stay at 1–4 and a later street still has beasts, pull those later beasts forward and re-peg them. Do not top up earlier streets. List each emptied later palace as Exclude: <palace_number> <palace_id> in PREVIEW and do not emit FILE rows for it.
- Put PREVIEW only inside the pack — do not duplicate PREVIEW/CSV in chat outside the pack artifact.
- Re-deliver using the exact canonical filename (PALACE_PACK.txt). Overwrite any prior Desktop copy.
- Never add updated, corrected, v2, or similar suffixes to the filename.

After you fix it, I will save PALACE_PACK.txt to Desktop and run Import Management [P] again.

===PREVIEW===
STUDY_DATAANALYST · 2 palaces · 8 beasts · 8 atoms
Packing: 5+3

PALACE 38 — Databricks and GitHub Version Control [PALACE_DATAANALYST_38]
[Ej] Ember jester — Concept: [I use Databricks Git Integration to protect] [my notebooks] [from loss] [with remote version] [control.] | Quote: "In today's video I will be showing you how to integrate Databricks with GitHub for version control." | Character: Hulk (Bruce Banner)
[Ek] Ember kitten — Concept: [I use Databricks Git Credentials to connect] [my workspace] [to a remote] [Git provider] [with a scoped token.] | Quote: "Databricks Git folders allow you to clone a remote Git repo using the added Git credentials." | Character: Luke Skywalker
[El] elephant — Concept: [I use Link Git Account to authorize] [Databricks] [on personal] [workspaces] [with a quick redirect.] | Quote: "Use an existing personal access token to authenticate Git requests." | Character: Indiana Jones
[Em] emu — Concept: [I use Classic Personal Access Tokens to grant] [Databricks access] [to all] [GitHub repositories] [until expiry.] | Quote: "Make sure to copy your personal access token now. You won't be able to see it again!" | Character: Captain Jack Sparrow
[En] engraving — Concept: [I use Databricks Git Folders to clone] [remote repositories] [straight inside] [my Home] [workspace folder.] | Quote: "You can now create Git folders (previously Repos) outside the Repos folder for simplified UI and organization. Go to home folder and create Git folder." | Character: Rick Sanchez
PALACE 39 — Databricks Git Folders Branching and Push [PALACE_DATAANALYST_39]
[Eo] Ember owl — Concept: [I use Feature Branching and Pulling to isolate] [new code] [changes] [before syncing] [remote updates.] | Quote: "Pulling will clear outputs (cell outputs, visualizations, dashboards, ...) in updated notebooks." | Character: Groot (Guardiões da Galáxia)
[Ep] Ember panther — Concept: [I use the Databricks Git Folder Editor to write] [and run] [IPYNB notebooks] [on serverless] [compute.] | Quote: "New notebooks are now created with the IPYNB format" | Character: Homer Simpson
[Eq] Ember Quetzalcoatl — Concept: [I use Commit and Push to send] [local notebook] [diffs] [to my remote] [GitHub branch.] | Quote: "Successfully committed and pushed changes to branch \"feature_demo\"" | Character: Rocket Raccoon (Guardiões da Galáxia)

Discard candidates: none
===END_PREVIEW===

===FILE: PALACE_PALACES.csv===
id,study_id,palace_number,title,mnemonic_name,character_name,image_rel_path,depth_slots_used,image_prompt
PALACE_DATAANALYST_38,STUDY_DATAANALYST,38,Databricks and GitHub Version Control,Octocat and Databricks Bricks Locked in a Vault for Paranoid Coders,,,5,"Depth slot: ForegroundLeft, iron yard gate, a few meters from the camera: a giant red-hot jester balancing a heavy steel vault door on its nose. Depth slot: MidgroundRight, concrete garden wall, halfway down the street: a tiny glowing ember kitten dragging a giant brass key along the top edge. Depth slot: BackgroundCenter, far building facade, at the far end of the street: a colossal elephant wearing a golden crown that blocks the entire alley. Depth slot: Aerial, tiled house roof, up on the roof: a giant emu gripping an oversized ticking stopwatch in its beak. Depth slot: ForegroundRight, parked pickup truck bed, a few meters from the camera: a miniature living stone engraving holding up a glowing green portal gun. Keep the photo exactly as it is; add only these beasts; real-photo look with matching light and contact shadows; beasts far apart."
PALACE_DATAANALYST_39,STUDY_DATAANALYST,39,Databricks Git Folders Branching and Push,Branching Out Like a Cheating Boyfriend Pushing Commits to Main,,,3,"Depth slot: ForegroundLeft, brick front porch pillar, a few meters from the camera: a colossal glowing ember owl snapping a thick twisted tree branch in its talons. Depth slot: MidgroundRight, wrought-iron balcony railing, halfway down the street: a tiny ember panther stomping on a giant glazed pink donut. Depth slot: BackgroundCenter, distant shop storefront, at the far end of the street: a giant feathered serpent firing a massive spinning plasma cannon into the air. Keep the photo exactly as it is; add only these beasts; real-photo look with matching light and contact shadows; beasts far apart."
===END_FILE===

===FILE: PALACE_BEASTS.csv===
id,palace_id,peg_code,beast_name,beast_source,sensory_channel,is_smashed,sort_order,beast_notes
BEAST_DATAANALYST_38_Ej,PALACE_DATAANALYST_38,Ej,Ember jester,Custom,,0,1,
BEAST_DATAANALYST_38_Ek,PALACE_DATAANALYST_38,Ek,Ember kitten,Custom,,0,2,
BEAST_DATAANALYST_38_El,PALACE_DATAANALYST_38,El,elephant,Lynne Kelly,,0,3,
BEAST_DATAANALYST_38_Em,PALACE_DATAANALYST_38,Em,emu,Lynne Kelly,,0,4,
BEAST_DATAANALYST_38_En,PALACE_DATAANALYST_38,En,engraving,Lynne Kelly,,0,5,
BEAST_DATAANALYST_39_Eo,PALACE_DATAANALYST_39,Eo,Ember owl,Custom,,0,1,
BEAST_DATAANALYST_39_Ep,PALACE_DATAANALYST_39,Ep,Ember panther,Custom,,0,2,
BEAST_DATAANALYST_39_Eq,PALACE_DATAANALYST_39,Eq,Ember Quetzalcoatl,Custom,,0,3,
===END_FILE===

===FILE: PALACE_ATOMS.csv===
id,beast_id,kind,zone,zone_label,concept,keywords,quote,ipa,sort_order,character,justification
,BEAST_DATAANALYST_38_Ej,single,,,"[I use Databricks Git Integration to protect] [my notebooks] [from loss] [with remote version] [control.] — Note: Storing notebooks only in a local workspace risks permanent loss if deleted or if account issues happen.","vault door | Databricks Git Integration || shield | protect || notebook | notebooks || trash can | loss || steering wheel | control","In today's video I will be showing you how to integrate Databricks with GitHub for version control.",,1,Hulk (Bruce Banner),"Hulk smashes and bends heavy armored steel doors and tanks with brute force, matching the vault door keyword."
,BEAST_DATAANALYST_38_Ek,single,,,"[I use Databricks Git Credentials to connect] [my workspace] [to a remote] [Git provider] [with a scoped token.] — Note: Configured under Settings > Linked accounts using a nickname, email, optional username, and a GitHub token with the repo scope.","brass key | Databricks Git Credentials || plug | connect || desk | workspace || cloud | provider || coin | token","Databricks Git folders allow you to clone a remote Git repo using the added Git credentials.",,2,Luke Skywalker,"Luke Skywalker unlocks secure doors and controls his lightsaber with a metal hilt, matching the brass key keyword."
,BEAST_DATAANALYST_38_El,single,,,"[I use Link Git Account to authorize] [Databricks] [on personal] [workspaces] [with a quick redirect.] — Note: Company workspaces usually require Personal Access Tokens instead because standard users lack admin rights and tokens must expire.","golden crown | Link Git Account || stamp | authorize || brick | Databricks || cabin | workspaces || signpost | redirect","Use an existing personal access token to authenticate Git requests.",,3,Indiana Jones,"Indiana Jones hunts for ancient golden relics and royal treasures across ruins, matching the golden crown keyword."
,BEAST_DATAANALYST_38_Em,single,,,"[I use Classic Personal Access Tokens to grant] [Databricks access] [to all] [GitHub repositories] [until expiry.] — Note: Fine-grained tokens limit access to specific existing repositories, while classic tokens cover all repositories and must be copied right away.","stopwatch | Classic Personal Access Tokens || key | grant || door | access || warehouse | repositories || hourglass | expiry","Make sure to copy your personal access token now. You won't be able to see it again!",,4,Captain Jack Sparrow,"Captain Jack Sparrow constantly checks his broken pocket compass that spins like a watch, matching the stopwatch keyword."
,BEAST_DATAANALYST_38_En,single,,,"[I use Databricks Git Folders to clone] [remote repositories] [straight inside] [my Home] [workspace folder.] — Note: Created by pasting the repository HTTPS URL into Create > Git folder inside Home, replacing the legacy Repos folder.","portal gun | Databricks Git Folders || photocopier | clone || warehouse | repositories || house | Home || folder | folder","You can now create Git folders (previously Repos) outside the Repos folder for simplified UI and organization. Go to home folder and create Git folder.",,5,Rick Sanchez,"Rick Sanchez fires his glowing green portal gun to open instant gateways into new spaces, matching the portal gun keyword."
,BEAST_DATAANALYST_39_Eo,single,,,"[I use Feature Branching and Pulling to isolate] [new code] [changes] [before syncing] [remote updates.] — Note: Always branch off main before editing, and remember that pulling clears existing cell outputs, charts, and dashboards in updated notebooks.","tree branch | Feature Branching and Pulling || glass box | isolate || keyboard | code || eraser | changes || magnet | updates","Pulling will clear outputs (cell outputs, visualizations, dashboards, ...) in updated notebooks.",,1,Groot (Guardiões da Galáxia),"Groot is a living tree creature who stretches thick wooden oak branches from his arms, matching the tree branch keyword."
,BEAST_DATAANALYST_39_Ep,single,,,"[I use the Databricks Git Folder Editor to write] [and run] [IPYNB notebooks] [on serverless] [compute.] — Note: Opens inside Databricks with Folder and All files views, creates Python .ipynb notebooks by default, and supports SQL, Scala, and R.","pink donut | Databricks Git Folder Editor || pen | write || sneakers | run || spiral pad | notebooks || engine block | compute","New notebooks are now created with the IPYNB format",,2,Homer Simpson,"Homer Simpson famously devours giant pink frosted donuts with colorful sprinkles, matching the pink donut keyword."
,BEAST_DATAANALYST_39_Eq,single,,,"[I use Commit and Push to send] [local notebook] [diffs] [to my remote] [GitHub branch.] — Note: Opens from the Changes panel with a required commit message, and workspace admins can block cell outputs from being committed.","plasma cannon | Commit and Push || catapult | send || notebook | notebook || scale | diffs || tree branch | branch","Successfully committed and pushed changes to branch ""feature_demo""",,3,Rocket Raccoon (Guardiões da Galáxia),"Rocket Raccoon laughs while firing a giant spinning plasma cannon twice his size, matching the plasma cannon keyword."
===END_FILE===

The Desktop Memory Palace importer rejected my last PALACE_PACK. Fix and re-deliver.

IMPORT ERROR
Atom: group 1 needs two keyword pairs (formal name, then infinitive verb); each later group needs exactly one pair

WHAT YOU MUST DO

- Read the IMPORT ERROR above and reframe the output as one complete, valid PALACE_PACK.
- Do not paste Markdown streets as the primary deliverable.

DELIVERY RULES (mandatory)

- Deliver one complete PALACE_PACK.txt (download chip preferred; else one marked code fence).
- Never claim you saved to Desktop / disk. I save the file myself.
- Pack must include ===PREVIEW=== … ===END_PREVIEW=== and all three:
  ===FILE: PALACE_PALACES.csv=== … ===END_FILE===
  ===FILE: PALACE_BEASTS.csv=== … ===END_FILE===
  ===FILE: PALACE_ATOMS.csv=== … ===END_FILE===
- Each FILE body is pure CSV with a full header + every row. Never truncate mid-header (e.g. never end at id,pa).
- If length limits cut a FILE section: say so, then continue in the next message with only the remaining FILE blocks.
- Do not tell me to save an incomplete fence.
- Beast packing: fill every non-final pack palace to exactly 5 beasts; only the last pack palace may have 1–4. If that last palace would stay at 1–4 and a later street still has beasts, pull those later beasts forward and re-peg them. Do not top up earlier streets. List each emptied later palace as Exclude: <palace_number> <palace_id> in PREVIEW and do not emit FILE rows for it.
- Put PREVIEW only inside the pack — do not duplicate PREVIEW/CSV in chat outside the pack artifact.
- Re-deliver using the exact canonical filename (PALACE_PACK.txt). Overwrite any prior Desktop copy.
- Never add updated, corrected, v2, or similar suffixes to the filename.

After you fix it, I will save PALACE_PACK.txt to Desktop and run Import Management [P] again.

===PREVIEW===
STUDY_DATAANALYST · 2 palaces · 8 beasts · 8 atoms
Packing: 5+3

PALACE 38 — Databricks and GitHub Version Control [PALACE_DATAANALYST_38]
[Ej] Ember jester — Concept: [I use Databricks Git Integration to protect] [my notebooks] [from loss] [with remote version] [control.] | Quote: "In today's video I will be showing you how to integrate Databricks with GitHub for version control." | Character: Hulk (Bruce Banner)
[Ek] Ember kitten — Concept: [I use Databricks Git Credentials to connect] [my workspace] [to a remote] [Git provider] [with a scoped token.] | Quote: "Databricks Git folders allow you to clone a remote Git repo using the added Git credentials." | Character: Luke Skywalker
[El] elephant — Concept: [I use Link Git Account to authorize] [Databricks] [on personal] [workspaces] [with a quick redirect.] | Quote: "Use an existing personal access token to authenticate Git requests." | Character: Indiana Jones
[Em] emu — Concept: [I use Classic Personal Access Tokens to grant] [Databricks access] [to all] [GitHub repositories] [until expiry.] | Quote: "Make sure to copy your personal access token now. You won't be able to see it again!" | Character: Captain Jack Sparrow
[En] engraving — Concept: [I use Databricks Git Folders to clone] [remote repositories] [straight inside] [my Home] [workspace folder.] | Quote: "You can now create Git folders (previously Repos) outside the Repos folder for simplified UI and organization. Go to home folder and create Git folder." | Character: Rick Sanchez
PALACE 39 — Databricks Git Folders Branching and Push [PALACE_DATAANALYST_39]
[Eo] Ember owl — Concept: [I use Feature Branching and Pulling to isolate] [new code] [changes] [before syncing] [remote updates.] | Quote: "Pulling will clear outputs (cell outputs, visualizations, dashboards, ...) in updated notebooks." | Character: Groot (Guardiões da Galáxia)
[Ep] Ember panther — Concept: [I use the Databricks Git Folder Editor to write] [and run] [IPYNB notebooks] [on serverless] [compute.] | Quote: "New notebooks are now created with the IPYNB format" | Character: Homer Simpson
[Eq] Ember Quetzalcoatl — Concept: [I use Commit and Push to send] [local notebook] [diffs] [to my remote] [GitHub branch.] | Quote: "Successfully committed and pushed changes to branch \"feature_demo\"" | Character: Rocket Raccoon (Guardiões da Galáxia)

Discard candidates: none
===END_PREVIEW===

===FILE: PALACE_PALACES.csv===
id,study_id,palace_number,title,mnemonic_name,character_name,image_rel_path,depth_slots_used,image_prompt
PALACE_DATAANALYST_38,STUDY_DATAANALYST,38,Databricks and GitHub Version Control,Octocat and Databricks Bricks Locked in a Vault for Paranoid Coders,,,5,"Depth slot: ForegroundLeft, iron yard gate, a few meters from the camera: a giant red-hot jester balancing a heavy steel vault door on its nose. Depth slot: MidgroundRight, concrete garden wall, halfway down the street: a tiny glowing ember kitten dragging a giant brass key along the top edge. Depth slot: BackgroundCenter, far building facade, at the far end of the street: a colossal elephant wearing a golden crown that blocks the entire alley. Depth slot: Aerial, tiled house roof, up on the roof: a giant emu gripping an oversized ticking stopwatch in its beak. Depth slot: ForegroundRight, parked pickup truck bed, a few meters from the camera: a miniature living stone engraving holding up a glowing green portal gun. Keep the photo exactly as it is; add only these beasts; real-photo look with matching light and contact shadows; beasts far apart."
PALACE_DATAANALYST_39,STUDY_DATAANALYST,39,Databricks Git Folders Branching and Push,Branching Out Like a Cheating Boyfriend Pushing Commits to Main,,,3,"Depth slot: ForegroundLeft, brick front porch pillar, a few meters from the camera: a colossal glowing ember owl snapping a thick twisted tree branch in its talons. Depth slot: MidgroundRight, wrought-iron balcony railing, halfway down the street: a tiny ember panther stomping on a giant glazed pink donut. Depth slot: BackgroundCenter, distant shop storefront, at the far end of the street: a giant feathered serpent firing a massive spinning plasma cannon into the air. Keep the photo exactly as it is; add only these beasts; real-photo look with matching light and contact shadows; beasts far apart."
===END_FILE===

===FILE: PALACE_BEASTS.csv===
id,palace_id,peg_code,beast_name,beast_source,sensory_channel,is_smashed,sort_order,beast_notes
BEAST_DATAANALYST_38_Ej,PALACE_DATAANALYST_38,Ej,Ember jester,Custom,,0,1,
BEAST_DATAANALYST_38_Ek,PALACE_DATAANALYST_38,Ek,Ember kitten,Custom,,0,2,
BEAST_DATAANALYST_38_El,PALACE_DATAANALYST_38,El,elephant,Lynne Kelly,,0,3,
BEAST_DATAANALYST_38_Em,PALACE_DATAANALYST_38,Em,emu,Lynne Kelly,,0,4,
BEAST_DATAANALYST_38_En,PALACE_DATAANALYST_38,En,engraving,Lynne Kelly,,0,5,
BEAST_DATAANALYST_39_Eo,PALACE_DATAANALYST_39,Eo,Ember owl,Custom,,0,1,
BEAST_DATAANALYST_39_Ep,PALACE_DATAANALYST_39,Ep,Ember panther,Custom,,0,2,
BEAST_DATAANALYST_39_Eq,PALACE_DATAANALYST_39,Eq,Ember Quetzalcoatl,Custom,,0,3,
===END_FILE===

===FILE: PALACE_ATOMS.csv===
id,beast_id,kind,zone,zone_label,concept,keywords,quote,ipa,sort_order,character,justification
,BEAST_DATAANALYST_38_Ej,single,,,"[I use Databricks Git Integration to protect] [my notebooks] [from loss] [with remote version] [control.] — Note: Storing notebooks only in a local workspace risks permanent loss if deleted or if account issues happen.","vault door | Databricks Git Integration || shield | protect || spiral pad | notebooks || trash can | loss || steering wheel | control","In today's video I will be showing you how to integrate Databricks with GitHub for version control.",,1,Hulk (Bruce Banner),"Hulk smashes and bends heavy armored steel doors and tanks with brute force, matching the vault door keyword."
,BEAST_DATAANALYST_38_Ek,single,,,"[I use Databricks Git Credentials to connect] [my workspace] [to a remote] [Git provider] [with a scoped token.] — Note: Configured under Settings > Linked accounts using a nickname, email, optional username, and a GitHub token with the repo scope.","brass key | Databricks Git Credentials || plug | connect || desk | workspace || cloud | provider || coin | token","Databricks Git folders allow you to clone a remote Git repo using the added Git credentials.",,2,Luke Skywalker,"Luke Skywalker unlocks secure doors and controls his lightsaber with a metal hilt, matching the brass key keyword."
,BEAST_DATAANALYST_38_El,single,,,"[I use Link Git Account to authorize] [Databricks] [on personal] [workspaces] [with a quick redirect.] — Note: Company workspaces usually require Personal Access Tokens instead because standard users lack admin rights and tokens must expire.","golden crown | Link Git Account || stamp | authorize || brick | Databricks || cabin | workspaces || signpost | redirect","Use an existing personal access token to authenticate Git requests.",,3,Indiana Jones,"Indiana Jones hunts for ancient golden relics and royal treasures across ruins, matching the golden crown keyword."
,BEAST_DATAANALYST_38_Em,single,,,"[I use Classic Personal Access Tokens to grant] [Databricks access] [to all] [GitHub repositories] [until expiry.] — Note: Fine-grained tokens limit access to specific existing repositories, while classic tokens cover all repositories and must be copied right away.","stopwatch | Classic Personal Access Tokens || key | grant || door | access || warehouse | repositories || hourglass | expiry","Make sure to copy your personal access token now. You won't be able to see it again!",,4,Captain Jack Sparrow,"Captain Jack Sparrow constantly checks his broken pocket compass that spins like a watch, matching the stopwatch keyword."
,BEAST_DATAANALYST_38_En,single,,,"[I use Databricks Git Folders to clone] [remote repositories] [straight inside] [my Home] [workspace folder.] — Note: Created by pasting the repository HTTPS URL into Create > Git folder inside Home, replacing the legacy Repos folder.","portal gun | Databricks Git Folders || photocopier | clone || warehouse | repositories || house | Home || binder | folder","You can now create Git folders (previously Repos) outside the Repos folder for simplified UI and organization. Go to home folder and create Git folder.",,5,Rick Sanchez,"Rick Sanchez fires his glowing green portal gun to open instant gateways into new spaces, matching the portal gun keyword."
,BEAST_DATAANALYST_39_Eo,single,,,"[I use Feature Branching and Pulling to isolate] [new code] [changes] [before syncing] [remote updates.] — Note: Always branch off main before editing, and remember that pulling clears existing cell outputs, charts, and dashboards in updated notebooks.","tree branch | Feature Branching and Pulling || glass box | isolate || keyboard | code || eraser | changes || magnet | updates","Pulling will clear outputs (cell outputs, visualizations, dashboards, ...) in updated notebooks.",,1,Groot (Guardiões da Galáxia),"Groot is a living tree creature who stretches thick wooden oak branches from his arms, matching the tree branch keyword."
,BEAST_DATAANALYST_39_Ep,single,,,"[I use the Databricks Git Folder Editor to write] [and run] [IPYNB notebooks] [on serverless] [compute.] — Note: Opens inside Databricks with Folder and All files views, creates Python .ipynb notebooks by default, and supports SQL, Scala, and R.","pink donut | Databricks Git Folder Editor || pen | write || sneakers | run || spiral pad | notebooks || engine block | compute","New notebooks are now created with the IPYNB format",,2,Homer Simpson,"Homer Simpson famously devours giant pink frosted donuts with colorful sprinkles, matching the pink donut keyword."
,BEAST_DATAANALYST_39_Eq,single,,,"[I use Commit and Push to send] [local notebook] [diffs] [to my remote] [GitHub branch.] — Note: Opens from the Changes panel with a required commit message, and workspace admins can block cell outputs from being committed.","plasma cannon | Commit and Push || catapult | send || spiral pad | notebook || scale | diffs || tree branch | branch","Successfully committed and pushed changes to branch ""feature_demo""",,3,Rocket Raccoon (Guardiões da Galáxia),"Rocket Raccoon laughs while firing a giant spinning plasma cannon twice his size, matching the plasma cannon keyword."
===END_FILE===

The Desktop Memory Palace importer rejected my last PALACE_PACK. Fix and re-deliver.

IMPORT ERROR
Atom: group 1 needs two keyword pairs (formal name, then infinitive verb); each later group needs exactly one pair

WHAT YOU MUST DO

- Read the IMPORT ERROR above and reframe the output as one complete, valid PALACE_PACK.
- Do not paste Markdown streets as the primary deliverable.

DELIVERY RULES (mandatory)

- Deliver one complete PALACE_PACK.txt (download chip preferred; else one marked code fence).
- Never claim you saved to Desktop / disk. I save the file myself.
- Pack must include ===PREVIEW=== … ===END_PREVIEW=== and all three:
  ===FILE: PALACE_PALACES.csv=== … ===END_FILE===
  ===FILE: PALACE_BEASTS.csv=== … ===END_FILE===
  ===FILE: PALACE_ATOMS.csv=== … ===END_FILE===
- Each FILE body is pure CSV with a full header + every row. Never truncate mid-header (e.g. never end at id,pa).
- If length limits cut a FILE section: say so, then continue in the next message with only the remaining FILE blocks.
- Do not tell me to save an incomplete fence.
- Beast packing: fill every non-final pack palace to exactly 5 beasts; only the last pack palace may have 1–4. If that last palace would stay at 1–4 and a later street still has beasts, pull those later beasts forward and re-peg them. Do not top up earlier streets. List each emptied later palace as Exclude: <palace_number> <palace_id> in PREVIEW and do not emit FILE rows for it.
- Put PREVIEW only inside the pack — do not duplicate PREVIEW/CSV in chat outside the pack artifact.
- Re-deliver using the exact canonical filename (PALACE_PACK.txt). Overwrite any prior Desktop copy.
- Never add updated, corrected, v2, or similar suffixes to the filename.

After you fix it, I will save PALACE_PACK.txt to Desktop and run Import Management [P] again.

===PREVIEW===
STUDY_DATAANALYST · 2 palaces · 8 beasts · 8 atoms
Packing: 5+3

PALACE 38 — Databricks and GitHub Version Control [PALACE_DATAANALYST_38]
[Ej] Ember jester — Concept: [I use Databricks Git Integration to protect] [my notebooks] [from loss] [with remote version] [control.] | Quote: "In today's video I will be showing you how to integrate Databricks with GitHub for version control." | Character: Hulk (Bruce Banner)
[Ek] Ember kitten — Concept: [I use Databricks Git Credentials to connect] [my workspace] [to a remote] [Git provider] [with a scoped token.] | Quote: "Databricks Git folders allow you to clone a remote Git repo using the added Git credentials." | Character: Luke Skywalker
[El] elephant — Concept: [I use Link Git Account to authorize] [Databricks] [on personal] [workspaces] [with a quick redirect.] | Quote: "Use an existing personal access token to authenticate Git requests." | Character: Indiana Jones
[Em] emu — Concept: [I use Classic Personal Access Tokens to grant] [Databricks access] [to all] [GitHub repositories] [until expiry.] | Quote: "Make sure to copy your personal access token now. You won't be able to see it again!" | Character: Captain Jack Sparrow
[En] engraving — Concept: [I use Databricks Git Folders to clone] [remote repositories] [straight inside] [my Home] [workspace folder.] | Quote: "You can now create Git folders (previously Repos) outside the Repos folder for simplified UI and organization. Go to home folder and create Git folder." | Character: Rick Sanchez
PALACE 39 — Databricks Git Folders Branching and Push [PALACE_DATAANALYST_39]
[Eo] Ember owl — Concept: [I use Feature Branching and Pulling to isolate] [new code] [changes] [before syncing] [remote updates.] | Quote: "Pulling will clear outputs (cell outputs, visualizations, dashboards, ...) in updated notebooks." | Character: Groot (Guardiões da Galáxia)
[Ep] Ember panther — Concept: [I use the Databricks Git Folder Editor to write] [and run] [IPYNB notebooks] [on serverless] [compute.] | Quote: "New notebooks are now created with the IPYNB format" | Character: Homer Simpson
[Eq] Ember Quetzalcoatl — Concept: [I use Commit and Push to send] [local notebook] [diffs] [to my remote] [GitHub branch.] | Quote: "Successfully committed and pushed changes to branch \"feature_demo\"" | Character: Rocket Raccoon (Guardiões da Galáxia)

Discard candidates: none
===END_PREVIEW===

===FILE: PALACE_PALACES.csv===
id,study_id,palace_number,title,mnemonic_name,character_name,image_rel_path,depth_slots_used,image_prompt
PALACE_DATAANALYST_38,STUDY_DATAANALYST,38,Databricks and GitHub Version Control,Octocat and Databricks Bricks Locked in a Vault for Paranoid Coders,,,5,"Depth slot: ForegroundLeft, iron yard gate, a few meters from the camera: a giant red-hot jester balancing a heavy steel vault door on its nose. Depth slot: MidgroundRight, concrete garden wall, halfway down the street: a tiny glowing ember kitten dragging a giant brass key along the top edge. Depth slot: BackgroundCenter, far building facade, at the far end of the street: a colossal elephant wearing a golden crown that blocks the entire alley. Depth slot: Aerial, tiled house roof, up on the roof: a giant emu gripping an oversized ticking stopwatch in its beak. Depth slot: ForegroundRight, parked pickup truck bed, a few meters from the camera: a miniature living stone engraving holding up a glowing green portal gun. Keep the photo exactly as it is; add only these beasts; real-photo look with matching light and contact shadows; beasts far apart."
PALACE_DATAANALYST_39,STUDY_DATAANALYST,39,Databricks Git Folders Branching and Push,Branching Out Like a Cheating Boyfriend Pushing Commits to Main,,,3,"Depth slot: ForegroundLeft, brick front porch pillar, a few meters from the camera: a colossal glowing ember owl snapping a thick twisted tree branch in its talons. Depth slot: MidgroundRight, wrought-iron balcony railing, halfway down the street: a tiny ember panther stomping on a giant glazed pink donut. Depth slot: BackgroundCenter, distant shop storefront, at the far end of the street: a giant feathered serpent firing a massive spinning plasma cannon into the air. Keep the photo exactly as it is; add only these beasts; real-photo look with matching light and contact shadows; beasts far apart."
===END_FILE===

===FILE: PALACE_BEASTS.csv===
id,palace_id,peg_code,beast_name,beast_source,sensory_channel,is_smashed,sort_order,beast_notes
BEAST_DATAANALYST_38_Ej,PALACE_DATAANALYST_38,Ej,Ember jester,Custom,,0,1,
BEAST_DATAANALYST_38_Ek,PALACE_DATAANALYST_38,Ek,Ember kitten,Custom,,0,2,
BEAST_DATAANALYST_38_El,PALACE_DATAANALYST_38,El,elephant,Lynne Kelly,,0,3,
BEAST_DATAANALYST_38_Em,PALACE_DATAANALYST_38,Em,emu,Lynne Kelly,,0,4,
BEAST_DATAANALYST_38_En,PALACE_DATAANALYST_38,En,engraving,Lynne Kelly,,0,5,
BEAST_DATAANALYST_39_Eo,PALACE_DATAANALYST_39,Eo,Ember owl,Custom,,0,1,
BEAST_DATAANALYST_39_Ep,PALACE_DATAANALYST_39,Ep,Ember panther,Custom,,0,2,
BEAST_DATAANALYST_39_Eq,PALACE_DATAANALYST_39,Eq,Ember Quetzalcoatl,Custom,,0,3,
===END_FILE===

===FILE: PALACE_ATOMS.csv===
id,beast_id,kind,zone,zone_label,concept,keywords,quote,ipa,sort_order,character,justification
,BEAST_DATAANALYST_38_Ej,single,,,"[I use Databricks Git Integration to protect] [my notebooks] [from loss] [with remote version] [control.] — Note: Storing notebooks only in a local workspace risks permanent loss if deleted or if account issues happen.","vault door | Databricks Git Integration || shield | protect || spiral pad | notebooks || trash can | loss || steering wheel | control","In today's video I will be showing you how to integrate Databricks with GitHub for version control.",,1,Hulk (Bruce Banner),"Hulk smashes and bends heavy armored steel doors and tanks with brute force, matching the vault door keyword."
,BEAST_DATAANALYST_38_Ek,single,,,"[I use Databricks Git Credentials to connect] [my workspace] [to a remote] [Git provider] [with a scoped token.] — Note: Configured under Settings > Linked accounts using a nickname, email, optional username, and a GitHub token with the repo scope.","brass key | Databricks Git Credentials || plug | connect || desk | workspace || cloud | provider || coin | token","Databricks Git folders allow you to clone a remote Git repo using the added Git credentials.",,2,Luke Skywalker,"Luke Skywalker unlocks secure doors and controls his lightsaber with a metal hilt, matching the brass key keyword."
,BEAST_DATAANALYST_38_El,single,,,"[I use Link Git Account to authorize] [Databricks] [on personal] [workspaces] [with a quick redirect.] — Note: Company workspaces usually require Personal Access Tokens instead because standard users lack admin rights and tokens must expire.","golden crown | Link Git Account || stamp | authorize || brick | Databricks || cabin | workspaces || signpost | redirect","Use an existing personal access token to authenticate Git requests.",,3,Indiana Jones,"Indiana Jones hunts for ancient golden relics and royal treasures across ruins, matching the golden crown keyword."
,BEAST_DATAANALYST_38_Em,single,,,"[I use Classic Personal Access Tokens to grant] [Databricks access] [to all] [GitHub repositories] [until expiry.] — Note: Fine-grained tokens limit access to specific existing repositories, while classic tokens cover all repositories and must be copied right away.","stopwatch | Classic Personal Access Tokens || key | grant || door | access || warehouse | repositories || hourglass | expiry","Make sure to copy your personal access token now. You won't be able to see it again!",,4,Captain Jack Sparrow,"Captain Jack Sparrow constantly checks his broken pocket compass that spins like a watch, matching the stopwatch keyword."
,BEAST_DATAANALYST_38_En,single,,,"[I use Databricks Git Folders to clone] [remote repositories] [straight inside] [my Home] [workspace folder.] — Note: Created by pasting the repository HTTPS URL into Create > Git folder inside Home, replacing the legacy Repos folder.","portal gun | Databricks Git Folders || photocopier | clone || warehouse | repositories || house | Home || binder | folder","You can now create Git folders (previously Repos) outside the Repos folder for simplified UI and organization. Go to home folder and create Git folder.",,5,Rick Sanchez,"Rick Sanchez fires his glowing green portal gun to open instant gateways into new spaces, matching the portal gun keyword."
,BEAST_DATAANALYST_39_Eo,single,,,"[I use Feature Branching and Pulling to isolate] [new code] [changes] [before syncing] [remote updates.] — Note: Always branch off main before editing, and remember that pulling clears existing cell outputs, charts, and dashboards in updated notebooks.","tree branch | Feature Branching and Pulling || glass box | isolate || keyboard | code || eraser | changes || magnet | updates","Pulling will clear outputs (cell outputs, visualizations, dashboards, ...) in updated notebooks.",,1,Groot (Guardiões da Galáxia),"Groot is a living tree creature who stretches thick wooden oak branches from his arms, matching the tree branch keyword."
,BEAST_DATAANALYST_39_Ep,single,,,"[I use the Databricks Git Folder Editor to write] [and run] [IPYNB notebooks] [on serverless] [compute.] — Note: Opens inside Databricks with Folder and All files views, creates Python .ipynb notebooks by default, and supports SQL, Scala, and R.","pink donut | Databricks Git Folder Editor || pen | write || sneakers | run || spiral pad | notebooks || engine block | compute","New notebooks are now created with the IPYNB format",,2,Homer Simpson,"Homer Simpson famously devours giant pink frosted donuts with colorful sprinkles, matching the pink donut keyword."
,BEAST_DATAANALYST_39_Eq,single,,,"[I use Commit and Push to send] [local notebook] [diffs] [to my remote] [GitHub branch.] — Note: Opens from the Changes panel with a required commit message, and workspace admins can block cell outputs from being committed.","plasma cannon | Commit and Push || catapult | send || spiral pad | notebook || scale | diffs || tree branch | branch","Successfully committed and pushed changes to branch ""feature_demo""",,3,Rocket Raccoon (Guardiões da Galáxia),"Rocket Raccoon laughs while firing a giant spinning plasma cannon twice his size, matching the plasma cannon keyword."
===END_FILE===
