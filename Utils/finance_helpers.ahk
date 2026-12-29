; =============================================================================
; Utils module: finance_helpers.ahk
; CSV storage, Brazilian decimals, primary keys, seed/migration
; =============================================================================

global g_FinanceGui := false
global g_FinanceHotkeys := []
global g_FinanceMonth := ""
global g_FinanceNotifyQueue := []
global g_FinancePythonCmd := ""
global g_FinanceLastTxMutation := 0
global g_FinanceLastBudgetRecompute := 0
global FINANCE_BUDGET_DEFER_SAVE := true

Finance_DataDir() {
    dir := A_ScriptDir . "\finances\data"
    if (!DirExist(dir))
        DirCreate(dir)
    imported := dir . "\imported"
    if (!DirExist(imported))
        DirCreate(imported)
    return dir
}

Finance_OutputDir() {
    dir := A_ScriptDir . "\finances\output"
    if (!DirExist(dir))
        DirCreate(dir)
    return dir
}

Finance_PythonDir() {
    return A_ScriptDir . "\finances\python"
}

; Resolve a working Python launcher (work PCs often lack `python` on PATH).
Finance_FindPythonCmd() {
    global g_FinancePythonCmd, EFF_DIRECT_PYTHON_EXE_CACHE
    if (g_FinancePythonCmd != "")
        return g_FinancePythonCmd
    if (IsSet(EFF_DIRECT_PYTHON_EXE_CACHE) && EFF_DIRECT_PYTHON_EXE_CACHE) {
        direct := Runtime_FindPythonExe()
        if (direct != "") {
            g_FinancePythonCmd := direct
            return direct
        }
    }
    candidates := ["py -3", "py", "python3", "python"]
    for c in candidates {
        try {
            ec := RunWait(A_ComSpec . ' /c ' . c . ' -c "print(1)" >nul 2>&1', , "Hide")
            if (ec = 0) {
                g_FinancePythonCmd := c
                return c
            }
        } catch {
        }
    }
    localApps := EnvGet("LOCALAPPDATA")
    pathGlobs := [
        localApps . "\Programs\Python\Python3*\python.exe",
        EnvGet("ProgramFiles") . "\Python3*\python.exe",
        "C:\Python3*\python.exe"
    ]
    for g in pathGlobs {
        loop files g, "F" {
            try {
                ec := RunWait('"' . A_LoopFileFullPath . '" -c "print(1)"', , "Hide")
                if (ec = 0) {
                    g_FinancePythonCmd := '"' . A_LoopFileFullPath . '"'
                    return g_FinancePythonCmd
                }
            } catch {
            }
        }
    }
    return ""
}

Finance_SettingsPath() {
    return Finance_DataDir() . "\settings.ini"
}

Finance_EnsureData() {
    Finance_DataDir()
    Finance_EnsureSettings()
    if (!FileExist(Finance_DataDir() . "\categories.csv"))
        Finance_MigrateCategoriesFromIni()
    if (!FileExist(Finance_DataDir() . "\accounts.csv"))
        Finance_MigrateAccountsFromIni()
    if (!FileExist(Finance_DataDir() . "\credit_cards.csv"))
        Finance_SeedCreditCards()
    if (!FileExist(Finance_DataDir() . "\goals.csv"))
        Finance_SeedGoals()
    if (!FileExist(Finance_DataDir() . "\budgets.csv"))
        Finance_SeedBudgets()
    if (!FileExist(Finance_DataDir() . "\transactions.csv"))
        Finance_SeedTransactions()
    if (!FileExist(Finance_DataDir() . "\recurring_bills.csv"))
        Finance_SeedRecurringBills()
    Finance_MigrateCardInitialSpent()
    Finance_MigrateTransactionInstallments()
    Finance_MigrateCardDueDay()
    Finance_FixDefaultIds()
    Finance_FixOrphanCardExpenses()
    Finance_EnsureMonthBudgets(Finance_CurrentYearMonth())
}

; Backfill installment columns on transactions.csv (defaults: 1/1 unpaid).
Finance_MigrateTransactionInstallments() {
    path := Finance_DataDir() . "\transactions.csv"
    if (!FileExist(path))
        return
    txs := Finance_Load("transactions")
    if (!txs.Length)
        return
    need := false
    for tx in txs {
        if (!tx.Has("installments") || !tx.Has("installment_n") || !tx.Has("installment_group") || !tx.Has("paid")) {
            need := true
            break
        }
    }
    if (!need)
        return
    for tx in txs
        Finance_NormalizeTxInstallmentFields(tx)
    Finance_Save("transactions", txs)
}

; One-time: backfill initial_spent so Rebuild/schema match displayed current_spent.
Finance_MigrateCardInitialSpent() {
    cards := Finance_Load("credit_cards")
    if (!cards.Length)
        return
    need := false
    for c in cards {
        if (!c.Has("initial_spent") || Trim(c["initial_spent"]) = "") {
            need := true
            break
        }
    }
    if (!need)
        return
    for c in cards
        Finance_EnsureCardInitialSpent(c)
    Finance_Save("credit_cards", cards)
}

; Backfill due_day (payment day). Default = closing_day + 7 (wrapped 1-31).
Finance_MigrateCardDueDay() {
    path := Finance_DataDir() . "\credit_cards.csv"
    if (!FileExist(path))
        return
    cards := Finance_Load("credit_cards")
    if (!cards.Length)
        return
    need := false
    for c in cards {
        if (!c.Has("due_day") || Trim(c["due_day"]) = "") {
            need := true
            break
        }
    }
    if (!need)
        return
    for c in cards {
        if (c.Has("due_day") && Trim(c["due_day"]) != "")
            continue
        try cd := Integer(c.Has("closing_day") ? c["closing_day"] : 1)
        catch {
            cd := 1
        }
        if (cd < 1)
            cd := 1
        if (cd > 31)
            cd := 31
        dd := cd + 7
        if (dd > 31)
            dd -= 31
        if (dd < 1)
            dd := 1
        c["due_day"] := dd
    }
    Finance_Save("credit_cards", cards)
}

Finance_FixDefaultIds() {
    accs := Finance_Load("accounts")
    cards := Finance_Load("credit_cards")
    curAcc := Finance_Setting("General", "DefaultAccountId", "")
    if (curAcc != "" && Finance_FindById(accs, curAcc)) {
        ; Keep user/default account even after rename (id is stable).
    } else {
        acc := Finance_AccIdByNameContains("Mercado Pago main")
        if (acc = "")
            acc := Finance_AccIdByNameContains("checking")
        if (acc = "")
            acc := Finance_AccIdByNameContains("Mercado Pago")
        if (acc = "" && accs.Length)
            acc := accs[1]["id"]
        if (acc != "")
            Finance_SetSetting("General", "DefaultAccountId", acc)
        else
            Finance_SetSetting("General", "DefaultAccountId", "")
    }
    curCard := Finance_Setting("General", "PrimaryCardId", "")
    if (curCard != "" && Finance_FindById(cards, curCard)) {
        ; Keep primary card id.
    } else if (cards.Length) {
        Finance_SetSetting("General", "PrimaryCardId", cards[1]["id"])
    } else {
        Finance_SetSetting("General", "PrimaryCardId", "")
    }
}

Finance_EnsureSettings() {
    path := Finance_SettingsPath()
    if (FileExist(path))
        return
    content := "[Dashboard]`n"
        . "ShowBalance=1`n"
        . "ShowAccounts=1`n"
        . "ShowPies=1`n"
        . "ShowPerformance=1`n"
        . "ShowGoals=1`n"
        . "ShowBudgets=1`n"
        . "ShowRecurring=1`n"
        . "ShowNotifications=1`n"
        . "`n[General]`n"
        . "DefaultAccountId=ACC_MP_MAIN`n"
        . "PrimaryCardId=CARD_MP`n"
        . "NotifyBudgetExceeded=1`n"
        . "NotifyCardHighUsage=1`n"
        . "CardUsageWarnPct=80`n"
    Finance_WriteUtf8(path, content)
}

Finance_Setting(section, key, default := "") {
    val := IniRead(Finance_SettingsPath(), section, key, default)
    if (val = "ERROR")
        return default
    return val
}

Finance_SetSetting(section, key, value) {
    IniWrite(value, Finance_SettingsPath(), section, key)
}

Finance_WriteUtf8(path, content) {
    f := FileOpen(path, "w", "UTF-8")
    if (!f)
        throw Error("Could not write " . path)
    f.Write(content)
    f.Close()
}

Finance_ReadUtf8(path) {
    if (!FileExist(path))
        return ""
    f := FileOpen(path, "r", "UTF-8")
    if (!f)
        return ""
    text := f.Read()
    f.Close()
    if (SubStr(text, 1, 1) = Chr(0xFEFF))
        text := SubStr(text, 2)
    return text
}

; --- decimals (Brazilian comma) ---

Finance_NormalizeDot(str) {
    s := String(str)
    s := StrReplace(s, "`r", "")
    s := StrReplace(s, "`n", "")
    s := StrReplace(s, Chr(160), "")
    s := StrReplace(s, Chr(0x201C), "")
    s := StrReplace(s, Chr(0x201D), "")
    s := StrReplace(s, Chr(0x201E), "")
    s := Trim(s)
    s := StrReplace(s, "R$", "")
    s := StrReplace(s, " ", "")
    s := StrReplace(s, "`t", "")
    s := StrReplace(s, '"', "")
    if (s = "")
        return "0,00"
    neg := false
    if (SubStr(s, 1, 1) = "-") {
        neg := true
        s := SubStr(s, 2)
    }
    if (SubStr(s, 1, 1) = "+")
        s := SubStr(s, 2)
    lastComma := InStr(s, ",", , -1)
    lastDot := InStr(s, ".", , -1)
    if (lastComma && lastDot) {
        if (lastComma > lastDot)
            s := StrReplace(StrReplace(s, ".", ""), ",", ".")
        else
            s := StrReplace(s, ",", "")
    } else if (lastComma) {
        parts := StrSplit(s, ",")
        if (parts.Length = 2 && StrLen(parts[2]) <= 2) {
            s := StrReplace(s, ".", "")
            s := StrReplace(s, ",", ".")
        } else {
            s := StrReplace(s, ",", "")
        }
    } else if (lastDot) {
        parts := StrSplit(s, ".")
        if (parts.Length = 2 && StrLen(parts[2]) <= 2) {
            s := StrReplace(s, ",", "")
        } else {
            s := StrReplace(s, ".", "")
        }
    }
    if (neg)
        s := "-" . s
    return s
}

Finance_ParseDecimal(str) {
    n := Finance_NormalizeDot(str)
    if (n = "" || n = "-" || !IsNumber(n))
        return 0.0
    return Number(n)
}

Finance_FormatDecimal(num, decimals := 2) {
    n := Number(num)
    neg := n < 0
    if (neg)
        n := -n
    s := Format("{:0." . decimals . "f}", n)
    parts := StrSplit(s, ".")
    intPart := parts[1]
    frac := (parts.Length > 1) ? parts[2] : ""
    grouped := ""
    while (StrLen(intPart) > 3) {
        grouped := "." . SubStr(intPart, -3) . grouped
        intPart := SubStr(intPart, 1, StrLen(intPart) - 3)
    }
    grouped := intPart . grouped
    out := grouped . "," . frac
    return neg ? "-" . out : out
}

Finance_FormatCsvDecimal(num, decimals := 2) {
    n := Number(num)
    s := Format("{:0." . decimals . "f}", n)
    return StrReplace(s, ".", ",")
}

Finance_FormatBrl(num) {
    return "R$ " . Finance_FormatDecimal(num)
}

; --- CSV ---

Finance_SplitCsvLine(line) {
    fields := []
    i := 1
    len := StrLen(line)
    if (len && SubStr(line, len, 1) = "`r") {
        line := SubStr(line, 1, len - 1)
        len := StrLen(line)
    }
    ; AI and spreadsheet exports often use curly quotes around "78,10".
    line := StrReplace(line, Chr(0x201C), '"')
    line := StrReplace(line, Chr(0x201D), '"')
    line := StrReplace(line, Chr(0x201E), '"')
    while (i <= len) {
        ; " 78,10" and ` "78,10"` must stay one field; the comma is the decimal separator.
        j := i
        while (j <= len) {
            c0 := SubStr(line, j, 1)
            if (c0 != " " && c0 != "`t")
                break
            j += 1
        }
        if (j <= len && SubStr(line, j, 1) = '"')
            i := j
        if (SubStr(line, i, 1) = '"') {
            i += 1
            val := ""
            while (i <= len) {
                c := SubStr(line, i, 1)
                if (c = '"') {
                    if (i < len && SubStr(line, i + 1, 1) = '"') {
                        val .= '"'
                        i += 2
                        continue
                    }
                    i += 1
                    break
                }
                val .= c
                i += 1
            }
            fields.Push(val)
            k := i
            while (k <= len && (SubStr(line, k, 1) = " " || SubStr(line, k, 1) = "`t"))
                k += 1
            if (k <= len && SubStr(line, k, 1) = ",")
                i := k + 1
        } else {
            next := InStr(line, ",", false, i)
            if (!next) {
                fields.Push(SubStr(line, i))
                break
            }
            fields.Push(SubStr(line, i, next - i))
            i := next + 1
            if (i > len)
                fields.Push("")
        }
    }
    return fields
}

Finance_CsvEscape(val) {
    s := String(val)
    if (InStr(s, ",") || InStr(s, '"') || InStr(s, "`n") || InStr(s, "`r"))
        return '"' . StrReplace(s, '"', '""') . '"'
    return s
}

Finance_ReadCsv(fileName) {
    path := InStr(fileName, "\") || InStr(fileName, "/") ? fileName : Finance_DataDir() . "\" . fileName
    rows := []
    text := Finance_ReadUtf8(path)
    if (text = "")
        return rows
    text := StrReplace(text, "`r`n", "`n")
    text := StrReplace(text, "`r", "`n")
    lines := StrSplit(text, "`n")
    headers := []
    for idx, line in lines {
        if (Trim(line) = "")
            continue
        fields := Finance_SplitCsvLine(line)
        if (headers.Length = 0) {
            for h in fields
                headers.Push(Trim(h))
            continue
        }
        row := Map()
        loop headers.Length {
            key := headers[A_Index]
            row[key] := (A_Index <= fields.Length) ? fields[A_Index] : ""
        }
        rows.Push(row)
    }
    return rows
}

Finance_WriteCsv(fileName, rows, headers) {
    path := InStr(fileName, "\") || InStr(fileName, "/") ? fileName : Finance_DataDir() . "\" . fileName
    out := ""
    loop headers.Length {
        if (A_Index > 1)
            out .= ","
        out .= Finance_CsvEscape(headers[A_Index])
    }
    out .= "`n"
    for row in rows {
        loop headers.Length {
            if (A_Index > 1)
                out .= ","
            key := headers[A_Index]
            val := row.Has(key) ? row[key] : ""
            out .= Finance_CsvEscape(val)
        }
        out .= "`n"
    }
    Finance_WriteUtf8(path, out)
}

Finance_Headers(kind) {
    switch kind {
        case "transactions":
            return ["id", "date", "description", "amount", "type", "category_id", "account_id",
                "card_id", "transfer_account_id", "installments", "installment_n", "installment_group", "paid"]
        case "accounts":
            return ["id", "name", "icon", "initial_balance", "current_balance"]
        case "categories":
            return ["id", "name", "type", "parent_id", "color", "icon"]
        case "credit_cards":
            return ["id", "name", "limit", "initial_spent", "current_spent", "linked_account_id", "closing_day",
                "due_day"]
        case "goals":
            return ["id", "name", "current_amount", "target_amount", "target_date"]
        case "budgets":
            return ["year_month", "category_id", "planned_amount", "spent_amount"]
        case "recurring_bills":
            return ["id", "name", "icon", "monthly_amount"]
        default:
            return []
    }
}

Finance_NoteTxMutation() {
    global g_FinanceLastTxMutation
    g_FinanceLastTxMutation := A_TickCount
}

Finance_Save(kind, rows) {
    Finance_WriteCsv(kind . ".csv", rows, Finance_Headers(kind))
    if (kind = "transactions")
        Finance_NoteTxMutation()
}

Finance_Load(kind) {
    return Finance_ReadCsv(kind . ".csv")
}

Finance_FindById(rows, id) {
    for row in rows {
        if (row["id"] = id)
            return row
    }
    return false
}

Finance_NextId(prefix, rows, pad := 3) {
    maxN := 0
    for row in rows {
        id := row.Has("id") ? row["id"] : ""
        if (SubStr(id, 1, StrLen(prefix)) != prefix)
            continue
        rest := SubStr(id, StrLen(prefix) + 1)
        if (rest != "" && IsDigit(rest)) {
            n := Integer(rest)
            if (n > maxN)
                maxN := n
        }
    }
    return prefix . Format("{:0" . pad . "d}", maxN + 1)
}

Finance_SlugId(prefix, name, existing) {
    base := Finance_Slug(name)
    id := prefix . base
    if (!Finance_IdExists(existing, id))
        return id
    n := 2
    loop {
        cand := id . n
        if (!Finance_IdExists(existing, cand))
            return cand
        n += 1
    }
}

Finance_IdExists(rows, id) {
    for row in rows {
        if (row.Has("id") && row["id"] = id)
            return true
    }
    return false
}

Finance_Slug(name) {
    s := Finance_Unaccent(Trim(name))
    s := StrUpper(s)
    out := ""
    loop parse s {
        c := Ord(A_LoopField)
        if ((c >= 65 && c <= 90) || (c >= 48 && c <= 57))
            out .= A_LoopField
    }
    if (StrLen(out) > 8)
        out := SubStr(out, 1, 8)
    if (out = "")
        out := "X"
    return out
}

Finance_Unaccent(s) {
    pairs := [["á", "a"], ["à", "a"], ["â", "a"], ["ã", "a"], ["ä", "a"], ["é", "e"], ["ê", "e"], ["è", "e"],
    ["í", "i"], ["ó", "o"], ["ô", "o"], ["õ", "o"], ["ö", "o"], ["ú", "u"], ["ü", "u"], ["ç", "c"],
    ["Á", "A"], ["À", "A"], ["Â", "A"], ["Ã", "A"], ["É", "E"], ["Ê", "E"], ["Í", "I"], ["Ó", "O"],
    ["Ô", "O"], ["Õ", "O"], ["Ú", "U"], ["Ç", "C"]]
    for p in pairs
        s := StrReplace(s, p[1], p[2])
    return s
}

Finance_CurrentYearMonth() {
    return FormatTime(, "yyyy-MM")
}

Finance_ShiftMonth(yearMonth, delta) {
    parts := StrSplit(yearMonth, "-")
    y := Integer(parts[1])
    m := Integer(parts[2]) + delta
    while (m > 12) {
        m -= 12
        y += 1
    }
    while (m < 1) {
        m += 12
        y -= 1
    }
    return Format("{:04}-{:02}", y, m)
}

Finance_MonthLabel(yearMonth) {
    parts := StrSplit(yearMonth, "-")
    names := ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October",
        "November", "December"]
    m := Integer(parts[2])
    return names[m] . " " . parts[1]
}

Finance_Today() {
    return FormatTime(, "yyyy-MM-dd")
}

Finance_Yesterday() {
    return FormatTime(DateAdd(A_Now, -1, "Days"), "yyyy-MM-dd")
}

Finance_NormalizeDate(raw) {
    s := Trim(raw)
    if (s = "")
        return Finance_Today()
    if (RegExMatch(s, "^(\d{4})-(\d{2})-(\d{2})", &m))
        return m[1] . "-" . m[2] . "-" . m[3]
    if (RegExMatch(s, "^(\d{4})/(\d{2})/(\d{2})", &m))
        return m[1] . "-" . m[2] . "-" . m[3]
    if (RegExMatch(s, "^(\d{1,2})[/-](\d{1,2})[/-](\d{4})", &m)) {
        d := Integer(m[1])
        mo := Integer(m[2])
        y := m[3]
        return Format("{:04}-{:02}-{:02}", y, mo, d)
    }
    return SubStr(s, 1, 10)
}

Finance_TxInMonth(row, yearMonth) {
    d := row["date"]
    return (SubStr(d, 1, 7) = yearMonth)
}

Finance_TxSign(type, amount) {
    a := Finance_ParseDecimal(amount)
    if (type = "income")
        return a
    if (type = "expense" || type = "card_expense")
        return -a
    return 0.0
}

Finance_TypeLabel(type, cardId := "") {
    if (type = "transfer" && Trim(cardId) != "")
        return "Card payment"
    switch type {
        case "expense":
            return "Expense"
        case "income":
            return "Income"
        case "transfer":
            return "Transfer"
        case "card_expense":
            return "Credit card"
        case "adjustment":
            return "Adjustment"
        default:
            return type
    }
}

Finance_TxTypeDisplay(tx) {
    if (!IsObject(tx))
        return ""
    label := Finance_TypeLabel(tx["type"], tx.Has("card_id") ? tx["card_id"] : "")
    Finance_NormalizeTxInstallmentFields(tx)
    n := 1
    k := 1
    try n := Integer(tx["installments"])
    catch {
        n := 1
    }
    try k := Integer(tx["installment_n"])
    catch {
        k := 1
    }
    if (tx["type"] = "card_expense" && n > 1)
        label .= " " . k . "/" . n
    if (tx["type"] = "card_expense" && Finance_TxIsPaid(tx))
        label .= " · paid"
    return label
}

Finance_CatLabel(row) {
    if (!IsObject(row))
        return ""
    icon := row.Has("icon") ? Trim(row["icon"]) : ""
    name := row.Has("name") ? row["name"] : ""
    if (icon != "" && name != "")
        return icon . " " . name
    if (name != "")
        return name
    return icon
}

Finance_CatName(cats, id) {
    if (id = "")
        return ""
    row := Finance_FindById(cats, id)
    return row ? Finance_CatLabel(row) : "Unknown"
}

; Remap invented or legacy child ids from daily import onto main categories.
; Legacy subcategory strings (if present in old packs) are ignored.
Finance_ResolveImportCategory(cats, type, categoryId, subcategory := "") {
    categoryId := Trim(categoryId)
    t := StrLower(Trim(type))
    if (t = "transfer")
        return Map("category_id", "")
    row := Finance_FindById(cats, categoryId)
    if (row) {
        parentId := row.Has("parent_id") ? Trim(row["parent_id"]) : ""
        if (parentId = "")
            return Map("category_id", categoryId)
        ; Legacy pack used a child category id — promote to parent main.
        return Map("category_id", parentId)
    }
    lastResort := (t = "income") ? "CAT_OUTROS2" : "CAT_MATERIAI"
    if (t != "income" && t != "expense" && t != "card_expense")
        lastResort := ""
    return Map("category_id", lastResort)
}

; Resolve card_id for card_expense imports when the pack left it blank.
; Prefer explicit card_id → card linked to account_id → PrimaryCardId → first card.
Finance_ResolveImportCardId(cardId := "", accountId := "") {
    cards := Finance_Load("credit_cards")
    cardId := Trim(cardId)
    accountId := Trim(accountId)
    if (cardId != "" && Finance_FindById(cards, cardId))
        return cardId
    if (accountId != "") {
        for c in cards {
            linked := c.Has("linked_account_id") ? Trim(c["linked_account_id"]) : ""
            if (linked = accountId)
                return c["id"]
        }
    }
    primary := Trim(Finance_Setting("General", "PrimaryCardId", ""))
    if (primary != "" && Finance_FindById(cards, primary))
        return primary
    if (cards.Length)
        return cards[1]["id"]
    return ""
}

; Backfill card_expense rows that were saved without card_id (spent never updated).
Finance_FixOrphanCardExpenses() {
    txs := Finance_Load("transactions")
    changed := false
    for tx in txs {
        if (tx["type"] != "card_expense")
            continue
        if (Trim(tx.Has("card_id") ? tx["card_id"] : "") != "")
            continue
        tx["card_id"] := Finance_ResolveImportCardId("", tx.Has("account_id") ? tx["account_id"] : "")
        if (tx["card_id"] != "")
            changed := true
    }
    if (!changed)
        return false
    Finance_Save("transactions", txs)
    Finance_RebuildBalancesFromTransactions()
    return true
}

Finance_AccName(accs, id) {
    row := Finance_FindById(accs, id)
    return row ? row["name"] : id
}

Finance_NameOrUnknown(rows, id) {
    if (id = "")
        return ""
    row := Finance_FindById(rows, id)
    if (row && row.Has("name") && Trim(row["name"]) != "")
        return row["name"]
    return "Unknown"
}

; Human-readable account/card/transfer label for import preview and transaction list.
Finance_ImportAccountLabel(row, accs, cards) {
    t := row.Has("type") ? row["type"] : ""
    if (t = "card_expense") {
        cid := row.Has("card_id") ? row["card_id"] : ""
        if (cid != "")
            return Finance_NameOrUnknown(cards, cid)
        return Finance_NameOrUnknown(accs, row.Has("account_id") ? row["account_id"] : "")
    }
    if (t = "transfer") {
        src := Finance_NameOrUnknown(accs, row.Has("account_id") ? row["account_id"] : "")
        dest := Finance_NameOrUnknown(accs, row.Has("transfer_account_id") ? row["transfer_account_id"] : "")
        if (src != "" && dest != "")
            return src . " → " . dest
        return src != "" ? src : dest
    }
    return Finance_NameOrUnknown(accs, row.Has("account_id") ? row["account_id"] : "")
}

Finance_MainCategories(cats, type := "") {
    out := []
    for c in cats {
        if (c["parent_id"] != "")
            continue
        if (type != "" && c["type"] != type)
            continue
        out.Push(c)
    }
    return out
}

Finance_CanAddMainCategory(cats) {
    n := 0
    for c in cats {
        if (c["parent_id"] = "")
            n += 1
    }
    return n < 50
}

; Category dropdown for tx/import forms: mains (+ optional empty) and "+ New category…".
Finance_CatComboForType(cats, typeFilter := "", includeNew := true) {
    combo := Finance_ComboFromRows(Finance_MainCategories(cats, typeFilter), "id", "name", true, "icon")
    if (includeNew) {
        combo.names.Push("+ New category…")
        combo.ids.Push("__NEW_CAT__")
    }
    return combo
}

; Upsert [Name] geral= in categories-expenses.ini or categories-income.ini.
Finance_SyncCategoryToIni(name, type) {
    name := Trim(name)
    if (name = "")
        return
    t := StrLower(Trim(type))
    path := (t = "income")
        ? (A_ScriptDir . "\categories-income.ini")
        : (A_ScriptDir . "\categories-expenses.ini")
    if (!FileExist(path))
        return
    cur := IniRead(path, name, "geral", "")
    if (cur != "")
        return
    IniWrite("User-added category.", path, name, "geral")
}

; Create (or reuse) a main category by name+type. Returns row Map or false.
Finance_CatQuickAdd(name, type) {
    name := Trim(name)
    if (name = "")
        return false
    t := StrLower(Trim(type))
    if (t = "card_expense" || t = "adjustment")
        t := "expense"
    if (t != "income")
        t := "expense"
    cats := Finance_Load("categories")
    for c in cats {
        if (c["parent_id"] != "")
            continue
        if (c["type"] = t && StrLower(c["name"]) = StrLower(name))
            return c
    }
    if (!Finance_CanAddMainCategory(cats)) {
        Finance_Alert("Hard limit: 50 main categories.", "Categories")
        return false
    }
    id := Finance_SlugId("CAT_", name, cats)
    newRow := Map(
        "id", id,
        "name", name,
        "type", t,
        "parent_id", "",
        "color", Finance_ColorForIndex(cats.Length + 1),
        "icon", Finance_DefaultCatIcon(name)
    )
    cats.Push(newRow)
    Finance_Save("categories", cats)
    Finance_SyncCategoryToIni(name, t)
    return newRow
}

; Apply or reverse a transaction against account/card balances.
; reverse=true: undo a prior apply (delete expense credits the account; delete income debits).
; card_expense: only adjusts credit_cards.current_spent (not the linked bank account).
; Paying the card bill is a one-sided transfer via Finance_CardMarkPaid (debits linked
; account; card spent is reset separately via current_spent / initial_spent).
; Goals are not updated from transactions.
; Pass accs/cards objects and save:=false to batch-apply in memory (rebuild).
Finance_ApplyTransactionToBalances(tx, reverse := false, accs := 0, cards := 0, save := true) {
    ownLoad := !IsObject(accs)
    if (ownLoad) {
        accs := Finance_Load("accounts")
        cards := Finance_Load("credit_cards")
        save := true
    } else if (!IsObject(cards)) {
        cards := Finance_Load("credit_cards")
    }
    amt := Finance_ParseDecimal(tx["amount"])
    if (reverse)
        amt := -amt
    type := tx["type"]
    accId := tx["account_id"]
    if (type = "income" || type = "adjustment") {
        Finance_AdjustAccount(accs, accId, amt)
    } else if (type = "expense") {
        Finance_AdjustAccount(accs, accId, -amt)
    } else if (type = "card_expense") {
        if (!Finance_TxIsPaid(tx))
            Finance_AdjustCard(cards, tx["card_id"], amt)
    } else if (type = "transfer") {
        Finance_AdjustAccount(accs, accId, -amt)
        dest := tx.Has("transfer_account_id") ? tx["transfer_account_id"] : ""
        if (dest != "")
            Finance_AdjustAccount(accs, dest, amt)
    }
    if (save) {
        Finance_Save("accounts", accs)
        Finance_Save("credit_cards", cards)
    }
}

Finance_AdjustAccount(accs, id, delta) {
    if (id = "")
        return
    row := Finance_FindById(accs, id)
    if (!row)
        return
    cur := Finance_ParseDecimal(row["current_balance"])
    row["current_balance"] := Finance_FormatCsvDecimal(cur + delta)
}

Finance_AdjustCard(cards, id, delta) {
    if (id = "")
        return
    row := Finance_FindById(cards, id)
    if (!row)
        return
    cur := Finance_ParseDecimal(row["current_spent"])
    row["current_spent"] := Finance_FormatCsvDecimal(cur + delta)
}

Finance_ReplaceTransaction(oldTx, newTx, accs := 0, cards := 0, save := true) {
    ownLoad := !IsObject(accs)
    if (ownLoad) {
        accs := Finance_Load("accounts")
        cards := Finance_Load("credit_cards")
    } else if (!IsObject(cards)) {
        cards := Finance_Load("credit_cards")
    }
    if (IsObject(oldTx))
        Finance_ApplyTransactionToBalances(oldTx, true, accs, cards, false)
    Finance_ApplyTransactionToBalances(newTx, false, accs, cards, false)
    if (save) {
        Finance_Save("accounts", accs)
        Finance_Save("credit_cards", cards)
    }
}

; Net effect of all transactions on one account (same rules as ApplyTransactionToBalances).
Finance_AccountNetFromTransactions(accountId) {
    if (accountId = "")
        return 0.0
    net := 0.0
    for tx in Finance_Load("transactions") {
        amt := Finance_ParseDecimal(tx["amount"])
        type := tx["type"]
        if (type = "income" || type = "adjustment") {
            if (tx["account_id"] = accountId)
                net += amt
        } else if (type = "expense") {
            if (tx["account_id"] = accountId)
                net -= amt
        } else if (type = "transfer") {
            if (tx["account_id"] = accountId)
                net -= amt
            dest := tx.Has("transfer_account_id") ? tx["transfer_account_id"] : ""
            if (dest = accountId)
                net += amt
        }
    }
    return net
}

; Sum of unpaid card_expense amounts for one card (same rules as ApplyTransactionToBalances).
Finance_CardNetFromTransactions(cardId) {
    if (cardId = "")
        return 0.0
    net := 0.0
    for tx in Finance_Load("transactions") {
        if (tx["type"] = "card_expense" && tx["card_id"] = cardId && !Finance_TxIsPaid(tx))
            net += Finance_ParseDecimal(tx["amount"])
    }
    return net
}

Finance_TxIsPaid(tx) {
    if (!IsObject(tx))
        return false
    p := tx.Has("paid") ? Trim(tx["paid"]) : "0"
    return (p = "1" || StrLower(p) = "true" || StrLower(p) = "yes")
}

Finance_NormalizeTxInstallmentFields(tx) {
    if (!IsObject(tx))
        return
    n := 1
    if (tx.Has("installments") && Trim(tx["installments"]) != "") {
        try n := Integer(tx["installments"])
        catch {
            n := 1
        }
    }
    if (n < 1)
        n := 1
    k := 1
    if (tx.Has("installment_n") && Trim(tx["installment_n"]) != "") {
        try k := Integer(tx["installment_n"])
        catch {
            k := 1
        }
    }
    if (k < 1)
        k := 1
    if (k > n)
        k := n
    tx["installments"] := String(n)
    tx["installment_n"] := String(k)
    if (!tx.Has("installment_group") || Trim(tx["installment_group"]) = "")
        tx["installment_group"] := (n > 1 && tx.Has("id")) ? tx["id"] : ""
    if (!tx.Has("paid") || Trim(tx["paid"]) = "")
        tx["paid"] := "0"
}

Finance_DaysInMonth(y, m) {
    days := [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
    d := days[m]
    if (m = 2 && (Mod(y, 4) = 0 && (Mod(y, 100) != 0 || Mod(y, 400) = 0)))
        d := 29
    return d
}

; Parcel 1 = purchaseDate; parcel k uses closing_day in month +(k-1).
Finance_InstallmentDate(purchaseDate, parcelIndex, closingDay) {
    d := SubStr(purchaseDate, 1, 10)
    if (StrLen(d) < 10)
        d := Finance_Today()
    if (parcelIndex <= 1)
        return d
    parts := StrSplit(d, "-")
    y := Integer(parts[1])
    m := Integer(parts[2])
    cd := Integer(closingDay)
    if (cd < 1)
        cd := Integer(parts[3])
    if (cd < 1)
        cd := 1
    if (cd > 31)
        cd := 31
    m += (parcelIndex - 1)
    while (m > 12) {
        m -= 12
        y += 1
    }
    dim := Finance_DaysInMonth(y, m)
    day := cd > dim ? dim : cd
    return Format("{:04}-{:02}-{:02}", y, m, day)
}

Finance_SplitInstallmentAmounts(total, n) {
    out := []
    if (n < 1)
        n := 1
    cents := Round(total * 100)
    base := cents // n
    rem := cents - base * n
    loop n {
        c := base + (A_Index = n ? rem : 0)
        out.Push(c / 100.0)
    }
    return out
}

Finance_NextInstallmentGroupId(txs) {
    return Finance_NextId("IG", txs, 3)
}

; Build N card_expense rows from a purchase (amount = full total). Does not mutate txs except for id generation via a scratch copy.
Finance_BuildCardInstallmentRows(baseMap, n, txs, cards := 0) {
    Finance_NormalizeTxInstallmentFields(baseMap)
    try n := Integer(n)
    catch {
        n := 1
    }
    if (n < 1)
        n := 1
    total := Finance_ParseDecimal(baseMap["amount"])
    amounts := Finance_SplitInstallmentAmounts(total, n)
    purchaseDate := baseMap.Has("date") ? baseMap["date"] : Finance_Today()
    cardId := baseMap.Has("card_id") ? baseMap["card_id"] : ""
    closingDay := 1
    if (cardId != "") {
        if (!IsObject(cards))
            cards := Finance_Load("credit_cards")
        card := Finance_FindById(cards, cardId)
        if (card && card.Has("closing_day") && Trim(card["closing_day"]) != "") {
            try closingDay := Integer(card["closing_day"])
            catch {
                closingDay := 1
            }
        }
    }
    scratch := []
    for t in txs
        scratch.Push(t)
    groupId := ""
    if (n > 1) {
        groupId := baseMap.Has("installment_group") && Trim(baseMap["installment_group"]) != ""
            ? baseMap["installment_group"] : Finance_NextInstallmentGroupId(scratch)
    }
    rows := []
    loop n {
        row := Map()
        for k, v in baseMap
            row[k] := v
        row["id"] := Finance_NextId("TX", scratch)
        scratch.Push(row)
        row["amount"] := Finance_FormatCsvDecimal(amounts[A_Index])
        row["date"] := Finance_InstallmentDate(purchaseDate, A_Index, closingDay)
        row["installments"] := String(n)
        row["installment_n"] := String(A_Index)
        row["installment_group"] := groupId
        row["paid"] := baseMap.Has("paid") && Trim(baseMap["paid"]) != "" ? baseMap["paid"] : "0"
        if (n > 1) {
            desc := baseMap["description"]
            if (!RegExMatch(desc, " \(\d+/" . n . "\)$"))
                row["description"] := desc . " (" . A_Index . "/" . n . ")"
        }
        rows.Push(row)
    }
    return rows
}

Finance_CardUnpaidTotal(cardId, txs := 0) {
    if (cardId = "")
        return 0.0
    if (!IsObject(txs))
        txs := Finance_Load("transactions")
    tot := 0.0
    for tx in txs {
        if (tx["type"] = "card_expense" && tx["card_id"] = cardId && !Finance_TxIsPaid(tx))
            tot += Finance_ParseDecimal(tx["amount"])
    }
    return tot
}

Finance_SortUnpaidParcelsFifo(txs, cardId) {
    list := []
    for tx in txs {
        if (tx["type"] = "card_expense" && tx["card_id"] = cardId && !Finance_TxIsPaid(tx))
            list.Push(tx)
    }
    ; Insertion sort by date then installment_n
    i := 2
    while (i <= list.Length) {
        j := i
        while (j > 1) {
            a := list[j - 1]
            b := list[j]
            da := a["date"]
            db := b["date"]
            swap := false
            if (StrCompare(da, db) > 0)
                swap := true
            else if (da = db) {
                na := 1
                nb := 1
                try na := Integer(a.Has("installment_n") ? a["installment_n"] : 1)
                catch {
                }
                try nb := Integer(b.Has("installment_n") ? b["installment_n"] : 1)
                catch {
                }
                if (na > nb)
                    swap := true
            }
            if (!swap)
                break
            list[j - 1] := b
            list[j] := a
            j -= 1
        }
        i += 1
    }
    return list
}

; FIFO-settle unpaid parcels for amount. Mutates txs list (may insert split leftover).
; Returns settled amount (may be less if not enough unpaid).
Finance_FifoSettleCardPayment(cardId, payAmt, txs) {
    remain := payAmt
    if (remain <= 0)
        return 0.0
    parcels := Finance_SortUnpaidParcelsFifo(txs, cardId)
    settled := 0.0
    for tx in parcels {
        if (remain <= 0.00001)
            break
        amt := Finance_ParseDecimal(tx["amount"])
        if (amt <= remain + 0.00001) {
            tx["paid"] := "1"
            remain -= amt
            settled += amt
        } else {
            ; Split: paid portion + unpaid leftover
            paidAmt := remain
            leftAmt := amt - remain
            tx["amount"] := Finance_FormatCsvDecimal(paidAmt)
            tx["paid"] := "1"
            leftover := Map()
            for k, v in tx
                leftover[k] := v
            leftover["id"] := Finance_NextId("TX", txs)
            leftover["amount"] := Finance_FormatCsvDecimal(leftAmt)
            leftover["paid"] := "0"
            ; Keep same installment_n/group; description stays
            txs.Push(leftover)
            settled += paidAmt
            remain := 0
        }
    }
    return settled
}

Finance_SyncCardSpentFromUnpaid(cardId, cards := 0, txs := 0) {
    if (!IsObject(cards))
        cards := Finance_Load("credit_cards")
    if (!IsObject(txs))
        txs := Finance_Load("transactions")
    card := Finance_FindById(cards, cardId)
    if (!card)
        return cards
    unpaid := Finance_CardUnpaidTotal(cardId, txs)
    init := Finance_ParseDecimal(card.Has("initial_spent") ? card["initial_spent"] : "0,00")
    card["current_spent"] := Finance_FormatCsvDecimal(init + unpaid)
    return cards
}

Finance_CardNetFromTransactionsList(cardId, txs) {
    if (cardId = "")
        return 0.0
    net := 0.0
    for tx in txs {
        if (tx["type"] = "card_expense" && tx["card_id"] = cardId && !Finance_TxIsPaid(tx))
            net += Finance_ParseDecimal(tx["amount"])
    }
    return net
}

; Ensure initial_spent exists so rebuild preserves the displayed current_spent.
Finance_EnsureCardInitialSpent(card) {
    if (card.Has("initial_spent") && Trim(card["initial_spent"]) != "")
        return
    cur := Finance_ParseDecimal(card.Has("current_spent") ? card["current_spent"] : "0,00")
    card["initial_spent"] := Finance_FormatCsvDecimal(cur - Finance_CardNetFromTransactions(card["id"]))
}

; Reset account/card balances from initial_balance / initial_spent, then replay all transactions.
Finance_RebuildBalancesFromTransactions() {
    accs := Finance_Load("accounts")
    cards := Finance_Load("credit_cards")
    for a in accs {
        init := a.Has("initial_balance") ? a["initial_balance"] : "0,00"
        a["current_balance"] := init
    }
    for c in cards {
        Finance_EnsureCardInitialSpent(c)
        c["current_spent"] := c["initial_spent"]
    }
    txs := Finance_SortTransactionsByDateId(Finance_Load("transactions"))
    months := Map()
    for tx in txs {
        Finance_ApplyTransactionToBalances(tx, false, accs, cards, false)
        ym := SubStr(tx["date"], 1, 7)
        if (ym != "")
            months[ym] := true
    }
    Finance_Save("accounts", accs)
    Finance_Save("credit_cards", cards)
    for ym, _ in months
        Finance_RecomputeBudgetSpent(ym)
    return txs.Length
}

Finance_SortTransactionsByDateId(txs) {
    out := []
    for t in txs
        out.Push(t)
    n := out.Length
    if (n < 2)
        return out
    loop n - 1 {
        i := A_Index
        loop n - i {
            j := A_Index
            a := out[j]
            b := out[j + 1]
            swap := false
            if (StrCompare(a["date"], b["date"]) > 0)
                swap := true
            else if (a["date"] = b["date"] && StrCompare(a["id"], b["id"]) > 0)
                swap := true
            if (swap) {
                out[j] := b
                out[j + 1] := a
            }
        }
    }
    return out
}

Finance_MonthTotals(yearMonth) {
    txs := Finance_Load("transactions")
    inc := 0.0
    exp := 0.0
    for tx in txs {
        if (!Finance_TxInMonth(tx, yearMonth))
            continue
        t := tx["type"]
        a := Finance_ParseDecimal(tx["amount"])
        if (t = "income")
            inc += a
        else if (t = "expense" || t = "card_expense")
            exp += a
    }
    return { income: inc, expense: exp, balance: inc - exp }
}

Finance_TotalBalance() {
    accs := Finance_Load("accounts")
    tot := 0.0
    for a in accs
        tot += Finance_ParseDecimal(a["current_balance"])
    return tot
}

; Available cash = checking account balances minus all credit cards' current spent.
; Mirrors finances/python/data_aggregator.py:liquid_after_card().
Finance_AvailableCash() {
    accs := Finance_Load("accounts")
    cards := Finance_Load("credit_cards")
    byId := Map()
    for a in accs {
        aid := a.Has("id") ? Trim(a["id"]) : ""
        if (aid != "")
            byId[aid] := a
    }
    checkingIds := Map()
    defaultAccId := Trim(Finance_Setting("General", "DefaultAccountId", ""))
    if (defaultAccId != "")
        checkingIds[defaultAccId] := true
    for c in cards {
        linked := c.Has("linked_account_id") ? Trim(c["linked_account_id"]) : ""
        if (linked != "")
            checkingIds[linked] := true
    }
    if (checkingIds.Count = 0) {
        for a in accs {
            aid := a.Has("id") ? Trim(a["id"]) : ""
            name := a.Has("name") ? StrLower(a["name"]) : ""
            if (aid != "" && InStr(name, "checking"))
                checkingIds[aid] := true
        }
    }
    totalChecking := 0.0
    accCount := 0
    for aid, _ in checkingIds {
        if (!byId.Has(aid))
            continue
        totalChecking += Finance_ParseDecimal(byId[aid]["current_balance"])
        accCount += 1
    }
    totalCardSpent := 0.0
    cardCount := 0
    for c in cards {
        totalCardSpent += Finance_ParseDecimal(c["current_spent"])
        cardCount += 1
    }
    if (accCount = 0 || cardCount = 0)
        return { resolved: false, available: 0.0, checking: totalChecking, cardSpent: totalCardSpent }
    return {
        resolved: true,
        available: totalChecking - totalCardSpent,
        checking: totalChecking,
        cardSpent: totalCardSpent
    }
}

Finance_RecomputeBudgetSpent(yearMonth, force := false) {
    global g_FinanceLastTxMutation, g_FinanceLastBudgetRecompute, FINANCE_BUDGET_DEFER_SAVE
    if (FINANCE_BUDGET_DEFER_SAVE && !force
        && g_FinanceLastBudgetRecompute != 0
        && g_FinanceLastTxMutation <= g_FinanceLastBudgetRecompute)
        return Finance_Load("budgets")
    budgets := Finance_Load("budgets")
    txs := Finance_Load("transactions")
    cats := Finance_Load("categories")
    spentByCat := Map()
    for tx in txs {
        if (!Finance_TxInMonth(tx, yearMonth))
            continue
        if (tx["type"] != "expense" && tx["type"] != "card_expense")
            continue
        cid := tx["category_id"]
        cat := Finance_FindById(cats, cid)
        mainId := cid
        if (cat && cat["parent_id"] != "")
            mainId := cat["parent_id"]
        a := Finance_ParseDecimal(tx["amount"])
        spentByCat[mainId] := (spentByCat.Has(mainId) ? spentByCat[mainId] : 0.0) + a
    }
    changed := false
    for b in budgets {
        if (b["year_month"] != yearMonth)
            continue
        s := spentByCat.Has(b["category_id"]) ? spentByCat[b["category_id"]] : 0.0
        formatted := Finance_FormatCsvDecimal(s)
        if (!b.Has("spent_amount") || b["spent_amount"] != formatted) {
            b["spent_amount"] := formatted
            changed := true
        }
    }
    if (changed)
        Finance_Save("budgets", budgets)
    g_FinanceLastBudgetRecompute := A_TickCount
    return budgets
}

Finance_EnsureMonthBudgets(yearMonth) {
    budgets := Finance_Load("budgets")
    has := false
    for b in budgets {
        if (b["year_month"] = yearMonth) {
            has := true
            break
        }
    }
    if (has) {
        Finance_RecomputeBudgetSpent(yearMonth)
        return
    }
    prev := Finance_ShiftMonth(yearMonth, -1)
    copied := false
    for b in budgets {
        if (b["year_month"] = prev) {
            budgets.Push(Map(
                "year_month", yearMonth,
                "category_id", b["category_id"],
                "planned_amount", b["planned_amount"],
                "spent_amount", "0,00"
            ))
            copied := true
        }
    }
    if (copied)
        Finance_Save("budgets", budgets)
    Finance_RecomputeBudgetSpent(yearMonth)
}

Finance_Palette() {
    return ["#2ECC71", "#3498DB", "#9B59B6", "#E67E22", "#E74C3C", "#1ABC9C", "#F1C40F", "#34495E",
        "#16A085", "#27AE60", "#2980B9", "#8E44AD", "#D35400", "#C0392B", "#7F8C8D", "#2C3E50"]
}

Finance_ColorForIndex(i) {
    pal := Finance_Palette()
    return pal[Mod(i - 1, pal.Length) + 1]
}

; --- GUI shared ---

Finance_CloseGui() {
    global g_FinanceGui, g_FinanceHotkeys
    Finance_UnbindHotkeys()
    if (IsObject(g_FinanceGui)) {
        try g_FinanceGui.Destroy()
        catch {
        }
    }
    g_FinanceGui := false
}

Finance_UnbindHotkeys() {
    global g_FinanceHotkeys
    try HotIf(Finance_HotIfFinanceKeys)
    catch {
    }
    for item in g_FinanceHotkeys {
        try Hotkey(item, "Off")
        catch {
        }
    }
    g_FinanceHotkeys := []
    try HotIf()
    catch {
    }
}

Finance_HotkeyNoop(*) {
}

Finance_GuiFocusIsEdit() {
    global g_FinanceGui
    if (!IsObject(g_FinanceGui))
        return false
    try {
        focused := ControlGetFocus("ahk_id " g_FinanceGui.Hwnd)
        return (focused != "" && InStr(focused, "Edit") = 1)
    } catch {
        return false
    }
}

; Active finance window, but not while typing in an Edit (e.g. category search).
Finance_HotIfFinanceKeys(*) {
    global g_FinanceGui
    if (!IsObject(g_FinanceGui))
        return false
    try {
        if (!WinActive("ahk_id " g_FinanceGui.Hwnd))
            return false
        return !Finance_GuiFocusIsEdit()
    } catch {
        return false
    }
}

Finance_BindHotkeys(pairs) {
    global g_FinanceGui, g_FinanceHotkeys
    Finance_UnbindHotkeys()
    if (!IsObject(g_FinanceGui))
        return
    try HotIf(Finance_HotIfFinanceKeys)
    catch {
        return
    }
    for p in pairs {
        try {
            Hotkey(p[1], p[2], "On")
            g_FinanceHotkeys.Push(p[1])
        } catch {
        }
    }
    try HotIf()
    catch {
    }
}

Finance_CenterGui(guiObj, w := 920, h := 620) {
    MonitorGetWorkArea(MonitorGetPrimary(), &L, &T, &R, &B)
    x := L + ((R - L) - w) // 2
    y := T + ((B - T) - h) // 2
    guiObj.Show("x" . x . " y" . y . " w" . w . " h" . h)
}

Finance_Notify(msg, ms := 1800, accent := "") {
    if (accent = "")
        accent := BANNER_ACCENT_INFO
    try ShowCenteredOverlay_Utils(msg, ms, accent)
    catch {
        TrayTip("Finance", msg)
    }
}

Finance_DialogsBegin() {
    global g_FinanceGui
    try {
        if (IsObject(g_FinanceGui))
            g_FinanceGui.Opt("-AlwaysOnTop")
    } catch {
    }
}

Finance_DialogsEnd() {
    global g_FinanceGui
    try {
        if (IsObject(g_FinanceGui))
            g_FinanceGui.Opt("+AlwaysOnTop")
    } catch {
    }
}

Finance_OwnerOpt() {
    global g_FinanceGui
    hwnd := 0
    try {
        if (IsObject(g_FinanceGui))
            hwnd := g_FinanceGui.Hwnd
    } catch {
        hwnd := 0
    }
    return hwnd ? " Owner" . hwnd : ""
}

Finance_Confirm(msg, title := "Finance") {
    Finance_DialogsBegin()
    result := MsgBoxYesNo(msg, title, "YesNo Icon?" . Finance_OwnerOpt())
    Finance_DialogsEnd()
    return result = "Yes"
}

Finance_Alert(msg, title := "Finance") {
    Finance_DialogsBegin()
    MsgBox(msg, title, "Icon!" . Finance_OwnerOpt())
    Finance_DialogsEnd()
}

Finance_InputBox(prompt, title := "Finance", default := "") {
    Finance_DialogsBegin()
    result := InputBox(prompt, title, "w280", default)
    Finance_DialogsEnd()
    return result
}

Finance_CollectNotifications() {
    notes := []
    ym := Finance_CurrentYearMonth()
    Finance_RecomputeBudgetSpent(ym)
    if (Finance_Setting("General", "NotifyBudgetExceeded", "1") = "1") {
        cats := Finance_Load("categories")
        for b in Finance_Load("budgets") {
            if (b["year_month"] != ym)
                continue
            planned := Finance_ParseDecimal(b["planned_amount"])
            spent := Finance_ParseDecimal(b["spent_amount"])
            if (planned > 0 && spent > planned) {
                name := Finance_CatName(cats, b["category_id"])
                notes.Push("Budget exceeded: " . name . " (" . Finance_FormatBrl(spent) . " / " . Finance_FormatBrl(
                    planned) . ")")
            }
        }
    }
    if (Finance_Setting("General", "NotifyCardHighUsage", "1") = "1") {
        warn := Finance_ParseDecimal(Finance_Setting("General", "CardUsageWarnPct", "80"))
        for c in Finance_Load("credit_cards") {
            lim := Finance_ParseDecimal(c["limit"])
            spent := Finance_ParseDecimal(c["current_spent"])
            if (lim > 0 && (spent / lim) * 100 >= warn)
                notes.Push("Card " . c["name"] . " at " . Format("{:.0f}", (spent / lim) * 100) . "% of limit")
        }
    }
    today := Finance_Today()
    for g in Finance_Load("goals") {
        if (g["target_date"] != "" && StrCompare(g["target_date"], today) < 0) {
            cur := Finance_ParseDecimal(g["current_amount"])
            tgt := Finance_ParseDecimal(g["target_amount"])
            if (tgt <= 0 || cur < tgt)
                notes.Push("Goal past target date: " . g["name"])
        }
    }
    return notes
}

Finance_ComboFromRows(rows, idKey := "id", nameKey := "name", includeEmpty := false, iconKey := "") {
    names := []
    ids := []
    if (includeEmpty) {
        names.Push("(none)")
        ids.Push("")
    }
    for r in rows {
        label := r[nameKey]
        if (iconKey != "" && r.Has(iconKey) && Trim(r[iconKey]) != "")
            label := label . " " . Trim(r[iconKey])
        names.Push(label)
        ids.Push(r[idKey])
    }
    return { names: names, ids: ids }
}

Finance_ComboIndex(ids, id) {
    loop ids.Length {
        if (ids[A_Index] = id)
            return A_Index
    }
    return 1
}

; --- seed / migration ---

Finance_IniSections(path) {
    sections := []
    text := Finance_ReadUtf8(path)
    if (text = "")
        return sections
    loop parse text, "`n", "`r" {
        line := Trim(A_LoopField)
        if (SubStr(line, 1, 1) = "[" && SubStr(line, -1) = "]")
            sections.Push(SubStr(line, 2, StrLen(line) - 2))
    }
    return sections
}

Finance_DefaultCatIcon(name := "") {
    static icons := Map(
        "Adjustment", "⚖️",
        "Food", "🍽️",
        "Beauty", "💄",
        "Hairdresser", "💇",
        "Tattoo, piercing and earrings", "💉",
        "Car", "🚗",
        "Phone", "📱",
        "Shopping", "🛍️",
        "Household bills", "🏠",
        "Education", "📚",
        "Electronics", "💻",
        "Loan", "💳",
        "Humanitarian", "🤝",
        "Taxes", "🧾",
        "Investment income tax", "📉",
        "Games", "🎮",
        "Leisure", "🎉",
        "Bars and clubs", "🍸",
        "Drinks", "🥤",
        "Events", "🎫",
        "Restaurants", "🍴",
        "Travel", "✈️",
        "Misc materials", "🧰",
        "Home", "🏡",
        "Collectibles", "🧸",
        "Adult", "🔒",
        "Groceries", "🛒",
        "Food items", "🥫",
        "Grocery drinks", "🧃",
        "Frozen and deli", "🧊",
        "Personal care", "🧴",
        "Produce", "🥬",
        "Other", "✳️",
        "Bakery", "🥖",
        "Stationery", "✏️",
        "Cleaning products", "🧹",
        "Furniture", "🛋️",
        "Moving", "📦",
        "Banking", "🏦",
        "Pets", "🐾",
        "Clothing", "👕",
        "Costume", "🎭",
        "Health", "❤️",
        "Appointments", "🩺",
        "Medical supplies", "🩹",
        "Medicine", "💊",
        "Services", "🔧",
        "Transport", "🚌",
        "Subscriptions", "📺",
        "Bonus", "🎁",
        "Investments", "📈",
        "São Paulo tax rebate", "🏛️",
        "Prizes", "🏆",
        "Gift", "🎀",
        "Salary adjustment", "🔧",
        "Refund", "↩️",
        "Side income", "💡",
        "Income tax refund", "💰",
        "Salary", "💼",
        "Transfer", "🔄",
        "Sale", "🏷️"
    )
    if (name != "" && icons.Has(name))
        return icons[name]
    return "🏷️"
}

Finance_MigrateCategoriesFromIni() {
    rows := []
    palI := 1
    expensePath := A_ScriptDir . "\categories-expenses.ini"
    incomePath := A_ScriptDir . "\categories-income.ini"
    if (FileExist(expensePath)) {
        for section in Finance_IniSections(expensePath) {
            mainId := Finance_SlugId("CAT_", section, rows)
            rows.Push(Map("id", mainId, "name", section, "type", "expense", "parent_id", "",
                "color", Finance_ColorForIndex(palI), "icon", Finance_DefaultCatIcon(section)))
            palI += 1
        }
    }
    if (FileExist(incomePath)) {
        for section in Finance_IniSections(incomePath) {
            mainId := Finance_SlugId("CAT_", section, rows)
            rows.Push(Map("id", mainId, "name", section, "type", "income", "parent_id", "",
                "color", Finance_ColorForIndex(palI), "icon", Finance_DefaultCatIcon(section)))
            palI += 1
        }
    }
    if (rows.Length = 0) {
        rows.Push(Map("id", "CAT_OUTROS", "name", "Other", "type", "expense", "parent_id", "",
            "color", "#7F8C8D", "icon", Finance_DefaultCatIcon("Other")))
        rows.Push(Map("id", "CAT_SALARIO", "name", "Salary", "type", "income", "parent_id", "",
            "color", "#3498DB", "icon", Finance_DefaultCatIcon("Salary")))
    }
    Finance_Save("categories", rows)
}

Finance_MigrateAccountsFromIni() {
    rows := []
    path := A_ScriptDir . "\accounts.ini"
    icons := Map(
        "BoschLife", "🏦",
        "FGTS", "🏛️",
        "Meal voucher", "🍽️",
        "Meli dólares", "💵",
        "Mercado Pago long-term", "📈",
        "Mercado Pago main account", "💳",
        "Mercado Pago short-term", "💰",
        "Nubank Main", "🟣",
        "Transition money", "🔄"
    )
    balances := Map(
        "BoschLife", "23481,62",
        "FGTS", "54104,01",
        "Meal voucher", "0,00",
        "Meli dólares", "0,00",
        "Mercado Pago long-term", "43265,02",
        "Mercado Pago main account", "48004,95",
        "Mercado Pago short-term", "5000,00",
        "Nubank Main", "5000,00",
        "Transition money", "0,00"
    )
    names := FileExist(path) ? Finance_IniSections(path) : ["Mercado Pago main account", "Nubank Main"]
    for name in names {
        id := Finance_SlugId("ACC_", name, rows)
        icon := icons.Has(name) ? icons[name] : "🏦"
        bal := balances.Has(name) ? balances[name] : "0,00"
        ; long-term name in INI is without "s..."
        if (InStr(name, "long-term")) {
            icon := "📈"
            if (!balances.Has(name))
                bal := "43265,02"
        }
        rows.Push(Map("id", id, "name", name, "icon", icon, "initial_balance", bal, "current_balance", bal))
    }
    Finance_Save("accounts", rows)
}

Finance_SeedCreditCards() {
    accs := Finance_Load("accounts")
    linked := "ACC_MPMAIN"
    for a in accs {
        if (InStr(a["name"], "Mercado Pago main")) {
            linked := a["id"]
            break
        }
    }
    rows := []
    rows.Push(Map("id", "CARD_MP", "name", "Mercado Pago", "limit", "12000,00",
        "initial_spent", "0,00", "current_spent", "2010,22", "linked_account_id", linked, "closing_day", "9", "due_day",
        "16"))
    Finance_Save("credit_cards", rows)
}

Finance_SeedGoals() {
    rows := []
    rows.Push(Map("id", "GOAL_PREV", "name", "Private pension", "current_amount", "16733,13",
        "target_amount", "926400,00", "target_date", "2062-01-01"))
    rows.Push(Map("id", "GOAL_EMERG", "name", "Emergency fund", "current_amount", "2141,14",
        "target_amount", "18000,00", "target_date", "2099-11-01"))
    rows.Push(Map("id", "GOAL_FATHER", "name", "Father's money", "current_amount", "10000,00",
        "target_amount", "10000,00", "target_date", "2026-09-15"))
    rows.Push(Map("id", "GOAL_ALEM", "name", "Germany", "current_amount", "22314,00",
        "target_amount", "50000,00", "target_date", ""))
    rows.Push(Map("id", "GOAL_ALEM2", "name", "Germany (Leonardo share)", "current_amount", "500,00",
        "target_amount", "15000,00", "target_date", ""))
    rows.Push(Map("id", "GOAL_CARRO", "name", "New car", "current_amount", "600,00",
        "target_amount", "40000,00", "target_date", "2026-01-01"))
    rows.Push(Map("id", "GOAL_TERR", "name", "Land down payment", "current_amount", "7218,73",
        "target_amount", "40000,00", "target_date", "2026-01-01"))
    rows.Push(Map("id", "GOAL_NCAR", "name", "New car", "current_amount", "32000,00",
        "target_amount", "70000,00", "target_date", "2026-01-01"))
    Finance_Save("goals", rows)
}

Finance_CatIdByName(name) {
    for c in Finance_Load("categories") {
        if (c["name"] = name && c["parent_id"] = "")
            return c["id"]
    }
    return ""
}

Finance_AccIdByNameContains(needle) {
    for a in Finance_Load("accounts") {
        if (InStr(a["name"], needle))
            return a["id"]
    }
    return ""
}

Finance_SeedRecurringBills() {
    Finance_Save("recurring_bills", [])
}

Finance_SeedBudgets() {
    ym := "2026-08"
    pairs := [["Groceries", "3000,00", "1039,26"], ["Food", "300,00", "603,43"], ["Beauty", "150,00", "100,00"],
    ["Leisure", "600,00", "167,28"], ["Health", "1000,00", "670,27"], ["Car", "400,00", "696,59"],
    ["Household bills", "2300,00", "0,00"], ["Education", "400,00", "139,77"], ["Electronics", "50,00", "733,44"],
    ["Humanitarian", "150,00", "350,90"]]
    rows := []
    for p in pairs {
        cid := Finance_CatIdByName(p[1])
        if (cid = "")
            continue
        rows.Push(Map("year_month", ym, "category_id", cid, "planned_amount", p[2], "spent_amount", p[3]))
    }
    Finance_Save("budgets", rows)
}

Finance_SeedTransactions() {
    accBl := Finance_AccIdByNameContains("BoschLife")
    accMp := Finance_AccIdByNameContains("Mercado Pago main")
    if (accMp = "")
        accMp := Finance_AccIdByNameContains("Mercado Pago")
    catMer := Finance_CatIdByName("Groceries")
    catAli := Finance_CatIdByName("Food")
    catSal := Finance_CatIdByName("Salary")
    catBon := Finance_CatIdByName("Bonus")
    catEle := Finance_CatIdByName("Electronics")
    rows := []
    rows.Push(Map("id", "TX001", "date", "2026-08-16", "description", "Banana", "amount", "3,00",
        "type", "expense", "category_id", catMer, "account_id", accBl, "card_id", "",
        "transfer_account_id", ""))
    rows.Push(Map("id", "TX002", "date", "2026-08-16", "description", "Gift", "amount", "10,00",
        "type", "income", "category_id", catBon, "account_id", accBl, "card_id", "",
        "transfer_account_id", ""))
    rows.Push(Map("id", "TX003", "date", "2026-08-15", "description", "Lunch", "amount", "31,24",
        "type", "expense", "category_id", catAli, "account_id", accMp, "card_id", "",
        "transfer_account_id", ""))
    rows.Push(Map("id", "TX004", "date", "2026-08-15", "description", "Groceries", "amount", "317,04",
        "type", "expense", "category_id", catMer, "account_id", accMp, "card_id", "",
        "transfer_account_id", ""))
    rows.Push(Map("id", "TX005", "date", "2026-08-15", "description", "Mic", "amount", "529,99",
        "type", "card_expense", "category_id", catEle, "account_id", accMp, "card_id", "CARD_MP",
        "transfer_account_id", ""))
    rows.Push(Map("id", "TX006", "date", "2026-08-03", "description", "Salary and PLR", "amount", "4876,76",
        "type", "income", "category_id", catSal, "account_id", accMp, "card_id", "",
        "transfer_account_id", ""))
    Finance_Save("transactions", rows)
}

Finance_PickList(title, labels) {
    global g_FinanceGui
    result := { index: 0 }
    owner := ""
    try {
        if (IsObject(g_FinanceGui))
            owner := " +Owner" . g_FinanceGui.Hwnd
    } catch {
        owner := ""
    }
    Finance_DialogsBegin()
    g := Gui("+AlwaysOnTop +ToolWindow" . owner, title)
    g.SetFont("s10", "Segoe UI")
    lv := g.Add("ListView", "w420 r12", ["#", "Name"])
    loop labels.Length
        lv.Add("", A_Index, labels[A_Index])
    lv.ModifyCol(1, 40)
    lv.ModifyCol(2, 360)
    g.Add("Button", "w90 Default", "OK").OnEvent("Click", (*) => (result.index := lv.GetNext() ? lv.GetNext() : 1, g.Destroy()))
    g.Add("Button", "x+8 w90", "Cancel").OnEvent("Click", (*) => (result.index := 0, g.Destroy()))
    g.OnEvent("Escape", (*) => (result.index := 0, g.Destroy()))
    lv.OnEvent("DoubleClick", (*) => (result.index := lv.GetNext() ? lv.GetNext() : 1, g.Destroy()))
    g.Show()
    try WinWaitClose("ahk_id " g.Hwnd)
    catch {
    }
    Finance_DialogsEnd()
    return result.index
}
