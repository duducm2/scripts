; =============================================================================
; Utils module: git_push_repos_data.ahk
; Persisted list of repositories pushed by #!+9 tap, #!+W [P] Turn off PC,
; #!+U [G] Push, and Main Repos [G]/[P].
; Store: assets\data\git_push_repos.ini (tracked in git; synced across PCs).
; =============================================================================

global g_GitPushRepos := []
global g_GitPushReposMtime := ""
global g_GitPushReposIniPathOverride := ""

GitPushRepos_IniPath() {
    global g_GitPushReposIniPathOverride
    if (g_GitPushReposIniPathOverride != "")
        return g_GitPushReposIniPathOverride
    return A_ScriptDir . "\assets\data\git_push_repos.ini"
}

GitPushRepos_CleanPath(p) {
    s := Trim(String(p))
    if (StrLen(s) >= 2 && SubStr(s, 1, 1) = '"' && SubStr(s, -1) = '"')
        s := Trim(SubStr(s, 2, StrLen(s) - 2))
    ; Keep drive root like "C:\" intact while stripping trailing slashes elsewhere.
    while (StrLen(s) > 3 && (SubStr(s, -1) = "\" || SubStr(s, -1) = "/"))
        s := SubStr(s, 1, StrLen(s) - 1)
    return s
}

GitPushRepos_NormalizePathKey(p) {
    c := GitPushRepos_CleanPath(p)
    if (c = "")
        return ""
    return StrLower(StrReplace(c, "/", "\"))
}

GitPushRepos_IsWorkEnv() {
    global IS_WORK_ENVIRONMENT
    return IsSet(IS_WORK_ENVIRONMENT) && IS_WORK_ENVIRONMENT
}

GitPushRepos_EnvPath(entry, isWork := "") {
    if (!IsObject(entry))
        return ""
    useWork := (isWork = "") ? GitPushRepos_IsWorkEnv() : !!isWork
    if (useWork)
        return entry.HasProp("workPath") ? GitPushRepos_CleanPath(entry.workPath) : ""
    return entry.HasProp("path") ? GitPushRepos_CleanPath(entry.path) : ""
}

GitPushRepos_DefaultSeed() {
    global PERSONAL_SCRIPTS_PATH, WORK_SCRIPTS_PATH
    global PERSONAL_REPO_PATH_PERSONAL, PERSONAL_REPO_PATH_WORK

    scriptsPersonal := (IsSet(PERSONAL_SCRIPTS_PATH) && PERSONAL_SCRIPTS_PATH != "")
        ? PERSONAL_SCRIPTS_PATH
        : "C:\Users\eduev\Meu Drive\17 - Projects\scripts"
    scriptsWork := (IsSet(WORK_SCRIPTS_PATH) && WORK_SCRIPTS_PATH != "")
        ? WORK_SCRIPTS_PATH
        : "C:\Users\fie7ca\Documents\01 - Scripts"

    personalRepoPersonal := (IsSet(PERSONAL_REPO_PATH_PERSONAL) && PERSONAL_REPO_PATH_PERSONAL != "")
        ? PERSONAL_REPO_PATH_PERSONAL
        : "C:\Users\eduev\Meu Drive\17 - Projects\my-personal-repo"
    personalRepoWork := (IsSet(PERSONAL_REPO_PATH_WORK) && PERSONAL_REPO_PATH_WORK != "")
        ? PERSONAL_REPO_PATH_WORK
        : "C:\Users\fie7ca\OneDrive - Bosch Group\13 - General workspace\my-personal-repo"

    return [
        {
            name: "Scripts",
            path: GitPushRepos_CleanPath(scriptsPersonal),
            workPath: GitPushRepos_CleanPath(scriptsWork),
            enabled: true
        },
        {
            name: "Personal",
            path: GitPushRepos_CleanPath(personalRepoPersonal),
            workPath: GitPushRepos_CleanPath(personalRepoWork),
            enabled: true
        }
    ]
}

GitPushRepos_FileMtime() {
    path := GitPushRepos_IniPath()
    if (!FileExist(path))
        return ""
    try return FileGetTime(path, "M")
    catch {
        return ""
    }
}

GitPushRepos_NormalizeIniVal(val) {
    if (val = "" || val = "ERROR")
        return ""
    return Trim(val)
}

GitPushRepos_Load(force := true) {
    global g_GitPushRepos, g_GitPushReposMtime
    path := GitPushRepos_IniPath()

    if (!force && g_GitPushRepos.Length > 0) {
        curMtime := GitPushRepos_FileMtime()
        if (curMtime = g_GitPushReposMtime)
            return g_GitPushRepos
    }

    if (!FileExist(path)) {
        seed := GitPushRepos_DefaultSeed()
        try GitPushRepos_Save(seed)
        catch {
        }
        g_GitPushRepos := seed
        g_GitPushReposMtime := GitPushRepos_FileMtime()
        return g_GitPushRepos
    }

    list := []
    loop 200 {
        section := "Repo_" . A_Index
        name := "ERROR"
        pathVal := "ERROR"
        workPath := "ERROR"
        enabledVal := "ERROR"
        try name := IniRead(path, section, "Name", "ERROR")
        catch {
            name := "ERROR"
        }
        try pathVal := IniRead(path, section, "Path", "ERROR")
        catch {
            pathVal := "ERROR"
        }
        try workPath := IniRead(path, section, "WorkPath", "ERROR")
        catch {
            workPath := "ERROR"
        }
        try enabledVal := IniRead(path, section, "Enabled", "ERROR")
        catch {
            enabledVal := "ERROR"
        }

        if (name = "ERROR" && pathVal = "ERROR" && workPath = "ERROR" && enabledVal = "ERROR")
            break

        cleanName := GitPushRepos_NormalizeIniVal(name)
        cleanPath := GitPushRepos_CleanPath(GitPushRepos_NormalizeIniVal(pathVal))
        cleanWorkPath := GitPushRepos_CleanPath(GitPushRepos_NormalizeIniVal(workPath))
        enabledRaw := StrLower(GitPushRepos_NormalizeIniVal(enabledVal))
        enabled := !(enabledRaw = "0" || enabledRaw = "false")

        if (cleanName = "" && cleanPath = "" && cleanWorkPath = "")
            continue

        list.Push({
            name: cleanName,
            path: cleanPath,
            workPath: cleanWorkPath,
            enabled: enabled
        })
    }

    g_GitPushRepos := list
    g_GitPushReposMtime := GitPushRepos_FileMtime()
    return g_GitPushRepos
}

GitPushRepos_Save(list) {
    global g_GitPushRepos, g_GitPushReposMtime
    path := GitPushRepos_IniPath()
    try {
        SplitPath(path, , &dir)
        if (dir != "" && !DirExist(dir))
            DirCreate(dir)
    } catch {
    }
    try {
        if (FileExist(path))
            FileDelete(path)
    } catch {
    }

    if (!IsObject(list))
        list := []

    try {
        idx := 1
        for entry in list {
            section := "Repo_" . idx
            name := entry.HasProp("name") ? Trim(entry.name) : ""
            pPath := entry.HasProp("path") ? GitPushRepos_CleanPath(entry.path) : ""
            wPath := entry.HasProp("workPath") ? GitPushRepos_CleanPath(entry.workPath) : ""
            en := (entry.HasProp("enabled") ? !!entry.enabled : true) ? "1" : "0"
            IniWrite(name, path, section, "Name")
            IniWrite(pPath, path, section, "Path")
            IniWrite(wPath, path, section, "WorkPath")
            IniWrite(en, path, section, "Enabled")
            idx += 1
        }
        ; If list is empty, write an empty file so Load() does NOT re-seed defaults.
        if (list.Length = 0)
            FileAppend("", path, "UTF-8")
    } catch {
        return false
    }

    g_GitPushRepos := list
    g_GitPushReposMtime := GitPushRepos_FileMtime()
    return true
}

GitPushRepos_ActiveForCurrentEnv(list := "") {
    if (list = "")
        list := GitPushRepos_Load(true)
    active := []
    isWork := GitPushRepos_IsWorkEnv()
    for entry in list {
        en := entry.HasProp("enabled") ? !!entry.enabled : true
        if (!en)
            continue
        p := GitPushRepos_EnvPath(entry, isWork)
        if (p != "")
            active.Push(entry)
    }
    return active
}

GitPushRepos_FindDuplicateIndex(list, personalPath, workPath, excludeIndex := 0) {
    pKey := GitPushRepos_NormalizePathKey(personalPath)
    wKey := GitPushRepos_NormalizePathKey(workPath)
    if (pKey = "" && wKey = "")
        return 0
    for i, entry in list {
        if (excludeIndex > 0 && i = excludeIndex)
            continue
        epKey := entry.HasProp("path") ? GitPushRepos_NormalizePathKey(entry.path) : ""
        ewKey := entry.HasProp("workPath") ? GitPushRepos_NormalizePathKey(entry.workPath) : ""
        if ((pKey != "" && epKey != "" && pKey = epKey)
            || (wKey != "" && ewKey != "" && wKey = ewKey))
            return i
    }
    return 0
}

GitPushRepos_QuickStatus(entry, isWork := "") {
    if (!IsObject(entry))
        return "Invalid"
    en := entry.HasProp("enabled") ? !!entry.enabled : true
    if (!en)
        return "Disabled"
    useWork := (isWork = "") ? GitPushRepos_IsWorkEnv() : !!isWork
    activePath := GitPushRepos_EnvPath(entry, useWork)
    if (activePath = "")
        return "Skipped (" . (useWork ? "work" : "personal") . ")"
    if (!DirExist(activePath))
        return "Missing folder"
    if (!FileExist(activePath . "\.git"))
        return "Not a git repo"
    return "Ready"
}
