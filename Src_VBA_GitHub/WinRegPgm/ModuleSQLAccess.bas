Attribute VB_Name = "ModuleSQLAccess"
' @GITHUB_EXPORT

Option Explicit

Public Sub SQLAccess(ByVal scriptPath As String, _
        Optional ByRef activeLogger As MsgLogger = Nothing, _
        Optional ByVal paramList As String = "")
    Dim tStart As Double: tStart = Timer
    ModuleWinRegIni.InitAccDBDefaultPaths

    Dim fullScriptPath As String
    fullScriptPath = ResolveScriptPath(scriptPath)

    If Dir(fullScriptPath) = "" Then
        Err.Raise vbObjectError + 513, "SQLAccess", "Файл скрипта не найден: " & fullScriptPath
    End If

    LogMsg activeLogger, "[SQLACCESS] Запуск скрипта: " & fullScriptPath

    Dim rawText As String
    rawText = ReadTextFileAuto(fullScriptPath)

    rawText = SubstituteVariables(rawText, paramList)

    Dim targetDbPath As String
    Dim recreateDb As Boolean
    Dim sqlCommands As Collection
    Set sqlCommands = ParseSqlAccessScript(rawText, targetDbPath, recreateDb)

    If Len(targetDbPath) = 0 Then
        Err.Raise vbObjectError + 514, "SQLAccess", "В скрипте не задана директива '-- @DB: <путь к .accdb>'"
    End If

    EnsureParentDirExists targetDbPath

    If recreateDb Then
        Dim fsoChk As Object: Set fsoChk = CreateObject("Scripting.FileSystemObject")
        If fsoChk.FileExists(targetDbPath) Then
            On Error Resume Next
            Kill targetDbPath
            If Err.Number <> 0 Then
                Dim killErr As String: killErr = Err.Description
                On Error GoTo 0
                Set fsoChk = Nothing
                Err.Raise vbObjectError + 515, "SQLAccess", _
                    "[WRG-IO-002] Не удалось удалить заблокированный файл БД: " & targetDbPath & " (" & killErr & ") | " & _
                    WinLockPgm.ModuleWinLockPgm.GetFileLockInfo(targetDbPath)
            End If
            On Error GoTo 0
            LogMsg activeLogger, "[SQLACCESS] Удален старый файл БД: " & targetDbPath
        End If
        Set fsoChk = Nothing

        CreateEmptyAccDB targetDbPath
        LogMsg activeLogger, "[SQLACCESS] Создан новый пустой контейнер БД: " & targetDbPath
    ElseIf Dir(targetDbPath) = "" Then
        CreateEmptyAccDB targetDbPath
        LogMsg activeLogger, "[SQLACCESS] Создан новый контейнер БД: " & targetDbPath
    End If

    Dim Cn As Object
    Set Cn = CreateObject("ADODB.Connection")
    Cn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & targetDbPath & ";"

    Dim cmdItem As Variant
    Dim rowsAffected As Long
    Dim stepNum As Long: stepNum = 0

    For Each cmdItem In sqlCommands
        stepNum = stepNum + 1
        rowsAffected = 0
        Cn.Execute CStr(cmdItem), rowsAffected
        LogMsg activeLogger, "[SQLACCESS OK #" & stepNum & "] Выполнено (затронуто строк: " & rowsAffected & ")"
    Next cmdItem

    Cn.Close
    Set Cn = Nothing

    LogMsg activeLogger, "[SQLACCESS ФИНИШ] Скрипт выполнен за " & Format$(Timer - tStart, "0.00") & " сек."
End Sub

Private Function ParseSqlAccessScript(ByVal scriptText As String, _
        ByRef outDbPath As String, _
        ByRef outRecreate As Boolean) As Collection
    Dim cmds As New Collection
    Dim lines() As String
    lines = Split(Replace(scriptText, vbCrLf, vbLf), vbLf)

    Dim currentStmt As String
    Dim i As Long, rawLine As String, trimLine As String

    For i = LBound(lines) To UBound(lines)
        rawLine = lines(i)
        trimLine = Trim$(rawLine)

        If Len(trimLine) = 0 Then GoTo ContinueLoop

        If Left$(trimLine, 2) = "--" Then
            Dim directive As String
            directive = Trim$(Mid$(trimLine, 3))
            If UCase$(Left$(directive, 4)) = "@DB:" Then
                outDbPath = Trim$(Mid$(directive, 5))
            ElseIf UCase$(directive) = "@RECREATE_DB" Then
                outRecreate = True
            End If
            GoTo ContinueLoop
        End If

        Dim cleanLine As String
        cleanLine = StripSqlComment(rawLine)
        If Len(Trim$(cleanLine)) = 0 Then GoTo ContinueLoop

        currentStmt = currentStmt & " " & Trim$(cleanLine)

        If Right$(Trim$(currentStmt), 1) = ";" Then
            currentStmt = Left$(Trim$(currentStmt), Len(Trim$(currentStmt)) - 1)
            If Len(Trim$(currentStmt)) > 0 Then
                cmds.Add Trim$(currentStmt)
            End If
            currentStmt = ""
        End If
ContinueLoop:
    Next i

    If Len(Trim$(currentStmt)) > 0 Then
        cmds.Add Trim$(currentStmt)
    End If

    Set ParseSqlAccessScript = cmds
End Function

Private Function SubstituteVariables(ByVal textIn As String, ByVal paramList As String) As String
    Dim s As String: s = textIn

    s = Replace(s, "{DWH_AccDB_Pnts}", NormDir(ModuleWinRegIni.DWH_AccDB_Pnts), , , vbTextCompare)
    s = Replace(s, "{DWH_AccDB_Keys}", NormDir(ModuleWinRegIni.DWH_AccDB_Keys), , , vbTextCompare)
    s = Replace(s, "{DWH_AccDB_Vals}", NormDir(ModuleWinRegIni.DWH_AccDB_Vals), , , vbTextCompare)
    s = Replace(s, "{DWH_AccDB_KVals}", NormDir(ModuleWinRegIni.DWH_AccDB_KVals), , , vbTextCompare)
    s = Replace(s, "{DWH_AccDB_CCKVals}", NormDir(ModuleWinRegIni.DWH_AccDB_CCKVals), , , vbTextCompare)
    s = Replace(s, "{DWH_AccDB_DWH}", NormDir(ModuleWinRegIni.DWH_AccDB_DWH), , , vbTextCompare)
    s = Replace(s, "{DWH_AccDB_CC}", NormDir(ModuleWinRegIni.DWH_AccDB_CC), , , vbTextCompare)

    If Len(Trim$(paramList)) > 0 Then
        Dim pairs() As String, kv() As String, idx As Long
        pairs = Split(paramList, ";")
        For idx = LBound(pairs) To UBound(pairs)
            If InStr(pairs(idx), "=") > 0 Then
                kv = Split(pairs(idx), "=", 2)
                s = Replace(s, "&" & Trim$(kv(0)), Trim$(kv(1)), , , vbTextCompare)
            End If
        Next idx
    End If

    SubstituteVariables = s
End Function

Private Function StripSqlComment(ByVal lineStr As String) As String
    Dim i As Long, inSingleQuote As Boolean, ch As String
    For i = 1 To Len(lineStr)
        ch = Mid$(lineStr, i, 1)
        If ch = "'" Then
            inSingleQuote = Not inSingleQuote
        ElseIf ch = "-" And Not inSingleQuote Then
            If Mid$(lineStr, i, 2) = "--" Then
                StripSqlComment = Left$(lineStr, i - 1)
                Exit Function
            End If
        End If
    Next i
    StripSqlComment = lineStr
End Function

Private Sub CreateEmptyAccDB(ByVal dbPath As String)
    Dim cat As Object
    Set cat = CreateObject("ADOX.Catalog")
    cat.Create "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbPath & ";"
    Set cat = Nothing
End Sub
Private Function ResolveScriptPath(ByVal scriptPath As String) As String
    If InStr(scriptPath, "\") > 0 Or InStr(scriptPath, ":") > 0 Then
        ResolveScriptPath = scriptPath
    Else
        ResolveScriptPath = NormDir(ModuleWinRegIni.DWH_SQLAccess_ScriptsDir) & scriptPath
    End If
End Function

Private Function ReadTextFileAuto(ByVal filePath As String) As String
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile filePath
    ReadTextFileAuto = stm.ReadText
    stm.Close
    Set stm = Nothing
End Function

Private Function NormDir(ByVal d As String) As String
    Dim s As String: s = Trim$(d)
    If Right$(s, 1) <> "\" Then s = s & "\"
    NormDir = s
End Function

Private Sub EnsureParentDirExists(ByVal filePath As String)
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    Dim pDir As String: pDir = fso.GetParentFolderName(filePath)
    If Len(pDir) > 0 And Not fso.FolderExists(pDir) Then
        Dim gDir As String: gDir = fso.GetParentFolderName(pDir)
        If Len(gDir) > 0 And Not fso.FolderExists(gDir) Then EnsureParentDirExists pDir
        fso.CreateFolder pDir
    End If
    Set fso = Nothing
End Sub

Private Sub LogMsg(ByRef logObj As MsgLogger, ByVal msg As String)
    If Not logObj Is Nothing Then
        logObj.WriteLog msg
    Else
        Debug.Print Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | " & msg
    End If
End Sub

