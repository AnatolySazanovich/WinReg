VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AccDBDriver"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' @GITHUB_EXPORT
Option Explicit

' ============================================================================
' КЛАСС: AccDBDriver (Instancing = 2 - PublicNotCreatable)
' НАЗНАЧЕНИЕ: Высокоскоростной пакетный драйвер для Ms Access (.accdb)
'             через ADODB.Recordset + UpdateBatch (аналог ArrayBind в Oracle)
' ============================================================================

Private cnPnts As Object
Private cnKeys As Object
Private cnVals As Object

Private rsKeys As Object
Private rsVals As Object

Private m_ipnt As Long
Private m_keyCounter As Long
Private m_valCounter As Long
Private m_batchCounter As Long
Private m_bufCount As Long

Private logger As MsgLogger
Public CommitBatchSize As Long
Public CurrentPathSnapshot As String
Public Sub Connect(ByVal connectionString As String, _
        ByRef activeLogger As MsgLogger, _
        ByVal currentIPNT As Long, _
        ByVal startSubkey As String, _
        ByVal userName As String, _
        ByVal osVersion As String)
    Set logger = activeLogger
    m_ipnt = currentIPNT
    m_keyCounter = 0
    m_valCounter = 0
    m_batchCounter = 0
    m_bufCount = 0

    If CommitBatchSize <= 0 Then CommitBatchSize = 10000

    ModuleWinRegIni.InitAccDBDefaultPaths

    Dim pathPnts As String: pathPnts = NormalizeDir(ModuleWinRegIni.DWH_AccDB_Pnts) & "TS_RG_Pnts.accdb"
    Dim pathKeys As String: pathKeys = NormalizeDir(ModuleWinRegIni.DWH_AccDB_Keys) & "TS_RG_Keys.accdb"
    Dim pathVals As String: pathVals = NormalizeDir(ModuleWinRegIni.DWH_AccDB_Vals) & "TS_RG_Vals.accdb"

    ' 1. Проверка наличия файлов хранилища (создаются отдельно через SQLAccess)
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(pathPnts) Or Not fso.FileExists(pathKeys) Or Not fso.FileExists(pathVals) Then
        Set fso = Nothing
        Err.Raise vbObjectError + 601, "AccDBDriver.Connect", _
            "[WRG-ACC-001] Не найдены файлы хранилища AccDB. Предварительно создайте их через SQLAccess('ReCreate_RG_*.sqlaccess')."
    End If
    Set fso = Nothing

    logger.WriteLog "[WRG-ACC-002] Подключение к раздельному хранилищу AccDB (режим дозаписи) для IPNT=" & m_ipnt

    Set cnPnts = CreateObject("ADODB.Connection")
    Set cnKeys = CreateObject("ADODB.Connection")
    Set cnVals = CreateObject("ADODB.Connection")

    cnPnts.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & pathPnts & ";"
    cnKeys.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & pathKeys & ";"
    cnVals.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & pathVals & ";"

    ' 2. Защита от дурака: проверка уникальности IPNT в таблице PNTS (эталон SQLDriver)
    Dim rsCheck As Object
    Set rsCheck = cnPnts.Execute("SELECT RCLOAD, TSTART FROM PNTS WHERE IPNT = " & m_ipnt)
    If Not rsCheck.EOF Then
        Dim prevRc As Long: prevRc = CLng(rsCheck.Fields(0).value)
        Dim prevDt As String: prevDt = CStr(rsCheck.Fields(1).value)
        rsCheck.Close: Set rsCheck = Nothing
        Disconnect
        Err.Raise vbObjectError + 602, "AccDBDriver.Connect", _
            "[WRG-ACC-003] Точка IPNT=" & m_ipnt & " уже существует в PNTS (TSTART=" & prevDt & ", RCLOAD=" & prevRc & "). " & _
            "Удалите её вручную или пересоздайте таблицу через SQLAccess перед повторной загрузкой."
    End If
    rsCheck.Close: Set rsCheck = Nothing

    ' 3. Регистрация новой точки в TS_RG_Pnts.accdb (RCLOAD = 4)
    Dim cmdInit As Object
    Set cmdInit = CreateObject("ADODB.Command")
    Set cmdInit.ActiveConnection = cnPnts
    cmdInit.CommandText = "INSERT INTO PNTS (IPNT, START_SUBKEY, TSTART, TEND, USERNAME, OS_VERSION, NKEYS, NVALS, NCWRK, RCLOAD) " & _
        "VALUES (?, ?, ?, ?, ?, ?, 0, 0, 0, 4)"
    cmdInit.Parameters.Append cmdInit.CreateParameter("p1", 3, 1, , m_ipnt)
    cmdInit.Parameters.Append cmdInit.CreateParameter("p2", 203, 1, 2000, startSubkey)
    cmdInit.Parameters.Append cmdInit.CreateParameter("p3", 7, 1, , Now)
    cmdInit.Parameters.Append cmdInit.CreateParameter("p4", 7, 1, , Now)
    cmdInit.Parameters.Append cmdInit.CreateParameter("p5", 202, 1, 64, Left$(userName, 64))
    cmdInit.Parameters.Append cmdInit.CreateParameter("p6", 202, 1, 32, Left$(osVersion, 32))
    cmdInit.Execute
    Set cmdInit = Nothing

    ' 4. Открытие серверных курсоров прямой вставки в транзакции
    OpenBatchRecordsets
End Sub

Private Sub OpenBatchRecordsets()
    cnKeys.BeginTrans
    cnVals.BeginTrans

    Set rsKeys = CreateObject("ADODB.Recordset")
    rsKeys.CursorLocation = 2 ' adUseServer
    rsKeys.Open "KEYS", cnKeys, 2, 3, 512 ' adOpenDynamic, adLockOptimistic, adCmdTableDirect

    Set rsVals = CreateObject("ADODB.Recordset")
    rsVals.CursorLocation = 2 ' adUseServer
    rsVals.Open "VALS", cnVals, 2, 3, 512 ' adOpenDynamic, adLockOptimistic, adCmdTableDirect
End Sub

Public Sub InsertKey(ByVal iKey As Long, ByVal lvl As Long, _
        ByVal nsk As Variant, ByVal nvl As Variant, _
        ByVal nVector As Variant, ByVal kVector As Variant)
    rsKeys.AddNew
    rsKeys.Fields(0).value = m_ipnt
    rsKeys.Fields(1).value = iKey
    rsKeys.Fields(2).value = lvl
    If IsNull(nsk) Then
        rsKeys.Fields(3).value = Null
    ElseIf nsk < 0 Then
        rsKeys.Fields(3).value = Null
    Else
        rsKeys.Fields(3).value = nsk
    End If

    If IsNull(nvl) Then
        rsKeys.Fields(4).value = Null
    ElseIf nvl < 0 Then
        rsKeys.Fields(4).value = Null
    Else
        rsKeys.Fields(4).value = nvl
    End If

    Dim idx As Long, baseIdx As Long
    For idx = 1 To 15
        baseIdx = 3 + idx * 2
        If idx <= lvl And Len(kVector(idx)) > 0 Then
            rsKeys.Fields(baseIdx).value = nVector(idx)
            rsKeys.Fields(baseIdx + 1).value = SanitizeAceMemo(kVector(idx), 255)
        Else
            rsKeys.Fields(baseIdx).value = Null
            rsKeys.Fields(baseIdx + 1).value = Null
        End If
    Next idx
    rsKeys.Update

    m_keyCounter = m_keyCounter + 1
    m_bufCount = m_bufCount + 1
    CheckBatchBoundary
End Sub
Public Sub InsertValue(ByVal iVal As Long, ByVal iKey As Long, _
        ByVal valName As String, ByVal valType As Long, _
        ByVal shortVal As String, ByVal longVal As String)
    rsVals.AddNew
    rsVals.Fields(0).value = m_ipnt
    rsVals.Fields(1).value = iKey
    rsVals.Fields(2).value = iVal
    rsVals.Fields(3).value = SanitizeAceMemo(valName, 2000)
    rsVals.Fields(4).value = valType
    rsVals.Fields(5).value = SanitizeAceMemo(shortVal, 4000)
    rsVals.Fields(6).value = SanitizeAceMemo(longVal, 60000)

    m_valCounter = m_valCounter + 1
    m_bufCount = m_bufCount + 1
    CheckBatchBoundary
    rsVals.Update
End Sub

Private Sub CheckBatchBoundary()
    If m_bufCount >= CommitBatchSize Then
        FlushBatch rcLoadCode:=4
        DoEvents
    End If
End Sub
Private Sub FlushBatch(ByVal rcLoadCode As Long)
    cnKeys.CommitTrans
    cnVals.CommitTrans

    If rcLoadCode = 4 Then
        m_batchCounter = m_batchCounter + 1
        cnKeys.BeginTrans
        cnVals.BeginTrans
    End If

    m_bufCount = 0
    UpdateLiveStatus rcLoadCode
End Sub

Private Sub UpdateLiveStatus(ByVal rcLoadCode As Long)
    Dim cmdUpd As Object
    Set cmdUpd = CreateObject("ADODB.Command")
    Set cmdUpd.ActiveConnection = cnPnts
    cmdUpd.CommandText = "UPDATE PNTS SET TEND = ?, NKEYS = ?, NVALS = ?, NCWRK = ?, RCLOAD = ? WHERE IPNT = ?"
    cmdUpd.Parameters.Append cmdUpd.CreateParameter("u1", 7, 1, , Now)
    cmdUpd.Parameters.Append cmdUpd.CreateParameter("u2", 3, 1, , m_keyCounter)
    cmdUpd.Parameters.Append cmdUpd.CreateParameter("u3", 3, 1, , m_valCounter)
    cmdUpd.Parameters.Append cmdUpd.CreateParameter("u4", 3, 1, , m_batchCounter)
    cmdUpd.Parameters.Append cmdUpd.CreateParameter("u5", 3, 1, , rcLoadCode)
    cmdUpd.Parameters.Append cmdUpd.CreateParameter("u6", 3, 1, , m_ipnt)
    cmdUpd.Execute , , 128
    Set cmdUpd = Nothing

    If rcLoadCode = 4 Then
        logger.WriteLog "[ACCDB COMMIT #" & m_batchCounter & "] Записано строк: " & (m_keyCounter + m_valCounter) & _
            " (папок: " & m_keyCounter & ", значений: " & m_valCounter & "), RCLOAD=4"
    End If
End Sub

Public Sub CommitFinal()
    FlushBatch rcLoadCode:=0
    logger.WriteLog "[ACCDB СУПЕР УСПЕХ] Загрузка в AccDB завершена! Папок: " & m_keyCounter & _
        ", значений: " & m_valCounter & ", RCLOAD=0"
    Disconnect
End Sub
Public Sub Disconnect()
    On Error Resume Next
    If Not rsKeys Is Nothing Then rsKeys.Close: Set rsKeys = Nothing
    If Not rsVals Is Nothing Then rsVals.Close: Set rsVals = Nothing
    cnKeys.RollbackTrans
    cnVals.RollbackTrans
    If Not cnVals Is Nothing Then cnVals.Close: Set cnVals = Nothing
    If Not cnKeys Is Nothing Then cnKeys.Close: Set cnKeys = Nothing
    If Not cnPnts Is Nothing Then cnPnts.Close: Set cnPnts = Nothing
    On Error GoTo 0
End Sub

Private Sub EnsureAccDBFile(ByVal dbFilePath As String, ByVal tableType As String)
    EnsureParentFolder dbFilePath
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(dbFilePath) Then
        Set fso = Nothing
        Exit Sub
    End If
    Set fso = Nothing

    Dim cat As Object
    Set cat = CreateObject("ADOX.Catalog")
    cat.Create "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbFilePath & ";"
    Set cat = Nothing

    Dim cn As Object
    Set cn = CreateObject("ADODB.Connection")
    cn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbFilePath & ";"

    Select Case UCase$(tableType)
        Case "PNTS"
            cn.Execute "CREATE TABLE PNTS (IPNT LONG CONSTRAINT pk_pnts PRIMARY KEY, START_SUBKEY MEMO, TSTART DATETIME, TEND DATETIME, USERNAME TEXT(64), OS_VERSION TEXT(32), NKEYS LONG, NVALS LONG, NCWRK LONG, RCLOAD LONG);"
        Case "KEYS"
            Dim sqlKeys As String, i As Long, sIdx As String
            sqlKeys = "CREATE TABLE KEYS (IPNT LONG, IKEY LONG, LVL LONG, NSK LONG, NVL LONG"
            For i = 1 To 15
                sIdx = Right$("0" & CStr(i), 2)
                sqlKeys = sqlKeys & ", N" & sIdx & " LONG, K" & sIdx & " TEXT(255)"
            Next i
            ' Таблица создается БЕЗ PRIMARY KEY на время заливки для максимальной скорости и компактности!
            cn.Execute sqlKeys & ");"
        Case "VALS"
            cn.Execute "CREATE TABLE VALS (IPNT LONG, IKEY LONG, IVAL LONG, NM MEMO, TP LONG, SVL MEMO, VL MEMO);"
    End Select

    cn.Close
    Set cn = Nothing
    logger.WriteLog "[ACCDB INIT] Создан новый файл БД и таблица " & tableType & ": " & dbFilePath
End Sub

Private Function NormalizeDir(ByVal dirPath As String) As String
    Dim s As String: s = Trim$(dirPath)
    If Right$(s, 1) <> "\" Then s = s & "\"
    NormalizeDir = s
End Function

Private Sub EnsureParentFolder(ByVal filePath As String)
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    Dim parentDir As String: parentDir = fso.GetParentFolderName(filePath)
    If Len(parentDir) > 0 And Not fso.FolderExists(parentDir) Then
        Dim grandParent As String: grandParent = fso.GetParentFolderName(parentDir)
        If Len(grandParent) > 0 And Not fso.FolderExists(grandParent) Then EnsureParentFolder parentDir
        fso.CreateFolder parentDir
    End If
    Set fso = Nothing
End Sub
Private Function SanitizeAceMemo(ByVal rawStr As String, ByVal maxLen As Long) As Variant
    If Len(rawStr) = 0 Then
        SanitizeAceMemo = Null
        Exit Function
    End If
    Dim s As String
    ' Удаляем символы ChrW(0), которые обрезают C-строки и вызывают сбой OLEDB в UpdateBatch
    If InStr(1, rawStr, vbNullChar, vbBinaryCompare) > 0 Then
        s = Replace$(rawStr, vbNullChar, " ")
    Else
        s = rawStr
    End If
    If Len(s) > maxLen Then
        s = Left$(s, maxLen) & " [TRUNCATED_ACE]"
    End If
    SanitizeAceMemo = s
End Function


