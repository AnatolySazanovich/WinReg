Attribute VB_Name = "AccDBAnalytics"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegPgm
' МОДУЛЬ: AccDBAnalytics
' НАЗНАЧЕНИЕ: Построение витрин KVals и трехмерной матрицы сравнения CCKVals в режиме AccDB
Option Explicit

' ============================================================================
' 1. ПОСТРОЕНИЕ ПЛОСКОЙ ВИТРИНЫ KVals ДЛЯ ТОЧКИ IPNT (аналог insert_rg_kvals.sqlplus)
' ============================================================================
Public Sub BuildAccDB_KVals(ByVal targetIPNT As Long, Optional ByRef activeLogger As MsgLogger = Nothing)
    Dim tStart As Double: tStart = Timer
    ModuleWinRegIni.InitAccDBDefaultPaths

    Dim pathKeys As String: pathKeys = NormDir(ModuleWinRegIni.DWH_AccDB_Keys) & "TS_RG_Keys.accdb"
    Dim pathVals As String: pathVals = NormDir(ModuleWinRegIni.DWH_AccDB_Vals) & "TS_RG_Vals.accdb"
    Dim pathKVals As String: pathKVals = NormDir(ModuleWinRegIni.DWH_AccDB_KVals) & "TS_RG_KVals.accdb"
    Dim pathCCKVals As String: pathCCKVals = NormDir(ModuleWinRegIni.DWH_AccDB_CCKVals) & "TS_RG_CCKVals.accdb"

    LogMsg activeLogger, "[ACCDB KVALS] Старт сборки витрины KVals для IPNT = " & targetIPNT

    ' 1. Проверка наличия файла витрины TS_RG_KVals.accdb (создается отдельно через SQLAccess)
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(pathKVals) Then
        Set fso = Nothing
        Err.Raise vbObjectError + 611, "BuildAccDB_KVals", _
            "[WRG-ACC-011] Файл витрины не найден: " & pathKVals & ". Создайте его через SQLAccess('ReCreate_RG_KVals.sqlaccess')."
    End If
    Set fso = Nothing

    ' 2. Временно привязываем таблицы KEYS и VALS в TS_RG_KVals.accdb через ADOX
    EnsureLinkedAccDBTable pathKVals, pathKeys, "KEYS", "LINK_KEYS"
    EnsureLinkedAccDBTable pathKVals, pathVals, "VALS", "LINK_VALS"

    Dim cn As Object
    Set cn = CreateObject("ADODB.Connection")

    cn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & pathKVals & ";"
    cn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & pathCCKVals & ";"

    ' 3. Защита от дурака: проверка отсутствия среза targetIPNT в витрине KVals
    Dim rsChk As Object
    Set rsChk = cn.Execute("SELECT COUNT(*) FROM KVals WHERE IPNT = " & targetIPNT)
    If CLng(rsChk.Fields(0).value) > 0 Then
        Dim cntExist As Long: cntExist = CLng(rsChk.Fields(0).value)
        rsChk.Close: Set rsChk = Nothing
        cn.Close: Set cn = Nothing
        Err.Raise vbObjectError + 612, "BuildAccDB_KVals", _
            "[WRG-ACC-012] Срез IPNT=" & targetIPNT & " уже существует в KVals (" & cntExist & " строк). Пересоздайте таблицу через SQLAccess перед повторной сборкой."
    End If
    rsChk.Close: Set rsChk = Nothing

    Dim sqlIns As String
    sqlIns = "INSERT INTO KVals (" & _
        "IPNT, IKEY, IVAL, LVL, NSK, NVL, " & _
        "N01, K01, N02, K02, N03, K03, N04, K04, N05, K05, " & _
        "N06, K06, N07, K07, N08, K08, N09, K09, N10, K10, " & _
        "N11, K11, N12, K12, N13, K13, N14, K14, N15, K15, " & _
        "NM, TP, SVL, VL) " & _
        "SELECT k.IPNT, k.IKEY, v.IVAL, k.LVL, k.NSK, k.NVL, " & _
        "k.N01, k.K01, k.N02, k.K02, k.N03, k.K03, k.N04, k.K04, k.N05, k.K05, " & _
        "k.N06, k.K06, k.N07, k.K07, k.N08, k.K08, k.N09, k.K09, k.N10, k.K10, " & _
        "k.N11, k.K11, k.N12, k.K12, k.N13, k.K13, k.N14, k.K14, k.N15, k.K15, " & _
        "v.NM, v.TP, v.SVL, v.VL " & _
        "FROM LINK_KEYS AS k INNER JOIN LINK_VALS AS v " & _
        "ON k.IPNT = v.IPNT AND k.IKEY = v.IKEY " & _
        "WHERE k.IPNT = " & targetIPNT & " AND v.IPNT = " & targetIPNT

    Dim rowsAffected As Long
    cn.Execute sqlIns, rowsAffected

    cn.Close
    Set cn = Nothing

    Dim elSec As Double
    elSec = WinRegPgm.ModuleWinRegPgm.CalcElapsedSeconds(tStart)
    LogMsg activeLogger, "[ACCDB KVALS УСПЕХ] Загружено строк для IPNT=" & targetIPNT & ": " & rowsAffected & _
        " за " & WinRegPgm.ModuleWinRegPgm.FormatElapsedTime(elSec)

End Sub

' ============================================================================
' 2. ПОСТРОЕНИЕ ТРЕХМЕРНОЙ МАТРИЦЫ СРАВНЕНИЯ CCKVals (аналог insert_rg_cckvals.sqlplus)
' ============================================================================
'
' ============================================================================
' 2. ПОТОКОВЫЙ MERGE JOIN ДЛЯ СРАВНЕНИЯ СРЕЗОВ CCKVals (без LINK и TEMP таблиц)
' ============================================================================
Public Sub BuildAccDB_CCKVals(ByVal ipnt1 As Long, ByVal ipnt2 As Long, Optional ByRef activeLogger As MsgLogger = Nothing)
    Dim tStart As Double: tStart = Timer
    ModuleWinRegIni.InitAccDBDefaultPaths

    Dim pathKVals As String: pathKVals = NormDir(ModuleWinRegIni.DWH_AccDB_KVals) & "TS_RG_KVals.accdb"
    Dim pathCCKVals As String: pathCCKVals = NormDir(ModuleWinRegIni.DWH_AccDB_CCKVals) & "TS_RG_CCKVals.accdb"

    LogMsg activeLogger, "[ACCDB CCKVALS] Старт потокового Merge Join: IPNT1=" & ipnt1 & " vs IPNT2=" & ipnt2

    ' 1. Пересоздаем пустой контейнер TS_RG_CCKVals.accdb через SQLAccess (без колонки IPNT)
    Call WinRegPgm.ModuleSQLAccess.SQLAccess("ReCreate_RG_CCKVals.sqlaccess", activeLogger)

    ' 2. Открываем 3 прямых соединения: два на чтение из KVals и одно на потоковую запись в CCKVals
    Dim cnA As Object, cnB As Object, cnOut As Object
    Set cnA = CreateObject("ADODB.Connection")
    Set cnB = CreateObject("ADODB.Connection")
    Set cnOut = CreateObject("ADODB.Connection")

    cnA.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & pathKVals & ";"
    cnB.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & pathKVals & ";"
    cnOut.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & pathCCKVals & ";"

    ' 3. Формируем единый запрос с детерминированной сортировкой (строгий верхний регистр)
    Dim selFields As String, orderExpr As String, i As Long, sIdx As String
    selFields = "IPNT, IKEY, IVAL, LVL, TP, NM, SVL, VL"
    orderExpr = "UCase(K01)"
    For i = 1 To 15
        sIdx = Right$("0" & CStr(i), 2)
        selFields = selFields & ", K" & sIdx & ", N" & sIdx
        If i >= 2 Then
            orderExpr = orderExpr & ", IIf(K" & sIdx & " Is Null, '', UCase(K" & sIdx & "))"
        End If
    Next i
    orderExpr = orderExpr & ", IIf(NM Is Null, '', UCase(NM)), TP, IKEY, IVAL"

    LogMsg activeLogger, "[ACCDB CCKVALS] Сортировка входных потоков IPNT=" & ipnt1 & " и IPNT=" & ipnt2 & "..."

    Dim rsA As Object, rsB As Object
    Set rsA = CreateObject("ADODB.Recordset")
    Set rsB = CreateObject("ADODB.Recordset")

    ' adUseServer=2, adOpenForwardOnly=0, adLockReadOnly=1
    rsA.CursorLocation = 2
    rsB.CursorLocation = 2
    rsA.Open "SELECT " & selFields & " FROM KVals WHERE IPNT = " & ipnt1 & " ORDER BY " & orderExpr, cnA, 0, 1
    rsB.Open "SELECT " & selFields & " FROM KVals WHERE IPNT = " & ipnt2 & " ORDER BY " & orderExpr, cnB, 0, 1

    LogMsg activeLogger, "[ACCDB CCKVALS] Входные курсоры открыты. Запуск потокового слияния..."

    ' 4. Открываем выходной курсор прямой записи (adUseServer=2, adOpenDynamic=2, adLockOptimistic=3, adCmdTableDirect=512)
    cnOut.BeginTrans
    Dim rsOut As Object
    Set rsOut = CreateObject("ADODB.Recordset")
    rsOut.CursorLocation = 2
    rsOut.Open "CCKVals", cnOut, 2, 3, 512

    Dim cntTotal As Long, cntCck1 As Long, cntCck2 As Long, cntCck3 As Long
    Dim cmpRes As Long

    ' 5. Основной цикл слияния O(N + M)
    Do While (Not rsA.EOF) Or (Not rsB.EOF)
        If rsA.EOF Then
            cmpRes = 1   ' Остались только записи в B -> CCK = 1
        ElseIf rsB.EOF Then
            cmpRes = -1  ' Остались только записи в A -> CCK = 2
        Else
            cmpRes = CompareKValsRows(rsA, rsB)
        End If

        rsOut.AddNew

        If cmpRes = 0 Then
            ' CCK = 3: Запись присутствует в обоих срезах
            WriteMergedRowBoth rsOut, rsA, rsB
            cntCck3 = cntCck3 + 1
            rsA.MoveNext
            rsB.MoveNext
        ElseIf cmpRes < 0 Then
            ' CCK = 2: Запись только в левом срезе IPNT1
            WriteMergedRowLeftOnly rsOut, rsA
            cntCck2 = cntCck2 + 1
            rsA.MoveNext
        Else
            ' CCK = 1: Запись только в правом срезе IPNT2
            WriteMergedRowRightOnly rsOut, rsB
            cntCck1 = cntCck1 + 1
            rsB.MoveNext
        End If

        rsOut.Update
        cntTotal = cntTotal + 1

        If (cntTotal Mod 50000) = 0 Then
            cnOut.CommitTrans
            cnOut.BeginTrans
            LogMsg activeLogger, "[ACCDB CCKVALS] Обработано строк: " & cntTotal & _
                " (CCK3=" & cntCck3 & ", CCK2=" & cntCck2 & ", CCK1=" & cntCck1 & ")"
            DoEvents
        End If
    Loop

    cnOut.CommitTrans

    rsOut.Close: Set rsOut = Nothing
    rsA.Close: Set rsA = Nothing
    rsB.Close: Set rsB = Nothing
    cnOut.Close: Set cnOut = Nothing
    cnA.Close: Set cnA = Nothing
    cnB.Close: Set cnB = Nothing

    Dim elSec As Double: elSec = ModuleWinRegPgm.CalcElapsedSeconds(tStart)
    LogMsg activeLogger, "[ACCDB CCKVALS СУПЕР УСПЕХ] Сравнение завершено за " & ModuleWinRegPgm.FormatElapsedTime(elSec) & _
        " | Всего: " & cntTotal & " (Общих CCK=3: " & cntCck3 & ", Только IPNT1 CCK=2: " & cntCck2 & ", Только IPNT2 CCK=1: " & cntCck1 & ")"
End Sub

' Сравнение ключей двух текущих строк (K01..K15, NM, TP) в точном соответствии с ORDER BY ACE
Private Function CompareKValsRows(ByRef rsA As Object, ByRef rsB As Object) As Long
    Dim i As Long, sA As String, sb As String, cmp As Long
    ' Поля K01..K15 находятся на позициях 8, 10, 12, ..., 36 (шаг 2)
    For i = 1 To 15
        sA = UCase$(NzStr(rsA.Fields(6 + i * 2).value))
        sb = UCase$(NzStr(rsB.Fields(6 + i * 2).value))
        cmp = StrComp(sA, sb, vbTextCompare)
        If cmp <> 0 Then
            CompareKValsRows = cmp
            Exit Function
        End If
    Next i

    ' Поле NM (индекс 5)
    sA = UCase$(NzStr(rsA.Fields(5).value))
    sb = UCase$(NzStr(rsB.Fields(5).value))
    cmp = StrComp(sA, sb, vbTextCompare)
    If cmp <> 0 Then
        CompareKValsRows = cmp
        Exit Function
    End If

    ' Поле TP (индекс 4)
    Dim tpA As Long: tpA = NzLng(rsA.Fields(4).value, -1)
    Dim tpB As Long: tpB = NzLng(rsB.Fields(4).value, -1)

    If tpA < tpB Then
        CompareKValsRows = -1
    ElseIf tpA > tpB Then
        CompareKValsRows = 1
    Else
        CompareKValsRows = 0
    End If
End Function

Private Sub WriteMergedRowBoth(ByRef rsOut As Object, ByRef rsA As Object, ByRef rsB As Object)
    Dim svlA As String: svlA = UCase$(NzStr(rsA.Fields(6).value))
    Dim svlB As String: svlB = UCase$(NzStr(rsB.Fields(6).value))
    Dim vlA As String: vlA = UCase$(NzStr(rsA.Fields(7).value))
    Dim vlB As String: vlB = UCase$(NzStr(rsB.Fields(7).value))

    Dim ccv As Long
    If StrComp(svlA, svlB, vbBinaryCompare) = 0 And StrComp(vlA, vlB, vbBinaryCompare) = 0 Then
        ccv = 1
    Else
        ccv = 2
    End If

    Dim ccn As Long: ccn = 1
    If NzLng(rsA.Fields(2).value, -1) <> NzLng(rsB.Fields(2).value, -1) Then
        ccn = 2
    Else
        Dim i As Long, nA As Long, nB As Long
        For i = 1 To 15
            nA = NzLng(rsA.Fields(7 + i * 2).value, -1)
            nB = NzLng(rsB.Fields(7 + i * 2).value, -1)
            If nA <> nB Then
                ccn = 2
                Exit For
            End If
        Next i
    End If

    rsOut.Fields("CCK").value = 3
    rsOut.Fields("CCV").value = ccv
    rsOut.Fields("CCN").value = ccn
    rsOut.Fields("IPNT1").value = rsA.Fields(0).value
    rsOut.Fields("IPNT2").value = rsB.Fields(0).value
    rsOut.Fields("LVL").value = rsA.Fields(3).value
    rsOut.Fields("TP").value = rsA.Fields(4).value
    rsOut.Fields("NM").value = rsA.Fields(5).value
    rsOut.Fields("SVL").value = rsA.Fields(6).value
    rsOut.Fields("SVL2").value = rsB.Fields(6).value

    Dim idx As Long, sIdx As String
    For idx = 1 To 15
        sIdx = Right$("0" & CStr(idx), 2)
        rsOut.Fields("K" & sIdx).value = rsA.Fields(6 + idx * 2).value
        rsOut.Fields("N" & sIdx).value = rsA.Fields(7 + idx * 2).value
    Next idx

    rsOut.Fields("IKEY").value = rsA.Fields(1).value
    rsOut.Fields("IVAL").value = rsA.Fields(2).value
    rsOut.Fields("IKEY2").value = rsB.Fields(1).value
    rsOut.Fields("IVAL2").value = rsB.Fields(2).value
    rsOut.Fields("VL").value = rsA.Fields(7).value
    rsOut.Fields("VL2").value = rsB.Fields(7).value
End Sub

Private Sub WriteMergedRowLeftOnly(ByRef rsOut As Object, ByRef rsA As Object)
    rsOut.Fields("CCK").value = 2
    rsOut.Fields("CCV").value = 0
    rsOut.Fields("CCN").value = 0
    rsOut.Fields("IPNT1").value = rsA.Fields(0).value
    rsOut.Fields("IPNT2").value = 0
    rsOut.Fields("LVL").value = rsA.Fields(3).value
    rsOut.Fields("TP").value = rsA.Fields(4).value
    rsOut.Fields("NM").value = rsA.Fields(5).value
    rsOut.Fields("SVL").value = rsA.Fields(6).value
    rsOut.Fields("SVL2").value = Null

    Dim idx As Long, sIdx As String
    For idx = 1 To 15
        sIdx = Right$("0" & CStr(idx), 2)
        rsOut.Fields("K" & sIdx).value = rsA.Fields(6 + idx * 2).value
        rsOut.Fields("N" & sIdx).value = rsA.Fields(7 + idx * 2).value
    Next idx

    rsOut.Fields("IKEY").value = rsA.Fields(1).value
    rsOut.Fields("IVAL").value = rsA.Fields(2).value
    rsOut.Fields("IKEY2").value = Null
    rsOut.Fields("IVAL2").value = Null
    rsOut.Fields("VL").value = rsA.Fields(7).value
    rsOut.Fields("VL2").value = Null
End Sub

Private Sub WriteMergedRowRightOnly(ByRef rsOut As Object, ByRef rsB As Object)
    rsOut.Fields("CCK").value = 1
    rsOut.Fields("CCV").value = 0
    rsOut.Fields("CCN").value = 0
    rsOut.Fields("IPNT1").value = 0
    rsOut.Fields("IPNT2").value = rsB.Fields(0).value
    rsOut.Fields("LVL").value = rsB.Fields(3).value
    rsOut.Fields("TP").value = rsB.Fields(4).value
    rsOut.Fields("NM").value = rsB.Fields(5).value
    rsOut.Fields("SVL").value = rsB.Fields(6).value
    rsOut.Fields("SVL2").value = Null

    Dim idx As Long, sIdx As String
    For idx = 1 To 15
        sIdx = Right$("0" & CStr(idx), 2)
        rsOut.Fields("K" & sIdx).value = rsB.Fields(6 + idx * 2).value
        rsOut.Fields("N" & sIdx).value = rsB.Fields(7 + idx * 2).value
    Next idx

    rsOut.Fields("IKEY").value = rsB.Fields(1).value
    rsOut.Fields("IVAL").value = rsB.Fields(2).value
    rsOut.Fields("IKEY2").value = Null
    rsOut.Fields("IVAL2").value = Null
    rsOut.Fields("VL").value = rsB.Fields(7).value
    rsOut.Fields("VL2").value = Null
End Sub

Private Function NzStr(ByVal v As Variant) As String
    If IsNull(v) Then
        NzStr = ""
    Else
        NzStr = CStr(v)
    End If
End Function

' ============================================================================
' ВСПОМОГАТЕЛЬНЫЕ ПРОЦЕДУРЫ СОЗДАНИЯ ФАЙЛОВ И ТАБЛИЦ
' ============================================================================
Private Sub EnsureKValsDB(ByVal dbFilePath As String)
    EnsureDirExists dbFilePath
    If Dir(dbFilePath) <> "" Then Exit Sub

    Dim cat As Object: Set cat = CreateObject("ADOX.Catalog")
    cat.Create "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbFilePath & ";"
    Set cat = Nothing

    Dim cn As Object: Set cn = CreateObject("ADODB.Connection")
    cn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbFilePath & ";"

    Dim sql As String, i As Long, sIdx As String
    sql = "CREATE TABLE KVals (IPNT LONG, IKEY LONG, IVAL LONG, LVL LONG, NSK LONG, NVL LONG"
    For i = 1 To 15
        sIdx = Right$("0" & CStr(i), 2)
        sql = sql & ", N" & sIdx & " LONG, K" & sIdx & " TEXT(255)"
    Next i
    sql = sql & ", NM MEMO, TP LONG, SVL MEMO, VL MEMO, CONSTRAINT pk_kvals PRIMARY KEY (IPNT, IKEY, IVAL));"
    cn.Execute sql
    cn.Execute "CREATE INDEX idx_kvals_k01 ON KVals (IPNT, K01, K02, K03);"

    cn.Close
    Set cn = Nothing
End Sub

Private Sub RecreateCCKValsDB(ByVal dbFilePath As String)
    EnsureDirExists dbFilePath
    If Dir(dbFilePath) <> "" Then Kill dbFilePath

    Dim cat As Object: Set cat = CreateObject("ADOX.Catalog")
    cat.Create "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbFilePath & ";"
    Set cat = Nothing

    Dim cn As Object: Set cn = CreateObject("ADODB.Connection")
    cn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbFilePath & ";"

    Dim sql As String, i As Long, sIdx As String
    sql = "CREATE TABLE CCKVals (CCK LONG, CCV LONG, CCN LONG, IPNT1 LONG, IPNT2 LONG, IPNT LONG, LVL LONG, TP LONG, NM MEMO, SVL MEMO, SVL2 MEMO"
    For i = 1 To 15
        sIdx = Right$("0" & CStr(i), 2)
        sql = sql & ", K" & sIdx & " TEXT(255)"
    Next i
    For i = 1 To 15
        sIdx = Right$("0" & CStr(i), 2)
        sql = sql & ", N" & sIdx & " LONG"
    Next i
    sql = sql & ", IKEY LONG, IVAL LONG, IKEY2 LONG, IVAL2 LONG, VL MEMO, VL2 MEMO);"
    cn.Execute sql
    cn.Execute "CREATE INDEX idx_cck_codes ON CCKVals (CCK, CCV, CCN, K01);"

    cn.Close
    Set cn = Nothing
End Sub

Private Function NormDir(ByVal d As String) As String
    Dim s As String: s = Trim$(d)
    If Right$(s, 1) <> "\" Then s = s & "\"
    NormDir = s
End Function

Private Sub EnsureDirExists(ByVal filePath As String)
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    Dim pDir As String: pDir = fso.GetParentFolderName(filePath)
    If Len(pDir) > 0 And Not fso.FolderExists(pDir) Then
        Dim gDir As String: gDir = fso.GetParentFolderName(pDir)
        If Len(gDir) > 0 And Not fso.FolderExists(gDir) Then EnsureDirExists pDir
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
Private Sub EnsureLinkedAccDBTable(ByVal hostDbPath As String, ByVal remoteDbPath As String, _
        ByVal remoteTableName As String, ByVal localLinkName As String)
    Dim cat As Object
    Set cat = CreateObject("ADOX.Catalog")
    cat.ActiveConnection = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & hostDbPath & ";"

    On Error Resume Next
    cat.Tables.Delete localLinkName
    On Error GoTo 0

    Dim tbl As Object
    Set tbl = CreateObject("ADOX.Table")
    tbl.name = localLinkName
    Set tbl.ParentCatalog = cat
    tbl.Properties("Jet OLEDB:Create Link") = True
    tbl.Properties("Jet OLEDB:Link Datasource") = remoteDbPath
    tbl.Properties("Jet OLEDB:Remote Table Name") = remoteTableName
    cat.Tables.Append tbl

    Set tbl = Nothing
    Set cat.ActiveConnection = Nothing
    Set cat = Nothing
End Sub
Private Function NzLng(ByVal v As Variant, Optional ByVal defaultVal As Long = 0) As Long
    If IsNull(v) Then
        NzLng = defaultVal
    Else
        NzLng = CLng(v)
    End If
End Function


