VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ExcelDriver"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' @GITHUB_EXPORT
Option Explicit

' ============================================================================
' КЛАСС: ExcelDriver (Instancing = 2 - PublicNotCreatable)
' НАЗНАЧЕНИЕ: Высокоскоростной пакетный драйвер хранения в книгах Excel (.xlsx)
'             Стандарт: 1 таблица = 1 книга (.xlsx), буферный сброс массивами
'             по 10 000 строк, авто-разбиение на листы Part_1..Part_N по 1 млн строк.
' ============================================================================

Private Const MAX_ROWS_PER_SHEET As Long = 1000000
Private Const MAX_CELL_CHARS As Long = 32000

Private wbPnts As Workbook
Private wbKeys As Workbook
Private wbVals As Workbook

Private pathPnts As String
Private pathKeys As String
Private pathVals As String

Private pntsRowIdx As Long

Private keyBuf() As Variant
Private valBuf() As Variant
Private keyBufCount As Long
Private valBufCount As Long
Private totalBufCount As Long

Private m_ipnt As Long
Private m_keyCounter As Long
Private m_valCounter As Long
Private m_batchCounter As Long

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
    keyBufCount = 0
    valBufCount = 0
    totalBufCount = 0

    If CommitBatchSize <= 0 Then CommitBatchSize = 10000

    ModuleWinRegIni.InitExcelDefaultPaths

    Dim chunkRows As Long: chunkRows = ModuleWinRegIni.DWH_Excel_ReadChunkRows
    If chunkRows < 1000 Or chunkRows > 250000 Then chunkRows = 50000

    Dim maxSheetRows As Long: maxSheetRows = ModuleWinRegIni.DWH_Excel_MaxRowsPerSheet
    If maxSheetRows < 10000 Or maxSheetRows > 1000000 Then maxSheetRows = 500000

    pathPnts = NormalizeDir(ModuleWinRegIni.DWH_Excel_Pnts) & "TS_RG_Pnts.xlsx"
    pathKeys = NormalizeDir(ModuleWinRegIni.DWH_Excel_Keys) & "TS_RG_Keys.xlsx"
    pathVals = NormalizeDir(ModuleWinRegIni.DWH_Excel_Vals) & "TS_RG_Vals.xlsx"

    logger.WriteLog "[WRG-XLS-001] Инициализация раздельного хранилища Excel (.xlsx) для IPNT=" & m_ipnt & _
        " | PNTS=" & pathPnts & " | KEYS=" & pathKeys & " | VALS=" & pathVals

    EnsureParentFolder pathPnts
    EnsureParentFolder pathKeys
    EnsureParentFolder pathVals

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set wbPnts = OpenOrCreateWorkbook(pathPnts, "PNTS")
    Set wbKeys = OpenOrCreateWorkbook(pathKeys, "KEYS")
    Set wbVals = OpenOrCreateWorkbook(pathVals, "VALS")

    ' Защита от дурака: проверка уникальности IPNT на листе PNTS
    Dim wsP As Worksheet
    Set wsP = wbPnts.Worksheets(1)
    Dim lastR As Long
    lastR = wsP.Cells(wsP.Rows.Count, 1).End(xlUp).Row

    Dim r As Long
    For r = 2 To lastR
        If IsNumeric(wsP.Cells(r, 1).value) Then
            If CLng(wsP.Cells(r, 1).value) = m_ipnt Then
                Dim prevDt As String: prevDt = CStr(wsP.Cells(r, 3).value)
                Dim prevRc As String: prevRc = CStr(wsP.Cells(r, 10).value)
                Disconnect
                Err.Raise vbObjectError + 701, "ExcelDriver.Connect", _
                    "[WRG-XLS-002] Точка IPNT=" & m_ipnt & " уже существует в TS_RG_Pnts.xlsx (TSTART=" & prevDt & ", RCLOAD=" & prevRc & ")."
            End If
        End If
    Next r

    ' Регистрация новой точки в TS_RG_Pnts.xlsx (RCLOAD = 4)
    pntsRowIdx = lastR + 1
    wsP.Cells(pntsRowIdx, 1).value = m_ipnt
    wsP.Cells(pntsRowIdx, 2).value = SanitizeExcelCell(startSubkey)
    wsP.Cells(pntsRowIdx, 3).value = Now
    wsP.Cells(pntsRowIdx, 4).value = Now
    wsP.Cells(pntsRowIdx, 5).value = Left$(userName, 64)
    wsP.Cells(pntsRowIdx, 6).value = Left$(osVersion, 32)
    wsP.Cells(pntsRowIdx, 7).value = 0
    wsP.Cells(pntsRowIdx, 8).value = 0
    wsP.Cells(pntsRowIdx, 9).value = 0
    wsP.Cells(pntsRowIdx, 10).value = 4

    ' Выделяем RAM-буферы под пакеты
    ReDim keyBuf(1 To CommitBatchSize, 1 To 35)
    ReDim valBuf(1 To CommitBatchSize, 1 To 7)
End Sub

Public Sub InsertKey(ByVal iKey As Long, ByVal lvl As Long, _
        ByVal nsk As Variant, ByVal nvl As Variant, _
        ByVal nVector As Variant, ByVal kVector As Variant)
    keyBufCount = keyBufCount + 1
    keyBuf(keyBufCount, 1) = m_ipnt
    keyBuf(keyBufCount, 2) = iKey
    keyBuf(keyBufCount, 3) = lvl
    If IsNull(nsk) Then
        keyBuf(keyBufCount, 4) = Empty
    ElseIf nsk < 0 Then
        keyBuf(keyBufCount, 4) = Empty
    Else
        keyBuf(keyBufCount, 4) = nsk
    End If

    If IsNull(nvl) Then
        keyBuf(keyBufCount, 5) = Empty
    ElseIf nvl < 0 Then
        keyBuf(keyBufCount, 5) = Empty
    Else
        keyBuf(keyBufCount, 5) = nvl
    End If

    Dim idx As Long, baseCol As Long
    For idx = 1 To 15
        baseCol = 4 + idx * 2
        If idx <= lvl And Len(kVector(idx)) > 0 Then
            keyBuf(keyBufCount, baseCol) = nVector(idx)
            keyBuf(keyBufCount, baseCol + 1) = SanitizeExcelCell(Left$(kVector(idx), 255))
        Else
            keyBuf(keyBufCount, baseCol) = Empty
            keyBuf(keyBufCount, baseCol + 1) = Empty
        End If
    Next idx

    m_keyCounter = m_keyCounter + 1
    totalBufCount = totalBufCount + 1
    CheckBatchBoundary
End Sub

Public Sub InsertValue(ByVal iVal As Long, ByVal iKey As Long, _
        ByVal valName As String, ByVal valType As Long, _
        ByVal shortVal As String, ByVal longVal As String)
    valBufCount = valBufCount + 1
    valBuf(valBufCount, 1) = m_ipnt
    valBuf(valBufCount, 2) = iKey
    valBuf(valBufCount, 3) = iVal
    valBuf(valBufCount, 4) = IIf(Len(valName) > 0, SanitizeExcelCell(valName), Empty)
    valBuf(valBufCount, 5) = valType
    valBuf(valBufCount, 6) = IIf(Len(shortVal) > 0, SanitizeExcelCell(shortVal), Empty)
    valBuf(valBufCount, 7) = IIf(Len(longVal) > 0, SanitizeExcelCell(longVal), Empty)

    m_valCounter = m_valCounter + 1
    totalBufCount = totalBufCount + 1
    CheckBatchBoundary
End Sub

Private Sub CheckBatchBoundary()
    If totalBufCount >= CommitBatchSize Then
        FlushBatch rcLoadCode:=4
        DoEvents
    End If
End Sub

Private Sub FlushBatch(ByVal rcLoadCode As Long)
    If keyBufCount > 0 Then
        WriteBufferToWorkbook wbKeys, "KEYS", keyBuf, keyBufCount, 35
        keyBufCount = 0
    End If

    If valBufCount > 0 Then
        WriteBufferToWorkbook wbVals, "VALS", valBuf, valBufCount, 7
        valBufCount = 0
    End If

    totalBufCount = 0
    If rcLoadCode = 4 Then m_batchCounter = m_batchCounter + 1

    ' Обновляем статус в TS_RG_Pnts.xlsx
    Dim wsP As Worksheet: Set wsP = wbPnts.Worksheets(1)
    wsP.Cells(pntsRowIdx, 4).value = Now
    wsP.Cells(pntsRowIdx, 7).value = m_keyCounter
    wsP.Cells(pntsRowIdx, 8).value = m_valCounter
    wsP.Cells(pntsRowIdx, 9).value = m_batchCounter
    wsP.Cells(pntsRowIdx, 10).value = rcLoadCode

    If rcLoadCode = 4 Then
        logger.WriteLog "[WRG-XLS-003] Пакет #" & m_batchCounter & " сброшен в буфер книг: " & (m_keyCounter + m_valCounter) & _
            " строк (папок: " & m_keyCounter & ", значений: " & m_valCounter & ")"
    End If
End Sub

Public Sub CommitFinal()
    FlushBatch rcLoadCode:=0

    logger.WriteLog "[WRG-XLS-004] Сохранение книг Excel на диск..."
    wbPnts.Save
    wbKeys.Save
    wbVals.Save

    logger.WriteLog "[WRG-XLS-005] Загрузка в Excel завершена! Папок: " & m_keyCounter & _
        ", значений: " & m_valCounter & ", RCLOAD=0"
    Disconnect
End Sub

Public Sub Disconnect()
    On Error Resume Next
    If Not wbVals Is Nothing Then wbVals.Close SaveChanges:=False: Set wbVals = Nothing
    If Not wbKeys Is Nothing Then wbKeys.Close SaveChanges:=False: Set wbKeys = Nothing
    If Not wbPnts Is Nothing Then wbPnts.Close SaveChanges:=False: Set wbPnts = Nothing
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    On Error GoTo 0
End Sub

' Запись накопленного 2D-массива на активный лист с авто-переходом на Part_2, Part_3... при достижении 1 млн строк
Private Sub WriteBufferToWorkbook(ByRef wb As Workbook, ByVal tableType As String, _
        ByRef bufArr() As Variant, ByVal rowCount As Long, ByVal colCount As Long)
    Dim ws As Worksheet
    Set ws = wb.Worksheets(wb.Worksheets.Count)

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    If lastRow + rowCount > MAX_ROWS_PER_SHEET Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.name = wb.Worksheets(1).name & "_" & wb.Worksheets.Count

        WriteSheetHeader ws, tableType
        lastRow = 1
    End If

    ws.Range(ws.Cells(lastRow + 1, 1), ws.Cells(lastRow + rowCount, colCount)).value = bufArr
End Sub

Private Function OpenOrCreateWorkbook(ByVal filePath As String, ByVal tableType As String) As Workbook
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    Dim wb As Workbook

    If fso.FileExists(filePath) Then
        Set wb = Workbooks.Open(Filename:=filePath, ReadOnly:=False)
    Else
        Set wb = Workbooks.Add(xlWBATWorksheet)
        Dim ws As Worksheet: Set ws = wb.Worksheets(1)
        ws.name = IIf(UCase$(tableType) = "PNTS", "PNTS", "Part_1")

        WriteSheetHeader ws, tableType
        If UCase$(tableType) = "PNTS" Then
            ws.Columns("C:D").NumberFormat = "yyyy-mm-dd hh:mm:ss"
            ws.Columns("A:J").ColumnWidth = 20
        End If
        wb.SaveAs Filename:=filePath, FileFormat:=xlOpenXMLWorkbook

        logger.WriteLog "[WRG-XLS-006] Создана новая книга " & tableType & ": " & filePath
    End If

    Set fso = Nothing
    Set OpenOrCreateWorkbook = wb
End Function

Private Sub WriteSheetHeader(ByRef ws As Worksheet, ByVal tableType As String)
    Select Case UCase$(tableType)
        Case "PNTS"
            ws.Range("A1:J1").value = Array("IPNT", "START_SUBKEY", "TSTART", "TEND", "USERNAME", "OS_VERSION", "NKEYS", "NVALS", "NCWRK", "RCLOAD")
        Case "KEYS"
            Dim hdr(1 To 1, 1 To 35) As Variant, i As Long, sIdx As String
            hdr(1, 1) = "IPNT": hdr(1, 2) = "IKEY": hdr(1, 3) = "LVL": hdr(1, 4) = "NSK": hdr(1, 5) = "NVL"
            For i = 1 To 15
                sIdx = Right$("0" & CStr(i), 2)
                hdr(1, 4 + i * 2) = "N" & sIdx
                hdr(1, 5 + i * 2) = "K" & sIdx
            Next i
            ws.Range("A1:AI1").value = hdr
        Case "VALS"
            ws.Range("A1:G1").value = Array("IPNT", "IKEY", "IVAL", "NM", "TP", "SVL", "VL")
    End Select
    ws.Rows(1).Font.Bold = True
End Sub

' Защита ячеек Excel: экранируем ведущие "=", "+", "-", "@", "\0" и ограничиваем длину 32 000 символов
Private Function SanitizeExcelCell(ByVal rawStr As String) As String
    If Len(rawStr) = 0 Then Exit Function
    Dim s As String: s = rawStr
    If InStr(1, s, vbNullChar, vbBinaryCompare) > 0 Then s = Replace$(s, vbNullChar, " ")
    If Len(s) > MAX_CELL_CHARS Then s = Left$(s, MAX_CELL_CHARS) & " [TRUNCATED_XLS]"

    Dim firstCh As String: firstCh = Left$(s, 1)
    Dim uStr As String: uStr = UCase$(s)
    If firstCh = "=" Or firstCh = "+" Or firstCh = "-" Or firstCh = "@" Or _
        uStr = "TRUE" Or uStr = "FALSE" Then
    s = "'" & s
End If
SanitizeExcelCell = s
End Function

Private Function NormalizeDir(ByVal dirPath As String) As String
    Dim s As String: s = Trim$(dirPath)
    If Right$(s, 1) <> "\" Then s = s & "\"
    NormalizeDir = s
End Function

Private Sub EnsureParentFolder(ByVal filePath As String)
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    Dim parentDir As String: parentDir = fso.GetParentFolderName(filePath)
    If Len(parentDir) > 0 Then
        If Not fso.FolderExists(parentDir) Then
            fso.CreateFolder parentDir
        End If
    End If
    Set fso = Nothing
End Sub


