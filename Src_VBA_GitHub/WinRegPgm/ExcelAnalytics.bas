Attribute VB_Name = "ExcelAnalytics"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegPgm
' МОДУЛЬ: ExcelAnalytics
' НАЗНАЧЕНИЕ: Построение витрин KVals и CCKVals в книгах Excel (.xlsx) по единому стандарту DWH
Option Explicit

Private Const MAX_ROWS_PER_SHEET As Long = 1000000

Public Sub ReCreate_ALL_Excel(Optional ByRef activeLogger As MsgLogger = Nothing)
    ModuleWinRegIni.InitExcelDefaultPaths

    Dim files(1 To 5) As String
    files(1) = NormDir(ModuleWinRegIni.DWH_Excel_Pnts) & "TS_RG_Pnts.xlsx"
    files(2) = NormDir(ModuleWinRegIni.DWH_Excel_Keys) & "TS_RG_Keys.xlsx"
    files(3) = NormDir(ModuleWinRegIni.DWH_Excel_Vals) & "TS_RG_Vals.xlsx"
    files(4) = NormDir(ModuleWinRegIni.DWH_Excel_KVals) & "TS_RG_KVals.xlsx"
    files(5) = NormDir(ModuleWinRegIni.DWH_Excel_CCKVals) & "TS_RG_CCKVals.xlsx"

    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    Dim i As Long
    For i = 1 To 5
        If fso.FileExists(files(i)) Then
            On Error Resume Next
            Kill files(i)
            If Err.Number <> 0 Then
                Dim errStr As String: errStr = Err.Description
                On Error GoTo 0
                Set fso = Nothing
                Err.Raise vbObjectError + 710, "ReCreate_ALL_Excel", _
                    "[WRG-IO-002] Файл заблокирован: " & files(i) & " (" & errStr & ") | " & _
                    WinLockPgm.ModuleWinLockPgm.GetFileLockInfo(files(i))
            End If
            On Error GoTo 0
            LogMsg activeLogger, "[EXCEL INIT] Удален старый файл: " & files(i)
        End If
    Next i
    Set fso = Nothing
    LogMsg activeLogger, "[EXCEL INIT] Все старые книги Excel очищены (готовы к созданию при загрузке)."
End Sub
Public Sub BuildExcel_KVals(ByVal targetIPNT As Long, Optional ByRef activeLogger As MsgLogger = Nothing)
    Dim tStart As Double: tStart = Timer
    ModuleWinRegIni.InitExcelDefaultPaths

    Dim maxSheetRows As Long: maxSheetRows = ModuleWinRegIni.DWH_Excel_MaxRowsPerSheet
    If maxSheetRows < 10000 Or maxSheetRows > 1000000 Then maxSheetRows = 500000

    Dim pathKeys As String: pathKeys = NormDir(ModuleWinRegIni.DWH_Excel_Keys) & "TS_RG_Keys.xlsx"
    Dim pathVals As String: pathVals = NormDir(ModuleWinRegIni.DWH_Excel_Vals) & "TS_RG_Vals.xlsx"
    Dim pathKVals As String: pathKVals = NormDir(ModuleWinRegIni.DWH_Excel_KVals) & "TS_RG_KVals.xlsx"

    LogMsg activeLogger, "[EXCEL KVALS] Старт потокового ADODB Merge Join KVals для IPNT = " & targetIPNT

    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(pathKeys) Or Not fso.FileExists(pathVals) Or Not fso.FileExists(pathKVals) Then
        Set fso = Nothing
        Err.Raise vbObjectError + 711, "BuildExcel_KVals", "[WRG-XLS-010] Не найдены книги KEYS, VALS или KVALS."
    End If
    Set fso = Nothing

    ' Открываем потоковые OLEDB-подключения к KEYS и VALS без загрузки в память Excel!
    Dim cnK As ADODB.Connection: Set cnK = OpenExcelAdoConn(pathKeys)
    Dim cnV As ADODB.Connection: Set cnV = OpenExcelAdoConn(pathVals)

    Dim sheetsK As Collection: Set sheetsK = GetExcelSheetNames(cnK)
    Dim sheetsV As Collection: Set sheetsV = GetExcelSheetNames(cnV)

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Dim wbOut As Workbook: Set wbOut = Workbooks.Open(pathKVals, ReadOnly:=False)

    ' Состояние потокового курсора по листам KEYS
    Dim kSheetIdx As Long: kSheetIdx = 1
    Dim rsK As ADODB.Recordset
    OpenNextExcelSheetRS cnK, sheetsK, kSheetIdx, targetIPNT, rsK

    Dim outBuf() As Variant
    ReDim outBuf(1 To 10000, 1 To 40)
    Dim bufIdx As Long: bufIdx = 0
    Dim totalWritten As Long: totalWritten = 0
    Dim c As Long

    ' Проходим по всем листам VALS потоковым ForwardOnly-курсором
    Dim vSheetIdx As Long
    For vSheetIdx = 1 To sheetsV.Count
        Dim rsV As ADODB.Recordset: Set rsV = New ADODB.Recordset
        rsV.CursorLocation = adUseServer
        rsV.Open "SELECT * FROM [" & sheetsV(vSheetIdx) & "] WHERE [IPNT] = " & targetIPNT, _
            cnV, adOpenForwardOnly, adLockReadOnly

        Do While Not rsV.EOF
            Dim targetIKey As Long: targetIKey = CLng(rsV.Fields(1).value)

            ' Двигаем потоковый курсор KEYS вперед до совпадения IKEY
            Do While Not rsK Is Nothing
                If rsK.EOF Then
                    rsK.Close: Set rsK = Nothing
                    kSheetIdx = kSheetIdx + 1
                    OpenNextExcelSheetRS cnK, sheetsK, kSheetIdx, targetIPNT, rsK
                ElseIf CLng(rsK.Fields(1).value) < targetIKey Then
                    rsK.MoveNext
                Else
                    Exit Do
                End If
            Loop

            If Not rsK Is Nothing Then
                If Not rsK.EOF Then
                    If CLng(rsK.Fields(1).value) = targetIKey Then
                        bufIdx = bufIdx + 1
                        outBuf(bufIdx, 1) = targetIPNT
                        outBuf(bufIdx, 2) = targetIKey
                        outBuf(bufIdx, 3) = rsV.Fields(2).value ' IVAL
                        outBuf(bufIdx, 4) = rsK.Fields(2).value ' LVL
                        outBuf(bufIdx, 5) = rsK.Fields(3).value ' NSK
                        outBuf(bufIdx, 6) = rsK.Fields(4).value ' NVL
                        For c = 5 To 34
                            outBuf(bufIdx, c + 2) = rsK.Fields(c).value ' N01..K15
                        Next c
                        outBuf(bufIdx, 37) = rsV.Fields(3).value ' NM
                        outBuf(bufIdx, 38) = rsV.Fields(4).value ' TP
                        outBuf(bufIdx, 39) = rsV.Fields(5).value ' SVL
                        outBuf(bufIdx, 40) = rsV.Fields(6).value ' VL

                        totalWritten = totalWritten + 1
                        If bufIdx = 10000 Then
                            AppendArrayToBook wbOut, outBuf, bufIdx, 40, "KVALS", maxSheetRows
                            bufIdx = 0
                        End If
                    End If
                End If
            End If
            rsV.MoveNext
        Loop
        rsV.Close: Set rsV = Nothing
    Next vSheetIdx

    If bufIdx > 0 Then
        AppendArrayToBook wbOut, outBuf, bufIdx, 40, "KVALS", maxSheetRows
    End If

    If Not rsK Is Nothing Then rsK.Close: Set rsK = Nothing
    cnK.Close: Set cnK = Nothing
    cnV.Close: Set cnV = Nothing

    ' Оптимизация ширины колонок и автоскрытие полностью пустых столбцов (где заполнена только шапка)
    Dim wsOut As Worksheet: Set wsOut = wbOut.Worksheets(1)
    wsOut.Columns.AutoFit

    Dim cIdx As Long
    For cIdx = 1 To 46
        If Application.WorksheetFunction.CountA(wsOut.Columns(cIdx)) <= 1 Then
            wsOut.Columns(cIdx).Hidden = True
        Else
            Dim curW As Double: curW = wsOut.Columns(cIdx).ColumnWidth + 3.5
            If curW > 38 Then curW = 38
            wsOut.Columns(cIdx).ColumnWidth = curW
        End If
    Next cIdx

    If Not wsOut.AutoFilterMode Then
        wsOut.Range(wsOut.Cells(1, 1), wsOut.Cells(1, 46)).AutoFilter
    End If

    wbOut.Save
    wbOut.Close False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    Dim elSec As Double: elSec = ModuleWinRegPgm.CalcElapsedSeconds(tStart)
    LogMsg activeLogger, "[EXCEL KVALS УСПЕХ] Потоковый ADODB Merge Join для IPNT=" & targetIPNT & ": " & totalWritten & " строк за " & ModuleWinRegPgm.FormatElapsedTime(elSec)
End Sub

Private Function OpenExcelAdoConn(ByVal xlsxPath As String) As ADODB.Connection
    Dim cn As ADODB.Connection: Set cn = New ADODB.Connection
    cn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & xlsxPath & ";" & _
        "Extended Properties=""Excel 12.0 Xml;HDR=YES;IMEX=1"";"
    Set OpenExcelAdoConn = cn
End Function

Private Function GetExcelSheetNames(ByRef cn As ADODB.Connection) As Collection
    Dim col As New Collection
    Dim rsSchema As ADODB.Recordset
    Set rsSchema = cn.OpenSchema(adSchemaTables)
    Do While Not rsSchema.EOF
        Dim tblName As String: tblName = CStr(rsSchema.Fields("TABLE_NAME").value)
        If Right$(tblName, 1) = "$" Or Right$(tblName, 2) = "$'" Then
            tblName = Replace(tblName, "'", "")
            col.Add tblName
        End If
        rsSchema.MoveNext
    Loop
    rsSchema.Close
    Set GetExcelSheetNames = col
End Function

Private Sub OpenNextExcelSheetRS(ByRef cn As ADODB.Connection, ByRef sheets As Collection, _
        ByRef idx As Long, ByVal targetIPNT As Long, ByRef rs As ADODB.Recordset)
    Set rs = Nothing
    Do While idx <= sheets.Count
        Set rs = New ADODB.Recordset
        rs.CursorLocation = adUseServer
        rs.Open "SELECT * FROM [" & sheets(idx) & "] WHERE [IPNT] = " & targetIPNT, _
            cn, adOpenForwardOnly, adLockReadOnly
        If Not rs.EOF Then Exit Sub
        rs.Close: Set rs = Nothing
        idx = idx + 1
    Loop
End Sub

Private Sub LoadNextWindow(ByRef wb As Workbook, ByRef wsIdx As Long, ByRef nextRow As Long, _
        ByVal chunkRows As Long, ByVal colCnt As Long, _
        ByRef outArr As Variant, ByRef outRow As Long, ByRef outMaxRow As Long)
    outArr = Empty
    outRow = 1: outMaxRow = 0
    Do While wsIdx <= wb.Worksheets.Count
        Dim ws As Object: Set ws = wb.Worksheets(wsIdx)
        Dim lastR As Long: lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If nextRow <= lastR Then
            Dim endR As Long: endR = nextRow + chunkRows - 1
            If endR > lastR Then endR = lastR
            outArr = ReadRangeTo2D(ws, nextRow, endR, colCnt)
        nextRow = endR + 1
        outRow = 1
        outMaxRow = UBound(outArr, 1)
        Exit Sub
    End If
    wsIdx = wsIdx + 1
nextRow = 2
Loop
End Sub

Private Function ReadRangeTo2D(ByVal ws As Object, ByVal r1 As Long, ByVal r2 As Long, ByVal colCnt As Long) As Variant
    If r1 = r2 Then
        Dim tmp() As Variant, c As Long
        ReDim tmp(1 To 1, 1 To colCnt)
        For c = 1 To colCnt: tmp(1, c) = ws.Cells(r1, c).value: Next c
            ReadRangeTo2D = tmp
        Else
            ReadRangeTo2D = ws.Range(ws.Cells(r1, 1), ws.Cells(r2, colCnt)).value
        End If
    End Function

    Private Function SafeLong(ByVal v As Variant) As Long
        If IsError(v) Or IsEmpty(v) Then
            SafeLong = -1
        ElseIf IsNumeric(v) Then
            SafeLong = CLng(v)
        Else
            SafeLong = -1
        End If
    End Function

    Private Sub AppendArrayToBook(ByRef wb As Workbook, ByRef buf() As Variant, ByVal rowCnt As Long, _
            ByVal colCnt As Long, ByVal baseSheetName As String, _
            Optional ByVal maxSheetRows As Long = 500000)

        Dim ws As Worksheet
        Set ws = wb.Worksheets(wb.Worksheets.Count)

        Dim lastR As Long
        lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If lastR = 1 And IsEmpty(ws.Cells(1, 1).value) Then lastR = 0

        ' При достижении лимита maxSheetRows сбрасываем книгу на диск и добавляем новый лист
        If lastR + rowCnt > maxSheetRows Then
            wb.Save
            DoEvents
            Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
            ws.name = baseSheetName & "_" & wb.Worksheets.Count
            wb.Worksheets(1).Rows(1).Copy Destination:=ws.Rows(1)
            lastR = 1
        End If

        ws.Range(ws.Cells(lastR + 1, 1), ws.Cells(lastR + rowCnt, colCnt)).value = buf
    End Sub

    Private Sub WriteKValsHeader(ByRef ws As Worksheet)
        Dim hdr(1 To 1, 1 To 40) As Variant, i As Long, sIdx As String
        hdr(1, 1) = "IPNT": hdr(1, 2) = "IKEY": hdr(1, 3) = "IVAL": hdr(1, 4) = "LVL": hdr(1, 5) = "NSK": hdr(1, 6) = "NVL"
        For i = 1 To 15
            sIdx = Right$("0" & CStr(i), 2)
            hdr(1, 5 + i * 2) = "N" & sIdx
            hdr(1, 6 + i * 2) = "K" & sIdx
        Next i
        hdr(1, 37) = "NM": hdr(1, 38) = "TP": hdr(1, 39) = "SVL": hdr(1, 40) = "VL"
        ws.Range("A1:AN1").value = hdr
        ws.Rows(1).Font.Bold = True
    End Sub

    Private Function NormDir(ByVal d As String) As String
        Dim s As String: s = Trim$(d)
        If Right$(s, 1) <> "\" Then s = s & "\"
        NormDir = s
    End Function

    Private Sub EnsureParentDir(ByVal filePath As String)
        Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
        Dim pDir As String: pDir = fso.GetParentFolderName(filePath)
        If Len(pDir) > 0 And Not fso.FolderExists(pDir) Then
            Dim gDir As String: gDir = fso.GetParentFolderName(pDir)
            If Len(gDir) > 0 And Not fso.FolderExists(gDir) Then EnsureParentDir pDir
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
    Public Sub BuildExcel_CCKVals(ByVal ipnt1 As Long, ByVal ipnt2 As Long, Optional ByRef activeLogger As MsgLogger = Nothing)
        Dim tStart As Double: tStart = Timer
        ModuleWinRegIni.InitExcelDefaultPaths

        Dim pathKVals As String: pathKVals = NormDir(ModuleWinRegIni.DWH_Excel_KVals) & "TS_RG_KVals.xlsx"
        Dim pathCCKVals As String: pathCCKVals = NormDir(ModuleWinRegIni.DWH_Excel_CCKVals) & "TS_RG_CCKVals.xlsx"

        LogMsg activeLogger, "[EXCEL CCKVALS] Старт сравнения срезов IPNT1=" & ipnt1 & " vs IPNT2=" & ipnt2

        Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
        If Not fso.FileExists(pathKVals) Or Not fso.FileExists(pathCCKVals) Then
            Set fso = Nothing
            Err.Raise vbObjectError + 715, "BuildExcel_CCKVals", _
                "[WRG-XLS-010] Не найдены книги TS_RG_KVals.xlsx или TS_RG_CCKVals.xlsx. Создайте их через SQLExcel."
        End If
        Set fso = Nothing

        Application.ScreenUpdating = False
        Application.DisplayAlerts = False

        Dim wbKV As Workbook: Set wbKV = Workbooks.Open(pathKVals, ReadOnly:=True)
        Dim dictA As Object: Set dictA = CreateObject("Scripting.Dictionary")
        Dim dictB As Object: Set dictB = CreateObject("Scripting.Dictionary")

        ' Читаем оба среза из KVALS в словари (ключ = UCase(K01..K15 | NM | TP))
        Dim ws As Worksheet, arr As Variant, r As Long, maxR As Long, c As Long, ip As Long, sig As String
        For Each ws In wbKV.Worksheets
            maxR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
            If maxR >= 2 Then
                arr = ws.Range(ws.Cells(2, 1), ws.Cells(maxR, 40)).value
                For r = 1 To UBound(arr, 1)
                    ip = CLng(arr(r, 1))
                    If ip = ipnt1 Or ip = ipnt2 Then
                        sig = BuildRowSignature(arr, r)
                        Dim rowCopy(1 To 40) As Variant
                        For c = 1 To 40: rowCopy(c) = arr(r, c): Next c
                            If ip = ipnt1 Then
                                If Not dictA.Exists(sig) Then dictA.Add sig, rowCopy
                            Else
                                If Not dictB.Exists(sig) Then dictB.Add sig, rowCopy
                            End If
                        End If
                    Next r
                End If
            Next ws
            wbKV.Close False

            Dim wbOut As Workbook: Set wbOut = Workbooks.Open(pathCCKVals, ReadOnly:=False)
            Dim outBuf() As Variant
            ReDim outBuf(1 To 10000, 1 To 46)
            Dim bIdx As Long: bIdx = 0
            Dim cnt1 As Long, cnt2 As Long, cnt3 As Long, k As Variant

            ' Проход 1: IPNT1 (CCK=3 общие и CCK=2 только в IPNT1)
            For Each k In dictA.Keys
                Dim rA As Variant: rA = dictA(k)
                bIdx = bIdx + 1
                If dictB.Exists(k) Then
                    Dim rB As Variant: rB = dictB(k)
                    FillExcelCckRowBoth outBuf, bIdx, rA, rB
                    cnt3 = cnt3 + 1
                Else
                    FillExcelCckRowSingle outBuf, bIdx, rA, True
                    cnt2 = cnt2 + 1
                End If
                If bIdx = 10000 Then AppendArrayToBook wbOut, outBuf, bIdx, 46, "CCKVALS": bIdx = 0
            Next k

            ' Проход 2: только в IPNT2 (CCK=1)
            For Each k In dictB.Keys
                If Not dictA.Exists(k) Then
                    Dim rBOnly As Variant: rBOnly = dictB(k)
                    bIdx = bIdx + 1
                    FillExcelCckRowSingle outBuf, bIdx, rBOnly, False
                    cnt1 = cnt1 + 1
                    If bIdx = 10000 Then AppendArrayToBook wbOut, outBuf, bIdx, 46, "CCKVALS": bIdx = 0
                End If
            Next k

            If bIdx > 0 Then AppendArrayToBook wbOut, outBuf, bIdx, 46, "CCKVALS"

            ' Оптимизация ширины колонок перед сохранением отчета CCKVALS
            Dim wsOut As Worksheet: Set wsOut = wbOut.Worksheets(1)
            wsOut.Columns.AutoFit
            Dim colObj As Range
            For Each colObj In wsOut.UsedRange.Columns
                If colObj.ColumnWidth > 35 Then colObj.ColumnWidth = 35
                If colObj.ColumnWidth < 8 Then colObj.ColumnWidth = 8
            Next colObj
            ' Автоматически включаем автофильтр на шапке таблицы
            If Not wsOut.AutoFilterMode Then wsOut.Rows(1).AutoFilter

            wbOut.Save
            wbOut.Close False
            Application.DisplayAlerts = True
            Application.ScreenUpdating = True

            Dim elSec As Double: elSec = ModuleWinRegPgm.CalcElapsedSeconds(tStart)
            LogMsg activeLogger, "[EXCEL CCKVALS УСПЕХ] Сравнение завершено за " & ModuleWinRegPgm.FormatElapsedTime(elSec) & _
                " | Всего: " & (cnt1 + cnt2 + cnt3) & " (CCK3=" & cnt3 & ", CCK2=" & cnt2 & ", CCK1=" & cnt1 & ")"
        End Sub

        Private Function BuildRowSignature(ByRef arr As Variant, ByVal r As Long) As String
            Dim sb As String, i As Long
            For i = 1 To 15
                sb = sb & UCase$(CStr(arr(r, 6 + i * 2))) & ChrW$(1)
            Next i
            sb = sb & UCase$(CStr(arr(r, 37))) & ChrW$(1) & CStr(arr(r, 38))
            BuildRowSignature = sb
        End Function

        Private Sub FillExcelCckRowBoth(ByRef buf() As Variant, ByVal idx As Long, ByRef rA As Variant, ByRef rB As Variant)
            Dim ccv As Long: ccv = IIf(CStr(rA(39)) = CStr(rB(39)) And CStr(rA(40)) = CStr(rB(40)), 1, 2)
            Dim ccn As Long: ccn = IIf(CLng(rA(3)) = CLng(rB(3)), 1, 2)
            Dim i As Long
            If ccn = 1 Then
                For i = 1 To 15
                    If CStr(rA(5 + i * 2)) <> CStr(rB(5 + i * 2)) Then ccn = 2: Exit For
                Next i
            End If

            buf(idx, 1) = 3: buf(idx, 2) = ccv: buf(idx, 3) = ccn
            buf(idx, 4) = rA(1): buf(idx, 5) = rB(1): buf(idx, 6) = rA(4): buf(idx, 7) = rA(38)
            buf(idx, 8) = rA(37): buf(idx, 9) = rA(39): buf(idx, 10) = rB(39)
            For i = 1 To 15
                buf(idx, 10 + i) = rA(6 + i * 2) ' K01..K15
                buf(idx, 25 + i) = rA(5 + i * 2) ' N01..N15
            Next i
            buf(idx, 41) = rA(2): buf(idx, 42) = rA(3): buf(idx, 43) = rB(2): buf(idx, 44) = rB(3)
            buf(idx, 45) = rA(40): buf(idx, 46) = rB(40)
        End Sub
        Private Sub FillExcelCckRowSingle(ByRef buf() As Variant, ByVal idx As Long, ByRef rRow As Variant, ByVal isLeft As Boolean)
            buf(idx, 1) = IIf(isLeft, 2, 1)
            buf(idx, 2) = 0
            buf(idx, 3) = 0
            buf(idx, 4) = IIf(isLeft, rRow(1), Empty) ' IPNT1
            buf(idx, 5) = IIf(isLeft, Empty, rRow(1)) ' IPNT2
            buf(idx, 6) = rRow(4)                     ' LVL
            buf(idx, 7) = rRow(38)                    ' TP
            buf(idx, 8) = rRow(37)                    ' NM
            buf(idx, 9) = IIf(isLeft, rRow(39), Empty)  ' SVL (Точка 1)
            buf(idx, 10) = IIf(isLeft, Empty, rRow(39)) ' SVL2 (Точка 2)

            Dim i As Long
            For i = 1 To 15
                buf(idx, 10 + i) = rRow(6 + i * 2)      ' K01..K15
                buf(idx, 25 + i) = rRow(5 + i * 2)      ' N01..N15
            Next i

            buf(idx, 41) = IIf(isLeft, rRow(2), Empty)  ' IKEY (Точка 1)
            buf(idx, 42) = IIf(isLeft, rRow(3), Empty)  ' IVAL (Точка 1)
            buf(idx, 43) = IIf(isLeft, Empty, rRow(2))  ' IKEY2 (Точка 2)
            buf(idx, 44) = IIf(isLeft, Empty, rRow(3))  ' IVAL2 (Точка 2)
            buf(idx, 45) = IIf(isLeft, rRow(40), Empty) ' VL (Точка 1)
            buf(idx, 46) = IIf(isLeft, Empty, rRow(40)) ' VL2 (Точка 2)
        End Sub


