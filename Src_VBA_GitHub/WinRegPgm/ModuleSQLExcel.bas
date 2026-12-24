Attribute VB_Name = "ModuleSQLExcel"
' @GITHUB_EXPORT

Option Explicit

Public Sub SQLExcel(ByVal scriptFileName As String, Optional ByRef activeLogger As MsgLogger = Nothing)
    Dim tStart As Double: tStart = Timer
    ModuleWinRegIni.InitExcelDefaultPaths

    Dim fullScriptPath As String
    If InStr(1, scriptFileName, "\") > 0 Or InStr(1, scriptFileName, ":") > 0 Then
        fullScriptPath = scriptFileName
    Else
        Dim sDir As String: sDir = ModuleWinRegIni.DWH_SQLExcel_ScriptsDir
        If Right$(sDir, 1) <> "\" Then sDir = sDir & "\"
        fullScriptPath = sDir & scriptFileName
    End If

    If Not activeLogger Is Nothing Then
        activeLogger.WriteLog "[SQLEXCEL] " & LMsg("Running script: ", "Запуск скрипта: ") & fullScriptPath
    End If

    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(fullScriptPath) Then
        Set fso = Nothing
        Err.Raise vbObjectError + 720, "ModuleSQLExcel.SQLExcel", "[WRG-XLS-020] " & LMsg("Script not found: ", "Скрипт не найден: ") & fullScriptPath

        End If

    Dim ff As Integer: ff = FreeFile
    Open fullScriptPath For Binary Access Read As #ff
    Dim fileContent As String
    If LOF(ff) > 0 Then
        fileContent = Space$(LOF(ff))
        Get #ff, 1, fileContent
    End If
    Close #ff

    Dim allLines() As String
    allLines = Split(Replace(fileContent, vbCrLf, vbLf), vbLf)

    Dim rawLines() As String, lineCnt As Long: lineCnt = 0
    Dim curLine As String, idxL As Long
    For idxL = LBound(allLines) To UBound(allLines)
        curLine = Trim$(allLines(idxL))
        If Len(curLine) > 0 And Left$(curLine, 2) <> "--" And Left$(curLine, 1) <> "#" Then
            ReDim Preserve rawLines(0 To lineCnt)
            rawLines(lineCnt) = curLine
            lineCnt = lineCnt + 1
        End If
    Next idxL

    If lineCnt = 0 Then
        Set fso = Nothing
        Err.Raise vbObjectError + 721, "ModuleSQLExcel.SQLExcel", "[WRG-XLS-021] " & LMsg("Script is empty: ", "Скрипт пуст: ") & fullScriptPath
    End If

    Dim headerLine As String: headerLine = rawLines(0)
    Dim uHeader As String: uHeader = UCase$(headerLine)
    Dim restStr As String

    If Left$(uHeader, 11) = "CREATE BOOK" Then
        restStr = Trim$(Mid$(headerLine, 12))
    ElseIf Left$(uHeader, 12) = "CREATE SHEET" Then
        restStr = Trim$(Mid$(headerLine, 13))
    Else
        Set fso = Nothing
        Err.Raise vbObjectError + 722, "ModuleSQLExcel.SQLExcel", _
            "[WRG-XLS-022] " & LMsg("Expected CREATE BOOK: ", "Ожидается CREATE BOOK: ") & headerLine

    End If

    Dim pPos As Long: pPos = InStr(1, restStr, "(")
    Dim tableName As String
    If pPos > 0 Then
        tableName = UCase$(Trim$(Left$(restStr, pPos - 1)))
    Else
        tableName = UCase$(Trim$(restStr))
    End If

    Dim targetBookPath As String, sheetName As String

    Select Case tableName
        Case "RG.PNTS", "PNTS":       targetBookPath = NormDir(ModuleWinRegIni.DWH_Excel_Pnts) & "TS_RG_Pnts.xlsx":       sheetName = "PNTS"
        Case "RG.DWH", "DWH":         targetBookPath = NormDir(ModuleWinRegIni.DWH_Excel_DWH) & "TS_RG_DWH.xlsx":         sheetName = "DWH"
        Case "RG.CC", "CC":           targetBookPath = NormDir(ModuleWinRegIni.DWH_Excel_CC) & "TS_RG_CC.xlsx":           sheetName = "CC"
        Case "RG.KEYS", "KEYS":       targetBookPath = NormDir(ModuleWinRegIni.DWH_Excel_Keys) & "TS_RG_Keys.xlsx":       sheetName = "KEYS"
        Case "RG.VALS", "VALS":       targetBookPath = NormDir(ModuleWinRegIni.DWH_Excel_Vals) & "TS_RG_Vals.xlsx":       sheetName = "VALS"
        Case "RG.KVALS", "KVALS":     targetBookPath = NormDir(ModuleWinRegIni.DWH_Excel_KVals) & "TS_RG_KVals.xlsx":     sheetName = "KVALS"
        Case "RG.CCKVALS", "CCKVALS": targetBookPath = NormDir(ModuleWinRegIni.DWH_Excel_CCKVals) & "TS_RG_CCKVals.xlsx": sheetName = "CCKVALS"
        Case Else
            Set fso = Nothing
            Err.Raise vbObjectError + 723, "ModuleSQLExcel.SQLExcel", _
                "[WRG-XLS-023] " & LMsg("Unknown table: ", "Неизвестная таблица: ") & tableName
    End Select

    Dim parentFolder As String: parentFolder = fso.GetParentFolderName(targetBookPath)
    If Len(parentFolder) > 0 Then
        If Not fso.FolderExists(parentFolder) Then
            fso.CreateFolder parentFolder
            If Not activeLogger Is Nothing Then
                activeLogger.WriteLog "[SQLEXCEL] " & LMsg("Created storage folder: ", "Создан каталог хранилища: ") & parentFolder
            End If
        End If
    End If

    Dim fullBody As String: fullBody = ""
    Dim i As Long
    For i = 0 To lineCnt - 1
        fullBody = fullBody & " " & rawLines(i)
    Next i

    Dim openParen As Long: openParen = InStr(1, fullBody, "(")
    Dim closeParen As Long: closeParen = InStrRev(fullBody, ")")
    If openParen = 0 Or closeParen <= openParen Then
        Set fso = Nothing
        Err.Raise vbObjectError + 724, "ModuleSQLExcel.SQLExcel", _
            "[WRG-XLS-024] " & LMsg("Column definitions in parentheses not found.", "Не найдено описание колонок в скобках.")

    End If

    Dim colsSpec As String: colsSpec = Mid$(fullBody, openParen + 1, closeParen - openParen - 1)
    Dim colDefs() As String: colDefs = SplitByTopLevelComma(colsSpec)

    Dim colNames() As String, colTypes() As String, colNotNull() As Boolean
    Dim colCount As Long: colCount = 0

    Dim defItem As String, tokens() As String, cName As String, cType As String, uDef As String
    For i = LBound(colDefs) To UBound(colDefs)
        defItem = Trim$(colDefs(i))
        If Len(defItem) > 0 Then
            uDef = UCase$(defItem)

            If Left$(uDef, 11) <> "PRIMARY KEY" And Left$(uDef, 10) <> "CONSTRAINT" And Left$(uDef, 11) <> "FOREIGN KEY" Then
                tokens = Split(NormalizeSpaces(defItem), " ")
                cName = Trim$(tokens(0))
                If UBound(tokens) >= 1 Then cType = UCase$(Trim$(tokens(1))) Else cType = "VARCHAR2"

                ReDim Preserve colNames(0 To colCount)
                ReDim Preserve colTypes(0 To colCount)
                ReDim Preserve colNotNull(0 To colCount)

                colNames(colCount) = cName
                colTypes(colCount) = cType
                colNotNull(colCount) = (InStr(1, uDef, "NOT NULL") > 0)
                colCount = colCount + 1
            End If
        End If
    Next i

    If fso.FileExists(targetBookPath) Then
        fso.DeleteFile targetBookPath, True
        If Not activeLogger Is Nothing Then
            activeLogger.WriteLog "[SQLEXCEL] " & LMsg("Deleted old workbook: ", "Удален старый файл книги: ") & targetBookPath

        End If
    End If
    Set fso = Nothing

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Dim wb As Workbook: Set wb = Workbooks.Add(xlWBATWorksheet)
    Dim ws As Worksheet: Set ws = wb.Worksheets(1)
    ws.name = sheetName

    Dim c As Long, hdrCell As Range
    Dim colColor As Long, hdrColor As Long
    For c = 0 To colCount - 1
        Set hdrCell = ws.Cells(1, c + 1)
        hdrCell.value = colNames(c)
        hdrCell.Font.Bold = colNotNull(c)
        hdrCell.Borders.LineStyle = xlContinuous
        hdrCell.Borders.Color = RGB(180, 180, 180)

        If InStr(1, colTypes(c), "NUM") > 0 Or InStr(1, colTypes(c), "INT") > 0 Or InStr(1, colTypes(c), "LONG") > 0 Then
            colColor = RGB(242, 245, 252)
            hdrColor = RGB(217, 225, 242)
        ElseIf InStr(1, colTypes(c), "DATE") > 0 Or InStr(1, colTypes(c), "TIME") > 0 Then
            colColor = RGB(254, 246, 240)
            hdrColor = RGB(252, 228, 214)
        Else
            colColor = RGB(244, 249, 241)
            hdrColor = RGB(226, 239, 218)
        End If

        ws.Columns(c + 1).Interior.Color = colColor
        hdrCell.Interior.Color = hdrColor
    Next c

    ws.Range(ws.Cells(1, 1), ws.Cells(1, colCount)).Columns.AutoFit
    If Not ws.AutoFilterMode Then
        ws.Range(ws.Cells(1, 1), ws.Cells(1, colCount)).AutoFilter
    End If
    For c = 1 To colCount
        ws.Columns(c).ColumnWidth = ws.Columns(c).ColumnWidth + 3.5
        If InStr(1, colTypes(c - 1), "DATE") > 0 Or InStr(1, colTypes(c - 1), "TIME") > 0 Then
            If ws.Columns(c).ColumnWidth < 21 Then ws.Columns(c).ColumnWidth = 21
        End If
    Next c

    wb.SaveAs Filename:=targetBookPath, FileFormat:=xlOpenXMLWorkbook
    wb.Close False

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    Dim elSec As Double: elSec = ModuleWinRegPgm.CalcElapsedSeconds(tStart)
    If Not activeLogger Is Nothing Then
        activeLogger.WriteLog "[SQLEXCEL FINISH] " & LMsg("Created empty workbook (" & colCount & " cols): ", "Создана пустая книга (" & colCount & " колонок): ") & targetBookPath & " (" & Format$(elSec, "0.00") & " s)"
    End If
End Sub

Private Function NormDir(ByVal p As String) As String
    p = Trim$(p)
    If Right$(p, 1) <> "\" Then p = p & "\"
    NormDir = p
End Function

Private Function NormalizeSpaces(ByVal s As String) As String
    s = Replace(s, vbTab, " ")
    Do While InStr(1, s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    NormalizeSpaces = Trim$(s)
End Function

Private Function SplitByTopLevelComma(ByVal s As String) As String()
    Dim res() As String, cnt As Long: cnt = 0
    Dim depth As Long: depth = 0
    Dim startPos As Long: startPos = 1
    Dim i As Long, ch As String

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = "(" Then
            depth = depth + 1
        ElseIf ch = ")" Then
            If depth > 0 Then depth = depth - 1
        ElseIf ch = "," And depth = 0 Then
            ReDim Preserve res(0 To cnt)
            res(cnt) = Mid$(s, startPos, i - startPos)
            cnt = cnt + 1
            startPos = i + 1
        End If
    Next i

    ReDim Preserve res(0 To cnt)
    res(cnt) = Mid$(s, startPos)
    SplitByTopLevelComma = res
End Function

