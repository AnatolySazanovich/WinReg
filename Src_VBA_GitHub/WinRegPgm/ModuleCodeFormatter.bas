Attribute VB_Name = "ModuleCodeFormatter"
' @GITHUB_EXPORT
Option Explicit

'             и выборочный экспорт модулей с меткой '@GITHUB_EXPORT

Private Const INDENT_SIZE As Long = 4
Private Const ANNOTATION_SCAN_LINES As Long = 25

Public Sub FormatAndExportProjects( _
    ByVal exportBaseDir As String, _
    Optional ByVal cleanCommentYears As String = "2026,2027", _
    Optional ByVal githubOnly As Boolean = True, _
    Optional ByVal githubTag As String = "@GITHUB_EXPORT", _
    Optional ByVal targetProjects As Variant, _
    Optional ByVal stripComments As Boolean = False, _
    Optional ByVal skipFormat As Boolean = False)

    If IsMissing(targetProjects) Or IsEmpty(targetProjects) Then
        targetProjects = Array("WinRegIni", "WinRegAPI", "WinKernelAPI", "WinRegPgm", "WinRegJob", _
                               "WinLockPgm", "WinLockAPI", "WinLockIni")
    End If

    Dim yearsArr() As String
    If Len(Trim$(cleanCommentYears)) > 0 Then
        yearsArr = Split(Replace(cleanCommentYears, " ", ""), ",")
    Else
        ReDim yearsArr(0 To -1)
    End If

    Dim vbProj As Object
    Dim projName As Variant
    Dim foundProjCount As Long
    Dim totalExportedCount As Long

    EnsureFolderExists exportBaseDir

    For Each projName In targetProjects
        Set vbProj = FindVBProjectByName(CStr(projName))
        If Not vbProj Is Nothing Then
            foundProjCount = foundProjCount + 1
            Debug.Print "=== Проект: " & vbProj.name & " ==="

            If Not skipFormat Then FormatSingleProject vbProj, yearsArr
            totalExportedCount = totalExportedCount + ExportSingleProject(vbProj, exportBaseDir & "\" & vbProj.name, githubOnly, githubTag, stripComments)
            If Not skipFormat Then SaveAddinWorkbook vbProj
        Else

            Debug.Print "[SKIP] Проект не загружен в Excel: " & CStr(projName)
        End If
    Next projName

    MsgBox "Обработка завершена!" & vbCrLf & _
           "Обработано надстроек: " & foundProjCount & vbCrLf & _
           "Экспортировано модулей/классов: " & totalExportedCount & vbCrLf & _
           "Каталог выгрузки: " & exportBaseDir, vbInformation, "WinReg Release Exporter"
End Sub

Private Function FindVBProjectByName(ByVal projectName As String) As Object
    Dim p As Object
    For Each p In Application.VBE.VBProjects
        If StrComp(p.name, projectName, vbTextCompare) = 0 Then
            Set FindVBProjectByName = p
            Exit Function
        End If
    Next p
    Set FindVBProjectByName = Nothing
End Function

Private Sub FormatSingleProject(ByRef vbProj As Object, ByRef yearsArr() As String)
    Dim vbComp As Object
    Dim codeMod As Object
    Dim lineCount As Long
    Dim rawCode As String
    Dim formattedCode As String

    For Each vbComp In vbProj.VBComponents

        If vbComp.Type = 1 Or vbComp.Type = 2 Or vbComp.Type = 3 Then

            If StrComp(vbComp.name, "ModuleCodeFormatter", vbTextCompare) <> 0 Then
                Set codeMod = vbComp.CodeModule
                lineCount = codeMod.CountOfLines
                If lineCount > 0 Then
                    rawCode = codeMod.lines(1, lineCount)
                    formattedCode = FormatVBACodeText(rawCode, yearsArr)
                    codeMod.DeleteLines 1, lineCount
                    codeMod.AddFromString formattedCode
                    Debug.Print "  [FORMATTED] " & vbComp.name
                End If
            End If
        End If
    Next vbComp
End Sub

' Экспорт модулей/классов (с учетом аннотации @GITHUB_EXPORT)

Private Function ExportSingleProject( _
    ByRef vbProj As Object, _
    ByVal targetDir As String, _
    ByVal githubOnly As Boolean, _
    ByVal githubTag As String, _
    Optional ByVal stripComments As Boolean = False) As Long

    Dim vbComp As Object
    Dim ext As String
    Dim outFile As String
    Dim exportedCnt As Long
    Dim dirCreated As Boolean

    For Each vbComp In vbProj.VBComponents
        Select Case vbComp.Type
            Case 1: ext = ".bas"
            Case 2: ext = ".cls"
            Case 3: ext = ".frm"
            Case Else: ext = ""
        End Select

        If ext <> "" Then
            If Not githubOnly Or HasExportAnnotation(vbComp, githubTag) Then
                If Not dirCreated Then
                    EnsureFolderExists targetDir
                    dirCreated = True
                End If

                outFile = targetDir & "\" & vbComp.name & ext
                If Dir(outFile) <> "" Then Kill outFile
                vbComp.Export outFile

                If stripComments Then
                    StripCommentsFromExportedFile outFile, githubTag
                End If

                exportedCnt = exportedCnt + 1
                Debug.Print "  [EXPORTED]  " & outFile
            End If
        End If
    Next vbComp

    ExportSingleProject = exportedCnt
End Function

' Проверяет наличие аннотации '@GITHUB_EXPORT в первых N строках модуля/класса
Private Function HasExportAnnotation(ByRef vbComp As Object, ByVal tagText As String) As Boolean
    Dim codeMod As Object
    Set codeMod = vbComp.CodeModule
    Dim maxLines As Long
    maxLines = codeMod.CountOfLines
    If maxLines = 0 Then Exit Function
    If maxLines > ANNOTATION_SCAN_LINES Then maxLines = ANNOTATION_SCAN_LINES

    Dim headText As String
    headText = UCase$(codeMod.lines(1, maxLines))
    HasExportAnnotation = (InStr(1, headText, UCase$(tagText), vbTextCompare) > 0)
End Function

Private Sub SaveAddinWorkbook(ByRef vbProj As Object)
    On Error Resume Next
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, vbProj.Filename, vbTextCompare) = 0 Then
            wb.Save
            Debug.Print "  [SAVED]     " & wb.name
            Exit For
        End If
    Next wb
    On Error GoTo 0
End Sub

Public Function FormatVBACodeText(ByVal sourceText As String, ByRef yearsArr() As String) As String
    Dim lines() As String
    lines = Split(Replace(sourceText, vbCrLf, vbLf), vbLf)

    Dim outLines() As String
    ReDim outLines(LBound(lines) To UBound(lines))

    Dim indentLevel As Long: indentLevel = 0
    Dim isContinuation As Boolean: isContinuation = False
    Dim prevWasBlank As Boolean: prevWasBlank = False
    Dim outIdx As Long: outIdx = -1

    Dim i As Long
    Dim trimmedLine As String
    Dim codePart As String
    Dim preDedent As Long
    Dim postIndent As Long
    Dim effectiveIndent As Long

    For i = LBound(lines) To UBound(lines)
        trimmedLine = Trim$(lines(i))

        If IsTempDebugComment(trimmedLine, yearsArr) Then
            GoTo NextLine
        End If

        If Len(trimmedLine) = 0 Then
            If Not prevWasBlank And outIdx >= 0 Then
                outIdx = outIdx + 1
                outLines(outIdx) = ""
                prevWasBlank = True
            End If
            isContinuation = False
            GoTo NextLine
        End If
        prevWasBlank = False

        codePart = StripTrailingComment(trimmedLine)

        If isContinuation Then
            effectiveIndent = indentLevel + 1
            If effectiveIndent < 0 Then effectiveIndent = 0
            outIdx = outIdx + 1
            outLines(outIdx) = Space$(effectiveIndent * INDENT_SIZE) & trimmedLine
        Else
            AnalyzeLineIndent DeltaCode:=codePart, preDedent:=preDedent, postIndent:=postIndent

            indentLevel = indentLevel - preDedent
            If indentLevel < 0 Then indentLevel = 0

            outIdx = outIdx + 1
            outLines(outIdx) = Space$(indentLevel * INDENT_SIZE) & trimmedLine

            indentLevel = indentLevel + postIndent
            If indentLevel < 0 Then indentLevel = 0
        End If

        isContinuation = (Right$(RTrim$(codePart), 2) = " _" Or RTrim$(codePart) = "_")
NextLine:
    Next i

    If outIdx < 0 Then
        FormatVBACodeText = ""
    Else
        ReDim Preserve outLines(0 To outIdx)
        FormatVBACodeText = Join(outLines, vbCrLf)
    End If
End Function

Private Function IsTempDebugComment(ByVal trimmedLine As String, ByRef yearsArr() As String) As Boolean
    If Left$(trimmedLine, 1) <> "'" Then Exit Function

    Dim body As String
    body = Trim$(Mid$(trimmedLine, 2))
    If Len(body) = 0 Then Exit Function

    If Len(body) <= 2 And IsNumeric(body) Then
        IsTempDebugComment = True
        Exit Function
    End If

    Dim yIdx As Long
    Dim yrStr As String
    On Error Resume Next
    For yIdx = LBound(yearsArr) To UBound(yearsArr)
        yrStr = Trim$(yearsArr(yIdx))
        If Len(yrStr) = 4 And Left$(body, 4) = yrStr Then
            If Len(body) >= 8 And IsNumeric(Left$(body, 8)) Then
                IsTempDebugComment = True
                Exit Function
            End If
        End If
    Next yIdx
    On Error GoTo 0
End Function

Private Sub AnalyzeLineIndent(ByVal DeltaCode As String, ByRef preDedent As Long, ByRef postIndent As Long)
    preDedent = 0
    postIndent = 0

    Dim uCode As String
    uCode = UCase$(Trim$(DeltaCode))
    If Len(uCode) = 0 Or Left$(uCode, 1) = "'" Or Left$(uCode, 4) = "REM " Then Exit Sub

    Dim colonPos As Long
    colonPos = InStr(uCode, ":")
    If colonPos > 1 Then
        Dim prefix As String
        prefix = Left$(uCode, colonPos - 1)
        If InStr(prefix, " ") = 0 And InStr(prefix, "(") = 0 And InStr(prefix, """") = 0 Then
            uCode = Trim$(Mid$(uCode, colonPos + 1))
            If Len(uCode) = 0 Then Exit Sub
        End If
    End If

    If Left$(uCode, 1) = "#" Then
        preDedent = 999
        Exit Sub
    End If

    If StartsWithWord(uCode, "END SELECT") Then
        preDedent = 2
        Exit Sub
    End If

    If StartsWithWord(uCode, "END SUB") Or StartsWithWord(uCode, "END FUNCTION") Or _
       StartsWithWord(uCode, "END PROPERTY") Or StartsWithWord(uCode, "END IF") Or _
       StartsWithWord(uCode, "END WITH") Or StartsWithWord(uCode, "END TYPE") Or _
       StartsWithWord(uCode, "END ENUM") Or StartsWithWord(uCode, "NEXT") Or _
       StartsWithWord(uCode, "LOOP") Or StartsWithWord(uCode, "WEND") Then
        preDedent = 1
        Exit Sub
    End If

    If StartsWithWord(uCode, "ELSEIF") Or uCode = "ELSE" Or StartsWithWord(uCode, "ELSE ") Or StartsWithWord(uCode, "ELSE:") Then
        preDedent = 1
        postIndent = 1
        Exit Sub
    End If

    If StartsWithWord(uCode, "CASE ") Or uCode = "CASE" Then
        preDedent = 1
        postIndent = 1
        Exit Sub
    End If

    If StartsWithProcHeader(uCode) Then
        postIndent = 1
        Exit Sub
    End If

    If StartsWithWord(uCode, "TYPE ") Or StartsWithWord(uCode, "ENUM ") Or _
       StartsWithWord(uCode, "PRIVATE TYPE ") Or StartsWithWord(uCode, "PUBLIC TYPE ") Or _
       StartsWithWord(uCode, "PRIVATE ENUM ") Or StartsWithWord(uCode, "PUBLIC ENUM ") Then
        postIndent = 1
        Exit Sub
    End If

    If StartsWithWord(uCode, "SELECT CASE ") Then
        postIndent = 2
        Exit Sub
    End If

    If StartsWithWord(uCode, "FOR ") Or StartsWithWord(uCode, "DO ") Or uCode = "DO" Or _
       StartsWithWord(uCode, "WHILE ") Or StartsWithWord(uCode, "WITH ") Then
        postIndent = 1
        Exit Sub
    End If

    If StartsWithWord(uCode, "IF ") Then
        Dim thenPos As Long
        thenPos = InStrRev(uCode, " THEN")
        If thenPos > 0 Then
            Dim afterThen As String
            afterThen = Trim$(Mid$(uCode, thenPos + 5))
            If Len(afterThen) = 0 Or afterThen = "_" Then
                postIndent = 1
            End If
        End If
    End If
End Sub

Private Function StartsWithProcHeader(ByVal uCode As String) As Boolean
    Dim clean As String: clean = uCode
    If StartsWithWord(clean, "PUBLIC ") Then clean = Trim$(Mid$(clean, 8))
    If StartsWithWord(clean, "PRIVATE ") Then clean = Trim$(Mid$(clean, 9))
    If StartsWithWord(clean, "FRIEND ") Then clean = Trim$(Mid$(clean, 8))
    If StartsWithWord(clean, "STATIC ") Then clean = Trim$(Mid$(clean, 8))

    StartsWithProcHeader = StartsWithWord(clean, "SUB ") Or _
                           StartsWithWord(clean, "FUNCTION ") Or _
                           StartsWithWord(clean, "PROPERTY ")
End Function

Private Function StartsWithWord(ByVal textStr As String, ByVal prefixWord As String) As Boolean
    StartsWithWord = (Left$(textStr, Len(prefixWord)) = prefixWord)
End Function

Private Function StripTrailingComment(ByVal lineStr As String) As String
    Dim i As Long, inQuotes As Boolean, ch As String
    inQuotes = False
    For i = 1 To Len(lineStr)
        ch = Mid$(lineStr, i, 1)
        If ch = """" Then
            inQuotes = Not inQuotes
        ElseIf ch = "'" And Not inQuotes Then
            StripTrailingComment = Left$(lineStr, i - 1)
            Exit Function
        End If
    Next i
    StripTrailingComment = lineStr
End Function

Private Sub EnsureFolderExists(ByVal folderPath As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then
        Dim parentDir As String
        parentDir = fso.GetParentFolderName(folderPath)
        If Len(parentDir) > 0 And Not fso.FolderExists(parentDir) Then
            EnsureFolderExists parentDir
        End If
        fso.CreateFolder folderPath
    End If
    Set fso = Nothing
End Sub
Private Sub StripCommentsFromExportedFile(ByVal filePath As String, ByVal githubTag As String)
    Dim ff As Integer: ff = FreeFile
    Open filePath For Input As #ff
    Dim lines() As String, cnt As Long: cnt = 0
    Dim rawLine As String
    Do While Not EOF(ff)
        Line Input #ff, rawLine
        ReDim Preserve lines(0 To cnt)
        lines(cnt) = rawLine
        cnt = cnt + 1
    Loop
    Close #ff

    Dim outLines() As String, outCnt As Long: outCnt = 0
    Dim prevWasBlank As Boolean: prevWasBlank = False
    Dim i As Long, cleaned As String, trimL As String

    For i = 0 To cnt - 1
        rawLine = lines(i)
        trimL = Trim$(rawLine)

        ' Служебные заголовки файла (.cls / .bas) и метку @GITHUB_EXPORT сохраняем нетронутыми
        If Left$(trimL, 8) = "VERSION " Or Left$(trimL, 10) = "Attribute " Or _
           trimL = "BEGIN" Or trimL = "END" Or Left$(trimL, 6) = "MultiUse" Or _
           InStr(1, rawLine, githubTag, vbTextCompare) > 0 Then
            cleaned = rawLine
        Else
            cleaned = RemoveVbaCommentFromLine(rawLine)
        End If

        If Len(Trim$(cleaned)) = 0 Then

            If Not prevWasBlank And outCnt > 0 Then
                ReDim Preserve outLines(0 To outCnt)
                outLines(outCnt) = ""
                outCnt = outCnt + 1
                prevWasBlank = True
            End If
        Else
            ReDim Preserve outLines(0 To outCnt)
            outLines(outCnt) = RTrim$(cleaned)
            outCnt = outCnt + 1
            prevWasBlank = False
        End If
    Next i

    ff = FreeFile
    Open filePath For Output As #ff
    For i = 0 To outCnt - 1
        Print #ff, outLines(i)
    Next i
    Close #ff
End Sub

Private Function RemoveVbaCommentFromLine(ByVal codeLine As String) As String
    Dim inQuotes As Boolean: inQuotes = False
    Dim i As Long, ch As String, nextCh As String

    For i = 1 To Len(codeLine)
        ch = Mid$(codeLine, i, 1)
        If ch = """" Then
            If inQuotes Then
                nextCh = Mid$(codeLine, i + 1, 1)
                If nextCh = """" Then
                    i = i + 1
                Else
                    inQuotes = False
                End If
            Else
                inQuotes = True
            End If
        ElseIf Not inQuotes Then
            If ch = "'" Then
                RemoveVbaCommentFromLine = Left$(codeLine, i - 1)
                Exit Function
            End If
        End If
    Next i

    RemoveVbaCommentFromLine = codeLine
End Function

