Attribute VB_Name = "DocExtractor"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegPgm
' МОДУЛЬ: DocExtractor
' НАЗНАЧЕНИЕ: Генерация файла "Лицо системы" (SYSTEM_FACE.md) — экстракт процедур, комментариев и диагностических сообщений
Option Explicit

Public Sub GenerateSystemFaceDoc(ByVal srcRootDir As String, ByVal outMdPath As String)
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(srcRootDir) Then
        Set fso = Nothing
        Err.Raise vbObjectError + 801, "DocExtractor", "Каталог исходников не найден: " & srcRootDir
    End If

    Dim mdOut As String, filesCount As Long
    mdOut = "# Лицо системы WinReg & WinLock (Процедуры, комментарии и диагностика)" & vbCrLf & vbCrLf
    mdOut = mdOut & "> Автоматически сгенерированный паспорт человекочитаемых комментариев и кодов сообщений по всем модулям проекта." & vbCrLf & vbCrLf

    ProcessFolderRecursive fso.GetFolder(srcRootDir), mdOut, filesCount

    Dim stm As Object: Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.WriteText mdOut
    stm.SaveToFile outMdPath, 2
    stm.Close
    Set stm = Nothing
    Set fso = Nothing

    Debug.Print "[DOC EXTRACTOR] Обработано файлов (.bas/.cls): " & filesCount & " | Создан: " & outMdPath
End Sub

Private Sub ProcessFolderRecursive(ByRef fld As Object, ByRef mdOut As String, ByRef filesCount As Long)
    Dim fl As Object, ext As String
    For Each fl In fld.files
        ext = LCase$(Right$(fl.name, 4))
        If ext = ".bas" Or ext = ".cls" Then
            filesCount = filesCount + 1
            ParseVbaFileToMd fl.Path, fld.name & "/" & fl.name, mdOut
        End If
    Next fl

    Dim subFld As Object
    For Each subFld In fld.SubFolders
        ProcessFolderRecursive subFld, mdOut, filesCount
    Next subFld
End Sub

Private Sub ParseVbaFileToMd(ByVal filePath As String, ByVal displayTitle As String, ByRef mdOut As String)
    Dim stm As Object: Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile filePath
    Dim txt As String: txt = stm.ReadText
    stm.Close: Set stm = Nothing

    Dim lines() As String: lines = Split(Replace(txt, vbCrLf, vbLf), vbLf)
    Dim fileBlock As String
    Dim inProc As Boolean, procHeader As String, procComments As String
    Dim i As Long, trimLn As String

    For i = LBound(lines) To UBound(lines)
        trimLn = Trim$(lines(i))

        If Not inProc Then
            If IsProcStart(trimLn) Then
                inProc = True
                procHeader = trimLn
                procComments = ""
            End If
        Else
            If IsProcEnd(trimLn) Then
                If Len(procComments) > 0 Then
                    fileBlock = fileBlock & "### `" & procHeader & "` (Начало)" & vbCrLf
                    fileBlock = fileBlock & procComments
                    fileBlock = fileBlock & "**Конец:** `" & GetProcShortName(procHeader) & "`" & vbCrLf & vbCrLf
                End If
                inProc = False
                procHeader = ""
                procComments = ""
            Else
                If Left$(trimLn, 1) = "'" Then
                    procComments = procComments & "- " & trimLn & vbCrLf
                ElseIf InStr(1, trimLn, " '", vbBinaryCompare) > 0 Then
                    procComments = procComments & "- `" & trimLn & "`" & vbCrLf
                ElseIf InStr(1, trimLn, "[WRG-", vbBinaryCompare) > 0 Or _
                        InStr(1, trimLn, "[WLK-", vbBinaryCompare) > 0 Or _
                        InStr(1, trimLn, "[API ", vbBinaryCompare) > 0 Then
                    procComments = procComments & "- **Сообщение:** `" & trimLn & "`" & vbCrLf
                End If
            End If
        End If
    Next i

    If Len(fileBlock) > 0 Then
        mdOut = mdOut & "## Модуль `" & displayTitle & "`" & vbCrLf & vbCrLf & fileBlock & "---" & vbCrLf & vbCrLf
    End If
End Sub

Private Function IsProcStart(ByVal ln As String) As Boolean
    Dim u As String: u = UCase$(ln)
    If Left$(u, 11) = "PUBLIC SUB " Or Left$(u, 12) = "PRIVATE SUB " Or Left$(u, 4) = "SUB " Or _
        Left$(u, 16) = "PUBLIC FUNCTION " Or Left$(u, 17) = "PRIVATE FUNCTION " Or Left$(u, 9) = "FUNCTION " Or _
        Left$(u, 16) = "PUBLIC PROPERTY " Or Left$(u, 17) = "PRIVATE PROPERTY " Then
    IsProcStart = True
End If
End Function

Private Function IsProcEnd(ByVal ln As String) As Boolean
    Dim u As String: u = UCase$(ln)
    IsProcEnd = (u = "END SUB" Or u = "END FUNCTION" Or u = "END PROPERTY")
End Function

Private Function GetProcShortName(ByVal headerLn As String) As String
    Dim p As Long: p = InStr(1, headerLn, "(", vbBinaryCompare)
    If p > 0 Then
        GetProcShortName = Trim$(Left$(headerLn, p - 1))
    Else
        GetProcShortName = headerLn
    End If
End Function


