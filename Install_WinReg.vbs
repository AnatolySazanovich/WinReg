Option Explicit

Dim fso, rootDir, srcRoot, xlApp
Set fso = CreateObject("Scripting.FileSystemObject")
rootDir = fso.GetParentFolderName(WScript.ScriptFullName) & "\"
srcRoot = rootDir & "Src_VBA_GitHub\"

If Not fso.FolderExists(srcRoot) Then
    WScript.StdOut.WriteLine "[ERROR] Source folder not found: " & srcRoot
    WScript.Quit 1
End If

WScript.StdOut.WriteLine Now & " | [INSTALLER] Starting clean Excel instance..."
Set xlApp = CreateObject("Excel.Application")
xlApp.Visible = False
xlApp.DisplayAlerts = False
xlApp.EnableEvents = False
xlApp.AutomationSecurity = 1 ' msoAutomationSecurityLow

' Порядок сборки строго по иерархии зависимостей
Dim addinsOrder
addinsOrder = Array( _
    "WinKernelAPI", _
    "WinLockIni", _
    "WinLockAPI", _
    "WinLockPgm", _
    "WinRegIni", _
    "WinRegAPI", _
    "WinRegPgm", _
    "WinRegJob" _
)

Dim addinName
For Each addinName In addinsOrder
    If fso.FolderExists(srcRoot & addinName) Then
        BuildAddIn addinName
    End If
Next

xlApp.Quit
Set xlApp = Nothing
WScript.StdOut.WriteLine "============================================================================"
WScript.StdOut.WriteLine "  INSTALLATION COMPLETED SUCCESSFULLY!"
WScript.StdOut.WriteLine "============================================================================"

Sub BuildAddIn(ByVal projName)
    Dim projDir, targetXlam, wb, vbProj, fileObj, ext, tmpImportFile
    projDir = srcRoot & projName & "\"
    targetXlam = rootDir & projName & ".xlam"

    WScript.StdOut.WriteLine Now & " | [BUILD] Compiling " & projName & ".xlam..."

    ' Закрываем одноименную книгу, если она вдруг подгрузилась в xlApp
    Dim openWb
    For Each openWb In xlApp.Workbooks
        If LCase(openWb.Name) = LCase(projName & ".xlam") Then
            openWb.Close False
        End If
    Next

    ' Удаляем старый .xlam перед пересборкой
    If fso.FileExists(targetXlam) Then
        On Error Resume Next
        fso.DeleteFile targetXlam, True
        If Err.Number <> 0 Then
            WScript.StdOut.WriteLine "[ERROR] Cannot overwrite locked file: " & targetXlam & " (" & Err.Description & ")"
            WScript.StdOut.WriteLine "        Close all running Excel windows and retry."
            xlApp.Quit
            WScript.Quit 2
        End If
        On Error GoTo 0
    End If

    Set wb = xlApp.Workbooks.Add
    Set vbProj = wb.VBProject
    vbProj.Name = projName

    ' Подключаем ссылки на нижестоящие надстройки
    AddDependencyRefs vbProj, projName

    ' Импортируем все .bas и .cls с принудительной нормализацией CRLF (защита от GitHub ZIP LF)
    Dim folderObj
    Set folderObj = fso.GetFolder(projDir)
    For Each fileObj In folderObj.Files
        ext = LCase(fso.GetExtensionName(fileObj.Name))
        If ext = "bas" Or ext = "cls" Then
            tmpImportFile = NormalizeCrlfTempCopy(fileObj.Path, fileObj.Name)
            vbProj.VBComponents.Import tmpImportFile
            On Error Resume Next
            fso.DeleteFile tmpImportFile, True
            On Error GoTo 0
        End If
    Next

    wb.IsAddin = True
    On Error Resume Next
    wb.SaveAs targetXlam, 55 ' xlOpenXMLAddIn
    If Err.Number <> 0 Then
        WScript.StdOut.WriteLine "[ERROR] SaveAs failed for " & targetXlam & ": " & Err.Number & " - " & Err.Description
        wb.Close False
        xlApp.Quit
        WScript.Quit 3
    End If
    On Error GoTo 0

    wb.Close False
    Set wb = Nothing
End Sub

Sub AddDependencyRefs(ByRef vbProj, ByVal projName)
    On Error Resume Next
    Select Case projName
        Case "WinLockAPI"
            vbProj.References.AddFromFile rootDir & "WinLockIni.xlam"
        Case "WinLockPgm"
            vbProj.References.AddFromFile rootDir & "WinKernelAPI.xlam"
            vbProj.References.AddFromFile rootDir & "WinLockIni.xlam"
            vbProj.References.AddFromFile rootDir & "WinLockAPI.xlam"
        Case "WinRegAPI"
            vbProj.References.AddFromFile rootDir & "WinRegIni.xlam"
        Case "WinRegPgm"
            vbProj.References.AddFromFile rootDir & "WinKernelAPI.xlam"
            vbProj.References.AddFromFile rootDir & "WinLockIni.xlam"
            vbProj.References.AddFromFile rootDir & "WinLockPgm.xlam"
            vbProj.References.AddFromFile rootDir & "WinRegIni.xlam"
            vbProj.References.AddFromFile rootDir & "WinRegAPI.xlam"
        Case "WinRegJob"
            vbProj.References.AddFromFile rootDir & "WinKernelAPI.xlam"
            vbProj.References.AddFromFile rootDir & "WinRegIni.xlam"
            vbProj.References.AddFromFile rootDir & "WinRegPgm.xlam"
    End Select
    On Error GoTo 0
End Sub

Function NormalizeCrlfTempCopy(ByVal srcPath, ByVal fileName)
    Dim tmpDir, tmpPath, stmIn, stmOut, txt
    tmpDir = fso.GetSpecialFolder(2) & "\" ' %TEMP%
    tmpPath = tmpDir & "wrg_imp_" & fileName

    Set stmIn = CreateObject("ADODB.Stream")
    stmIn.Type = 2 ' adTypeText
    stmIn.Charset = "windows-1251"
    stmIn.Open
    stmIn.LoadFromFile srcPath
    txt = stmIn.ReadText
    stmIn.Close

    ' Преобразуем одиночные LF (из GitHub ZIP) в строгие Windows CRLF
    txt = Replace(txt, vbCrLf, vbLf)
    txt = Replace(txt, vbLf, vbCrLf)

    Set stmOut = CreateObject("ADODB.Stream")
    stmOut.Type = 2
    stmOut.Charset = "windows-1251"
    stmOut.Open
    stmOut.WriteText txt
    stmOut.SaveToFile tmpPath, 2 ' adSaveCreateOverWrite
    stmOut.Close

    NormalizeCrlfTempCopy = tmpPath
End Function
