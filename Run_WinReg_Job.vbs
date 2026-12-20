Option Explicit

If WScript.Arguments.Count < 1 Then
    WScript.StdOut.WriteLine "Usage: cscript //nologo Run_WinReg_Job.vbs [LANG:EN|RU] <Step1> [WAIT:sec] [ARG:val] ..."
    WScript.Quit 1
End If

Dim lang: lang = "EN"

Function T(ByVal enStr, ByVal ruStr)
    If UCase(lang) = "RU" Then T = ruStr Else T = enStr
End Function

Dim fso, rootDir, jobXlamPath, xlApp
Set fso = CreateObject("Scripting.FileSystemObject")
rootDir = fso.GetParentFolderName(WScript.ScriptFullName) & "\"
jobXlamPath = rootDir & "WinRegJob.xlam"

If Not fso.FileExists(jobXlamPath) Then
    WScript.StdOut.WriteLine "[ERROR] WinRegJob.xlam not found: " & jobXlamPath
    WScript.Quit 2
End If

Dim i, argItem, rawArgs(), argCnt
argCnt = 0
For i = 0 To WScript.Arguments.Count - 1
    argItem = Trim(WScript.Arguments(i))
    If UCase(Left(argItem, 5)) = "LANG:" Then
        lang = UCase(Mid(argItem, 6))
    ElseIf UCase(Left(argItem, 4)) = "ARG:" Then
        ReDim Preserve rawArgs(argCnt)
        rawArgs(argCnt) = Mid(argItem, 5)
        argCnt = argCnt + 1
    End If
Next

WScript.StdOut.WriteLine Now & " | [BAT-RUNNER] " & T("Initializing single Excel session...", "Инициализация единого сеанса Excel...")
Set xlApp = CreateObject("Excel.Application")
xlApp.Visible = False
xlApp.DisplayAlerts = False
xlApp.AutomationSecurity = 1
xlApp.Workbooks.Open jobXlamPath

Dim waitSec, wb, macroCall
For i = 0 To WScript.Arguments.Count - 1
    argItem = Trim(WScript.Arguments(i))

    If UCase(Left(argItem, 5)) = "LANG:" Or UCase(Left(argItem, 4)) = "ARG:" Then
        ' Parsed earlier
    ElseIf UCase(Left(argItem, 5)) = "WAIT:" Then
        waitSec = CLng(Mid(argItem, 6))
        WScript.StdOut.WriteLine Now & " | [BAT-RUNNER] " & T("Pause: " & waitSec & " sec...", "Пауза: " & waitSec & " сек...")
        WScript.Sleep waitSec * 1000
    Else
        WScript.StdOut.WriteLine Now & " | [BAT-RUNNER] " & T("Starting step: ", "Запуск шага: ") & argItem
        macroCall = "'WinRegJob.xlam'!" & argItem & "." & argItem
        On Error Resume Next
        Select Case argCnt
            Case 0: xlApp.Run macroCall
            Case 1: xlApp.Run macroCall, rawArgs(0)
            Case 2: xlApp.Run macroCall, rawArgs(0), rawArgs(1)
            Case 3: xlApp.Run macroCall, rawArgs(0), rawArgs(1), rawArgs(2)
            Case 4: xlApp.Run macroCall, rawArgs(0), rawArgs(1), rawArgs(2), rawArgs(3)
        End Select
        If Err.Number <> 0 Then
            WScript.StdOut.WriteLine Now & " | [ERROR] " & T("Step failed ", "Сбой шага ") & argItem & ": " & Err.Number & " - " & Err.Description
            For Each wb In xlApp.Workbooks : wb.Close False : Next
            xlApp.Quit
            Set xlApp = Nothing
            WScript.Quit 3
        End If
        On Error GoTo 0
        WScript.StdOut.WriteLine Now & " | [BAT-RUNNER] " & T("Step completed: ", "Шаг завершен: ") & argItem
    End If
Next

For Each wb In xlApp.Workbooks : wb.Close False : Next
xlApp.Quit
Set xlApp = Nothing
WScript.StdOut.WriteLine Now & " | [BAT-RUNNER] " & T("Session finished.", "Сеанс завершен.")
