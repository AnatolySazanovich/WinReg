Option Explicit

If WScript.Arguments.Count < 1 Then
    WScript.StdOut.WriteLine "Usage: cscript //nologo Run_WinReg_Job.vbs [LANG:EN|RU] <Step1> [WAIT:sec] [Step2] ..."
    WScript.Quit 1
End If

Dim lang: lang = "EN" ' Default: "EN" or "RU"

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

Dim i, stepArg
For i = 0 To WScript.Arguments.Count - 1
    stepArg = Trim(WScript.Arguments(i))
    If UCase(Left(stepArg, 5)) = "LANG:" Then
        lang = UCase(Mid(stepArg, 6))
    End If
Next

WScript.StdOut.WriteLine Now & " | [BAT-RUNNER] " & T("Initializing single Excel session...", "Инициализация единого сеанса Excel...")
Set xlApp = CreateObject("Excel.Application")
xlApp.Visible = False
xlApp.DisplayAlerts = False
xlApp.AutomationSecurity = 1
xlApp.Workbooks.Open jobXlamPath

Dim waitSec, wb
For i = 0 To WScript.Arguments.Count - 1
    stepArg = Trim(WScript.Arguments(i))

    If UCase(Left(stepArg, 5)) = "LANG:" Then
        ' Language flag already parsed
    ElseIf UCase(Left(stepArg, 5)) = "WAIT:" Then
        waitSec = CLng(Mid(stepArg, 6))
        WScript.StdOut.WriteLine Now & " | [BAT-RUNNER] " & T("Pause between snapshots: " & waitSec & " sec...", "Пауза между снимками: " & waitSec & " сек...")
        WScript.Sleep waitSec * 1000
    Else
        WScript.StdOut.WriteLine Now & " | [BAT-RUNNER] " & T("Starting step (STEP): ", "Запуск шага (STEP): ") & stepArg
        On Error Resume Next
        xlApp.Run "'WinRegJob.xlam'!" & stepArg & "." & stepArg
        If Err.Number <> 0 Then
            WScript.StdOut.WriteLine Now & " | [ERROR] " & T("Step failed ", "Сбой шага ") & stepArg & ": " & Err.Number & " - " & Err.Description
            For Each wb In xlApp.Workbooks : wb.Close False : Next
            xlApp.Quit
            Set xlApp = Nothing
            WScript.Quit 3
        End If
        On Error GoTo 0
        WScript.StdOut.WriteLine Now & " | [BAT-RUNNER] " & T("Step completed successfully: ", "Шаг завершен успешно: ") & stepArg
    End If
Next

For Each wb In xlApp.Workbooks : wb.Close False : Next
xlApp.Quit
Set xlApp = Nothing
WScript.StdOut.WriteLine Now & " | [BAT-RUNNER] " & T("Single Excel session finished.", "Единый сеанс Excel завершен.")
