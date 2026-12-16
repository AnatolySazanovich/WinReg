Attribute VB_Name = "J3122RegToKeysVals2"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegJob  МОДУЛЬ: J3122RegToKeysVals2
Option Explicit

' Этап 2: Полный снимок текущего реестра Windows в точку 2 (IPNT = 2)
Public Sub J3122RegToKeysVals2()
    On Error Resume Next: Reset: On Error GoTo 0
    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "Logs\J3122RegToKeysVals2"

    ModuleWinRegIni.DWH_DBMS_TYPE = "EXCEL"
    On Error GoTo Err_Job

    Call WinRegCore.RegToSQL( _
        ipnt:=2, _
        branchList:="HKCU\Software;HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Run", _
        jobLabel:="J3122RegToKeysVals2", _
        activeLogger:=JobLog _
        )

    JobLog.CloseLog: Set JobLog = Nothing
    Exit Sub
Err_Job:
    Debug.Print "[JOB КРИТ] Сбой J3122RegToKeysVals2: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then JobLog.CloseLog: Set JobLog = Nothing
    Reset
End Sub


