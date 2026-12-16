Attribute VB_Name = "J3121RegToKeysVals1"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegJob  МОДУЛЬ: J3121RegToKeysVals1
Option Explicit

' Этап 2: HKCU\Software;HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Run снимок текущего реестра Windows в точку 1 (IPNT = 1)
Public Sub J3121RegToKeysVals1()
    On Error Resume Next: Reset: On Error GoTo 0
    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "Logs\J3121RegToKeysVals1"

    ModuleWinRegIni.DWH_DBMS_TYPE = "EXCEL"
    On Error GoTo Err_Job

    Call WinRegCore.RegToSQL( _
        ipnt:=1, _
        branchList:="HKCU\Software;HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Run", _
        jobLabel:="J3121RegToKeysVals1", _
        activeLogger:=JobLog _
        )

    JobLog.CloseLog: Set JobLog = Nothing
    Exit Sub
Err_Job:
    Debug.Print "[JOB КРИТ] Сбой J3121RegToKeysVals1: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then JobLog.CloseLog: Set JobLog = Nothing
    Reset
End Sub


