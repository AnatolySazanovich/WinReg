Attribute VB_Name = "J3131KeysValsToKVals1"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegJob  МОДУЛЬ: J3131KeysValsToKVals1
Option Explicit

' Этап 3: Сборка витрины KVALS для Точки 1 (потоковый Merge Join)
Public Sub J3131KeysValsToKVals1()
    On Error Resume Next: Reset: On Error GoTo 0
    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "Logs\J3131KeysValsToKVals1"

    On Error GoTo Err_Job
    Call WinRegPgm.ExcelAnalytics.BuildExcel_KVals(1, JobLog)

    JobLog.CloseLog: Set JobLog = Nothing
    Exit Sub
Err_Job:
    Debug.Print "[JOB КРИТ] Сбой J3131KeysValsToKVals1: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then JobLog.CloseLog: Set JobLog = Nothing
    Reset
End Sub

