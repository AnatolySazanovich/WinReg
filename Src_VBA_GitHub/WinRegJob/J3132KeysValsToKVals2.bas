Attribute VB_Name = "J3132KeysValsToKVals2"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegJob  МОДУЛЬ: J3132KeysValsToKVals2
Option Explicit

' Этап 3: Сборка витрины KVALS для Точки 2 (потоковый Merge Join)
Public Sub J3132KeysValsToKVals2()
    On Error Resume Next: Reset: On Error GoTo 0
    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "Logs\J3132KeysValsToKVals2"

    On Error GoTo Err_Job
    Call WinRegPgm.ExcelAnalytics.BuildExcel_KVals(2, JobLog)

    JobLog.CloseLog: Set JobLog = Nothing
    Exit Sub
Err_Job:
    Debug.Print "[JOB КРИТ] Сбой J3132KeysValsToKVals2: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then JobLog.CloseLog: Set JobLog = Nothing
    Reset
End Sub

