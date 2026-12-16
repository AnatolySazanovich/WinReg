Attribute VB_Name = "J3141KValsToCCKVals"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegJob  МОДУЛЬ: J3141KValsToCCKVals
Option Explicit

' Этап 4: Трёхмерное сравнение Точки 1 и Точки 2 в KVALS с сохранением результата в CCKVALS
Public Sub J3141KValsToCCKVals()
    On Error Resume Next: Reset: On Error GoTo 0
    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "Logs\J3141KValsToCCKVals"

    On Error GoTo Err_Job
    Call WinRegPgm.ExcelAnalytics.BuildExcel_CCKVals(1, 2, JobLog)

    JobLog.CloseLog: Set JobLog = Nothing
    Exit Sub
Err_Job:
    Debug.Print "[JOB КРИТ] Сбой J3141KValsToCCKVals: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then JobLog.CloseLog: Set JobLog = Nothing
    Reset
End Sub

