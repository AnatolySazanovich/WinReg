Attribute VB_Name = "Insert_Excel_CCKVals"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegJob
' МОДУЛЬ: Insert_Excel_CCKVals
Option Explicit

Public Sub Insert_Excel_CCKVals()
    On Error Resume Next
    Reset
    On Error GoTo 0

    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\Insert_Excel_CCKVals.log"

    On Error GoTo Err_Job
    Call WinRegPgm.ExcelAnalytics.BuildExcel_CCKVals(121, 122, JobLog)

    JobLog.CloseLog
    Set JobLog = Nothing
    Exit Sub

Err_Job:
    Debug.Print "[JOB КРИТ] Сбой сценария Insert_Excel_CCKVals: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then
        On Error Resume Next
        JobLog.WriteLog "[JOB КРИТ] Сбой сценария Insert_Excel_CCKVals: " & Err.Number & " - " & Err.Description, True
        JobLog.CloseLog
        On Error GoTo 0
        Set JobLog = Nothing
    End If
    Reset
End Sub

