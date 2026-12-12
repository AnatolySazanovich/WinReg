Attribute VB_Name = "J3112ReCreateKVals"
' @GITHUB_EXPORT

Option Explicit

Public Sub J3112ReCreateKVals()
    On Error Resume Next: Reset: On Error GoTo 0
    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "Logs\J3112ReCreateKVals"

    ModuleWinRegIni.DWH_DBMS_TYPE = "Excel"
    On Error GoTo Err_Job
    Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_KVals.SQLExcel", JobLog)

    JobLog.CloseLog: Set JobLog = Nothing
    Exit Sub
Err_Job:
    Debug.Print "[JOB  –»“] —·ÓÈ J3112ReCreateKVals: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then JobLog.CloseLog: Set JobLog = Nothing
    Reset
End Sub

