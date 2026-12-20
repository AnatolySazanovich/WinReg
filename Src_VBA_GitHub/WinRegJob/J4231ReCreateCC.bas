Attribute VB_Name = "J4231ReCreateCC"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4231ReCreateCC()
    On Error Resume Next: Reset: On Error GoTo 0
    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "Logs\J4231ReCreateCC"

    On Error GoTo Err_Job
    Call WinRegPgm.ModuleSQLAccess.SQLAccess("ReCreate_RG_CC.SQLaccess", JobLog)

    JobLog.CloseLog: Set JobLog = Nothing
    Exit Sub
Err_Job:
    Debug.Print "[JOB  –»“] —·ÓÈ J4231ReCreateCC: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then JobLog.CloseLog: Set JobLog = Nothing
    Reset
End Sub

