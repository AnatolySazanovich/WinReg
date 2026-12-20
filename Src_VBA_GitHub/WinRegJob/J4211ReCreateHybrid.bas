Attribute VB_Name = "J4211ReCreateHybrid"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4211ReCreateHybrid()
    On Error Resume Next: Reset: On Error GoTo 0
    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "Logs\J4211ReCreateHybrid"

    On Error GoTo Err_Job
    Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_Pnts.SQLExcel", JobLog)
    Call WinRegPgm.ModuleSQLAccess.SQLAccess("ReCreate_RG_DWH.SQLAccess", JobLog)
    Call WinRegPgm.ModuleSQLAccess.SQLAccess("ReCreate_RG_CC.SQLAccess", JobLog)

    JobLog.CloseLog: Set JobLog = Nothing
    Exit Sub
Err_Job:
    Debug.Print "[JOB  –»“] —·ÓÈ J4211ReCreateHybrid: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then JobLog.CloseLog: Set JobLog = Nothing
    Reset
End Sub

