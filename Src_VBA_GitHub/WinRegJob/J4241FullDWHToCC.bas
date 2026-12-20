Attribute VB_Name = "J4241FullDWHToCC"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4241FullDWHToCC()
    On Error Resume Next: Reset: On Error GoTo 0
    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "Logs\J4241FullDWHToCC"

    On Error GoTo Err_Job

    Dim dd As Object
    Set dd = CreateObject("Scripting.Dictionary")
    dd("PNTS") = "EXCEL"
    dd("DWH") = "ACCDB"
    dd("CC") = "ACCDB"

    Call WinRegPgm.DWHAnalytics.BuildDwhToCC(1, 2, dd)

    JobLog.CloseLog: Set JobLog = Nothing
    Exit Sub
Err_Job:
    Debug.Print "[JOB CRIT] J4241FullDWHToCC failed: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then JobLog.CloseLog: Set JobLog = Nothing
    Reset
End Sub

