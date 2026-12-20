Attribute VB_Name = "J4321CompareLiveVsLL"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4321CompareLiveVsLL()
    On Error Resume Next: Reset: On Error GoTo 0
    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "Logs\J4321CompareLiveVsLL"

    On Error GoTo Err_Job

    Dim dd As Object
    Set dd = CreateObject("Scripting.Dictionary")
    dd("DWH") = "ACCDB"
    dd("CC") = "EXCEL"

    Call WinRegPgm.DWHAnalytics.BuildDwhToCC(2, 3, dd, True, "HKCU")

    JobLog.CloseLog: Set JobLog = Nothing
    Exit Sub
Err_Job:
    Debug.Print "[JOB CRIT] J4321CompareLiveVsLL failed: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then JobLog.CloseLog: Set JobLog = Nothing
    Reset
End Sub
