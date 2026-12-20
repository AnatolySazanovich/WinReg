Attribute VB_Name = "J4141DWHToCC"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4141DWHToCC()
    On Error Resume Next: Reset: On Error GoTo 0
    On Error GoTo Err_Job
    Call WinRegPgm.DWHAnalytics.BuildDwhToCC(1, 2, Nothing)
    Exit Sub
Err_Job:
    Debug.Print "[JOB CRIT] J4141DWHToCC failed: " & Err.Number & " - " & Err.Description
    Reset
End Sub

