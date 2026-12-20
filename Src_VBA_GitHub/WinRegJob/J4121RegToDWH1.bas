Attribute VB_Name = "J4121RegToDWH1"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4121RegToDWH1()
    On Error Resume Next: Reset: On Error GoTo 0
    On Error GoTo Err_Job
    Dim branches As Variant
    branches = Array("HKCU\Software\Microsoft\Office\16.0\Excel")
    Call WinRegPgm.WinRegDWHCore.RegToDWH(1, branches, Nothing, "DWH Snapshot 1 (Excel Branch)")
    Exit Sub
Err_Job:
    Debug.Print "[JOB CRIT] J4121RegToDWH1 failed: " & Err.Number & " - " & Err.Description
    Reset
End Sub

