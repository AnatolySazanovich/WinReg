Attribute VB_Name = "J4122RegToDWH2"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4122RegToDWH2()
    On Error Resume Next: Reset: On Error GoTo 0
    On Error GoTo Err_Job
    Dim branches As Variant
    branches = Array("HKCU\Software\Microsoft\Office\16.0\Excel")
    Call WinRegPgm.WinRegDWHCore.RegToDWH(2, branches, Nothing, "DWH Snapshot 2 (Excel Branch)")
    Exit Sub
Err_Job:
    Debug.Print "[JOB CRIT] J4122RegToDWH2 failed: " & Err.Number & " - " & Err.Description
    Reset
End Sub

