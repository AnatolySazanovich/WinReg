Attribute VB_Name = "J4222FullRegToAccDB2"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4222FullRegToAccDB2()
    On Error Resume Next: Reset: On Error GoTo 0
    On Error GoTo Err_Job

    Dim dd As Object
    Set dd = CreateObject("Scripting.Dictionary")
    dd("PNTS") = "EXCEL"
    dd("DWH") = "ACCDB"

    Call WinRegPgm.WinRegDWHCore.RegToDWH(2, , dd, "DWH Snapshot 2 (ACCDB for DWH)")
    Exit Sub
Err_Job:
    Debug.Print "[JOB CRIT] J4222FullRegToAccDB2 failed: " & Err.Number & " - " & Err.Description
    Reset
End Sub
