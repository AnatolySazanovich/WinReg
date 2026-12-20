Attribute VB_Name = "J4311LLTest"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4311LLTest()
    On Error Resume Next: Reset: On Error GoTo 0
    On Error GoTo Err_Job

    Dim dd As Object: Set dd = CreateObject("Scripting.Dictionary")
    dd("PNTS") = "EXCEL"
    dd("DWH") = "ACCDB"

    Dim hivePath As String
    hivePath = "E:\hkcu_dump.hiv"

    Call WinRegPgm.LLCore.LLtoDWH(3, hivePath, "HKCU", dd, "LL Offline Scan of NTUSER.DAT")
    Exit Sub
Err_Job:
    Debug.Print "[JOB CRIT] J4311LLTest failed: " & Err.Number & " - " & Err.Description
    Reset
End Sub

