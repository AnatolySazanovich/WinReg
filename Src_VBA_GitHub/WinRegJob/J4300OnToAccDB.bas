Attribute VB_Name = "J4300OnToAccDB"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4300OnToAccDB( _
    Optional ByVal ipntStr As String = "1", _
    Optional ByVal titleStr As String = "Live Registry Snapshot", _
    Optional ByVal branchListStr As String = "")

    On Error Resume Next: Reset: On Error GoTo 0
    On Error GoTo Err_Job

    Dim dd As Object: Set dd = CreateObject("Scripting.Dictionary")
    dd("PNTS") = "EXCEL"
    dd("DWH") = "ACCDB"

    Call WinRegPgm.WinRegDWHCore.RegToDWH(CLng(Val(ipntStr)), branchListStr, dd, titleStr)
    Call J4304VerifyIntegrity.J4304VerifyIntegrity(ipntStr, "1")
    Exit Sub

Err_Job:
    Debug.Print "[JOB CRIT] J4300OnToAccDB failed: " & Err.Number & " - " & Err.Description
    Reset
    Err.Raise vbObjectError + 801, "J4300OnToAccDB", Err.Description
End Sub

