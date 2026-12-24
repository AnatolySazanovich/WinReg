Attribute VB_Name = "J4304VerifyIntegrity"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4304VerifyIntegrity( _
    Optional ByVal ipntStr As String = "1", _
    Optional ByVal writeCrctStr As String = "0")

    On Error Resume Next: Reset: On Error GoTo 0
    On Error GoTo Err_Job

    Dim targetIpnt As Long: targetIpnt = CLng(Val(ipntStr))
    Dim writeInitial As Boolean
    writeInitial = (Trim$(writeCrctStr) = "1" _
        Or UCase$(Trim$(writeCrctStr)) = "TRUE")

    Dim auditDetails As String, auditStatus As String
    auditStatus = WinRegPgm.DWHIntegrityAudit.VerifyDwhPoint( _
        targetIpnt, writeInitial, auditDetails)

    If auditStatus <> "OK" Then
        Err.Raise vbObjectError + 790, "J4304VerifyIntegrity", _
            "[WRG-AUD-001] IPNT=" & CStr(targetIpnt) _
            & " -> " & auditStatus & ": " & auditDetails
    End If
    Exit Sub

Err_Job:
    Debug.Print "[JOB CRIT] J4304VerifyIntegrity failed: " _
        & Err.Number & " - " & Err.Description
    Reset
    Err.Raise vbObjectError + 805, "J4304VerifyIntegrity", Err.Description
End Sub
