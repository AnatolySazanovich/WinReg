Attribute VB_Name = "J4302FullCCToAccDB"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4302FullCCToAccDB( _
    Optional ByVal ipnt1Str As String = "1", _
    Optional ByVal ipnt2Str As String = "2")

    On Error Resume Next: Reset: On Error GoTo 0
    On Error GoTo Err_Job

    Call J4304VerifyIntegrity.J4304VerifyIntegrity(ipnt1Str, "0")
    Call J4304VerifyIntegrity.J4304VerifyIntegrity(ipnt2Str, "0")

    Dim dd As Object: Set dd = CreateObject("Scripting.Dictionary")
    dd("PNTS") = "EXCEL"
    dd("DWH") = "ACCDB"
    dd("CC") = "ACCDB"

    Call WinRegPgm.ModuleSQLAccess.SQLAccess("ReCreate_RG_CC.SQLaccess")
    Call WinRegPgm.DWHAnalytics.BuildDwhToCC( _
        CLng(Val(ipnt1Str)), CLng(Val(ipnt2Str)), dd, False)
    Exit Sub

Err_Job:
    Debug.Print "[JOB CRIT] J4302FullCCToAccDB failed: " _
        & Err.Number & " - " & Err.Description
    Reset
    Err.Raise vbObjectError + 803, "J4302FullCCToAccDB", Err.Description
End Sub

