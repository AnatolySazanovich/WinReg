Attribute VB_Name = "J4302CompareDWH"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4302CompareDWH( _
    Optional ByVal ipnt1Str As String = "1", _
    Optional ByVal ipnt2Str As String = "2", _
    Optional ByVal dwhDbms As String = "ACCDB", _
    Optional ByVal branchFilter As String = "")

    On Error Resume Next: Reset: On Error GoTo 0
    On Error GoTo Err_Job

    Dim dd As Object: Set dd = CreateObject("Scripting.Dictionary")
    dd("DWH") = UCase$(Trim$(dwhDbms))
    dd("CC") = "EXCEL"

    Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_CC.SQLExcel")
    Call WinRegPgm.DWHAnalytics.BuildDwhToCC(CLng(Val(ipnt1Str)), CLng(Val(ipnt2Str)), dd, True, branchFilter)
    Exit Sub
Err_Job:
    Debug.Print "[JOB CRIT] J4302CompareDWH failed: " & Err.Number & " - " & Err.Description
    Reset
End Sub

