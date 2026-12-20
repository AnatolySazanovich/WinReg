Attribute VB_Name = "J4302CompareToExcel"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4302CompareToExcel( _
    Optional ByVal ipnt1Str As String = "1", _
    Optional ByVal ipnt2Str As String = "2")

    On Error Resume Next: Reset: On Error GoTo 0
    On Error GoTo Err_Job

    Dim dd As Object: Set dd = CreateObject("Scripting.Dictionary")
    dd("DWH") = "ACCDB"
    dd("CC") = "EXCEL"

    Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_CC.SQLExcel")
    Call WinRegPgm.DWHAnalytics.BuildDwhToCC(CLng(Val(ipnt1Str)), CLng(Val(ipnt2Str)), dd, True)
    Exit Sub
Err_Job:
    Debug.Print "[JOB CRIT] J4302CompareToExcel failed: " & Err.Number & " - " & Err.Description
    Reset
    Err.Raise vbObjectError + 803, "J4302CompareToExcel", Err.Description
End Sub

