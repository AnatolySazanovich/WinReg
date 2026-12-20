Attribute VB_Name = "J4300OnToAccDB"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4300OnToAccDB( _
    Optional ByVal ipntStr As String = "1", _
    Optional ByVal titleStr As String = "Live Registry Snapshot", _
    Optional ByVal modeStr As String = "APPEND")

    On Error Resume Next: Reset: On Error GoTo 0
    On Error GoTo Err_Job

    If UCase$(Trim$(modeStr)) = "RECREATE" Then
        Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_Pnts.SQLExcel")
        Call WinRegPgm.ModuleSQLAccess.SQLAccess("ReCreate_RG_DWH.SQLaccess")
    End If

    Dim dd As Object: Set dd = CreateObject("Scripting.Dictionary")
    dd("PNTS") = "EXCEL"
    dd("DWH") = "ACCDB"

    Call WinRegPgm.WinRegDWHCore.RegToDWH(CLng(Val(ipntStr)), , dd, titleStr)
    Exit Sub
Err_Job:
    Debug.Print "[JOB CRIT] J4300OnToAccDB failed: " & Err.Number & " - " & Err.Description
    Reset
    Err.Raise vbObjectError + 801, "J4300OnToAccDB", Err.Description
End Sub

