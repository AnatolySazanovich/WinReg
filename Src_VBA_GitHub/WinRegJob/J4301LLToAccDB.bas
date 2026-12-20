Attribute VB_Name = "J4301LLToAccDB"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4301LLToAccDB( _
    Optional ByVal ipntStr As String = "1", _
    Optional ByVal hivePath As String = "", _
    Optional ByVal mountRoot As String = "HKLM\SYSTEM", _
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

    Call WinRegPgm.LLCore.LLtoDWH(CLng(Val(ipntStr)), hivePath, mountRoot, dd, "LL Hive: " & hivePath)
    Exit Sub
Err_Job:
    Debug.Print "[JOB CRIT] J4301LLToAccDB failed: " & Err.Number & " - " & Err.Description
    Reset
    Err.Raise vbObjectError + 802, "J4301LLToAccDB", Err.Description
End Sub

