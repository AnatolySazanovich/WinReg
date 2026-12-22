Attribute VB_Name = "J4299InitStorage"
' @GITHUB_EXPORT
Option Explicit

Public Sub J4299InitStorage()
    On Error Resume Next: Reset: On Error GoTo 0
    On Error GoTo Err_Job

    Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_Pnts.SQLExcel")
    Call WinRegPgm.ModuleSQLAccess.SQLAccess("ReCreate_RG_DWH.SQLaccess")
    Exit Sub
Err_Job:
    Debug.Print "[JOB CRIT] J4299InitStorage failed: " & Err.Number
    Reset
    Err.Raise vbObjectError + 800, "J4299InitStorage", Err.Description
End Sub

