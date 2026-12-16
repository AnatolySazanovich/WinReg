Attribute VB_Name = "ReCreate_ALL_Excel"
' @GITHUB_EXPORT
' Õ¿ƒ—“–Œ… ¿: WinRegJob
' ÃŒƒ”À‹: ReCreate_ALL_Excel
Option Explicit

Public Sub ReCreate_ALL_Excel()
    On Error Resume Next
    Reset
    On Error GoTo 0

    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\ReCreate_ALL_Excel.log"

    ModuleWinRegIni.DWH_DBMS_TYPE = "Excel"

    On Error GoTo Err_Job
    Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_Pnts.SQLExcel", JobLog)
    Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_Keys.SQLExcel", JobLog)
    Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_Vals.SQLExcel", JobLog)
    Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_KVals.SQLExcel", JobLog)
    Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_CCKVals.SQLExcel", JobLog)

    JobLog.CloseLog
    Set JobLog = Nothing
    Exit Sub

Err_Job:
    Debug.Print "[JOB  –»“] —·ÓÈ ReCreate_ALL_Excel: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then
        On Error Resume Next
        JobLog.CloseLog
        On Error GoTo 0
        Set JobLog = Nothing
    End If
    Reset
End Sub

