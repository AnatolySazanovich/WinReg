Attribute VB_Name = "ReCreate_RG_CCKVals"
' @GITHUB_EXPORT
' Õ¿ƒ—“–Œ… ¿: WinRegJob
' ÃŒƒ”À‹: ReCreate_RG_CCKVals
Option Explicit

Public Sub ReCreate_RG_CCKVals()
    On Error Resume Next
    Reset
    On Error GoTo 0

    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\ReCreate_RG_CCKVals.log"

    ModuleWinRegIni.DWH_DBMS_TYPE = "AccDB"
    ModuleWinRegIni.DWH_AccDB_CCKVals = "D:\DWH_Registry_AccDB_CCKVals"
    Call WinRegPgm.ModuleSQLAccess.SQLAccess("ReCreate_RG_CCKVals.sqlaccess", JobLog)

    Set JobLog = Nothing
    Exit Sub

Err_Job:
    Debug.Print "[JOB  –»“] —·ÓÈ ReCreate_RG_CCKVals: " & Err.Number & " - " & Err.Description
    Set JobLog = Nothing
    Reset
End Sub

