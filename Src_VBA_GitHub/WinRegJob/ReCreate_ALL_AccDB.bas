Attribute VB_Name = "ReCreate_ALL_AccDB"
' @GITHUB_EXPORT
' Õ¿ƒ—“–Œ… ¿: WinRegJob
' ÃŒƒ”À‹: ReCreate_ALL_AccDB
Option Explicit

Public Sub ReCreate_ALL_AccDB()
    On Error Resume Next
    Reset
    On Error GoTo 0

    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\ReCreate_ALL_AccDB.log"

    ModuleWinRegIni.DWH_DBMS_TYPE = "AccDB"

    On Error GoTo Err_Job
    Call WinRegPgm.ModuleSQLAccess.SQLAccess("ReCreate_RG_Pnts.sqlaccess", JobLog)
    Call WinRegPgm.ModuleSQLAccess.SQLAccess("ReCreate_RG_Keys.sqlaccess", JobLog)
    Call WinRegPgm.ModuleSQLAccess.SQLAccess("ReCreate_RG_Vals.sqlaccess", JobLog)
    Call WinRegPgm.ModuleSQLAccess.SQLAccess("ReCreate_RG_KVals.sqlaccess", JobLog)
    Call WinRegPgm.ModuleSQLAccess.SQLAccess("ReCreate_RG_CCKVals.sqlaccess", JobLog)

    Set JobLog = Nothing
    Exit Sub

Err_Job:
    Debug.Print "[JOB  –»“] —·ÓÈ ReCreate_ALL_AccDB: " & Err.Number & " - " & Err.Description
    Set JobLog = Nothing
    Reset
End Sub

