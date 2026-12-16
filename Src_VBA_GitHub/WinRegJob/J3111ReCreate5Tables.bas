Attribute VB_Name = "J3111ReCreate5Tables"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegJob  МОДУЛЬ: J3111ReCreate5Tables
Option Explicit

' Этап 1: Пересоздание 5 пустых книг .xlsx (PNTS, KEYS, VALS, KVALS, CCKVALS)
Public Sub J3111ReCreate5Tables()
    On Error Resume Next: Reset: On Error GoTo 0
    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "Logs\J3111ReCreate5Tables"

    ModuleWinRegIni.DWH_DBMS_TYPE = "Excel"
    On Error GoTo Err_Job
    Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_Pnts.SQLExcel", JobLog)
    Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_Keys.SQLExcel", JobLog)
    Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_Vals.SQLExcel", JobLog)
    Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_KVals.SQLExcel", JobLog)
    Call WinRegPgm.ModuleSQLExcel.SQLExcel("ReCreate_RG_CCKVals.SQLExcel", JobLog)

    JobLog.CloseLog: Set JobLog = Nothing
    Exit Sub
Err_Job:
    Debug.Print "[JOB КРИТ] Сбой J3111ReCreate5Tables: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then JobLog.CloseLog: Set JobLog = Nothing
    Reset
End Sub

