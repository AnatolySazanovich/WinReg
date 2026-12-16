Attribute VB_Name = "RegToSQL_Excel_PERFLIB122"
' @GITHUB_EXPORT
' Õ¿ƒ—“–Œ… ¿: WinRegJob
' ÃŒƒ”À‹: RegToSQL_Excel_PERFLIB122
Option Explicit

Public Sub RegToSQL_Excel_PERFLIB122()
    On Error Resume Next: Reset: On Error GoTo 0
    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\RegToSQL_Excel_PERFLIB122.log"

    ModuleWinRegIni.DWH_DBMS_TYPE = "EXCEL"
    On Error GoTo Err_Job

    Call WinRegCore.RegToSQL( _
        ipnt:=122, _
        hKeyRoot:=WinRegAPI.HKLM, _
        startSubKey:="SOFTWARE\Wow6432Node\Microsoft\Windows NT\CurrentVersion\Perflib", _
        jobLabel:="RegToSQL_Excel_PERFLIB122", _
        activeLogger:=JobLog _
        )

    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\RegToSQL_Excel_PERFLIB122.log"
    Call WinRegPgm.ExcelAnalytics.BuildExcel_KVals(122, JobLog)

    JobLog.CloseLog: Set JobLog = Nothing
    Exit Sub
Err_Job:
    Debug.Print "[JOB  –»“] —·ÓÈ RegToSQL_Excel_PERFLIB122: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then JobLog.CloseLog: Set JobLog = Nothing
    Reset
End Sub


