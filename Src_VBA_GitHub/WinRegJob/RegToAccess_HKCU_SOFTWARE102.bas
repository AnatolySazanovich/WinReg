Attribute VB_Name = "RegToAccess_HKCU_SOFTWARE102"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegJob
' МОДУЛЬ: RegToAccess_HKCU_SOFTWARE102
Option Explicit

Public Sub RegToAccess_HKCU_SOFTWARE102()
    On Error Resume Next
    Reset
    On Error GoTo 0

    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\RegToAccess_HKCU_SOFTWARE102.log"

    ModuleWinRegIni.DWH_DBMS_TYPE = "AccDB"
    ' При необходимости пути можно переопределить прямо здесь:
    ' ModuleWinRegIni.DWH_AccDB_Keys = "C:\DWH_Registry_AccDB_Keys"
    ModuleWinRegIni.DwhBatchSize = 10000
    ModuleWinRegIni.DwhLOBBufferSize = 200000

    On Error GoTo Err_Job
    Call WinRegCore.RegToSQL( _
        ipnt:=102, _
        hKeyRoot:=WinRegAPI.HKCU, _
        startSubKey:="SOFTWARE", _
        jobLabel:="RegToAccess_HKCU_SOFTWARE102", _
        activeLogger:=JobLog _
        )
    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\RegToAccess_HKCU_SOFTWARE102.log"
    Call WinRegPgm.AccDBAnalytics.BuildAccDB_KVals(102, JobLog)

    Set JobLog = Nothing
    Exit Sub

Err_Job:
    Debug.Print "[JOB КРИТ] Сбой RegToAccess_HKCU_SOFTWARE102: " & Err.Number & " - " & Err.Description
    Set JobLog = Nothing
    Reset
End Sub


