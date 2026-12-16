Attribute VB_Name = "RegToExcel_HKCU_SOFTWARE102"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegJob
' МОДУЛЬ: RegToExcel_HKCU_SOFTWARE102
Option Explicit

Public Sub RegToExcel_HKCU_SOFTWARE102()
    On Error Resume Next
    Reset
    On Error GoTo 0

    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\RegToExcel_HKCU_SOFTWARE102.log"

    ModuleWinRegIni.DWH_DBMS_TYPE = "EXCEL"
    ModuleWinRegIni.DWH_Excel_Pnts = "D:\DWH_Registry_Excel_Pnts"
    ModuleWinRegIni.DWH_Excel_Keys = "D:\DWH_Registry_Excel_Keys"
    ModuleWinRegIni.DWH_Excel_Vals = "D:\DWH_Registry_Excel_Vals"

    ModuleWinRegIni.DwhBatchSize = 10000
    ModuleWinRegIni.DwhLOBBufferSize = 200000
    On Error GoTo Err_Job

    Call WinRegCore.RegToSQL( _
        ipnt:=102, _
        hKeyRoot:=WinRegAPI.HKCU, _
        startSubKey:="SOFTWARE", _
        jobLabel:="RegToExcel_HKCU_SOFTWARE102", _
        activeLogger:=JobLog _
        )

    JobLog.CloseLog
    Set JobLog = Nothing
    Exit Sub

Err_Job:
    Debug.Print "[JOB КРИТ] Сбой сценария RegToExcel_HKCU_SOFTWARE102: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then
        On Error Resume Next
        JobLog.WriteLog "[JOB КРИТ] Сбой сценария RegToExcel_HKCU_SOFTWARE102: " & Err.Number & " - " & Err.Description, True
        JobLog.CloseLog
        On Error GoTo 0
        Set JobLog = Nothing
    End If
    Reset
End Sub


