Attribute VB_Name = "RegToSQL_Access_ALL112"
' @GITHUB_EXPORT

Option Explicit

Public Sub RegToSQL_Access_ALL112()
    On Error Resume Next
    Reset
    On Error GoTo 0

    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\RegToSQL_Access_ALL112.log"

    ModuleWinRegIni.DWH_DBMS_TYPE = "AccDB"
    ModuleWinRegIni.DwhBatchSize = 10000
    ModuleWinRegIni.DwhLOBBufferSize = 200000

    On Error GoTo Err_Job

    Call WinRegCore.RegToSQL( _
        ipnt:=112, _
        hKeyRoot:=0, _
        startSubKey:="", _
        jobLabel:="RegToSQL_Access_ALL112", _
        activeLogger:=JobLog _
        )

    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\RegToSQL_Access_ALL112.log"
    Call WinRegPgm.AccDBAnalytics.BuildAccDB_KVals(112, JobLog)

    Set JobLog = Nothing
    Exit Sub

Err_Job:
    Debug.Print "[JOB  –»“] —·ÓÈ RegToSQL_Access_ALL112: " & Err.Number & " - " & Err.Description
    Set JobLog = Nothing
    Reset
End Sub

