Attribute VB_Name = "RegFToSQL_Excel_PERFLIB121"
' @GITHUB_EXPORT

Option Explicit

Public Sub RegFToSQL_Excel_PERFLIB121()
    On Error Resume Next
    Reset
    On Error GoTo 0

    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\RegFToSQL_Excel_PERFLIB121.log"

    ModuleWinRegIni.DWH_DBMS_TYPE = "Excel"
    ModuleWinRegIni.DwhBatchSize = 10000
    ModuleWinRegIni.DwhLOBBufferSize = 200000

    Dim regFile As String
    regFile = "G:\WinRegs\Reg_by_regedit\Perflib.reg"

    On Error GoTo Err_Job

    Call WinRegCore.RegFtoSQL( _
        filePath:=regFile, _
        ipnt:=121, _
        hKeyRoot:=0, _
        startSubKey:="", _
        jobLabel:="RegFToSQL_Excel_PERFLIB121", _
        activeLogger:=JobLog _
        )

    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\RegFToSQL_Excel_PERFLIB121.log"
    Call WinRegPgm.ExcelAnalytics.BuildExcel_KVals(121, JobLog)

    If Not JobLog Is Nothing Then JobLog.CloseLog
    Set JobLog = Nothing
    Exit Sub

Err_Job:
    Debug.Print "[JOB  –»“] —·ÓÈ RegFToSQL_Excel_PERFLIB121: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then JobLog.CloseLog
    Set JobLog = Nothing
    Reset
End Sub

