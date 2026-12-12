Attribute VB_Name = "RegToSQL_ALL112"
' @GITHUB_EXPORT

Option Explicit

Public Sub RegToSQL_ALL112()

    On Error Resume Next
    Reset
    On Error GoTo 0
    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()

    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\RegToSQL_ALL112.log"
    ModuleWinRegIni.DwhConnMode = "IPC"
    ModuleWinRegIni.DwhBatchSize = 10000
    ModuleWinRegIni.DwhLOBBufferSize = 200000
    On Error GoTo Err_Job

    Call WinRegCore.RegToSQL( _
        ipnt:=112, _
        jobLabel:="RegToSQL_ALL112", _
        activeLogger:=JobLog _
        )

    Set JobLog = Nothing
    Exit Sub

Err_Job:
    If Not JobLog Is Nothing Then
        JobLog.WriteLog "[JOB КРИТ] Сбой сценария RegToSQL_ALL112: " & Err.Description, True

        Set JobLog = Nothing
    End If
    Reset
End Sub

