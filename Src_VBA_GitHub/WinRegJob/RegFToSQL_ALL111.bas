Attribute VB_Name = "RegFToSQL_ALL111"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegJob
' МОДУЛЬ: RegFToSQL_ALL111
Option Explicit

Public Sub RegFToSQL_ALL111()
    On Error Resume Next
    Reset
    On Error GoTo 0

    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()

    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\RegFToSQL_ALL111.log"

    ' Явно задаем параметры в надстройке WinRegPgm
    WinRegIni.ModuleWinRegIni.DwhConnMode = "IPC"
    WinRegIni.ModuleWinRegIni.DwhBatchSize = 10000
    WinRegIni.ModuleWinRegIni.DwhLOBBufferSize = 200000

    Dim regFile As String
    regFile = "G:\WinRegs\Reg_by_regedit\N1401_full_regedit.reg"

    If Dir(regFile) = "" Then
        JobLog.WriteLog "[JOB КРИТ] Файл выгрузки реестра не найден: " & regFile, True
        Set JobLog = Nothing
        Exit Sub
    End If

    On Error GoTo Err_Job

    Call WinRegPgm.WinRegCore.RegFtoSQL( _
        ipnt:=111, _
        jobLabel:="RegFToSQL_ALL111", _
        filePath:=regFile, _
        activeLogger:=JobLog _
        )

    Set JobLog = Nothing
    Exit Sub

Err_Job:
    If Not JobLog Is Nothing Then
        JobLog.WriteLog "[JOB КРИТ] Сбой сценария RegFToSQL_ALL111: " & Err.Description, True
        On Error Resume Next
        JobLog.WriteLog "[УЛИКА СБОЯ] Последний успешный Ключ: [" & WinRegPgm.RegFtoSQL.CurrentKeyBuffer & "]", True
        JobLog.WriteLog "[УЛИКА СБОЯ] Проблемный Параметр:  =" & WinRegPgm.RegFtoSQL.ParamNameBuffer, True
        On Error GoTo 0
        Set JobLog = Nothing
    End If
    Reset
End Sub


