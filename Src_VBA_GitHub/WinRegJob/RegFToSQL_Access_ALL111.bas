Attribute VB_Name = "RegFToSQL_Access_ALL111"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegJob
' МОДУЛЬ: RegFToSQL_Access_ALL111
Option Explicit

Public Sub RegFToSQL_Access_ALL111()
    On Error Resume Next
    Reset
    On Error GoTo 0

    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()
    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\RegFToSQL_Access_ALL111.log"

    ModuleWinRegIni.DWH_DBMS_TYPE = "AccDB"
    ModuleWinRegIni.DwhBatchSize = 10000
    ModuleWinRegIni.DwhLOBBufferSize = 200000

    ' Укажите путь к полному .reg-файлу экспорта реестра
    Dim regFile As String
    regFile = "G:\WinRegs\Reg_by_regedit\N1401_full_regedit.reg"

    On Error GoTo Err_Job

    ' 1. Парсинг полного .reg-файла в таблицы PNTS, KEYS, VALS (IPNT = 111, без удаления IPNT = 112)
    Call WinRegCore.RegFtoSQL( _
        filePath:=regFile, _
        ipnt:=111, _
        hKeyRoot:=0, _
        startSubKey:="", _
        jobLabel:="RegFToSQL_Access_ALL111", _
        activeLogger:=JobLog _
        )

    ' 2. Переоткрываем лог и дописываем витрину KVals для IPNT = 111
    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\RegFToSQL_Access_ALL111.log"
    Call WinRegPgm.AccDBAnalytics.BuildAccDB_KVals(111, JobLog)

    If Not JobLog Is Nothing Then JobLog.CloseLog
    Set JobLog = Nothing
    Exit Sub

Err_Job:
    Debug.Print "[JOB КРИТ] Сбой RegFToSQL_Access_ALL111: " & Err.Number & " - " & Err.Description
    If Not JobLog Is Nothing Then JobLog.CloseLog
    Set JobLog = Nothing
    Reset
End Sub


