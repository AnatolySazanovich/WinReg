Attribute VB_Name = "RegToSQL_ALL112"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegJob
' МОДУЛЬ: RegToSQL_ALL112
Option Explicit

Public Sub RegToSQL_ALL112()
    ' ЖЕЛЕЗНЫЙ ПРЕДОХРАНИТЕЛЬ: Сбрасываем любые зависшие в памяти дескрипторы файлов перед стартом!
    On Error Resume Next
    Reset
    On Error GoTo 0
    Dim JobLog As MsgLogger
    Set JobLog = WinRegPgm.ModuleWinRegPgm.CreateMsgLogger()

    ' Безопасно настраиваем логгер один раз на самом верху конвейера
    JobLog.Setup Log_Debug_and_File, "E:\ASPy\WinReg_ver3\RegToSQL_ALL112.log"
    ModuleWinRegIni.DwhConnMode = "IPC" ' Достаточно изменить на "NET" или "IPC"
    ModuleWinRegIni.DwhBatchSize = 10000 '
    ModuleWinRegIni.DwhLOBBufferSize = 200000 '
    On Error GoTo Err_Job

    ' Вызываем ядро Версии 3, передавая контекст И НАШ ЛОГГЕР
    Call WinRegCore.RegToSQL( _
        ipnt:=112, _
        jobLabel:="RegToSQL_ALL112", _
        activeLogger:=JobLog _
        )
    ' Чистый штатный выход из JOB-а
    Set JobLog = Nothing
    Exit Sub

Err_Job:
    If Not JobLog Is Nothing Then
        JobLog.WriteLog "[JOB КРИТ] Сбой сценария RegToSQL_ALL112: " & Err.Description, True
        ' ВЫВОД КРИТИЧЕСКИХ УЛИК СБОЯ В ЛОГ:
        ' JobLog.WriteLog "[УЛИКА СБОЯ] Последний успешный Ключ: [" & WinRegPgm.RegToSQL.CurrentKeyBuffer & "]", True
        ' JobLog.WriteLog "[УЛИКА СБОЯ] Проблемный Параметр:  =" & WinRegPgm.RegToSQL.ParamNameBuffer, True

        ' ПРИНУДИТЕЛЬНОЕ ОСВОБОЖДЕНИЕ ФАЙЛА ПРИ АВАРИИ
        Set JobLog = Nothing
    End If
    Reset
End Sub


