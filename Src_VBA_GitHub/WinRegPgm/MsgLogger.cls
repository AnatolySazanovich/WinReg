VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MsgLogger"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' @GITHUB_EXPORT
Option Explicit

Private currentMask As Long
Private logFilePath As String
Private fileStream As Integer
Private isSilentMode As Boolean
' НАДСТРОЙКА: WinRegPgm
' МОДУЛЬ КЛАССА: MsgLogger

Private Sub Class_Initialize()
    ' В конструкторе инициализируем только базовые переменные в ОЗУ!
    ' НИКАКИХ ОТКРЫТИЙ ФАЙЛОВ НА ДИСКЕ ЗДЕСЬ БЫТЬ НЕ ДОЛЖНО!
    currentMask = 1 ' Устанавливаем дефолтную маску Log_DebugPrint
    logFilePath = ""
    fileStream = 0
    isSilentMode = (Environ("SILENT_MODE") = "Y")
End Sub
' НАДСТРОЙКА: WinRegPgm
' МОДУЛЬ КЛАССА: MsgLogger -> Метод Setup (Абсолютная защита I/O)
Public Sub Setup(ByVal modeMask As Long, Optional ByVal customLogPath As String = "")
    If Len(Trim$(customLogPath)) > 0 Then
        If Mid$(customLogPath, 2, 1) <> ":" And Left$(customLogPath, 1) <> "\" Then
            customLogPath = ModuleWinRegIni.GetSystemRootDir() & customLogPath
        End If
        If LCase$(Right$(customLogPath, 4)) <> ".log" Then
            customLogPath = customLogPath & ".log"
        End If
        Dim fsoLog As Object: Set fsoLog = CreateObject("Scripting.FileSystemObject")
        Dim pLogDir As String: pLogDir = fsoLog.GetParentFolderName(customLogPath)
        If Len(pLogDir) > 0 And Not fsoLog.FolderExists(pLogDir) Then fsoLog.CreateFolder pLogDir
        Set fsoLog = Nothing
    End If

    On Error Resume Next
    Reset ' Закрывает все открытые файловые дескрипторы внутри проекта WinRegPgm
    On Error GoTo 0

    currentMask = modeMask

    ' Проверяем, включен ли бит записи в файл (Log_File = 2)
    If (currentMask And 2) = 2 Then
        If customLogPath = "" Then
            logFilePath = "G:\Data_warehouse_Registry_Global\winreg_run.log"
        Else
            logFilePath = customLogPath
        End If

        ' =========================================================================
        ' СУПЕР-ЩИТ: Если дескриптор fileStream остался открыт в памяти надстройки,
        ' принудительно гасим его.
        ' =========================================================================
        On Error Resume Next
        If fileStream > 0 Then
            Close #fileStream
            fileStream = 0
        End If

        ' -------------------------------------------------------------------------
        ' КРИТИЧЕСКИ ВАЖНО: Проверяем, не заблокирован ли сам файл операционной системой.
        ' Если файл зажат зависшим процессом, мы временно перехватываем дескриптор,
        ' закрываем его и мягко освобождаем файл!
        ' -------------------------------------------------------------------------
        Dim testStream As Long
        testStream = FreeFile

        ' Пробуем открыть файл в эксклюзивном бинарном режиме.
        ' Если он уже открыт где угодно в памяти Excel — это вызовет ошибку, которую мы погасим!
        Open logFilePath For Binary Lock Read Write As #testStream
        Close #testStream
        On Error GoTo 0
        ' =========================================================================

        ' Теперь захватываем чистый системный хэндл и открываем файл на Append
        fileStream = FreeFile
        Open logFilePath For Append As #fileStream
    End If
End Sub

' Главный метод записи лога
Public Sub WriteLog(ByVal messageText As String, Optional ByVal isCriticalError As Boolean = False)
    Dim formattedMsg As String
    formattedMsg = Format(Now, "YYYY-MM-DD HH:NN:SS") & " | " & messageText

    ' 1. Вывод в окно Immediate (Log_DebugPrint = 1)
    If (currentMask And 1) = 1 Then
        Debug.Print formattedMsg
    End If

    ' 2. Вывод в текстовый .log файл (Log_File = 2)
    If (currentMask And 2) = 2 And fileStream > 0 Then
        On Error Resume Next
        Print #fileStream, formattedMsg
        If Err.Number = 52 Then
            Err.Clear
            fileStream = FreeFile
            Open logFilePath For Append As #fileStream
            Print #fileStream, formattedMsg
        End If
        On Error GoTo 0
    End If

    ' 3. Вывод в графический MsgBox (Log_MsgBox = 4) с защитой от батников
    If (currentMask And 4) = 4 Then
        If Not isSilentMode Then
            If isCriticalError Then
                MsgBox messageText, vbCritical, "WinReg Global - ОШИБКА"
            Else
                MsgBox messageText, vbInformation, "WinReg Global"
            End If
        Else
            ' Если включен тихий режим, принудительно перенаправляем в Immediate
            Debug.Print "[SILENT BYPASS MSG] " & messageText
        End If
    End If
End Sub
' Корректное закрытие файлов при уничтожении класса в ОЗУ
Private Sub Class_Terminate()
    If fileStream > 0 Then
        Close #fileStream
        fileStream = 0
    End If
End Sub
Public Sub CloseLog()
    On Error Resume Next
    Reset
    On Error GoTo 0
End Sub

