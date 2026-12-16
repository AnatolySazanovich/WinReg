Attribute VB_Name = "ModuleWinRegIni"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegIni / WinRegPgm
' МОДУЛЬ: ModuleWinRegIni
Option Explicit

' Глобальный шаг уведомления для тяжелых конвейеров (3 миллиона строк)
Public Const OFF_LOG_STEP As Long = 500000

' 1. ГЛОБАЛЬНЫЕ ПЕРЕМЕННЫЕ И МАТРИЦА СТРОК (СЕКЦИЯ DECLARATIONS)
Public DwhConnMode As String
Public DwhBatchSize As Long
Public DwhLOBBufferSize As Long

Public DWH_DBMS_TYPE As String      ' "ORACLE" (по умолчанию) или "EXCEL"
Public DWH_EXCEL_FILE As String     ' Полный путь к итоговому .xlsx файлу

' Пути к каталогам файлов .accdb (можно переопределить в JOB перед запуском)
Public DWH_AccDB_Pnts    As String
Public DWH_AccDB_Keys    As String
Public DWH_AccDB_Vals    As String
Public DWH_AccDB_KVals   As String
Public DWH_AccDB_CCKVals As String

Public DWH_SQLAccess_ScriptsDir As String

Public DWH_Excel_Pnts As String
Public DWH_Excel_Keys As String
Public DWH_Excel_Vals As String
Public DWH_Excel_KVals As String
Public DWH_Excel_CCKVals As String

Public DWH_SQLExcel_ScriptsDir As String
' Размер окна чтения из листов Excel при Merge Join (защита от Out of Memory)
Public DWH_Excel_ReadChunkRows As Long
' Максимальное число строк на одном листе Excel до автоматического разбиения на следующий лист
Public DWH_Excel_MaxRowsPerSheet As Long

Public Const DWH_CONN_NET As String = "Provider=OraOLEDB.Oracle;Data Source=192.168.100.93/DB;User Id=RG;Password=anfvfaf1;"
' Public Const DWH_CONN_LOCALHOST As String = "Provider=OraOLEDB.Oracle;Data Source=localhost/XE;User Id=RG;Password=anfvfaf1;"
' =========================================================================
' ИСПРАВЛЕНО: Честный ультраскоростной IPC-путь напрямую в плаггабл-базу XEPDB1
' Работает через общую оперативную память (Bequeath), полностью минуя сеть!
' =========================================================================
Public Const DWH_CONN_IPC As String = "Provider=OraOLEDB.Oracle;Data Source=(DESCRIPTION=(ADDRESS=(PROTOCOL=IPC)(KEY=EXTPROC1521))(CONNECT_DATA=(SERVICE_NAME=XEPDB1)));User Id=RG;Password=anfvfaf1;"

' Public Const DWH_CONN_IPC As String = "Provider=OraOLEDB.Oracle;Data Source=XE;User Id=RG;Password=anfvfaf1;"
' ИСПРАВЛЕНО: Точный маршрут к плаггабл-базе XEPDB1 через локальную память (localhost)
Public Const DWH_CONN_LOCALHOST As String = "Provider=OraOLEDB.Oracle;Data Source=localhost/XEPDB1;User Id=RG;Password=anfvfaf1;"
Public Const MaxLvl As Long = 15

' 2. ПЕРЕНЕСЕНО СЮДА: Перечисления среды (Должны быть до первой функции!)
Public Enum LogMode
    Log_None = 0
    Log_DebugPrint = 1
    Log_File = 2
    Log_MsgBox = 4
    Log_Debug_and_File = 3
    Log_Debug_and_MsgBox = 5
    Log_All = 7
End Enum

' 3. ПЕРЕНЕСЕНО СЮДА: Базовые конфигурационные параметры среды
Public Const delimiter As String = ","
Public Const sep As String = ","
Public Const repository As String = "C:\WinReg_ver3" ' (Оставьте нужную вам строку)
' Параметры контроля шага логирования и сброса памяти
Public Const NCommit As Long = 5000
' Предохранители рекурсивных глубин и широт алгоритма
Public Const MaxCurrentLevel As Long = 15
Public Const MaxSubKeysPerNode As Long = 100
Public Const StartCheckLevel As Long = 8
' НАДСТРОЙКА: WinRegIni
' МОДУЛЬ: ModuleWinRegIni (Глобальный конфигурационный центр)

' УЛЬТИМАТИВНЫЕ НАСТРОЙКИ СВЯЗИ С ORACLE ДЛЯ ВЕРСИИ 3
' Указываем ваш живой Wi-Fi IP главного ПК-сервера!
' Public Const DWH_CONN_STRING As String = "Provider=OraOledbIC.Oracle;Data Source=192.168.100.93/DB;User Id=RG;Password=anfvfaf1;"
' Public Const DWH_CONN_STRING As String = "Provider=OraOLEDB.Oracle;Data Source=192.168.100.93/DB;User Id=RG;Password=anfvfaf1;"
' Public Const DWH_CONN_STRING As String = "Provider=OraOLEDB.Oracle;Data Source=localhost/DB;User Id=RG;Password=anfvfaf1;"
' Public Const DWH_LOG_FILE_PATH As String = "G:\Data_warehouse_Registry_Global\winreg_run.log"
Public Const DWH_LOG_FILE_PATH As String = "C:\WinReg_ver3\winreg_run.log"
Public Const DEFAULT_BATCH_SIZE As Long = 10000

' Системные переменные окружения Windows
Public Const OS_ENV_USERNAME As String = "USERNAME"
Public Const OS_ENV_COMPUTER As String = "COMPUTERNAME"
Public Const DWH_ACCDB_PREFIX As String = "DWH_Registry_AccDB_"
Public Const DWH_EXCEL_PREFIX As String = "DWH_Registry_Excel_"

' =========================================================================
' 4. ИСПОЛНЯЕМАЯ ЗОНА (ВСЕГДА В САМОМ НИЗУ МОДУЛЯ)
' Динамическое свойство-функция, отдающая нужную строку подключения
' =========================================================================
Public Property Get DWH_CONN_STRING() As String
    Select Case UCase$(Trim$(DwhConnMode))
        Case "LOCALHOST", "2": DWH_CONN_STRING = DWH_CONN_LOCALHOST
        Case "IPC", "3":       DWH_CONN_STRING = DWH_CONN_IPC
        Case Else:             DWH_CONN_STRING = DWH_CONN_NET
    End Select
End Property

' ЧИСТЫЕ ДАННЫЕ: Доступ к массиву черного списка как к обычному свойству-переменной
' НАДСТРОЙКА: WinRegIni' МОДЕРНИЗИРОВАННЫЙ ОКОНЧАТЕЛЬНЫЙ ЧЕРНЫЙ СПИСОК
Public Property Get Blacklist() As Variant
    Blacklist = Array( _
        "currentcontrolset", _
        "cryptography", _
        "pnpresources", _
        "taskcache", _
        "component based servicing", _
        "perflib" _
        )
End Property

' Функция динамического определения версии операционной системы
Public Function GetOSVersion() As String
    GetOSVersion = "Windows 11 (Build " & Environ("PROCESSOR_LEVEL") & ")"
End Function

Public Function GetSystemRootDir() As String
    Dim rootDir As String
    rootDir = ThisWorkbook.Path
    If Right$(rootDir, 1) <> "\" Then rootDir = rootDir & "\"
    GetSystemRootDir = rootDir
End Function

Public Function GetLogsDir() As String
    Dim logDir As String
    logDir = GetSystemRootDir() & "Logs\"
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(logDir) Then fso.CreateFolder logDir
    Set fso = Nothing
    GetLogsDir = logDir
End Function

Public Sub InitAccDBDefaultPaths()
    Dim sysRoot As String: sysRoot = GetSystemRootDir()
    Dim drvRoot As String: drvRoot = Left$(sysRoot, 3)

    If Len(Trim$(DWH_SQLAccess_ScriptsDir)) = 0 Then DWH_SQLAccess_ScriptsDir = sysRoot & "SQLaccess\"
    If Len(Trim$(DWH_AccDB_Pnts)) = 0 Then DWH_AccDB_Pnts = drvRoot & DWH_ACCDB_PREFIX & "Pnts"
    If Len(Trim$(DWH_AccDB_Keys)) = 0 Then DWH_AccDB_Keys = drvRoot & DWH_ACCDB_PREFIX & "Keys"
    If Len(Trim$(DWH_AccDB_Vals)) = 0 Then DWH_AccDB_Vals = drvRoot & DWH_ACCDB_PREFIX & "Vals"
    If Len(Trim$(DWH_AccDB_KVals)) = 0 Then DWH_AccDB_KVals = drvRoot & DWH_ACCDB_PREFIX & "KVals"
    If Len(Trim$(DWH_AccDB_CCKVals)) = 0 Then DWH_AccDB_CCKVals = drvRoot & DWH_ACCDB_PREFIX & "CCKVals"
End Sub

Public Sub InitExcelDefaultPaths()
    Dim sysRoot As String: sysRoot = GetSystemRootDir()
    Dim drvRoot As String: drvRoot = Left$(sysRoot, 3)

    If Len(Trim$(DWH_SQLExcel_ScriptsDir)) = 0 Then DWH_SQLExcel_ScriptsDir = sysRoot & "SQLExcel\"
    If Len(Trim$(DWH_Excel_Pnts)) = 0 Then DWH_Excel_Pnts = drvRoot & DWH_EXCEL_PREFIX & "Pnts"
    If Len(Trim$(DWH_Excel_Keys)) = 0 Then DWH_Excel_Keys = drvRoot & DWH_EXCEL_PREFIX & "Keys"
    If Len(Trim$(DWH_Excel_Vals)) = 0 Then DWH_Excel_Vals = drvRoot & DWH_EXCEL_PREFIX & "Vals"
    If Len(Trim$(DWH_Excel_KVals)) = 0 Then DWH_Excel_KVals = drvRoot & DWH_EXCEL_PREFIX & "KVals"
    If Len(Trim$(DWH_Excel_CCKVals)) = 0 Then DWH_Excel_CCKVals = drvRoot & DWH_EXCEL_PREFIX & "CCKVals"

    If DWH_Excel_ReadChunkRows <= 0 Then DWH_Excel_ReadChunkRows = 50000
    If DWH_Excel_MaxRowsPerSheet <= 0 Then DWH_Excel_MaxRowsPerSheet = 500000
End Sub


