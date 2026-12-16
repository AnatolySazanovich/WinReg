Attribute VB_Name = "ModuleWinLockIni"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinLockIni
' МОДУЛЬ: ModuleWinLockIni
' НАЗНАЧЕНИЕ: Локальный реестр настроек и кодов диагностики блокировок WinLock
Option Explicit

Public Const WINLOCK_VERSION As String = "1.0.0"

' Флаг вывода рекомендации по принудительному завершению процесса (taskkill /F /PID ...)
Public ShowKillHint As Boolean

' Коды сообщений семейства WinLock [WLK-xxx-nnn]
Public Const MSG_LOCK_FILE_HELD As String = "[WLK-RM-001]"
Public Const MSG_LOCK_REG_DENIED As String = "[WLK-REG-005]"
Public Const MSG_LOCK_REG_SHARING As String = "[WLK-REG-032]"
Public Const MSG_LOCK_REG_DELETED As String = "[WLK-REG-018]"
Public Const MSG_LOCK_REG_OTHER As String = "[WLK-REG-099]"

' Глобальные параметры среды выгрузки
Public Const delimiter As String = ","
Public Const sep As String = delimiter ' разделить реквизитов в CSV-файле
Public Const repository As String = "G:\box"
' БАЗОВЫЙ ПОСТОЯННЫЙ ПРЕФИКС: Из него Pgm будет собирать уникальные имена файлов
Public Const LockReportPrefix As String = "Win_Locks"
' Значение типа объекта по умолчанию (если вдруг в Pgm передана пустая строка)
Public Property Get DefaultObjectTypeName() As String
    DefaultObjectTypeName = "Key"
End Property
' НАДСТРОЙКА: WinLockIni' МОДУЛЬ: ModuleWinLockIni (ДОПОЛНЕНИЕ ДЛЯ ФАЙЛОВЫХ ИСКЛЮЧЕНИЙ)
' ЧИСТЫЕ ДАННЫЕ: Исключаем символические логи реестра из файлового отчета
' ИСПРАВЛЕНО: Убираем фразу "скрытый системный узел" из запретов,
' чтобы видеть блокировки процессов уровня пользователя (Excel, Chrome)!
Public Property Get FileBlacklist() As Variant
    FileBlacklist = Array("registry")
End Property
Public Sub InitWinLockDefaults()
    ShowKillHint = True
End Sub

