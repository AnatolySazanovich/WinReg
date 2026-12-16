Attribute VB_Name = "ModuleWinLockPgm"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinLockPgm
' МОДУЛЬ: ModuleWinLockPgm
' НАЗНАЧЕНИЕ: Высокоуровневая диагностика блокировок файлов и веток реестра
Option Explicit

Public Function GetFileLockInfo(ByVal targetFilePath As String) As String
    WinLockIni.InitWinLockDefaults

    Dim hSession As Long
    Dim sessionKey(0 To 63) As Integer
    If WinLockAPI.RmStartSession(hSession, 0, VarPtr(sessionKey(0))) <> 0 Then
        GetFileLockInfo = "Не удалось запустить сессию Restart Manager."
        Exit Function
    End If

    Dim filePtrs(0 To 0) As LongPtr
    filePtrs(0) = StrPtr(targetFilePath)

    If WinLockAPI.RmRegisterResources(hSession, 1, filePtrs(0), 0, 0, 0, ByVal 0&) <> 0 Then
        WinLockAPI.RmEndSession hSession
        GetFileLockInfo = "Ресурс не зарегистрирован в Restart Manager."
        Exit Function
    End If

    Dim nNeeded As Long, nCount As Long, rebootReason As Long
    Dim rc As Long
    rc = WinLockAPI.RmGetList(hSession, nNeeded, nCount, ByVal 0&, rebootReason)

    If nNeeded = 0 Then
        WinLockAPI.RmEndSession hSession
        GetFileLockInfo = "Активных файловых блокировок процессов не обнаружено."
        Exit Function
    End If

    Dim procInfo() As WinLockAPI.RM_PROCESS_INFO
    ReDim procInfo(0 To nNeeded - 1)
    nCount = nNeeded

    rc = WinLockAPI.RmGetList(hSession, nNeeded, nCount, procInfo(0), rebootReason)
    WinLockAPI.RmEndSession hSession

    If rc <> 0 Or nCount = 0 Then
        GetFileLockInfo = "Ресурс занят системой (код RM=" & rc & ")."
        Exit Function
    End If

    Dim res As String, i As Long, appTitle As String, svcName As String
    For i = 0 To nCount - 1
        appTitle = Utf16BufToString(procInfo(i).strAppName)
        svcName = Utf16BufToString(procInfo(i).strServiceShortName)
        If Len(res) > 0 Then res = res & "; "
        res = res & "PID=" & procInfo(i).Process.dwProcessId & " [" & appTitle & "]"
        If Len(svcName) > 0 Then res = res & " (Служба: " & svcName & ")"
    Next i

    Dim hintStr As String
    If WinLockIni.ShowKillHint Then
        hintStr = " | Остановить процесс: taskkill /F /PID <PID>"
    End If

    GetFileLockInfo = WinLockIni.MSG_LOCK_FILE_HELD & " Удерживается процессом: " & res & hintStr
End Function

Public Function FormatRegistryAccessError(ByVal regFullPath As String, ByVal winErrCode As Long) As String
    Select Case winErrCode
        Case 5 ' ERROR_ACCESS_DENIED
            FormatRegistryAccessError = WinLockIni.MSG_LOCK_REG_DENIED & " Отказано в доступе (ERROR_ACCESS_DENIED=5) к ветке: " & regFullPath & _
                " | Причина: раздел защищен ACL (SYSTEM/TrustedInstaller) или требуется запуск Excel от имени Администратора."
        Case 32, 33 ' ERROR_SHARING_VIOLATION / ERROR_LOCK_VIOLATION
            Dim hiveFile As String: hiveFile = MapRootToHiveFile(regFullPath)
            Dim lockDetails As String
            If Len(hiveFile) > 0 Then lockDetails = " | " & GetFileLockInfo(hiveFile)
            FormatRegistryAccessError = WinLockIni.MSG_LOCK_REG_SHARING & " Ветка заблокирована другим процессом (код=" & winErrCode & "): " & regFullPath & lockDetails
        Case 1018 ' ERROR_KEY_DELETED
            FormatRegistryAccessError = WinLockIni.MSG_LOCK_REG_DELETED & " Ветка была удалена во время сканирования (код=1018): " & regFullPath
        Case Else
            FormatRegistryAccessError = WinLockIni.MSG_LOCK_REG_OTHER & " Ошибка Win32 API (код=" & winErrCode & ") при открытии ветки: " & regFullPath
    End Select
End Function

Private Function MapRootToHiveFile(ByVal regFullPath As String) As String
    Dim uPath As String: uPath = UCase$(regFullPath)
    Dim sysRoot As String: sysRoot = Environ$("SystemRoot")
    If Len(sysRoot) = 0 Then sysRoot = "C:\Windows"

    If Left$(uPath, 13) = "HKLM\SOFTWARE" Then
        MapRootToHiveFile = sysRoot & "\System32\config\SOFTWARE"
    ElseIf Left$(uPath, 11) = "HKLM\SYSTEM" Then
        MapRootToHiveFile = sysRoot & "\System32\config\SYSTEM"
    ElseIf Left$(uPath, 8) = "HKLM\SAM" Then
        MapRootToHiveFile = sysRoot & "\System32\config\SAM"
    ElseIf Left$(uPath, 13) = "HKLM\SECURITY" Then
        MapRootToHiveFile = sysRoot & "\System32\config\SECURITY"
    ElseIf Left$(uPath, 4) = "HKCU" Then
        MapRootToHiveFile = Environ$("USERPROFILE") & "\NTUSER.DAT"
    End If
End Function

Private Function Utf16BufToString(ByRef buf() As Integer) As String
    Dim s As String, i As Long
    For i = LBound(buf) To UBound(buf)
        If buf(i) = 0 Then Exit For
        s = s & ChrW$(buf(i))
    Next i
    Utf16BufToString = Trim$(s)
End Function

' ГЛАВНАЯ ПРОЦЕДУРА: Управляет захватом памяти и запускает пошаговые этапы
Public Sub ScanSystemLocks(ByVal targetTypeName As String)
    Dim status As Long
    Dim bufferSize As LongPtr: bufferSize = 4& * 1024 * 1024
    Dim pBuffer As LongPtr
    Dim returnLength As Long
    Dim numberOfHandles As LongPtr

    ' 1. Динамический захват виртуальной памяти ядра Windows
    Do
        pBuffer = WinLockAPI.VirtualAlloc(0, bufferSize, WinLockAPI.MEM_COMMIT, WinLockAPI.PAGE_READWRITE)
        If pBuffer = 0 Then Exit Sub
        status = WinLockAPI.NtQuerySystemInformation(WinLockAPI.SystemHandleInformation, pBuffer, bufferSize, returnLength)
        If status = WinLockAPI.STATUS_INFO_LENGTH_MISMATCH Then
            WinLockAPI.VirtualFree pBuffer, 0, WinLockAPI.MEM_RELEASE
            pBuffer = 0
            bufferSize = bufferSize * 2
        Else
            Exit Do
        End If
    Loop While True

    If status <> WinLockAPI.STATUS_SUCCESS Then
        If pBuffer <> 0 Then WinLockAPI.VirtualFree pBuffer, 0, WinLockAPI.MEM_RELEASE
        Exit Sub
    End If

    WinLockAPI.CopyMemory VarPtr(numberOfHandles), pBuffer, 8

    ' 2. ЭТАП 1: Вычисляем числовой индекс типа объекта (вызов выделенной функции)
    Dim targetTypeIndex As Long
    targetTypeIndex = FindTypeIndexByName(pBuffer, numberOfHandles, targetTypeName)

    If targetTypeIndex = -1 Then
        Debug.Print " [!] ОШИБКА: Не удалось вычислить индекс для '" & targetTypeName & "'"
        WinLockAPI.VirtualFree pBuffer, 0, WinLockAPI.MEM_RELEASE
        Exit Sub
    End If

    Debug.Print " -> Анализ завершен. Типу '" & targetTypeName & "' соответствует индекс: " & targetTypeIndex

    ' 3. ЭТАП 2: Запускаем фильтрацию и экспорт массива в CSV (вызов выделенной функции)
    Call ExportMatchesToCSV(pBuffer, numberOfHandles, targetTypeIndex, targetTypeName)

    ' Санитарное освобождение памяти ядра
    If pBuffer <> 0 Then WinLockAPI.VirtualFree pBuffer, 0, WinLockAPI.MEM_RELEASE
End Sub
' НАДСТРОЙКА: WinLockPgm (ЧАСТЬ 2 ИЗ 3)

' ВСПАМОГАТЕЛЬНАЯ ФУНКЦИЯ ЭТАПА 1: Динамически вычисляет числовой индекс по тексту типа
Private Function FindTypeIndexByName(ByVal pBuffer As LongPtr, ByVal numberOfHandles As LongPtr, ByVal targetTypeName As String) As Long
    Dim entrySize As LongPtr: entrySize = 24
    Dim pCurrentEntry As LongPtr: pCurrentEntry = pBuffer + 8
    Dim udtEntry As WinLockAPI.SYSTEM_HANDLE_TABLE_ENTRY_INFO
    Dim i As LongPtr

    Dim myPID As Long: myPID = WinLockAPI.GetCurrentProcessId()
    Dim hMyProcess As LongPtr: hMyProcess = WinLockAPI.GetCurrentProcess()

    FindTypeIndexByName = -1 ' По умолчанию индекс не найден

    For i = 0 To numberOfHandles - 1
        WinLockAPI.CopyMemory VarPtr(udtEntry), pCurrentEntry, entrySize

        If udtEntry.ProcessId = myPID Then
            Dim hDup As LongPtr: hDup = 0
            If WinLockAPI.DuplicateHandle(hMyProcess, udtEntry.HandleValue, hMyProcess, hDup, 0, 0, WinLockAPI.DUPLICATE_SAME_ACCESS) <> 0 Then
                Dim pObjInfo As LongPtr
                pObjInfo = WinLockAPI.VirtualAlloc(0, 1024&, WinLockAPI.MEM_COMMIT, WinLockAPI.PAGE_READWRITE)

                Dim retLen As Long
                If WinLockAPI.NtQueryObject(hDup, WinLockAPI.ObjectTypeInformation, pObjInfo, 1024&, retLen) = WinLockAPI.STATUS_SUCCESS Then
                    Dim udtStr As WinLockAPI.UNICODE_STRING
                    WinLockAPI.CopyMemory VarPtr(udtStr), pObjInfo, LenB(udtStr)

                    If udtStr.Length > 0 And udtStr.Buffer <> 0 Then
                        Dim typeNameBuf() As Byte
                        ReDim typeNameBuf(udtStr.Length - 1)
                        WinLockAPI.CopyMemory VarPtr(typeNameBuf(0)), udtStr.Buffer, udtStr.Length
                        Dim currentTypeName As String: currentTypeName = typeNameBuf

                        If LCase$(currentTypeName) = LCase$(targetTypeName) Then
                            FindTypeIndexByName = udtEntry.ObjectTypeIndex
                            WinLockAPI.VirtualFree pObjInfo, 0, WinLockAPI.MEM_RELEASE
                            WinLockAPI.CloseHandle hDup
                            Exit Function ' Индекс найден, выходим!
                        End If
                    End If
                End If
                If pObjInfo <> 0 Then WinLockAPI.VirtualFree pObjInfo, 0, WinLockAPI.MEM_RELEASE
                WinLockAPI.CloseHandle hDup
            End If
        End If
        pCurrentEntry = pCurrentEntry + entrySize
    Next i
End Function

' ВСПАМОГАТЕЛЬНАЯ ПРОЦЕДУРА ЭТАПА 2: Фильтрует мусор и выгружает совпадения в CSV-поток
Private Sub ExportMatchesToCSV(ByVal pBuffer As LongPtr, ByVal numberOfHandles As LongPtr, ByVal targetTypeIndex As Long, ByVal targetTypeName As String)
    Dim sep As String: sep = WinLockIni.sep
    Dim fullReportPath As String
    fullReportPath = WinLockIni.repository & "\" & WinLockIni.LockReportPrefix & "_" & targetTypeName & ".csv"

    If Not WinKernelAPI.OpenCsvStream(fullReportPath) Then Exit Sub
    WinKernelAPI.WriteCsvLine "RT" & sep & "PT" & sep & "NM" & sep & "TP" & sep & "VL"

    Dim entrySize As LongPtr: entrySize = 24
    Dim pCurrentEntry As LongPtr: pCurrentEntry = pBuffer + 8
    Dim udtEntry As WinLockAPI.SYSTEM_HANDLE_TABLE_ENTRY_INFO
    Dim i As LongPtr
    Dim matchCount As Long: matchCount = 0

    For i = 0 To numberOfHandles - 1
        WinLockAPI.CopyMemory VarPtr(udtEntry), pCurrentEntry, entrySize

        If udtEntry.ObjectTypeIndex = targetTypeIndex Then
            Dim objectPath As String
            objectPath = GetObjectNameByHandle(udtEntry.ProcessId, udtEntry.HandleValue)

            Dim isTrashFile As Boolean: isTrashFile = False
            Dim fIdx As Long
            Dim normFilePath As String: normFilePath = LCase$(objectPath)

            For fIdx = LBound(WinLockIni.FileBlacklist) To UBound(WinLockIni.FileBlacklist)
                If InStr(1, normFilePath, CStr(WinLockIni.FileBlacklist(fIdx)), vbTextCompare) > 0 Then
                    isTrashFile = True
                    Exit For
                End If
            Next fIdx

            If objectPath <> "" And Not isTrashFile Then
                matchCount = matchCount + 1
                Dim processName As String: processName = GetProcessNameByPID(udtEntry.ProcessId)

                Dim csvLine As String
                csvLine = "LOCK" & sep & _
                    """" & Replace(objectPath, """", """""") & """" & sep & _
                    "0x" & Hex$(udtEntry.HandleValue) & sep & _
                    udtEntry.ProcessId & sep & _
                    """" & Replace(processName, """", """""") & """"

                WinKernelAPI.WriteCsvLine csvLine

                If matchCount Mod 1000 = 0 Then
                    WinKernelAPI.FlushCsvStream
                    DoEvents
                End If

                If matchCount <= 60 Then
                    Debug.Print "    [" & targetTypeName & "] Процесс: " & Left$(processName & Space$(15), 15) & _
                        " | PID: " & Left$(udtEntry.ProcessId & Space$(6), 6) & _
                        " | Файл: " & Left$(objectPath, 65)
                End If
            End If
        End If
        pCurrentEntry = pCurrentEntry + entrySize
    Next i
    WinKernelAPI.CloseCsvStream fullReportPath

    Debug.Print "---------------------------------------------------------"
    Debug.Print " ИНТЕЛЛЕКТУАЛЬНЫЙ ОБХОД И ЭКСПОРТ В CSV ЗАВЕРШЕН!"
    Debug.Print " Файл сформирован: " & fullReportPath
    Debug.Print " Собрано активных объектов типа '" & targetTypeName & "': " & Format(matchCount, "#,##0")
    Debug.Print "---------------------------------------------------------"
End Sub
' НАДСТРОЙКА: WinLockPgm (ЧАСТЬ 3 ИЗ 3)

' СЕРВИСНАЯ ФУНКЦИЯ: По чужому PID и хэндлу извлекает полный текстовый путь ресурса из ядра
Private Function GetObjectNameByHandle(ByVal targetPID As Long, ByVal hSource As Integer) As String
    Dim hMyProcess As LongPtr: hMyProcess = WinLockAPI.GetCurrentProcess()
    Dim hProcessSource As LongPtr
    Dim hDup As LongPtr: hDup = 0

    hProcessSource = WinLockAPI.OpenProcess(WinLockAPI.PROCESS_QUERY_INFORMATION, 0, targetPID)
    If hProcessSource = 0 Then Exit Function

    If WinLockAPI.DuplicateHandle(hProcessSource, hSource, hMyProcess, hDup, 0, 0, WinLockAPI.DUPLICATE_SAME_ACCESS) <> 0 Then
        Dim pObjName As LongPtr
        Dim bufSize As Long: bufSize = 2048
        pObjName = WinLockAPI.VirtualAlloc(0, bufSize, WinLockAPI.MEM_COMMIT, WinLockAPI.PAGE_READWRITE)

        Dim retLen As Long
        If WinLockAPI.NtQueryObject(hDup, WinLockAPI.ObjectNameInformation, pObjName, bufSize, retLen) = WinLockAPI.STATUS_SUCCESS Then
            Dim udtStr As WinLockAPI.UNICODE_STRING
            WinLockAPI.CopyMemory VarPtr(udtStr), pObjName, LenB(udtStr)
            If udtStr.Length > 0 And udtStr.Buffer <> 0 Then
                Dim nameBuf() As Byte
                ReDim nameBuf(udtStr.Length - 1)
                WinLockAPI.CopyMemory VarPtr(nameBuf(0)), udtStr.Buffer, udtStr.Length
                GetObjectNameByHandle = nameBuf
            End If
        End If
        If pObjName <> 0 Then WinLockAPI.VirtualFree pObjName, 0, WinLockAPI.MEM_RELEASE
        WinLockAPI.CloseHandle hDup
    End If
    WinLockAPI.CloseHandle hProcessSource
End Function

' СЕРВИСНАЯ ФУНКЦИЯ: Превращает абстрактный числовой PID в текстовое имя процесса EXE
Private Function GetProcessNameByPID(ByVal dwProcessId As Long) As String
    If dwProcessId = 4 Then
        GetProcessNameByPID = "System"
        Exit Function
    End If
    If dwProcessId = 0 Then
        GetProcessNameByPID = "Idle"
        Exit Function
    End If

    Dim hProcess As LongPtr
    hProcess = WinLockAPI.OpenProcess(WinLockAPI.PROCESS_QUERY_INFORMATION Or WinLockAPI.PROCESS_VM_READ, 0, dwProcessId)

    If hProcess = 0 Then
        GetProcessNameByPID = "[Системный/Защищенный]"
        Exit Function
    End If

    Dim maxLen As Long: maxLen = 256
    Dim imgName As String: imgName = String$(maxLen, vbNullChar)
    Dim copiedLen As Long

    copiedLen = WinLockAPI.GetModuleBaseNameW(hProcess, 0, StrPtr(imgName), maxLen)
    WinLockAPI.CloseHandle hProcess

    If copiedLen > 0 Then
        GetProcessNameByPID = Left$(imgName, copiedLen)
    Else
        GetProcessNameByPID = "[ID: " & dwProcessId & "]"
    End If
End Function
' НАДСТРОЙКА: WinLockPgm (ДОПОЛНЕНИЕ ДЛЯ КАРТЫ ИНТЕГРАЦИИ)
' ФУНКЦИЯ: Генерирует в ОЗУ высокоскоростную карту блокировок специально для WinRegPgm
Public Function GetRegistryLockMap() As Object
    Dim lockMap As Object
    Set lockMap = CreateObject("Scripting.Dictionary")
    lockMap.CompareMode = 1 ' Без учета регистра букв

    Dim status As Long
    Dim bufferSize As LongPtr
    bufferSize = 4& * 1024 * 1024 ' Что означает амперсанд после 4? Почему именно такая формула для размера буфера?
    Dim pBuffer As LongPtr
    Dim returnLength As Long
    Dim numberOfHandles As LongPtr

    ' Быстрый захват памяти ядра
    Do
        pBuffer = WinLockAPI.VirtualAlloc(0, bufferSize, WinLockAPI.MEM_COMMIT, WinLockAPI.PAGE_READWRITE)
        If pBuffer = 0 Then Set GetRegistryLockMap = lockMap: Exit Function
        status = WinLockAPI.NtQuerySystemInformation(WinLockAPI.SystemHandleInformation, pBuffer, bufferSize, returnLength)
        If status = WinLockAPI.STATUS_INFO_LENGTH_MISMATCH Then
            WinLockAPI.VirtualFree pBuffer, 0, WinLockAPI.MEM_RELEASE
            pBuffer = 0
            bufferSize = bufferSize * 2
        Else
            Exit Do
        End If
    Loop While True

    If status = WinLockAPI.STATUS_SUCCESS Then
        WinLockAPI.CopyMemory VarPtr(numberOfHandles), pBuffer, 8

        ' Вычисляем индекс типа "Key" на лету (используем нашу готовую логику из Части 2)
        Dim targetTypeIndex As Long
        targetTypeIndex = FindTypeIndexByName(pBuffer, numberOfHandles, "Key")

        If targetTypeIndex <> -1 Then
            Dim entrySize As LongPtr: entrySize = 24
            Dim pCurrentEntry As LongPtr: pCurrentEntry = pBuffer + 8
            Dim udtEntry As WinLockAPI.SYSTEM_HANDLE_TABLE_ENTRY_INFO
            Dim i As LongPtr

            ' Заполняем карту
            For i = 0 To numberOfHandles - 1
                WinLockAPI.CopyMemory VarPtr(udtEntry), pCurrentEntry, entrySize

                If udtEntry.ObjectTypeIndex = targetTypeIndex Then
                    Dim objectPath As String
                    objectPath = GetObjectNameByHandle(udtEntry.ProcessId, udtEntry.HandleValue)

                    ' Если это реальный текстовый путь и мы его еще не занесли
                    If objectPath <> "" Then
                        ' Очищаем системный префикс Native API для точного совпадения с WinReg
                        ' (\REGISTRY\MACHINE\SOFTWARE -> SOFTWARE)
                        Dim cleanPath As String
                        cleanPath = LCase$(objectPath)
                        cleanPath = Replace(cleanPath, "\registry\machine\", "")

                        If Not lockMap.Exists(cleanPath) Then
                            Dim procName As String
                            procName = GetProcessNameByPID(udtEntry.ProcessId)
                            lockMap.Add cleanPath, procName
                        End If
                    End If
                End If
                pCurrentEntry = pCurrentEntry + entrySize
            Next i
        End If
    End If

    If pBuffer <> 0 Then WinLockAPI.VirtualFree pBuffer, 0, WinLockAPI.MEM_RELEASE
    Set GetRegistryLockMap = lockMap ' Возвращаем готовую РЛС-карту в WinRegPgm
End Function
Public Function PreCheckRegistryLock(ByVal fullRegPath As String, ByRef outDiagMsg As String) As Boolean
    Dim uPath As String: uPath = UCase$(Trim$(fullRegPath))

    ' 1. Эксклюзивные системные кусты ядра (SAM, SECURITY, BCD)
    If uPath = "HKLM\SAM" Or Left$(uPath, 9) = "HKLM\SAM\" Or _
        uPath = "HKLM\SECURITY" Or Left$(uPath, 14) = "HKLM\SECURITY\" Or _
        uPath = "HKLM\BCD00000000" Or Left$(uPath, 17) = "HKLM\BCD00000000\" Then

    Dim hiveFile As String: hiveFile = MapRootToHiveFile(fullRegPath)
    Dim lockDetails As String
    If Len(hiveFile) > 0 Then
        lockDetails = GetFileLockInfo(hiveFile)
    Else
        lockDetails = "Удерживается ядром Windows (PID=4 [System] / lsass.exe)"
    End If

    outDiagMsg = WinLockIni.MSG_LOCK_REG_SHARING & " Упреждение зависания на эксклюзивной ветке: " & fullRegPath & " | " & lockDetails
    PreCheckRegistryLock = True
    Exit Function
End If
PreCheckRegistryLock = False
End Function
Public Function PreCheckQueryInfoLock(ByVal fullRegPath As String, ByRef outDiagMsg As String) As Boolean
    Dim uPath As String: uPath = UCase$(Trim$(fullRegPath))
    If Right$(uPath, 8) = "\PERFLIB" Or InStr(1, uPath, "\PERFLIB\", vbBinaryCompare) > 0 Then
        outDiagMsg = WinLockIni.MSG_LOCK_REG_SHARING & " Упреждение зависания RegQueryInfoKeyW на виртуальном разделе: " & fullRegPath & _
            " | Провайдер счетчиков производительности (PerfLib / WmiPrvSE.exe), переход к безопасному перебору."
        PreCheckQueryInfoLock = True
        Exit Function
    End If
    PreCheckQueryInfoLock = False
End Function


