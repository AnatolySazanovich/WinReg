Attribute VB_Name = "ModuleWinRegPgm"
' @GITHUB_EXPORT
Option Explicit

Private totalRowCount As Long
Private globalLineNumber As Long

Private visitedKeys As Object

Private registryLockMap As Object

Public Sub Test1OpenCloseKey(ByVal hKey As LongPtr, ByVal subKeyName As String)

    Dim hKeyChild As LongPtr
    Dim eCode As Long, eName As String, eDesc As String
    Dim KEY_READ As Long

    KEY_READ = WinRegAPI.KEY_READ

    If WinRegAPI.OpenKey(hKey, subKeyName, KEY_READ, hKeyChild, eCode, eName, eDesc) Then
        Debug.Print "Успешно открыт subkey = " & subKeyName & "; дескриптор = " & hKeyChild

        If WinRegAPI.CloseKey(hKeyChild, eCode, eName, eDesc) Then
            Debug.Print "Успешно закрыт subkey = " & subKeyName
        Else
            MsgBox "Ошибка закрытия subkey = " & subKeyName & vbCrLf & _
                "Код: " & eCode & " | " & eName & " | " & eDesc, vbCritical
        End If
    Else
        MsgBox "Ошибка открытия subkey = " & subKeyName & vbCrLf & _
            "Код: " & eCode & " | " & eName & " | " & eDesc, vbCritical
    End If

    MsgBox "Тест завершен! Проверьте окно Immediate (Ctrl+G)", vbInformation
End Sub

Public Function InterpretRegistryData(ByRef rawData() As Byte, ByVal dwType As Long) As Variant

    On Error Resume Next
    Dim ub As Long: ub = UBound(rawData)
    If Err.Number <> 0 Then InterpretRegistryData = Empty: Exit Function
    On Error GoTo 0

    Select Case dwType
        Case WinRegAPI.REG_SZ, WinRegAPI.REG_EXPAND_SZ, WinRegAPI.REG_MULTI_SZ
            Dim s As String
            s = rawData

            If Right$(s, 1) = vbNullChar Then s = Left$(s, Len(s) - 1)

            If dwType = WinRegAPI.REG_MULTI_SZ Then

                InterpretRegistryData = Split(s, vbNullChar)
            Else
                InterpretRegistryData = s
            End If

        Case WinRegAPI.REG_DWORD
            If ub >= 3 Then

                Dim valueAsLong As Long

                InterpretRegistryData = CastBytesToLong(rawData)
            End If

        Case Else

            InterpretRegistryData = rawData
    End Select
End Function
Public Sub Test1EnumKeys(ByVal hKey As LongPtr, ByVal subKeyName As String)
    Dim hKeyChild As LongPtr
    Dim eCode As Long, eName As String, eDesc As String
    Dim KEY_READ As Long

    KEY_READ = WinRegAPI.KEY_READ

    If WinRegAPI.OpenKey(hKey, subKeyName, KEY_READ, hKeyChild, eCode, eName, eDesc) Then

        Dim subKeysCount As Long, maxSubKeyLen As Long, valuesCount As Long
        Dim maxValNameLen As Long, maxValDataLen As Long

        If WinRegAPI.QueryInfoKey(hKeyChild, subKeysCount, maxSubKeyLen, valuesCount, _
            maxValNameLen, maxValDataLen, eCode, eName, eDesc) Then

        Debug.Print "=== ПЕРЕЧИСЛЕНИЕ ПОДРАЗДЕЛОВ ДЛЯ: " & subKeyName

        Debug.Print " -> Подпапок: " & subKeysCount & ", Параметров: " & valuesCount

        Debug.Print "=== ПЕРЕЧИСЛЕНИЕ ПОДРАЗДЕЛОВ ДЛЯ: " & subKeyName & " ==="
        If subKeysCount > 0 Then
            Dim dwIndex As Long

            For dwIndex = 0 To subKeysCount - 1

                Dim calculatedSize As Long
                calculatedSize = maxSubKeyLen + 1

                Dim stringBuffer As String
                stringBuffer = ""

                If WinRegAPI.EnumKey(hKeyChild, dwIndex, stringBuffer, calculatedSize, eCode, eName, eDesc) Then
                    Debug.Print "  Индекс [" & dwIndex & "]: " & stringBuffer
                Else
                    Debug.Print "  Ошибка на индексе " & dwIndex & ": " & eDesc
                End If
            Next dwIndex
        Else
            Debug.Print "  В этом ключе нет вложенных папок."
        End If
        Debug.Print "=========================================="
    Else
        MsgBox "Ошибка QueryInfoKey: " & eDesc, vbCritical
    End If

    WinRegAPI.CloseKey hKeyChild, eCode, eName, eDesc
Else
    MsgBox "Ошибка OpenKey: " & eDesc, vbCritical
End If
End Sub
Public Sub Test1QueryInfoKey(ByVal hKey As LongPtr, ByVal subKeyName As String)
    Dim hKeyChild As LongPtr
    Dim eCode As Long, eName As String, eDesc As String
    Dim KEY_READ As Long

    KEY_READ = WinRegAPI.KEY_READ

    Dim rootFullName As String, rootShortName As String
    WinRegAPI.GetRootKeyNames hKey, rootFullName, rootShortName

    If WinRegAPI.OpenKey(hKey, subKeyName, KEY_READ, hKeyChild, eCode, eName, eDesc) Then
        Debug.Print "=============================================="
        Debug.Print "ПОЛНЫЙ АНАЛИЗ КЛЮЧА И ПАРАМЕТРОВ"
        Debug.Print "=============================================="
        Debug.Print "Родительский: " & rootFullName & " (" & rootShortName & ")"
        Debug.Print "Подраздел:    " & subKeyName
        Debug.Print "----------------------------------------------"

        Dim subKeysCount As Long, maxSubKeyLen As Long, valuesCount As Long
        Dim maxValNameLen As Long, maxValDataLen As Long

        If WinRegAPI.QueryInfoKey(hKeyChild, subKeysCount, maxSubKeyLen, valuesCount, _
            maxValNameLen, maxValDataLen, eCode, eName, eDesc) Then
        Debug.Print "СТАТИСТИКА КЛЮЧА:"
        Debug.Print "  [+] Подразделов (папок):       " & subKeysCount
        Debug.Print "  [+] Макс. длина имени папки:   " & maxSubKeyLen & " симв."
        Debug.Print "  [+] Параметров (Values):       " & valuesCount
        Debug.Print "  [+] Макс. длина имени парам.:  " & maxValNameLen & " симв."
        Debug.Print "  [+] Макс. размер данных парам.: " & maxValDataLen & " байт"
    Else
        MsgBox "Ошибка QueryInfoKey: " & eDesc, vbCritical
    End If

    WinRegAPI.CloseKey hKeyChild, eCode, eName, eDesc
Else
    MsgBox "Ошибка OpenKey: " & eDesc, vbCritical
End If
Debug.Print "=============================================="
End Sub
Public Sub Test2EnumValues(ByVal hKey As LongPtr, ByVal subKeyName As String)
    Dim hKeyChild As LongPtr
    Dim eCode As Long, eName As String, eDesc As String
    Dim KEY_READ As Long

    KEY_READ = WinRegAPI.KEY_READ

    If WinRegAPI.OpenKey(hKey, subKeyName, KEY_READ, hKeyChild, eCode, eName, eDesc) Then

        Dim subKeysCount As Long, maxSubKeyLen As Long, valuesCount As Long
        Dim maxValNameLen As Long, maxValDataLen As Long

        If WinRegAPI.QueryInfoKey(hKeyChild, subKeysCount, maxSubKeyLen, valuesCount, _
            maxValNameLen, maxValDataLen, eCode, eName, eDesc) Then

        Debug.Print "=== ПЕРЕЧИСЛЕНИЕ И ЧТЕНИЕ ПАРАМЕТРОВ ДЛЯ: " & subKeyName & " ==="

        If valuesCount > 0 Then
            Dim dwIndex As Long

            For dwIndex = 0 To valuesCount - 1

                Dim calculatedNameSize As Long
                calculatedNameSize = maxValNameLen + 1

                Dim valName As String
                Dim valType As Long
                valName = ""

                If WinRegAPI.EnumValue(hKeyChild, dwIndex, valName, calculatedNameSize, valType, eCode, eName, eDesc) Then

                    Dim outBuffer() As Byte
                    Dim queryResult As Long
                    Dim displayValue As String

                    queryResult = WinRegAPI.QueryValue(hKeyChild, valName, valType, outBuffer)

                    If queryResult = 0 Then

                        displayValue = outBuffer

                        If Right$(displayValue, 1) = vbNullChar Then
                            displayValue = Left$(displayValue, Len(displayValue) - 1)
                        End If
                    Else
                        displayValue = "[Ошибка чтения кода: " & queryResult & "]"
                    End If

                    Debug.Print "  Параметр [" & dwIndex & "]: '" & valName & "'"
                    Debug.Print "    -> Тип:  " & valType
                    Debug.Print "    -> ЗНАЧ: """ & displayValue & """"
                    Debug.Print "  --------------------------------------------"
                Else
                    Debug.Print "  Ошибка на индексе параметра " & dwIndex & ": " & eDesc
                End If

            Next dwIndex
        Else
            Debug.Print "  В этом ключе нет параметров."
        End If
        Debug.Print "=========================================="

    Else
        MsgBox "Ошибка QueryInfoKey: " & eDesc, vbCritical
    End If

    WinRegAPI.CloseKey hKeyChild, eCode, eName, eDesc
Else
    MsgBox "Ошибка OpenKey: " & eDesc, vbCritical
End If
End Sub

Private Function EscapeCSV(ByVal val As String, ByVal sep As String) As String

    If Len(val) > 1500 Then
        val = Left$(val, 1500) & "...[TRUNCATED]"
    End If

    val = Replace(val, vbCrLf, " ")
    val = Replace(val, vbCr, " ")
    val = Replace(val, vbLf, " ")

    If InStr(val, sep) > 0 Or InStr(val, """") > 0 Then
        EscapeCSV = """" & Replace(val, """", """""") & """"
    Else
        EscapeCSV = val
    End If
End Function

Public Sub RegToCSV(ByVal hKey As Long, _
        ByVal startSubkey As String, _
        Optional ByVal safeFileId As String = "V2_Auto")

    Dim sep As String, baseDir As String, fullFilePath As String, safeFileName As String

    sep = WinRegIni.sep
    baseDir = WinRegIni.repository

    If Right$(baseDir, 1) <> "\" Then baseDir = baseDir & "\"

    If startSubkey = "" Then
        safeFileName = "ALL_ROOT_" & safeFileId
    Else
        safeFileName = Replace(startSubkey, "\", "_") & "_" & safeFileId
    End If

    Dim rootFullName As String, rootShortName As String
    WinRegAPI.GetRootKeyNames hKey, rootFullName, rootShortName

    fullFilePath = baseDir & rootShortName & "_" & safeFileName & ".csv"

    If Not WinKernelAPI.OpenCsvStream(fullFilePath) Then
        MsgBox "Не удалось создать файл по пути: " & fullFilePath, vbCritical

        Exit Sub
    End If

    Dim header As String
    header = "RT" & sep & "PT" & sep & "NM" & sep & "TP" & sep & "VL"
    WinKernelAPI.WriteCsvLine header

    Set visitedKeys = CreateObject("Scripting.Dictionary")
    visitedKeys.CompareMode = 1

    totalRowCount = 0

    Debug.Print " -> Включение РЛС: Сканирование активных блокировок ядра Windows..."

    Set registryLockMap = WinLockPgm.GetRegistryLockMap()
    Debug.Print " -> РЛС готова! В кэш загружено защищенных узлов: " & registryLockMap.Count

    Debug.Print "=============================================="
    Debug.Print "СТАРТ ТОТАЛЬНОГО ЭКСПОРТА В CSV"
    Debug.Print "Целевой файл: " & fullFilePath
    Debug.Print "=============================================="

    WinKernelAPI.StartTimer

    Call RecursiveScan(hKey, startSubkey, rootShortName, startSubkey, sep, 1)

    Dim elapsedMs As Double
    elapsedMs = WinKernelAPI.StopTimer

    WinKernelAPI.FlushCsvStream

    Debug.Print "=============================================="
    Debug.Print "ЭКСПОРТ УСПЕШНО ЗАВЕРШЕН!"
    Debug.Print "Всего строк записано: " & Format(totalRowCount, "#,##0")
    Debug.Print "Время обработки:      " & Format(elapsedMs / 1000, "0.00") & " сек"
    Debug.Print "=============================================="

    If Environ("SILENT_MODE") <> "Y" Then
        MsgBox "Экспорт завершен успешно!" & vbCrLf & _
            "Файл: " & fullFilePath & vbCrLf & _
            "Строк: " & Format(totalRowCount, "#,##0") & vbCrLf & _
            "Время: " & Format(elapsedMs / 1000, "0.00") & " сек", vbInformation
    End If
End Sub

Private Function GetRegistryValueAsString(ByVal valType As Long, ByRef outBuffer() As Byte) As String
    On Error GoTo ErrorHandler

    Select Case valType

        Case 1, 2, 6
            Dim s As String
            s = outBuffer
            If Right$(s, 1) = vbNullChar Then s = Left$(s, Len(s) - 1)
            GetRegistryValueAsString = s

        Case 3, 0, 8, 9, 10, 131072, 262144
            Dim i As Long, hexStr As String: hexStr = ""
            For i = LBound(outBuffer) To UBound(outBuffer)
                Dim b As String
                b = Hex$(outBuffer(i))
                If Len(b) = 1 Then b = "0" & b
                hexStr = hexStr & b
            Next i
            GetRegistryValueAsString = "HEX:" & hexStr

        Case 4, 5
            If valType = 5 Then
                Dim bTemp As Byte
                bTemp = outBuffer(0): outBuffer(0) = outBuffer(3): outBuffer(3) = bTemp
                bTemp = outBuffer(1): outBuffer(1) = outBuffer(2): outBuffer(2) = bTemp
            End If
            GetRegistryValueAsString = CStr(WinKernelAPI.CastBytesToLong(outBuffer))

        Case 7
            Dim rawMulti As String
            rawMulti = outBuffer
            rawMulti = Replace(rawMulti, vbNullChar, vbCrLf)
            Do While Right$(rawMulti, 2) = vbCrLf
                rawMulti = Left$(rawMulti, Len(rawMulti) - 2)
            Loop
            GetRegistryValueAsString = rawMulti

        Case 11
            Dim lowPart As Long, highPart As Long
            Dim bytesLow(3) As Byte, bytesHigh(3)  As Byte, k As Integer
            For k = 0 To 3
                bytesLow(k) = outBuffer(k)
                bytesHigh(k) = outBuffer(k + 4)
            Next k
            lowPart = WinKernelAPI.CastBytesToLong(bytesLow)
            highPart = WinKernelAPI.CastBytesToLong(bytesHigh)
            GetRegistryValueAsString = "QWORD:" & CStr(highPart) & ":" & CStr(lowPart)

        Case Else
            GetRegistryValueAsString = "[Type:" & valType & "] HEX-Data"
    End Select
    Exit Function

ErrorHandler:
    GetRegistryValueAsString = "[Ошибка дешифрации типа " & valType & "]"
End Function

Public Function GetMySecuritySID() As String
    On Error Resume Next
    Dim objWMIService As Object
    Dim colItems As Object
    Dim objItem As Object
    Dim userNetworkName As String

    userNetworkName = Environ$("USERNAME")

    Set objWMIService = GetObject("winmgmts:\\.\root\cimv2")
    Set colItems = objWMIService.ExecQuery( _
        "Select SID from Win32_UserAccount Where Name = '" & userNetworkName & "'")

    For Each objItem In colItems
        If objItem.SID <> "" Then
            GetMySecuritySID = objItem.SID
            Exit For
        End If
    Next objItem

    Set colItems = Nothing
    Set objWMIService = Nothing
End Function

Private Sub RecursiveScan(ByVal hRootKey As LongPtr, ByVal currentSubKey As String, _
        ByVal rootName As String, ByVal fullPathLog As String, ByVal sep As String, _
        ByVal currentLevel As Long)

    If currentLevel > WinRegIni.MaxCurrentLevel Then Exit Sub

    Dim normPath As String
    normPath = LCase$(currentSubKey)

    Dim currentSubKeysCount As Long: currentSubKeysCount = 0
    Dim currentValuesCount As Long: currentValuesCount = 0

    Dim sVL As String: sVL = ""
    Dim bVL As String: bVL = ""

    Dim blacklist As Variant
    blacklist = WinRegIni.blacklist
    Dim bIdx As Long
    For bIdx = LBound(blacklist) To UBound(blacklist)
        If blacklist(bIdx) <> "" Then
            If InStr(1, normPath, CStr(blacklist(bIdx)), vbTextCompare) > 0 Then
                globalLineNumber = globalLineNumber + 1
                sVL = "Исключено маской настроек: " & blacklist(bIdx)

                WinKernelAPI.WriteCsvLine rootName & sep & EscapeCSV(fullPathLog, sep) & sep & _
                    "[Blacklist Skip]" & sep & "901" & sep & EscapeCSV(sVL, sep) & sep & _
                    currentLevel & sep & currentSubKeysCount & sep & currentValuesCount & sep & _
                    globalLineNumber & sep & ""
                totalRowCount = totalRowCount + 1
                Exit Sub
            End If
        End If
    Next bIdx

    If Not registryLockMap Is Nothing Then
        If registryLockMap.Exists(normPath) Then
            Dim lockerName As String
            lockerName = registryLockMap.Item(normPath)

            globalLineNumber = globalLineNumber + 1
            sVL = "Ветка удерживается процессом: " & lockerName

            WinKernelAPI.WriteCsvLine rootName & sep & EscapeCSV(fullPathLog, sep) & sep & _
                "[Locked Node]" & sep & "999" & sep & EscapeCSV(sVL, sep) & sep & _
                currentLevel & sep & currentSubKeysCount & sep & currentValuesCount & sep & _
                globalLineNumber & sep & ""
            totalRowCount = totalRowCount + 1
            Exit Sub
        End If
    End If

    If visitedKeys.Exists(normPath) And normPath <> "" Then
        globalLineNumber = globalLineNumber + 1
        sVL = "Повторный циклический вызов символической ссылки"

        WinKernelAPI.WriteCsvLine rootName & sep & EscapeCSV(fullPathLog, sep) & sep & _
            "[Loop Link Trap]" & sep & "903" & sep & EscapeCSV(sVL, sep) & sep & _
            currentLevel & sep & currentSubKeysCount & sep & currentValuesCount & sep & _
            globalLineNumber & sep & ""
        totalRowCount = totalRowCount + 1
        Exit Sub
    End If

    If normPath <> "" Then visitedKeys.Add normPath, True

    Dim hKeyChild As LongPtr
    Dim eCode As Long, eName As String, eDesc As String

    If Not WinRegAPI.OpenKey(hRootKey, currentSubKey, WinRegAPI.KEY_READ, hKeyChild, eCode, eName, eDesc) Then
        Exit Sub
    End If

    Dim subKeysCount As Long, maxSubKeyLen As Long
    Dim valuesCount As Long, maxValNameLen As Long, maxValDataLen As Long

    If WinRegAPI.QueryInfoKey(hKeyChild, subKeysCount, maxSubKeyLen, valuesCount, _
        maxValNameLen, maxValDataLen, eCode, eName, eDesc) Then

    currentSubKeysCount = subKeysCount
    currentValuesCount = valuesCount
    Dim dwIndex As Long
    Dim logStep As Long: logStep = WinRegIni.NCommit

    If valuesCount > 0 Then
        For dwIndex = 0 To valuesCount - 1
            Dim valName As String: valName = ""
            Dim valType As Long
            Dim calculatedNameSize As Long: calculatedNameSize = maxValNameLen + 1

            If WinRegAPI.EnumValue(hKeyChild, dwIndex, valName, calculatedNameSize, valType, eCode, eName, eDesc) Then
                Dim outBuffer() As Byte
                Dim displayValue As String: displayValue = ""

                If WinRegAPI.QueryValue(hKeyChild, valName, valType, outBuffer) = 0 Then
                    displayValue = GetRegistryValueAsString(valType, outBuffer)
                Else
                    displayValue = "[Ошибка чтения значения]"
                End If

                sVL = "": bVL = ""

                If Len(displayValue) <= 1300 Then
                    sVL = displayValue
                Else

                    bVL = displayValue
                    bVL = Replace(bVL, vbCrLf, " ")
                    bVL = Replace(bVL, vbCr, " ")
                    bVL = Replace(bVL, vbLf, " ")
                End If

                globalLineNumber = globalLineNumber + 1
                WinKernelAPI.WriteCsvLine rootName & sep & _
                    EscapeCSV(fullPathLog, sep) & sep & _
                    EscapeCSV(valName, sep) & sep & _
                    valType & sep & _
                    EscapeCSV(sVL, sep) & sep & _
                    currentLevel & sep & currentSubKeysCount & sep & currentValuesCount & sep & _
                    globalLineNumber & sep & _
                    EscapeCSV(bVL, sep)

                totalRowCount = totalRowCount + 1
                If totalRowCount Mod logStep = 0 Then
                    Debug.Print "Записано строк в буфер: " & Format(totalRowCount, "#,##0")
                    WinKernelAPI.FlushCsvStream
                    DoEvents
                End If
            End If
        Next dwIndex
    End If

    If valuesCount = 0 Then
        globalLineNumber = globalLineNumber + 1
        WinKernelAPI.WriteCsvLine rootName & sep & EscapeCSV(fullPathLog, sep) & sep & "" & sep & "" & sep & "" & sep & _
            currentLevel & sep & currentSubKeysCount & sep & currentValuesCount & sep & _
            globalLineNumber & sep & ""
        totalRowCount = totalRowCount + 1
        If totalRowCount Mod logStep = 0 Then
            WinKernelAPI.FlushCsvStream
            DoEvents
        End If
    End If

    If subKeysCount > 0 Then
        If currentLevel > WinRegIni.StartCheckLevel And subKeysCount > WinRegIni.MaxSubKeysPerNode Then
            globalLineNumber = globalLineNumber + 1
            sVL = "Аномальное расширение подпапок: " & subKeysCount & " ед. Срезано предохранителем."

            WinKernelAPI.WriteCsvLine rootName & sep & EscapeCSV(fullPathLog, sep) & sep & _
                "[Dead Loop Registry Trap]" & sep & "902" & sep & EscapeCSV(sVL, sep) & sep & _
                currentLevel & sep & currentSubKeysCount & sep & currentValuesCount & sep & _
                globalLineNumber & sep & ""
            totalRowCount = totalRowCount + 1

            WinRegAPI.CloseKey hKeyChild, eCode, eName, eDesc
            Exit Sub
        End If

        Dim folderNames() As String
        ReDim folderNames(subKeysCount - 1)

        For dwIndex = 0 To subKeysCount - 1
            Dim stringBuffer As String: stringBuffer = ""
            Dim calculatedSize As Long: calculatedSize = maxSubKeyLen + 1
            If WinRegAPI.EnumKey(hKeyChild, dwIndex, stringBuffer, calculatedSize, eCode, eName, eDesc) Then
                folderNames(dwIndex) = stringBuffer
            End If
        Next dwIndex

        WinRegAPI.CloseKey hKeyChild, eCode, eName, eDesc
        hKeyChild = 0

        For dwIndex = 0 To subKeysCount - 1
            If folderNames(dwIndex) <> "" Then
                Call RecursiveScan(hRootKey, currentSubKey & "\" & folderNames(dwIndex), _
                    rootName, fullPathLog & "\" & folderNames(dwIndex), sep, currentLevel + 1)
            End If
        Next dwIndex
    End If
End If

If hKeyChild <> 0 Then WinRegAPI.CloseKey hKeyChild, eCode, eName, eDesc
End Sub

Public Function CreateMsgLogger() As MsgLogger

    Set CreateMsgLogger = New MsgLogger
End Function
Public Function CalcElapsedSeconds(ByVal tStart As Double) As Double
    Dim tNow As Double: tNow = Timer
    If tNow < tStart Then
        CalcElapsedSeconds = (tNow + 86400#) - tStart
    Else
        CalcElapsedSeconds = tNow - tStart
    End If
End Function
Public Function FormatElapsedTime(ByVal elapsedSec As Double) As String
    Dim totalSec As Long
    totalSec = CLng(Int(elapsedSec))
    Dim hrs As Long, mins As Long, secs As Long
    hrs = totalSec \ 3600
    mins = (totalSec Mod 3600) \ 60
    secs = totalSec Mod 60

    If hrs > 0 Then
        FormatElapsedTime = Format$(elapsedSec, "0.00") & " сек. (" & hrs & " ч " & Format$(mins, "00") & " мин " & Format$(secs, "00") & " сек)"
    ElseIf mins > 0 Then
        FormatElapsedTime = Format$(elapsedSec, "0.00") & " сек. (" & mins & " мин " & Format$(secs, "00") & " сек)"
    Else
        FormatElapsedTime = Format$(elapsedSec, "0.00") & " сек."
    End If
End Function
Public Function LMsg(ByVal enText As String, ByVal ruText As String) As String
    If UCase$(Trim$(ModuleWinRegIni.DWH_LANG)) = "RU" Then
        LMsg = ruText
    Else
        LMsg = enText
    End If
End Function

