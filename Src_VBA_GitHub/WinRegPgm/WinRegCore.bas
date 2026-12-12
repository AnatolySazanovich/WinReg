Attribute VB_Name = "WinRegCore"
' @GITHUB_EXPORT

Option Explicit

Private Const MAX_TREE_LVL As Long = 15

Private Enum EProfMetric
    pmRecursiveScan = 1
    pmOpenKey = 2
    pmQueryInfo = 3
    pmEnumValPass1 = 4
    pmEnumValPass2 = 5
    pmGetSubKey = 6
    pmSqlInsertKey = 7
    pmSqlValNoLob = 8
    pmSqlValWithLob = 9
    pmArrayMath = 10
    pmMaxCount = 10
End Enum

Private OnProf As WinKernelAPI.PerfProfiler

Private HexTable(0 To 255) As String
Private IsHexTableReady As Boolean

Private gOutBuffer() As Byte
Private gOutBufSize As Long
Private gValNameBuf As String
Private gChildNameBuf As String
Private gBuffersReady As Boolean

Public GlobalRootStr As String

Public prevPathKeys(1 To MAX_TREE_LVL) As String
Private pathKeys(1 To MAX_TREE_LVL) As String
Private pathNums(1 To MAX_TREE_LVL) As Long
Public GlobalBaseLvlCount As Integer
Public StaticBaseNums(1 To MAX_TREE_LVL) As Long

Private sql As Object
Private Log As MsgLogger
Private currentIKey As Long
Private currentIVal As Long

Private levelCounters(1 To MAX_TREE_LVL) As Long
Private lastPathKeys(1 To MAX_TREE_LVL) As String
Private staticCounters(1 To MAX_TREE_LVL) As Long

Public Sub RegToSQL(ByVal ipnt As Integer, _
        Optional ByVal hKeyRoot As LongPtr = 0, _
        Optional ByVal startSubkey As String = "", _
        Optional ByVal jobLabel As String = "", _
        Optional ByVal baseNums As String = "", _
        Optional ByRef activeLogger As MsgLogger = Nothing, _
        Optional ByVal branchList As Variant = "")

    Dim startTime As Double
    startTime = Timer
    Set Log = activeLogger
    On Error GoTo Err_Init
    WinKernelAPI.ModuleWinKernelAPI.SetSleepPrevention True

    currentIKey = 0
    currentIVal = 0

    Dim snapshotLabel As String
    If hKeyRoot = 0 Then
        snapshotLabel = IIf(startSubkey = "", "FULL_REGISTRY_5_ROOTS", startSubkey)
    Else
        snapshotLabel = startSubkey
    End If

    Select Case UCase$(Trim$(ModuleWinRegIni.DWH_DBMS_TYPE))
        Case "EXCEL"
            Set sql = New ExcelDriver
        Case "ACCDB"
            Set sql = New AccDBDriver
        Case Else
            Set sql = New SQLDriver
    End Select

    sql.CommitBatchSize = ModuleWinRegIni.DwhBatchSize

    sql.Connect ModuleWinRegIni.DWH_CONN_STRING, _
        Log, _
        ipnt, _
        snapshotLabel, _
        Environ(ModuleWinRegIni.OS_ENV_COMPUTER) & "\" & Environ(ModuleWinRegIni.OS_ENV_USERNAME), _
        ModuleWinRegIni.GetOSVersion()

    WinKernelAPI.ModuleWinKernelAPI.SetSleepPrevention True

    Set OnProf = WinKernelAPI.ModuleWinKernelAPI.CreatePerfProfiler()
    OnProf.Setup pmMaxCount
    OnProf.RegisterMetric pmRecursiveScan, "RecursiveSQLScan (полный)"
    OnProf.RegisterMetric pmOpenKey, "API_OpenKey"
    OnProf.RegisterMetric pmQueryInfo, "RegQueryInfoKeyW"
    OnProf.RegisterMetric pmEnumValPass1, "API_EnumValueW (Случай 1)"
    OnProf.RegisterMetric pmEnumValPass2, "API_EnumValueW (Случай 2)"
    OnProf.RegisterMetric pmGetSubKey, "API_GetSubKeyName"
    OnProf.RegisterMetric pmSqlInsertKey, "SQL.InsertKey"
    OnProf.RegisterMetric pmSqlValNoLob, "SQL.InsertValue (без LOB)"
    OnProf.RegisterMetric pmSqlValWithLob, "SQL.InsertValue (с LOB)"
    OnProf.RegisterMetric pmArrayMath, "Математика векторов Nmm"

    Call InitHexTable
    Call EnsureWorkBuffers

    If hKeyRoot <> 0 Then

        Dim rootNameShort As String
        Select Case hKeyRoot
            Case WinRegAPI.HKCR: rootNameShort = "HKCR"
            Case WinRegAPI.HKCU: rootNameShort = "HKCU"
            Case WinRegAPI.HKLM: rootNameShort = "HKLM"
            Case WinRegAPI.HKU:  rootNameShort = "HKU"
            Case WinRegAPI.HKCC: rootNameShort = "HKCC"
            Case Else:           rootNameShort = "HKLM"
        End Select

        Call RunSingleRootScan(hKeyRoot, rootNameShort, startSubkey, baseNums)

    ElseIf IsArray(branchList) Or Len(Trim$(CStr(branchList))) > 0 Then

        Dim items() As String
        Dim itemCnt As Long: itemCnt = 0

        If IsArray(branchList) Then
            Dim vEl As Variant
            For Each vEl In branchList
                If Len(Trim$(CStr(vEl))) > 0 Then
                    ReDim Preserve items(0 To itemCnt)
                    items(itemCnt) = Trim$(CStr(vEl))
                    itemCnt = itemCnt + 1
                End If
            Next vEl
        Else
            Dim rawArr() As String: rawArr = Split(CStr(branchList), ";")
            Dim j As Long
            For j = LBound(rawArr) To UBound(rawArr)
                If Len(Trim$(rawArr(j))) > 0 Then
                    ReDim Preserve items(0 To itemCnt)
                    items(itemCnt) = Trim$(rawArr(j))
                    itemCnt = itemCnt + 1
                End If
            Next j
        End If

        Dim bIdx As Long
        For bIdx = 0 To itemCnt - 1
            Dim fullPath As String: fullPath = items(bIdx)
            Dim slashPos As Long: slashPos = InStr(1, fullPath, "\")
            Dim hiveToken As String, subPathToken As String
            If slashPos > 0 Then
                hiveToken = UCase$(Left$(fullPath, slashPos - 1))
                subPathToken = Mid$(fullPath, slashPos + 1)
            Else
                hiveToken = UCase$(fullPath)
                subPathToken = ""
            End If

            Dim bHKey As LongPtr, bShort As String
            Select Case hiveToken
                Case "HKCR", "HKEY_CLASSES_ROOT":   bHKey = WinRegAPI.HKCR: bShort = "HKCR"
                Case "HKCU", "HKEY_CURRENT_USER":   bHKey = WinRegAPI.HKCU: bShort = "HKCU"
                Case "HKLM", "HKEY_LOCAL_MACHINE":  bHKey = WinRegAPI.HKLM: bShort = "HKLM"
                Case "HKU", "HKEY_USERS":           bHKey = WinRegAPI.HKU:  bShort = "HKU"
                Case "HKCC", "HKEY_CURRENT_CONFIG": bHKey = WinRegAPI.HKCC: bShort = "HKCC"
                Case Else:                          bHKey = WinRegAPI.HKLM: bShort = "HKLM"
            End Select
            Log.WriteLog "[" & LMsg("BRANCH ", "ВЕТКА ") & (bIdx + 1) & "/" & itemCnt & "] " & _
                LMsg("Starting scan: ", "Запуск сканирования: ") & bShort & IIf(Len(subPathToken) > 0, "\" & subPathToken, "")

            Call RunSingleRootScan(bHKey, bShort, subPathToken, CStr(bIdx + 1))
        Next bIdx

    Else

        Dim rootsHKey(1 To 5) As LongPtr
        Dim rootsName(1 To 5) As String

        rootsHKey(1) = WinRegAPI.HKCR: rootsName(1) = "HKCR"
        rootsHKey(2) = WinRegAPI.HKCU: rootsName(2) = "HKCU"
        rootsHKey(3) = WinRegAPI.HKLM: rootsName(3) = "HKLM"
        rootsHKey(4) = WinRegAPI.HKU:  rootsName(4) = "HKU"
        rootsHKey(5) = WinRegAPI.HKCC: rootsName(5) = "HKCC"

        Dim rIdx As Integer
        For rIdx = 1 To 5
            Log.WriteLog "[" & LMsg("HIVE ", "КУСТ ") & rIdx & "/5] " & _
                LMsg("Starting root hive scan: ", "Запуск сканирования корневого раздела: ") & rootsName(rIdx)
            Call RunSingleRootScan(rootsHKey(rIdx), rootsName(rIdx), "", CStr(rIdx))
        Next rIdx
    End If

    If Not OnProf Is Nothing Then
        OnProf.WriteReport Log, LMsg("ON-ENGINE PERFORMANCE PROFILE (QPC)", "ПРОФИЛЬ ПРОИЗВОДИТЕЛЬНОСТИ ON-ДВИЖКА (QPC)")

    End If

    sql.CommitFinal
    sql.Disconnect
    Dim elSec As Double
    elSec = WinRegPgm.ModuleWinRegPgm.CalcElapsedSeconds(startTime)
    Log.WriteLog "[" & LMsg("FINISH V3 ONLINE", "ФИНИШ V3 ONLINE") & "] " & _
        LMsg("Scenario completed successfully in ", "Сценарий выполнен успешно за ") & _
        WinRegPgm.ModuleWinRegPgm.FormatElapsedTime(elSec)

    WinKernelAPI.ModuleWinKernelAPI.SetSleepPrevention False
    ModuleWinRegIni.DWH_DBMS_TYPE = "ORACLE"
    If Not Log Is Nothing Then Log.CloseLog
    Exit Sub

Err_Init:
    Dim errDesc As String
    Dim errNum As Long
    errNum = Err.Number
    errDesc = Err.Description

    On Error Resume Next
    If Not Log Is Nothing Then
        Log.WriteLog "[" & LMsg("CRIT V3 ONLINE", "КРИТ V3 ONLINE") & "] " & _
            LMsg("Fatal error: ", "Фатальный сбой: ") & errDesc, True

        If Not OnProf Is Nothing Then
            OnProf.WriteReport Log, LMsg("ON-ENGINE PERFORMANCE PROFILE (QPC)", "ПРОФИЛЬ ПРОИЗВОДИТЕЛЬНОСТИ ON-ДВИЖКА (QPC)")
        End If

    End If

    If Not sql Is Nothing Then sql.Disconnect
    On Error GoTo 0

    WinKernelAPI.ModuleWinKernelAPI.SetSleepPrevention False
    ModuleWinRegIni.DWH_DBMS_TYPE = "ORACLE"
    If Not Log Is Nothing Then Log.CloseLog

    Err.Raise errNum, , errDesc
End Sub

Public Sub RecursiveSQLScan(ByVal hKeyParent As LongPtr, ByVal subKeyPath As String, ByVal currentLvl As Long)
    Dim tProcStart As Currency, tProcEnd As Currency
    Dim tOpStart As Currency, tOpEnd As Currency
    tProcStart = OnProf.NowTicks

    Dim clearIdx As Long
    For clearIdx = currentLvl To 15
        pathKeys(clearIdx) = ""
    Next clearIdx

    Dim sUpperPath As String
    sUpperPath = UCase$(subKeyPath)

    If InStr(1, sUpperPath, "VREGISTRY") > 0 Or _
        InStr(1, sUpperPath, "\CLICKTORUN\REGISTRY") > 0 Or _
        InStr(1, sUpperPath, "\X64REGISTRY") > 0 Or _
        InStr(1, sUpperPath, "_CORE\CREATE\SOFTWARE") > 0 Or _
        InStr(1, sUpperPath, "_CORE\DELETE\SOFTWARE") > 0 Or _
        InStr(1, sUpperPath, "APPVMACHINEREGISTRYSTORE") > 0 Or _
        InStr(1, sUpperPath, "\REGISTRY\") > 0 Then
    tProcEnd = OnProf.NowTicks
    OnProf.AddTicks pmRecursiveScan, tProcStart, tProcEnd
    Exit Sub
End If

If currentLvl > ModuleWinRegIni.MaxCurrentLevel Then
    Dim buildPath As String, k As Integer
    buildPath = ""
    For k = 1 To currentLvl - 1
        If pathKeys(k) <> "" Then buildPath = buildPath & pathKeys(k) & "\"
    Next k
    Log.WriteLog "[WARN V3] " & LMsg( _
        "Nesting depth limit reached (LVL=" & currentLvl & "). Branch truncated: " & buildPath, _
        "Достигнут лимит вложенности (LVL=" & currentLvl & "). Срезана ветка: " & buildPath), True

    tProcEnd = OnProf.NowTicks
    OnProf.AddTicks pmRecursiveScan, tProcStart, tProcEnd

    Exit Sub
End If

Dim lResult As Long
Dim hKeyCurrent As LongPtr
Dim dwIndex As Long
Dim valName As String
Dim nameLen As Long
Dim valType As Long

Dim dataLen As Long

Dim currentFolderName As String
Dim thisNodeIKey As Long

Dim nsk As Variant: nsk = Null
Dim nvl As Variant: nvl = Null

Dim fullRegPath As String
fullRegPath = pathKeys(1) & IIf(Len(subKeyPath) > 0, "\" & subKeyPath, "")

Dim lockWarning As String
If WinLockPgm.ModuleWinLockPgm.PreCheckRegistryLock(fullRegPath, lockWarning) Then
    If Not Log Is Nothing Then Log.WriteLog lockWarning
    tProcEnd = OnProf.NowTicks
    OnProf.AddTicks pmRecursiveScan, tProcStart, tProcEnd
    Exit Sub
End If

tOpStart = OnProf.NowTicks
lResult = WinRegAPI.API_OpenKey(hKeyParent, subKeyPath, 0, WinRegAPI.KEY_READ, hKeyCurrent)
tOpEnd = OnProf.NowTicks
OnProf.AddTicks pmOpenKey, tOpStart, tOpEnd

If lResult <> 0 Then
    If Not Log Is Nothing Then
        Log.WriteLog WinLockPgm.ModuleWinLockPgm.FormatRegistryAccessError(fullRegPath, lResult)
    End If
    tProcEnd = OnProf.NowTicks
    OnProf.AddTicks pmRecursiveScan, tProcStart, tProcEnd
    Exit Sub
End If

nsk = Null
nvl = Null

Dim qInfoLockMsg As String
If WinLockPgm.ModuleWinLockPgm.PreCheckQueryInfoLock(fullRegPath, qInfoLockMsg) Then
    If Not Log Is Nothing Then Log.WriteLog qInfoLockMsg, False
Else
    Dim rawNsk As Long, rawNvl As Long
    Dim dummy1 As Long, dummy2 As Long
    tOpStart = OnProf.NowTicks
    lResult = WinRegAPI.RegQueryInfoKeyW(hKeyCurrent, 0, 0, 0, rawNsk, dummy1, 0, rawNvl, 0, 0, 0, 0)
    tOpEnd = OnProf.NowTicks
    OnProf.AddTicks pmQueryInfo, tOpStart, tOpEnd

    If lResult = 0 Then
        nsk = rawNsk
        nvl = rawNvl
    End If
End If

tOpStart = OnProf.NowTicks

Dim pos As Long
pos = InStrRev(subKeyPath, "\")
currentFolderName = Mid$(subKeyPath, pos + 1)

Dim pathParts() As String
Dim idx As Integer
Dim i As Integer, j As Integer
Dim fullPathStr As String

If subKeyPath = "" Then
    fullPathStr = GlobalRootStr
Else
    fullPathStr = GlobalRootStr & "\" & subKeyPath
End If

pathParts = Split(fullPathStr, "\")

currentLvl = UBound(pathParts) - LBound(pathParts) + 1
If currentLvl > ModuleWinRegIni.MaxLvl Then currentLvl = ModuleWinRegIni.MaxLvl

For idx = 1 To 15: pathKeys(idx) = "": Next idx

    For idx = LBound(pathParts) To UBound(pathParts)
        If (idx + 1) <= ModuleWinRegIni.MaxLvl Then
            pathKeys(idx + 1) = pathParts(idx)
        End If
    Next idx

    currentFolderName = pathParts(UBound(pathParts))

    currentIKey = currentIKey + 1
    thisNodeIKey = currentIKey

    Static lastPathKeys(1 To 15) As String
    Static staticCounters(1 To 15) As Long

    If thisNodeIKey = 1 Then
        For i = 1 To ModuleWinRegIni.MaxLvl
            staticCounters(i) = 0
            lastPathKeys(i) = ""
        Next i
    End If

    For i = 1 To ModuleWinRegIni.MaxLvl
        If i <= GlobalBaseLvlCount Then

            levelCounters(i) = StaticBaseNums(i)
            staticCounters(i) = StaticBaseNums(i)
            lastPathKeys(i) = pathKeys(i)
        Else
            If i <= currentLvl Then

                If pathKeys(i) <> lastPathKeys(i) Or lastPathKeys(i) = "" Then
                    staticCounters(i) = staticCounters(i) + 1

                    For j = (i + 1) To ModuleWinRegIni.MaxLvl
                        staticCounters(j) = 0
                        lastPathKeys(j) = ""
                    Next j
                End If
                levelCounters(i) = staticCounters(i)
            Else
                levelCounters(i) = 0
                staticCounters(i) = 0
                lastPathKeys(i) = ""
            End If
        End If

        pathNums(i) = levelCounters(i)

    Next i

    For idx = 1 To ModuleWinRegIni.MaxLvl
        lastPathKeys(idx) = pathKeys(idx)
    Next idx

    pathNums(currentLvl) = levelCounters(currentLvl)

    tOpEnd = OnProf.NowTicks
    OnProf.AddTicks pmArrayMath, tOpStart, tOpEnd

    sql.CurrentPathSnapshot = subKeyPath

    tOpStart = OnProf.NowTicks

    sql.InsertKey thisNodeIKey, currentLvl, nsk, nvl, pathNums, pathKeys
    tOpEnd = OnProf.NowTicks
    OnProf.AddTicks pmSqlInsertKey, tOpStart, tOpEnd

    currentIVal = 0
    dwIndex = 0
    Do

        nameLen = 16383
        valType = 0
        dataLen = gOutBufSize

        tOpStart = OnProf.NowTicks
        lResult = WinRegAPI.API_EnumValueW(hKeyCurrent, dwIndex, gValNameBuf, nameLen, 0, _
            valType, gOutBuffer(0), dataLen)

        tOpEnd = OnProf.NowTicks
        OnProf.AddTicks pmEnumValPass1, tOpStart, tOpEnd

        If lResult = 259 Then
            Exit Do

        ElseIf lResult = 234 Then
            gOutBufSize = dataLen + 1024
            ReDim gOutBuffer(0 To gOutBufSize - 1)
            dataLen = gOutBufSize
            nameLen = 16383

            tOpStart = OnProf.NowTicks
            lResult = WinRegAPI.API_EnumValueW(hKeyCurrent, dwIndex, gValNameBuf, nameLen, 0, _
                valType, gOutBuffer(0), dataLen)

            tOpEnd = OnProf.NowTicks
            OnProf.AddTicks pmEnumValPass2, tOpStart, tOpEnd
        End If

        If lResult <> 0 Then
            Log.WriteLog "[API WARNING] " & LMsg( _
                "Failed to read value at index " & dwIndex & ", Code: " & lResult, _
                "Сбой чтения параметра на индексе " & dwIndex & ", Код: " & lResult) & _
                " (" & WinRegAPI.GetAPIErrorName(lResult) & ")" & _
                " | BufNameLen=" & Len(gValNameBuf) & ", nameLen=" & nameLen & _
                ", dataLen=" & dataLen & ", gOutBufSize=" & gOutBufSize, False

            Exit Do
        End If

        currentIVal = currentIVal + 1
        valName = Left$(gValNameBuf, nameLen)

        If valName = "" Then
            valName = "@"
        End If

        Dim sValue As String: sValue = ""
        Dim largeValue As String: largeValue = ""

        If dataLen > 0 Then
            Select Case valType
                Case 1, 2
                    Dim textBuffer As String

                    textBuffer = LeftB$(gOutBuffer, dataLen)
                    Dim nullPos As Long
                    nullPos = InStr(textBuffer, Chr$(0))

                    If nullPos > 1 Then
                        textBuffer = Left$(textBuffer, nullPos - 1)
                    ElseIf nullPos = 1 Then
                        textBuffer = ""
                    End If

                    If LenB(textBuffer) <= 4000 Then
                        sValue = textBuffer
                        largeValue = ""
                    Else
                        sValue = Left$(textBuffer, 1000)
                        largeValue = textBuffer
                    End If

                Case 7
                    Dim resultBuffer As String
                    Dim cleanBuffer As String

                    sValue = ""
                    largeValue = ""

                    resultBuffer = LeftB$(gOutBuffer, dataLen)

                    resultBuffer = Replace(resultBuffer, vbCr & vbCr, "")
                    cleanBuffer = Replace(resultBuffer, Chr$(0), " ")
                    cleanBuffer = Trim$(cleanBuffer)

                    Dim cleanLen As Long
                    cleanLen = Len(cleanBuffer)

                    If cleanLen > 0 Then
                        If cleanLen <= 4000 Then
                            sValue = cleanBuffer
                        Else
                            sValue = Left$(cleanBuffer, 1000)
                            largeValue = cleanBuffer
                        End If
                    End If

                Case 4
                    Dim dwordBytes(0 To 3) As Byte
                    Dim dwSigned As Long
                    If dataLen >= 4 Then
                        dwordBytes(0) = gOutBuffer(0)
                        dwordBytes(1) = gOutBuffer(1)
                        dwordBytes(2) = gOutBuffer(2)
                        dwordBytes(3) = gOutBuffer(3)
                        dwSigned = WinKernelAPI.CastBytesToLong(dwordBytes)
                        If dwSigned < 0 Then
                            sValue = CStr(dwSigned)

                        Else
                            sValue = CStr(dwSigned)
                        End If
                    Else
                        sValue = "0"
                    End If
                    largeValue = ""

                Case Else
                    Dim hexBuffer As String
                    hexBuffer = String$(dataLen * 2, 0)
                    Dim bIdx As Long

                    For bIdx = 0 To dataLen - 1
                        Mid$(hexBuffer, (bIdx * 2) + 1, 2) = HexTable(gOutBuffer(bIdx))
                    Next bIdx

                    If Len(hexBuffer) <= 4000 Then
                        sValue = hexBuffer
                        largeValue = ""
                    Else
                        largeValue = hexBuffer
                        sValue = Left$(hexBuffer, 1000)
                    End If

            End Select
        End If

        tOpStart = OnProf.NowTicks

        sql.InsertValue currentIVal, thisNodeIKey, valName, valType, sValue, largeValue
        tOpEnd = OnProf.NowTicks
        If Len(largeValue) > 0 Then
            OnProf.AddTicks pmSqlValWithLob, tOpStart, tOpEnd
        Else
            OnProf.AddTicks pmSqlValNoLob, tOpStart, tOpEnd
        End If

Next_Param:
        dwIndex = dwIndex + 1
    Loop

    If Not IsNull(nvl) Then
        If currentIVal <> CLng(nvl) Then
            Log.WriteLog "[API WARNING] " & LMsg( _
                "Key " & thisNodeIKey & " value count mismatch! Expected: " & nvl & ", Actual: " & currentIVal & " [Node: " & subKeyPath & "]", _
                "Ветка " & thisNodeIKey & " выдала расхождение! План: " & nvl & ", Факт: " & currentIVal & " [Узел: " & subKeyPath & "]"), False
        End If
    End If

    dwIndex = 0
    Dim childName As String
    Dim childLen As Long

    Do
        childLen = 256

        tOpStart = OnProf.NowTicks
        lResult = WinRegAPI.API_GetSubKeyName(hKeyCurrent, dwIndex, gChildNameBuf, childLen, 0&, 0&, 0&, 0&)
        tOpEnd = OnProf.NowTicks
        OnProf.AddTicks pmGetSubKey, tOpStart, tOpEnd

        If lResult = 0 Then
            childName = Left$(gChildNameBuf, childLen)

            pathNums(currentLvl) = dwIndex + 1
            levelCounters(currentLvl) = dwIndex + 1

            Dim nextSubPath As String
            If subKeyPath = "" Then
            nextSubPath = childName
        Else
        nextSubPath = subKeyPath & "\" & childName
    End If
    Call RecursiveSQLScan(hKeyParent, nextSubPath, currentLvl + 1)

    dwIndex = dwIndex + 1
Else
    Exit Do
End If
Loop

WinRegAPI.API_CloseKey hKeyCurrent

tProcEnd = OnProf.NowTicks
OnProf.AddTicks pmRecursiveScan, tProcStart, tProcEnd

End Sub
Private Sub InitHexTable()
    If IsHexTableReady Then Exit Sub
    Dim i As Long
    For i = 0 To 255
        HexTable(i) = Right$("0" & LCase$(Hex$(i)), 2)
    Next i
    IsHexTableReady = True
End Sub
Private Sub EnsureWorkBuffers()

    If Len(gValNameBuf) < 16383 Then
        gValNameBuf = String$(16383, 0)
    End If
    If Len(gChildNameBuf) < 256 Then
        gChildNameBuf = String$(256, 0)
    End If
    If gOutBufSize < 1048576 Then
        gOutBufSize = 1048576
        ReDim gOutBuffer(0 To gOutBufSize - 1)
    End If
End Sub

Public Sub RegFtoSQL(ByVal ipnt As Integer, _
        Optional ByVal hKeyRoot As LongPtr = 0, _
        Optional ByVal startSubkey As String = "", _
        Optional ByVal jobLabel As String = "", _
        Optional ByVal filePath As String = "", _
        Optional ByVal baseNums As String = "", _
        Optional ByRef activeLogger As MsgLogger = Nothing)

    Dim startTime As Double
    startTime = Timer

    Set Log = activeLogger
    Log.WriteLog "[" & LMsg("START RegFtoSQL", "СТАРТ RegFtoSQL") & "] " & _
        LMsg("Session registration. Base indices: ", "Регистрация сессии. Базовые индексы: ") & baseNums
    WinKernelAPI.ModuleWinKernelAPI.SetSleepPrevention True

    Dim j As Integer
    For j = 1 To 15
        pathKeys(j) = ""
        pathNums(j) = 0
        levelCounters(j) = 0
    Next j

    currentIKey = 0
    currentIVal = 0
    Select Case UCase$(Trim$(ModuleWinRegIni.DWH_DBMS_TYPE))
        Case "EXCEL"
            Set sql = New ExcelDriver
        Case "ACCDB"
            Set sql = New AccDBDriver
        Case Else
            Set sql = New SQLDriver
    End Select

    sql.CommitBatchSize = ModuleWinRegIni.DwhBatchSize

    sql.Connect ModuleWinRegIni.DWH_CONN_STRING, _
        Log, _
        ipnt, _
        startSubkey, _
        Environ(ModuleWinRegIni.OS_ENV_COMPUTER) & "\" & Environ(ModuleWinRegIni.OS_ENV_USERNAME), _
        ModuleWinRegIni.GetOSVersion()

    Call WinRegPgm.RegFtoSQL.ParseRegFileToSQL(filePath, CLng(ipnt), hKeyRoot, startSubkey, jobLabel, baseNums, Log, sql)

    sql.CommitFinal
    sql.Disconnect
    Dim elSec As Double
    elSec = WinRegPgm.ModuleWinRegPgm.CalcElapsedSeconds(startTime)
    Log.WriteLog "[ФИНИШ V3 ONLINE] Сценарий выполнен успешно за " & WinRegPgm.ModuleWinRegPgm.FormatElapsedTime(elSec)

    WinKernelAPI.ModuleWinKernelAPI.SetSleepPrevention False
    ModuleWinRegIni.DWH_DBMS_TYPE = "ORACLE"
    If Not Log Is Nothing Then Log.CloseLog
    Exit Sub

Err_Init:
    Dim errNum As Long: errNum = Err.Number
    Dim errDesc As String: errDesc = Err.Description

    On Error Resume Next
    If Not Log Is Nothing Then Log.WriteLog "[" & LMsg("CRIT RegFtoSQL", "КРИТ RegFtoSQL") & "] " & _
        LMsg("Fatal error: ", "Фатальный сбой: ") & errDesc, True

    If Not sql Is Nothing Then sql.Disconnect
    On Error GoTo 0

    WinKernelAPI.ModuleWinKernelAPI.SetSleepPrevention False
    ModuleWinRegIni.DWH_DBMS_TYPE = "ORACLE"
    If Not Log Is Nothing Then Log.CloseLog

    Err.Raise errNum, , errDesc
End Sub

Private Sub RunSingleRootScan(ByVal hKeyRoot As LongPtr, _
        ByVal rootNameShort As String, _
        ByVal startSubkey As String, _
        ByVal baseNums As String)
    Dim j As Integer

    For j = 1 To 15
        pathKeys(j) = ""
        pathNums(j) = 0
        levelCounters(j) = 0
        prevPathKeys(j) = ""
        StaticBaseNums(j) = 0
        lastPathKeys(j) = ""
        staticCounters(j) = 0
    Next j

    GlobalRootStr = rootNameShort
    pathKeys(1) = GlobalRootStr

    Dim baseLvlCount As Long
    baseLvlCount = 0
    If Trim$(baseNums) <> "" Then
        Dim baseParts() As String
        baseParts = Split(baseNums, ".")
        baseLvlCount = UBound(baseParts) - LBound(baseParts) + 1

        For j = 1 To baseLvlCount
            If j <= ModuleWinRegIni.MaxLvl Then
                levelCounters(j) = CLng(baseParts(j - 1))
                pathNums(j) = levelCounters(j)
                StaticBaseNums(j) = levelCounters(j)
            End If
        Next j
    End If
    GlobalBaseLvlCount = baseLvlCount

    If pathNums(1) = 0 Then
        levelCounters(1) = 1
        pathNums(1) = 1
        StaticBaseNums(1) = 1
        If GlobalBaseLvlCount = 0 Then GlobalBaseLvlCount = 1
    End If

    Dim nextLvl As Integer
nextLvl = 2

If startSubkey <> "" Then
    Dim parts() As String
    Dim partIdx As Long
    parts = Split(startSubkey, "\")
    For partIdx = LBound(parts) To UBound(parts)
        If parts(partIdx) <> "" Then
            pathKeys(nextLvl) = parts(partIdx)
            If pathNums(nextLvl) = 0 Then
                levelCounters(nextLvl) = 1
                pathNums(nextLvl) = 1
            End If
        nextLvl = nextLvl + 1
    End If
Next partIdx
Else
nextLvl = 1
End If

Log.WriteLog "[" & LMsg("RLS V3 ONLINE", "РЛС V3 ONLINE") & "] " & _
    LMsg("Entering recursion: ", "Вход в рекурсию: ") & rootNameShort & _
    IIf(startSubkey = "", "", "\" & startSubkey) & " (" & LMsg("Mask: ", "Маска: ") & baseNums & ")"

Call RecursiveSQLScan(hKeyRoot, startSubkey, nextLvl)
End Sub

