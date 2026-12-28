Attribute VB_Name = "LLCore"
' @GITHUB_EXPORT

Option Explicit

Private Const REGF_SIGNATURE As Long = &H66676572
Private Const HBIN_START_OFFSET As Long = &H1000&

Private Const NK_SIG As Integer = &H6B6E
Private Const VK_SIG As Integer = &H6B76
Private Const LF_SIG As Integer = &H666C
Private Const LH_SIG As Integer = &H686C
Private Const LI_SIG As Integer = &H696C
Private Const RI_SIG As Integer = &H6972
Private Const DB_SIG As Integer = &H6264

Private Const REG_NONE As Long = 0&
Private Const REG_SZ As Long = 1&
Private Const REG_EXPAND_SZ As Long = 2&
Private Const REG_BINARY As Long = 3&
Private Const REG_DWORD As Long = 4&
Private Const REG_DWORD_BIG_ENDIAN As Long = 5&
Private Const REG_LINK As Long = 6&
Private Const REG_MULTI_SZ As Long = 7&
Private Const REG_RESOURCE_LIST As Long = 8&
Private Const REG_FULL_RESOURCE_DESCRIPTOR As Long = 9&
Private Const REG_RESOURCE_REQUIREMENTS_LIST As Long = 10&
Private Const REG_QWORD As Long = 11&

Private m_Hive() As Byte
Private m_HiveLen As Long
Private m_Drv As DWHDriver
Private m_Log As MsgLogger
Private m_Prof As WinKernelAPI.PerfProfiler

Private Const P_LOAD_FILE As Long = 1
Private Const P_PARSE_NK As Long = 2
Private Const P_PARSE_VK As Long = 3

Public Sub LLtoDWH( _
    ByVal ipnt As Long, _
    ByVal hiveFilePath As String, _
    Optional ByVal mountRootPath As String = "", _
    Optional ByVal jobDD As Object = Nothing, _
    Optional ByVal customTitle As String = "")

    Dim tStart As Double: tStart = Timer
    ModuleWinRegIni.InitExcelDefaultPaths
    ModuleWinRegIni.InitAccDBDefaultPaths

    Set m_Log = New MsgLogger
    m_Log.Setup 3, "Logs\LLtoDWH_IPNT" & CStr(ipnt) & "_" & Format$(Now, "yyyymmdd_hhnnss") & ".log"

    Set m_Prof = WinKernelAPI.ModuleWinKernelAPI.CreatePerfProfiler()
    m_Prof.Setup 3
    m_Prof.RegisterMetric P_LOAD_FILE, "LL LoadHiveBinaryFile"
    m_Prof.RegisterMetric P_PARSE_NK, "LL ParseKeyNodes (nk)"
    m_Prof.RegisterMetric P_PARSE_VK, "LL ParseValueNodes (vk)"

    Set m_Drv = New DWHDriver
    Erase m_Hive
    m_HiveLen = 0

    On Error GoTo ErrHandler

    Dim rawFiles() As String: rawFiles = Split(Trim$(hiveFilePath), ";")
    Dim rawMounts() As String
    Dim hasMounts As Boolean: hasMounts = (Len(Trim$(mountRootPath)) > 0)
    If hasMounts Then rawMounts = Split(Trim$(mountRootPath), ";")

    Dim files() As String, mounts() As String
    Dim fileCount As Long: fileCount = 0
    Dim i As Long, oneFile As String, oneMount As String

    For i = LBound(rawFiles) To UBound(rawFiles)
        oneFile = Trim$(rawFiles(i))
        If Len(oneFile) > 0 Then
            oneMount = ""
            If hasMounts Then
                If i <= UBound(rawMounts) Then
                    oneMount = Trim$(rawMounts(i))
                ElseIf UBound(rawMounts) = 0 Then
                    oneMount = Trim$(rawMounts(0))
                End If
            End If
            ReDim Preserve files(0 To fileCount)
            ReDim Preserve mounts(0 To fileCount)
            files(fileCount) = oneFile
            mounts(fileCount) = oneMount
            fileCount = fileCount + 1
        End If
    Next i

    If fileCount = 0 Then
        Err.Raise vbObjectError + 781, "LLCore.LLtoDWH", _
            "[WRG-LL-001] " & LMsg("Empty hive file list.", "Пустой список файлов кустов.")
    End If

    Dim joinedFiles As String: joinedFiles = Join(files, ";")
    m_Log.WriteLog "[" & LMsg("START LLtoDWH", "СТАРТ LLtoDWH") & "] " & _
        LMsg("Offline binary hive scan IPNT=" & ipnt & " | Files (" & fileCount & "): ", _
             "Оффлайн-сканирование бинарных кустов IPNT=" & ipnt & " | Файлов (" & fileCount & "): ") & joinedFiles

    Dim effectiveTitle As String
    If Len(Trim$(customTitle)) > 0 Then
        effectiveTitle = customTitle
    Else
        effectiveTitle = "LL Offline Hive: " & joinedFiles
    End If

    m_Drv.Connect ipnt, m_Log, jobDD, effectiveTitle

    For i = 0 To fileCount - 1
        ParseSingleHiveIntoCurrentDriver files(i), mounts(i)
    Next i

    m_Drv.Disconnect 0

    Dim elSec As Double: elSec = ModuleWinRegPgm.CalcElapsedSeconds(tStart)
    m_Log.WriteLog "[" & LMsg("FINISH LLtoDWH", "ФИНИШ LLtoDWH") & "] " & _
        LMsg("Offline hive extraction completed in ", "Оффлайн-извлечение кустов завершено за ") & _
        ModuleWinRegPgm.FormatElapsedTime(elSec)

    m_Prof.WriteReport m_Log, LMsg("LL ENGINE PERFORMANCE PROFILE (QPC)", "ПРОФИЛЬ ПРОИЗВОДИТЕЛЬНОСТИ LL-ДВИЖКА (QPC)"), ModuleWinRegIni.DWH_LANG

    Erase m_Hive
    Set m_Prof = Nothing
    Set m_Drv = Nothing
    Set m_Log = Nothing
    Exit Sub

ErrHandler:
    Dim errDesc As String: errDesc = Err.Number & " - " & Err.Description
    If Not m_Log Is Nothing Then
        m_Log.WriteLog "[" & LMsg("CRIT LLtoDWH", "КРИТ LLtoDWH") & "] " & _
            LMsg("Fatal error: ", "Фатальный сбой: ") & errDesc, True
    End If
    On Error Resume Next
    If Not m_Drv Is Nothing Then m_Drv.Disconnect 8
    Erase m_Hive
    Set m_Prof = Nothing
    Set m_Drv = Nothing
    Set m_Log = Nothing
    Err.Raise vbObjectError + 780, "LLCore.LLtoDWH", errDesc
End Sub

Private Sub ParseSingleHiveIntoCurrentDriver( _
    ByVal hiveFile As String, _
    ByVal mountRoot As String)

    Erase m_Hive
    m_HiveLen = 0

    m_Prof.StartOp P_LOAD_FILE
    LoadHiveFileToMemory hiveFile
    m_Prof.EndOp P_LOAD_FILE

    If m_HiveLen < HBIN_START_OFFSET + 32 Then
        Err.Raise vbObjectError + 781, "LLCore.LLtoDWH", _
            "[WRG-LL-001] " & LMsg("Hive file is too small or truncated: ", "Файл куста слишком мал или обрезан: ") & m_HiveLen & " bytes"
    End If

    If ReadInt32(0&) <> REGF_SIGNATURE Then
        Err.Raise vbObjectError + 782, "LLCore.LLtoDWH", _
            "[WRG-LL-002] " & LMsg("Invalid 'regf' signature in file: ", "Неверная сигнатура 'regf' в файле: ") & hiveFile
    End If

    Dim rootCellOffset As Long
    rootCellOffset = ReadInt32(&H24&)

    Dim startLvl As Long: startLvl = 0
    If Len(Trim$(mountRoot)) > 0 Then
        Dim segs() As String: segs = Split(Trim$(mountRoot), "\")
        Dim sIdx As Long
        For sIdx = LBound(segs) To UBound(segs)
            If Len(Trim$(segs(sIdx))) > 0 Then
                startLvl = startLvl + 1
                m_Drv.WriteKey startLvl, Trim$(segs(sIdx))
            End If
        Next sIdx
    End If

    ParseNkCell rootCellOffset, startLvl, True
End Sub

Private Sub LoadHiveFileToMemory(ByVal filePath As String)
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(filePath) Then
        Set fso = Nothing
        Err.Raise vbObjectError + 783, "LLCore.LoadHiveFileToMemory", _
            "[WRG-LL-003] " & LMsg("Hive file not found: ", "Файл куста реестра не найден: ") & filePath
    End If
    Set fso = Nothing

    Dim ff As Integer: ff = FreeFile
    Open filePath For Binary Access Read Shared As #ff
    m_HiveLen = LOF(ff)
    If m_HiveLen > 0 Then
        ReDim m_Hive(0 To m_HiveLen - 1)
        Get #ff, 1, m_Hive
    End If
    Close #ff

    m_Log.WriteLog "[WRG-LL-004] " & LMsg( _
        "Loaded binary hive into RAM: " & Format$(m_HiveLen, "#,##0") & " bytes", _
        "Бинарный куст загружен в ОЗУ: " & Format$(m_HiveLen, "#,##0") & " байт")
End Sub
Private Sub ParseNkCell(ByVal cellOffset As Long, ByVal parentLvl As Long, Optional ByVal isRootHiveNode As Boolean = False)
    If cellOffset < 0 Then Exit Sub

    Dim filePos As Long: filePos = HBIN_START_OFFSET + cellOffset
    If filePos < HBIN_START_OFFSET Or filePos + 80 > m_HiveLen Then
        m_Drv.WriteSkip parentLvl + 1, 55, "Corrupt nk offset=" & cellOffset
        Exit Sub
    End If

    m_Prof.StartOp P_PARSE_NK

    Dim rawCellSize As Long: rawCellSize = ReadInt32(filePos)
    Dim absCellSize As Long: absCellSize = Abs(rawCellSize)
    If rawCellSize >= 0 Or filePos + absCellSize > m_HiveLen Then
        m_Prof.EndOp P_PARSE_NK
        m_Drv.WriteSkip parentLvl + 1, 56, "Unallocated or truncated nk cell at offset=" & cellOffset
        Exit Sub
    End If

    Dim recPos As Long: recPos = filePos + 4
    If ReadInt16(recPos) <> NK_SIG Then
        m_Prof.EndOp P_PARSE_NK
        m_Drv.WriteSkip parentLvl + 1, 57, "Invalid nk signature at offset=" & cellOffset
        Exit Sub
    End If

    Dim nkFlags As Long: nkFlags = ReadUInt16(recPos + 2)
    Dim subKeysCnt As Long: subKeysCnt = ReadInt32(recPos + 20)
    Dim subKeysListOff As Long: subKeysListOff = ReadInt32(recPos + 28)
    Dim valuesCnt As Long: valuesCnt = ReadInt32(recPos + 36)
    Dim valuesListOff As Long: valuesListOff = ReadInt32(recPos + 40)
    Dim nameLen As Long: nameLen = ReadUInt16(recPos + 72)

    Dim keyName As String
    If nameLen > 0 And recPos + 76 + nameLen <= filePos + absCellSize Then
        If (nkFlags And &H20&) <> 0 Then
            keyName = DecodeAsciiBytes(recPos + 76, nameLen)
        Else
            keyName = DecodeUtf16Bytes(recPos + 76, nameLen)
        End If
    Else
        keyName = "(UnnamedKey)"
    End If

    m_Prof.EndOp P_PARSE_NK

    Dim curLvl As Long
    If isRootHiveNode And parentLvl > 0 Then

        curLvl = parentLvl
    Else
        curLvl = parentLvl + 1
        m_Drv.WriteKey curLvl, keyName
    End If

    If valuesCnt > 0 And valuesListOff >= 0 Then
        ParseValuesList valuesListOff, valuesCnt, curLvl
    End If

    If subKeysCnt > 0 And subKeysListOff >= 0 Then
        ParseSubKeysList subKeysListOff, curLvl
    End If
End Sub

Private Sub ParseValuesList(ByVal listOffset As Long, ByVal valCount As Long, ByVal keyLvl As Long)
    Dim filePos As Long: filePos = HBIN_START_OFFSET + listOffset
    If filePos < HBIN_START_OFFSET Or filePos + 4 + valCount * 4 > m_HiveLen Then
        m_Drv.WriteSkip keyLvl + 1, 58, "Corrupt values list offset=" & listOffset
        Exit Sub
    End If

    Dim i As Long, vkOff As Long
    For i = 0 To valCount - 1
        vkOff = ReadInt32(filePos + 4 + i * 4)
        If vkOff >= 0 Then
            ParseVkCell vkOff, keyLvl
        End If
    Next i
End Sub

Private Sub ParseVkCell(ByVal vkOffset As Long, ByVal keyLvl As Long)
    Dim filePos As Long: filePos = HBIN_START_OFFSET + vkOffset
    If filePos < HBIN_START_OFFSET Or filePos + 24 > m_HiveLen Then
        m_Drv.WriteSkip keyLvl + 1, 58, "Corrupt vk offset=" & vkOffset
        Exit Sub
    End If

    m_Prof.StartOp P_PARSE_VK

    Dim rawCellSize As Long: rawCellSize = ReadInt32(filePos)
    Dim absCellSize As Long: absCellSize = Abs(rawCellSize)
    If rawCellSize >= 0 Or filePos + absCellSize > m_HiveLen Then
        m_Prof.EndOp P_PARSE_VK
        Exit Sub
    End If

    Dim recPos As Long: recPos = filePos + 4
    If ReadInt16(recPos) <> VK_SIG Then
        m_Prof.EndOp P_PARSE_VK
        Exit Sub
    End If

    Dim nameLen As Long: nameLen = ReadUInt16(recPos + 2)
    Dim rawDataSize As Long: rawDataSize = ReadInt32(recPos + 4)
    Dim dataOff As Long: dataOff = ReadInt32(recPos + 8)
    Dim valType As Long: valType = ReadInt32(recPos + 12)
    Dim vkFlags As Long: vkFlags = ReadUInt16(recPos + 16)

    Dim valName As String
    If nameLen = 0 Then
        valName = "(Default)"
    ElseIf recPos + 20 + nameLen <= filePos + absCellSize Then
        If (vkFlags And &H1&) <> 0 Then
            valName = DecodeAsciiBytes(recPos + 20, nameLen)
        Else
            valName = DecodeUtf16Bytes(recPos + 20, nameLen)
        End If
    Else
        valName = "(CorruptName)"
    End If

    Dim isInline As Boolean: isInline = ((rawDataSize And &H80000000) <> 0)
    Dim actualSize As Long: actualSize = (rawDataSize And &H7FFFFFFF)
    Dim valBytes() As Byte, hasData As Boolean
    hasData = ExtractVkBytes(isInline, actualSize, dataOff, recPos + 8, valBytes)

    m_Prof.EndOp P_PARSE_VK

    If Not hasData Or actualSize = 0 Then
        If IsBinaryRegType(valType) Then
            m_Drv.WriteValue keyLvl, valName, valType, "<EMPTY_BINARY>"
        Else
            m_Drv.WriteValue keyLvl, valName, valType, ""
        End If
        Exit Sub
    End If

    If IsBinaryRegType(valType) Then
        m_Drv.WriteValue keyLvl, valName, valType, "", valBytes
    Else
        Dim strVal As String
        strVal = DecodeRegValueToString(valType, valBytes, actualSize)
        m_Drv.WriteValue keyLvl, valName, valType, strVal
    End If
End Sub

Private Function ExtractVkBytes(ByVal isInline As Boolean, ByVal actualSize As Long, _
                                ByVal dataOff As Long, ByVal inlineFieldPos As Long, _
                                ByRef outBytes() As Byte) As Boolean
    If actualSize <= 0 Then
        ExtractVkBytes = False
        Exit Function
    End If

    Dim i As Long
    If isInline Then
        If actualSize > 4 Then actualSize = 4
        ReDim outBytes(0 To actualSize - 1)
        For i = 0 To actualSize - 1
            outBytes(i) = m_Hive(inlineFieldPos + i)
        Next i
        ExtractVkBytes = True
        Exit Function
    End If

    If dataOff < 0 Then Exit Function
    Dim cellPos As Long: cellPos = HBIN_START_OFFSET + dataOff
    If cellPos < HBIN_START_OFFSET Or cellPos + 8 > m_HiveLen Then Exit Function

    Dim cellSize As Long: cellSize = Abs(ReadInt32(cellPos))
    Dim recPos As Long: recPos = cellPos + 4

    If actualSize > 16344 And ReadInt16(recPos) = DB_SIG Then
        Dim segCount As Long: segCount = ReadUInt16(recPos + 2)
        Dim segListOff As Long: segListOff = ReadInt32(recPos + 4)
        ExtractVkBytes = AssembleBigDataSegments(segListOff, segCount, actualSize, outBytes)
        Exit Function
    End If

    If recPos + actualSize > m_HiveLen Or actualSize > cellSize - 4 Then
        actualSize = cellSize - 4
        If actualSize <= 0 Then Exit Function
    End If

    ReDim outBytes(0 To actualSize - 1)
    For i = 0 To actualSize - 1
        outBytes(i) = m_Hive(recPos + i)
    Next i
    ExtractVkBytes = True
End Function
Private Function AssembleBigDataSegments(ByVal segListOff As Long, ByVal segCount As Long, _
                                         ByVal totalBytes As Long, ByRef outBytes() As Byte) As Boolean
    Const DB_MAX_SEG_BYTES As Long = 16344

    If segListOff < 0 Or segCount <= 0 Then Exit Function
    Dim listPos As Long: listPos = HBIN_START_OFFSET + segListOff
    If listPos + 4 + segCount * 4 > m_HiveLen Then Exit Function

    ReDim outBytes(0 To totalBytes - 1)
    Dim written As Long: written = 0
    Dim s As Long, segOff As Long, segPos As Long, segCap As Long, toCopy As Long, b As Long

    For s = 0 To segCount - 1
        If written >= totalBytes Then Exit For
        segOff = ReadInt32(listPos + 4 + s * 4)
        If segOff < 0 Then Exit Function
        segPos = HBIN_START_OFFSET + segOff
        If segPos + 4 > m_HiveLen Then Exit Function

        segCap = Abs(ReadInt32(segPos)) - 4
        If segCap > DB_MAX_SEG_BYTES Then segCap = DB_MAX_SEG_BYTES
        If segCap <= 0 Or segPos + 4 + segCap > m_HiveLen Then Exit Function

        toCopy = totalBytes - written
        If toCopy > segCap Then toCopy = segCap

        For b = 0 To toCopy - 1
            outBytes(written + b) = m_Hive(segPos + 4 + b)
        Next b
        written = written + toCopy
    Next s

    AssembleBigDataSegments = (written > 0)
End Function

Private Sub ParseSubKeysList(ByVal listOffset As Long, ByVal keyLvl As Long)
    If listOffset < 0 Then Exit Sub
    Dim filePos As Long: filePos = HBIN_START_OFFSET + listOffset
    If filePos < HBIN_START_OFFSET Or filePos + 8 > m_HiveLen Then
        m_Drv.WriteSkip keyLvl + 1, 59, "Corrupt subkeys list offset=" & listOffset
        Exit Sub
    End If

    Dim recPos As Long: recPos = filePos + 4
    Dim sig As Integer: sig = ReadInt16(recPos)
    Dim itemCount As Long: itemCount = ReadUInt16(recPos + 2)
    Dim i As Long, childOff As Long

    Select Case sig
        Case LF_SIG, LH_SIG
            If recPos + 4 + itemCount * 8 > m_HiveLen Then Exit Sub
            For i = 0 To itemCount - 1
                childOff = ReadInt32(recPos + 4 + i * 8)
                If childOff >= 0 Then ParseNkCell childOff, keyLvl, False
            Next i

        Case LI_SIG
            If recPos + 4 + itemCount * 4 > m_HiveLen Then Exit Sub
            For i = 0 To itemCount - 1
                childOff = ReadInt32(recPos + 4 + i * 4)
                If childOff >= 0 Then ParseNkCell childOff, keyLvl, False
            Next i

        Case RI_SIG
            If recPos + 4 + itemCount * 4 > m_HiveLen Then Exit Sub
            For i = 0 To itemCount - 1
                childOff = ReadInt32(recPos + 4 + i * 4)
                If childOff >= 0 Then ParseSubKeysList childOff, keyLvl
            Next i

        Case Else
            m_Drv.WriteSkip keyLvl + 1, 59, "Unknown subkeys list signature=" & Hex$(sig)
    End Select
End Sub

Private Function ReadInt16(ByVal pos As Long) As Integer
    Dim v As Long
    v = CLng(m_Hive(pos)) Or (CLng(m_Hive(pos + 1)) * 256&)
    If v >= 32768 Then v = v - 65536
    ReadInt16 = CInt(v)
End Function

Private Function ReadUInt16(ByVal pos As Long) As Long
    ReadUInt16 = CLng(m_Hive(pos)) Or (CLng(m_Hive(pos + 1)) * 256&)
End Function

Private Function ReadInt32(ByVal pos As Long) As Long
    Dim b0 As Long, b1 As Long, b2 As Long, b3 As Long
    b0 = CLng(m_Hive(pos))
    b1 = CLng(m_Hive(pos + 1)) * 256&
    b2 = CLng(m_Hive(pos + 2)) * 65536
    b3 = CLng(m_Hive(pos + 3))
    If (b3 And &H80&) <> 0 Then
        ReadInt32 = ((b3 And &H7F&) * 16777216) Or b2 Or b1 Or b0 Or &H80000000
    Else
        ReadInt32 = (b3 * 16777216) Or b2 Or b1 Or b0
    End If
End Function

Private Function DecodeAsciiBytes(ByVal pos As Long, ByVal byteLen As Long) As String
    If byteLen <= 0 Then Exit Function
    Dim subArr() As Byte
    ReDim subArr(0 To byteLen - 1)
    Dim i As Long
    For i = 0 To byteLen - 1
        subArr(i) = m_Hive(pos + i)
    Next i
    DecodeAsciiBytes = StrConv(subArr, vbUnicode)
End Function

Private Function DecodeUtf16Bytes(ByVal pos As Long, ByVal byteLen As Long) As String
    If byteLen <= 1 Then Exit Function
    Dim subArr() As Byte
    ReDim subArr(0 To byteLen - 1)
    Dim i As Long
    For i = 0 To byteLen - 1
        subArr(i) = m_Hive(pos + i)
    Next i
    Dim s As String
    s = subArr
    Do While Len(s) > 0 And Right$(s, 1) = vbNullChar
        s = Left$(s, Len(s) - 1)
    Loop
    DecodeUtf16Bytes = s
End Function

Private Function IsBinaryRegType(ByVal valType As Long) As Boolean
    Select Case valType
        Case REG_BINARY, REG_NONE, REG_RESOURCE_LIST, REG_FULL_RESOURCE_DESCRIPTOR, REG_RESOURCE_REQUIREMENTS_LIST
            IsBinaryRegType = True
        Case Else
            IsBinaryRegType = False
    End Select
End Function

Private Function DecodeRegValueToString(ByVal valType As Long, ByRef buf() As Byte, ByVal dataLen As Long) As String
    If dataLen <= 0 Then Exit Function

    Select Case valType
        Case REG_SZ, REG_EXPAND_SZ, REG_LINK
            Dim s As String
            s = LeftB$(buf, dataLen)
            Do While Len(s) > 0 And Right$(s, 1) = vbNullChar
                s = Left$(s, Len(s) - 1)
            Loop
            DecodeRegValueToString = s

        Case REG_MULTI_SZ
            Dim ms As String
            ms = LeftB$(buf, dataLen)
            Do While Len(ms) > 0 And Right$(ms, 1) = vbNullChar
                ms = Left$(ms, Len(ms) - 1)
            Loop
            DecodeRegValueToString = Replace(ms, vbNullChar, " | ")

        Case REG_DWORD
            If dataLen >= 4 Then
                Dim dw As Double
                dw = CDbl(buf(0)) + CDbl(buf(1)) * 256# + CDbl(buf(2)) * 65536# + CDbl(buf(3)) * 16777216#
                DecodeRegValueToString = CStr(dw)
            End If

        Case REG_DWORD_BIG_ENDIAN
            If dataLen >= 4 Then
                Dim dwBE As Double
                dwBE = CDbl(buf(3)) + CDbl(buf(2)) * 256# + CDbl(buf(1)) * 65536# + CDbl(buf(0)) * 16777216#
                DecodeRegValueToString = CStr(dwBE)
            End If

        Case REG_QWORD
            If dataLen >= 8 Then
                Dim qw As Double, p As Long, mult As Double
                qw = 0#: mult = 1#
                For p = 0 To 7
                    qw = qw + CDbl(buf(p)) * mult
                    mult = mult * 256#
                Next p
                DecodeRegValueToString = CStr(qw)
            End If

        Case Else
            DecodeRegValueToString = "[TYPE=" & valType & ", LEN=" & dataLen & "]"
    End Select
End Function

