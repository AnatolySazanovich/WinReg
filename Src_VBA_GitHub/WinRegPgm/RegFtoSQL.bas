Attribute VB_Name = "RegFtoSQL"
' @GITHUB_EXPORT
Option Explicit

Private Enum EOffMetric
    opmTotalParse = 1
    opmReadLine = 2
    opmKeyHierarchy = 3
    opmPayloadJoin = 4
    opmSqlInsertKey = 5
    opmSqlValNoLob = 6
    opmSqlValWithLob = 7
    opmMaxCount = 7
End Enum

Public CurrentKeyBuffer As String
Public ParamNameBuffer As String

Public Sub ParseRegFileToSQL(ByVal filePath As String, ByVal ipnt As Long, ByVal hKeyRoot As LongPtr, ByVal startSubkey As String, ByVal jobLabel As String, ByVal baseNums As String, ByRef activeLogger As MsgLogger, ByRef activeSQL As Object)
    Dim prof As WinKernelAPI.PerfProfiler
    Set prof = WinKernelAPI.ModuleWinKernelAPI.CreatePerfProfiler()
    prof.Setup opmMaxCount
    prof.RegisterMetric opmTotalParse, "ParseRegFileToSQL (полный)"
    prof.RegisterMetric opmReadLine, "FSO.ReadLine (чтение)"
    prof.RegisterMetric opmKeyHierarchy, "Математика векторов Nmm"
    prof.RegisterMetric opmPayloadJoin, "Сборка Join + Decode Hex"
    prof.RegisterMetric opmSqlInsertKey, "SQL.InsertKey"
    prof.RegisterMetric opmSqlValNoLob, "SQL.InsertValue (без LOB)"
    prof.RegisterMetric opmSqlValWithLob, "SQL.InsertValue (с LOB)"

    Dim tTotalStart As Currency, tOpStart As Currency
    tTotalStart = prof.NowTicks

    Dim fso As Object, txStream As Object, textLine As String, NextLine As String
    Dim rawPayload As String, cleanBuffer As String, sValue As String, largeValue As String
    Dim dataLen As Long, eqPos As Long, colonPos As Long, currentTypeCode As Long
    Dim totalLines As Long, totalKeys As Long, totalParams As Long, valCounterInKey As Long

    Dim curK(1 To 15) As String, curN(1 To 15) As Long
    Dim prevK(1 To 15) As String, prevN(1 To 15) As Long
    Dim levelCounters(1 To 15) As Long
    Dim baseParts() As String, baseLvlCount As Long, i As Integer, j As Integer
    Dim parts() As String, partIdx As Long, currentLvl As Long

    Dim fullFilterLong As String, fullFilterShort As String, isTargetKey As Boolean
    Dim rootNameLong As String, rootNameShort As String
    Dim isFullRegistryMode As Boolean: isFullRegistryMode = (hKeyRoot = 0)

    If Not isFullRegistryMode Then
        Select Case hKeyRoot
            Case WinRegAPI.HKCR: rootNameLong = "HKEY_CLASSES_ROOT":   rootNameShort = "HKCR"
            Case WinRegAPI.HKCU: rootNameLong = "HKEY_CURRENT_USER":   rootNameShort = "HKCU"
            Case WinRegAPI.HKLM: rootNameLong = "HKEY_LOCAL_MACHINE":  rootNameShort = "HKLM"
            Case WinRegAPI.HKU:  rootNameLong = "HKEY_USERS":          rootNameShort = "HKU"
            Case WinRegAPI.HKCC: rootNameLong = "HKEY_CURRENT_CONFIG": rootNameShort = "HKCC"
            Case Else:           rootNameLong = "UNKNOWN":             rootNameShort = "UNKNOWN"
        End Select
        If Trim$(startSubkey) = "" Then
            fullFilterLong = UCase$(rootNameLong): fullFilterShort = UCase$(rootNameShort)
        Else
            fullFilterLong = UCase$(Trim$(rootNameLong & "\" & startSubkey))
            fullFilterShort = UCase$(Trim$(rootNameShort & "\" & startSubkey))
        End If
    End If

    CurrentKeyBuffer = "НЕ ОПРЕДЕЛЕН": ParamNameBuffer = "НЕ ОПРЕДЕЛЕН"
    For i = 1 To 15: levelCounters(i) = 0: prevK(i) = "": prevN(i) = 0: Next i

        If Trim$(baseNums) <> "" Then
            baseParts = Split(baseNums, ".")
            baseLvlCount = UBound(baseParts) - LBound(baseParts) + 1
            For i = 1 To baseLvlCount
                If i <= 15 Then levelCounters(i) = CLng(baseParts(i - 1))
            Next i
        End If

        Set fso = CreateObject("Scripting.FileSystemObject")
        If Not fso.FileExists(filePath) Then Err.Raise vbObjectError + 513, "RegFtoSQL", "Файл отсутствует: " & filePath

        Set txStream = fso.OpenTextFile(filePath, 1, False, -1)
        activeLogger.WriteLog "[ПАРСЕР V4] Запущен сверхскоростной потоковый движок FSO...", False

        Dim lineChunks() As String, chunkCap As Long: chunkCap = 64
        ReDim lineChunks(0 To chunkCap - 1)
        Dim chunkCnt As Long

        Do While Not txStream.AtEndOfStream
            tOpStart = prof.NowTicks
            textLine = txStream.ReadLine
            prof.AddTicks opmReadLine, tOpStart, prof.NowTicks

            textLine = Trim$(textLine): totalLines = totalLines + 1
            If totalLines Mod ModuleWinRegIni.OFF_LOG_STEP = 0 Then
                activeLogger.WriteLog "[ПОТОК] Обработано строк: " & totalLines & " | Ключей найдено: " & totalKeys & " | Значений: " & totalParams, False
            End If

            If Len(textLine) > 0 And InStr(textLine, "Windows Registry Editor") = 0 Then
                If Left$(textLine, 1) = "[" And Right$(textLine, 1) = "]" Then
                    CurrentKeyBuffer = Mid$(textLine, 2, Len(textLine) - 2)
                    Dim checkKey As String: checkKey = UCase$(CurrentKeyBuffer)
                    Dim isMatch As Boolean

                    If isFullRegistryMode Then
                        isMatch = True
                    Else
                        isMatch = (checkKey = fullFilterLong) Or (Left$(checkKey, Len(fullFilterLong) + 1) = fullFilterLong & "\") Or _
                            (checkKey = fullFilterShort) Or (Left$(checkKey, Len(fullFilterShort) + 1) = fullFilterShort & "\")
                    End If

                    If isMatch Then
                        tOpStart = prof.NowTicks
                        isTargetKey = True: ParamNameBuffer = "(ПУСТО)": totalKeys = totalKeys + 1: valCounterInKey = 0
                        For j = 1 To 15: curK(j) = "": curN(j) = 0: Next j
                            parts = Split(CurrentKeyBuffer, "\"): currentLvl = 0

                            For partIdx = LBound(parts) To UBound(parts)
                                currentLvl = currentLvl + 1
                                If currentLvl <= 15 Then
                                    If currentLvl = 1 Then
                                        Select Case UCase$(parts(partIdx))
                                            Case "HKEY_CLASSES_ROOT", "HKCR":   curK(1) = "HKCR"
                                            Case "HKEY_CURRENT_USER", "HKCU":   curK(1) = "HKCU"
                                            Case "HKEY_LOCAL_MACHINE", "HKLM":  curK(1) = "HKLM"
                                            Case "HKEY_USERS", "HKU":           curK(1) = "HKU"
                                            Case "HKEY_CURRENT_CONFIG", "HKCC": curK(1) = "HKCC"
                                            Case Else:                          curK(1) = parts(partIdx)
                                        End Select
                                    Else
                                        curK(currentLvl) = parts(partIdx)
                                    End If
                                End If
                            Next partIdx
                            If currentLvl > 15 Then currentLvl = 15

                            For i = 1 To 15
                                If i > baseLvlCount Then
                                    If i <= currentLvl Then
                                        If curK(i) <> prevK(i) Then
                                            If i = 1 Then
                                                Select Case curK(1)
                                                    Case "HKCR": levelCounters(1) = 1
                                                    Case "HKCU": levelCounters(1) = 2
                                                    Case "HKLM": levelCounters(1) = 3
                                                    Case "HKU":  levelCounters(1) = 4
                                                    Case "HKCC": levelCounters(1) = 5
                                                    Case Else:   levelCounters(1) = levelCounters(1) + 1
                                                End Select
                                            Else
                                                levelCounters(i) = levelCounters(i) + 1
                                            End If
                                            For j = (i + 1) To 15: levelCounters(j) = 0: Next j
                                            End If
                                        Else
                                            levelCounters(i) = 0
                                        End If
                                    End If
                                    curN(i) = levelCounters(i)
                                Next i
                                For i = 1 To 15: prevK(i) = curK(i): prevN(i) = curN(i): Next i
                                    prof.AddTicks opmKeyHierarchy, tOpStart, prof.NowTicks

                                    tOpStart = prof.NowTicks
                                    Call activeSQL.InsertKey(totalKeys, currentLvl, Null, Null, curN, curK)

                                    prof.AddTicks opmSqlInsertKey, tOpStart, prof.NowTicks
                                Else
                                    If totalKeys > 0 And Not isFullRegistryMode Then
                                        activeLogger.WriteLog "[ПАРСЕР] Граница ветки [" & startSubkey & "] пройдена на строке " & totalLines & ". Досрочный выход.", False
                                        Exit Do
                                    End If
                                    isTargetKey = False
                                End If
                            ElseIf isTargetKey Then
                                eqPos = InStr(textLine, "=")
                                If eqPos > 1 Then
                                    tOpStart = prof.NowTicks
                                    ParamNameBuffer = Left$(textLine, eqPos - 1)
                                    If Left$(ParamNameBuffer, 1) = """" And Right$(ParamNameBuffer, 1) = """" Then
                                        If Len(ParamNameBuffer) > 2 Then ParamNameBuffer = Mid$(ParamNameBuffer, 2, Len(ParamNameBuffer) - 2)
                                    End If
                                    ParamNameBuffer = Replace(ParamNameBuffer, "\\", "\")
                                    rawPayload = Mid$(textLine, eqPos + 1)

                                    If Right$(rawPayload, 1) = "\" Then
                                        chunkCnt = 1: lineChunks(0) = Left$(rawPayload, Len(rawPayload) - 1)
                                        Do While Not txStream.AtEndOfStream
                                        NextLine = Trim$(txStream.ReadLine): totalLines = totalLines + 1
                                        If Len(NextLine) = 0 Or NextLine = "\" Then Exit Do
                                        If chunkCnt >= chunkCap Then chunkCap = chunkCap * 2: ReDim Preserve lineChunks(0 To chunkCap - 1)
                                        If Right$(NextLine, 1) = "\" Then
                                            lineChunks(chunkCnt) = Left$(NextLine, Len(NextLine) - 1): chunkCnt = chunkCnt + 1
                                        Else
                                            lineChunks(chunkCnt) = NextLine: chunkCnt = chunkCnt + 1: Exit Do
                                        End If
                                    Loop
                                    Dim exactChunks() As String: ReDim exactChunks(0 To chunkCnt - 1)
                                    Dim cIdx As Long
                                    For cIdx = 0 To chunkCnt - 1: exactChunks(cIdx) = lineChunks(cIdx): Next cIdx
                                        rawPayload = Join(exactChunks, "")
                                    End If

                                    cleanBuffer = "": currentTypeCode = 1
                                    If Len(rawPayload) > 0 Then
                                        If Left$(rawPayload, 1) = """" Then
                                            currentTypeCode = 1
                                            If Len(rawPayload) >= 2 Then cleanBuffer = Mid$(rawPayload, 2, Len(rawPayload) - 2)
                                            cleanBuffer = Replace(Replace(cleanBuffer, "\\", "\"), "\""", """")
                                        ElseIf Left$(rawPayload, 6) = "dword:" Then
                                            currentTypeCode = 4: cleanBuffer = HexDwordToDec(Mid$(rawPayload, 7))
                                        Else
                                            colonPos = InStr(rawPayload, ":")
                                            If colonPos > 0 Then
                                                Dim typeStr As String: typeStr = Left$(rawPayload, colonPos - 1)
                                                If typeStr = "hex(2)" Then
                                                    currentTypeCode = 2
                                                    cleanBuffer = DecodeHexUTF16(Replace(Replace(Mid$(rawPayload, colonPos + 1), ",", ""), " ", ""), False)
                                                ElseIf typeStr = "hex(7)" Then
                                                    currentTypeCode = 7
                                                    cleanBuffer = Trim$(DecodeHexUTF16(Replace(Replace(Mid$(rawPayload, colonPos + 1), ",", ""), " ", ""), True, " "))
                                                Else
                                                    currentTypeCode = 3
                                                    cleanBuffer = LCase$(Trim$(Replace(Replace(Mid$(rawPayload, colonPos + 1), ",", ""), " ", "")))
                                                End If
                                            Else
                                                currentTypeCode = 3: cleanBuffer = LCase$(rawPayload)
                                            End If
                                        End If
                                    End If

                                    sValue = "": largeValue = "": dataLen = Len(cleanBuffer)
                                    If dataLen <= 4000 Then sValue = cleanBuffer Else sValue = Left$(cleanBuffer, 1000): largeValue = cleanBuffer
                                    prof.AddTicks opmPayloadJoin, tOpStart, prof.NowTicks

                                    valCounterInKey = valCounterInKey + 1: totalParams = totalParams + 1
                                    tOpStart = prof.NowTicks
                                    Call activeSQL.InsertValue(valCounterInKey, totalKeys, ParamNameBuffer, currentTypeCode, sValue, largeValue)
                                    If Len(largeValue) > 0 Then prof.AddTicks opmSqlValWithLob, tOpStart, prof.NowTicks Else prof.AddTicks opmSqlValNoLob, tOpStart, prof.NowTicks
                                End If
                            End If
                        End If
                    Loop

                    txStream.Close: Set txStream = Nothing: Set fso = Nothing
                    prof.AddTicks opmTotalParse, tTotalStart, prof.NowTicks
                    prof.WriteReport activeLogger, "ПРОФИЛЬ ПРОИЗВОДИТЕЛЬНОСТИ OFF-ПАРСЕРА (QPC)"
                End Sub

                Private Function DecodeHexUTF16(ByVal hexStr As String, Optional ByVal isMultiSz As Boolean = False, Optional ByVal multiDelim As String = vbCrLf) As String
                    Dim i As Long, res As String, lowByte As Long, highByte As Long, charCode As Long
                    Dim lenHex As Long: lenHex = Len(hexStr)

                    For i = 1 To lenHex - 3 Step 4
                        lowByte = val("&H" & Mid$(hexStr, i, 2))
                        highByte = val("&H" & Mid$(hexStr, i + 2, 2))
                        charCode = highByte * 256 + lowByte

                        If charCode = 0 Then
                            If Not isMultiSz Then
                                ' Для обычной строки hex(2) первый же 0000 означает конец
                                Exit For
                            Else
                                ' Для мультистроки hex(7) проверяем, не идет ли следом второй 0000 (конец массива)
                                If i + 7 <= lenHex Then
                                    If Mid$(hexStr, i + 4, 4) = "0000" Then Exit For
                                    ' Если дальше есть символы — ставим разделитель строк
                                    res = res & multiDelim
                                Else
                                    Exit For
                                End If
                            End If
                        Else
                            res = res & ChrW$(charCode)
                        End If
                    Next i

                    DecodeHexUTF16 = res
                End Function
                Public Function HexDwordToDec(ByVal hexStr As String) As String
                    Dim cleanHex As String
                    cleanHex = UCase$(Trim$(hexStr))
                    If Len(cleanHex) = 0 Then
                        HexDwordToDec = "0"
                        Exit Function
                    End If
                    ' Безопасный перевод через Val("&H" & ... & "#") в Double с приведением к знаковому Long
                    Dim dVal As Double
                    dVal = val("&H" & Right$("00000000" & cleanHex, 8) & "#")
                    If dVal >= 2147483648# Then
                        dVal = dVal - 4294967296#
                    End If
                    HexDwordToDec = CStr(CLng(dVal))
                End Function


