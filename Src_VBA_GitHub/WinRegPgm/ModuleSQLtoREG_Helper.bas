Attribute VB_Name = "ModuleSQLtoREG_Helper"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegPgm
' МОДУЛЬ: ModuleSQLtoREG_Helper (ПРОМЫШЛЕННЫЙ ИНТЕЛЛЕКТУАЛЬНЫЙ ДЕКОДЕР)
Option Explicit

Public Sub FormatAndWriteParam(ByRef rsVals As ADODB.Recordset, ByRef tsFile As Object)
    Dim pName As String, pType As Long, pShort As String, pLong As String
    Dim formattedLine As String

    pName = nvl(rsVals.Fields("NM").value, "")
    pType = rsVals.Fields("TP").value
    pShort = nvl(rsVals.Fields("SVL").value, "")

    ' Извлекаем длинное текстовое поле из CLOB, если оно заполнено
    pLong = ""
    Dim fldAsLongSource As ADODB.Field
    Set fldAsLongSource = rsVals.Fields("VL")
    If Not IsNull(fldAsLongSource.value) Then
        Dim chunkSize As Long, chunkData As String
        chunkSize = 65536
        Do
            chunkData = fldAsLongSource.GetChunk(chunkSize)
            If Len(chunkData) = 0 Then Exit Do
            pLong = pLong & chunkData
        Loop While Len(chunkData) = chunkSize
    End If

    Dim combinedSource As String
    combinedSource = IIf(pLong <> "", pLong, pShort)

    ' Каноническое форматирование имени параметра

    ' ИСПРАВЛЕНО НА 100%: Экранируем и кавычки, и слэши внутри ИМЕНИ параметра!
    ' Это обеспечит идеальное равенство, если имя параметра само является путем к папке (Cakewalk VST).
    If pName = "" Then
        formattedLine = "@="
    Else
        Dim escapedName As String
        escapedName = Replace(pName, "\", "\\")
        escapedName = Replace(escapedName, """", "\""")
        formattedLine = """" & escapedName & """="
    End If

    ' Снайперский перехват абсолютно пустых значений
    If combinedSource = "" Then
        Select Case pType
            Case 1, 2, 7: tsFile.WriteLine formattedLine & """"""
            Case 4:       tsFile.WriteLine formattedLine & "dword:00000000"
            Case Else:    tsFile.WriteLine formattedLine & "hex:"
        End Select
        Exit Sub
    End If

    ' ИНТЕЛЛЕКТУАЛЬНЫЙ МАРШАЛИНГ ПО ТИПАМ ДАННЫХ
    Select Case pType
        Case 1, 2 ' === REG_SZ, REG_EXPAND_SZ: ПРЯМОЙ ВЫВОД ТЕКСТА БЕЗ ИЕРОГЛИФОВ ===
            combinedSource = Replace(combinedSource, "\", "\\")
            combinedSource = Replace(combinedSource, """", "\""")
            tsFile.WriteLine formattedLine & """" & combinedSource & """"

        Case 7 ' === REG_MULTI_SZ: ВОЗВРАЩАЕМ ДВОЙНЫЕ НУЛИ ДЛЯ МНОГОСТРОЧНОГО HEX(7) ===
            ' По спецификации .reg файлов, тип REG_MULTI_SZ должен выгружаться как hex(7):
            tsFile.Write formattedLine & "hex(7):"

            ' Переводим наш удобный текст с переносами обратно в байты Unicode UTF-16LE
            Dim multiText As String
            multiText = combinedSource
            ' Возвращаем нулевые разделители Microsoft вместо vbCrLf
            multiText = Replace(multiText, vbCrLf, Chr(0))
            ' Дописываем обязательный двойной нуль на финише массива параметров
            If Right$(multiText, 1) <> Chr(0) Then multiText = multiText & Chr(0)
            multiText = multiText & Chr(0)

            Dim multiBytes() As Byte
            multiBytes = multiText ' Нативное заполнение байт

            Call WriteHexBytesToStream(multiBytes, tsFile, Len(formattedLine) + 7)

        Case 4 ' === REG_DWORD: СБОРКА ИЗ ГОТОВОГО ЧИСЛА ===
            Dim numericVal As Double
            numericVal = val(combinedSource)

            Dim hexStr As String
            If numericVal > 2147483647 Then
                hexStr = LCase$(Hex(numericVal - 4294967296#))
            Else
                hexStr = LCase$(Hex(numericVal))
            End If
            tsFile.WriteLine formattedLine & "dword:" & Right$("00000000" & hexStr, 8)

        Case Else ' === REG_BINARY (3), REG_QWORD (11): ДЕКОДИРУЕМ ИЗ HEX В БАЙТЫ ===
            If pType = 3 Then
                tsFile.Write formattedLine & "hex:"
            Else
                tsFile.Write formattedLine & "hex(" & Hex(pType) & "):"
            End If

            Dim startLen As Long
            startLen = Len(formattedLine) + IIf(pType = 3, 4, Len(Hex(pType)) + 6)

            ' Восстанавливаем сырой массив байт из плоской HEX-строки базы
            Dim byteLength As Long
            byteLength = Len(combinedSource) \ 2

            Dim rawBytes() As Byte
            ReDim rawBytes(0 To byteLength - 1)

            Dim i As Long
            For i = 0 To byteLength - 1
                rawBytes(i) = CByte("&H" & Mid$(combinedSource, (i * 2) + 1, 2))
            Next i

            Call WriteHexBytesToStream(rawBytes, tsFile, startLen)
    End Select
End Sub
' СЕРВИСНАЯ ПРОЦЕДУРА ЯДРА: Идеальный побайтовый вывод HEX с абсолютной синхронизацией переносов regedit
Private Sub WriteHexBytesToStream(ByRef bytes() As Byte, ByRef tsFile As Object, ByVal startLineLen As Long)
    Dim currentLineLen As Long
    currentLineLen = startLineLen

    Dim bIdx As Long, byteLength As Long
    Dim singleByteHex As String

    byteLength = UBound(bytes) - LBound(bytes) + 1

    For bIdx = 0 To byteLength - 1
        singleByteHex = LCase$(Hex(bytes(bIdx)))
        If Len(singleByteHex) = 1 Then singleByteHex = "0" & singleByteHex

        ' ЭТАЛОННЫЙ СИНХРОНИЗАТОР МИКРОСОФТ:
        ' Проверяем длину строки ДО печати байта. Если добавление байта (2 знака)
        ' превысит жесткий канонический лимит (78 символов), делаем перенос строки!
        If currentLineLen + 2 > 78 Then
            tsFile.Write "\" & vbCrLf & "  "
            currentLineLen = 2 ' Сброс под 2 пробела отступа новой строки
        End If

        ' Теперь безопасно печатаем сам HEX-байт
        tsFile.Write singleByteHex
        currentLineLen = currentLineLen + 2

        ' Если это не самый последний байт массива — дописываем запятую
        If bIdx < byteLength - 1 Then
            tsFile.Write ","
            currentLineLen = currentLineLen + 1
        End If
    Next bIdx
    tsFile.WriteLine "" ' Закрываем hex-строку параметра
End Sub

Private Function nvl(val As Variant, defaultVal As String) As String
    If IsNull(val) Then nvl = defaultVal Else nvl = CStr(val)
End Function

