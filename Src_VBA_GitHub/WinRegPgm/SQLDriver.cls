VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SQLDriver"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' @GITHUB_EXPORT
Option Explicit

' Внутренние объекты ADODB
Private conn As ADODB.Connection
Private cmdKey As ADODB.Command
Private cmdVal As ADODB.Command

' Настройки пакетирования и мониторинга
Private m_batchSize As Long
Private m_keyCounter As Long
Private m_valCounter As Long
Private m_commitCounter As Long
Private m_ipnt As Long
Public CurrentPathSnapshot As String

' Подключение к логгеру
Private logger As MsgLogger

' Свойства для настройки размера пакета извне (WinRegIni)
Public Property Get CommitBatchSize() As Long
    CommitBatchSize = m_batchSize
End Property

Public Property Let CommitBatchSize(ByVal value As Long)
    If value <= 0 Then value = 10000 ' Значение по умолчанию, если передано некорректное
    m_batchSize = value
End Property
Private Sub Class_Initialize()
    m_batchSize = 10000 ' Дефолт по умолчанию для легких кустов
    m_keyCounter = 0
    m_valCounter = 0
    m_commitCounter = 0
    m_ipnt = 0
End Sub

' НАДСТРОЙКА: WinRegPgm
' МОДУЛЬ КЛАССА: SQLDriver
' ВНУТРИ МЕТОДА Connect КЛАССА SQLDriver (Модернизация под идемпотентность)

Public Sub Connect(ByVal connectionString As String, _
        ByRef activeLogger As MsgLogger, _
        ByVal currentIPNT As Integer, _
        ByVal startSubkey As String, _
        ByVal userName As String, _
        ByVal osVersion As String)
    Set logger = activeLogger
    m_ipnt = currentIPNT

    On Error GoTo Err_Conn
    ' =========================================================================
    ' ИСПРАВЛЕНО: Инжектируем размер пакета строго в момент физического коннекта!
    ' Здесь переменная DwhBatchSize гарантированно уже заполнена числом 2000!
    ' =========================================================================
    If ModuleWinRegIni.DwhBatchSize > 0 Then
        m_batchSize = ModuleWinRegIni.DwhBatchSize
    End If

    Set conn = New ADODB.Connection
    conn.CursorLocation = adUseClient
    conn.Open connectionString

    ' === ПРОВЕРКА ИДЕМПОТЕНТНОСТИ: Проверяем, нет ли уже такого IPNT ===
    Dim rsCheck As New ADODB.Recordset
    Dim sqlCheck As String
    sqlCheck = "SELECT RCLOAD FROM RG.Pnts WHERE IPNT = " & m_ipnt

    rsCheck.Open sqlCheck, conn, adOpenForwardOnly, adLockReadOnly

    Dim isPointExists As Boolean
    Dim isPointActive As Boolean

    If Not rsCheck.EOF Then
        isPointExists = True
        ' Если статус равен 4, значит точка уже была открыта ранее и не закрыта штатно
        If rsCheck.Fields("RCLOAD").value = 4 Then isPointActive = True
    End If
    rsCheck.Close
    Set rsCheck = Nothing

    ' === ПРИНЯТИЕ РЕШЕНИЯ О СТАРТЕ ===
    conn.BeginTrans

    If Not isPointExists Then
        ' СИТУАЦИЯ А: Точки нет — делаем стандартный первичный INSERT
        Dim sqlInsertPnt As String
        sqlInsertPnt = "INSERT INTO RG.Pnts (IPNT, START_SUBKEY, TSTART, TEND, USERNAME, OS_VERSION, NKEYS, NVALS, NCWRK, RCLOAD) " & _
            "VALUES (" & m_ipnt & ", '" & Replace(startSubkey, "'", "''") & "', CURRENT_TIMESTAMP, NULL, '" & Replace(userName, "'", "''") & "', '" & Replace(osVersion, "'", "''") & "', 0, 0, 0, 4)"
        conn.Execute sqlInsertPnt
        logger.WriteLog "[SQL] Создана новая контрольная точка IPNT = " & m_ipnt
    Else
        If isPointActive Then
            ' СИТУАЦИЯ Б: Точка уже есть и она активна (перезапуск после сбоя) — идем дальше!
            logger.WriteLog "[SQL] Найдена незавершенная точка IPNT = " & m_ipnt & ". Вход в режим восстановления конвейера."
        Else
            ' СИТУАЦИЯ В: Точка уже успешно завершена (RCLOAD = 0). Перезаписывать нельзя!
            conn.RollbackTrans
            logger.WriteLog "[SQL КРИТ] Запрет запуска: точка IPNT = " & m_ipnt & " уже была успешно загружена ранее!", True
            Err.Raise 9999, , "Точка уже обработана"
            Exit Sub
        End If
    End If

    conn.CommitTrans

    ' Открываем транзакционный коридор для KEYS / VALS
    conn.BeginTrans
    InitPreparedCommands
    Exit Sub

Err_Conn:
    logger.WriteLog "[SQL КРИТ] Ошибка инициализации сессии Oracle: " & Err.Description, True
    Err.Raise Err.Number, , "SQLDriver.Connect -> " & Err.Description
End Sub
' НАДСТРОЙКА: WinRegPgm
' МОДУЛЬ КЛАССА: SQLDriver
' Инициализация подготовленных шаблонов (Оставляем только таблицу Vals)
' ИСПРАВЛЕНО: Перевод параметров на adVarWChar для 100% поддержки кириллицы
Private Sub InitPreparedCommands()
    Dim idx As Long
    Dim strIdx As String

    ' =========================================================================
    ' 1. ПОДГОТОВЛЕННАЯ КОМАНДА ВСТАВКИ ПАПКИ (cmdKey -> RG.Keys)
    ' =========================================================================
    Set cmdKey = New ADODB.Command
    Set cmdKey.ActiveConnection = conn
    cmdKey.CommandText = "INSERT /*+ APPEND_VALUES */ INTO RG.Keys (" & _
        "IPNT, IKEY, LVL, NSK, NVL, " & _
        "N01, K01, N02, K02, N03, K03, N04, K04, N05, K05, " & _
        "N06, K06, N07, K07, N08, K08, N09, K09, N10, K10, " & _
        "N11, K11, N12, K12, N13, K13, N14, K14, N15, K15) " & _
        "VALUES (?,?,?,?,?, ?,?,?,?,?,?,?,?,?,?, ?,?,?,?,?,?,?,?,?,?, ?,?,?,?,?,?,?,?,?,?)"
    cmdKey.CommandType = adCmdText

    ' Индексы 0..4: базовые атрибуты ключа
    cmdKey.Parameters.Append cmdKey.CreateParameter("IPNT", adInteger, adParamInput)
    cmdKey.Parameters.Append cmdKey.CreateParameter("IKEY", adInteger, adParamInput)
    cmdKey.Parameters.Append cmdKey.CreateParameter("LVL", adInteger, adParamInput)
    cmdKey.Parameters.Append cmdKey.CreateParameter("NSK", adInteger, adParamInput)
    cmdKey.Parameters.Append cmdKey.CreateParameter("NVL", adInteger, adParamInput)

    ' Индексы 5..34: 15 пар (Nmm, Kmm) -> для уровня idx: N = 3 + idx*2, K = 4 + idx*2
    For idx = 1 To ModuleWinRegIni.MaxLvl
        strIdx = Right$("0" & CStr(idx), 2)
        cmdKey.Parameters.Append cmdKey.CreateParameter("N" & strIdx, adInteger, adParamInput)
        cmdKey.Parameters.Append cmdKey.CreateParameter("K" & strIdx, adVarWChar, adParamInput, 255)
    Next idx

    cmdKey.Prepared = True

    ' =========================================================================
    ' 2. ПОДГОТОВЛЕННАЯ КОМАНДА ВСТАВКИ ЗНАЧЕНИЯ (cmdVal -> RG.Vals)
    ' =========================================================================
    Set cmdVal = New ADODB.Command
    Set cmdVal.ActiveConnection = conn
    cmdVal.CommandText = "INSERT /*+ APPEND_VALUES */ INTO RG.Vals (IPNT, IKEY, IVAL, NM, TP, SVL, VL) VALUES (?, ?, ?, ?, ?, ?, ?)"
    cmdVal.CommandType = adCmdText

    cmdVal.Parameters.Append cmdVal.CreateParameter("IPNT", adInteger, adParamInput)
    cmdVal.Parameters.Append cmdVal.CreateParameter("IKEY", adInteger, adParamInput)
    cmdVal.Parameters.Append cmdVal.CreateParameter("IVAL", adInteger, adParamInput)
    cmdVal.Parameters.Append cmdVal.CreateParameter("NM", adVarWChar, adParamInput, 765)
    cmdVal.Parameters.Append cmdVal.CreateParameter("TP", adInteger, adParamInput)
    cmdVal.Parameters.Append cmdVal.CreateParameter("SVL", adVarWChar, adParamInput, 4000)

    Dim currentLOBSize As Long
    If ModuleWinRegIni.DwhLOBBufferSize <= 0 Then
        currentLOBSize = 1000000
    Else
        currentLOBSize = ModuleWinRegIni.DwhLOBBufferSize
    End If

    cmdVal.Parameters.Append cmdVal.CreateParameter("VL", adLongVarWChar, adParamInput, currentLOBSize)
    cmdVal.Prepared = True
End Sub
Public Sub InsertKey(ByVal iKey As Long, _
        ByVal lvl As Long, _
        ByVal nsk As Variant, ByVal nvl As Variant, _
        ByRef nVector() As Long, _
        ByRef kVector() As String)
    On Error GoTo Err_Insert_Key

    ' 1. Базовые поля (индексы 0..4)
    cmdKey.Parameters(0).value = m_ipnt
    cmdKey.Parameters(1).value = iKey
    cmdKey.Parameters(2).value = lvl

    If IsNull(nsk) Then
        cmdKey.Parameters(3).value = Null
    ElseIf nsk < 0 Then
        cmdKey.Parameters(3).value = Null
    Else
        cmdKey.Parameters(3).value = nsk
    End If

    If IsNull(nvl) Then
        cmdKey.Parameters(4).value = Null
    ElseIf nvl < 0 Then
        cmdKey.Parameters(4).value = Null
    Else
        cmdKey.Parameters(4).value = nvl
    End If

    ' 2. Векторы иерархии N01..N15 и K01..K15 (индексы 5..34)
    ' Формула индекса: для уровня idx (1..15) -> N = 3 + idx * 2, K = 4 + idx * 2
    Dim idx As Long
    Dim baseParamIdx As Long

    For idx = 1 To ModuleWinRegIni.MaxLvl
        baseParamIdx = 3 + (idx * 2)
        If idx <= lvl And Len(kVector(idx)) > 0 Then
            cmdKey.Parameters(baseParamIdx).value = nVector(idx)
            cmdKey.Parameters(baseParamIdx + 1).value = Left$(kVector(idx), 255)
        Else
            cmdKey.Parameters(baseParamIdx).value = Null
            cmdKey.Parameters(baseParamIdx + 1).value = Null
        End If
    Next idx

    ' Выстреливаем подготовленный курсор в Oracle
    cmdKey.Execute

    m_keyCounter = m_keyCounter + 1
    CheckBatchBoundary
    Exit Sub

Err_Insert_Key:
    ' Автовосстановление при сетевом сбое (включая ORA-03113)
    If Err.Number = -2147467259 Or InStr(Err.Description, "03113") > 0 Or InStr(Err.Description, "communication channel") > 0 Then
        logger.WriteLog "[RETRY] Потеря связи на вставке ключа IKEY=" & iKey & ". Ожидание восстановления сессии..."
        Dim t As Double
        t = Timer
        Do While Timer < t + 3
            DoEvents
        Loop

        On Error Resume Next
        If conn.State = adStateOpen Then conn.Close
        conn.Open ModuleWinRegIni.DWH_CONN_STRING
        Call InitPreparedCommands
        conn.BeginTrans
        On Error GoTo Err_Insert_Key
        Resume
    Else
        logger.WriteLog "[SQL КРИТ] Фатальный сбой вставки Ключа (IKEY=" & iKey & "): " & Err.Description, True
        Err.Raise Err.Number, , "SQLDriver.InsertKey -> " & Err.Description
    End If
End Sub

' Высокоскоростная параметризованная вставка Значения (Параметра) в RG.Vals
' Высокоскоростная вставка Значения с автоматическим восстановлением Wi-Fi связи
' НАДСТРОЙКА: WinRegPgm
' ИСПРАВЛЕНО: Защита от коллизии типов OLE DB на редких системных параметрах
' МОДУЛЬ КЛАССА: SQLDriver -> Метод InsertValue
' ИСПРАВЛЕНО: Выравнивание рокировки параметров под каноническую структуру (IPNT, IKEY, IVAL)
' Высокоскоростная вставка Значения с автоматическим восстановлением Wi-Fi связи
' НАДСТРОЙКА: WinRegPgm
' МОДУЛЬ КЛАССА: SQLDriver -> Метод InsertValue
Public Sub InsertValue(ByVal iVal As Long, _
        ByVal iKey As Long, _
        ByVal name As String, _
        ByVal typeCode As Long, _
        ByVal sValue As String, _
        ByVal largeValue As String)
    On Error GoTo Err_Insert_Val

    Dim safeName As String
    Dim safeSVal As String
    Dim safeLVal As String
    Dim lLen As Long

    ' 1. Канонический порядок ключей (IPNT, IKEY, IVAL)
    cmdVal.Parameters(0).value = m_ipnt       ' 1 -> IPNT
    cmdVal.Parameters(1).value = iKey         ' 2 -> IKEY
    cmdVal.Parameters(2).value = iVal         ' 3 -> IVAL

    ' 2. Защита длины имени параметра (лимит буфера NM = 765)
    If Len(name) = 0 Then
        cmdVal.Parameters(3).value = Null
    Else
        safeName = Left$(name, 765)
        cmdVal.Parameters(3).value = safeName
    End If

    cmdVal.Parameters(4).value = typeCode

    ' 3. Защита лимита SVL (4000 символов/байт). Если строка длиннее 2000 символов
    ' (в UTF-8 кириллица занимает 2 байта, 2000 * 2 = 4000 байт!), переносим в VL!
    safeSVal = sValue
    safeLVal = largeValue

    If Len(safeSVal) > 2000 Then
        If Len(safeLVal) = 0 Then
            safeLVal = safeSVal
        End If
        safeSVal = ""
    End If

    If Len(safeSVal) = 0 Then
        cmdVal.Parameters(5).value = Null
    Else
        cmdVal.Parameters(5).value = safeSVal
    End If

    ' 4. Динамическая защита размера CLOB (VL) от значений > 1 000 000 символов
    lLen = Len(safeLVal)
    If lLen = 0 Then
        cmdVal.Parameters(6).Size = 1000000
        cmdVal.Parameters(6).value = Null
    Else
        If lLen > cmdVal.Parameters(6).Size Then
            cmdVal.Parameters(6).Size = lLen + 1024
        End If
        cmdVal.Parameters(6).value = safeLVal
    End If

    ' Выстреливаем строку в Oracle
    cmdVal.Execute

    m_valCounter = m_valCounter + 1
    CheckBatchBoundary
    Exit Sub

Err_Insert_Val:
    ' Перехватываем ошибку разрыва сетевого канала (включая ORA-03113)
    If Err.Number = -2147467259 Or InStr(Err.Description, "03113") > 0 Or InStr(Err.Description, "communication channel") > 0 Then
        logger.WriteLog "[RETRY] Wi-Fi канал моргнул. Потеря связи на IVAL=" & iVal & ". Ожидание восстановления сессии..."

        Dim t As Double
        t = Timer
        Do While Timer < t + 3
            DoEvents
        Loop

        On Error Resume Next
        If conn.State = adStateOpen Then conn.Close
        conn.Open ModuleWinRegIni.DWH_CONN_STRING
        Call InitPreparedCommands
        conn.BeginTrans
        On Error GoTo Err_Insert_Val

        Resume
    Else
        ' Подробный диагностический дамп при сбое данных
        Dim errMsg As String
        errMsg = "[SQL КРИТ] Ошибка вставки: " & Err.Description & _
            " | IKEY=" & iKey & ", IVAL=" & iVal & _
            ", TP=" & typeCode & ", NM='" & Left$(name, 100) & "'" & _
            ", Len(SVL)=" & Len(sValue) & ", Len(VL)=" & Len(largeValue)
        logger.WriteLog errMsg, True
        Err.Raise Err.Number, , "SQLDriver.InsertValue -> " & Err.Description
    End If
End Sub

' НАДСТРОЙКА: WinRegPgm
' МОДУЛЬ КЛАССА: SQLDriver

' Внутренний контроллер промежуточных коммитов (БЕЗ использования опасного Mod)
' НАДСТРОЙКА: WinRegPgm
' МОДУЛЬ КЛАССА: SQLDriver -> Процедура CheckBatchBoundary
Private Sub CheckBatchBoundary()
    Dim totalRows As Long
    totalRows = m_keyCounter + m_valCounter

    If totalRows > 0 Then
        If (totalRows \ m_batchSize) * m_batchSize = totalRows Then
            On Error GoTo Err_Commit

            ' Фиксируем текущий пакет в Oracle
            conn.CommitTrans
            m_commitCounter = m_commitCounter + 1

            ' =========================================================================
            ' ИСПРАВЛЕНО: Выводим текущий текстовый путь папки в лог пакета транзакций!
            ' =========================================================================
            logger.WriteLog "[BATCH V3] CommitTrans. Строк: " & totalRows & _
                ", COMMIT WORK #" & m_commitCounter & " [Узел: " & CurrentPathSnapshot & "]", False
            ' =========================================================================

            ' Обновляем живую строку в RG.Pnts
            UpdateLiveStatus 4

            ' ДАЕМ EXCEL ГЛОТНУТЬ ВОЗДУХА (Окно не побелеет, Ctrl + Break сработает!)
            DoEvents

            ' Открываем новую транзакцию для следующего пакета строк
            conn.BeginTrans

            logger.WriteLog "[BATCH V3] BeginTrans. Всего строк: " & totalRows & ", COMMIT WORK #" & m_commitCounter, False
        End If
    End If
    Exit Sub

Err_Commit:
    logger.WriteLog "[SQL КРИТ] Фатальный сбой промежуточного коммита: " & Err.Description, True
End Sub

' Апдейт контрольных счетчиков в реальном времени внутри RG.Pnts
Private Sub UpdateLiveStatus(ByVal rcLoadCode As Integer)
    Dim sql As String
    sql = "UPDATE RG.Pnts SET NKEYS = " & m_keyCounter & ", NVALS = " & m_valCounter & _
        ", NCWRK = " & m_commitCounter & ", RCLOAD = " & rcLoadCode & " WHERE IPNT = " & m_ipnt
    conn.Execute sql
End Sub

' Финальная фиксация всей структуры реестра
Public Sub CommitFinal()
    On Error GoTo Err_Final
    conn.CommitTrans

    ' Выставляем финальный статус УСПЕХ = 0 и пишем точное время завершения TEND
    Dim sql As String
    sql = "UPDATE RG.Pnts SET NKEYS = " & m_keyCounter & ", NVALS = " & m_valCounter & _
        ", NCWRK = " & m_commitCounter & ", RCLOAD = 0, TEND = CURRENT_TIMESTAMP WHERE IPNT = " & m_ipnt
    conn.Execute sql

    logger.WriteLog "[SQL СУПЕР УСПЕХ] Загрузка снимка полностью завершена! Всего папок: " & m_keyCounter & ", значений: " & m_valCounter
    Exit Sub

Err_Final:
    logger.WriteLog "[SQL КРИТ] Ошибка финальной фиксации: " & Err.Description, True
End Sub

' Закрытие соединения
Public Sub Disconnect()
    On Error Resume Next
    If Not conn Is Nothing Then
        If conn.State = adStateOpen Then conn.Close
        Set conn = Nothing
    End If
End Sub
' Маленькая вспомогательная функция для кастомизации пустого Variant ( в самый низ класса)
Private Function CBv(val As Variant) As Variant
    CBv = val
End Function


