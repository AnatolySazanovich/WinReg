VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "DWHDriver"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' @GITHUB_EXPORT

Option Explicit

Private m_Ipnt As Long
Private m_Logger As MsgLogger
Private m_JobDD As Object

Private m_PntsDbms As String
Private m_PntsPath As String
Private m_DwhDbms As String
Private m_DwhPath As String
Private m_BlobBaseDir As String
Private m_BlobSubFolder As String
Private m_BlobDirReady As Boolean

Private m_Buf() As Variant
Private m_BufSize As Long
Private m_BufIdx As Long
Private m_BatchNum As Long

Private m_PrevNmm As Long

Private m_Idwh As Long
Private m_CntKeys As Long
Private m_CntVals As Long
Private m_CntBlobs As Long
Private m_CntSkips As Long

Private m_WbDwh As Workbook
Private m_WsDwh As Worksheet
Private m_ExcelNextRow As Long
Private m_ExcelSheetIdx As Long
Private m_MaxRowsPerSheet As Long

Private m_ConnDwh As Object
Private m_RsDwh As Object

Private m_IsConnected As Boolean

Private m_Prof As WinKernelAPI.PerfProfiler
Private Const P_FLUSH_EXCEL As Long = 1
Private Const P_FLUSH_ACCDB As Long = 2
Private Const P_SAVE_BLOB As Long = 3
Private Const INLINE_BIN_MAX_BYTES As Long = 64

Private Const CRC_BATCH_SIZE As Long = 50000

Private Const INLINE_TEXT_MAX_BYTES As Long = 2000

Private m_MaxLvl As Long
Private m_SizeS As Double
Private m_SizeT As Double
Private m_SrcDesc As String
Private m_TgtDesc As String

Private m_CrcLines() As String
Private m_CrcLineIdx As Long
Private m_CrcChunkHashes As String

Public Property Get CurrentIDWH() As Long
    CurrentIDWH = m_Idwh
End Property

Public Property Get KeysCount() As Long
    KeysCount = m_CntKeys
End Property

Public Property Get ValuesCount() As Long
    ValuesCount = m_CntVals
End Property

Public Property Get BlobsCount() As Long
    BlobsCount = m_CntBlobs
End Property

Public Sub Connect(ByVal ipnt As Long, ByRef activeLogger As MsgLogger, _
                   Optional ByVal jobDD As Object = Nothing, _
                   Optional ByVal customTitle As String = "")
    ModuleWinRegIni.InitExcelDefaultPaths
    ModuleWinRegIni.InitAccDBDefaultPaths

    m_Ipnt = ipnt
    Set m_Logger = activeLogger
    Set m_JobDD = jobDD

    m_Idwh = 0
    m_PrevNmm = 0
    m_CntKeys = 0
    m_CntVals = 0
    m_CntBlobs = 0
    m_CntSkips = 0
    m_BatchNum = 0
    m_BufIdx = 0
    m_BlobDirReady = False

    m_BufSize = ModuleWinRegIni.DWH_Excel_ReadChunkRows
    If m_BufSize <= 0 Then m_BufSize = 50000
    ReDim m_Buf(1 To m_BufSize, 1 To 5)

    m_MaxRowsPerSheet = ModuleWinRegIni.DWH_Excel_MaxRowsPerSheet
    If m_MaxRowsPerSheet <= 0 Then m_MaxRowsPerSheet = 500000

    m_PntsDbms = ModuleWinRegIni.ResolveDD("PNTS", m_JobDD)
    m_DwhDbms = ModuleWinRegIni.ResolveDD("DWH", m_JobDD)

    m_PntsPath = ResolveTargetFilePath("PNTS", m_PntsDbms)
    m_DwhPath = ResolveTargetFilePath("DWH", m_DwhDbms)

    m_BlobBaseDir = NormDir(ModuleWinRegIni.DWH_BLOB_Dir)
    m_BlobSubFolder = "IPNT_" & CStr(m_Ipnt)

    LogInfo "[WRG-DWH-001] " & LMsg( _
        "Initializing DWH storage for IPNT=" & m_Ipnt & " | PNTS=" & m_PntsDbms & " | DWH=" & m_DwhDbms, _
        "Инициализация хранилища DWH для IPNT=" & m_Ipnt & " | PNTS=" & m_PntsDbms & " | DWH=" & m_DwhDbms)

    RegisterPointInPnts customTitle

    Select Case m_DwhDbms
        Case "EXCEL"
            OpenExcelDwhTarget
        Case "ACCDB"
            OpenAccDBDwhTarget
        Case Else
            Err.Raise vbObjectError + 750, "DWHDriver.Connect", _
                "[WRG-DWH-000] " & LMsg("Unsupported DWH DBMS: ", "Неподдерживаемая среда DWH: ") & m_DwhDbms
    End Select

    Set m_Prof = WinKernelAPI.ModuleWinKernelAPI.CreatePerfProfiler()

    m_Prof.Setup 3
    m_Prof.RegisterMetric P_FLUSH_EXCEL, "DWH FlushBufferToExcel"
    m_Prof.RegisterMetric P_FLUSH_ACCDB, "DWH FlushBufferToAccDB"
    m_Prof.RegisterMetric P_SAVE_BLOB, "DWH SaveBlobToFile"

    m_IsConnected = True
End Sub

Public Sub WriteKey(ByVal lvl As Long, ByVal keyName As String)
    m_CntKeys = m_CntKeys + 1
    AppendDwhRow 1, lvl, keyName
End Sub

Public Sub WriteValue(ByVal lvl As Long, ByVal valName As String, ByVal valType As Long, _
                      ByVal strVal As String, Optional ByRef rawBytes As Variant)
    m_CntVals = m_CntVals + 1

    AppendDwhRow 2, lvl + 1, valName

    AppendDwhRow 3, lvl + 2, CStr(valType)

    Dim payload As String
    Dim hasBytes As Boolean: hasBytes = False
    If Not IsMissing(rawBytes) Then
        If IsArray(rawBytes) Then
            On Error Resume Next
            If UBound(rawBytes) >= LBound(rawBytes) Then hasBytes = True
            On Error GoTo 0
        End If
    End If

    If hasBytes Or Len(strVal) > 3900 Then
        Dim nextSeq As Long: nextSeq = m_Idwh + 1
        If hasBytes Then
            payload = SaveBinaryBlob(nextSeq, rawBytes)
        Else
            payload = SaveTextBlob(nextSeq, strVal)
        End If
    Else
        payload = strVal
    End If

    AppendDwhRow 4, lvl + 3, payload
End Sub

Public Sub WriteSkip(ByVal lvl As Long, ByVal skipCode As Long, ByVal reasonText As String)
    m_CntSkips = m_CntSkips + 1
    AppendDwhRow skipCode, lvl, reasonText
End Sub
Private Sub AppendDwhRow(ByVal tdwh As Long, ByVal nmm As Long, ByVal kmm As String)
If m_Idwh = 0 Or nmm <= m_PrevNmm Then
    m_Idwh = m_Idwh + 1
End If
m_PrevNmm = nmm

    m_BufIdx = m_BufIdx + 1

    m_Buf(m_BufIdx, 1) = m_Ipnt
    m_Buf(m_BufIdx, 2) = tdwh
    m_Buf(m_BufIdx, 3) = m_Idwh
    m_Buf(m_BufIdx, 4) = nmm

    If m_DwhDbms = "EXCEL" And Len(kmm) > 0 Then
        Dim firstCh As String: firstCh = Left$(kmm, 1)
        If firstCh = "=" Or firstCh = "+" Or firstCh = "-" Or firstCh = "@" Then
            m_Buf(m_BufIdx, 5) = "'" & kmm
        Else
            m_Buf(m_BufIdx, 5) = kmm
        End If
    Else
        m_Buf(m_BufIdx, 5) = kmm
    End If

    AccumulateDwhRow tdwh, nmm, kmm

    If m_BufIdx >= m_BufSize Then
        FlushBuffer
    End If
End Sub

Public Sub FlushBuffer()
    If m_BufIdx <= 0 Then Exit Sub
    m_BatchNum = m_BatchNum + 1

    Select Case m_DwhDbms
        Case "EXCEL"
            If Not m_Prof Is Nothing Then m_Prof.StartOp P_FLUSH_EXCEL
            FlushBufferToExcel
            If Not m_Prof Is Nothing Then m_Prof.EndOp P_FLUSH_EXCEL
        Case "ACCDB"
            If Not m_Prof Is Nothing Then m_Prof.StartOp P_FLUSH_ACCDB
            FlushBufferToAccDB
            If Not m_Prof Is Nothing Then m_Prof.EndOp P_FLUSH_ACCDB
    End Select

    LogInfo "[WRG-DWH-003] " & LMsg( _
        "Flushed DWH batch #" & m_BatchNum & ": " & m_BufIdx & " rows (total IDWH=" & m_Idwh & ")", _
        "Пакет DWH #" & m_BatchNum & " сброшен: " & m_BufIdx & " строк (всего IDWH=" & m_Idwh & ")")

    m_BufIdx = 0
End Sub

Public Sub Disconnect(Optional ByVal rcLoad As Long = 0)
    If Not m_IsConnected Then Exit Sub

    If m_BufIdx > 0 Then FlushBuffer

    If m_DwhDbms = "EXCEL" Then
        If Not m_WbDwh Is Nothing Then
            LogInfo "[WRG-DWH-004] " & LMsg("Saving DWH workbook to disk...", "Сохранение книги DWH на диск...")
            m_WbDwh.Save
            m_WbDwh.Close False
            Set m_WsDwh = Nothing
            Set m_WbDwh = Nothing
        End If
    ElseIf m_DwhDbms = "ACCDB" Then
        If Not m_RsDwh Is Nothing Then
            If m_RsDwh.State = 1 Then m_RsDwh.Close
            Set m_RsDwh = Nothing
        End If
        If Not m_ConnDwh Is Nothing Then
            If m_ConnDwh.State = 1 Then m_ConnDwh.Close
            Set m_ConnDwh = Nothing
        End If
    End If

    If Not m_Prof Is Nothing Then
        m_Prof.WriteReport m_Logger, LMsg("DWH DRIVER I/O PROFILE (QPC)", "ПРОФИЛЬ ВВОДА-ВЫВОДА DWH-ДРАЙВЕРА (QPC)"), ModuleWinRegIni.DWH_LANG
        Set m_Prof = Nothing
    End If

    FinalizePointInPnts rcLoad

    LogInfo "[WRG-DWH-005] " & LMsg( _
        "DWH load complete! Records: " & m_Idwh & " (Keys: " & m_CntKeys & ", Values: " & m_CntVals & ", BLOBs: " & m_CntBlobs & ", RCLOAD=" & rcLoad & ")", _
        "Загрузка в DWH завершена! Записей: " & m_Idwh & " (Ключей: " & m_CntKeys & ", Значений: " & m_CntVals & ", BLOB: " & m_CntBlobs & ", RCLOAD=" & rcLoad & ")")

    m_IsConnected = False
End Sub

Private Sub OpenExcelDwhTarget()
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(m_DwhPath) Then
        ModuleSQLExcel.SQLExcel "ReCreate_RG_DWH.SQLExcel", m_Logger
    End If
    Set fso = Nothing

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Set m_WbDwh = Workbooks.Open(m_DwhPath, ReadOnly:=False)
    m_ExcelSheetIdx = m_WbDwh.Worksheets.Count
    Set m_WsDwh = m_WbDwh.Worksheets(m_ExcelSheetIdx)

    Dim lastRow As Long
    lastRow = m_WsDwh.Cells(m_WsDwh.Rows.Count, 1).End(xlUp).Row
    If lastRow < 1 Then lastRow = 1
    m_ExcelNextRow = lastRow + 1
End Sub

Private Sub FlushBufferToExcel()
    If m_ExcelNextRow + m_BufIdx - 1 > m_MaxRowsPerSheet Then
        m_ExcelSheetIdx = m_ExcelSheetIdx + 1
        Dim newWs As Worksheet
        Set newWs = m_WbDwh.Worksheets.Add(After:=m_WsDwh)
        newWs.name = "DWH_" & m_ExcelSheetIdx
        m_WsDwh.Rows(1).Copy Destination:=newWs.Rows(1)
        Set m_WsDwh = newWs
        m_ExcelNextRow = 2
    End If

    If m_BufIdx = m_BufSize Then
        m_WsDwh.Cells(m_ExcelNextRow, 1).Resize(m_BufIdx, 5).value = m_Buf
    Else
        Dim partArr() As Variant
        ReDim partArr(1 To m_BufIdx, 1 To 5)
        Dim r As Long, c As Long
        For r = 1 To m_BufIdx
            For c = 1 To 5
                partArr(r, c) = m_Buf(r, c)
            Next c
        Next r
        m_WsDwh.Cells(m_ExcelNextRow, 1).Resize(m_BufIdx, 5).value = partArr
    End If

    m_ExcelNextRow = m_ExcelNextRow + m_BufIdx
End Sub

Private Sub OpenAccDBDwhTarget()
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(m_DwhPath) Then
        Set fso = Nothing
        Err.Raise vbObjectError + 751, "DWHDriver.OpenAccDBDwhTarget", _
            "[WRG-DWH-010] " & LMsg("Access DWH database not found: ", "База Access DWH не найдена: ") & m_DwhPath
    End If
    Set fso = Nothing

    Set m_ConnDwh = CreateObject("ADODB.Connection")
    m_ConnDwh.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & m_DwhPath & ";Persist Security Info=False;"

    Set m_RsDwh = CreateObject("ADODB.Recordset")
    m_RsDwh.Open "SELECT IPNT, TDWH, IDWH, Nmm, Kmm FROM DWH WHERE 1=0", m_ConnDwh, 1, 3
End Sub
Private Sub FlushBufferToAccDB()
    Dim r As Long
    For r = 1 To m_BufIdx
        m_RsDwh.AddNew
        m_RsDwh.Fields(0).value = m_Buf(r, 1)
        m_RsDwh.Fields(1).value = m_Buf(r, 2)
        m_RsDwh.Fields(2).value = m_Buf(r, 3)
        m_RsDwh.Fields(3).value = m_Buf(r, 4)
        m_RsDwh.Fields(4).value = m_Buf(r, 5)
    Next r
    m_RsDwh.UpdateBatch
End Sub

Private Sub EnsureBlobFolder()
    If m_BlobDirReady Then Exit Sub
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    Dim baseClean As String: baseClean = Left$(m_BlobBaseDir, Len(m_BlobBaseDir) - 1)
    If Not fso.FolderExists(baseClean) Then fso.CreateFolder baseClean
    Dim subFull As String: subFull = m_BlobBaseDir & m_BlobSubFolder
    If Not fso.FolderExists(subFull) Then fso.CreateFolder subFull
    Set fso = Nothing
    m_BlobDirReady = True
End Sub

Private Sub RegisterPointInPnts(ByVal customTitle As String)
    If m_PntsDbms = "EXCEL" Then
        Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
        If Not fso.FileExists(m_PntsPath) Then
            ModuleSQLExcel.SQLExcel "ReCreate_RG_Pnts.SQLExcel", m_Logger
        End If
        Set fso = Nothing

        Dim wbP As Workbook: Set wbP = Workbooks.Open(m_PntsPath, ReadOnly:=False)
        Dim wsP As Worksheet: Set wsP = wbP.Worksheets(1)
        Dim lastR As Long: lastR = wsP.Cells(wsP.Rows.Count, 1).End(xlUp).Row
        Dim r As Long

        For r = 2 To lastR
            If CLng(val(wsP.Cells(r, 1).value)) = m_Ipnt Then
                Dim prevDt As String: prevDt = CStr(wsP.Cells(r, 3).value)
                Dim prevRc As String: prevRc = CStr(wsP.Cells(r, 2).value)
                wbP.Close False
                Err.Raise vbObjectError + 701, "DWHDriver.RegisterPointInPnts", _
                    "[WRG-DWH-002] " & LMsg( _
                        "Snapshot IPNT=" & m_Ipnt & " already exists in TS_RG_Pnts.xlsx (TSTART=" & prevDt & ", RCLOAD=" & prevRc & ").", _
                        "Точка IPNT=" & m_Ipnt & " уже существует в TS_RG_Pnts.xlsx (TSTART=" & prevDt & ", RCLOAD=" & prevRc & ").")
            End If
        Next r

        Dim newR As Long: newR = lastR + 1
        SetPntsFieldByHeader wsP, newR, "IPNT", m_Ipnt
        SetPntsFieldByHeader wsP, newR, "RCLOAD", 99
        SetPntsFieldByHeader wsP, newR, "TSTART", Now
        SetPntsFieldByHeader wsP, newR, "USR", Environ$("USERNAME")
        SetPntsFieldByHeader wsP, newR, "OSVER", Application.OperatingSystem
        If Len(Trim$(customTitle)) > 0 Then SetPntsFieldByHeader wsP, newR, "TITLE", customTitle

        wbP.Save
        wbP.Close False
    ElseIf m_PntsDbms = "ACCDB" Then
        Dim Cn As Object: Set Cn = CreateObject("ADODB.Connection")
        Cn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & m_PntsPath & ";"
        Dim rs As Object: Set rs = Cn.Execute("SELECT COUNT(*) FROM PNTS WHERE IPNT=" & m_Ipnt)
        If CLng(rs.Fields(0).value) > 0 Then
            rs.Close: Cn.Close
            Err.Raise vbObjectError + 701, "DWHDriver.RegisterPointInPnts", _
                "[WRG-DWH-002] " & LMsg("Snapshot IPNT=" & m_Ipnt & " already exists in PNTS.", "Точка IPNT=" & m_Ipnt & " уже существует в PNTS.")
        End If
        rs.Close
        Cn.Execute "INSERT INTO PNTS (IPNT, RCLOAD, TSTART) VALUES (" & m_Ipnt & ", 99, Now())"
        Cn.Close
    End If

    Dim srcDesc As String
    If Len(Trim$(customTitle)) > 0 Then
        srcDesc = Trim$(customTitle)
    Else
        srcDesc = "IPNT=" & CStr(m_Ipnt)
    End If

    Dim tgtDesc As String
    tgtDesc = "DWH=" & m_DwhDbms & ";PNTS=" & m_PntsDbms

    Dim initSrcBytes As Double: initSrcBytes = 0#
    If Left$(srcDesc, 8) = "LL Hive:" Then
        Dim hiveFile As String
        hiveFile = Trim$(Mid$(srcDesc, 9))
        If Len(hiveFile) > 0 Then
            On Error Resume Next
            initSrcBytes = CDbl(FileLen(hiveFile))
            On Error GoTo 0
        End If
    End If

    InitIntegrityTracker srcDesc, tgtDesc, initSrcBytes
End Sub

Private Sub FinalizePointInPnts(ByVal rcLoad As Long)
    On Error Resume Next
    If m_PntsDbms = "EXCEL" Then
        Dim wbP As Workbook: Set wbP = Workbooks.Open(m_PntsPath, ReadOnly:=False)
        Dim wsP As Worksheet: Set wsP = wbP.Worksheets(1)
        Dim lastR As Long: lastR = wsP.Cells(wsP.Rows.Count, 1).End(xlUp).Row
        Dim r As Long
        Dim crcS As String

        For r = lastR To 2 Step -1
            If CLng(val(wsP.Cells(r, 1).value)) = m_Ipnt Then
                crcS = FinalizeSourceCrc()

                SetPntsFieldByHeader wsP, r, "RCLOAD", rcLoad
                SetPntsFieldByHeader wsP, r, "TEND", Now
                SetPntsFieldByHeader wsP, r, "NKEYS", m_CntKeys
                SetPntsFieldByHeader wsP, r, "NVALS", m_CntVals
                SetPntsFieldByHeader wsP, r, "MAXLVL", m_MaxLvl
                SetPntsFieldByHeader wsP, r, "SizeS", m_SizeS
                SetPntsFieldByHeader wsP, r, "SizeT", m_SizeT
                SetPntsFieldByHeader wsP, r, "CRCS", crcS
                SetPntsFieldByHeader wsP, r, "CRCT", ""
                SetPntsFieldByHeader wsP, r, "SRC", m_SrcDesc
                SetPntsFieldByHeader wsP, r, "TGT", m_TgtDesc
                Exit For
            End If
        Next r

        wbP.Save
        wbP.Close False
    ElseIf m_PntsDbms = "ACCDB" Then
        Dim Cn As Object: Set Cn = CreateObject("ADODB.Connection")
        Cn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & m_PntsPath & ";"
        Cn.Execute "UPDATE PNTS SET RCLOAD=" & rcLoad & ", TEND=Now() WHERE IPNT=" & m_Ipnt
        Cn.Close
    End If
    On Error GoTo 0
End Sub

Private Sub SetPntsFieldByHeader(ByRef ws As Worksheet, ByVal RowIdx As Long, ByVal colHeader As String, ByVal valToSet As Variant)
    Dim maxCol As Long: maxCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Dim c As Long
    For c = 1 To maxCol
        If UCase$(Trim$(CStr(ws.Cells(1, c).value))) = UCase$(colHeader) Then
            ws.Cells(RowIdx, c).value = valToSet
            Exit Sub
        End If
    Next c
End Sub

Private Function ResolveTargetFilePath(ByVal ddName As String, ByVal Dbms As String) As String
    Dim customPath As String
    customPath = ModuleWinRegIni.ResolveDD_Param(ddName, "PATH", m_JobDD, "")
    If Len(customPath) > 0 Then
        ResolveTargetFilePath = customPath
        Exit Function
    End If

    Select Case UCase$(ddName)
        Case "PNTS"
            If Dbms = "ACCDB" Then
                ResolveTargetFilePath = NormDir(ModuleWinRegIni.DWH_AccDB_Pnts) & "TS_RG_Pnts.accdb"
            Else
                ResolveTargetFilePath = NormDir(ModuleWinRegIni.DWH_Excel_Pnts) & "TS_RG_Pnts.xlsx"
            End If
        Case "DWH"
            If Dbms = "ACCDB" Then
                ResolveTargetFilePath = NormDir(ModuleWinRegIni.DWH_AccDB_DWH) & "TS_RG_DWH.accdb"
            Else
                ResolveTargetFilePath = NormDir(ModuleWinRegIni.DWH_Excel_DWH) & "TS_RG_DWH.xlsx"
            End If
    End Select
End Function

Private Function NormDir(ByVal p As String) As String
    p = Trim$(p)
    If Right$(p, 1) <> "\" Then p = p & "\"
    NormDir = p
End Function

Private Sub LogInfo(ByVal msg As String)
    If Not m_Logger Is Nothing Then m_Logger.WriteLog msg
End Sub
Private Function SaveBinaryBlob( _
    ByVal seqId As Long, _
    ByRef rawBytes As Variant) As String

    Dim bArr() As Byte
    Dim lb As Long, ub As Long, byteLen As Long

    On Error GoTo EmptyBin
    bArr = rawBytes
    lb = LBound(bArr)
    ub = UBound(bArr)
    On Error GoTo 0

    If ub < lb Then GoTo EmptyBin
    byteLen = ub - lb + 1

    If byteLen <= INLINE_BIN_MAX_BYTES Then
        SaveBinaryBlob = "HEX:" & BytesToHex(bArr, lb, ub)
        Exit Function
    End If

    Dim shaHex As String
    shaHex = Sha256Bytes(bArr)

    EnsureCasFolder
    Dim relPath As String
    relPath = "CAS\" & shaHex & ".bin"
    Dim fullPath As String
    fullPath = m_BlobBaseDir & relPath

    If Len(Dir$(fullPath, vbNormal)) = 0 Then
        m_CntBlobs = m_CntBlobs + 1
        Dim ff As Integer: ff = FreeFile
        If Not m_Prof Is Nothing Then m_Prof.StartOp P_SAVE_BLOB

        Open fullPath For Binary Access Write As #ff
        Put #ff, , bArr
        Close #ff

        If Not m_Prof Is Nothing Then m_Prof.EndOp P_SAVE_BLOB
    End If
    SaveBinaryBlob = FormatBlobRef(CDbl(byteLen), relPath)

    Exit Function

EmptyBin:
    SaveBinaryBlob = "HEX:"
End Function

Private Function FormatBlobRef( _
    ByVal byteLen As Double, _
    ByVal relPath As String) As String

    Dim lenStr As String
    If byteLen < 10000000000# Then
        lenStr = Right$("0000000000" & Format$(byteLen, "0"), 10)
    Else
        lenStr = Format$(byteLen, "0")
    End If

    FormatBlobRef = "BLOB:LEN=" & lenStr & "|" & relPath
End Function

Private Sub EnsureCasFolder()
    Dim casDir As String
    casDir = m_BlobBaseDir & "CAS"
    If Len(Dir$(m_BlobBaseDir, vbDirectory)) = 0 Then MkDir m_BlobBaseDir
    If Len(Dir$(casDir, vbDirectory)) = 0 Then MkDir casDir
End Sub

Private Function BytesToHex( _
    ByRef bArr() As Byte, _
    ByVal lb As Long, _
    ByVal ub As Long) As String

    Dim byteLen As Long: byteLen = ub - lb + 1
    Dim outStr As String: outStr = Space$(byteLen * 2)
    Dim hexTbl As String: hexTbl = "0123456789ABCDEF"
    Dim i As Long, pos As Long, v As Long

    pos = 1
    For i = lb To ub
        v = CLng(bArr(i))
        Mid$(outStr, pos, 1) = Mid$(hexTbl, (v \ 16) + 1, 1)
        Mid$(outStr, pos + 1, 1) = Mid$(hexTbl, (v And 15) + 1, 1)
        pos = pos + 2
    Next i

    BytesToHex = outStr
End Function

Private Function SaveTextBlob( _
    ByVal seqId As Long, _
    ByVal longText As String) As String

    Dim bArr() As Byte
    bArr = StringToUtf8Bytes(longText)

    Dim lb As Long, ub As Long, byteLen As Long
    On Error GoTo EmptyTxt
    lb = LBound(bArr)
    ub = UBound(bArr)
    On Error GoTo 0

    If ub < lb Then GoTo EmptyTxt
    byteLen = ub - lb + 1

    If byteLen <= INLINE_TEXT_MAX_BYTES Then
        SaveTextBlob = longText
        Exit Function
    End If

    Dim shaHex As String
    shaHex = Sha256Bytes(bArr)

    EnsureCasFolder
    Dim relPath As String
    relPath = "CAS\" & shaHex & ".txt"
    Dim fullPath As String
    fullPath = m_BlobBaseDir & relPath

    If Len(Dir$(fullPath, vbNormal)) = 0 Then
        m_CntBlobs = m_CntBlobs + 1
        Dim ff As Integer: ff = FreeFile
        If Not m_Prof Is Nothing Then m_Prof.StartOp P_SAVE_BLOB

        Open fullPath For Binary Access Write As #ff
        Put #ff, , bArr
        Close #ff

        If Not m_Prof Is Nothing Then m_Prof.EndOp P_SAVE_BLOB
    End If
        SaveTextBlob = FormatBlobRef(CDbl(byteLen), relPath)

    Exit Function

EmptyTxt:
    SaveTextBlob = ""
End Function

Private Function StringToUtf8Bytes(ByVal text As String) As Byte()
    Dim emptyArr() As Byte
    If Len(text) = 0 Then
        StringToUtf8Bytes = emptyArr
        Exit Function
    End If

    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.WriteText text
    stm.Position = 0
    stm.Type = 1

    If stm.Size > 3 Then
        stm.Position = 3
        StringToUtf8Bytes = stm.Read
    Else
        StringToUtf8Bytes = emptyArr
    End If

    stm.Close
    Set stm = Nothing
End Function
Public Sub InitIntegrityTracker( _
    ByVal srcDesc As String, _
    ByVal tgtDesc As String, _
    Optional ByVal initialSourceBytes As Double = 0#)

    m_MaxLvl = 0
    m_SizeS = initialSourceBytes
    m_SizeT = 0#
    m_SrcDesc = Left$(srcDesc, 255)
    m_TgtDesc = Left$(tgtDesc, 64)

    ReDim m_CrcLines(0 To CRC_BATCH_SIZE - 1)
    m_CrcLineIdx = 0
    m_CrcChunkHashes = ""
End Sub

Public Sub AddSourceBytes(ByVal byteCount As Double)
    If byteCount > 0# Then m_SizeS = m_SizeS + byteCount
End Sub

Public Sub AccumulateDwhRow( _
    ByVal tdwh As Long, _
    ByVal nmm As Long, _
    ByVal kmm As String)

    If nmm > m_MaxLvl Then m_MaxLvl = nmm

    m_SizeT = m_SizeT + CDbl(Len(kmm))
    If tdwh = 4 And Left$(kmm, 5) = "BLOB:" Then
        m_SizeT = m_SizeT + ExtractBlobLen(kmm)
    End If

    m_CrcLines(m_CrcLineIdx) = CStr(tdwh) & "|" & CStr(nmm) & "|" & kmm
    m_CrcLineIdx = m_CrcLineIdx + 1

    If m_CrcLineIdx >= CRC_BATCH_SIZE Then
        FlushCrcChunk
    End If
End Sub

Private Sub FlushCrcChunk()
    If m_CrcLineIdx <= 0 Then Exit Sub

    If m_CrcLineIdx < CRC_BATCH_SIZE Then
        ReDim Preserve m_CrcLines(0 To m_CrcLineIdx - 1)
    End If

    Dim h As String
    h = Sha256Utf8String(Join(m_CrcLines, vbLf))
    If Len(m_CrcChunkHashes) = 0 Then
        m_CrcChunkHashes = h
    Else
        m_CrcChunkHashes = m_CrcChunkHashes & vbLf & h
    End If

    ReDim m_CrcLines(0 To CRC_BATCH_SIZE - 1)
    m_CrcLineIdx = 0
End Sub

Public Function FinalizeSourceCrc() As String
    FlushCrcChunk
    FinalizeSourceCrc = Sha256Utf8String(m_CrcChunkHashes)
End Function
Private Function ExtractBlobLen(ByVal kmm As String) As Double
    Dim p1 As Long, p2 As Long
    p1 = InStr(1, kmm, "LEN=", vbTextCompare)
    If p1 = 0 Then Exit Function
    p1 = p1 + 4
    p2 = InStr(p1, kmm, "|")
    If p2 = 0 Then p2 = Len(kmm) + 1
    ExtractBlobLen = val(Mid$(kmm, p1, p2 - p1))
End Function

