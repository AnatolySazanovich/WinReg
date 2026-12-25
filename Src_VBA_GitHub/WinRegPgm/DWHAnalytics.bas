Attribute VB_Name = "DWHAnalytics"
' @GITHUB_EXPORT

Option Explicit

Private Type TDwhStreamCursor
    ipnt As Long
    Dbms As String
    Cn As Object
    rs As Object
    wb As Workbook
    WsIdx As Long
    DataArr As Variant
    RowIdx As Long
    RowMax As Long
    IsEof As Boolean

    StackK() As String
    StackN() As Long
    MaxCap As Long

    HasItem As Boolean
    CompKey As String
    keyLvl As Long
    valType As Long
    valName As String
    ShortVal As String
    KeyPath As String
    SortPath As String
    idwh As Long
    LongVal As String
    BranchPrefix As String
End Type

Private m_Prof As WinKernelAPI.PerfProfiler
Private Const P_STREAM_READ As Long = 1
Private Const P_MERGE_CMP As Long = 2
Private Const P_FLUSH_CC As Long = 3
Public Sub BuildDwhToCC( _
    ByVal ipnt1 As Long, _
    ByVal ipnt2 As Long, _
    Optional ByVal jobDD As Object = Nothing, _
    Optional ByVal onlyChanges As Boolean = False, _
    Optional ByVal branchFilter As String = "")

    Dim tStart As Double: tStart = Timer
    ModuleWinRegIni.InitExcelDefaultPaths
    ModuleWinRegIni.InitAccDBDefaultPaths

    Dim logObj As New MsgLogger
    logObj.Setup 3, "Logs\BuildDwhToCC_" & ipnt1 & "_vs_" & ipnt2 & "_" & Format$(Now, "yyyymmdd_hhnnss") & ".log"

    On Error GoTo ErrHandler

    Dim dwhDbms As String: dwhDbms = ModuleWinRegIni.ResolveDD("DWH", jobDD)
    Dim ccDbms As String: ccDbms = ModuleWinRegIni.ResolveDD("CC", jobDD)

    Set m_Prof = WinKernelAPI.ModuleWinKernelAPI.CreatePerfProfiler()
    m_Prof.Setup 3
    m_Prof.RegisterMetric P_STREAM_READ, "DWH StreamRead (GetRows)"
    m_Prof.RegisterMetric P_MERGE_CMP, "DWH StreamMergeJoin (3D)"
    m_Prof.RegisterMetric P_FLUSH_CC, "DWH DirectWriteCC (I/O)"

    logObj.WriteLog "[DWH CC] " & LMsg( _
        "Starting streaming 2-way Merge Join from DWH (" & dwhDbms & ") to CC (" & ccDbms & "): IPNT1=" & ipnt1 & " vs IPNT2=" & ipnt2, _
        "—Ú‡Ú ÔÓÚÓÍÓ‚Ó„Ó 2-ÒÚÓÓÌÌÂ„Ó Merge Join ËÁ DWH (" & dwhDbms & ") ‚ CC (" & ccDbms & "): IPNT1=" & ipnt1 & " vs IPNT2=" & ipnt2)

    Dim curA As TDwhStreamCursor, curB As TDwhStreamCursor
    OpenDwhCursor curA, ipnt1, dwhDbms, jobDD, branchFilter
    OpenDwhCursor curB, ipnt2, dwhDbms, jobDD, branchFilter

    Dim wbCC As Workbook, wsCC As Worksheet, nextRow As Long
    Dim cnCC As Object, rsCC As Object, fldsCC(0 To 15) As Object
    OpenCCTarget ccDbms, jobDD, logObj, wbCC, wsCC, nextRow, cnCC, rsCC, fldsCC

    Dim chunkSz As Long: chunkSz = 25000
    Dim buf() As Variant: ReDim buf(1 To chunkSz, 1 To 16)
    Dim bIdx As Long: bIdx = 0
    Dim cnt1 As Long, cnt2 As Long, cnt3 As Long
    Dim cmpRes As Long

    AdvanceCursor curA
    AdvanceCursor curB

    m_Prof.StartOp P_MERGE_CMP
    Do While curA.HasItem Or curB.HasItem
        bIdx = bIdx + 1

        If curA.HasItem And curB.HasItem Then
            cmpRes = StrComp(curA.CompKey, curB.CompKey, vbTextCompare)
            If cmpRes = 0 Then
                FillCCRowBoth buf, bIdx, curA, curB, ccDbms
                cnt3 = cnt3 + 1
                If onlyChanges And buf(bIdx, 2) = 0 And buf(bIdx, 3) = 0 Then
                    bIdx = bIdx - 1
                End If
                m_Prof.EndOp P_MERGE_CMP: AdvanceCursor curA: AdvanceCursor curB: m_Prof.StartOp P_MERGE_CMP

            ElseIf cmpRes < 0 Then
                FillCCRowSingle buf, bIdx, curA, True, ccDbms
                cnt2 = cnt2 + 1
                m_Prof.EndOp P_MERGE_CMP: AdvanceCursor curA: m_Prof.StartOp P_MERGE_CMP
            Else
                FillCCRowSingle buf, bIdx, curB, False, ccDbms
                cnt1 = cnt1 + 1
                m_Prof.EndOp P_MERGE_CMP: AdvanceCursor curB: m_Prof.StartOp P_MERGE_CMP
            End If
        ElseIf curA.HasItem Then
            FillCCRowSingle buf, bIdx, curA, True, ccDbms
            cnt2 = cnt2 + 1
            m_Prof.EndOp P_MERGE_CMP: AdvanceCursor curA: m_Prof.StartOp P_MERGE_CMP
        Else
            FillCCRowSingle buf, bIdx, curB, False, ccDbms
            cnt1 = cnt1 + 1
            m_Prof.EndOp P_MERGE_CMP: AdvanceCursor curB: m_Prof.StartOp P_MERGE_CMP
        End If

        If bIdx >= chunkSz Then
            m_Prof.EndOp P_MERGE_CMP
            m_Prof.StartOp P_FLUSH_CC
            FlushCCChunk buf, bIdx, ccDbms, wsCC, nextRow, rsCC, fldsCC
            m_Prof.EndOp P_FLUSH_CC
            bIdx = 0
            If ((cnt1 + cnt2 + cnt3) Mod 250000) = 0 Then
                DoEvents
                logObj.WriteLog "[DWH CC PROGRESS] Processed " & (cnt1 + cnt2 + cnt3) & " items..."
            End If
            m_Prof.StartOp P_MERGE_CMP
        End If
    Loop
    m_Prof.EndOp P_MERGE_CMP

    If bIdx > 0 Then
        m_Prof.StartOp P_FLUSH_CC
        FlushCCChunk buf, bIdx, ccDbms, wsCC, nextRow, rsCC, fldsCC
        m_Prof.EndOp P_FLUSH_CC
    End If

    CloseDwhCursor curA
    CloseDwhCursor curB
    CloseCCTarget ccDbms, wbCC, wsCC, cnCC, rsCC

    Dim elSec As Double: elSec = ModuleWinRegPgm.CalcElapsedSeconds(tStart)
    logObj.WriteLog "[" & LMsg("DWH CC TOTAL", "DWH CC »“Œ√Œ") & "] " & _
        "Total=" & (cnt1 + cnt2 + cnt3) & " (CCK3=" & cnt3 & ", CCK2=" & cnt2 & ", CCK1=" & cnt1 & ")"
    logObj.WriteLog "[" & LMsg("DWH CC OK", "DWH CC ”—œ≈’") & "] " & LMsg( _
        "Streaming 3D comparison completed in " & ModuleWinRegPgm.FormatElapsedTime(elSec), _
        "œÓÚÓÍÓ‚ÓÂ 3D-Ò‡‚ÌÂÌËÂ Á‡‚Â¯ÂÌÓ Á‡ " & ModuleWinRegPgm.FormatElapsedTime(elSec))

    m_Prof.WriteReport logObj, LMsg("DWH STREAMING 3D PROFILE (QPC)", "œ–Œ‘»À‹ œŒ“Œ Œ¬Œ√Œ 3D-—–¿¬Õ≈Õ»ﬂ DWH (QPC)"), ModuleWinRegIni.DWH_LANG
    Set m_Prof = Nothing
    Set logObj = Nothing
    Exit Sub

ErrHandler:
    Dim errDesc As String: errDesc = Err.Number & " - " & Err.Description
    logObj.WriteLog "[" & LMsg("CRIT DWH CC", " –»“ DWH CC") & "] " & LMsg("Fatal error: ", "‘‡Ú‡Î¸Ì˚È Ò·ÓÈ: ") & errDesc, True
    On Error Resume Next
    CloseDwhCursor curA
    CloseDwhCursor curB
    CloseCCTarget ccDbms, wbCC, wsCC, cnCC, rsCC
    Set m_Prof = Nothing
    Set logObj = Nothing
    Err.Raise vbObjectError + 770, "DWHAnalytics.BuildDwhToCC", errDesc
End Sub
Private Sub OpenDwhCursor(ByRef cur As TDwhStreamCursor, ByVal ipnt As Long, ByVal dwhDbms As String, _
                          ByVal jobDD As Object, Optional ByVal branchFilter As String = "")
    cur.ipnt = ipnt
    cur.Dbms = dwhDbms
    cur.BranchPrefix = Trim$(branchFilter)
    If Right$(cur.BranchPrefix, 1) = "\" Then cur.BranchPrefix = Left$(cur.BranchPrefix, Len(cur.BranchPrefix) - 1)

    cur.MaxCap = 64
    ReDim cur.StackK(0 To cur.MaxCap)
    ReDim cur.StackN(0 To cur.MaxCap)
    cur.RowIdx = 1
    cur.RowMax = 0
    cur.IsEof = False
    cur.HasItem = False

    Dim customPath As String: customPath = ModuleWinRegIni.ResolveDD_Param("DWH", "PATH", jobDD, "")
    If dwhDbms = "EXCEL" Then
        If Len(customPath) = 0 Then customPath = NormDir(ModuleWinRegIni.DWH_Excel_DWH) & "TS_RG_DWH.xlsx"
        Set cur.wb = Workbooks.Open(customPath, ReadOnly:=True)
        cur.WsIdx = 0
    ElseIf dwhDbms = "ACCDB" Then
        If Len(customPath) = 0 Then customPath = NormDir(ModuleWinRegIni.DWH_AccDB_DWH) & "TS_RG_DWH.accdb"
        Set cur.Cn = CreateObject("ADODB.Connection")
        cur.Cn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & customPath & ";"
        Set cur.rs = CreateObject("ADODB.Recordset")
        cur.rs.Open "SELECT TDWH, IDWH, Nmm, Kmm FROM DWH WHERE IPNT=" & ipnt & " ORDER BY IDWH ASC, Nmm ASC", cur.Cn, 0, 1
    End If
End Sub

Private Sub CloseDwhCursor(ByRef cur As TDwhStreamCursor)
    On Error Resume Next
    If Not cur.rs Is Nothing Then If cur.rs.State = 1 Then cur.rs.Close: Set cur.rs = Nothing
    If Not cur.Cn Is Nothing Then If cur.Cn.State = 1 Then cur.Cn.Close: Set cur.Cn = Nothing
    If Not cur.wb Is Nothing Then cur.wb.Close False: Set cur.wb = Nothing
    On Error GoTo 0
End Sub

Private Function FetchNextRawRow(ByRef cur As TDwhStreamCursor, ByRef tdwh As Long, ByRef idwh As Long, ByRef nmm As Long, ByRef kmm As String) As Boolean
    If cur.IsEof Then Exit Function
    m_Prof.StartOp P_STREAM_READ

    If cur.Dbms = "ACCDB" Then
        Do While cur.RowIdx > cur.RowMax
            If cur.rs.EOF Then
                cur.IsEof = True
                m_Prof.EndOp P_STREAM_READ
                Exit Function
            End If
            cur.DataArr = cur.rs.GetRows(50000)
            cur.RowIdx = 0
            cur.RowMax = UBound(cur.DataArr, 2)
        Loop
        tdwh = CLng(cur.DataArr(0, cur.RowIdx))
        idwh = CLng(cur.DataArr(1, cur.RowIdx))
        nmm = CLng(cur.DataArr(2, cur.RowIdx))
        kmm = CStr(cur.DataArr(3, cur.RowIdx) & "")
        cur.RowIdx = cur.RowIdx + 1
        FetchNextRawRow = True

    ElseIf cur.Dbms = "EXCEL" Then
        Do
            Do While cur.RowIdx <= cur.RowMax
                Dim r As Long: r = cur.RowIdx
                cur.RowIdx = cur.RowIdx + 1
                If CLng(val(cur.DataArr(r, 1))) = cur.ipnt Then
                    tdwh = CLng(cur.DataArr(r, 2))
                    idwh = CLng(cur.DataArr(r, 3))
                    nmm = CLng(cur.DataArr(r, 4))
                    kmm = CStr(cur.DataArr(r, 5))
                    FetchNextRawRow = True
                    m_Prof.EndOp P_STREAM_READ
                    Exit Function
                End If
            Loop
            cur.WsIdx = cur.WsIdx + 1
            If cur.WsIdx > cur.wb.Worksheets.Count Then
                cur.IsEof = True
                m_Prof.EndOp P_STREAM_READ
                Exit Function
            End If
            Dim ws As Worksheet: Set ws = cur.wb.Worksheets(cur.WsIdx)
            Dim lastR As Long: lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
            If lastR >= 2 Then
                cur.DataArr = ws.Range(ws.Cells(2, 1), ws.Cells(lastR, 5)).value
                cur.RowIdx = 1
                cur.RowMax = UBound(cur.DataArr, 1)
            Else
                cur.RowIdx = 1: cur.RowMax = 0
            End If
        Loop
    End If

    m_Prof.EndOp P_STREAM_READ
End Function

Private Sub AdvanceCursor(ByRef cur As TDwhStreamCursor)
    Dim tdwh As Long, idwh As Long, nmm As Long, kmm As String
    Dim clr As Long, i As Long

    cur.HasItem = False
    Do While FetchNextRawRow(cur, tdwh, idwh, nmm, kmm)
        If nmm > cur.MaxCap - 4 Then
            cur.MaxCap = nmm + 64
            ReDim Preserve cur.StackK(0 To cur.MaxCap)
            ReDim Preserve cur.StackN(0 To cur.MaxCap)
        End If

        Select Case tdwh
            Case 1
                cur.StackK(nmm) = kmm
                cur.StackN(nmm) = cur.StackN(nmm) + 1
                For clr = nmm + 1 To cur.MaxCap
                    cur.StackK(clr) = "": cur.StackN(clr) = 0
                Next clr
            Case 2
                cur.valName = kmm
                cur.StackN(nmm) = cur.StackN(nmm) + 1
            Case 3
                cur.valType = CLng(val(kmm))

            Case 4
                cur.keyLvl = IIf(nmm - 3 < 1, 1, nmm - 3)
                cur.KeyPath = cur.StackK(1)
                cur.SortPath = Format$(cur.StackN(1), "00000")
                For i = 2 To cur.keyLvl
                    cur.KeyPath = cur.KeyPath & "\" & cur.StackK(i)
                    cur.SortPath = cur.SortPath & "." & Format$(cur.StackN(i), "00000")
                Next i
                cur.SortPath = cur.SortPath & "." & Format$(cur.StackN(cur.keyLvl + 1), "00000")

                If Len(cur.BranchPrefix) > 0 Then
                    Dim pLen As Long: pLen = Len(cur.BranchPrefix)
                    If StrComp(cur.KeyPath, cur.BranchPrefix, vbTextCompare) <> 0 Then
                        If StrComp(Left$(cur.KeyPath, pLen + 1), cur.BranchPrefix & "\", vbTextCompare) <> 0 Then
                            GoTo ContinueFetch
                        End If
                    End If
                End If

                If Left$(kmm, 5) = "BLOB:" Or Len(kmm) > 255 Then
                    cur.ShortVal = Left$(kmm, 255): cur.LongVal = kmm
                Else
                    cur.ShortVal = kmm: cur.LongVal = ""
                End If
                cur.idwh = idwh
                cur.CompKey = cur.KeyPath & vbTab & cur.valName
                cur.HasItem = True
                Exit Sub
        End Select
ContinueFetch:
    Loop
End Sub

Private Sub OpenCCTarget(ByVal ccDbms As String, ByVal jobDD As Object, ByRef logObj As MsgLogger, _
                         ByRef wbCC As Workbook, ByRef wsCC As Worksheet, ByRef nextRow As Long, _
                         ByRef cnCC As Object, ByRef rsCC As Object, ByRef fldsCC() As Object)
    Dim customPath As String: customPath = ModuleWinRegIni.ResolveDD_Param("CC", "PATH", jobDD, "")
    If ccDbms = "EXCEL" Then
        If Len(customPath) = 0 Then customPath = NormDir(ModuleWinRegIni.DWH_Excel_CC) & "TS_RG_CC.xlsx"
        Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
        If Not fso.FileExists(customPath) Then ModuleSQLExcel.SQLExcel "ReCreate_RG_CC.SQLExcel", logObj
        Set fso = Nothing
        Application.ScreenUpdating = False: Application.DisplayAlerts = False
        Set wbCC = Workbooks.Open(customPath, ReadOnly:=False)
        Set wsCC = wbCC.Worksheets(1)
        nextRow = wsCC.Cells(wsCC.Rows.Count, 1).End(xlUp).Row + 1
        If nextRow < 2 Then nextRow = 2
    ElseIf ccDbms = "ACCDB" Then
        If Len(customPath) = 0 Then customPath = NormDir(ModuleWinRegIni.DWH_AccDB_CC) & "TS_RG_CC.accdb"
        Set cnCC = CreateObject("ADODB.Connection")
        cnCC.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & customPath & ";"
        Set rsCC = CreateObject("ADODB.Recordset")
        rsCC.CursorLocation = 3
        rsCC.Open "SELECT CCK, CCV, CCN, IPNT1, IPNT2, LVL, TP, NM, SVL, SVL2, KEY_PATH, SORT_PATH, IDWH1, IDWH2, VL, VL2 FROM CC WHERE 1=0", cnCC, 3, 4
        Dim c As Long
        For c = 0 To 15: Set fldsCC(c) = rsCC.Fields(c): Next c
    End If
End Sub

Private Sub FillCCRowBoth(ByRef buf() As Variant, ByVal idx As Long, ByRef cA As TDwhStreamCursor, ByRef cB As TDwhStreamCursor, ByVal ccDbms As String)
    Dim ccv As Long
    If cA.valType = cB.valType And NormalizeVal(cA.ShortVal) = NormalizeVal(cB.ShortVal) And NormalizeVal(cA.LongVal) = NormalizeVal(cB.LongVal) Then ccv = 0 Else ccv = 1
    buf(idx, 1) = 3: buf(idx, 2) = ccv: buf(idx, 3) = IIf(cA.SortPath = cB.SortPath, 0, 1)
    buf(idx, 4) = cA.ipnt: buf(idx, 5) = cB.ipnt: buf(idx, 6) = cA.keyLvl: buf(idx, 7) = cA.valType
    buf(idx, 8) = SafeCell(cA.valName, ccDbms): buf(idx, 9) = SafeCell(cA.ShortVal, ccDbms): buf(idx, 10) = SafeCell(cB.ShortVal, ccDbms)
    buf(idx, 11) = SafeCell(cA.KeyPath, ccDbms): buf(idx, 12) = SafeCell(cA.SortPath, ccDbms)
    buf(idx, 13) = cA.idwh: buf(idx, 14) = cB.idwh: buf(idx, 15) = SafeCell(cA.LongVal, ccDbms): buf(idx, 16) = SafeCell(cB.LongVal, ccDbms)
End Sub

Private Sub FillCCRowSingle(ByRef buf() As Variant, ByVal idx As Long, ByRef cur As TDwhStreamCursor, ByVal isLeft As Boolean, ByVal ccDbms As String)
    buf(idx, 1) = IIf(isLeft, 2, 1): buf(idx, 2) = Empty: buf(idx, 3) = Empty
    buf(idx, 4) = IIf(isLeft, cur.ipnt, Empty): buf(idx, 5) = IIf(isLeft, Empty, cur.ipnt)
    buf(idx, 6) = cur.keyLvl: buf(idx, 7) = cur.valType: buf(idx, 8) = SafeCell(cur.valName, ccDbms)
    buf(idx, 9) = IIf(isLeft, SafeCell(cur.ShortVal, ccDbms), Empty): buf(idx, 10) = IIf(isLeft, Empty, SafeCell(cur.ShortVal, ccDbms))
    buf(idx, 11) = SafeCell(cur.KeyPath, ccDbms): buf(idx, 12) = SafeCell(cur.SortPath, ccDbms)
    buf(idx, 13) = IIf(isLeft, cur.idwh, Empty): buf(idx, 14) = IIf(isLeft, Empty, cur.idwh)
    buf(idx, 15) = IIf(isLeft, SafeCell(cur.LongVal, ccDbms), Empty): buf(idx, 16) = IIf(isLeft, Empty, SafeCell(cur.LongVal, ccDbms))
End Sub

Private Function NormalizeVal(ByVal s As String) As String
    If Left$(s, 5) = "BLOB:" Then
        Dim p As Long: p = InStr(1, s, "|")
        If p > 0 Then NormalizeVal = Mid$(s, p + 1): Exit Function
    End If
    NormalizeVal = s
End Function

Private Function SafeCell(ByVal s As String, ByVal ccDbms As String) As String
    If ccDbms = "EXCEL" And Len(s) > 0 Then
        Dim ch As String: ch = Left$(s, 1)
        If ch = "=" Or ch = "+" Or ch = "-" Or ch = "@" Then SafeCell = "'" & s: Exit Function
    End If
    SafeCell = s
End Function

Private Function NormDir(ByVal p As String) As String
    p = Trim$(p): If Right$(p, 1) <> "\" Then p = p & "\"
    NormDir = p
End Function

Private Sub FlushCCChunk(ByRef buf() As Variant, ByVal rowCnt As Long, ByVal ccDbms As String, _
                         ByRef wsCC As Worksheet, ByRef nextRow As Long, ByRef rsCC As Object, ByRef fldsCC() As Object)
    Dim r As Long, c As Long
    If ccDbms = "EXCEL" Then
        Dim maxRows As Long: maxRows = ModuleWinRegIni.DWH_Excel_MaxRowsPerSheet
        If maxRows <= 0 Then maxRows = 500000

        If nextRow + rowCnt - 1 > maxRows Then
            Dim newWs As Worksheet
            Set newWs = wsCC.Parent.Worksheets.Add(After:=wsCC)
            newWs.name = "CC_" & wsCC.Parent.Worksheets.Count
            wsCC.Rows(1).Copy Destination:=newWs.Rows(1)
            Set wsCC = newWs
            nextRow = 2
        End If

        If rowCnt = UBound(buf, 1) Then
            wsCC.Cells(nextRow, 1).Resize(rowCnt, 16).value = buf
        Else
            Dim partArr() As Variant: ReDim partArr(1 To rowCnt, 1 To 16)
            For r = 1 To rowCnt: For c = 1 To 16: partArr(r, c) = buf(r, c): Next c: Next r
            wsCC.Cells(nextRow, 1).Resize(rowCnt, 16).value = partArr
        End If
        nextRow = nextRow + rowCnt
    ElseIf ccDbms = "ACCDB" Then
        For r = 1 To rowCnt
            rsCC.AddNew
            For c = 0 To 15
                fldsCC(c).value = IIf(IsEmpty(buf(r, c + 1)), Null, buf(r, c + 1))
            Next c
        Next r
        rsCC.UpdateBatch
    End If
End Sub

Private Sub CloseCCTarget(ByVal ccDbms As String, ByRef wbCC As Workbook, ByRef wsCC As Worksheet, ByRef cnCC As Object, ByRef rsCC As Object)
    If ccDbms = "EXCEL" And Not wbCC Is Nothing Then
        Dim sh As Worksheet, cIdx As Long, curW As Double
        For Each sh In wbCC.Worksheets
            sh.Columns.AutoFit
            For cIdx = 1 To 16
                If Application.WorksheetFunction.CountA(sh.Columns(cIdx)) <= 1 Then
                    sh.Columns(cIdx).Hidden = True
                Else
                    curW = sh.Columns(cIdx).ColumnWidth + 3.5: If curW > 45 Then curW = 45
                    sh.Columns(cIdx).ColumnWidth = curW
                End If
            Next cIdx
            If Not sh.AutoFilterMode Then sh.Range(sh.Cells(1, 1), sh.Cells(1, 16)).AutoFilter
        Next sh
        wbCC.Save: wbCC.Close False
    ElseIf ccDbms = "ACCDB" Then
        If Not rsCC Is Nothing Then If rsCC.State = 1 Then rsCC.Close
        If Not cnCC Is Nothing Then If cnCC.State = 1 Then cnCC.Close
    End If
End Sub

