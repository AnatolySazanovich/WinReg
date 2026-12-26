Attribute VB_Name = "DWHIntegrityAudit"
' @GITHUB_EXPORT

Option Explicit

Private Const AUDIT_BATCH_SIZE As Long = 50000

Public Function VerifyDwhIntegrity( _
    ByVal targetIpnt As Long, _
    ByVal accdbPath As String, _
    ByVal pntsXlsxPath As String, _
    ByVal blobBaseDir As String, _
    Optional ByVal writeInitialCrct As Boolean = True, _
    Optional ByRef outDetails As String = "") As String

    Dim pntsRow As Long, crcS As String, crcT As String
    If Not ReadPntsIntegrityRow(pntsXlsxPath, targetIpnt, pntsRow, crcS, crcT) Then
        outDetails = "IPNT not found in PNTS: " & CStr(targetIpnt)
        VerifyDwhIntegrity = "PNTS_MISSING"
        Exit Function
    End If

    If Len(crcS) = 0 Then
        outDetails = "Source seal CRCS is empty for IPNT=" & CStr(targetIpnt)
        VerifyDwhIntegrity = "CRCS_MISSING"
        Exit Function
    End If

    Dim factCrc As String, rowCnt As Long, blobErr As String
    factCrc = ScanDwhAndBlobsSha256( _
        accdbPath, targetIpnt, blobBaseDir, rowCnt, blobErr)

    If Len(blobErr) > 0 Then
        outDetails = "CAS BLOB check failed (" & blobErr _
            & "), rows=" & CStr(rowCnt)
        If Len(crcT) > 0 Then
            VerifyDwhIntegrity = "TAMPERED_AFTER_LOAD"
        Else
            VerifyDwhIntegrity = "LOAD_MISMATCH"
        End If
        Exit Function
    End If

    If Len(crcT) = 0 Then
        If UCase$(factCrc) = UCase$(crcS) Then
            If writeInitialCrct Then
                WriteInitialCrctToPnts pntsXlsxPath, pntsRow, factCrc
            End If
            outDetails = "Accepted: rows=" & CStr(rowCnt) _
                & ", CRCS=CRCT=" & factCrc
            VerifyDwhIntegrity = "OK"
        Else
            outDetails = "Initial load mismatch: CRCS=" & crcS _
                & ", FACT=" & factCrc
            VerifyDwhIntegrity = "LOAD_MISMATCH"
        End If
        Exit Function
    End If

    If UCase$(factCrc) = UCase$(crcS) And UCase$(factCrc) = UCase$(crcT) Then
        outDetails = "Audit OK: rows=" & CStr(rowCnt) & ", SHA256=" & factCrc
        VerifyDwhIntegrity = "OK"
    Else
        outDetails = "Tampered after load: CRCS=" & crcS _
            & ", saved CRCT=" & crcT & ", FACT=" & factCrc
        VerifyDwhIntegrity = "TAMPERED_AFTER_LOAD"
    End If
End Function

Private Function ScanDwhAndBlobsSha256( _
    ByVal accdbPath As String, _
    ByVal targetIpnt As Long, _
    ByVal blobBaseDir As String, _
    ByRef outRows As Long, _
    ByRef outBlobErr As String) As String

    Dim conn As Object, rs As Object
    Set conn = CreateObject("ADODB.Connection")
    conn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" _
        & accdbPath & ";"

    Dim sql As String
sql = "SELECT TDWH, Nmm, Kmm FROM DWH WHERE IPNT = " _
    & CStr(targetIpnt) & " ORDER BY IDWH ASC, Nmm ASC"

    Set rs = CreateObject("ADODB.Recordset")
    rs.Open sql, conn, 0, 1

    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    Dim checkedBlobs As Object
    Set checkedBlobs = CreateObject("Scripting.Dictionary")
    checkedBlobs.CompareMode = 1

    outRows = 0
    outBlobErr = ""

    Dim chunkHashes As String: chunkHashes = ""
    Dim batch As Variant, r As Long, nBatch As Long
    Dim tdwh As Long, nmm As Long, kmm As String
    Dim lines() As String, chunkHash As String

    Do While Not rs.EOF
        batch = rs.GetRows(AUDIT_BATCH_SIZE)
        nBatch = UBound(batch, 2)
        ReDim lines(0 To nBatch)

        For r = 0 To nBatch
            tdwh = CLng(batch(0, r))
            nmm = CLng(batch(1, r))
            If IsNull(batch(2, r)) Then
                kmm = ""
            Else
                kmm = CStr(batch(2, r))
            End If

            lines(r) = CStr(tdwh) & "|" & CStr(nmm) & "|" & kmm
            outRows = outRows + 1

            If tdwh = 4 And Left$(kmm, 5) = "BLOB:" And Len(outBlobErr) = 0 Then
                If Not checkedBlobs.Exists(kmm) Then
                    checkedBlobs.Add kmm, True
                    outBlobErr = VerifyCasBlobOnDisk(fso, blobBaseDir, kmm)
                End If
            End If
        Next r

        chunkHash = Sha256Utf8String(Join(lines, vbLf))
        If Len(chunkHashes) = 0 Then
            chunkHashes = chunkHash
        Else
            chunkHashes = chunkHashes & vbLf & chunkHash
        End If
    Loop

    rs.Close
    conn.Close
    Set rs = Nothing
    Set conn = Nothing
    Set checkedBlobs = Nothing
    Set fso = Nothing

    ScanDwhAndBlobsSha256 = Sha256Utf8String(chunkHashes)
End Function
Private Function VerifyCasBlobOnDisk( _
    ByVal fso As Object, _
    ByVal blobBaseDir As String, _
    ByVal kmm As String) As String

    Dim body As String
    body = Mid$(kmm, 6)

    Dim parts() As String
    parts = Split(body, "|")
    If UBound(parts) < 1 Then
        VerifyCasBlobOnDisk = "Bad BLOB ref: " & kmm
        Exit Function
    End If

    Dim relPath As String, lenToken As String, expectedSha As String
    If Left$(parts(0), 4) = "LEN=" Then

        lenToken = Mid$(parts(0), 5)
        relPath = parts(1)
    Else

        relPath = parts(0)
        If Left$(parts(1), 4) = "LEN=" Then lenToken = Mid$(parts(1), 5)
        If UBound(parts) >= 2 Then
            If Left$(parts(2), 2) = "H=" Then
                expectedSha = UCase$(Trim$(Mid$(parts(2), 3)))
            End If
        End If
    End If

    Dim fullPath As String
    fullPath = blobBaseDir & relPath
    If Not fso.FileExists(fullPath) Then
        VerifyCasBlobOnDisk = "Missing CAS file: " & relPath
        Exit Function
    End If

    If Len(lenToken) > 0 Then
        Dim expectedLen As Double, actualLen As Double
        expectedLen = CDbl(val(lenToken))
        actualLen = CDbl(fso.GetFile(fullPath).Size)
        If actualLen <> expectedLen Then
            VerifyCasBlobOnDisk = "Size mismatch on " & relPath _
                & " (expected " & CStr(expectedLen) _
                & ", actual " & CStr(actualLen) & ")"
            Exit Function
        End If
    End If

    If Len(expectedSha) = 0 Then
        Dim baseName As String
        baseName = fso.GetBaseName(fullPath)
        If Len(baseName) = 64 Then expectedSha = UCase$(baseName)
    End If

    If Len(expectedSha) = 64 Then
        Dim actualSha As String
        actualSha = UCase$(Sha256File(fullPath))
        If actualSha <> expectedSha Then
            VerifyCasBlobOnDisk = "SHA-256 mismatch on " & relPath
        End If
    End If
End Function

Private Function ReadPntsIntegrityRow( _
    ByVal xlsxPath As String, _
    ByVal targetIpnt As Long, _
    ByRef outRow As Long, _
    ByRef outCrcS As String, _
    ByRef outCrcT As String) As Boolean

    Dim xl As Object, wb As Object, ws As Object
    Set xl = CreateObject("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Open(xlsxPath, 0, True)
    Set ws = wb.Worksheets(1)

    Dim lastRow As Long, r As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
    For r = 2 To lastRow
        If IsNumeric(ws.Cells(r, 1).value) Then
            If CLng(ws.Cells(r, 1).value) = targetIpnt Then
                outRow = r
                outCrcS = Trim$(CStr(ws.Cells(r, 14).value))
                outCrcT = Trim$(CStr(ws.Cells(r, 15).value))
                ReadPntsIntegrityRow = True
                Exit For
            End If
        End If
    Next r

    wb.Close False
    xl.Quit
    Set ws = Nothing: Set wb = Nothing: Set xl = Nothing
End Function

Private Sub WriteInitialCrctToPnts( _
    ByVal xlsxPath As String, _
    ByVal targetRow As Long, _
    ByVal crcT As String)

    Dim xl As Object, wb As Object, ws As Object
    Set xl = CreateObject("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Open(xlsxPath, 0, False)
    Set ws = wb.Worksheets(1)

    ws.Cells(targetRow, 15).NumberFormat = "@"
    ws.Cells(targetRow, 15).value = crcT
    wb.Save
    wb.Close False
    xl.Quit
    Set ws = Nothing: Set wb = Nothing: Set xl = Nothing
End Sub
Public Function VerifyDwhPoint( _
    ByVal targetIpnt As Long, _
    Optional ByVal writeInitialCrct As Boolean = True, _
    Optional ByRef outDetails As String = "") As String

    Call WinRegIni.ModuleWinRegIni.InitAccDBDefaultPaths
    Call WinRegIni.ModuleWinRegIni.InitExcelDefaultPaths

    Dim pntsDir As String, dwhDir As String, blobDir As String
    pntsDir = EnsureTrailingSlash(WinRegIni.ModuleWinRegIni.DWH_Excel_Pnts)
    dwhDir = EnsureTrailingSlash(WinRegIni.ModuleWinRegIni.DWH_AccDB_DWH)
    blobDir = EnsureTrailingSlash(WinRegIni.ModuleWinRegIni.DWH_BLOB_Dir)

    VerifyDwhPoint = VerifyDwhIntegrity( _
        targetIpnt, _
        dwhDir & "TS_RG_DWH.accdb", _
        pntsDir & "TS_RG_Pnts.xlsx", _
        blobDir, _
        writeInitialCrct, _
        outDetails)
End Function

Private Function EnsureTrailingSlash(ByVal dirPath As String) As String
    Dim s As String: s = Trim$(dirPath)
    If Len(s) > 0 And Right$(s, 1) <> "\" Then s = s & "\"
    EnsureTrailingSlash = s
End Function

