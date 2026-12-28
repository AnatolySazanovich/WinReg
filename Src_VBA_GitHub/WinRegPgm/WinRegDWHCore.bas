Attribute VB_Name = "WinRegDWHCore"
' @GITHUB_EXPORT

Option Explicit

Private Const KEY_READ_WOW64_64KEY As Long = &H20119
Private Const ERROR_SUCCESS As Long = 0&
Private Const ERROR_NO_MORE_ITEMS As Long = 259&
Private Const ERROR_MORE_DATA As Long = 234&
Private Const ERROR_ACCESS_DENIED As Long = 5&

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

Private Declare PtrSafe Function RegOpenKeyExW Lib "advapi32.dll" ( _
    ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal ulOptions As Long, _
    ByVal samDesired As Long, ByRef phkResult As LongPtr) As Long

Private Declare PtrSafe Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As LongPtr) As Long

Private Declare PtrSafe Function RegEnumKeyExW Lib "advapi32.dll" ( _
    ByVal hKey As LongPtr, ByVal dwIndex As Long, ByVal lpName As LongPtr, _
    ByRef lpcchName As Long, ByVal lpReserved As LongPtr, ByVal lpClass As LongPtr, _
    ByVal lpcchClass As LongPtr, ByVal lpftLastWriteTime As LongPtr) As Long

Private Declare PtrSafe Function RegEnumValueW Lib "advapi32.dll" ( _
    ByVal hKey As LongPtr, ByVal dwIndex As Long, ByVal lpValueName As LongPtr, _
    ByRef lpcchValueName As Long, ByVal lpReserved As LongPtr, ByRef lpType As Long, _
    ByVal lpData As LongPtr, ByRef lpcbData As Long) As Long

Private m_Drv As DWHDriver
Private m_Log As MsgLogger
Private m_NameBuf As String
Private m_DataBuf() As Byte
Private m_DataBufSize As Long

Private m_Prof As WinKernelAPI.PerfProfiler
Private Const P_OPEN_KEY As Long = 1
Private Const P_ENUM_VAL As Long = 2
Private Const P_ENUM_KEY As Long = 3
Private Const P_WRITE_DWH As Long = 4

Public Sub RegToDWH( _
    ByVal ipnt As Long, _
    Optional ByVal branchList As Variant, _
    Optional ByVal jobDD As Object = Nothing, _
    Optional ByVal customTitle As String = "")

    Dim tStart As Double: tStart = Timer
    ModuleWinRegIni.InitExcelDefaultPaths
    ModuleWinRegIni.InitAccDBDefaultPaths

    Set m_Log = New MsgLogger
    m_Log.Setup 3, "Logs\RegToDWH_IPNT" & CStr(ipnt) & "_" & Format$(Now, "yyyymmdd_hhnnss") & ".log"

    Set m_Prof = WinKernelAPI.ModuleWinKernelAPI.CreatePerfProfiler()
m_Prof.Setup 4
m_Prof.RegisterMetric P_OPEN_KEY, "RegOpenKeyExW"
m_Prof.RegisterMetric P_ENUM_VAL, "RegEnumValueW + Decode"
m_Prof.RegisterMetric P_ENUM_KEY, "RegEnumKeyExW"
m_Prof.RegisterMetric P_WRITE_DWH, "DWHDriver Write (Keys/Vals/BLOB)"

    Set m_Drv = New DWHDriver
    m_NameBuf = String$(16384, vbNullChar)
    m_DataBufSize = 65536
    ReDim m_DataBuf(0 To m_DataBufSize - 1)

    On Error GoTo ErrHandler

    m_Log.WriteLog "[" & LMsg("START RegToDWH", "СТАРТ RegToDWH") & "] " & _
        LMsg("Initializing snapshot IPNT=" & ipnt, "Инициализация контрольной точки IPNT=" & ipnt)

    m_Drv.Connect ipnt, m_Log, jobDD, customTitle

    Dim hasBranches As Boolean: hasBranches = False
    If Not IsMissing(branchList) Then
        If IsArray(branchList) Then
            On Error Resume Next
            If UBound(branchList) >= LBound(branchList) Then hasBranches = True
            On Error GoTo ErrHandler
        ElseIf VarType(branchList) = vbString Then
            If Len(Trim$(CStr(branchList))) > 0 Then
                branchList = Split(Trim$(CStr(branchList)), ";")

                hasBranches = True
            End If
        End If
    End If

    If hasBranches Then
        Dim bIdx As Long, itemCnt As Long
        itemCnt = UBound(branchList) - LBound(branchList) + 1
        For bIdx = LBound(branchList) To UBound(branchList)
            ScanBranchSpec CStr(branchList(bIdx)), (bIdx - LBound(branchList) + 1), itemCnt
        Next bIdx
    Else
        Dim allRoots As Variant
        allRoots = Array("HKCR", "HKCU", "HKLM", "HKU", "HKCC")
        Dim rIdx As Long
        For rIdx = 0 To 4
            ScanBranchSpec CStr(allRoots(rIdx)), rIdx + 1, 5
        Next rIdx
    End If

    m_Drv.Disconnect 0

    Dim elSec As Double: elSec = ModuleWinRegPgm.CalcElapsedSeconds(tStart)
    m_Log.WriteLog "[" & LMsg("FINISH RegToDWH", "ФИНИШ RegToDWH") & "] " & _
        LMsg("Snapshot completed successfully in ", "Снимок успешно завершен за ") & _
        ModuleWinRegPgm.FormatElapsedTime(elSec)

    Set m_Drv = Nothing
    Set m_Log = Nothing
    Exit Sub

ErrHandler:
    Dim errDesc As String: errDesc = Err.Number & " - " & Err.Description
    If Not m_Log Is Nothing Then
        m_Log.WriteLog "[" & LMsg("CRIT RegToDWH", "КРИТ RegToDWH") & "] " & _
            LMsg("Fatal error: ", "Фатальный сбой: ") & errDesc, True
    End If
    On Error Resume Next
    If Not m_Drv Is Nothing Then m_Drv.Disconnect 8
    Set m_Drv = Nothing
    Set m_Log = Nothing
    Err.Raise vbObjectError + 760, "WinRegDWHCore.RegToDWH", errDesc
End Sub

Private Sub ScanBranchSpec(ByVal fullSpec As String, ByVal idx As Long, ByVal totalCnt As Long)
    fullSpec = Trim$(fullSpec)
    If Len(fullSpec) = 0 Then Exit Sub

    Dim slashPos As Long: slashPos = InStr(1, fullSpec, "\")
    Dim rootToken As String, subPath As String
    If slashPos > 0 Then
        rootToken = UCase$(Trim$(Left$(fullSpec, slashPos - 1)))
        subPath = Trim$(Mid$(fullSpec, slashPos + 1))
    Else
        rootToken = UCase$(fullSpec)
        subPath = ""
    End If

    Dim hRoot As LongPtr, shortRoot As String
    Select Case rootToken
        Case "HKCR", "HKEY_CLASSES_ROOT":     hRoot = &H80000000^: shortRoot = "HKCR"
        Case "HKCU", "HKEY_CURRENT_USER":     hRoot = &H80000001^: shortRoot = "HKCU"
        Case "HKLM", "HKEY_LOCAL_MACHINE":    hRoot = &H80000002^: shortRoot = "HKLM"
        Case "HKU", "HKEY_USERS":             hRoot = &H80000003^: shortRoot = "HKU"
        Case "HKCC", "HKEY_CURRENT_CONFIG":   hRoot = &H80000005^: shortRoot = "HKCC"
        Case Else
            m_Log.WriteLog "[WARN DWH] " & LMsg("Unknown root hive: ", "Неизвестный корневой куст: ") & rootToken, True
            Exit Sub
    End Select

    m_Log.WriteLog "[" & LMsg("BRANCH ", "ВЕТКА ") & idx & "/" & totalCnt & "] " & _
        LMsg("Scanning: ", "Сканирование: ") & shortRoot & IIf(Len(subPath) > 0, "\" & subPath, "")

    m_Drv.WriteKey 1, shortRoot

    If Len(subPath) = 0 Then
        ScanDwhNode hRoot, "", 1
    Else

        Dim segs() As String: segs = Split(subPath, "\")
        Dim curLvl As Long: curLvl = 1
        Dim i As Long
        For i = LBound(segs) To UBound(segs)
            If Len(Trim$(segs(i))) > 0 Then
                curLvl = curLvl + 1
                m_Drv.WriteKey curLvl, Trim$(segs(i))
            End If
        Next i
        ScanDwhNode hRoot, subPath, curLvl
    End If
End Sub

Private Sub ScanDwhNode(ByVal hRoot As LongPtr, ByVal subKeyPath As String, ByVal currentLvl As Long)
    Dim hKey As LongPtr
    Dim rc As Long
    Dim pSub As LongPtr
    If Len(subKeyPath) > 0 Then pSub = StrPtr(subKeyPath) Else pSub = 0

m_Prof.StartOp P_OPEN_KEY
    rc = RegOpenKeyExW(hRoot, pSub, 0&, KEY_READ_WOW64_64KEY, hKey)
m_Prof.EndOp P_OPEN_KEY
    If rc <> ERROR_SUCCESS Then
        Dim skipCode As Long: skipCode = IIf(rc = ERROR_ACCESS_DENIED, 51, 52)
        m_Drv.WriteSkip currentLvl + 1, skipCode, "Win32Error=" & rc & " (" & WinRegAPI.GetAPIErrorName(rc) & ")"
        Exit Sub
    End If

    Dim vIdx As Long: vIdx = 0
    Dim nameLen As Long, valType As Long, dataLen As Long
    Dim vName As String, vStr As String

m_Prof.StartOp P_ENUM_VAL
    Do
        nameLen = 16384
        dataLen = m_DataBufSize
        rc = RegEnumValueW(hKey, vIdx, StrPtr(m_NameBuf), nameLen, 0&, valType, VarPtr(m_DataBuf(0)), dataLen)

        If rc = ERROR_MORE_DATA Then
            If dataLen > m_DataBufSize Then
                m_DataBufSize = dataLen + 4096
                ReDim m_DataBuf(0 To m_DataBufSize - 1)
            End If
            nameLen = 16384
            dataLen = m_DataBufSize
            rc = RegEnumValueW(hKey, vIdx, StrPtr(m_NameBuf), nameLen, 0&, valType, VarPtr(m_DataBuf(0)), dataLen)
        End If

        If rc = ERROR_NO_MORE_ITEMS Then Exit Do

        If rc = ERROR_SUCCESS Then
            If nameLen > 0 Then vName = Left$(m_NameBuf, nameLen) Else vName = "(Default)"

            If IsBinaryRegType(valType) Then
                If dataLen > 0 Then
                    Dim rawSlice() As Byte
                    ReDim rawSlice(0 To dataLen - 1)
                    Dim b As Long
                    For b = 0 To dataLen - 1
                        rawSlice(b) = m_DataBuf(b)
                    Next b
                    m_Drv.WriteValue currentLvl, vName, valType, "", rawSlice
                Else
                    m_Drv.WriteValue currentLvl, vName, valType, "<EMPTY_BINARY>"
                End If
            Else
                vStr = DecodeRegValueToString(valType, m_DataBuf, dataLen)
                m_Drv.WriteValue currentLvl, vName, valType, vStr
            End If
        Else
            m_Drv.WriteSkip currentLvl + 1, 53, "RegEnumValueW_Err=" & rc & " at idx=" & vIdx
            Exit Do
        End If

        vIdx = vIdx + 1
    Loop
m_Prof.EndOp P_ENUM_VAL

    Dim seenKeys As Object: Set seenKeys = CreateObject("Scripting.Dictionary")
    seenKeys.CompareMode = vbTextCompare
    Dim subKeys() As String, subCnt As Long: subCnt = 0

    Dim kIdx As Long: kIdx = 0
    Dim rawKeyName As String

m_Prof.StartOp P_ENUM_KEY
    Do
        nameLen = 16384
        rc = RegEnumKeyExW(hKey, kIdx, StrPtr(m_NameBuf), nameLen, 0&, 0&, 0&, 0&)
        If rc = ERROR_NO_MORE_ITEMS Then Exit Do
        If rc = ERROR_SUCCESS Then
            rawKeyName = Left$(m_NameBuf, nameLen)
            If Not seenKeys.Exists(rawKeyName) Then
                seenKeys.Add rawKeyName, True
                ReDim Preserve subKeys(0 To subCnt)
                subKeys(subCnt) = rawKeyName
                subCnt = subCnt + 1
            End If
        End If
        kIdx = kIdx + 1
    Loop
m_Prof.EndOp P_ENUM_KEY

    RegCloseKey hKey

    Dim i As Long, childName As String, nextPath As String
    For i = 0 To subCnt - 1
        childName = subKeys(i)
        m_Drv.WriteKey currentLvl + 1, childName
        If Len(subKeyPath) > 0 Then
            nextPath = subKeyPath & "\" & childName
        Else
            nextPath = childName
        End If
        ScanDwhNode hRoot, nextPath, currentLvl + 1
    Next i
End Sub

Private Function IsBinaryRegType(ByVal valType As Long) As Boolean
    Select Case valType
        Case REG_BINARY, REG_NONE, REG_RESOURCE_LIST, REG_FULL_RESOURCE_DESCRIPTOR, REG_RESOURCE_REQUIREMENTS_LIST
            IsBinaryRegType = True
        Case Else
            IsBinaryRegType = False
    End Select
End Function

Private Function DecodeRegValueToString(ByVal valType As Long, ByRef buf() As Byte, ByVal dataLen As Long) As String
    If dataLen <= 0 Then
        DecodeRegValueToString = ""
        Exit Function
    End If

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

