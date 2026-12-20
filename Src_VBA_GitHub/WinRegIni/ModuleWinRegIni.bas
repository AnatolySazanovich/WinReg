Attribute VB_Name = "ModuleWinRegIni"
' @GITHUB_EXPORT

Option Explicit

Public Const OFF_LOG_STEP As Long = 500000

Public DWH_LANG As String
Public DwhConnMode As String
Public DwhBatchSize As Long
Public DwhLOBBufferSize As Long

Public DWH_DBMS_TYPE As String
Public DWH_EXCEL_FILE As String

Public DWH_AccDB_Pnts    As String
Public DWH_AccDB_Keys    As String
Public DWH_AccDB_Vals    As String
Public DWH_AccDB_KVals   As String
Public DWH_AccDB_CCKVals As String

Public DWH_SQLAccess_ScriptsDir As String

Public DWH_Excel_Pnts As String
Public DWH_Excel_Keys As String
Public DWH_Excel_Vals As String
Public DWH_Excel_KVals As String
Public DWH_Excel_CCKVals As String

Public DWH_SQLExcel_ScriptsDir As String

Public DWH_Excel_ReadChunkRows As Long

Public DWH_Excel_MaxRowsPerSheet As Long

Public DWH_Excel_DWH As String
Public DWH_Excel_CC As String

Public DWH_AccDB_DWH As String
Public DWH_AccDB_CC As String

Public DWH_BLOB_Dir As String

Public DefaultDD As Object

Public Const DWH_CONN_NET As String = "Provider=OraOLEDB.Oracle;Data Source=192.168.100.93/DB;User Id=RG;Password=anfvfaf1;"

Public Const DWH_CONN_IPC As String = "Provider=OraOLEDB.Oracle;Data Source=(DESCRIPTION=(ADDRESS=(PROTOCOL=IPC)(KEY=EXTPROC1521))(CONNECT_DATA=(SERVICE_NAME=XEPDB1)));User Id=RG;Password=anfvfaf1;"

Public Const DWH_CONN_LOCALHOST As String = "Provider=OraOLEDB.Oracle;Data Source=localhost/XEPDB1;User Id=RG;Password=anfvfaf1;"
Public Const MaxLvl As Long = 15

Public Enum LogMode
    Log_None = 0
    Log_DebugPrint = 1
    Log_File = 2
    Log_MsgBox = 4
    Log_Debug_and_File = 3
    Log_Debug_and_MsgBox = 5
    Log_All = 7
End Enum

Public Const delimiter As String = ","
Public Const sep As String = ","
Public Const repository As String = "C:\WinReg_ver3"

Public Const NCommit As Long = 5000

Public Const MaxCurrentLevel As Long = 15
Public Const MaxSubKeysPerNode As Long = 100
Public Const StartCheckLevel As Long = 8

Public Const DWH_LOG_FILE_PATH As String = "C:\WinReg_ver3\winreg_run.log"
Public Const DEFAULT_BATCH_SIZE As Long = 10000

Public Const OS_ENV_USERNAME As String = "USERNAME"
Public Const OS_ENV_COMPUTER As String = "COMPUTERNAME"
Public Const DWH_ACCDB_PREFIX As String = "DWH_Registry_AccDB_"
Public Const DWH_EXCEL_PREFIX As String = "DWH_Registry_Excel_"

Public Property Get DWH_CONN_STRING() As String
    Select Case UCase$(Trim$(DwhConnMode))
        Case "LOCALHOST", "2": DWH_CONN_STRING = DWH_CONN_LOCALHOST
        Case "IPC", "3":       DWH_CONN_STRING = DWH_CONN_IPC
        Case Else:             DWH_CONN_STRING = DWH_CONN_NET
    End Select
End Property

Public Property Get Blacklist() As Variant
    Blacklist = Array( _
        "currentcontrolset", _
        "cryptography", _
        "pnpresources", _
        "taskcache", _
        "component based servicing", _
        "perflib" _
        )
End Property

Public Function GetOSVersion() As String
    GetOSVersion = "Windows 11 (Build " & Environ("PROCESSOR_LEVEL") & ")"
End Function

Public Function GetSystemRootDir() As String
    Dim rootDir As String
    rootDir = ThisWorkbook.Path
    If Right$(rootDir, 1) <> "\" Then rootDir = rootDir & "\"
    GetSystemRootDir = rootDir
End Function

Public Function GetLogsDir() As String
    Dim logDir As String
    logDir = GetSystemRootDir() & "Logs\"
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(logDir) Then fso.CreateFolder logDir
    Set fso = Nothing
    GetLogsDir = logDir
End Function

Public Sub InitAccDBDefaultPaths()
    DWH_LANG = UCase$(Trim$(DWH_LANG))
    If DWH_LANG <> "RU" And DWH_LANG <> "EN" Then DWH_LANG = "EN"

    Dim sysRoot As String: sysRoot = GetSystemRootDir()
    Dim drvRoot As String: drvRoot = Left$(sysRoot, 3)

    If Len(Trim$(DWH_SQLAccess_ScriptsDir)) = 0 Then DWH_SQLAccess_ScriptsDir = sysRoot & "SQLaccess\"
    If Len(Trim$(DWH_AccDB_Pnts)) = 0 Then DWH_AccDB_Pnts = drvRoot & DWH_ACCDB_PREFIX & "Pnts"
    If Len(Trim$(DWH_AccDB_Keys)) = 0 Then DWH_AccDB_Keys = drvRoot & DWH_ACCDB_PREFIX & "Keys"
    If Len(Trim$(DWH_AccDB_Vals)) = 0 Then DWH_AccDB_Vals = drvRoot & DWH_ACCDB_PREFIX & "Vals"
    If Len(Trim$(DWH_AccDB_KVals)) = 0 Then DWH_AccDB_KVals = drvRoot & DWH_ACCDB_PREFIX & "KVals"
    If Len(Trim$(DWH_AccDB_CCKVals)) = 0 Then DWH_AccDB_CCKVals = drvRoot & DWH_ACCDB_PREFIX & "CCKVals"
    If Len(Trim$(DWH_AccDB_DWH)) = 0 Then DWH_AccDB_DWH = drvRoot & DWH_ACCDB_PREFIX & "DWH"
    If Len(Trim$(DWH_AccDB_CC)) = 0 Then DWH_AccDB_CC = drvRoot & DWH_ACCDB_PREFIX & "CC"
    If Len(Trim$(DWH_BLOB_Dir)) = 0 Then DWH_BLOB_Dir = drvRoot & "DWH_Registry_BLOBs"

End Sub

Public Sub InitExcelDefaultPaths()
    DWH_LANG = UCase$(Trim$(DWH_LANG))
    If DWH_LANG <> "RU" And DWH_LANG <> "EN" Then DWH_LANG = "EN"

    Dim sysRoot As String: sysRoot = GetSystemRootDir()
    Dim drvRoot As String: drvRoot = Left$(sysRoot, 3)

    If Len(Trim$(DWH_SQLExcel_ScriptsDir)) = 0 Then DWH_SQLExcel_ScriptsDir = sysRoot & "SQLExcel\"
    If Len(Trim$(DWH_Excel_Pnts)) = 0 Then DWH_Excel_Pnts = drvRoot & DWH_EXCEL_PREFIX & "Pnts"
    If Len(Trim$(DWH_Excel_Keys)) = 0 Then DWH_Excel_Keys = drvRoot & DWH_EXCEL_PREFIX & "Keys"
    If Len(Trim$(DWH_Excel_Vals)) = 0 Then DWH_Excel_Vals = drvRoot & DWH_EXCEL_PREFIX & "Vals"
    If Len(Trim$(DWH_Excel_KVals)) = 0 Then DWH_Excel_KVals = drvRoot & DWH_EXCEL_PREFIX & "KVals"
    If Len(Trim$(DWH_Excel_CCKVals)) = 0 Then DWH_Excel_CCKVals = drvRoot & DWH_EXCEL_PREFIX & "CCKVals"
    If Len(Trim$(DWH_Excel_DWH)) = 0 Then DWH_Excel_DWH = drvRoot & DWH_EXCEL_PREFIX & "DWH"
    If Len(Trim$(DWH_Excel_CC)) = 0 Then DWH_Excel_CC = drvRoot & DWH_EXCEL_PREFIX & "CC"
    If Len(Trim$(DWH_BLOB_Dir)) = 0 Then DWH_BLOB_Dir = drvRoot & "DWH_Registry_BLOBs"

    If DWH_Excel_ReadChunkRows <= 0 Then DWH_Excel_ReadChunkRows = 50000
    If DWH_Excel_MaxRowsPerSheet <= 0 Then DWH_Excel_MaxRowsPerSheet = 500000
End Sub

Public Function GetDefaultDD() As Object
    If DefaultDD Is Nothing Then
        Set DefaultDD = CreateObject("Scripting.Dictionary")
        DefaultDD.CompareMode = 1
        DefaultDD("PNTS") = "EXCEL"
        DefaultDD("DWH") = "EXCEL"
        DefaultDD("CC") = "EXCEL"
        DefaultDD("KEYS") = "EXCEL"
        DefaultDD("VALS") = "EXCEL"
        DefaultDD("KVALS") = "EXCEL"
        DefaultDD("CCKVALS") = "EXCEL"
    End If
    Set GetDefaultDD = DefaultDD
End Function

Public Function ResolveDD_Spec(ByVal ddName As String, Optional ByVal jobDD As Object = Nothing) As String
    Dim keyName As String: keyName = UCase$(Trim$(ddName))
    If Left$(keyName, 3) = "RG." Then keyName = Mid$(keyName, 4)

    If Not jobDD Is Nothing Then
        If jobDD.Exists(keyName) Then
            ResolveDD_Spec = Trim$(CStr(jobDD(keyName)))
            Exit Function
        End If
    End If

    Dim defDict As Object: Set defDict = GetDefaultDD()
    If defDict.Exists(keyName) Then
        ResolveDD_Spec = Trim$(CStr(defDict(keyName)))
    Else
        ResolveDD_Spec = "EXCEL"
    End If
End Function

Public Function ResolveDD(ByVal ddName As String, Optional ByVal jobDD As Object = Nothing) As String
    Dim spec As String: spec = ResolveDD_Spec(ddName, jobDD)
    Dim pPos As Long: pPos = InStr(1, spec, ";")
    If pPos > 0 Then
        ResolveDD = UCase$(Trim$(Left$(spec, pPos - 1)))
    Else
        ResolveDD = UCase$(Trim$(spec))
    End If
End Function

Public Function ResolveDD_Param(ByVal ddName As String, ByVal paramKey As String, _
                                Optional ByVal jobDD As Object = Nothing, _
                                Optional ByVal defaultVal As String = "") As String
    Dim spec As String: spec = ResolveDD_Spec(ddName, jobDD)
    Dim parts() As String: parts = Split(spec, ";")
    Dim targetPrefix As String: targetPrefix = UCase$(Trim$(paramKey)) & "="
    Dim i As Long, token As String

    For i = 1 To UBound(parts)
        token = Trim$(parts(i))
        If UCase$(Left$(token, Len(targetPrefix))) = targetPrefix Then
            ResolveDD_Param = Trim$(Mid$(token, Len(targetPrefix) + 1))
            Exit Function
        End If
    Next i

    ResolveDD_Param = defaultVal
End Function

