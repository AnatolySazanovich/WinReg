Attribute VB_Name = "ModuleWinRegAPI"
' @GITHUB_EXPORT
Option Explicit

Public Enum LogMode
    Log_None = 0
    Log_DebugPrint = 1
    Log_File = 2
    Log_All = 3
End Enum

Private CurrentLogMode As LogMode
Private LogFilePath    As String

Public Enum ACCESS_MASK
    Dim_DELETE = &H10000
    Dim_READ_CONTROL = &H20000
    Dim_WRITE_DAC = &H40000
    Dim_WRITE_OWNER = &H80000
    Dim_SYNCHRONIZE = &H100000
    STANDARD_RIGHTS_READ = &H20000
    STANDARD_RIGHTS_WRITE = &H20000
    STANDARD_RIGHTS_EXECUTE = &H20000
    STANDARD_RIGHTS_REQUIRED = &HF0000
    STANDARD_RIGHTS_ALL = &H1F0000
    SPECIFIC_RIGHTS_ALL = &HFFFF&
End Enum

Public Enum REGSAM
    KEY_QUERY_VALUE = &H1
    KEY_SET_VALUE = &H2
    KEY_CREATE_SUB_KEY = &H4
    KEY_ENUMERATE_SUB_KEYS = &H8
    KEY_NOTIFY = &H10
    KEY_CREATE_LINK = &H20
    KEY_WOW64_32KEY = &H200
    KEY_WOW64_64KEY = &H100
    KEY_WOW64_RES = &H300
    KEY_READ = &H20019
    KEY_WRITE = &H20006
    KEY_EXECUTE = &H20019
    KEY_ALL_ACCESS = &HF003F
End Enum

#If Win64 Then

Public Const HKEY_CLASSES_ROOT        As LongPtr = &HFFFFFFFF80000000^
Public Const HKEY_CURRENT_USER        As LongPtr = &HFFFFFFFF80000001^
Public Const HKEY_LOCAL_MACHINE       As LongPtr = &HFFFFFFFF80000002^
Public Const HKEY_USERS               As LongPtr = &HFFFFFFFF80000003^
Public Const HKEY_PERFORMANCE_DATA    As LongPtr = &HFFFFFFFF80000004^
Public Const HKEY_CURRENT_CONFIG      As LongPtr = &HFFFFFFFF80000005^
Public Const HKEY_DYN_DATA            As LongPtr = &HFFFFFFFF80000006^
Public Const HKEY_PERFORMANCE_TEXT    As LongPtr = &HFFFFFFFF80000050^
Public Const HKEY_PERFORMANCE_NLSTEXT As LongPtr = &HFFFFFFFF80000060^
#Else

Public Const HKEY_CLASSES_ROOT        As LongPtr = &H80000000
Public Const HKEY_CURRENT_USER        As LongPtr = &H80000001
Public Const HKEY_LOCAL_MACHINE       As LongPtr = &H80000002
Public Const HKEY_USERS               As LongPtr = &H80000003
Public Const HKEY_PERFORMANCE_DATA    As LongPtr = &H80000004
Public Const HKEY_CURRENT_CONFIG      As LongPtr = &H80000005
Public Const HKEY_DYN_DATA            As LongPtr = &H80000006
Public Const HKEY_PERFORMANCE_TEXT    As LongPtr = &H80000050
Public Const HKEY_PERFORMANCE_NLSTEXT As LongPtr = &H80000060
#End If

Public Const HKCR As LongPtr = HKEY_CLASSES_ROOT
Public Const HKCU As LongPtr = HKEY_CURRENT_USER
Public Const HKLM As LongPtr = HKEY_LOCAL_MACHINE
Public Const HKU  As LongPtr = HKEY_USERS
Public Const HKPD As LongPtr = HKEY_PERFORMANCE_DATA
Public Const HKCC As LongPtr = HKEY_CURRENT_CONFIG

Public Const REG_NONE As Long = 0
Public Const REG_SZ As Long = 1
Public Const REG_EXPAND_SZ As Long = 2
Public Const REG_BINARY As Long = 3
Public Const REG_DWORD As Long = 4
Public Const REG_MULTI_SZ As Long = 7

Public Const RRF_RT_ANY As Long = &HFFFF
Public Const RRF_RT_REG_SZ As Long = &H2
Public Const RRF_RT_REG_DWORD As Long = &H10

Private Type FILETIME
    dwLowDateTime As Long
    dwHighDateTime As Long
End Type

#If Win64 Then
Public Declare PtrSafe Function API_OpenKey Lib "advapi32.dll" Alias "RegOpenKeyExA" (ByVal hKeyParent As LongPtr, ByVal subKeyPath As String, ByVal ulOptions As Long, ByVal samDesired As Long, ByRef phkResult As LongPtr) As Long
Public Declare PtrSafe Function API_QueryInfo Lib "advapi32.dll" Alias "RegQueryInfoKeyA" (ByVal hKey As LongPtr, ByVal lpClass As LongPtr, ByVal lpcchClass As LongPtr, ByVal lpReserved As LongPtr, ByRef lpcSubKeys As Long, ByRef lpcchMaxSubKeyLen As Long, ByVal lpcchMaxClassLen As LongPtr, ByRef lpcValues As Long, ByRef lpcchMaxValueNameLen As Long, ByRef lpcchMaxValueLen As Long, ByVal lpcbSecurityDescriptor As LongPtr, ByRef lpftLastWriteTime As Any) As Long
Public Declare PtrSafe Function API_CloseKey Lib "advapi32.dll" Alias "RegCloseKey" (ByVal hKey As LongPtr) As Long

Public Declare PtrSafe Function API_GetSubKeyName Lib "advapi32.dll" Alias "RegEnumKeyExA" (ByVal hKey As LongPtr, ByVal dwIndex As Long, ByVal lpName As String, ByRef lpcchName As Long, ByVal lpReserved As LongPtr, ByVal lpClass As LongPtr, ByVal lpcchClass As LongPtr, ByVal lpftLastWriteTime As LongPtr) As Long

Public Declare PtrSafe Function API_EnumValue Lib "advapi32.dll" Alias "RegEnumValueA" (ByVal hKey As LongPtr, ByVal dwIndex As Long, ByVal lpValueName As String, ByRef lpcchValueName As Long, ByVal lpReserved As LongPtr, ByRef lpType As Long, ByRef lpData As Byte, ByRef lpcbData As Long) As Long

#Else

Public Declare PtrSafe Function API_OpenKey Lib "advapi32.dll" Alias "RegOpenKeyExA" (ByVal hKeyParent As LongPtr, ByVal subKeyPath As String, ByVal ulOptions As Long, ByVal samDesired As Long, ByRef phkResult As LongPtr) As Long
Public Declare PtrSafe Function API_QueryInfo Lib "advapi32.dll" Alias "RegQueryInfoKeyA" (ByVal hKey As LongPtr, ByVal lpClass As LongPtr, ByVal lpcchClass As LongPtr, ByVal lpReserved As LongPtr, ByRef lpcSubKeys As Long, ByRef lpcchMaxSubKeyLen As Long, ByVal lpcchMaxClassLen As LongPtr, ByRef lpcValues As Long, ByRef lpcchMaxValueNameLen As Long, ByRef lpcchMaxValueLen As Long, ByVal lpcbSecurityDescriptor As LongPtr, ByRef lpftLastWriteTime As Any) As Long
Public Declare PtrSafe Function API_CloseKey Lib "advapi32.dll" Alias "RegCloseKey" (ByVal hKey As LongPtr) As Long
Public Declare PtrSafe Function API_GetSubKeyName Lib "advapi32.dll" Alias "RegEnumKeyExA" (ByVal hKey As LongPtr, ByVal dwIndex As Long, ByVal lpName As String, ByRef lpcchName As Long, ByVal lpReserved As LongPtr, ByVal lpClass As LongPtr, ByVal lpcchClass As LongPtr, ByVal lpftLastWriteTime As LongPtr) As Long
Public Declare PtrSafe Function API_EnumValue Lib "advapi32.dll" Alias "RegEnumValueA" (ByVal hKey As LongPtr, ByVal dwIndex As Long, ByVal lpValueName As String, ByRef lpcchValueName As Long, ByVal lpReserved As LongPtr, ByRef lpType As Long, ByRef lpData As Byte, ByRef lpcbData As Long) As Long
#End If

Private Declare PtrSafe Function RegOpenKeyExW Lib "advapi32.dll" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal ulOptions As Long, ByVal samDesired As REGSAM, ByRef phkResult As LongPtr) As Long

Public Declare PtrSafe Function RegQueryInfoKeyW Lib "advapi32.dll" (ByVal hKey As LongPtr, ByVal lpClass As LongPtr, ByVal lpcchClass As LongPtr, ByVal lpReserved As LongPtr, ByRef lpcSubKeys As Long, ByRef lpcbMaxSubKeyLen As Long, ByVal lpcbMaxClassLen As LongPtr, ByRef lpcValues As Long, ByVal lpcbMaxValueNameLen As LongPtr, ByVal lpcbMaxValueLen As LongPtr, ByVal lpcbSecurityDescriptor As LongPtr, ByVal lpftLastWriteTime As LongPtr) As Long

Private Declare PtrSafe Function RegEnumKeyExW Lib "advapi32.dll" (ByVal hKey As LongPtr, ByVal dwIndex As Long, ByVal lpName As LongPtr, ByVal lpcchName As LongPtr, ByVal lpReserved As LongPtr, ByVal lpClass As LongPtr, ByVal lpcchClass As LongPtr, ByVal lpftLastWriteTime As LongPtr) As Long
Private Declare PtrSafe Function RegQueryValueExW Lib "advapi32.dll" (ByVal hKey As LongPtr, ByVal lpValueName As LongPtr, ByVal lpReserved As Long, ByRef lpType As Long, ByRef lpData As Any, ByRef lpcbData As Long) As Long
Private Declare PtrSafe Function RegGetValueW Lib "advapi32.dll" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal lpValue As LongPtr, ByVal dwFlags As Long, ByRef pdwType As Long, ByRef pvData As Any, ByRef pcbData As Long) As Long
Private Declare PtrSafe Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As LongPtr) As Long
Private Declare PtrSafe Function RegEnumValueW Lib "advapi32.dll" ( _
    ByVal hKey As LongPtr, _
    ByVal dwIndex As Long, _
    ByVal lpValueName As LongPtr, _
    ByRef lpcchValueName As Long, _
    ByVal lpReserved As Long, _
    ByRef lpType As Long, _
    ByVal lpData As LongPtr, _
    ByRef lpcbData As Long) As Long

Private Sub Workbook_Open()
    CurrentLogMode = Log_DebugPrint
    LogFilePath = ThisWorkbook.Path & "\winreg_api.log"
End Sub

Public Sub ConfigureLogging(ByVal Mode As LogMode, Optional ByVal CustomFilePath As String = ""): CurrentLogMode = Mode: LogFilePath = IIf(CustomFilePath <> "", CustomFilePath, ThisWorkbook.Path & "\winreg_api.log"): End Sub
    Private Sub ResolveError(ByVal errCode As Long, ByVal fName As String, ByVal ctx As String, ByRef outCode As Long, ByRef outName As String, ByRef outDesc As String)
        outCode = errCode
        Select Case errCode
            Case 0: outName = "ERROR_SUCCESS": outDesc = "Успешно."
            Case 2: outName = "ERROR_FILE_NOT_FOUND": outDesc = "Не найдено."
            Case 5: outName = "ERROR_ACCESS_DENIED": outDesc = "Отказано в доступе."
            Case 6: outName = "ERROR_INVALID_HANDLE": outDesc = "Неверный хэндл."
            Case 87: outName = "ERROR_INVALID_PARAMETER": outDesc = "Неверный параметр."
            Case 234: outName = "ERROR_MORE_DATA": outDesc = "Мало места в буфере."
            Case 259: outName = "ERROR_NO_MORE_ITEMS": outDesc = "Элементы закончились."
            Case 1010: outName = "ERROR_BADKEY": outDesc = "Недопустимый ключ."
            Case 1018: outName = "ERROR_CANTOPEN": outDesc = "Ошибка открытия."
            Case Else: outName = "ERROR_UNKNOWN": outDesc = "Неизвестная ошибка."
        End Select
        If errCode <> 0 And errCode <> 259 Then Call WriteToLogFile(fName, errCode, outName, outDesc, ctx)
    End Sub
    Private Sub WriteToLogFile(ByVal fName As String, ByVal eCode As Long, ByVal eName As String, ByVal eDesc As String, ByVal ctx As String)
        If CurrentLogMode = Log_None Then Exit Sub
        Dim msg As String: msg = "[" & Format(Now, "yyyy-mm-dd hh:mm:ss") & "] " & fName & " | CODE: " & eCode & " (" & eName & ") | DESC: " & eDesc & " | CTX: " & ctx
        If (CurrentLogMode And Log_DebugPrint) = Log_DebugPrint Then Debug.Print "![WinRegAPI_Error] " & msg
        If (CurrentLogMode And Log_File) = Log_File Then
            On Error Resume Next: Dim fn As Integer: fn = FreeFile: Open LogFilePath For Append As #fn: Print #fn, msg: Close #fn: On Error GoTo 0
        End If
    End Sub
    Public Function OpenKey(ByVal hKey As LongPtr, ByVal subKeyName As String, ByVal samDesired As REGSAM, ByRef hKeyChild As LongPtr, ByRef errCode As Long, ByRef errName As String, ByRef errDesc As String) As Boolean
        Dim pSubKey As LongPtr, rc As Long: If Len(subKeyName) > 0 Then pSubKey = StrPtr(subKeyName)
        rc = RegOpenKeyExW(hKey, pSubKey, 0&, samDesired, hKeyChild)
        Call ResolveError(rc, "OpenKey", "SubKey: '" & subKeyName & "', Mask: " & samDesired, errCode, errName, errDesc)
        OpenKey = (rc = 0)
    End Function

    Public Function QueryInfoKey(ByVal hKey As LongPtr, _
            ByRef subKeysCount As Long, _
            ByRef maxSubKeyLen As Long, _
            ByRef valuesCount As Long, _
            ByRef maxValNameLen As Long, _
            ByRef maxValDataLen As Long, _
            ByRef errCode As Long, _
            ByRef errName As String, _
            ByRef errDesc As String) As Boolean

        Dim rc As Long

        rc = RegQueryInfoKeyW(hKey, 0&, 0&, 0&, _
            subKeysCount, maxSubKeyLen, 0&, _
            valuesCount, VarPtr(maxValNameLen), VarPtr(maxValDataLen), 0&, 0&)

        Call ResolveError(rc, "QueryInfo", "Handle: " & hKey, errCode, errName, errDesc)
        QueryInfoKey = (rc = 0)
    End Function

    Public Function EnumKey(ByVal hKey As LongPtr, _
            ByVal index As Long, _
            ByRef resultKeyName As String, _
            ByVal bufferSize As Long, _
            ByRef errCode As Long, _
            ByRef errName As String, _
            ByRef errDesc As String) As Boolean

        Dim rc As Long, sName As String, cchName As Long

        cchName = bufferSize
        sName = Space$(cchName)

        rc = RegEnumKeyExW(hKey, index, StrPtr(sName), VarPtr(cchName), 0&, 0&, 0&, 0&)

        Call ResolveError(rc, "EnumKey", "Handle: " & hKey & ", Index: " & index, errCode, errName, errDesc)

        If rc = 0 Then
            resultKeyName = Left$(sName, cchName)
        Else
            resultKeyName = ""
        End If

        EnumKey = (rc = 0)
    End Function

    Public Function QueryValue(ByVal hKey As LongPtr, ByVal sValueName As String, ByRef dwType As Long, ByRef outBuffer() As Byte) As Long

        Dim rc As Long
        Dim cbData As Long
        Dim pValue As LongPtr

        pValue = StrPtr(sValueName)

        rc = RegQueryValueExW(hKey, pValue, 0&, dwType, ByVal 0&, cbData)

        If rc = 0 And cbData > 0 Then
            ReDim outBuffer(0 To cbData - 1)

            rc = RegQueryValueExW(hKey, pValue, 0&, dwType, outBuffer(0), cbData)
        Else
            Erase outBuffer
        End If

        QueryValue = rc
    End Function

    Public Function GetValue(ByVal hKey As LongPtr, ByVal sSubKey As String, ByVal sValueName As String, ByRef dwType As Long, ByRef outBuffer() As Byte) As Long

        Dim rc As Long
        Dim cbData As Long
        Dim pSubKey As LongPtr
        Dim pValue As LongPtr

        pSubKey = IIf(Len(sSubKey) = 0, 0&, StrPtr(sSubKey))
        pValue = IIf(Len(sValueName) = 0, 0&, StrPtr(sValueName))

        rc = RegGetValueW(hKey, pSubKey, pValue, RRF_RT_ANY, dwType, ByVal 0&, cbData)

        If rc = 0 And cbData > 0 Then
            ReDim outBuffer(0 To cbData - 1)
            rc = RegGetValueW(hKey, pSubKey, pValue, RRF_RT_ANY, dwType, outBuffer(0), cbData)
        Else
            Erase outBuffer
        End If

        GetValue = rc
    End Function

    Public Function CloseKey(ByVal hKey As LongPtr, ByRef errCode As Long, ByRef errName As String, ByRef errDesc As String) As Boolean
        Dim rc As Long: rc = RegCloseKey(hKey)
        Call ResolveError(rc, "CloseKey", "Handle: " & hKey, errCode, errName, errDesc)
        CloseKey = (rc = 0)
    End Function

    Public Sub GetRootKeyNames(ByVal hKey As LongPtr, ByRef fullName As String, ByRef shortName As String)
        Select Case hKey

            Case &H80000000, &HFFFFFFFF80000000^
                fullName = "HKEY_CLASSES_ROOT"
                shortName = "HKCR"
            Case &H80000001, &HFFFFFFFF80000001^
                fullName = "HKEY_CURRENT_USER"
                shortName = "HKCU"
            Case &H80000002, &HFFFFFFFF80000002^
                fullName = "HKEY_LOCAL_MACHINE"
                shortName = "HKLM"
            Case &H80000003, &HFFFFFFFF80000003^
                fullName = "HKEY_USERS"
                shortName = "HKU"
            Case &H80000005, &HFFFFFFFF80000005^
                fullName = "HKEY_CURRENT_CONFIG"
                shortName = "HKCC"
            Case Else
                fullName = "UNKNOWN_ROOT_KEY"
                shortName = "UNK"
        End Select
    End Sub
    Public Function EnumValue(ByVal hKey As LongPtr, _
            ByVal index As Long, _
            ByRef resultValueName As String, _
            ByVal bufferSize As Long, _
            ByRef valueType As Long, _
            ByRef errCode As Long, _
            ByRef errName As String, _
            ByRef errDesc As String) As Boolean

        Dim rc As Long, sName As String, cchName As Long

        cchName = bufferSize
        sName = Space$(cchName)

        rc = API_EnumValueW(hKey, index, sName, cchName, 0&, valueType, 0&, 0&)

        Call ResolveError(rc, "EnumValue", "Handle: " & hKey & ", Index: " & index, errCode, errName, errDesc)

        If rc = 0 Then
            resultValueName = Left$(sName, cchName)
        Else
            resultValueName = ""
        End If

        EnumValue = (rc = 0)
    End Function

    Public Function API_EnumValueW(ByVal hKey As LongPtr, ByVal dwIndex As Long, ByRef lpValueName As String, ByRef lpcchValueName As Long, ByVal lpReserved As Long, _
            ByRef lpType As Long, ByRef lpData As Byte, ByRef lpcbData As Long) As Long

        API_EnumValueW = RegEnumValueW(hKey, dwIndex, StrPtr(lpValueName), lpcchValueName, 0&, lpType, VarPtr(lpData), lpcbData)

    End Function

    Public Function GetAPIErrorName(ByVal errorCode As Long) As String
        Select Case errorCode
            Case 0:    GetAPIErrorName = "ERROR_SUCCESS"
            Case 2:    GetAPIErrorName = "ERROR_FILE_NOT_FOUND"
            Case 5:    GetAPIErrorName = "ERROR_ACCESS_DENIED"
            Case 6:    GetAPIErrorName = "ERROR_INVALID_HANDLE"
            Case 87:   GetAPIErrorName = "ERROR_INVALID_PARAMETER"
            Case 234:  GetAPIErrorName = "ERROR_MORE_DATA"
            Case 259:  GetAPIErrorName = "ERROR_NO_MORE_ITEMS"
            Case Else: GetAPIErrorName = "ERROR_UNKNOWN_SYS_CODE_" & errorCode
        End Select
    End Function

