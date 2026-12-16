Attribute VB_Name = "ModuleWinLockAPI"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinLockAPI
' МОДУЛЬ: ModuleWinLockAPI
' НАЗНАЧЕНИЕ: Низкоуровневые объявления Windows Restart Manager API (rstrtmgr.dll)
Option Explicit

Public Type RM_FILETIME
    dwLowDateTime As Long
    dwHighDateTime As Long
End Type

Public Type RM_UNIQUE_PROCESS
    dwProcessId As Long
    ProcessStartTime As RM_FILETIME
End Type

Public Type RM_PROCESS_INFO
    Process As RM_UNIQUE_PROCESS
    strAppName(0 To 255) As Integer
    strServiceShortName(0 To 63) As Integer
    ApplicationType As Long
    AppStatus As Long
    TSSessionId As Long
    bRestartable As Long
End Type

Public Declare PtrSafe Function RmStartSession Lib "rstrtmgr.dll" ( _
    ByRef pSessionHandle As Long, _
    ByVal dwSessionFlags As Long, _
    ByVal strSessionKey As LongPtr) As Long

Public Declare PtrSafe Function RmRegisterResources Lib "rstrtmgr.dll" ( _
    ByVal dwSessionHandle As Long, _
    ByVal nFiles As Long, _
    ByRef rgsFilenames As LongPtr, _
    ByVal nApplications As Long, _
    ByVal rgApplications As LongPtr, _
    ByVal nServices As Long, _
    ByRef rgsServiceNames As LongPtr) As Long

Public Declare PtrSafe Function RmGetList Lib "rstrtmgr.dll" ( _
    ByVal dwSessionHandle As Long, _
    ByRef pnProcInfoNeeded As Long, _
    ByRef pnProcInfo As Long, _
    ByRef rgAffectedApps As Any, _
    ByRef lpdwRebootReasons As Long) As Long

Public Declare PtrSafe Function RmEndSession Lib "rstrtmgr.dll" ( _
    ByVal dwSessionHandle As Long) As Long

Public Const SystemHandleInformation As Long = 16
Public Const ObjectTypeInformation As Long = 2
Public Const PROCESS_QUERY_INFORMATION As Long = &H400
Public Const PROCESS_VM_READ           As Long = &H10
Public Const STATUS_SUCCESS             As Long = &H0
Public Const STATUS_INFO_LENGTH_MISMATCH As Long = &HC0000004
Public Const MEM_COMMIT  As Long = &H1000
Public Const MEM_RELEASE As Long = &H8000
Public Const PAGE_READWRITE As Long = &H4
Public Const DUPLICATE_SAME_ACCESS As Long = &H2

Public Type SYSTEM_HANDLE_TABLE_ENTRY_INFO
    ProcessId       As Long
    ObjectTypeIndex As Byte
    HandleAttributes As Byte
    HandleValue     As Integer
    ObjectPointer   As LongPtr
    GrantedAccess   As Long
End Type

Public Type SYSTEM_HANDLE_INFORMATION
    NumberOfHandles As LongPtr
End Type

Public Type UNICODE_STRING
    Length        As Integer    ' Длина строки в байтах (2 байта)
    MaximumLength As Integer    ' Максимальный буфер строки (2 байта)
    Buffer        As LongPtr    ' 64-битный указатель на текст (8 байт)
End Type

Public Declare PtrSafe Function NtQuerySystemInformation Lib "ntdll.dll" ( _
    ByVal SystemInformationClass As Long, _
    ByVal SystemInformation As LongPtr, _
    ByVal SystemInformationLength As LongPtr, _
    ByRef ReturnLength As Long) As Long

Public Declare PtrSafe Function NtQueryObject Lib "ntdll.dll" ( _
    ByVal Handle As LongPtr, _
    ByVal ObjectInformationClass As Long, _
    ByVal ObjectInformation As LongPtr, _
    ByVal ObjectInformationLength As Long, _
    ByRef ReturnLength As Long) As Long

Public Declare PtrSafe Function OpenProcess Lib "kernel32.dll" ( _
    ByVal dwDesiredAccess As Long, _
    ByVal bInheritHandle As Long, _
    ByVal dwProcessId As Long) As LongPtr

Public Declare PtrSafe Function CloseHandle Lib "kernel32.dll" ( _
    ByVal hObject As LongPtr) As Long

Public Declare PtrSafe Function GetModuleBaseNameW Lib "psapi.dll" ( _
    ByVal hProcess As LongPtr, _
    ByVal hModule As LongPtr, _
    ByVal lpBaseName As LongPtr, _
    ByVal nSize As Long) As Long

Public Declare PtrSafe Function VirtualAlloc Lib "kernel32.dll" ( _
    ByVal lpAddress As LongPtr, _
    ByVal dwSize As LongPtr, _
    ByVal flAllocationType As Long, _
    ByVal flProtect As Long) As LongPtr

Public Declare PtrSafe Function VirtualFree Lib "kernel32.dll" ( _
    ByVal lpAddress As LongPtr, _
    ByVal dwSize As LongPtr, _
    ByVal dwFreeType As Long) As Long

Public Declare PtrSafe Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" ( _
    ByVal Destination As LongPtr, _
    ByVal Source As LongPtr, _
    ByVal Length As LongPtr)

Public Declare PtrSafe Function GetCurrentProcess Lib "kernel32.dll" () As LongPtr
Public Declare PtrSafe Function GetCurrentProcessId Lib "kernel32.dll" () As Long

Public Declare PtrSafe Function DuplicateHandle Lib "kernel32.dll" ( _
    ByVal hSourceProcessHandle As LongPtr, _
    ByVal hSourceHandle As LongPtr, _
    ByVal hTargetProcessHandle As LongPtr, _
    ByRef lpTargetHandle As LongPtr, _
    ByVal dwDesiredAccess As Long, _
    ByVal bInheritHandle As Long, _
    ByVal dwOptions As Long) As Long
' НАДСТРОЙКА: WinLockAPI -> ModuleWinLockAPI' Системный класс для получения ТЕКСТОВОГО ПУТИ объекта ядра
Public Const ObjectNameInformation As Long = 1


