VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "MsgLogger"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' @GITHUB_EXPORT
Option Explicit

Private currentMask As Long
Private logFilePath As String
Private fileStream As Integer
Private isSilentMode As Boolean

Private Sub Class_Initialize()

    currentMask = 1
    logFilePath = ""
    fileStream = 0
    isSilentMode = (Environ("SILENT_MODE") = "Y")
End Sub

Public Sub Setup(ByVal modeMask As Long, Optional ByVal customLogPath As String = "")
    If Len(Trim$(customLogPath)) > 0 Then
        If Mid$(customLogPath, 2, 1) <> ":" And Left$(customLogPath, 1) <> "\" Then
            customLogPath = ModuleWinRegIni.GetSystemRootDir() & customLogPath
        End If
        If LCase$(Right$(customLogPath, 4)) <> ".log" Then
            customLogPath = customLogPath & ".log"
        End If
        Dim fsoLog As Object: Set fsoLog = CreateObject("Scripting.FileSystemObject")
        Dim pLogDir As String: pLogDir = fsoLog.GetParentFolderName(customLogPath)
        If Len(pLogDir) > 0 And Not fsoLog.FolderExists(pLogDir) Then fsoLog.CreateFolder pLogDir
        Set fsoLog = Nothing
    End If

    On Error Resume Next
    Reset
    On Error GoTo 0

    currentMask = modeMask

    If (currentMask And 2) = 2 Then
        If customLogPath = "" Then
            logFilePath = "G:\Data_warehouse_Registry_Global\winreg_run.log"
        Else
            logFilePath = customLogPath
        End If

        On Error Resume Next
        If fileStream > 0 Then
            Close #fileStream
            fileStream = 0
        End If

        Dim testStream As Long
        testStream = FreeFile

        Open logFilePath For Binary Lock Read Write As #testStream
        Close #testStream
        On Error GoTo 0

        fileStream = FreeFile
        Open logFilePath For Append As #fileStream
    End If
End Sub

Public Sub WriteLog(ByVal messageText As String, Optional ByVal isCriticalError As Boolean = False)
    Dim formattedMsg As String
    formattedMsg = Format(Now, "YYYY-MM-DD HH:NN:SS") & " | " & messageText

    If (currentMask And 1) = 1 Then
        Debug.Print formattedMsg
    End If

    If (currentMask And 2) = 2 And fileStream > 0 Then
        On Error Resume Next
        Print #fileStream, formattedMsg
        If Err.Number = 52 Then
            Err.Clear
            fileStream = FreeFile
            Open logFilePath For Append As #fileStream
            Print #fileStream, formattedMsg
        End If
        On Error GoTo 0
    End If

    If (currentMask And 4) = 4 Then
        If Not isSilentMode Then
            If isCriticalError Then
                MsgBox messageText, vbCritical, "WinReg Global - ÎØÈÁÊÀ"
            Else
                MsgBox messageText, vbInformation, "WinReg Global"
            End If
        Else

            Debug.Print "[SILENT BYPASS MSG] " & messageText
        End If
    End If
End Sub

Private Sub Class_Terminate()
    If fileStream > 0 Then
        Close #fileStream
        fileStream = 0
    End If
End Sub
Public Sub CloseLog()
    On Error Resume Next
    Reset
    On Error GoTo 0
End Sub

