Attribute VB_Name = "ModuleFileIO"
' @GITHUB_EXPORT
Option Explicit

Private currentPath As String
Private textBuffer As String

Public Function OpenCsvStream(ByVal filePath As String) As Boolean
    On Error GoTo ErrorHandler
    currentPath = filePath
    textBuffer = ""
    On Error Resume Next
    If Dir(currentPath) <> "" Then Kill currentPath
    On Error GoTo ErrorHandler
    OpenCsvStream = True
    Exit Function
ErrorHandler:
    OpenCsvStream = False
End Function

Public Sub WriteCsvLine(ByVal textLine As String)
    textBuffer = textBuffer & textLine & "|" & vbCrLf
End Sub
' НАДСТРОЙКА: WinKernelAPI
' МОДУЛЬ: modFileIO -> Найти процедуру FlushCsvStream
Public Sub FlushCsvStream()
    On Error Resume Next
    If currentPath = "" Or textBuffer = "" Then Exit Sub

    ' СНАЙПЕРСКАЯ ОЧИСТКА: Полностью вырезаем любые бинарные нули ядра Windows,
    ' чтобы они не притворялись знаком конца файла (EOF) для СУБД Oracle!
    textBuffer = Replace(textBuffer, vbNullChar, "")

    Dim objStream As Object
    Set objStream = CreateObject("ADODB.Stream")
    objStream.Type = 2
    objStream.Charset = "utf-8"
    objStream.Open

    If Dir(currentPath) <> "" Then
        objStream.LoadFromFile currentPath
        objStream.Position = objStream.Size
    End If

    objStream.WriteText textBuffer
    objStream.SaveToFile currentPath, 2
    objStream.Close
    Set objStream = Nothing

    textBuffer = ""
    On Error GoTo 0
End Sub

Public Sub CloseCsvStream(ByVal filePath As String)
    On Error Resume Next
    If textBuffer <> "" Then Call FlushCsvStream
    currentPath = ""
    textBuffer = ""
    On Error GoTo 0
End Sub

