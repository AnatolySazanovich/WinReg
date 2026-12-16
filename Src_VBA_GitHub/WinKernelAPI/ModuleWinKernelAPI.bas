Attribute VB_Name = "ModuleWinKernelAPI"
' @GITHUB_EXPORT
#If VBA7 Then
Public Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
Public Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long

#Else
Private Declare Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long
#End If

Private Declare PtrSafe Sub RtlMoveMemory Lib "kernel32.dll" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
#If VBA7 Then
Private Declare PtrSafe Function SetThreadExecutionState Lib "kernel32.dll" (ByVal esFlags As Long) As Long
#Else
Private Declare Function SetThreadExecutionState Lib "kernel32.dll" (ByVal esFlags As Long) As Long
#End If

Private Const ES_CONTINUOUS As Long = &H80000000
Private Const ES_SYSTEM_REQUIRED As Long = &H1&

Private curStart As Currency
Private curFreq As Currency
' Красивая и безопасная обёртка для копирования памяти
Public Sub CopyMemory(ByVal destPtr As LongPtr, ByVal srcPtr As LongPtr, ByVal bytesCount As Long)

    If destPtr = 0 Or srcPtr = 0 Or bytesCount <= 0 Then Exit Sub
    RtlMoveMemory destPtr, srcPtr, bytesCount
End Sub
' Сервисная функция: Быстрое превращение первых 4 байт массива в Long
Public Function CastBytesToLong(ByRef bytes() As Byte) As Long
    Dim result As Long
    ' Передаем адреса элементов в нашу обертку
    CopyMemory VarPtr(result), VarPtr(bytes(0)), 4
    CastBytesToLong = result
End Function

' Начать отсчет времени
Public Sub StartTimer()
    QueryPerformanceFrequency curFreq
    QueryPerformanceCounter curStart
End Sub
' Получить прошедшее время в миллисекундах (с дробной частью)
Public Function StopTimer() As Double
    Dim curEnd As Currency
    If curFreq = 0 Then
        StopTimer = 0
        Exit Function
    End If
    QueryPerformanceCounter curEnd
    ' Вычисляем разницу и переводим в миллисекунды
    StopTimer = CDbl(curEnd - curStart) / CDbl(curFreq) * 1000
End Function
Public Sub SetSleepPrevention(ByVal enablePrevent As Boolean)
    On Error Resume Next
    If enablePrevent Then
        SetThreadExecutionState ES_CONTINUOUS Or ES_SYSTEM_REQUIRED
    Else
        SetThreadExecutionState ES_CONTINUOUS
    End If
    On Error GoTo 0
End Sub

Public Function CreatePerfProfiler() As PerfProfiler
    Set CreatePerfProfiler = New PerfProfiler
End Function

