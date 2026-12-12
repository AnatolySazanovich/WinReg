VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "PerfProfiler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' @GITHUB_EXPORT
Option Explicit

Private Type TMetricSlot
    Label As String
    Cnt As Long
    TotalTicks As Currency
    MinTicks As Currency
    MaxTicks As Currency
End Type

Private m_Slots() As TMetricSlot
Private m_MaxSlots As Long
Private m_Freq As Currency

Public Sub Setup(ByVal maxMetrics As Long)
    m_MaxSlots = maxMetrics
    ReDim m_Slots(1 To m_MaxSlots)
    ModuleWinKernelAPI.QueryPerformanceFrequency m_Freq

    Dim i As Long
    For i = 1 To m_MaxSlots
        m_Slots(i).Label = "Metric #" & i
        m_Slots(i).Cnt = 0
        m_Slots(i).TotalTicks = 0
        m_Slots(i).MinTicks = 999999999999@
        m_Slots(i).MaxTicks = 0
    Next i
End Sub

Public Sub RegisterMetric(ByVal metricId As Long, ByVal metricLabel As String)
    If metricId >= 1 And metricId <= m_MaxSlots Then
        m_Slots(metricId).Label = metricLabel
    End If
End Sub

Public Function NowTicks() As Currency
    ModuleWinKernelAPI.QueryPerformanceCounter NowTicks
End Function

Public Sub AddTicks(ByVal metricId As Long, ByVal tStart As Currency, ByVal tEnd As Currency)
    If metricId < 1 Or metricId > m_MaxSlots Then Exit Sub
    Dim dt As Currency
    dt = tEnd - tStart
    If dt < 0 Then dt = 0

    With m_Slots(metricId)
        .Cnt = .Cnt + 1
        .TotalTicks = .TotalTicks + dt
        If dt < .MinTicks Then .MinTicks = dt
        If dt > .MaxTicks Then .MaxTicks = dt
    End With
End Sub

Public Sub WriteReport(ByRef targetLogger As Object, Optional ByVal title As String = "œ–Œ‘»À‹ œ–Œ»«¬Œƒ»“≈À‹ÕŒ—“» (QPC)")
    If m_Freq <= 0 Or targetLogger Is Nothing Then Exit Sub

    targetLogger.WriteLog "=== " & title & " ===", False
    Dim i As Long
    Dim totSec As Double, avgUs As Double, minUs As Double, maxUs As Double
    Dim lineStr As String

    For i = 1 To m_MaxSlots
        With m_Slots(i)
            If .Cnt > 0 Then
                totSec = CDbl(.TotalTicks) / CDbl(m_Freq)
                avgUs = (totSec * 1000000#) / CDbl(.Cnt)
                minUs = (CDbl(.MinTicks) / CDbl(m_Freq)) * 1000000#
                maxUs = (CDbl(.MaxTicks) / CDbl(m_Freq)) * 1000000#
            Else
                totSec = 0: avgUs = 0: minUs = 0: maxUs = 0
            End If

            lineStr = "[œ–Œ‘»À‹] " & Left$(.Label & Space$(27), 27) & _
                " | ¬˚ÁÓ‚Ó‚: " & Format$(.Cnt, "000000000") & _
                " | ¬ÒÂ„Ó: " & Format$(totSec, "0.000") & " Ò" & _
                " | Avg: " & Format$(avgUs, "0.0") & " ÏÍÒ" & _
                " | Min: " & Format$(minUs, "0.0") & " ÏÍÒ" & _
                " | Max: " & Format$(maxUs, "0.0") & " ÏÍÒ"
            targetLogger.WriteLog lineStr, False
        End With
    Next i
    targetLogger.WriteLog "=============================================================", False
End Sub

