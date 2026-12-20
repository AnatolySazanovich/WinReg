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
    Name As String
    CallCount As Long
    TotalTicks As Currency
    MinTicks As Currency
    MaxTicks As Currency
    startTick As Currency
    IsRegistered As Boolean
End Type

Private m_Slots() As TMetricSlot
Private m_MaxSlots As Long
Private m_Freq As Currency
Private m_Enabled As Boolean

Private Sub Class_Initialize()
    If QueryPerformanceFrequency(m_Freq) = 0 Then m_Freq = 0
    m_Enabled = (m_Freq > 0)
End Sub

Public Sub Setup(ByVal maxCount As Long)
    m_MaxSlots = maxCount
    If maxCount > 0 Then
        ReDim m_Slots(0 To maxCount)
    End If
End Sub

Public Sub RegisterMetric(ByVal slotId As Long, ByVal metricName As String)
    If slotId < 0 Or slotId > m_MaxSlots Then Exit Sub
    m_Slots(slotId).Name = metricName
    m_Slots(slotId).CallCount = 0
    m_Slots(slotId).TotalTicks = 0
    m_Slots(slotId).MinTicks = 922337203685477.5807@
    m_Slots(slotId).MaxTicks = 0
    m_Slots(slotId).IsRegistered = True
End Sub

Public Function NowTicks() As Currency
    Dim t As Currency
    QueryPerformanceCounter t
    NowTicks = t
End Function

Public Sub StartOp(ByVal slotId As Long)
    If Not m_Enabled Then Exit Sub
    If slotId < 0 Or slotId > m_MaxSlots Then Exit Sub
    QueryPerformanceCounter m_Slots(slotId).startTick
End Sub

Public Sub EndOp(ByVal slotId As Long, Optional ByVal explicitStart As Currency = 0)
    If Not m_Enabled Then Exit Sub
    If slotId < 0 Or slotId > m_MaxSlots Then Exit Sub
    Dim endT As Currency
    QueryPerformanceCounter endT

    Dim st As Currency
    If explicitStart <> 0 Then st = explicitStart Else st = m_Slots(slotId).startTick
    Dim diff As Currency: diff = endT - st
    If diff < 0 Then diff = 0

    With m_Slots(slotId)
        .CallCount = .CallCount + 1
        .TotalTicks = .TotalTicks + diff
        If diff < .MinTicks Then .MinTicks = diff
        If diff > .MaxTicks Then .MaxTicks = diff
    End With
End Sub

Public Sub WriteReport(ByRef Log As Object, Optional ByVal title As String = "PERFORMANCE PROFILE (QPC)", Optional ByVal lang As String = "EN")
    If Not m_Enabled Then Exit Sub
    If Log Is Nothing Then Exit Sub
    If m_MaxSlots <= 0 Then Exit Sub

    Dim isRu As Boolean: isRu = (UCase$(Trim$(lang)) = "RU")
    Dim lblPref As String, lblCalls As String, lblTotal As String
    Dim lblSec As String, lblUs As String

    If isRu Then
        lblPref = "[ÏÐÎÔÈËÜ] "
        lblCalls = " | Âûçîâîâ: "
        lblTotal = " | Âñåãî: "
        lblSec = " ñ | Avg: "
        lblUs = " ìêñ"
    Else
        lblPref = "[PROFILE] "
        lblCalls = " | Calls: "
        lblTotal = " | Total: "
        lblSec = " s | Avg: "
        lblUs = " us"
    End If

    Log.WriteLog "=== " & title & " ==="

    Dim i As Long, totalSec As Double, avgUs As Double, minUs As Double, maxUs As Double
    For i = 0 To m_MaxSlots
        With m_Slots(i)
            If .IsRegistered And .CallCount > 0 Then
                totalSec = CDbl(.TotalTicks) / CDbl(m_Freq)
                avgUs = (totalSec / .CallCount) * 1000000#
                minUs = (CDbl(.MinTicks) / CDbl(m_Freq)) * 1000000#
                maxUs = (CDbl(.MaxTicks) / CDbl(m_Freq)) * 1000000#

                Log.WriteLog lblPref & PadRight(.Name, 34) & _
                             lblCalls & Format$(.CallCount, "00000000") & _
                             lblTotal & Format$(totalSec, "0.000") & _
                             lblSec & Format$(avgUs, "0.0") & lblUs & _
                             " | Min: " & Format$(minUs, "0.0") & lblUs & _
                             " | Max: " & Format$(maxUs, "0.0") & lblUs
            End If
        End With
    Next i
End Sub

Private Function PadRight(ByVal s As String, ByVal totalLen As Long) As String
    If Len(s) >= totalLen Then PadRight = s Else PadRight = s & Space$(totalLen - Len(s))
End Function
Public Sub AddTicks(ByVal slotId As Long, ByVal startTick As Currency, ByVal endTick As Currency)
    If Not m_Enabled Then Exit Sub
    If slotId < 0 Or slotId > m_MaxSlots Then Exit Sub
    Dim diff As Currency: diff = endTick - startTick
    If diff < 0 Then diff = 0

    With m_Slots(slotId)
        .CallCount = .CallCount + 1
        .TotalTicks = .TotalTicks + diff
        If diff < .MinTicks Then .MinTicks = diff
        If diff > .MaxTicks Then .MaxTicks = diff
    End With
End Sub

