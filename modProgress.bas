Attribute VB_Name = "modProgress"
Option Explicit

Private gProg As frmProgress

' === フェーズ進捗（リセットされる進捗）===
Private gPhaseTotal As Long
Private gPhaseDone As Long
Private gPhaseTitle As String

' === Marquee制御 ===
Private gMarqueeOn As Boolean
Private gMarqueeLastTick As Single

Public Sub Progress_Show()
    If gProg Is Nothing Then
        Set gProg = New frmProgress
        gProg.Show vbModeless
        DoEvents
    End If
End Sub

Public Sub Progress_Close()
    On Error Resume Next
    If Not gProg Is Nothing Then Unload gProg
    Set gProg = Nothing
    On Error GoTo 0
End Sub

Public Function Progress_CancelRequested() As Boolean
    If gProg Is Nothing Then
        Progress_CancelRequested = False
    Else
        Progress_CancelRequested = gProg.CancelRequested
    End If
End Function

Public Sub Progress_Update(ByVal done As Long, ByVal total As Long, ByVal info As String)
    If gProg Is Nothing Then Exit Sub
    gProg.SetProgress done, total, info
End Sub

' ===== フェーズ（0→100%でリセット）=====
Public Sub Progress_PhaseBegin(ByVal total As Long, ByVal title As String, Optional ByVal info As String = "")
    If total <= 0 Then total = 1
    gPhaseTotal = total
    gPhaseDone = 0
    gPhaseTitle = title
    gMarqueeOn = False

    Progress_Show
    Progress_Update 0, gPhaseTotal, IIf(Len(info) > 0, info, title & " 0/" & gPhaseTotal)
End Sub

Public Sub Progress_PhaseStep(Optional ByVal info As String = "", Optional ByVal inc As Long = 1)
    If gPhaseTotal <= 0 Then gPhaseTotal = 1
    If inc < 1 Then inc = 1

    gPhaseDone = gPhaseDone + inc
    If gPhaseDone > gPhaseTotal Then gPhaseDone = gPhaseTotal

    If Len(info) = 0 Then info = gPhaseTitle & " " & gPhaseDone & "/" & gPhaseTotal
    Progress_Update gPhaseDone, gPhaseTotal, info
End Sub

Public Sub Progress_PhaseSet(ByVal done As Long, ByVal total As Long, Optional ByVal info As String = "")
    If total <= 0 Then total = 1
    gPhaseTotal = total
    gPhaseDone = done
    If gPhaseDone < 0 Then gPhaseDone = 0
    If gPhaseDone > gPhaseTotal Then gPhaseDone = gPhaseTotal
    Progress_Update gPhaseDone, gPhaseTotal, info
End Sub

' ===== Marquee（ループバー）=====
Public Sub Progress_MarqueeBegin(ByVal title As String, Optional ByVal info As String = "")
    Progress_Show
    gMarqueeOn = True
    gMarqueeLastTick = Timer

    On Error Resume Next
    gProg.StartMarquee title, info
    On Error GoTo 0
End Sub

Public Sub Progress_MarqueeTick(Optional ByVal info As String = "", Optional ByVal seconds As Double = 0.1)
    If Not gMarqueeOn Then Exit Sub

    Dim t As Single: t = Timer
    If t < gMarqueeLastTick Then gMarqueeLastTick = t

    If (t - gMarqueeLastTick) >= seconds Then
        gMarqueeLastTick = t
        On Error Resume Next
        gProg.TickMarquee info
        On Error GoTo 0
    End If
End Sub

Public Sub Progress_MarqueeEnd()
    gMarqueeOn = False
    On Error Resume Next
    gProg.StopMarquee
    On Error GoTo 0
End Sub

