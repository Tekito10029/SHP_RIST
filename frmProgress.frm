VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmProgress 
   Caption         =   "取込進捗"
   ClientHeight    =   2820
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8160
   OleObjectBlob   =   "frmProgress.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "frmProgress"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'V1.6
Option Explicit

Public CancelRequested As Boolean
Private mStart As Double

' === Marquee用（ループバー）===
Private mMarqueeOn As Boolean
Private mMarqueePos As Single
Private mMarqueeStep As Single
Private mMarqueeWidth As Single

Private mMarqueeDir As Long
Private mMarqueeLast As Single

Private Sub UserForm_Initialize()
    CancelRequested = False
    mStart = Timer

    lblTitle.Caption = "処理中..."
    lblInfo.Caption = ""
    lblPct.Caption = "0%"

    lblBar.Caption = ""
    lblBar.width = 0
End Sub

Private Sub cmdCancel_Click()
    CancelRequested = True
    lblTitle.Caption = "キャンセル要求中..."
End Sub

Public Sub SetProgress(ByVal done As Long, ByVal total As Long, ByVal info As String)
    ' Marqueeと排他
    mMarqueeOn = False

    Dim p As Double
    If total <= 0 Then total = 1
    p = done / total
    If p < 0 Then p = 0
    If p > 1 Then p = 1

    lblInfo.Caption = info
    lblPct.Caption = Format(p, "0%")

    lblBar.width = fraBar.InsideWidth * p
    DoEvents
End Sub

'==== Marquee（ループバー）====
Public Sub StartMarquee(ByVal title As String, ByVal info As String)
    mMarqueeOn = True

    lblTitle.Caption = title
    lblInfo.Caption = info
    lblPct.Caption = ""          ' %表示は消す

    ' バー長（25%）
    mMarqueeWidth = fraBar.InsideWidth * 0.25
    If mMarqueeWidth < 20 Then mMarqueeWidth = 20
    If mMarqueeWidth > fraBar.InsideWidth Then mMarqueeWidth = fraBar.InsideWidth

    lblBar.Caption = ""
    lblBar.width = mMarqueeWidth
    lblBar.Left = 0

    ' 往復＆時間ベース
    mMarqueePos = 0
    mMarqueeDir = 1
    mMarqueeStep = 150           ' ★速度(px/秒) 150?300で好み調整
    mMarqueeLast = Timer

    DoEvents
End Sub

Public Sub TickMarquee(Optional ByVal info As String = "")
    If Not mMarqueeOn Then Exit Sub
    If Len(info) > 0 Then lblInfo.Caption = info

    Dim t As Single: t = Timer
    ' 日跨ぎ対策
    If t < mMarqueeLast Then mMarqueeLast = t

    Dim dt As Single
    dt = t - mMarqueeLast
    If dt <= 0 Then Exit Sub
    mMarqueeLast = t

    Dim maxLeft As Single
    maxLeft = fraBar.InsideWidth - lblBar.width
    If maxLeft < 0 Then maxLeft = 0

    ' dt秒ぶん移動（時間ベース）
    mMarqueePos = mMarqueePos + (mMarqueeDir * mMarqueeStep * dt)

    ' 端で反転（往復）
    If mMarqueePos > maxLeft Then
        mMarqueePos = maxLeft
        mMarqueeDir = -1
    ElseIf mMarqueePos < 0 Then
        mMarqueePos = 0
        mMarqueeDir = 1
    End If

    lblBar.Left = mMarqueePos
    DoEvents
End Sub


Public Sub StopMarquee()
    mMarqueeOn = False
    lblPct.Caption = "0%"
End Sub

