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
Option Explicit

Public CancelRequested As Boolean
Private mStart As Double

Private Sub UserForm_Initialize()
    CancelRequested = False
    mStart = Timer
    
    lblTitle.Caption = "取込中..."
    lblInfo.Caption = ""
    lblPct.Caption = "0%"
    
    lblBar.Caption = ""
    lblBar.width = 0
End Sub

Public Sub SetProgress(ByVal done As Long, ByVal total As Long, ByVal info As String)
    Dim p As Double
    If total <= 0 Then total = 1
    p = done / total
    If p < 0 Then p = 0
    If p > 1 Then p = 1
    
    lblInfo.Caption = info
    lblPct.Caption = Format(p, "0%")
    
    lblBar.width = fraBar.InsideWidth * p
    
    ' 画面更新（固まり防止）
    DoEvents
End Sub

Private Sub cmdCancel_Click()
    CancelRequested = True
    lblTitle.Caption = "キャンセル要求を受け付けました..."
End Sub

