Attribute VB_Name = "MarkDelete"
'V1.0
'================= 手動クリア用ユーティリティ =================
Option Explicit

' ▼ 監視と同じ行範囲をA列側に適用したいときは、WATCH_ADDRを使って
'   対象の行を決めています（例：G2:G1000 → 2～1000行のA列）。
Private Const WATCH_ADDR As String = "G2:G1000"

' ▼ 除外したいシート名があればカンマ区切りで
Private Const EXCLUDE_SHEETS As String = "原紙,書式ルール用"   ' 例: "設定,マスター"

' ------------------------------------------------------------
' 今アクティブなシートのA列だけを、赤以外ならクリア
' ------------------------------------------------------------
Public Sub ClearA_IfNotRed_CurrentSheet()
    Dim Sh As Worksheet
    Set Sh = ActiveSheet
    If IsExcludedSheet(Sh.Name, EXCLUDE_SHEETS) Then Exit Sub

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo CleanUp

    Dim tgt As Range
    Set tgt = AColumnRangeFromWatch(Sh, WATCH_ADDR) ' 例：A2:A1000

    Dim c As Range, n As Long
    For Each c In tgt.Cells
        If Len(c.Value) > 0 Then
            If Not IsRedFontGlobal(c) Then
                c.ClearContents
                n = n + 1
            End If
        End If
    Next c

    MsgBox "クリア件数: " & n & " 件（赤文字は保持）", vbInformation

CleanUp:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub


'=== 1シート分の実処理（赤以外クリア） ===
Private Function ClearA_OneSheet(ByVal Sh As Worksheet) As Long
    Dim tgt As Range, c As Range, cnt As Long
    Set tgt = AColumnRangeFromWatch(Sh, WATCH_ADDR)

    For Each c In tgt.Cells
        If Len(c.Value) > 0 Then
            If Not IsRedFontGlobal(c) Then
                c.ClearContents
                cnt = cnt + 1
            End If
        End If
    Next c

    ClearA_OneSheet = cnt
End Function

'=== WATCH_ADDR（例：G2:G1000）から、同じ行のA列範囲（例：A2:A1000）を作る ===
Private Function AColumnRangeFromWatch(ByVal Sh As Worksheet, ByVal watchAddr As String) As Range
    Dim watchRng As Range
    Set watchRng = Sh.Range(watchAddr)
    ' WATCH_ADDR の「行範囲」をA列に投影
    Set AColumnRangeFromWatch = Intersect(Sh.Columns("A"), watchRng.EntireRow)
End Function

'=== 赤文字判定（条件付き書式も考慮）。どこからでも呼べるよう Public ===
Public Function IsRedFontGlobal(ByVal tgt As Range) As Boolean
    On Error Resume Next
    Dim clr As Long, idx As Variant
    clr = tgt.DisplayFormat.Font.Color
    idx = tgt.DisplayFormat.Font.ColorIndex

    If Not IsError(idx) Then
        If idx = 3 Then IsRedFontGlobal = True: Exit Function ' 既定の赤
    End If

    If clr = vbRed Then
        IsRedFontGlobal = True
    Else
        Dim r As Long, g As Long, b As Long
        r = clr Mod 256: g = (clr \ 256) Mod 256: b = (clr \ 65536) Mod 256
        If r >= 180 And g <= 60 And b <= 60 Then IsRedFontGlobal = True
    End If
End Function

'=== 除外シート判定（大文字小文字無視） ===
Public Function IsExcludedSheet(ByVal sheetName As String, ByVal csv As String) As Boolean
    Dim arr() As String, i As Long, s As String
    If Len(Trim$(csv)) = 0 Then Exit Function
    arr = Split(csv, ",")
    For i = LBound(arr) To UBound(arr)
        s = Trim$(arr(i))
        If Len(s) > 0 Then
            If StrComp(sheetName, s, vbTextCompare) = 0 Then
                IsExcludedSheet = True
                Exit Function
            End If
        End If
    Next i
End Function
'================= ここまで =================

