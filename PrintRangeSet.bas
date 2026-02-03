Attribute VB_Name = "PrintRangeSet"
'V1.0
Option Explicit

'====印刷範囲の自動設定====

'--- A:I の最初/最後のデータ行
Private Function GetAtoIDataRows(ws As Worksheet, ByRef firstRow As Long, ByRef lastRow As Long) As Boolean
    Dim f As Range, l As Range, rngCols As Range
    Set rngCols = ws.Range("A:I")
    On Error Resume Next
    Set f = rngCols.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlNext)
    Set l = rngCols.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If f Is Nothing Or l Is Nothing Then
        GetAtoIDataRows = False
    Else
        firstRow = f.row: lastRow = l.row
        GetAtoIDataRows = True
    End If
End Function

'--- 行 r の H列が SUM?
Private Function IsHSumRow(ws As Worksheet, ByVal r As Long) As Boolean
    Dim s As String
    If r < 1 Then Exit Function
    If Not ws.Cells(r, "H").HasFormula Then Exit Function
    s = UCase$(StrConv(ws.Cells(r, "H").Formula, vbNarrow))
    IsHSumRow = (InStr(1, s, "SUM(") > 0)
End Function

'--- 行 r が A:I で空白?
Private Function IsBlankRowAtoI(ws As Worksheet, ByVal r As Long) As Boolean
    Dim rng As Range, found As Range
    Set rng = ws.Range(ws.Cells(r, "A"), ws.Cells(r, "I"))
    On Error Resume Next
    Set found = rng.Find(What:="*", LookIn:=xlFormulas, LookAt:=xlPart)
    On Error GoTo 0
    IsBlankRowAtoI = (found Is Nothing)
End Function

'--- 手動水平改ページ 全削除
Private Sub ClearManualHBreaks(ws As Worksheet)
    Dim j As Long
    For j = ws.HPageBreaks.Count To 1 Step -1
        If ws.HPageBreaks(j).Type = xlPageBreakManual Then ws.HPageBreaks(j).Delete
    Next j
End Sub

'--- 既存の HPageBreaks を昇順配列で取得
Private Function GetBreakRowsSorted(ws As Worksheet) As Long()
    Dim arr() As Long, i As Long
    ReDim arr(1 To ws.HPageBreaks.Count)
    For i = 1 To ws.HPageBreaks.Count
        arr(i) = ws.HPageBreaks(i).Location.row
    Next
    ' 簡易ソート
    Dim a As Long, b As Long, t As Long
    For a = LBound(arr) To UBound(arr) - 1
        For b = a + 1 To UBound(arr)
            If arr(a) > arr(b) Then t = arr(a): arr(a) = arr(b): arr(b) = t
        Next b
    Next a
    GetBreakRowsSorted = arr
End Function

'================= 本処理 =================
Public Sub AutoSetPrint()
    Dim ws As Worksheet
    Dim r1 As Long, r2 As Long, rngPrint As Range
    Dim i As Long, sumRow As Long, breakRow As Long
    Dim brks() As Long, page2Start As Long, page3Start As Long

    If Not TypeName(ActiveSheet) = "Worksheet" Then
        MsgBox "ワークシート上で実行してください。", vbExclamation: Exit Sub
    End If
    Set ws = ActiveSheet

    If Not GetAtoIDataRows(ws, r1, r2) Then
        ws.PageSetup.PrintArea = "": MsgBox "A～I に印刷データがありません。", vbInformation: Exit Sub
    End If
    Set rngPrint = ws.Range(ws.Cells(r1, "A"), ws.Cells(r2, "I"))

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo Fin

    ' 基本設定
    With ws.PageSetup
        .PrintArea = rngPrint.Address
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .TopMargin = Application.CentimetersToPoints(1.91)
        .BottomMargin = Application.CentimetersToPoints(1.91)
        .LeftMargin = Application.CentimetersToPoints(0.64)
        .RightMargin = Application.CentimetersToPoints(0.64)
        .HeaderMargin = Application.CentimetersToPoints(0.76)
        .FooterMargin = Application.CentimetersToPoints(0.76)
    End With

    ' 最初だけリセット（以後は ResetAllPageBreaks を呼ばない）
    ws.ResetAllPageBreaks
    ClearManualHBreaks ws

    '--- 1→2ページ目の境界（H41..H37 SUM直後 ＞ 42行目空白なら 41直後 ＞ 直近空白）
    sumRow = 0
    For i = 41 To 37 Step -1
        If IsHSumRow(ws, i) Then sumRow = i: Exit For
    Next

    If sumRow > 0 Then
        breakRow = Application.Min(sumRow + 1, r2 + 1)
        ws.HPageBreaks.Add Before:=ws.Rows(breakRow)
    ElseIf IsBlankRowAtoI(ws, 42) Then
        If 42 <= Rows.Count Then ws.HPageBreaks.Add Before:=ws.Rows(42)
    Else
        brks = GetBreakRowsSorted(ws) ' 自動2ページ目先頭
        If UBound(brks) >= 1 Then
            Dim nextStart As Long, j As Long, foundBlank As Long
            nextStart = brks(1)
            For j = nextStart - 1 To r1 Step -1
                If IsBlankRowAtoI(ws, j) Then foundBlank = j: Exit For
            Next
            If foundBlank > 0 Then ws.HPageBreaks.Add Before:=ws.Rows(foundBlank)
        End If
    End If

    '----- 2→3ページ目の調整 -----
    brks = GetBreakRowsSorted(ws)
    If UBound(brks) >= 2 Then
        Dim r As Long, placed As Boolean
        page2Start = brks(1)
        page3Start = brks(2)

        ' ★新ルール：改ページ直後（page3Start）から「空白2連続」なら
        '    → 3ページ目を作らず、印刷範囲を page3Start-1 で切る
        If IsBlankRowAtoI(ws, page3Start) And IsBlankRowAtoI(ws, page3Start + 1) Then
            With ws.PageSetup
                .PrintArea = ws.Range(ws.Cells(r1, "A"), ws.Cells(page3Start - 1, "I")).Address
            End With
            MsgBox "2→3改ページ直後に空白が2行続くため、3ページ目は作らず空白の直前で印刷を切りました。", vbInformation
            GoTo Fin   ' 以降の 2→3 調整は不要
        End If

        ' （以降は従来）優先A：page3Start直前4行に SUM があればその直後
        Dim startScan As Long
        startScan = Application.Max(page2Start, page3Start - 4)
        placed = False
        For r = page3Start - 1 To startScan Step -1
            If IsHSumRow(ws, r) Then
                ws.HPageBreaks.Add Before:=ws.Rows(Application.Min(r + 1, r2 + 1))
                placed = True
                Exit For
            End If
        Next r

        ' 優先B：無ければ 2ページ目末から上向きに「直近 SUM直後 or 空白前」
        If Not placed Then
            For r = page3Start - 1 To page2Start Step -1
                If IsHSumRow(ws, r) Then
                    ws.HPageBreaks.Add Before:=ws.Rows(Application.Min(r + 1, r2 + 1))
                    placed = True
                    Exit For
                ElseIf IsBlankRowAtoI(ws, r) Then
                    ws.HPageBreaks.Add Before:=ws.Rows(r)
                    placed = True
                    Exit For
                End If
            Next r
            ' 連続データのみ→何もしない
        End If
    End If

    MsgBox "改ページを挿入しました", vbInformation

Fin:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
End Sub

