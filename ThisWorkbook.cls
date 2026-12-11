VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'V1.2
Option Explicit

'================ 設定（必要に応じて変更） ================
Private Const WATCH_B As String = "B2:B1000"  ' B列の監視範囲（曜日入力）
Private Const WATCH_C As String = "C2:C1000"  ' 参考：C側範囲（直接は監視しない）
Private Const WATCH_G As String = "G2:G1000"  ' G列の監視範囲（自動整形）
Private Const WATCH_H As String = "H2:H1000"  ' H列の監視範囲（重量→A列マーク）
Private Const WATCH_E As String = "E2:E1000"  ' E列の監視範囲（部分強調）
Private Const STAMP_TEXT As String = "☆"      ' A列に書くスタンプ文字
Private Const EXCLUDE_SHEETS As String = "書式ルール用,原紙"   ' 例: "設定,マスター"
' E列で太字・赤にしたい語（カンマ区切り）。例: "至急,重要,確認"
Private Const E_KEYWORDS_CSV As String = "急ぎ,AZ,一部納期変更,納期変更,変更,客先手配便,客先便,路線便出荷,YG便,発注,再めっき,クレーム品,訂正"
'===========================================================

'▼ ブック全体：B/G/H/E列の変更を監視
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    On Error GoTo CleanExit

    ' 行の挿入/削除など「行全体」操作が原因の変更は一切処理しない
    If IsRowInsertDeleteChange(Target, Sh) Then Exit Sub
    If IsExcludedSheet(Sh.Name, EXCLUDE_SHEETS) Then Exit Sub

    Application.EnableEvents = False

    Dim c As Range, rng As Range

    '--- B列：日付→C列に「（曜日）」を太字で自動入力（上2行が空白でない場合は入れない） ---
    Set rng = Intersect(Target, Sh.Range(WATCH_B))
    If Not rng Is Nothing Then
        For Each c In rng.Cells
            If Not c.HasFormula Then
                Dim v As Variant: v = c.Value
                If IsDate(v) Then
                    ' 直上2行が空白かチェック（B列の r-1 と r-2）
                    If HasTwoConsecutiveBlanksAbove(Sh, c.row, "B") Then
                        Dim d As Date: d = CDate(v)
                        Dim yobi As String: yobi = "（" & WeekdayJP(d) & "）" ' 全角カッコ
                        Dim tgtC As Range: Set tgtC = Sh.Cells(c.row, "C")
                        tgtC.Value = yobi
                        tgtC.Characters(1, Len(yobi)).Font.Bold = True
                    Else
                        ' 条件を満たさない場合は「入力しない」（既存値は触らない）
                    End If
                End If
            End If
        Next
    End If

    '--- G列：入荷の自動付与＋（MM/DD入荷）括弧化 ---
    Set rng = Intersect(Target, Sh.Range(WATCH_G))
    If Not rng Is Nothing Then
        For Each c In rng.Cells
            If Not c.HasFormula Then
                Dim tg As Variant, sG As String, tmp As String
                tg = c.Value
                If VarType(tg) = vbString Or VarType(tg) = vbDouble Then
                    sG = CStr(tg)
                    If InStr(sG, "/") > 0 Or InStr(sG, "／") > 0 Then
                        ' 1) MM/DD の直後に「入荷」を自動付与（既に付いていれば何もしない）
                        tmp = EnsureNyukaAfterDate(sG)
                        ' 2) 「MM/DD入荷」だけを括弧で包む（前3～4桁数字は括弧外／二重回避）
                        tmp = WrapDateOnly_KeepCode(tmp, "（", "）")  ' 半角にするなら "(" , ")"
                        If tmp <> sG Then c.Value = tmp
                    End If
                End If
            End If

            ' G列変更時も、最終的なマークはH列の“重量入力”で決定
            Dim hCell As Range, aCell As Range
            Set hCell = Sh.Cells(c.row, "H")
            Set aCell = Sh.Cells(c.row, "A")
            ApplyStampByWeight hCell, aCell, STAMP_TEXT
        Next
    End If

    '--- H列：重量入力（数式でない数値）があればA列にマーク、無ければ削除 ---
    Set rng = Intersect(Target, Sh.Range(WATCH_H))
    If Not rng Is Nothing Then
        For Each c In rng.Cells
            Dim aCell2 As Range: Set aCell2 = Sh.Cells(c.row, "A")
            ApplyStampByWeight c, aCell2, STAMP_TEXT
        Next
    End If

    '--- E列：指定キーワードのみ“太字・赤”に（部分書式） ---
    Set rng = Intersect(Target, Sh.Range(WATCH_E))
    If Not rng Is Nothing Then
        For Each c In rng.Cells
            If Not c.HasFormula Then
                ApplyBoldRedKeywords c, E_KEYWORDS_CSV
            End If
        Next
    End If

CleanExit:
    Application.EnableEvents = True
End Sub

'================== 行操作スキップ判定 ==================
' 行の挿入/削除など「行全体が対象」の変更を検知して True を返す
Private Function IsRowInsertDeleteChange(ByVal Target As Range, ByVal Sh As Object) As Boolean
    Dim addr As String
    addr = Target.Address(False, False)

    ' 例: "5:5" や "3:10" のような行参照アドレス
    If InStr(addr, ":") > 0 And InStr(addr, "$") = 0 Then
        IsRowInsertDeleteChange = True
        Exit Function
    End If

    ' シート全列分に及ぶ変更（= 行全体に相当）
    If Target.Columns.Count >= Sh.Columns.Count Then
        IsRowInsertDeleteChange = True
        Exit Function
    End If
End Function

'================== B→C：曜日入力支援 ==================
' 上方向に連続する2行が空白か判定（row-1 と row-2 が空）
Private Function HasTwoConsecutiveBlanksAbove(ByVal Sh As Object, ByVal row As Long, ByVal colName As String) As Boolean
    If row <= 2 Then
        ' 行番号が2以下なら「上に2行」存在しない → 条件未満と見なす（= False）
        HasTwoConsecutiveBlanksAbove = False
        Exit Function
    End If

    Dim v1 As Variant, v2 As Variant
    v1 = Sh.Cells(row - 1, colName).Value
    v2 = Sh.Cells(row - 2, colName).Value

    HasTwoConsecutiveBlanksAbove = (Len(Trim$(CStr(v1))) = 0 And Len(Trim$(CStr(v2))) = 0)
End Function

' 日本語曜日1文字を返す（例：月, 火, …）
Private Function WeekdayJP(ByVal d As Date) As String
    Dim n As Integer
    n = VBA.Weekday(d, vbSunday) ' 1=日, 7=土
    WeekdayJP = Choose(n, "日", "月", "火", "水", "木", "金", "土")
End Function

'================== A列マーク制御（重量で判断） ==================
Private Sub ApplyStampByWeight(ByVal hCell As Range, ByVal aCell As Range, ByVal stamp As String)
    If HasWeightInput(hCell) Then
        aCell.Value = stamp                 ' 重量が“入力”されていれば表示
    Else
        If Not IsRedFont(aCell) Then        ' 赤は消さない
            aCell.ClearContents             ' 重量が無ければ削除
        End If
    End If
End Sub

' 「重量が入力されているか」を判定：数式でなく、非空で、数値
Private Function HasWeightInput(ByVal hCell As Range) As Boolean
    If hCell Is Nothing Then Exit Function
    If hCell.HasFormula Then Exit Function
    Dim s As String: s = Trim$(CStr(hCell.Value))
    If Len(s) = 0 Then Exit Function
    If IsNumeric(s) Then HasWeightInput = True
End Function

'================== 書式ヘルパ ==================
' 赤文字判定（条件付き書式も考慮）
Private Function IsRedFont(ByVal tgt As Range) As Boolean
    On Error Resume Next
    Dim clr As Long, idx As Variant
    clr = tgt.DisplayFormat.Font.Color
    idx = tgt.DisplayFormat.Font.ColorIndex

    If Not IsError(idx) Then
        If idx = 3 Then IsRedFont = True: Exit Function ' 既定の赤
    End If

    If clr = vbRed Then
        IsRedFont = True
    Else
        Dim r As Long, g As Long, b As Long
        r = clr Mod 256: g = (clr \ 256) Mod 256: b = (clr \ 65536) Mod 256
        If r >= 180 And g <= 60 And b <= 60 Then IsRedFont = True
    End If
End Function

' 除外シート（カンマ区切り、大文字小文字無視）
Private Function IsExcludedSheet(ByVal sheetName As String, ByVal csv As String) As Boolean
    Dim arr() As String, i As Long, s As String
    If Len(Trim$(csv)) = 0 Then Exit Function
    arr = Split(csv, ",")
    For i = LBound(arr) To UBound(arr)
        s = Trim$(arr(i))
        If Len(s) > 0 Then
            If StrComp(sheetName, s, vbTextCompare) = 0 Then IsExcludedSheet = True: Exit Function
        End If
    Next
End Function

'================== G列：入荷付与＋括弧化のヘルパー ==================
' MM/DD の直後に「入荷」を自動付与（既に入荷が続いていれば付けない）
Private Function EnsureNyukaAfterDate(ByVal s As String) As String
    Dim re As Object: Set re = CreateObject("VBScript.RegExp")
    Dim m As Object, OUT As String, pos As Long
    Dim pat As String
    
    ' 3桁コード + 月/日 を拾う（/ と ／対応、日付は 1-12 / 1-31）
    ' 製造番号は3桁優先。11月・12月を4桁コードと誤認しない。
    pat = "(\d{3,4}?)((?:1[0-2]|0?[1-9])[/／](?:3[01]|[12]\d|0?[1-9]))"          ' 変種: "\d{1,2}[/／\-.]\d{1,2}"

    re.pattern = pat
    re.Global = True
    re.IgnoreCase = False

    OUT = "": pos = 1
    For Each m In re.Execute(s)
        Dim st As Long, en As Long: st = m.FirstIndex + 1: en = st + m.Length - 1
        Dim next2 As String: next2 = NextNonSpaceTwo(s, en)

        If next2 = "入荷" Then
            OUT = OUT & mid$(s, pos, en - pos + 1)
        Else
            OUT = OUT & mid$(s, pos, en - pos + 1) & "入荷"
        End If
        pos = en + 1
    Next
    OUT = OUT & mid$(s, pos)

    EnsureNyukaAfterDate = OUT
End Function

' 「MM/DD入荷」だけを1パスで括弧化。数字は触らない／二重括弧にしない
' 「MM/DD入荷」だけを括弧化（コードは括弧の外）
Private Function WrapDateOnly_KeepCode(ByVal s As String, ByVal parL As String, ByVal parR As String) As String
    Dim re As Object: Set re = CreateObject("VBScript.RegExp")
    Dim m As Object, OUT As String, pos As Long
    Dim pat As String

    ' ★末尾のスペースは入れない★
    ' 3～4桁コード + 月/日入荷（/ と ／対応、日付は 1-12 / 1-31、2桁日優先）
    ' 製造番号は3桁優先。11月・12月を4桁コードと誤認しない。
    pat = "(\d{3,4}?)((?:1[0-2]|0?[1-9])[/／](?:3[01]|[12]\d|0?[1-9])入荷)"

    re.pattern = pat
    re.Global = True
    re.IgnoreCase = False

    OUT = "": pos = 1
    For Each m In re.Execute(s)
        Dim st As Long, en As Long
        st = m.FirstIndex + 1
        en = st + m.Length - 1

        Dim code As String, dateNyuka As String
        code = m.SubMatches(0)       ' 401
        dateNyuka = m.SubMatches(1)  ' 2/3入荷

        ' 日付入荷部分の開始/終了位置（1-based）
        Dim dateSt As Long, dateEn As Long
        dateSt = st + Len(code)
        dateEn = dateSt + Len(dateNyuka) - 1

        ' すでに（ … ）や( … )で囲まれているかを、日付入荷の前後で判定
        Dim chL As String, chR As String
        chL = PrevNonSpaceChar(s, dateSt)
        chR = NextNonSpaceChar(s, dateEn)

        If (chL = "（" Or chL = "(") And (chR = "）" Or chR = ")") Then
            ' 既に括弧済みなら、そのまま
            OUT = OUT & mid$(s, pos, en - pos + 1)
        Else
            ' コードは外、日付入荷だけ括弧
            OUT = OUT & mid$(s, pos, st - pos) & code & parL & dateNyuka & parR
        End If

        pos = en + 1
    Next

    OUT = OUT & mid$(s, pos)
    WrapDateOnly_KeepCode = OUT
End Function

' 左側の直近 非空白1文字
Private Function PrevNonSpaceChar(ByVal s As String, ByVal idx As Long) As String
    Dim i As Long: i = idx - 1
    Do While i >= 1 And mid$(s, i, 1) = " "
        i = i - 1
    Loop
    If i >= 1 Then PrevNonSpaceChar = mid$(s, i, 1) Else PrevNonSpaceChar = ""
End Function

' 右側の直近 非空白1文字
Private Function NextNonSpaceChar(ByVal s As String, ByVal idx As Long) As String
    Dim i As Long: i = idx + 1
    Do While i <= Len(s) And mid$(s, i, 1) = " "
        i = i + 1
    Loop
    If i <= Len(s) Then NextNonSpaceChar = mid$(s, i, 1) Else NextNonSpaceChar = ""
End Function

' 右側の直近 非空白2文字（"入荷"検出用）
Private Function NextNonSpaceTwo(ByVal s As String, ByVal idx As Long) As String
    Dim i As Long: i = idx + 1
    Do While i <= Len(s) And mid$(s, i, 1) = " "
        i = i + 1
    Loop
    If i + 1 <= Len(s) Then
        NextNonSpaceTwo = mid$(s, i, 2)
    ElseIf i <= Len(s) Then
        NextNonSpaceTwo = mid$(s, i, 1)
    Else
        NextNonSpaceTwo = ""
    End If
End Function

'================== E列：部分書式（太字・赤） ==================
' E_KEYWORDS_CSV に含まれる各語の“該当部分だけ”を太字・赤にする
Private Sub ApplyBoldRedKeywords(ByVal tgt As Range, ByVal csv As String)
    Dim s As String: s = CStr(tgt.Value)
    Dim arr() As String, i As Long, k As String
    Dim pos As Long, startPos As Long

    ' まずセル全体を通常書式に戻す（他の装飾を壊したくない場合はこの2行を外してください）
    With tgt.Characters(1, Len(s)).Font
'        .Bold = False
'        .ColorIndex = xlColorIndexAutomatic
    End With

    If Len(Trim$(csv)) = 0 Or Len(s) = 0 Then Exit Sub
    arr = Split(csv, ",")

    For i = LBound(arr) To UBound(arr)
        k = Trim$(arr(i))
        If Len(k) = 0 Then GoTo NextK

        ' すべての出現箇所に適用（大文字小文字区別なし）
        pos = 1
        Do
            startPos = InStr(pos, s, k, vbTextCompare)
            If startPos = 0 Then Exit Do
            With tgt.Characters(startPos, Len(k)).Font
                .Bold = True
                .Color = vbRed
            End With
            pos = startPos + Len(k)
        Loop
NextK:
    Next i
End Sub

