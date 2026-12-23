Attribute VB_Name = "AutoInport"
'V_2.1.2 1.9～2.1.1間で発生していたバグの修正。
Option Explicit

Private gProgTotal As Long
Private gProgStart As Single
Private gAliasDict As Object

'=========================
' 初期セットアップ（設定シート作成）
'=========================
Public Sub Setup_製造票_出荷予定表()
    Dim wb As Workbook: Set wb = ThisWorkbook
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = wb.Worksheets("設定")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(after:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = "設定"
    End If

    With ws
        .Cells.Clear
        .Range("A1").Value = "項目": .Range("B1").Value = "値"

        .Range("A2").Value = "CSVファイルパス（4列目にブックパス）"
        .Range("A3").Value = "CSV見出しあり(TRUE/FALSE)"
        .Range("A4").Value = "CSV文字コード（utf-8/shift_jis/auto）"

        .Range("A6").Value = "出力先ブックパス（空欄=このブック）"
        .Range("A7").Value = "出力先シート名（支承 出荷予定表）"
        .Range("A8").Value = "出力開始行（予定表の最初の行。例=5）"

        .Range("A10").Value = "入力元シート名（空欄=先頭シート）"
        .Range("A11").Value = "社名範囲（例 C3:I4）"
        .Range("A12").Value = "納期（例 K4）"
        .Range("A13").Value = "AM/PM（例 L4）"
        .Range("A14").Value = "数量範囲（例 K6:K19）"
        .Range("A15").Value = "K3（例 入荷日。mmddで使用）"
        .Range("A16").Value = "L1:N1（製造番号。下3桁で使用）"
        .Range("A17").Value = "重量（例 M20）"

        .Range("B2").Value = ""
        .Range("B3").Value = True
        .Range("B4").Value = "utf-8"   ' ★BOMなしUTF-8対策：まずは utf-8 推奨

        .Range("B6").Value = ""
        .Range("B7").Value = "支承 出荷予定表"
        .Range("B8").Value = 5

        .Range("B10").Value = ""
        .Range("B11").Value = "C3:I4"
        .Range("B12").Value = "K4"
        .Range("B13").Value = "L4"
        .Range("B14").Value = "K6:K19"
        .Range("B15").Value = "K3"
        .Range("B16").Value = "L1:N1"
        .Range("B17").Value = "M20"

        .Columns("A:B").AutoFit
    End With

    MsgBox "設定シートを作成しました。値を入れて Run_製造票_出荷予定表 を実行してください。", vbInformation
End Sub

'=========================
' 実行：CSV(4列目パス) → 製造票 → 出荷予定表へ1行追記
'=========================
Public Sub Run_製造票_出荷予定表()

    '==== 安全に復帰するための退避 ====
    Dim prevCalc As XlCalculation
    Dim prevScreenUpdating As Boolean
    Dim prevEnableEvents As Boolean
    Dim prevDisplayAlerts As Boolean

    prevCalc = Application.Calculation
    prevScreenUpdating = Application.ScreenUpdating
    prevEnableEvents = Application.EnableEvents
    prevDisplayAlerts = Application.DisplayAlerts

    On Error GoTo EH
    
    ClearA_IfNotRed_CurrentSheet
    
    '==== 1) 略称辞書 ====
    Set gAliasDict = IR_LoadCompanyAliasMap("社名略称")

    '==== 2) 設定読み込み ====
    Dim wsCfg As Worksheet: Set wsCfg = ThisWorkbook.Worksheets("設定")

    Dim csvPath As String: csvPath = CleanPath(CStr(wsCfg.Range("B2").Value2))
    If Len(csvPath) = 0 Then
        MsgBox "設定!B2 にCSVパスを入れてください。", vbExclamation
        Exit Sub
    End If
    If Not FileExistsSmart(csvPath) Then
        MsgBox "CSVが見つかりません（またはパスが不正）: " & vbCrLf & csvPath, vbExclamation
        Exit Sub
    End If

    Dim hasHeader As Boolean
    hasHeader = CBool(IIf(wsCfg.Range("B3").Value = "", True, wsCfg.Range("B3").Value))

    Dim outBookPath As String: outBookPath = CleanPath(CStr(wsCfg.Range("B6").Value2))
    Dim outSheetName As String: outSheetName = Trim$(CStr(wsCfg.Range("B7").Value2))
    If Len(outSheetName) = 0 Then outSheetName = "支承 出荷予定表"

    Dim outStartRow As Long
    outStartRow = CLng(IIf(wsCfg.Range("B8").Value = "", 5, wsCfg.Range("B8").Value))

    Dim srcSheetName As String: srcSheetName = Trim$(CStr(wsCfg.Range("B10").Value2))
    Dim addrCompany As String: addrCompany = Trim$(CStr(wsCfg.Range("B11").Value2))
    Dim addrAMPM As String: addrAMPM = Trim$(CStr(wsCfg.Range("B13").Value2))
    Dim addrQty As String: addrQty = Trim$(CStr(wsCfg.Range("B14").Value2))
    Dim addrWeight As String: addrWeight = Trim$(CStr(wsCfg.Range("B17").Value2))

    If addrCompany = "" Then addrCompany = "C3:I4"
    If addrAMPM = "" Then addrAMPM = "L4"
    If addrQty = "" Then addrQty = "K6:K19"
    If addrWeight = "" Then addrWeight = "M20"

    '==== 3) CSV 4列目からパス一覧 ====
    Dim paths As Variant
    paths = LoadPathsFromCsv_Col4_ByExcel(csvPath, hasHeader)

    Dim total As Long
    total = ArrayCount(paths)
    If total <= 0 Then
        MsgBox "取込対象がありませんでした。CSVの4列目(D列)にパスが入っているか確認してください。", vbExclamation
        Exit Sub
    End If

    '==== 4) 出力先ブック・シート ====
    Dim wbOut As Workbook: Set wbOut = GetOrOpenOutputWorkbook(outBookPath)

    Dim wsOut As Worksheet
    On Error Resume Next
    Set wsOut = wbOut.Worksheets(outSheetName)
    On Error GoTo EH

    If wsOut Is Nothing Then
        Set wsOut = wbOut.Worksheets(1)
        If wsOut.Visible <> xlSheetVisible Then Set wsOut = GetFirstVisibleSheet(wbOut)
    End If

    '==== 5) 進捗（フェーズ：読込）====
    Progress_PhaseBegin total, "読込", "CSV読込完了: " & total & "件 / 出力先: " & wbOut.Name & "!" & wsOut.Name

    '==== 6) 高速化 ====
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    '==== 7) 取込レコード格納 ====
    Dim recs As Collection: Set recs = New Collection

    Dim logRow As Long
    logRow = LastUsedRowValues_NoTemplate(wsOut, "A", "H")
    If logRow < outStartRow Then logRow = outStartRow - 1
    logRow = logRow + 1

    '==== 8) メインループ（読込）====
    Dim lb As Long, ub As Long
    lb = LBound(paths): ub = UBound(paths)

    Dim i As Long
    Dim done As Long: done = 0

    For i = lb To ub

        done = done + 1

        Dim fpath As String
        fpath = PathFromVariant(paths(i))

        If Progress_CancelRequested() Then
            Err.Raise vbObjectError + 513, , "ユーザーによりキャンセルされました"
        End If

        If Len(fpath) = 0 Then
            Progress_PhaseSet done, total, "空パスをスキップ"
            GoTo CONT
        End If

        Progress_PhaseSet done, total, "読込中: " & ShortPath(fpath)

        If Not FileExistsSmart(fpath) Then
            wsOut.Cells(logRow, "A").Value = fpath
            wsOut.Cells(logRow, "E").Value = "NOT_FOUND"
            logRow = logRow + 1
            Progress_PhaseSet done, total, "NOT_FOUND: " & ShortPath(fpath)
            GoTo CONT
        End If

        Dim wbSrc As Workbook, wsSrc As Worksheet
        On Error GoTo SRC_ERR

        Progress_PhaseSet done, total, "開いています: " & ShortPath(fpath)
        Set wbSrc = Workbooks.Open(Filename:=fpath, ReadOnly:=True, UpdateLinks:=0, AddToMru:=False)

        If Len(srcSheetName) > 0 Then
            Set wsSrc = wbSrc.Worksheets(srcSheetName)
        Else
            Set wsSrc = FindSeizoSheet(wbSrc)
        End If

        Progress_PhaseSet done, total, "抽出中: " & ShortPath(fpath)

        ' 抽出
        Dim vDue As Variant, vAMPM As String, vCompany As String, vQty As String, vCode As String, vWeight As Variant
        Dim inDate As Variant, manuRaw As String, manuNo As String

        vDue = GetDateRightOfLabel(wsSrc, Array("納期", "納*期", "納　期"))
        If Not IsDate(vDue) Then
            wsOut.Cells(logRow, "A").Value = fpath
            wsOut.Cells(logRow, "E").Value = "ERROR: 納期が取得できません"
            logRow = logRow + 1

            wbSrc.Close SaveChanges:=False
            Set wbSrc = Nothing

            Progress_PhaseSet done, total, "ERROR: 納期取得不可"
            GoTo CONT
        End If

        vAMPM = CStr(wsSrc.Range(addrAMPM).text)
        vCompany = GetCompanyFromRangeOrShape(wsSrc, addrCompany)
        vQty = BuildPlusJoinLimited(wsSrc.Range(addrQty), 7)

        Dim rgKg As Range
        Set rgKg = wsSrc.Range(addrWeight)
        vWeight = KgCellToTon_1dp(rgKg)

        manuRaw = GetTextRightOfLabel(wsSrc, Array("製造番号", "製*造*番*号"), 8)
        manuNo = GetDigits(manuRaw)

        inDate = GetDateRightOfLabel(wsSrc, Array("入荷日", "入*荷*日"))
        Dim mmddS As String
        mmddS = NormalizeMMDD_Slash(inDate)

        If Len(mmddS) > 0 Then
            vCode = Right$(manuNo, 3) & "（" & mmddS & "入荷）"
        Else
            vCode = Right$(manuNo, 3)
        End If

        '--- タグ（A/B 等）で数量を分割して出力行を分ける（括弧ラベル：Module2 の BRACE_TAG） ---
        Dim rowTag As Object
        Set rowTag = AI_BuildRowTagMap(wsSrc, wsSrc.Range(addrQty))

        If Not rowTag Is Nothing And rowTag.Count > 0 Then
            Dim usedTag As Object: Set usedTag = CreateObject("Scripting.Dictionary")
            usedTag.CompareMode = 1 'TextCompare

            Dim rRR As Long
            For rRR = wsSrc.Range(addrQty).row To wsSrc.Range(addrQty).row + wsSrc.Range(addrQty).rows.Count - 1
                Dim tg As String: tg = ""
                If rowTag.Exists(CStr(rRR)) Then tg = CStr(rowTag(CStr(rRR)))
                usedTag(tg) = True ' tg=""（未タグ）も含める
            Next rRR

            Dim k As Variant
            For Each k In usedTag.keys
                Dim q2 As String
                q2 = BuildPlusJoinLimited_FilterByTag(wsSrc.Range(addrQty), 7, rowTag, CStr(k))
                If Len(Trim$(q2)) > 0 Then
                    recs.Add Array(fpath, CDate(vDue), CStr(vAMPM), CStr(vCompany), CStr(q2), CStr(vCode), vWeight, CStr(k))
                End If
            Next k
        Else
            recs.Add Array(fpath, CDate(vDue), CStr(vAMPM), CStr(vCompany), CStr(vQty), CStr(vCode), vWeight, "")
        End If


        wbSrc.Close SaveChanges:=False
        Set wbSrc = Nothing

        Progress_PhaseSet done, total, "OK: " & ShortPath(fpath)
        GoTo CONT

SRC_ERR:
        On Error Resume Next
        If Not wbSrc Is Nothing Then wbSrc.Close SaveChanges:=False
        On Error GoTo 0

        wsOut.Cells(logRow, "A").Value = fpath
        wsOut.Cells(logRow, "E").Value = "ERROR: " & Err.Description
        logRow = logRow + 1

        Progress_PhaseSet done, total, "ERROR: " & Err.Description

CONT:
        On Error GoTo EH
    Next i

    '==== 9) 統合・罫線（フェーズごとにリセット）====
    If wbOut.path <> "" Then On Error Resume Next: wbOut.Save: On Error GoTo 0

    If recs.Count > 0 Then

        '--- 書き込みフェーズ（0→100%にリセット）---
        Progress_PhaseBegin recs.Count, "書き込み", "書き込み中（出荷予定表へ反映）..."
        Call IntegrateRecords_KeepExisting(wsOut, outStartRow, recs, Date)
        '--- G1より前の日付ブロック削除（B列基準）---
        Call AI_DeleteDateBlocksBeforeG1(wsOut, outStartRow, "B", "G1")
        Progress_PhaseSet recs.Count, recs.Count, "書き込み完了"

        '--- 罫線フェーズ（0→100%にリセット）---
        Progress_PhaseBegin 1, "罫線", "罫線/レイアウト適用中..."
        Call ApplyBorderLayoutFromTemplate(wsOut, 5, "A", "H", 6, "G")
        '--- 念押し：罫線適用後にもう一度削除（表示/書式の再適用で戻るケース対策）---
        Call AI_DeleteDateBlocksBeforeG1(wsOut, outStartRow, "B", "G1")
        Progress_PhaseSet 1, 1, "罫線適用完了"

    End If

    '--- 最終確認：G1より前の日付ブロック削除 ---
    Call AI_DeleteDateBlocksBeforeG1(wsOut, outStartRow, "B", "G1")

    '==== 10) 終了 ====
    Progress_Close

    Application.Calculation = prevCalc
    Application.DisplayAlerts = prevDisplayAlerts
    Application.EnableEvents = prevEnableEvents
    Application.ScreenUpdating = prevScreenUpdating
    AutoSetPrint

    MsgBox "完了しました。", vbInformation
    Exit Sub

EH:
    On Error Resume Next
    Progress_Close
    Application.Calculation = prevCalc
    Application.DisplayAlerts = prevDisplayAlerts
    Application.EnableEvents = prevEnableEvents
    Application.ScreenUpdating = prevScreenUpdating
    On Error GoTo 0

    MsgBox "エラー: " & Err.Description, vbExclamation
End Sub

'=========================
' CSV（4列目）読み込み：区切り自動判定 + 見出し救済
'=========================

'--- 配列件数（安全版）
Private Function ArrayCount(ByVal v As Variant) As Long
    On Error GoTo EH
    ArrayCount = UBound(v) - LBound(v) + 1
    Exit Function
EH:
    ArrayCount = 0
End Function

'=========================
' パス・存在確認（Dir不使用＋文字化け復元）
'=========================
Private Function PathFromVariant(ByVal v As Variant) As String
    On Error GoTo EH
    If IsError(v) Then
        PathFromVariant = ""
    Else
        PathFromVariant = CleanPath(CStr(v))
    End If
    Exit Function
EH:
    PathFromVariant = ""
End Function

Private Function CleanPath(ByVal s As String) As String
    s = CStr(s)
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "")
    s = Replace(s, vbTab, "")
    s = Trim$(s)

    If Left$(s, 1) = "=" Then s = mid$(s, 2)
    s = Trim$(s)

    s = Replace(s, """", "")
    s = Replace(s, ChrW(&H201C), "") ' “
    s = Replace(s, ChrW(&H201D), "") ' ”
    s = Replace(s, ChrW(&H2018), "") ' ‘
    s = Replace(s, ChrW(&H2019), "") ' ’
    s = Replace(s, "‘", "")
    s = Replace(s, "’", "")

    Dim low As String: low = LCase$(s)
    If Left$(low, 8) = "file:///" Then
        s = Replace(mid$(s, 9), "/", "\")
    ElseIf Left$(low, 7) = "file://" Then
        s = "\\" & Replace(mid$(s, 8), "/", "\")
    End If

    s = Replace(s, "/", "\")
    CleanPath = Trim$(s)
End Function

Private Function FileExistsSafe(ByVal path As String) As Boolean
    On Error GoTo EH
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FileExistsSafe = fso.FileExists(path)
    Exit Function
EH:
    FileExistsSafe = False
End Function

Private Function FileExistsSmart(ByVal path As String) As Boolean
    path = CleanPath(path)
    If FileExistsSafe(path) Then
        FileExistsSmart = True
        Exit Function
    End If

    ' UTF-8をShift-JISとして読んだ文字化け復元を試す
    Dim fixed As String
    fixed = FixMojibake_SjisToUtf8(path)
    fixed = CleanPath(fixed)

    FileExistsSmart = (Len(fixed) > 0 And FileExistsSafe(fixed))
End Function

Private Function FixMojibake_SjisToUtf8(ByVal s As String) As String
    On Error GoTo EH
    Dim stm As Object, bytes() As Byte

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.charset = "Shift_JIS"
    stm.Open
    stm.WriteText s
    stm.Position = 0
    stm.Type = 1
    bytes = stm.Read
    stm.Close

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.Write bytes
    stm.Position = 0
    stm.Type = 2
    stm.charset = "UTF-8"
    FixMojibake_SjisToUtf8 = stm.ReadText(-1)
    stm.Close
    Exit Function
EH:
    FixMojibake_SjisToUtf8 = s
End Function

'=========================
' 出力先ブック/シート・追記行
'=========================
Private Function GetOrOpenOutputWorkbook(ByVal outBookPath As String) As Workbook
    If Len(outBookPath) = 0 Then
        Set GetOrOpenOutputWorkbook = ThisWorkbook
        Exit Function
    End If

    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If StrComp(wb.fullName, outBookPath, vbTextCompare) = 0 Then
            Set GetOrOpenOutputWorkbook = wb
            Exit Function
        End If
    Next wb

    If Not FileExistsSafe(outBookPath) Then
        MsgBox "出力先ブックが見つからないため、このブックに出力します:" & vbCrLf & outBookPath, vbExclamation
        Set GetOrOpenOutputWorkbook = ThisWorkbook
        Exit Function
    End If

    Set GetOrOpenOutputWorkbook = Workbooks.Open(Filename:=outBookPath, ReadOnly:=False, UpdateLinks:=0, AddToMru:=False)
End Function

'================================================
' Excelで開いて、D列（4列目 Path）をそのまま取得する
'================================================
Private Function LoadPathsFromCsv_Col4_ByExcel(ByVal csvPath As String, ByVal hasHeader As Boolean) As Variant
    Dim wb As Workbook, ws As Worksheet
    Dim openedHere As Boolean: openedHere = False

    ' 既に開いているか確認（開いている場合は閉じない）
    Set wb = GetWorkbookIfOpen(csvPath)
    If wb Is Nothing Then
        openedHere = True
        Set wb = Workbooks.Open(Filename:=csvPath, ReadOnly:=True, Local:=True)
    End If

    Set ws = wb.Worksheets(1)

    Dim startRow As Long: startRow = IIf(hasHeader, 2, 1)

    Dim lastRow As Long
    lastRow = ws.Cells(ws.rows.Count, "D").End(xlUp).row

    If lastRow < startRow Then
        If openedHere Then wb.Close SaveChanges:=False
        LoadPathsFromCsv_Col4_ByExcel = Array()
        Exit Function
    End If

    Dim arr2d As Variant
    arr2d = ws.Range("D" & startRow & ":D" & lastRow).Value2

    If openedHere Then wb.Close SaveChanges:=False
    
    ' 2D→1Dへ（1セル時はValue2が配列にならないので分岐）
    Dim OUT() As Variant
    Dim n As Long, i As Long
    
    If IsArray(arr2d) Then
        n = UBound(arr2d, 1)
        ReDim OUT(1 To n)
        For i = 1 To n
            OUT(i) = NormalizePathForWindows(CStr(arr2d(i, 1)))
        Next i
    Else
        Dim one As String: one = NormalizePathForWindows(CStr(arr2d))
        If Len(Trim$(one)) = 0 Then
            LoadPathsFromCsv_Col4_ByExcel = Array()
            Exit Function
        End If
        ReDim OUT(1 To 1)
        OUT(1) = one
    End If
    
    LoadPathsFromCsv_Col4_ByExcel = OUT
End Function

Private Function GetWorkbookIfOpen(ByVal fullPath As String) As Workbook
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        On Error Resume Next
        If StrComp(wb.fullName, fullPath, vbTextCompare) = 0 Then
            Set GetWorkbookIfOpen = wb
            Exit Function
        End If
        On Error GoTo 0
    Next wb
    Set GetWorkbookIfOpen = Nothing
End Function

' \ や ＼ を \ に寄せて存在確認できるようにする
Private Function NormalizePathForWindows(ByVal s As String) As String
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "")
    s = Replace(s, vbTab, "")
    s = Trim$(s)

    ' 文字としての \ (U+00A5) / 全角＼(U+FF3C) を \ に統一
    s = Replace(s, ChrW(&HA5), "\")
    s = Replace(s, ChrW(&HFF3C), "\")

    ' 念のためスラッシュも統一
    s = Replace(s, "/", "\")

    NormalizePathForWindows = s
    
    If Left$(s, 2) = "\\" Then s = "\\" & mid$(s, 3)
End Function

'--- ラベル候補（ワイルドカード含む）を順にFindする
Private Function FindAny(ByVal ws As Worksheet, ByVal patterns As Variant) As Range
    Dim p As Variant, f As Range
    For Each p In patterns
        On Error Resume Next
        Set f = ws.Cells.Find(What:=CStr(p), LookIn:=xlValues, LookAt:=xlPart, _
                              SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False)
        On Error GoTo 0
        If Not f Is Nothing Then
            Set FindAny = f
            Exit Function
        End If
    Next p
    Set FindAny = Nothing
End Function

Private Function tl(ByVal r As Range) As Range
    If r Is Nothing Then Exit Function
    If r.MergeCells Then
        Set tl = r.MergeArea.Cells(1, 1)
    Else
        Set tl = r
    End If
End Function

'--- ラベルの右側から最初の非空セルの文字列を返す（結合対応）
Private Function GetTextRightOfLabel(ByVal ws As Worksheet, ByVal patterns As Variant, ByVal maxRight As Long) As String
    Dim f As Range: Set f = FindAny(ws, patterns)
    If f Is Nothing Then Exit Function
    Set f = tl(f)

    Dim j As Long
    For j = 1 To maxRight
        Dim r As Range: Set r = tl(f.Offset(0, j))
        Dim s As String: s = Trim$(CStr(r.Value2))
        If Len(s) > 0 Then
            GetTextRightOfLabel = s
            Exit Function
        End If
    Next j
End Function

'--- ラベルの右側から日付を探す（数値シリアル/文字も救済）
Private Function GetDateRightOfLabel(ByVal ws As Worksheet, ByVal patterns As Variant) As Variant
    Dim f As Range: Set f = FindAny(ws, patterns)
    If f Is Nothing Then
        GetDateRightOfLabel = ""
        Exit Function
    End If
    Set f = tl(f)

    Dim j As Long
    For j = 1 To 6
        Dim r As Range: Set r = tl(f.Offset(0, j))
        Dim v As Variant: v = r.Value2
        Dim d As Variant: d = CoerceToDate(v)
        If IsDate(d) Then
            GetDateRightOfLabel = CDate(d)
            Exit Function
        End If
    Next j

    GetDateRightOfLabel = ""
End Function

Private Function GetDigits(ByVal s As String) As String
    Dim i As Long, ch As String, OUT As String
    For i = 1 To Len(s)
        ch = mid$(s, i, 1)
        If ch Like "#" Then OUT = OUT & ch
    Next i
    GetDigits = OUT
End Function

'--- Dateへ強制変換（Excelシリアル/文字列対応）
Private Function CoerceToDate(ByVal v As Variant) As Variant
    On Error GoTo EH

    If IsDate(v) Then
        CoerceToDate = CDate(v)
        Exit Function
    End If

    If IsNumeric(v) Then
        ' Excelの日付シリアル(だいたい 20000～80000)
        Dim d As Date
        d = DateSerial(1899, 12, 30) + CDbl(v)
        CoerceToDate = d
        Exit Function
    End If

    Dim s As String: s = Trim$(CStr(v))
    If s = "" Then GoTo EH
    s = Replace(s, "-", "/")
    If InStr(s, "/") > 0 Then
        CoerceToDate = CDate(s)
        Exit Function
    End If

EH:
    CoerceToDate = ""
End Function

' 製造票っぽいシートを探す（ConfigHiddenなどを除外、非表示も除外）
Private Function FindSeizoSheet(ByVal wb As Workbook) As Worksheet
    Dim keys As Variant
    keys = Array("製造票", "製 造 票", "受注先", "入荷日", "発行日", "納期", "製造番号", "品名")

    Dim best As Worksheet
    Dim bestScore As Long: bestScore = -1

    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        ' 非表示シートは除外（ConfigHidden対策）
        If ws.Visible <> xlSheetVisible Then GoTo CONT

        ' 名前で除外（保険）
        Dim nm As String: nm = LCase$(ws.Name)
        If InStr(nm, "config") > 0 Or InStr(nm, "hidden") > 0 Or InStr(nm, "setting") > 0 Then GoTo CONT

        Dim score As Long: score = 0
        Dim k As Variant
        For Each k In keys
            If SheetHasText(ws, CStr(k)) Then score = score + 1
        Next k

        If score > bestScore Then
            bestScore = score
            Set best = ws
        End If

CONT:
    Next ws

    If Not best Is Nothing Then
        Set FindSeizoSheet = best
    Else
        ' 最後の保険：可視の先頭
        For Each ws In wb.Worksheets
            If ws.Visible = xlSheetVisible Then
                Set FindSeizoSheet = ws
                Exit Function
            End If
        Next ws
        ' それでも無ければ先頭
        Set FindSeizoSheet = wb.Worksheets(1)
    End If
End Function

Private Function SheetHasText(ByVal ws As Worksheet, ByVal needle As String) As Boolean
    Dim f As Range
    On Error Resume Next
    Set f = ws.Cells.Find(What:=needle, LookIn:=xlValues, LookAt:=xlPart, _
                          SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False)
    On Error GoTo 0
    SheetHasText = Not (f Is Nothing)
End Function

'================================================
' 社名：C3:I4の範囲内セル（結合含む）→ダメなら範囲上の図形テキスト
'================================================
Private Function GetCompanyFromRangeOrShape(ByVal ws As Worksheet, ByVal addr As String) As String
    Dim rng As Range
    On Error Resume Next
    Set rng = ws.Range(addr)
    On Error GoTo 0
    If rng Is Nothing Then Exit Function

    ' 1) 範囲内のセル（結合セルは結合左上）を全部走査して一番それっぽい文字を拾う
    Dim s As String
    s = BestCompanyTextInCellRange(rng)
    If Len(s) > 0 Then
        GetCompanyFromRangeOrShape = s
        Exit Function
    End If

    ' 2) 範囲に重なる「テキスト付き図形」から拾う（社名がテキストボックスの場合）
    s = BestTextInShapesIntersectingRange(ws, rng)
    s = CleanCompanyText2(s)
    GetCompanyFromRangeOrShape = s
End Function

Private Function BestCompanyTextInCellRange(ByVal rng As Range) As String
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    Dim best As String: best = ""

    Dim c As Range
    For Each c In rng.Cells
        Dim tl As Range
        If c.MergeCells Then
            Set tl = c.MergeArea.Cells(1, 1)
        Else
            Set tl = c
        End If

        Dim key As String: key = tl.Address(False, False)
        If Not dict.Exists(key) Then
            dict.Add key, True

            Dim s As String: s = Trim$(CStr(tl.Value2))
            s = CleanCompanyText2(s)
            If Len(s) > Len(best) Then best = s
        End If
    Next c

    BestCompanyTextInCellRange = best
End Function

' 「会社名」などのプレースホルダ/数字だけを除外
Private Function CleanCompanyText2(ByVal s As String) As String
    s = Trim$(s)
    If Len(s) = 0 Then Exit Function

    Dim n As String: n = NormalizeNoSpace2(s)
    If n = "会社名" Or n = "社名" Or n = "受注先" Or n = "発注者" Or n = "得意先" Then Exit Function

    ' 数字だけは除外（製造番号を誤検出しやすい）
    If s Like String(Len(s), "#") Then Exit Function

    CleanCompanyText2 = s
End Function

Private Function NormalizeNoSpace2(ByVal s As String) As String
    s = Replace(s, " ", "")
    s = Replace(s, ChrW(&H3000), "") ' 全角スペース
    NormalizeNoSpace2 = s
End Function

'================================================
' 図形（テキストボックス等）が範囲に重なっている場合、その文字を拾う
'================================================
Private Function BestTextInShapesIntersectingRange(ByVal ws As Worksheet, ByVal rng As Range) As String
    Dim best As String: best = ""

    Dim shp As Shape
    For Each shp In ws.Shapes
        On Error Resume Next

        ' テキストを持つものだけ対象
        Dim hasText As Boolean
        hasText = False
        If shp.TextFrame2.hasText Then hasText = (shp.TextFrame2.TextRange.Length > 0)
        If Not hasText Then
            If shp.TextFrame.hasText Then hasText = (shp.TextFrame.Characters.Count > 0)
        End If
        If Not hasText Then GoTo CONT

        ' 図形がレンジに重なるか判定（TopLeftCell / BottomRightCell）
        Dim tl As Range, br As Range
        Set tl = shp.TopLeftCell
        Set br = shp.BottomRightCell
        If tl Is Nothing Or br Is Nothing Then GoTo CONT

        If Not RangesIntersect2(ws.Range(tl, br), rng) Then GoTo CONT

        Dim t As String
        t = ""
        If shp.TextFrame2.hasText Then t = shp.TextFrame2.TextRange.text
        If Len(t) = 0 And shp.TextFrame.hasText Then t = shp.TextFrame.Characters.text

        t = CleanCompanyText2(t)
        If Len(t) > Len(best) Then best = t

CONT:
        On Error GoTo 0
    Next shp

    BestTextInShapesIntersectingRange = best
End Function

Private Function RangesIntersect2(ByVal a As Range, ByVal b As Range) As Boolean
    Dim r1 As Long, c1 As Long, r2 As Long, c2 As Long
    Dim rr1 As Long, cc1 As Long, rr2 As Long, cc2 As Long

    r1 = a.row: c1 = a.Column
    r2 = a.row + a.rows.Count - 1
    c2 = a.Column + a.Columns.Count - 1

    rr1 = b.row: cc1 = b.Column
    rr2 = b.row + b.rows.Count - 1
    cc2 = b.Column + b.Columns.Count - 1

    RangesIntersect2 = Not (r2 < rr1 Or rr2 < r1 Or c2 < cc1 Or cc2 < c1)
End Function

'================================================
' 数量：K6:K19を上から走査し、最大7要素を「+」連結
'================================================
Private Function BuildPlusJoinLimited(ByVal rng As Range, ByVal maxItems As Long) As String
    ' 互換用ラッパー（運用側の呼び出しはそのままでOK）
    BuildPlusJoinLimited = BuildPlusJoinLimited_WithMarks(rng, maxItems)
End Function

Private Function BuildPlusJoinLimited_WithMarks(ByVal rng As Range, ByVal maxItems As Long) As String
    ' 仕様:
    ' ・数量を「+」で連結（最大 maxItems 個）
    ' ・同じ行の G:J（結合セル想定）に特定キーワードが含まれる場合、数量の前にプレフィックス付与
    ' ・同一プレフィックスが連続した場合は プレフィックス(数量+数量) で括弧まとめ
    ' ・出力は「プレフィックス無し」→「プレフィックス有り」の順に整頓して連結

    Dim ws As Worksheet: Set ws = rng.Worksheet

    ' キーワード → プレフィックス（設定シート D:E）
    Dim kws() As String, prefs() As String
    LoadPrefixRules kws, prefs

    Dim normal() As String, marked() As String
    ReDim normal(1 To 1)
    ReDim marked(1 To 1)
    Dim nNorm As Long: nNorm = 0
    Dim nMark As Long: nMark = 0

    Dim validCnt As Long: validCnt = 0

    Dim curPref As String: curPref = ""
    Dim runQty() As String
    ReDim runQty(1 To 1)
    Dim runN As Long: runN = 0

    Dim c As Range
    For Each c In rng.Cells
        Dim sQty As String
        sQty = Trim$(CStr(c.Value2))
        If sQty <> "" Then
            ' 「計」等が数量欄に入るケースを避けたい場合はここで判定を追加してください
            validCnt = validCnt + 1

            Dim desc As String
            desc = Trim$(CStr(ws.Cells(c.row, "G").Value2))   ' 結合セルの先頭（G）を参照

            Dim p As String
            p = FindPrefix(desc, kws, prefs)

            If p = "" Then
                nNorm = nNorm + 1
                ReDim Preserve normal(1 To nNorm)
                normal(nNorm) = sQty
            Else
                ' プレフィックス有りは連続分をまとめる
                If curPref = "" Then
                    curPref = p
                    runN = 1
                    ReDim runQty(1 To 1)
                    runQty(1) = sQty
                ElseIf p = curPref Then
                    runN = runN + 1
                    ReDim Preserve runQty(1 To runN)
                    runQty(runN) = sQty
                Else
                    ' 直前の連続ランを確定
                    nMark = nMark + 1
                    ReDim Preserve marked(1 To nMark)
                    marked(nMark) = FormatPrefRun(curPref, runQty, runN)

                    ' 新しいラン開始
                    curPref = p
                    runN = 1
                    ReDim runQty(1 To 1)
                    runQty(1) = sQty
                End If
            End If

            If validCnt >= maxItems Then Exit For
        End If
    Next c

    ' 最後のランを確定
    If curPref <> "" And runN > 0 Then
        nMark = nMark + 1
        ReDim Preserve marked(1 To nMark)
        marked(nMark) = FormatPrefRun(curPref, runQty, runN)
    End If

    Dim OUT As String
    OUT = ""
    If nNorm > 0 Then OUT = Join(normal, "+")
    If nMark > 0 Then
        If OUT <> "" Then
            OUT = OUT & "+" & Join(marked, "+")
        Else
            OUT = Join(marked, "+")
        End If
    End If

    BuildPlusJoinLimited_WithMarks = OUT
End Function

Private Sub LoadPrefixRules(ByRef kws() As String, ByRef prefs() As String)
    ' 設定シート D列=キーワード / E列=プレフィックス
    ' 無い場合は空。最低限の既定例として「シボウ→S」を入れる。
    Dim wb As Workbook: Set wb = ThisWorkbook
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = wb.Worksheets("設定")
    On Error GoTo 0

    Dim n As Long: n = 0

    If Not ws Is Nothing Then
        Dim r As Long
        r = 2
        Do While Trim$(CStr(ws.Cells(r, "D").Value2)) <> "" Or Trim$(CStr(ws.Cells(r, "E").Value2)) <> ""
            Dim k As String: k = Trim$(CStr(ws.Cells(r, "D").Value2))
            Dim p As String: p = Trim$(CStr(ws.Cells(r, "E").Value2))
            If k <> "" And p <> "" Then
                n = n + 1
                ReDim Preserve kws(1 To n)
                ReDim Preserve prefs(1 To n)
                kws(n) = k
                prefs(n) = p
            End If
            r = r + 1
        Loop
    End If

    If n = 0 Then
        ReDim kws(1 To 1)
        ReDim prefs(1 To 1)
        kws(1) = "シボウ"
        prefs(1) = "S"
    End If
End Sub

Private Function FindPrefix(ByVal desc As String, ByRef kws() As String, ByRef prefs() As String) As String
    Dim i As Long
    For i = LBound(kws) To UBound(kws)
        If kws(i) <> "" Then
            If InStr(1, desc, kws(i), vbTextCompare) > 0 Then
                FindPrefix = prefs(i)
                Exit Function
            End If
        End If
    Next i
    FindPrefix = ""
End Function

Private Function FormatPrefRun(ByVal pref As String, ByRef runQty() As String, ByVal runN As Long) As String
    If runN <= 1 Then
        FormatPrefRun = pref & runQty(1)
    Else
        FormatPrefRun = pref & "(" & Join(runQty, "+") & ")"
    End If
End Function

' 入荷日を "mm/dd" にして返す（例: 1223 -> 12/23）
Private Function NormalizeMMDD_Slash(ByVal v As Variant) As String
    ' まず Date として解釈できるなら、mm/dd を返す
    Dim d As Variant
    d = CoerceToDate(v)
    If IsDate(d) Then
        NormalizeMMDD_Slash = Format$(CDate(d), "m") & "/" & Format$(CDate(d), "d")
        Exit Function
    End If

    ' 次に「数字だけ」から mm/dd を作る
    Dim dig As String
    dig = GetDigits(Trim$(CStr(v)))

    If Len(dig) >= 4 Then
        dig = Right$(dig, 4) ' 1223 を想定
        NormalizeMMDD_Slash = Left$(dig, 2) & "/" & Right$(dig, 2)
    Else
        NormalizeMMDD_Slash = ""
    End If
End Function

' kg → t に変換し、小数1桁で四捨五入
' ※四捨五入結果が 0.0 になる（かつ元kg>0）場合は 0.1 にする
' ※ "12.290" を 12,290kg（ドット千区切り）として扱える
'========================================================
' 重量セル（通貨書式・=SUMでもOK）から kg を正しく読み、
' tへ変換して小数1桁（四捨五入）。0.0なら0.1（ただし元が0は0.0）
'========================================================
Public Function KgCellToTon_1dp(ByVal rg As Range) As Variant
    On Error GoTo EH

    Dim v As Variant: v = rg.Value2      ' 実値（数値）を優先
    Dim t As String:  t = Trim$(rg.text) ' 見た目（12.290 等）

    Dim kg As Double
    kg = GetKgSmart(v, t)

    Dim ton As Double
    ton = kg / 1000#

    Dim r As Double
    r = WorksheetFunction.Round(ton, 1)

    If kg > 0 And r = 0 Then r = 0.1
    KgCellToTon_1dp = r
    Exit Function

EH:
    KgCellToTon_1dp = ""
End Function

' v(Value2) と t(Text) から kg を決める
Private Function GetKgSmart(ByVal v As Variant, ByVal t As String) As Double
    ' まず Value2 が数値ならそれを基本にする
    If IsNumeric(v) Then
        Dim base As Double
        base = CDbl(v)

        ' ただし「見た目が 12.290（千区切りドット）」の時に base が 12.29 になってしまうケースを救う
        If LooksLikeThousandGroupText(t) Then
            GetKgSmart = ParseFlexibleNumber(t)  ' 12.290 → 12290
            Exit Function
        End If

        GetKgSmart = base
        Exit Function
    End If

    ' 数値で取れない場合は Text から読む
    GetKgSmart = ParseFlexibleNumber(t)
End Function

' 見た目が千区切りっぽいか（通貨記号など含んでてもOK）
Private Function LooksLikeThousandGroupText(ByVal s As String) As Boolean
    s = CleanNumberText(s)

    ' 例: 12.290 / 1.234.567 / 12,290 / 1,234,567
    If InStr(s, ".") > 0 Then
        LooksLikeThousandGroupText = LooksLikeThousandGroup(s, ".")
        Exit Function
    End If
    If InStr(s, ",") > 0 Then
        LooksLikeThousandGroupText = LooksLikeThousandGroup(s, ",")
        Exit Function
    End If
    LooksLikeThousandGroupText = False
End Function

' 数値っぽい文字列へ整形（通貨記号や空白など除去）
Private Function CleanNumberText(ByVal s As String) As String
    s = Trim$(s)
    s = Replace(s, " ", "")
    s = Replace(s, ChrW(&H3000), "")
    s = Replace(s, "\", "")
    s = Replace(s, "￥", "")
    s = Replace(s, "円", "")
    s = Replace(s, "kg", "", 1, -1, vbTextCompare)
    s = Replace(s, "ｋｇ", "", 1, -1, vbTextCompare)
    s = Replace(s, "，", ",")
    s = Replace(s, "．", ".")
    CleanNumberText = s
End Function

' "12.290" / "12,290" / "12.290,5" / "12,290.5" などを吸収して数値化
Private Function ParseFlexibleNumber(ByVal s As String) As Double
    s = CleanNumberText(s)

    Dim pDot As Long, pComma As Long
    pDot = InStrRev(s, ".")
    pComma = InStrRev(s, ",")

    If pDot > 0 And pComma > 0 Then
        ' 両方ある：最後に出る方を小数点とみなす
        If pComma > pDot Then
            ' 12.290,5 → "."は千区切り、","が小数
            s = Replace(s, ".", "")
            s = Replace(s, ",", ".")
        Else
            ' 12,290.5 → ","は千区切り、"."が小数
            s = Replace(s, ",", "")
        End If
    ElseIf pComma > 0 Then
        If LooksLikeThousandGroup(s, ",") Then
            s = Replace(s, ",", "")
        Else
            s = Replace(s, ",", ".")
        End If
    ElseIf pDot > 0 Then
        If LooksLikeThousandGroup(s, ".") Then
            s = Replace(s, ".", "")
        Else
            ' "." を小数点として扱う（そのまま）
        End If
    End If

    ParseFlexibleNumber = CDbl(s)
End Function

' 12.290 / 1.234.567 のような「3桁区切り」っぽいか判定
Private Function LooksLikeThousandGroup(ByVal s As String, ByVal sep As String) As Boolean
    Dim parts() As String
    parts = Split(s, sep)
    If UBound(parts) < 1 Then Exit Function

    Dim i As Long
    If Len(parts(UBound(parts))) <> 3 Then Exit Function

    For i = 1 To UBound(parts) - 1
        If Len(parts(i)) <> 3 Then Exit Function
    Next i

    If Len(parts(0)) < 1 Or Len(parts(0)) > 3 Then Exit Function
    LooksLikeThousandGroup = True
End Function

'--- A:Iのどれかに値がある最終行
Private Function LastUsedRowAny(ByVal ws As Worksheet, ByVal firstCol As String, ByVal lastCol As String) As Long
    Dim f As Range
    On Error Resume Next
    Set f = ws.Range(firstCol & ":" & lastCol).Find(What:="*", LookIn:=xlFormulas, LookAt:=xlPart, _
                                                    SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If f Is Nothing Then
        LastUsedRowAny = 0
    Else
        LastUsedRowAny = f.row
    End If
End Function

'=========================
' 進捗表示（ステータスバー）
'=========================
Public Sub ProgressBegin(ByVal total As Long, Optional ByVal title As String = "処理中")
    gProgTotal = IIf(total <= 0, 1, total)
    gProgStart = Timer
    Application.DisplayStatusBar = True
    Application.StatusBar = title & " 0% (0/" & gProgTotal & ")"
    DoEvents
End Sub

Public Sub ProgressUpdate(ByVal current As Long, Optional ByVal detail As String = "")
    On Error GoTo EH
    
    If gProgTotal <= 0 Then gProgTotal = 1

    Dim pct As Double
    pct = current / gProgTotal
    If pct < 0 Then pct = 0
    If pct > 1 Then pct = 1

    Dim elapsed As Double
    elapsed = Timer - gProgStart
    If elapsed < 0 Then elapsed = elapsed + 86400# ' 日跨ぎ対策

    Dim eta As Double
    If current > 0 Then
        eta = elapsed * (gProgTotal - current) / current
    Else
        eta = 0
    End If

    Dim msg As String
    msg = Format(pct, "0%") & " (" & current & "/" & gProgTotal & ")"
    msg = msg & "  経過:" & FormatTime(elapsed) & "  残り:" & FormatTime(eta)

    If Len(detail) > 0 Then msg = msg & "  " & detail

    Application.StatusBar = msg
    DoEvents

    ProgressEnd
    Exit Sub
    
EH:
        ProgressEnd
        MsgBox "エラー: " & Err.Number & vbCrLf & Err.Description, vbExclamation
    End Sub
    
Public Sub ProgressEnd()
    Application.StatusBar = False
    DoEvents
End Sub

Private Function FormatTime(ByVal sec As Double) As String
    If sec < 0 Then sec = 0
    Dim h As Long, m As Long, s As Long
    h = sec \ 3600
    m = (sec - h * 3600) \ 60
    s = sec - h * 3600 - m * 60
    If h > 0 Then
        FormatTime = h & ":" & Right$("0" & m, 2) & ":" & Right$("0" & s, 2)
    Else
        FormatTime = m & ":" & Right$("0" & s, 2)
    End If
End Function

Private Function FileNameOnly(ByVal fullPath As String) As String
    Dim p As Long
    p = InStrRev(fullPath, "\")
    If p > 0 Then
        FileNameOnly = mid$(fullPath, p + 1)
    Else
        FileNameOnly = fullPath
    End If
End Function

' 出力先ブックの「先頭の可視シート」を返す（非表示シートを避ける）
Private Function GetFirstVisibleSheet(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            Set GetFirstVisibleSheet = ws
            Exit Function
        End If
    Next ws
    ' 全部非表示などの保険
    Set GetFirstVisibleSheet = wb.Worksheets(1)
End Function

'========================================================
' 追記後の整頓（既存は削除しない）
' recs の中身：recs.Add Array(fpath, CDate(vDue), vAMPM, vCompany, vQty, vCode, vWeight)
'========================================================
Public Sub IntegrateRecords_KeepExisting( _
    ByVal ws As Worksheet, _
    ByVal dataStartRow As Long, _
    ByVal recs As Collection, _
    ByVal baseDate As Date)

    If ws Is Nothing Then Exit Sub
    If recs Is Nothing Then Exit Sub
    If recs.Count = 0 Then Exit Sub

    Dim n As Long: n = recs.Count

    '========================
    ' 1) 配列へ展開 → 並べ替え
    '========================
    Progress_PhaseSet 0, n, "書き込み準備中…（整列）"

    Dim arr() As Variant
    ReDim arr(1 To n, 1 To 10) ' 1:path 2:dueDate 3:ampm 4:company 5:qty 6:code 7:weight 8:companyKey 9:ampmRank 10:tagSuffix

    Dim i As Long
    For i = 1 To n
        Dim v As Variant
        v = recs(i)

        arr(i, 1) = CStr(v(0))
        arr(i, 2) = CDate(v(1))
        arr(i, 3) = CStr(v(2))
        arr(i, 4) = CStr(v(3))
        arr(i, 5) = CStr(v(4))
        arr(i, 6) = CStr(v(5))
        arr(i, 7) = v(6)
        arr(i, 8) = IR_CompanyKey(CStr(v(3)))
        arr(i, 9) = IR_AMPMRank(CStr(v(2)))
    
        arr(i, 10) = CStr(v(7))
    Next i

    IR_QSortRec arr, 1, n

    '========================
    ' 2) 書き込み本体（呼び出し側で PhaseBegin 済み前提）
    '========================
    Progress_PhaseSet 0, n, "書き込み中… 0/" & n
    Application.ScreenUpdating = True
    Application.EnableEvents = True

    Dim touched As Object
    Set touched = CreateObject("Scripting.Dictionary")
    touched.CompareMode = 1 ' TextCompare

    Dim pending As Long: pending = 0
    Dim lastTick As Single: lastTick = Timer

    For i = 1 To n

        Dim d As Date
        d = DateValue(CDate(arr(i, 2)))

        IR_InsertOne ws, dataStartRow, d, baseDate, _
                     CStr(arr(i, 3)), CStr(arr(i, 4)), CStr(arr(i, 5)), CStr(arr(i, 6)), arr(i, 7), CStr(arr(i, 10))

        ' 触った日付ブロック（m/d）を記録（整頓の対象）
        touched(Format$(d, "m/d")) = True

        If Progress_CancelRequested() Then
            Err.Raise vbObjectError + 513, , "ユーザーによりキャンセルされました"
        End If

        pending = pending + 1

        If pending >= 10 Or (Timer - lastTick) >= 0.2 Then
            Progress_PhaseStep "書き込み中… " & i & "/" & n, pending
            pending = 0
            lastTick = Timer
        End If
    Next i

    If pending > 0 Then
        Progress_PhaseStep "書き込み中… " & n & "/" & n, pending
        pending = 0
    End If

    Progress_PhaseSet n, n, "書き込み完了"

    '========================
    ' 3) 整頓（Marquee：ループバー）＋ 画面更新ON
    '========================
    Dim prevSU As Boolean
    prevSU = Application.ScreenUpdating

    On Error GoTo TIDY_EH

    Progress_MarqueeBegin "整頓", "整頓中..."
    'Application.ScreenUpdating = True
    DoEvents

    ' ★更新があったブロックだけ整頓
    If dataStartRow < 1 Then dataStartRow = 1
    IR_NormalizeAllBlocks ws, dataStartRow, touched

    ' ★曜日はブロック先頭のみ表示
    IR_ShowWeekdayOnlyOnBlockTop ws, dataStartRow

    ' ★計行の直後は空白1行に統一（余分な空白は削除）
    AI_FixBlankAfterTotals ws, dataStartRow

    Progress_MarqueeEnd
    Application.ScreenUpdating = prevSU
    Exit Sub

TIDY_EH:
    On Error Resume Next
    Progress_MarqueeEnd
    Application.ScreenUpdating = prevSU
    On Error GoTo 0
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub

'========================================================
' 1件を「日付ブロック」に差し込み（既存は消さない）
'========================================================

' 指定範囲で vCode（G列）が一致する行を探す
Private Function IR_FindRowByCodeInRange(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long, ByVal vCode As String) As Long
    Dim r As Long
    vCode = Trim$(vCode)
    If Len(vCode) = 0 Then Exit Function
    If r2 < r1 Then Exit Function
    For r = r1 To r2
        If Trim$(CStr(ws.Cells(r, "G").Value2)) = vCode Then
            IR_FindRowByCodeInRange = r
            Exit Function
        End If
    Next r
End Function

' vCode に加えて、E列末尾の "-タグ" も一致させて更新行を特定する
Private Function IR_FindRowByCodeAndTagInRange(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long, ByVal vCode As String, ByVal tagSuffix As String) As Long
    Dim r As Long
    vCode = Trim$(vCode)
    tagSuffix = UCase$(Trim$(tagSuffix))
    If Len(vCode) = 0 Then Exit Function
    If r2 < r1 Then Exit Function

    For r = r1 To r2
        If Trim$(CStr(ws.Cells(r, "G").Value2)) = vCode Then
            Dim eTag As String
            eTag = UCase$(Trim$(IR_GetTagSuffixFromE(ws.Cells(r, "E").Value2)))

            If eTag = tagSuffix Then
                IR_FindRowByCodeAndTagInRange = r
                Exit Function
            End If
        End If
    Next r
End Function

Private Function IR_EndsWithTagSuffix(ByVal eText As String, ByVal tagSuffix As String) As Boolean
    eText = Trim$(eText)
    tagSuffix = Trim$(tagSuffix)
    If Len(tagSuffix) = 0 Then Exit Function
    IR_EndsWithTagSuffix = (Right$(eText, Len(tagSuffix) + 1) = "-" & tagSuffix)
End Function

Private Function IR_GetTagSuffixFromE(ByVal eText As String) As String
    ' E列末尾の "-A" "-B" のようなサフィックスを抽出（無ければ空）
    Dim s As String: s = Trim$(CStr(eText))
    If Len(s) < 2 Then Exit Function
    If mid$(s, Len(s) - 1, 1) <> "-" Then Exit Function
    Dim t As String: t = UCase$(Right$(s, 1))
    If t Like "[A-Z]" Then IR_GetTagSuffixFromE = t
End Function

'========================================================
' 重複除外（同日 + G列先頭3桁）
'========================================================
Private Function IR_Top3FromG(ByVal v As Variant) As String
    ' Gセルから先頭3桁の数字を抽出（例: 512（02/27入荷）→512）
    Dim s As String: s = Trim$(CStr(v))
    If s = "" Then Exit Function

    Dim re As Object: Set re = CreateObject("VBScript.RegExp")
    re.Global = False
    re.IgnoreCase = True
    re.pattern = "^\s*(\d{3})"
    If re.Test(s) Then
        IR_Top3FromG = re.Execute(s)(0).SubMatches(0)
    End If
End Function

Private Function IR_ExistsSameDateTop3(ByVal ws As Worksheet, ByVal startRow As Long, ByVal endRow As Long, ByVal md As String, ByVal vCode As String, ByVal tagSuffix As String) As Boolean
    ' 現行仕様:
    '   同日(B列 m/d) かつ G列先頭3桁一致 かつ タグ一致（-A/-B/-C または未タグ）
    ' をシート全体から探し、見つかれば追加しない
    Dim key3 As String: key3 = IR_Top3FromG(vCode)
    If Len(key3) = 0 Then Exit Function

    Dim wantTag As String: wantTag = UCase$(Trim$(tagSuffix))

    Dim lastRow As Long
    lastRow = ws.Cells(ws.rows.Count, "B").End(xlUp).row
    If lastRow < startRow Then Exit Function

    Dim r As Long, curMd As String, eTag As String, g3 As String
    For r = startRow To lastRow
        If Trim$(CStr(ws.Cells(r, "G").Value2)) = "計" Then GoTo NEXT_R
        If IR_IsRowBlank(ws, r) Then GoTo NEXT_R

        curMd = IR_NormalizeMD(CStr(ws.Cells(r, "B").text))
        If Len(curMd) = 0 Then curMd = IR_NormalizeMD(CStr(ws.Cells(r, "B").Value2))
        If curMd <> md Then GoTo NEXT_R

        g3 = IR_Top3FromG(ws.Cells(r, "G").text)
        If g3 <> key3 Then GoTo NEXT_R

        eTag = UCase$(Trim$(IR_GetTagSuffixFromE(ws.Cells(r, "E").Value2)))
        If eTag = wantTag Then
            IR_ExistsSameDateTop3 = True
            Exit Function
        End If
NEXT_R:
    Next r
End Function

Private Sub IR_InsertOne(ByVal ws As Worksheet, ByVal dataStartRow As Long, ByVal dueDate As Date, ByVal baseDate As Date, _
                         ByVal ampm As String, ByVal company As String, ByVal qty As String, ByVal vCode As String, ByVal weight As Variant, Optional ByVal tagSuffix As String = "")

    Dim md As String
    md = Format$(dueDate, "m/d")

    Dim startRow As Long
    startRow = IR_FindBlockStart(ws, dataStartRow, md)

    If startRow = 0 Then
        ' ブロックが無い → 日付順の位置に新規ブロックを作る
        Dim insRow As Long
        insRow = IR_FindInsertRowForNewDate(ws, dataStartRow, dueDate, baseDate)
        startRow = IR_CreateNewDateBlock(ws, insRow, md, dueDate)
    End If

    ' その日付ブロックの「計」行を取得（無いなら作る）
    Dim totalRow As Long
    totalRow = IR_FindTotalRow(ws, startRow, md)
    If totalRow = 0 Then
        totalRow = IR_EnsureTotalRow(ws, startRow, md)
    End If
    If totalRow > 0 Then IR_EnsureBlankAroundTotal ws, totalRow

    ' ★重複除外：同日(B=md) かつ G列先頭3桁が一致する行が既にある場合は追加しない
    If totalRow > 0 Then
        If IR_ExistsSameDateTop3(ws, startRow, totalRow - 1, md, vCode, tagSuffix) Then Exit Sub
    End If

    ' ★同じ vCode（G列）が既にあるなら「挿入」ではなく「更新」
    Dim hitRow As Long
    hitRow = IR_FindRowByCodeAndTagInRange(ws, startRow, totalRow - 1, vCode, tagSuffix)
    If hitRow > 0 Then
        IR_WriteDataRow ws, hitRow, md, dueDate, ampm, company, qty, vCode, weight, tagSuffix
        If totalRow > 0 Then IR_UpdateTotal ws, startRow, totalRow
        Exit Sub
    End If

    ' ★新規ブロックの先頭が「日付だけの行」なら、その行をそのままデータ行として使う
    If IR_IsDatePlaceholderRow(ws, startRow, md) Then
        IR_WriteDataRow ws, startRow, md, dueDate, ampm, company, qty, vCode, weight, tagSuffix
        ' 計を更新（SUM範囲を正しくするため）
        If totalRow > 0 Then IR_UpdateTotal ws, startRow, totalRow
        Exit Sub
    End If

    ' 会社名キー（英数字無視）
    Dim keyNew As String
    keyNew = IR_CompanyKey(company)

    ' 同じ会社があるならその直後へ
    Dim lastSame As Long
    lastSame = IR_FindLastSameCompany(ws, startRow, totalRow - 1, keyNew)

    Dim insertAt As Long
    If lastSame > 0 Then
        insertAt = lastSame + 1
    Else
        ' 同会社が無い → 計の直前へ（会社が変わるなら1行空ける）
        insertAt = totalRow

        ' 直前がデータ行で会社が違うなら、空行を1行入れてから差し込む
        Dim prevData As Long
        prevData = IR_FindPrevDataRow(ws, totalRow - 1, startRow)
        If prevData > 0 Then
            Dim keyPrev As String
            keyPrev = IR_CompanyKey(CStr(ws.Cells(prevData, "E").Value2))
            If (keyPrev <> "") And (keyPrev <> keyNew) Then
                If IR_IsRowBlank(ws, insertAt - 1) = False Then
                    ws.rows(insertAt).Insert Shift:=xlShiftDown
                    insertAt = insertAt + 1
                End If
            End If
        End If
    End If

    ' 行を挿入して書き込み（既存は消さない）
    ws.rows(insertAt).Insert Shift:=xlShiftDown

    IR_WriteDataRow ws, insertAt, md, dueDate, ampm, company, qty, vCode, weight, tagSuffix

    ' 計行を更新（位置がズレるので取り直す）
    startRow = IR_FindBlockStart(ws, dataStartRow, md)
    totalRow = IR_FindTotalRow(ws, startRow, md)
    If totalRow > 0 Then IR_UpdateTotal ws, startRow, totalRow
End Sub

'========================================================
' 書き込み
'========================================================
Private Sub IR_WriteDataRow(ByVal ws As Worksheet, ByVal r As Long, ByVal md As String, ByVal dueDate As Date, _
                            ByVal ampm As String, ByVal company As String, ByVal qty As String, ByVal vCode As String, ByVal weight As Variant, Optional ByVal tagSuffix As String = "")
    If Len(Trim$(CStr(ws.Cells(r, "A").Value2))) = 0 Then ws.Cells(r, "A").Value = "☆"

    ' ★B列を文字列として固定
    With ws.Cells(r, "B")
        .NumberFormat = "@"
        .Value2 = md
    End With

    ws.Cells(r, "C").Value = IR_JpDow(dueDate)
    ws.Cells(r, "D").Value = ampm

    Dim ali As String
    ali = IR_ToCompanyAlias(company)

    Dim dayPart As String: dayPart = IR_DayOnlyFromB(ws.Cells(r, "B").text)

    If Len(Trim$(tagSuffix)) > 0 Then
        ws.Cells(r, "E").Value2 = ali & "  " & dayPart & "-" & Trim$(tagSuffix)
    Else
        ws.Cells(r, "E").Value2 = ali & "  " & dayPart
    End If

    ws.Cells(r, "F").Value = qty
    ws.Cells(r, "G").Value = vCode
    ws.Cells(r, "H").Value = weight
End Sub

Private Sub IR_UpdateTotal(ByVal ws As Worksheet, ByVal startRow As Long, ByVal totalRow As Long)
    ws.Cells(totalRow, "G").Value = "計"
    ws.Cells(totalRow, "H").Formula = "=SUM(H" & startRow & ":H" & (totalRow - 1) & ")"
End Sub

'========================================================
' 日付ブロック作成（新規）
' 1行データ + （空/計/空）の3行を作る
'========================================================
Private Function IR_CreateNewDateBlock(ByVal ws As Worksheet, ByVal insertRow As Long, ByVal md As String, ByVal dueDate As Date) As Long
    If insertRow < 5 Then insertRow = 5

    ws.rows(insertRow).Resize(4).Insert Shift:=xlShiftDown

    ' ★B列を文字列として固定
    With ws.Cells(insertRow, "B")
        .NumberFormat = "@"
        .Value2 = md
    End With
    ws.Cells(insertRow, "C").Value = IR_JpDow(dueDate)

    ws.Cells(insertRow + 2, "G").Value = "計"
    ws.Cells(insertRow + 2, "H").Formula = "=SUM(H" & insertRow & ":H" & (insertRow + 1) & ")"

    IR_CreateNewDateBlock = insertRow
End Function

'========================================================
' ブロック探索/作成
'========================================================
Private Function IR_FindBlockStart(ByVal ws As Worksheet, ByVal dataStartRow As Long, ByVal md As String) As Long
    Dim lastRow As Long
    lastRow = LastUsedRowValues_NoTemplate(ws, "A", "H")
    If lastRow < dataStartRow Then Exit Function
    If dataStartRow < 1 Then dataStartRow = 1

    Dim r As Long
    For r = dataStartRow To lastRow
        If IR_MDText(ws.Cells(r, "B"), Date) = md Then
            IR_FindBlockStart = r
            Exit Function
        End If
    Next r
End Function

Function IR_FindTotalRow(ByVal ws As Worksheet, ByVal startRow As Long, ByVal md As String) As Long
    If ws Is Nothing Then Exit Function

    ' ★行0防止
    If startRow < 1 Then startRow = 1

    Dim lastRow As Long
    lastRow = LastUsedRowValues_NoTemplate(ws, "A", "H")

    ' Findが何も見つけない場合は0になるので、そこで終了
    If lastRow < startRow Or lastRow < 1 Then Exit Function
    If lastRow > ws.rows.Count Then lastRow = ws.rows.Count

    Dim r As Long
    For r = startRow To lastRow
        Dim g As Variant
        g = ws.Cells(r, 7).Value2  'G列（数値指定で安全）
        If VarType(g) = vbError Then g = ""

        If Trim$(CStr(g)) = "計" Then
            IR_FindTotalRow = r
            Exit Function
        End If

        ' 次の日付に入ったら打ち切り（計が無いケース）
        If r > startRow Then
            Dim b As Variant
            b = ws.Cells(r, 2).Value2 'B列
            If VarType(b) = vbError Then b = ""
            Dim bs As String: bs = Trim$(CStr(b))

            If IR_LooksLikeMD(bs) Then
                If bs <> md Then Exit Function
            End If
        End If
    Next r
End Function

Private Function IR_EnsureTotalRow(ByVal ws As Worksheet, ByVal startRow As Long, ByVal md As String) As Long
    ' 計が無い場合：ブロック末尾に（空/計/空）を足す
    Dim lastRow As Long
    lastRow = LastUsedRowValues_NoTemplate(ws, "A", "H")
    If lastRow < startRow Then lastRow = startRow

    ' 次の日付開始行の直前に挿入（見つからなければ末尾）
    Dim ins As Long: ins = lastRow + 1
    Dim r As Long
    For r = startRow To lastRow
        Dim b As String: b = IR_MDText(ws.Cells(r, "B"), Date)
        If IR_LooksLikeMD(b) And b <> md Then
            ins = r
            Exit For
        End If
    Next r

    ws.rows(ins).Resize(3).Insert Shift:=xlShiftDown
    ws.Cells(ins + 1, "G").Value = "計"
    ws.Cells(ins + 1, "H").Formula = "=SUM(H" & startRow & ":H" & (ins) & ")"
    
    Dim tr As Long
    tr = ins + 1
    IR_EnsureBlankAroundTotal ws, tr
    IR_EnsureTotalRow = tr
    
End Function

Private Function IR_FindInsertRowForNewDate(ByVal ws As Worksheet, ByVal dataStartRow As Long, ByVal targetDate As Date, ByVal baseDate As Date) As Long
    Dim lastRow As Long
    lastRow = LastUsedRowValues_NoTemplate(ws, "A", "H")
    If lastRow < dataStartRow Then
        IR_FindInsertRowForNewDate = dataStartRow
        Exit Function
    End If

    Dim r As Long
    For r = dataStartRow To lastRow
        Dim md As String
        md = IR_MDText(ws.Cells(r, "B"), baseDate)
        If IR_LooksLikeMD(md) Then
            Dim d As Date
            d = IR_MDToDate(md, baseDate)
            If d > targetDate Then
                IR_FindInsertRowForNewDate = r
                Exit Function
            End If
        End If
    Next r

    IR_FindInsertRowForNewDate = lastRow + 1
End Function

'========================================================
' 会社名（英数字無視）・同社探索
'========================================================
Private Function IR_CompanyKey(ByVal s As String) As String
    Dim t As String: t = CStr(s)

    ' 半角/全角英数字を削除
    Dim i As Long, ch As String, code As Long, OUT As String
    OUT = ""
    For i = 1 To Len(t)
        ch = mid$(t, i, 1)
        code = AscW(ch)

        ' 半角0-9A-Za-z
        If (code >= 48 And code <= 57) Or (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Then
            ' skip
        ' 全角０-９
        ElseIf (code >= &HFF10 And code <= &HFF19) Then
            ' skip
        ' 全角Ａ-Ｚ ａ-ｚ
        ElseIf (code >= &HFF21 And code <= &HFF3A) Or (code >= &HFF41 And code <= &HFF5A) Then
            ' skip
        ElseIf ch = " " Or ch = "　" Or ch = "(" Or ch = ")" Or ch = "（" Or ch = "）" Then
            ' skip
        Else
            OUT = OUT & ch
        End If
    Next i

    IR_CompanyKey = Trim$(OUT)
End Function

Private Function IR_FindLastSameCompany(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long, ByVal keyNew As String) As Long
    Dim r As Long
    For r = r2 To r1 Step -1
        If IR_IsRowBlank(ws, r) Then GoTo CONT
        If Trim$(CStr(ws.Cells(r, "G").Value2)) = "計" Then GoTo CONT

        Dim key As String
        key = IR_CompanyKey(CStr(ws.Cells(r, "E").Value2))
        If key = keyNew And key <> "" Then
            IR_FindLastSameCompany = r
            Exit Function
        End If
CONT:
    Next r
End Function

Private Function IR_FindPrevDataRow(ByVal ws As Worksheet, ByVal fromRow As Long, ByVal minRow As Long) As Long
    Dim r As Long
    For r = fromRow To minRow Step -1
        If IR_IsRowBlank(ws, r) Then GoTo CONT
        If Trim$(CStr(ws.Cells(r, "G").Value2)) = "計" Then GoTo CONT
        IR_FindPrevDataRow = r
        Exit Function
CONT:
    Next r
End Function

Private Function IR_IsRowBlank(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    ' B～Hが全部空なら空行扱い
    Dim c As Variant
    For Each c In Array("B", "C", "D", "E", "F", "G", "H")
        If Len(Trim$(CStr(ws.Cells(r, CStr(c)).Value2))) > 0 Then Exit Function
    Next c
    IR_IsRowBlank = True
End Function

' A～Hを見て「本当に空白行か」を判定（計行周り専用）
Private Function IR_IsRowBlank_AH(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    IR_IsRowBlank_AH = (WorksheetFunction.CountA(ws.Range("A" & r & ":H" & r)) = 0)
End Function

' 計行の上下に空白行を1行ずつ保証する
' totalRow は挿入により行番号がずれるので ByRef で受ける
Private Sub IR_EnsureBlankAroundTotal(ByVal ws As Worksheet, ByRef totalRow As Long)

    ' 上：計行の直前が空白(A～H)でなければ、計行の位置に1行挿入（＝計行が1行下へ）
    If totalRow > 1 Then
        If Not IR_IsRowBlank_AH(ws, totalRow - 1) Then
            ws.rows(totalRow).Insert Shift:=xlShiftDown
            totalRow = totalRow + 1
        End If
    End If

    ' 下：計行の直後が空白(A～H)でなければ、計行の次行に1行挿入
    If Not IR_IsRowBlank_AH(ws, totalRow + 1) Then
        ws.rows(totalRow + 1).Insert Shift:=xlShiftDown
    End If

End Sub

' ★新規日付ブロック作成時にできる「日付だけ入った先頭行」を判定
'   （B=md かつ D/E/F/G/H が空 ならプレースホルダ扱い）
Private Function IR_IsDatePlaceholderRow(ByVal ws As Worksheet, ByVal r As Long, ByVal md As String) As Boolean
    If IR_MDText(ws.Cells(r, "B"), Date) <> md Then Exit Function
    If Trim$(CStr(ws.Cells(r, "G").Value2)) = "計" Then Exit Function

    Dim c As Variant
    For Each c In Array("D", "E", "F", "G", "H")
        If Len(Trim$(CStr(ws.Cells(r, CStr(c)).Value2))) > 0 Then Exit Function
    Next c

    IR_IsDatePlaceholderRow = True
End Function

'========================================================
' 日付 m/d の判定・変換（年跨ぎは baseDate を基準）
'========================================================
Private Function IR_LooksLikeMD(ByVal s As String) As Boolean
    s = Trim$(s)
    If InStr(s, "/") = 0 Then Exit Function
    Dim a() As String
    a = Split(s, "/")
    If UBound(a) <> 1 Then Exit Function
    If Not IsNumeric(a(0)) Then Exit Function
    If Not IsNumeric(a(1)) Then Exit Function
    IR_LooksLikeMD = True
End Function

Private Function IR_MDToDate(ByVal md As String, ByVal baseDate As Date) As Date
    Dim a() As String
    a = Split(Trim$(md), "/")

    Dim m As Long: m = CLng(Val(a(0)))
    Dim d As Long: d = CLng(Val(a(1)))

    Dim y As Long: y = Year(baseDate)
    ' 削除処理と同じ年またぎルール（10～12月と1～3月）
    If Month(baseDate) <= 3 And m >= 10 Then
        y = y - 1
    ElseIf Month(baseDate) >= 10 And m <= 3 Then
        y = y + 1
    End If

    IR_MDToDate = DateSerial(y, m, d)
End Function

Private Function IR_JpDow(ByVal dt As Date) As String
    Dim w As Long
    w = Weekday(dt, vbSunday) ' 1=日..7=土
    IR_JpDow = "(" & Choose(w, "日", "月", "火", "水", "木", "金", "土") & ")"
End Function

'========================================================
' 並べ替え（dueDate → companyKey）
'========================================================
Private Sub IR_QSortRec(ByRef a() As Variant, ByVal first As Long, ByVal last As Long)
    Dim i As Long, j As Long
    i = first: j = last

    Dim pDate As Date
    Dim pKey As String
    Dim pRank As Long
    pDate = CDate(a((first + last) \ 2, 2))
    pKey = CStr(a((first + last) \ 2, 8))
    pRank = CLng(a((first + last) \ 2, 9))

    Do While i <= j
        Do While IR_CompareRec(a, i, pDate, pKey, pRank) < 0
            i = i + 1
        Loop
        Do While IR_CompareRec(a, j, pDate, pKey, pRank) > 0
            j = j - 1
        Loop

        If i <= j Then
            IR_SwapRow a, i, j
            i = i + 1
            j = j - 1
        End If
    Loop

    If first < j Then IR_QSortRec a, first, j
    If i < last Then IR_QSortRec a, i, last
End Sub

Private Function IR_CompareRec(ByRef a() As Variant, ByVal idx As Long, ByVal pDate As Date, ByVal pKey As String, ByVal pRank As Long) As Long
    Dim d As Date: d = CDate(a(idx, 2))
    If d < pDate Then
        IR_CompareRec = -1
        Exit Function
    ElseIf d > pDate Then
        IR_CompareRec = 1
        Exit Function
    End If

    Dim r As Long: r = CLng(a(idx, 9))
    If r < pRank Then
        IR_CompareRec = -1
        Exit Function
    ElseIf r > pRank Then
        IR_CompareRec = 1
        Exit Function
    End If

    Dim k As String: k = CStr(a(idx, 8))
    If k < pKey Then
        IR_CompareRec = -1
    ElseIf k > pKey Then
        IR_CompareRec = 1
    Else
        IR_CompareRec = 0
    End If
End Function

Private Sub IR_SwapRow(ByRef a() As Variant, ByVal i As Long, ByVal j As Long)
    If i = j Then Exit Sub
    Dim c As Long
    For c = 1 To 10
        Dim t As Variant
        t = a(i, c)
        a(i, c) = a(j, c)
        a(j, c) = t
    Next c
End Sub

' B列のセルから「m/d」文字列を安定して取り出す（数値日付でもOK）
Private Function IR_MDText(ByVal c As Range, ByVal baseDate As Date) As String
    On Error GoTo EH

    If c Is Nothing Then Exit Function

    Dim v As Variant
    v = c.Value2

    If Len(Trim$(CStr(v))) = 0 Then
        IR_MDText = ""
        Exit Function
    End If

    If IsDate(v) Then
        IR_MDText = Format$(CDate(v), "m/d")
    Else
        ' 見た目通りを優先（2/12 のような表示文字列を得られる）
        IR_MDText = Trim$(CStr(c.text))
    End If

    IR_MDText = Replace(IR_MDText, "／", "/")
    Exit Function

EH:
    IR_MDText = ""
End Function

Private Function LastUsedRowValues_NoTemplate(ByVal ws As Worksheet, ByVal colFirst As String, ByVal colLast As String) As Long
    Dim rng As Range: Set rng = ws.Range(colFirst & ":" & colLast)
    Dim f As Range
    Set f = rng.Find(What:="*", after:=rng.Cells(1, 1), LookIn:=xlValues, LookAt:=xlPart, _
                     SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    If f Is Nothing Then LastUsedRowValues_NoTemplate = 0 Else LastUsedRowValues_NoTemplate = f.row
End Function

'================================================）
' - templateRow の罫線を基準に、startRow～lastRowへ縦/横罫線を復元
' - 「計」(G列) 行の下線だけ実線(細)で締める
'================================================
Public Sub ApplyBorderLayoutFromTemplate(ByVal ws As Worksheet, _
                                        Optional ByVal startRow As Long = 5, _
                                        Optional ByVal firstCol As String = "A", _
                                        Optional ByVal lastCol As String = "H", _
                                        Optional ByVal templateRow As Long = 6, _
                                        Optional ByVal totalMarkCol As String = "G")

    Dim lastRow As Long
    lastRow = LastUsedRowAny(ws, firstCol, lastCol)
    If lastRow < startRow Then Exit Sub
    If templateRow < 1 Or templateRow > ws.rows.Count Then templateRow = startRow + 1

    Dim cFirst As Long, cLast As Long
    cFirst = ws.Range(firstCol & "1").Column
    cLast = ws.Range(lastCol & "1").Column

    '★ 追加：最後の「計」行を探して、罫線の最終行を「計の1行下」まで伸ばす
    Dim r As Long, lastTotalRow As Long, scanEnd As Long, endRowFinal As Long
    lastTotalRow = 0
    scanEnd = Application.Min(ws.rows.Count, lastRow + 10) ' 3行空け等の保険
    For r = startRow To scanEnd
        If Trim$(CStr(ws.Cells(r, totalMarkCol).Value2)) = "計" Then
            lastTotalRow = r
        End If
    Next r

    endRowFinal = lastRow
    If lastTotalRow > 0 Then
        If lastTotalRow + 1 > endRowFinal Then endRowFinal = lastTotalRow + 1
    End If

    '--- 左外枠は不要：A列左側の既存罫線も削除する
    ws.Range(ws.Cells(startRow, cFirst), ws.Cells(endRowFinal, cFirst)).Borders(xlEdgeLeft).LineStyle = xlNone

    '--- 右外枠 ※ lastRow → endRowFinal
    CopyBorderStyle ws.Cells(templateRow, cLast).Borders(xlEdgeRight), _
                    ws.Range(ws.Cells(startRow, cLast), ws.Cells(endRowFinal, cLast)).Borders(xlEdgeRight)

    '--- 縦罫線（列境界ごと：テンプレの「右罫線」）※ lastRow → endRowFinal
    Dim c As Long
    For c = cFirst To cLast - 1
        CopyBorderStyle ws.Cells(templateRow, c).Borders(xlEdgeRight), _
                        ws.Range(ws.Cells(startRow, c), ws.Cells(endRowFinal, c)).Borders(xlEdgeRight)
    Next c

    '★ C列の左右を点線（両側）にする：終端も endRowFinal まで
    ForceDottedVerticalBothSides ws, startRow, endRowFinal, "C", templateRow

    '--- 5行目（startRow）の上罫線も「A列なし / B～最終列 点線」にする
    Dim topColor As Long
    topColor = ws.Cells(templateRow, cFirst).Borders(xlEdgeBottom).Color ' 横線の色に合わせる
    
    ' A列は上罫線なし
    ws.Cells(startRow, cFirst).Borders(xlEdgeTop).LineStyle = xlNone
    
    ' B～最終列は点線
    With ws.Range(ws.Cells(startRow, cFirst + 1), ws.Cells(startRow, cLast)).Borders(xlEdgeTop)
        .Color = topColor
        .weight = xlThin
        .LineStyle = xlDot
    End With

    '================================================
    ' A列は横線なし
    ' 通常/計とも点線
    ' 最後の計の1行下だけ実線（細）
    '================================================
    Dim baseColor As Long
    baseColor = ws.Cells(templateRow, cFirst).Borders(xlEdgeBottom).Color

    ' まず：startRow～endRowFinal を点線（A列は消す）
    For r = startRow To endRowFinal
        ws.Cells(r, cFirst).Borders(xlEdgeBottom).LineStyle = xlNone

        With ws.Range(ws.Cells(r, cFirst + 1), ws.Cells(r, cLast)).Borders(xlEdgeBottom)
            .Color = baseColor
            .weight = xlThin
            .LineStyle = xlDot
        End With
    Next r

    ' 最後の計の1行下だけ実線で締める（存在する時のみ）
    If lastTotalRow > 0 Then
        With ws.Range(ws.Cells(lastTotalRow + 1, cFirst + 1), ws.Cells(lastTotalRow + 1, cLast)).Borders(xlEdgeBottom)
            .Color = baseColor
            .weight = xlThin
            .LineStyle = xlContinuous
        End With
    End If

End Sub

' 罫線スタイルをコピー（LineStyle/Weight/Color を反映）
Private Sub CopyBorderStyle(ByVal src As Border, ByVal dst As Border)
    On Error Resume Next
    dst.LineStyle = src.LineStyle
    dst.weight = src.weight
    dst.Color = src.Color
    On Error GoTo 0
End Sub

' 指定列（例:C）の「左」と「右」の縦罫線を両方点線にする
Private Sub ForceDottedVerticalBothSides(ByVal ws As Worksheet, ByVal startRow As Long, ByVal endRow As Long, _
                                         ByVal colLetter As String, ByVal templateRow As Long)
    Dim col As Long
    col = ws.Range(colLetter & "1").Column

    ' 左側（B|C の境界）
    With ws.Range(ws.Cells(startRow, col), ws.Cells(endRow, col)).Borders(xlEdgeLeft)
        .LineStyle = xlDot
        .weight = xlThin
        On Error Resume Next
        .Color = ws.Cells(templateRow, col).Borders(xlEdgeLeft).Color
        On Error GoTo 0
    End With

    ' 右側（C|D の境界）
    With ws.Range(ws.Cells(startRow, col), ws.Cells(endRow, col)).Borders(xlEdgeRight)
        .LineStyle = xlDot
        .weight = xlThin
        On Error Resume Next
        .Color = ws.Cells(templateRow, col).Borders(xlEdgeRight).Color
        On Error GoTo 0
    End With
End Sub

'=========================
' ブロック内整頓：D列の並び順＆会社ごと空行
'=========================
Private Function IR_AMPMRank(ByVal s As String) As Long
    Dim t As String
    t = Trim$(s)

    ' 優先度：朝 → AM → 昼 → PM → 夕
    If InStr(1, t, "朝", vbTextCompare) > 0 Then
        IR_AMPMRank = 1
    ElseIf InStr(1, t, "AM", vbTextCompare) > 0 Then
        IR_AMPMRank = 2
    ElseIf InStr(1, t, "昼", vbTextCompare) > 0 Then
        IR_AMPMRank = 3
    ElseIf InStr(1, t, "PM", vbTextCompare) > 0 Then
        IR_AMPMRank = 4
    ElseIf InStr(1, t, "夕", vbTextCompare) > 0 Then
        IR_AMPMRank = 5
    Else
        IR_AMPMRank = 9
    End If
End Function

Private Sub IR_NormalizeAllBlocks(ByVal ws As Worksheet, ByVal dataStartRow As Long, Optional ByVal touched As Object = Nothing)
    If ws Is Nothing Then Exit Sub

    Dim lastRow As Long
    lastRow = ws.Cells(ws.rows.Count, "B").End(xlUp).row
    If lastRow < dataStartRow Then Exit Sub

    Dim r As Long
    r = dataStartRow

    Do While r <= lastRow

        ' Marquee（整頓中）を回す：未開始なら内部で何もしない
        Progress_MarqueeTick "整頓中...", 0.04

        Dim md As String
        md = Trim$(CStr(ws.Cells(r, "B").Value2))

        If IR_LooksLikeMD(md) Then
            Dim startRow As Long: startRow = r
            Dim totalRow As Long: totalRow = IR_FindTotalRow(ws, startRow, md)

            If totalRow > 0 Then

                Dim doNormalize As Boolean
                doNormalize = True
                If Not touched Is Nothing Then
                    If touched.Count > 0 Then
                        doNormalize = touched.Exists(md)
                    End If
                End If

                If doNormalize Then
                    IR_NormalizeOneBlock ws, startRow, totalRow, md
                    ' 再計算して次へ（行が増減するため）
                    lastRow = ws.Cells(ws.rows.Count, "B").End(xlUp).row
                    r = IR_FindTotalRow(ws, startRow, md) + 1
                Else
                    ' スキップ時はブロック末尾の次へ
                    r = totalRow + 1
                End If

            Else
                r = r + 1
            End If
        Else
            r = r + 1
        End If
    Loop
End Sub

Private Sub IR_NormalizeOneBlock(ByVal ws As Worksheet, ByVal startRow As Long, ByVal totalRow As Long, ByVal md As String)
    If totalRow <= startRow Then Exit Sub

    ' --- Marquee（滑らかさ優先：高頻度Tick） ---
    Progress_MarqueeTick "整頓中… " & md, 0.03

    '========================
    ' 1) データ回収（空行除外）
    '========================
    Dim rows As Collection: Set rows = New Collection
    Dim rr As Long

    For rr = startRow To totalRow - 1
        If (rr Mod 50) = 0 Then Progress_MarqueeTick "整頓中… " & md, 0.03

        If IR_IsRowBlank(ws, rr) = False Then
            If CStr(ws.Cells(rr, "G").Value2) <> "v" Then
                Dim v(1 To 13) As Variant
                v(1) = ws.Cells(rr, "A").Value2
                v(2) = ws.Cells(rr, "B").Value2
                v(3) = ws.Cells(rr, "C").Value2
                v(4) = ws.Cells(rr, "D").Value2
                v(5) = ws.Cells(rr, "E").Value2
                v(6) = ws.Cells(rr, "F").Value2
                v(7) = ws.Cells(rr, "G").Value2
                v(8) = ws.Cells(rr, "H").Value2

                Dim ali As String, d As Long, h As Long, sr As Long
                IR_SplitAliasAndDayFromE CStr(ws.Cells(rr, "E").Value2), ali, d, h, sr

                v(9) = IR_CompanyKey(ali)
                v(10) = IR_AMPMRank(CStr(ws.Cells(rr, "D").Value2))
                v(11) = d
                v(12) = h
                v(13) = sr

                rows.Add v
            End If
        End If
    Next rr

    Dim cnt As Long: cnt = rows.Count

    '========================
    ' 2) startRow～(totalRow-1) を削除（計行だけ残す）
    '========================
    Progress_MarqueeTick "整頓中（並べ替え）… " & md, 0.03
    ws.rows(startRow).Resize(totalRow - startRow).Delete Shift:=xlShiftUp

    ' ここで計行は startRow に移動
    Dim newTotalRow As Long: newTotalRow = startRow

    If cnt = 0 Then
        IR_UpdateTotal ws, startRow, newTotalRow
        Exit Sub
    End If

    '========================
    ' 3) tmp へ詰めてソート
    '========================
    Dim tmp() As Variant
    ReDim tmp(1 To cnt, 1 To 13)

    Dim i As Long, c As Long
    For i = 1 To cnt
        If (i Mod 200) = 0 Then Progress_MarqueeTick "整頓中（整列）… " & md, 0.03

        Dim vv As Variant
        vv = rows(i)
        For c = 1 To 13
            tmp(i, c) = vv(c)
        Next c
    Next i

    IR_QSortData tmp, 1, cnt

    '========================
    ' 4) 会社グループ数→必要行数算出
    '========================
    Dim groups As Long: groups = 1
    For i = 2 To cnt
        If CStr(tmp(i, 9)) <> CStr(tmp(i - 1, 9)) Then groups = groups + 1
    Next i

    Dim needRows As Long
    needRows = cnt + (groups - 1)

    ' 計行の上に必要行数を挿入
    Progress_MarqueeTick "整頓中（枠確保）… " & md, 0.03
    ws.rows(startRow).Resize(needRows).Insert Shift:=xlShiftDown
    newTotalRow = startRow + needRows

    '========================
    ' 5) 一括書き戻し（A:H）
    '========================
    Progress_MarqueeTick "整頓中（書き戻し）… " & md, 0.03

    Dim OUT() As Variant
    ReDim OUT(1 To needRows, 1 To 8) ' A:H

    Dim outR As Long
    outR = 1

    ' 会社変わりで空行を入れながら out に詰める
    For i = 1 To cnt
        If (i Mod 50) = 0 Then Progress_MarqueeTick "整頓中（書き戻し）… " & md & " " & i & "/" & cnt, 0.03

        If i > 1 Then
            If CStr(tmp(i, 9)) <> CStr(tmp(i - 1, 9)) Then
                outR = outR + 1 ' 空行（outは初期値Emptyなので何もしなくてOK）
            End If
        End If

        OUT(outR, 1) = tmp(i, 1) 'A
        OUT(outR, 2) = tmp(i, 2) 'B
        OUT(outR, 3) = tmp(i, 3) 'C
        OUT(outR, 4) = tmp(i, 4) 'D
        OUT(outR, 5) = tmp(i, 5) 'E
        OUT(outR, 6) = tmp(i, 6) 'F
        OUT(outR, 7) = tmp(i, 7) 'G
        OUT(outR, 8) = tmp(i, 8) 'H

        outR = outR + 1
    Next i

    ' 一括書き込み（A:H）
    ws.Range(ws.Cells(startRow, "A"), ws.Cells(startRow + needRows - 1, "H")).Value2 = OUT

    '========================
    ' 6) 計行再検索→SUM更新・空行確保
    '========================
    Progress_MarqueeTick "整頓中（合計更新）… " & md, 0.03

    newTotalRow = IR_FindTotalRow(ws, startRow, md)
    If newTotalRow > 0 Then IR_UpdateTotal ws, startRow, newTotalRow

    totalRow = IR_FindTotalRow(ws, startRow, md)
    If totalRow > 0 Then IR_EnsureBlankAroundTotal ws, totalRow

End Sub

Private Sub IR_QSortData(ByRef a() As Variant, ByVal first As Long, ByVal last As Long)
    Dim i As Long, j As Long
    i = first: j = last

    Dim pRank As Long, pDay As Long, pHy As Long, pSuf As Long
    Dim pKey As String

    pRank = CLng(a((first + last) \ 2, 10))
    pKey = CStr(a((first + last) \ 2, 9))
    pDay = CLng(Val(a((first + last) \ 2, 11)))
    pHy = CLng(Val(a((first + last) \ 2, 12)))
    pSuf = CLng(Val(a((first + last) \ 2, 13)))

    Do While i <= j
        Do While IR_CompareData(a, i, pRank, pKey, pDay, pHy, pSuf) < 0
            i = i + 1
        Loop
        Do While IR_CompareData(a, j, pRank, pKey, pDay, pHy, pSuf) > 0
            j = j - 1
        Loop

        If i <= j Then
            IR_SwapData a, i, j
            i = i + 1
            j = j - 1
        End If
    Loop

    If first < j Then IR_QSortData a, first, j
    If i < last Then IR_QSortData a, i, last
End Sub

Private Function IR_CompareData(ByRef a() As Variant, ByVal idx As Long, _
                                ByVal pRank As Long, ByVal pKey As String, _
                                ByVal pDay As Long, ByVal pHy As Long, ByVal pSuf As Long) As Long
    Dim r As Long: r = CLng(a(idx, 10))
    Dim k As String: k = CStr(a(idx, 9))
    Dim d As Long: d = CLng(Val(a(idx, 11)))
    Dim hy As Long: hy = CLng(Val(a(idx, 12)))
    Dim sr As Long: sr = CLng(Val(a(idx, 13)))

    ' 1) 朝AM昼PM夕
    If r < pRank Then IR_CompareData = -1: Exit Function
    If r > pRank Then IR_CompareData = 1: Exit Function

    ' 2) 会社（略称キー）
    Dim c As Long
    c = StrComp(k, pKey, vbTextCompare)
    If c < 0 Then IR_CompareData = -1: Exit Function
    If c > 0 Then IR_CompareData = 1: Exit Function

    ' 3) 日
    If d < pDay Then IR_CompareData = -1: Exit Function
    If d > pDay Then IR_CompareData = 1: Exit Function

    ' 4) ハイフン無し(0) → 有り(1) の順（有りは同社名グループの下に回る）
    If hy < pHy Then IR_CompareData = -1: Exit Function
    If hy > pHy Then IR_CompareData = 1: Exit Function

    ' 5) ハイフン後 A→B→C（その他は9で最後）
    If sr < pSuf Then IR_CompareData = -1: Exit Function
    If sr > pSuf Then IR_CompareData = 1: Exit Function

    IR_CompareData = 0
End Function

Private Sub IR_SwapData(ByRef a() As Variant, ByVal i As Long, ByVal j As Long)
    If i = j Then Exit Sub

    Dim c As Long
    Dim t As Variant

    For c = 1 To 13
        t = a(i, c)
        a(i, c) = a(j, c)
        a(j, c) = t
    Next c
End Sub

Private Function IR_LoadCompanyAliasMap(Optional ByVal sheetName As String = "社名略称") As Object
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1 ' vbTextCompare

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then
        Set IR_LoadCompanyAliasMap = dict
        Exit Function
    End If

    Dim lastR As Long: lastR = ws.Cells(ws.rows.Count, "A").End(xlUp).row
    Dim r As Long
    For r = 1 To lastR
        Dim k As String, v As String
        k = Trim$(CStr(ws.Cells(r, "A").Value2))
        v = Trim$(CStr(ws.Cells(r, "B").Value2))

        ' 全角スペースも削る
        k = Replace(k, "　", "")
        v = Replace(v, "　", "")

        ' キーも略称も空なら登録しない（←ここが重要）
        If Len(k) > 0 And Len(v) > 0 Then
            If Not dict.Exists(k) Then dict.Add k, v
        End If
    Next r

    Set IR_LoadCompanyAliasMap = dict
End Function

Private Function IR_ToCompanyAlias(ByVal fullName As String) As String
    Dim s As String
    s = Trim$(CStr(fullName))
    s = Replace(s, "　", "") ' 全角スペース除去

    ' 入力が空なら空のまま
    If Len(s) = 0 Then
        IR_ToCompanyAlias = ""
        Exit Function
    End If

    ' 辞書が無い/空なら元のまま返す（←空白にならない）
    If gAliasDict Is Nothing Then
        IR_ToCompanyAlias = s
        Exit Function
    End If
    If gAliasDict.Count = 0 Then
        IR_ToCompanyAlias = s
        Exit Function
    End If

    ' 完全一致
    If gAliasDict.Exists(s) Then
        Dim ali As String: ali = Trim$(CStr(gAliasDict(s)))
        ali = Replace(ali, "　", "")
        If Len(ali) > 0 Then
            IR_ToCompanyAlias = ali
        Else
            IR_ToCompanyAlias = s  ' 略称が空なら元を返す
        End If
        Exit Function
    End If

    ' 部分一致（必要な場合だけ）
    Dim k As Variant
    For Each k In gAliasDict.keys
        If InStr(1, s, CStr(k), vbTextCompare) > 0 Then
            Dim ali2 As String: ali2 = Trim$(CStr(gAliasDict(k)))
            ali2 = Replace(ali2, "　", "")
            If Len(ali2) > 0 Then
                IR_ToCompanyAlias = ali2
            Else
                IR_ToCompanyAlias = s
            End If
            Exit Function
        End If
    Next k

    ' 一致しないなら元のまま
    IR_ToCompanyAlias = s
End Function

' E列 "略称??日" または "略称??日-A" 等を分解
' 例: "ABC  6-A" → alias="ABC", day=6, hasHyphen=1, suffixRank=1
Private Sub IR_SplitAliasAndDayFromE(ByVal eText As String, _
                                    ByRef aliasText As String, _
                                    ByRef dayNum As Long, _
                                    ByRef hasHyphen As Long, _
                                    ByRef suffixRank As Long)

    Dim s As String: s = Trim$(CStr(eText))
    s = Replace(s, "　", "") ' 全角空白除去

    aliasText = s
    dayNum = 0
    hasHyphen = 0
    suffixRank = 9

    ' 半角スペース2つで分割： "略称  残り"
    Dim p As Long: p = InStr(1, s, "  ", vbBinaryCompare)
    Dim rest As String
    If p > 0 Then
        aliasText = Trim$(Left$(s, p - 1))
        rest = Trim$(mid$(s, p + 2))
    Else
        ' 区切りが無い場合は保険
        rest = s
    End If

    ' rest: "6" または "6-A" 等
    Dim hy As Long: hy = InStr(1, rest, "-", vbBinaryCompare)
    Dim dayPart As String, suf As String
    If hy > 0 Then
        hasHyphen = 1
        dayPart = Trim$(Left$(rest, hy - 1))
        suf = Trim$(mid$(rest, hy + 1))
    Else
        dayPart = rest
        suf = ""
    End If

    dayNum = CLng(Val(dayPart))

    ' ハイフン後のA/B/C順位（A=1,B=2,C=3、それ以外=9）
    If Len(suf) > 0 Then
        Select Case UCase$(Left$(suf, 1))
            Case "A": suffixRank = 1
            Case "B": suffixRank = 2
            Case "C": suffixRank = 3
            Case Else: suffixRank = 9
        End Select
    End If
End Sub

' B列の値から「日」だけ返す（例: 2/6 -> "6", 日付型でもOK）
Private Function IR_DayOnlyFromB(ByVal v As Variant) As String
    On Error GoTo EH

    ' 1) セルが日付型/数値なら Day() で取れる
    If IsDate(v) Then
        IR_DayOnlyFromB = CStr(Day(CDate(v)))
        Exit Function
    End If

    ' 2) 文字列 "m/d" など
    Dim s As String: s = Trim$(CStr(v))
    If Len(s) = 0 Then
        IR_DayOnlyFromB = ""
        Exit Function
    End If

    ' "2/6" "02/06" "2／6" など対応
    s = Replace(s, "／", "/")

    Dim p() As String
    If InStr(1, s, "/", vbTextCompare) > 0 Then
        p = Split(s, "/")
        If UBound(p) >= 1 Then
            IR_DayOnlyFromB = CStr(Val(p(1))) ' 6
            Exit Function
        End If
    End If

    ' "6" だけ入っているケース
    IR_DayOnlyFromB = CStr(Val(s))
    Exit Function

EH:
    IR_DayOnlyFromB = ""
End Function

' 日付ブロックの先頭行だけ曜日(C列)を表示し、それ以外は空欄にする
' - B列：日付
' - C列：曜日（例：(月)）
' - G列が「計」の行はブロック終端として扱い、曜日は消す
Public Sub IR_ShowWeekdayOnlyOnBlockTop(ByVal ws As Worksheet, ByVal dataStartRow As Long)
    If ws Is Nothing Then Exit Sub

    Dim lastRow As Long
    lastRow = ws.Cells(ws.rows.Count, "B").End(xlUp).row
    If lastRow < dataStartRow Then Exit Sub

    Dim prevKey As String
    prevKey = ""

    Dim r As Long
    For r = dataStartRow To lastRow

        Dim g As String
        g = Trim$(CStr(ws.Cells(r, "G").Value2))

        ' 「計」行はブロック終端
        If g = "計" Then
            ws.Cells(r, "C").Value = ""
            prevKey = ""
            GoTo NEXT_R
        End If

        Dim mdKey As String
        mdKey = IR_NormalizeMD(ws.Cells(r, "B").text)
        If Len(mdKey) = 0 Then mdKey = IR_NormalizeMD(ws.Cells(r, "B").Value2)

        If Len(mdKey) > 0 Then
            Dim d As Date
            d = IR_MDToDate(mdKey, Date)

            If prevKey <> mdKey Then
                ws.Cells(r, "C").Value = "(" & Format$(d, "aaa") & ")"
                prevKey = mdKey
            Else
                ws.Cells(r, "C").Value = ""
            End If
        Else
            ws.Cells(r, "C").Value = ""
        End If

NEXT_R:
    Next r
End Sub

'========================================================
' 表示用：長いパスを短くして返す（実ファイルパスは変更しない）
' 例: \\server\share\folder1\...\folderN\file.xlsx
'========================================================
Public Function ShortPath(ByVal p As String, Optional ByVal maxLen As Long = 70) As String
    p = Trim$(CStr(p))
    If Len(p) = 0 Then
        ShortPath = ""
        Exit Function
    End If

    If maxLen < 20 Then maxLen = 20
    If Len(p) <= maxLen Then
        ShortPath = p
        Exit Function
    End If

    Dim sep As String
    sep = Application.PathSeparator   ' "\" のこと

    ' 末尾（ファイル名＋直前フォルダあたり）を優先して残す
    Dim tailLen As Long
    tailLen = maxLen \ 2
    If tailLen < 25 Then tailLen = 25
    If tailLen > maxLen - 10 Then tailLen = maxLen - 10

    Dim headLen As Long
    headLen = maxLen - 3 - tailLen
    If headLen < 10 Then headLen = 10

    Dim head As String, tail As String
    head = Left$(p, headLen)
    tail = Right$(p, tailLen)

    ' なるべく区切り "\" の直前/直後で切る（見た目を自然に）
    Dim i As Long
    i = InStrRev(head, sep)
    If i >= 3 Then head = Left$(head, i)

    i = InStr(tail, sep)
    If i >= 2 Then tail = mid$(tail, i)

    ShortPath = head & "..." & tail
End Function

'==========================================================
' B列の「日付ブロック」を、G1より前なら削除（空行・計行も含めて削除）
' ブロック定義：
'   - B列で新しい日付が現れた最初の行をブロック開始
'   - 次に別の日付が現れた行の直前までがブロック
'==========================================================

Private Function AI_TryParseDateLike(ByVal v As Variant, ByVal baseYear As Long, ByRef outDate As Date) As Boolean
    On Error GoTo EH
    If IsDate(v) Then
        outDate = DateValue(CDate(v))
        AI_TryParseDateLike = True
        Exit Function
    End If

    ' 例: "2/16" や "02/16" のように年が無い文字列 → baseYear を補完
    Dim s As String
    s = Trim$(CStr(v))
    If s = "" Then GoTo EH

    ' "/" "／" の両方対応
    s = Replace$(s, "／", "/")

    Dim parts() As String
    parts = Split(s, "/")
    If UBound(parts) <> 1 Then GoTo EH

    Dim mm As Long, dd As Long
    mm = CLng(parts(0))
    dd = CLng(parts(1))
    If mm < 1 Or mm > 12 Then GoTo EH
    If dd < 1 Or dd > 31 Then GoTo EH

    outDate = DateSerial(baseYear, mm, dd)
    AI_TryParseDateLike = True
    Exit Function
EH:
    AI_TryParseDateLike = False
End Function

'========================================================
' 計行の直後を「空白1行」に統一（余分な空白は削除／無ければ挿入）
'========================================================
Private Sub AI_FixBlankAfterTotals(ByVal ws As Worksheet, ByVal dataStartRow As Long)
    ' AutoInport_exclude_top3_and_date_cp932_blankfix.bas の実装を使用
    AI_EnsureSingleBlankAfterTotals ws, dataStartRow
End Sub
Private Sub AI_EnsureSingleBlankAfterTotals(ByVal ws As Worksheet, ByVal dataStartRow As Long)
    ' 「計」行の上下 1 行を必ず空白に整形する
    '  - 計行の直前：空白が 0 行なら 1 行挿入、2 行以上なら 1 行だけ残す
    '  - 計行の直後：空白が 0 行なら 1 行挿入、2 行以上なら 1 行だけ残す
    '
    ' ※行の挿入/削除で行番号がズレるため、下から上へ処理する

    Dim lastRow As Long
    lastRow = ws.Cells(ws.rows.Count, "B").End(xlUp).row
    If lastRow < dataStartRow Then Exit Sub

    Dim r As Long
    For r = lastRow To dataStartRow Step -1
        If Trim$(CStr(ws.Cells(r, "G").Value2)) = "計" Then

            Dim tr As Long
            tr = r

            ' --- 上：空白を 1 行にそろえる ---
            ' いったん直前の空白を全削除
            Do While tr - 1 >= dataStartRow
                If AI_IsRowBlank(ws, tr - 1, "B", "G") Then
                    ws.rows(tr - 1).Delete
                    tr = tr - 1
                Else
                    Exit Do
                End If
            Loop
            ' 空白 1 行を必ず挿入（計行の直前）
            ws.rows(tr).Insert
            tr = tr + 1 ' 計行が 1 行下にずれる

            ' --- 下：空白を 1 行にそろえる ---
            ' いったん直後の空白を全削除
            Do While AI_IsRowBlank(ws, tr + 1, "B", "G")
                ws.rows(tr + 1).Delete
            Loop
            ' 空白 1 行を必ず挿入（計行の直後）
            ws.rows(tr + 1).Insert

        End If
    Next r
End Sub

Public Sub AI_DeleteDateBlocksBeforeG1(ByVal ws As Worksheet, _
                                       ByVal firstDataRow As Long, _
                                       ByVal dateCol As String, _
                                       ByVal g1Addr As String)

    On Error GoTo EH

    If ws Is Nothing Then Exit Sub

    Dim threshold As Date
    If Not IsDate(ws.Range(g1Addr).Value) Then
        MsgBox "G1 の日付が正しく取得できません。", vbExclamation
        Exit Sub
    End If
    threshold = DateValue(CDate(ws.Range(g1Addr).Value))

    Dim lastRow As Long
    lastRow = AI_LastUsedRowAH(ws)
    If lastRow < firstDataRow Then Exit Sub

    ' --- B列で日付として読める行をブロック開始行として収集 ---
    Dim starts() As Long
    Dim dates() As Date
    Dim n As Long
    n = 0

    Dim r As Long
    For r = firstDataRow To lastRow
        Dim d As Date
        If AI_TryParseCellDate(ws.Cells(r, dateCol).Value, threshold, d) Then
            n = n + 1
            ReDim Preserve starts(1 To n)
            ReDim Preserve dates(1 To n)
            starts(n) = r
            dates(n) = d
        End If
    Next r

    If n = 0 Then Exit Sub

    ' --- 下から削除 ---
    Dim i As Long
    For i = n To 1 Step -1

        If CDate(dates(i)) < threshold Then

            Dim sRow As Long, eRow As Long
            sRow = starts(i)

            If i < n Then
                eRow = starts(i + 1) - 1
            Else
                eRow = lastRow
            End If

            ' 計行があるなら最低でもそこまでは削除
            Dim totalRow As Long
            totalRow = 0

            Dim rr As Long
            For rr = sRow To eRow
                If Trim$(CStr(ws.Cells(rr, "G").Value2)) = "計" Then
                    totalRow = rr
                    Exit For
                End If
            Next rr

            If totalRow > 0 Then
                eRow = totalRow

                ' 計行直後の空白行も一緒に削除
                Do While eRow + 1 <= lastRow
                    If AI_IsRowBlank(ws, eRow + 1, "A", "H") Then
                        eRow = eRow + 1
                    Else
                        Exit Do
                    End If
                Loop
            End If

'            MsgBox "削除対象: " & sRow & "～" & eRow & vbCrLf & _
'                   "ブロック日付=" & Format$(CDate(dates(i)), "yyyy/m/d") & vbCrLf & _
'                   "しきい値=" & Format$(threshold, "yyyy/m/d")

            ws.rows(sRow & ":" & eRow).Delete
        End If
    Next i

    Exit Sub

EH:
    MsgBox "AI_DeleteDateBlocksBeforeG1 エラー: " & Err.Number & vbCrLf & Err.Description, vbExclamation
End Sub

Private Function AI_FindTotalRow(ByVal ws As Worksheet, ByVal startRow As Long, ByVal lastRow As Long, ByVal totalMarkCol As String) As Long
    Dim i As Long
    For i = startRow To lastRow
        If Trim$(CStr(ws.Cells(i, totalMarkCol).Value2)) = "計" Then
            AI_FindTotalRow = i
            Exit Function
        End If
    Next
    AI_FindTotalRow = startRow
End Function

Private Function AI_TryParseMonthDay(ByVal v As Variant, ByVal threshold As Date, ByRef outDate As Date) As Boolean
    On Error GoTo FAIL

    If IsDate(v) Then
        outDate = CDate(v)
        AI_TryParseMonthDay = True
        Exit Function
    End If

    Dim s As String
    s = Trim$(CStr(v))
    If s = "" Then GoTo FAIL

    ' 例: 2/24, 2／24, 2^24, 2/24(火) などから 月/日 を拾う
    Dim re As Object: Set re = CreateObject("VBScript.RegExp")
    re.Global = False
    re.IgnoreCase = True
    re.pattern = "([0-1]?\d)\s*[/／\^]\s*([0-3]?\d)"
    If Not re.Test(s) Then GoTo FAIL

    Dim m As Object: Set m = re.Execute(s)(0)
    Dim mm As Long: mm = CLng(m.SubMatches(0))
    Dim dd As Long: dd = CLng(m.SubMatches(1))
    If mm < 1 Or mm > 12 Then GoTo FAIL
    If dd < 1 Or dd > 31 Then GoTo FAIL

    Dim y As Long: y = Year(threshold)

    ' 年またぎ推定（しきい値月との差が大きい場合は前年/翌年扱い）
    If mm - Month(threshold) >= 6 Then
        y = y - 1
    ElseIf Month(threshold) - mm >= 6 Then
        y = y + 1
    End If

    outDate = DateSerial(y, mm, dd)
    AI_TryParseMonthDay = True
    Exit Function

FAIL:
    AI_TryParseMonthDay = False
End Function

Private Function AI_IsRowBlank(ByVal ws As Worksheet, ByVal r As Long, ByVal dateCol As String, ByVal totalMarkCol As String) As Boolean
    ' B～H あたりが空なら空行扱い（必要なら範囲は広げてOK）
    Dim c As Variant
    For Each c In Array("B", "C", "D", "E", "F", "G", "H")
        If Trim$(CStr(ws.Cells(r, CStr(c)).Value2)) <> "" Then
            AI_IsRowBlank = False
            Exit Function
        End If
    Next
    AI_IsRowBlank = True
End Function

'========================================================
' タグ（A/B 等）抽出：括弧ラベル（Module2 の BRACE_TAG）から行→タグを作る
'========================================================
Private Function AI_BuildRowTagMap(ByVal ws As Worksheet, ByVal qtyRange As Range) As Object
    On Error GoTo EH
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1 'TextCompare

    If ws Is Nothing Then GoTo OUT
    If qtyRange Is Nothing Then GoTo OUT

    Dim r1 As Long, r2 As Long
    r1 = qtyRange.row
    r2 = qtyRange.row + qtyRange.rows.Count - 1

    Dim shp As Shape
    For Each shp In ws.Shapes
        Dim lab As String
        lab = vbNullString

        If (shp.AlternativeText = "BRACE_TAG") Or (shp.Name Like "BraceGroup_*") Then
            If shp.Name Like "BraceGroup_*" Then
                lab = AI_ParseBraceGroupName(shp.Name)
            Else
                lab = AI_GetShapeLabelText(shp)
            End If
            lab = Trim$(lab)

            If Len(lab) > 0 Then
                Dim topY As Single, botY As Single
                topY = shp.Top
                botY = shp.Top + shp.Height

                Dim r As Long
                For r = r1 To r2
                    Dim midY As Single
                    midY = ws.rows(r).Top + ws.rows(r).Height / 2
                    If (midY >= topY) And (midY <= botY) Then
                        dict(CStr(r)) = lab
                    End If
                Next r
            End If
        End If
    Next shp

OUT:
    Set AI_BuildRowTagMap = dict
    Exit Function
EH:
    ' 失敗時は空で返す（タグ無し扱い）
    Set AI_BuildRowTagMap = CreateObject("Scripting.Dictionary")
End Function

Private Function AI_GetShapeLabelText(ByVal shp As Shape) As String
    On Error Resume Next

    ' グループなら中からテキストを探す
    If shp.Type = msoGroup Then
        Dim i As Long
        For i = 1 To shp.GroupItems.Count
            Dim si As Shape
            Set si = shp.GroupItems(i)
            If si.HasTextFrame Then
                If si.TextFrame.hasText Then
                    AI_GetShapeLabelText = si.TextFrame.Characters.text
                    Exit Function
                End If
            End If
        Next i
    End If

    ' 単体シェイプ
    If shp.HasTextFrame Then
        If shp.TextFrame.hasText Then
            AI_GetShapeLabelText = shp.TextFrame.Characters.text
            Exit Function
        End If
    End If
End Function

'========================================================
' Parse brace group shape name: BraceGroup_A_1 -> A
'========================================================
Private Function AI_ParseBraceGroupName(ByVal nm As String) As String
    On Error Resume Next
    Dim s As String
    s = CStr(nm)

    If LCase$(Left$(s, Len("BraceGroup_"))) <> LCase$("BraceGroup_") Then Exit Function
    s = mid$(s, Len("BraceGroup_") + 1)

    Dim p As Long
    p = InStr(1, s, "_", vbTextCompare)
    If p > 0 Then s = Left$(s, p - 1)
    s = Trim$(s)

    If Len(s) > 0 Then
        AI_ParseBraceGroupName = Left$(s, 1)
    End If
End Function

Private Function AI_TryParseCellDate(ByVal v As Variant, ByVal threshold As Date, ByRef outDate As Date) As Boolean
    On Error GoTo EH

    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function

    ' 1) 年を持つExcel日付はその年を保持する
    If VarType(v) = vbDate Then
        outDate = DateValue(CDate(v))
        AI_TryParseCellDate = True
        Exit Function
    End If

    ' 2) 文字列から日付を抽出
    Dim s As String
    s = Trim$(CStr(v))
    If Len(s) = 0 Then Exit Function

    s = Replace(s, "／", "/")
    s = Replace(s, "　", " ")
    s = Replace(s, vbTab, " ")
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "")

    Dim re As Object, m As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = False
    re.IgnoreCase = True

    Dim yy As Long, mm As Long, dd As Long

    ' yyyy/m/d を優先
    re.pattern = "^\s*(\d{4})\s*/\s*(\d{1,2})\s*/\s*(\d{1,2})\s*(?:[（(][^）)]*[）)])?\s*$"
    If re.Test(s) Then
        Set m = re.Execute(s)(0)
        yy = CLng(m.SubMatches(0))
        mm = CLng(m.SubMatches(1))
        dd = CLng(m.SubMatches(2))
        If mm < 1 Or mm > 12 Or dd < 1 Or dd > 31 Then Exit Function
        outDate = DateSerial(yy, mm, dd)
        If Year(outDate) <> yy Or Month(outDate) <> mm Or Day(outDate) <> dd Then Exit Function
        AI_TryParseCellDate = True
        Exit Function
    End If

    ' m/d（曜日付き文字列にも対応）：IsDateより先に年またぎを補正
    re.pattern = "^\s*(\d{1,2})\s*/\s*(\d{1,2})\s*(?:[（(][^）)]*[）)])?\s*$"
    If re.Test(s) Then
        Set m = re.Execute(s)(0)
        mm = CLng(m.SubMatches(0))
        dd = CLng(m.SubMatches(1))

        yy = Year(threshold)
        If mm < 1 Or mm > 12 Or dd < 1 Or dd > 31 Then Exit Function

        ' 年またぎ補正
        If Month(threshold) <= 3 And mm >= 10 Then
            yy = yy - 1
        ElseIf Month(threshold) >= 10 And mm <= 3 Then
            yy = yy + 1
        End If

        outDate = DateSerial(yy, mm, dd)
        If Year(outDate) <> yy Or Month(outDate) <> mm Or Day(outDate) <> dd Then Exit Function
        AI_TryParseCellDate = True
        Exit Function
    End If

    ' その他の日付形式の救済（年省略の m/d より後に判定）
    If IsDate(v) Then
        outDate = DateValue(CDate(v))
        AI_TryParseCellDate = True
    End If
    Exit Function

EH:
    AI_TryParseCellDate = False
End Function

Private Function BuildPlusJoinLimited_FilterByTag(ByVal rng As Range, ByVal maxItems As Long, ByVal rowTag As Object, ByVal wantTag As String) As String
    On Error GoTo EH
    If rng Is Nothing Then Exit Function

    Dim u As Range, c As Range, r As Long, tg As String
    For Each c In rng.Cells
        r = c.row
        tg = ""
        If Not rowTag Is Nothing Then
            If rowTag.Exists(CStr(r)) Then tg = CStr(rowTag(CStr(r)))
        End If

        If tg = wantTag Then
            If u Is Nothing Then
                Set u = c
            Else
                Set u = Union(u, c)
            End If
        End If
    Next c

    If u Is Nothing Then
        BuildPlusJoinLimited_FilterByTag = ""
    Else
        BuildPlusJoinLimited_FilterByTag = BuildPlusJoinLimited_WithMarks(u, maxItems)
    End If
    Exit Function
EH:
    BuildPlusJoinLimited_FilterByTag = ""
End Function

'===========================
' 日付の正規化（m/d）
'  - セルが日付シリアルでも文字列でもOK
'  - "3/4（水）" のような曜日付き、全角スラッシュ、余計な空白も許容
'  - 取れない場合は "" を返す
'===========================
Private Function IR_NormalizeMD(ByVal v As Variant) As String
    On Error GoTo EH

    Dim s As String
    Dim dt As Date
    Dim mm As Long, dd As Long

    If IsDate(v) Then
        dt = CDate(v)
        IR_NormalizeMD = CStr(Month(dt)) & "/" & CStr(Day(dt))
        Exit Function
    End If

    s = Trim$(CStr(v))
    If Len(s) = 0 Then
        IR_NormalizeMD = ""
        Exit Function
    End If

    ' 全角→半角（スラッシュ等）
    s = Replace(s, "／", "/")
    s = Replace(s, "　", " ")
    s = Replace(s, vbTab, " ")
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "")

    ' 例: "3/4（水）" "03/04" "3/4 " "3/4(火)"
    ' 数字/数字 を最初に見つけたものを採用
    Dim re As Object, m As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = False
    re.IgnoreCase = True
    re.pattern = "(\d{1,2})\s*/\s*(\d{1,2})"

    If re.Test(s) Then
        Set m = re.Execute(s)(0)
        mm = CLng(m.SubMatches(0))
        dd = CLng(m.SubMatches(1))
        If mm >= 1 And mm <= 12 And dd >= 1 And dd <= 31 Then
            IR_NormalizeMD = CStr(mm) & "/" & CStr(dd)
        Else
            IR_NormalizeMD = ""
        End If
    Else
        IR_NormalizeMD = ""
    End If
    Exit Function

EH:
    IR_NormalizeMD = ""
End Function

Private Function AI_LastUsedRowAH(ByVal ws As Worksheet) As Long
    Dim mx As Long
    Dim c As Variant
    Dim lr As Long

    mx = 1
    For Each c In Array("A", "B", "C", "D", "E", "F", "G", "H")
        lr = ws.Cells(ws.rows.Count, CStr(c)).End(xlUp).row
        If lr > mx Then mx = lr
    Next c

    AI_LastUsedRowAH = mx
End Function
