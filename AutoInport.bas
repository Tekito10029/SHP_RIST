Attribute VB_Name = "AutoInport"
'V_1.1   不要削除3まで実行済み
Option Explicit

Private gProgTotal As Long
Private gProgStart As Single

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
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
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

    Dim hasHeader As Boolean: hasHeader = CBool(IIf(wsCfg.Range("B3").Value = "", True, wsCfg.Range("B3").Value))
    Dim csvCharset As String: csvCharset = Trim$(CStr(wsCfg.Range("B4").Value2))
    If Len(csvCharset) = 0 Then csvCharset = "auto"

    Dim outBookPath As String: outBookPath = CleanPath(CStr(wsCfg.Range("B6").Value2))
    Dim outSheetName As String: outSheetName = Trim$(CStr(wsCfg.Range("B7").Value2))
    If Len(outSheetName) = 0 Then outSheetName = "支承 出荷予定表"
    Dim outStartRow As Long: outStartRow = CLng(IIf(wsCfg.Range("B8").Value = "", 5, wsCfg.Range("B8").Value))

    Dim srcSheetName As String: srcSheetName = Trim$(CStr(wsCfg.Range("B10").Value2))
    Dim addrCompany As String: addrCompany = Trim$(CStr(wsCfg.Range("B11").Value2))
    Dim addrDue As String: addrDue = Trim$(CStr(wsCfg.Range("B12").Value2))
    Dim addrAMPM As String: addrAMPM = Trim$(CStr(wsCfg.Range("B13").Value2))
    Dim addrQty As String: addrQty = Trim$(CStr(wsCfg.Range("B14").Value2))
    Dim addrK3 As String: addrK3 = Trim$(CStr(wsCfg.Range("B15").Value2))
    Dim addrManu As String: addrManu = Trim$(CStr(wsCfg.Range("B16").Value2))
    Dim addrWeight As String: addrWeight = Trim$(CStr(wsCfg.Range("B17").Value2))

    If addrCompany = "" Then addrCompany = "C3:I4"
    If addrDue = "" Then addrDue = "K4"
    If addrAMPM = "" Then addrAMPM = "L4"
    If addrQty = "" Then addrQty = "K6:K19"
    If addrK3 = "" Then addrK3 = "K3"
    If addrManu = "" Then addrManu = "L1:N1"
    If addrWeight = "" Then addrWeight = "M20"

    Dim paths As Variant
    paths = LoadPathsFromCsv_Col4_ByExcel(csvPath, hasHeader)
    MsgBox "CSV読み取り件数 = " & ArrayCount(paths) & vbCrLf & _
       "出力先ブック = " & GetOrOpenOutputWorkbook(outBookPath).Name & vbCrLf & _
       "出力先シート = " & outSheetName, vbInformation
    If ArrayCount(paths) > 0 Then Debug.Print "FirstPath=" & CStr(paths(LBound(paths)))
        
    Dim total As Long
    total = ArrayCount(paths)
    
    Call ProgressBegin(total, "製造票取り込み")
    
    Dim wbOut As Workbook: Set wbOut = GetOrOpenOutputWorkbook(outBookPath)
    Dim wsOut As Worksheet: Set wsOut = wbOut.Worksheets(1)   ' ★先頭シート固定
    If wsOut.Visible <> xlSheetVisible Then Set wsOut = GetFirstVisibleSheet(wbOut)

    Dim prevCalc As XlCalculation: prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    Dim recs As Collection: Set recs = New Collection

    Dim logRow As Long
    logRow = LastUsedRowValues_NoTemplate(wsOut, "A", "H")
    If logRow < outStartRow Then logRow = outStartRow - 1
    logRow = logRow + 1

    Dim i As Long
    For i = LBound(paths) To UBound(paths)
        Dim fpath As String
        fpath = PathFromVariant(paths(i))
        If Len(fpath) = 0 Then GoTo CONT
        
        Call ProgressUpdate(i, "読込: " & FileNameOnly(fpath))

        If Not FileExistsSmart(fpath) Then
            ' 見つからない場合：A列にパスだけ残す（任意）
            wsOut.Cells(logRow, "A").Value = fpath
            wsOut.Cells(logRow, "B").Value = ""
            wsOut.Cells(logRow, "C").Value = ""
            wsOut.Cells(logRow, "D").Value = ""
            wsOut.Cells(logRow, "E").Value = "NOT_FOUND"
            logRow = logRow + 1
            GoTo CONT
        End If
        
        Dim wbSrc As Workbook, wsSrc As Worksheet
        On Error GoTo SRC_ERR

        Set wbSrc = Workbooks.Open(Filename:=fpath, ReadOnly:=True, UpdateLinks:=0, AddToMru:=False)

        If Len(srcSheetName) > 0 Then
            Set wsSrc = wbSrc.Worksheets(srcSheetName)
        Else
            Set wsSrc = FindSeizoSheet(wbSrc)  ' ★自動で製造票シートを探す
        End If
        
        Debug.Print "UsingSheet=" & wsSrc.Name


        ' 数式が絡む場合に備え計算（必要なければコメントアウトOK）
        'wbSrc.Calculate

        Dim vDue As Variant, vAMPM As String, vCompany As String, vQty As String, vCode As String, vWeight As Variant
        Dim inDate As Variant, manuRaw As String, manuNo As String
        
        vDue = GetDateRightOfLabel(wsSrc, Array("納期", "納*期", "納　期"))
        vAMPM = CStr(wsSrc.Range("L4").text)
        vCompany = GetCompanyFromRangeOrShape(wsSrc, "C3:I4")          ' ★社名：範囲走査＋図形も見る
        vQty = BuildPlusJoinLimited(wsSrc.Range("K6:K19"), 7)          ' ★数量：K6:K19、最大7要素

        Dim rgKg As Range
        Set rgKg = wsSrc.Range("M20")  ' ← 元データの「テーブル質量(kg) の合計」セル
        
        vWeight = KgCellToTon_1dp(rgKg)   ' ← ここで t に変換（小数1桁、0.0→0.1）
        
        manuRaw = GetTextRightOfLabel(wsSrc, Array("製造番号", "製*造*番*号"), 8)
        manuNo = GetDigits(manuRaw)
        
        inDate = GetDateRightOfLabel(wsSrc, Array("入荷日", "入*荷*日"))
        Dim mmddS As String
        mmddS = NormalizeMMDD_Slash(inDate)
        
        vCode = Right$(manuNo, 3) & mmddS

        Debug.Print "sheet=" & wsSrc.Name & _
        " 納期=" & CStr(GetDateRightOfLabel(wsSrc, Array("納期", "納*期", "納　期"))) & _
        " 製造番号=" & GetTextRightOfLabel(wsSrc, Array("製造番号", "製*造*番*号"), 8)

        
        ' vCode は既に Right$(manuNo,3) & NormalizeMMDD_Slash(inDate) で作成済み
        ' 出力は最後にまとめて整頓して差し込む（既存は消さない）
        recs.Add Array(fpath, CDate(vDue), CStr(vAMPM), CStr(vCompany), CStr(vQty), CStr(vCode), vWeight)

        wbSrc.Close SaveChanges:=False
        Set wbSrc = Nothing

        GoTo CONT

SRC_ERR:
        On Error Resume Next
        If Not wbSrc Is Nothing Then wbSrc.Close SaveChanges:=False
        On Error GoTo 0
        wsOut.Cells(logRow, "A").Value = fpath
        wsOut.Cells(logRow, "E").Value = "ERROR: " & Err.Description
        wsOut.Cells(logRow, "I").Value = "ERROR"
        logRow = logRow + 1
        Err.Clear

CONT:
        On Error GoTo 0
    Next i

    Application.Calculation = prevCalc
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    If wbOut.path <> "" Then On Error Resume Next: wbOut.Save: On Error GoTo 0

    If recs.Count > 0 Then Call IntegrateRecords_KeepExisting(wsOut, outStartRow, recs, Date)
    
    Call ApplyBorderLayoutFromTemplate(wsOut, 5, "A", "H", 6, "G")

    Call ProgressEnd

    MsgBox "完了しました。", vbInformation
End Sub

'=========================
' 読み取り（結合対応）
'=========================
Private Function ReadOne(ByVal ws As Worksheet, ByVal addr As String) As Variant
    Dim r As Range: Set r = ws.Range(addr)
    If r.MergeCells Then
        ReadOne = r.MergeArea.Cells(1, 1).Value2
    Else
        ReadOne = r.Value2
    End If
End Function

Private Function ReadMergedTopLeft(ByVal rng As Range) As Variant
    If rng.MergeCells Then
        ReadMergedTopLeft = rng.MergeArea.Cells(1, 1).Value2
    Else
        ReadMergedTopLeft = rng.Cells(1, 1).Value2
    End If
End Function

'=========================
' 変換：数量 K6:K19 を「+」で連結
'=========================
Private Function BuildPlusJoin(ByVal rng As Range) As String
    Dim parts() As String
    ReDim parts(1 To 1)
    Dim n As Long: n = 0

    Dim c As Range
    For Each c In rng.Cells
        Dim v As Variant: v = c.Value2
        If IsError(v) Then GoTo CONT
        If Trim$(CStr(v)) = "" Then GoTo CONT

        Dim s As String
        If IsNumeric(v) Then
            ' 2.0 を 2 に
            s = CStr(CLng(v))
        Else
            s = Trim$(CStr(v))
        End If

        If Len(s) > 0 Then
            n = n + 1
            If n = 1 Then
                parts(1) = s
            Else
                ReDim Preserve parts(1 To n)
                parts(n) = s
            End If
        End If
CONT:
    Next c

    If n = 0 Then
        BuildPlusJoin = ""
    Else
        BuildPlusJoin = Join(parts, "+")
    End If
End Function

'=========================
' 変換：コード（L1:N1 下3桁 + K3(mmdd)）
'=========================
Private Function BuildCode(ByVal manuVal As Variant, ByVal k3Val As Variant) As String
    Dim manu As String: manu = CStr(manuVal)
    Dim d3 As String: d3 = Right$(ExtractDigits(manu), 3)

    Dim k3s As String
    If IsDate(k3Val) Then
        k3s = Format$(CDate(k3Val), "mmdd")
    Else
        k3s = ExtractDigits(CStr(k3Val))
        If Len(k3s) = 0 Then
            ' "12/22" みたいな場合の保険
            k3s = Replace(CStr(k3Val), "/", "")
            k3s = Replace(k3s, "-", "")
        End If
    End If

    BuildCode = d3 & k3s
End Function

Private Function ExtractDigits(ByVal s As String) As String
    Dim i As Long, ch As String, out As String
    For i = 1 To Len(s)
        ch = mid$(s, i, 1)
        If ch Like "#" Then out = out & ch
    Next i
    ExtractDigits = out
End Function

'=========================
' 曜日（日本語）
'=========================
Private Function WeekdayJP(ByVal v As Variant) As String
    If Not IsDate(v) Then
        WeekdayJP = ""
        Exit Function
    End If
    Dim d As Date: d = CDate(v)
    Dim w As Long: w = Weekday(d, vbSunday) ' 1=日
    WeekdayJP = Choose(w, "(日)", "(月)", "(火)", "(水)", "(木)", "(金)", "(土)")
End Function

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
' CSVを安全に全文読み込み（バイナリ読み → UTF-8 / Shift_JIS デコード）
' charset: "utf-8" / "shift_jis" / "auto"
'=========================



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
        If StrComp(wb.FullName, outBookPath, vbTextCompare) = 0 Then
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

Private Function GetOrCreateSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = sheetName
    End If
    Set GetOrCreateSheet = ws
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
    Dim out() As Variant
    Dim n As Long, i As Long
    
    If IsArray(arr2d) Then
        n = UBound(arr2d, 1)
        ReDim out(1 To n)
        For i = 1 To n
            out(i) = NormalizePathForWindows(CStr(arr2d(i, 1)))
        Next i
    Else
        Dim one As String: one = NormalizePathForWindows(CStr(arr2d))
        If Len(Trim$(one)) = 0 Then
            LoadPathsFromCsv_Col4_ByExcel = Array()
            Exit Function
        End If
        ReDim out(1 To 1)
        out(1) = one
    End If
    
    LoadPathsFromCsv_Col4_ByExcel = out
End Function


Private Function GetWorkbookIfOpen(ByVal fullPath As String) As Workbook
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        On Error Resume Next
        If StrComp(wb.FullName, fullPath, vbTextCompare) = 0 Then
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
'=========================
' ラベル検索ユーティリティ
'=========================
Private Function FindCellByText(ByVal ws As Worksheet, ByVal needle As String) As Range
    Dim f As Range
    On Error Resume Next
    Set f = ws.Cells.Find(What:=needle, LookIn:=xlValues, LookAt:=xlPart, _
                          SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False)
    On Error GoTo 0
    Set FindCellByText = f
End Function

Private Function GetTopLeft(ByVal r As Range) As Range
    If r Is Nothing Then Exit Function
    If r.MergeCells Then
        Set GetTopLeft = r.MergeArea.Cells(1, 1)
    Else
        Set GetTopLeft = r
    End If
End Function

' ラベルセル自身（結合なら左上）の表示文字を返す
Private Function GetTextByLabel(ByVal ws As Worksheet, ByVal labelText As String) As String
    Dim f As Range: Set f = FindCellByText(ws, labelText)
    If f Is Nothing Then
        GetTextByLabel = ""
        Exit Function
    End If
    Set f = GetTopLeft(f)
    GetTextByLabel = Trim$(CStr(f.Value2))
End Function

' ラベルの右側から「日付らしい値」を探す（右に最大4セル）
Private Function GetDateByLabel(ByVal ws As Worksheet, ByVal labelText As String) As Variant
    Dim f As Range: Set f = FindCellByText(ws, labelText)
    If f Is Nothing Then
        GetDateByLabel = ""
        Exit Function
    End If
    Set f = GetTopLeft(f)

    Dim j As Long
    For j = 1 To 4
        Dim v As Variant
        v = f.Offset(0, j).Value2
        If IsDate(v) Then
            GetDateByLabel = CDate(v)
            Exit Function
        End If
        ' "12/26" みたいな文字も救う
        If Trim$(CStr(v)) Like "#*/#*" Then
            On Error Resume Next
            GetDateByLabel = CDate(v)
            On Error GoTo 0
            If IsDate(GetDateByLabel) Then Exit Function
        End If
    Next j

    GetDateByLabel = ""
End Function

' 納期の近くから AM/PM を拾う（納期の右を走査）
Private Function GetAMPMNearDue(ByVal ws As Worksheet, ByVal dueLabel As String) As String
    Dim f As Range: Set f = FindCellByText(ws, dueLabel)
    If f Is Nothing Then Exit Function
    Set f = GetTopLeft(f)

    Dim j As Long
    For j = 1 To 6
        Dim s As String: s = Trim$(CStr(f.Offset(0, j).Value2))
        If UCase$(s) = "AM" Or UCase$(s) = "PM" Then
            GetAMPMNearDue = UCase$(s)
            Exit Function
        End If
    Next j
    GetAMPMNearDue = ""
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

'--- 「会社名」など、枠（結合セル）内の文字を返す（ラベル自身が入っている場合は空にする）
Private Function GetTextInBox(ByVal ws As Worksheet, ByVal patterns As Variant) As String
    Dim f As Range: Set f = FindAny(ws, patterns)
    If f Is Nothing Then Exit Function
    Set f = tl(f)

    Dim s As String: s = Trim$(CStr(f.Value2))
    ' テンプレの「会社名」そのものなら、右や下も探す
    If s Like "*会社名*" Or s Like "*社名*" Then
        Dim cand As String
        cand = GetTextRightOfLabel(ws, patterns, 8)
        If Len(cand) > 0 Then
            GetTextInBox = cand
            Exit Function
        End If
        cand = Trim$(CStr(tl(f.Offset(1, 0)).Value2))
        If Len(cand) > 0 Then
            GetTextInBox = cand
            Exit Function
        End If
        GetTextInBox = ""
    Else
        GetTextInBox = s
    End If
End Function

'--- ヘッダ列を探し、下方向の値を「+」連結（途中空白で停止）
Private Function GetPlusJoinUnderHeader(ByVal ws As Worksheet, ByVal headerPatterns As Variant, ByVal maxDown As Long) As String
    Dim h As Range: Set h = FindAny(ws, headerPatterns)
    If h Is Nothing Then Exit Function
    Set h = tl(h)

    Dim parts() As String, n As Long
    ReDim parts(1 To 1): n = 0

    Dim r As Long
    For r = h.row + 1 To h.row + maxDown
        Dim v As Variant: v = ws.Cells(r, h.Column).Value2
        If Trim$(CStr(v)) = "" Then Exit For
        n = n + 1
        If n = 1 Then
            parts(1) = Trim$(CStr(v))
        Else
            ReDim Preserve parts(1 To n)
            parts(n) = Trim$(CStr(v))
        End If
    Next r

    If n > 0 Then GetPlusJoinUnderHeader = Join(parts, "+")
End Function

'--- ヘッダ列を探し、下方向の数値を合計（途中空白で停止）
Private Function GetSumUnderHeader(ByVal ws As Worksheet, ByVal headerPatterns As Variant, ByVal maxDown As Long) As Variant
    Dim h As Range: Set h = FindAny(ws, headerPatterns)
    If h Is Nothing Then
        GetSumUnderHeader = ""
        Exit Function
    End If
    Set h = tl(h)

    Dim total As Double, has As Boolean
    Dim r As Long
    For r = h.row + 1 To h.row + maxDown
        Dim v As Variant: v = ws.Cells(r, h.Column).Value2
        If Trim$(CStr(v)) = "" Then Exit For
        If IsNumeric(v) Then
            total = total + CDbl(v)
            has = True
        End If
    Next r

    If has Then GetSumUnderHeader = total Else GetSumUnderHeader = ""
End Function

Private Function GetDigits(ByVal s As String) As String
    Dim i As Long, ch As String, out As String
    For i = 1 To Len(s)
        ch = mid$(s, i, 1)
        If ch Like "#" Then out = out & ch
    Next i
    GetDigits = out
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

'--- mmdd化（空なら ""）
Private Function NormalizeMMDD(ByVal v As Variant) As String
    Dim d As Variant: d = CoerceToDate(v)
    If IsDate(d) Then
        NormalizeMMDD = Format$(CDate(d), "mmdd")
    Else
        NormalizeMMDD = ""
    End If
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
' 社名：指定範囲(C3:I4等)優先 → ダメなら周辺から推定
'================================================
Private Function GetCompanyNameSmart(ByVal ws As Worksheet, ByVal addrCompany As String) As String
    Dim s As String

    ' 1) まずは指定範囲の左上（結合なら結合左上）
    On Error Resume Next
    If Len(addrCompany) > 0 Then
        s = Trim$(CStr(tl(ws.Range(addrCompany)).Value2))
    End If
    On Error GoTo 0

    s = CleanCompanyText(s)
    If Len(s) > 0 Then
        GetCompanyNameSmart = s
        Exit Function
    End If

    ' 2) ラベル「会社名」周辺から、数字だけではない文字列を拾う
    Dim f As Range: Set f = FindAny(ws, Array("会社名", "会*社*名", "社名", "社*名"))
    If Not f Is Nothing Then
        Set f = tl(f)
        Dim nearRng As Range
        Set nearRng = ExpandRangeSafe(ws, f, 3, 12) ' 下に3行・右に12列くらい探索

        s = BestTextInRange(nearRng)
        s = CleanCompanyText(s)
    End If

    GetCompanyNameSmart = s
End Function

' プレースホルダ（会社名/社名）を空扱い。数字だけも除外。
Private Function CleanCompanyText(ByVal s As String) As String
    s = Trim$(s)
    If Len(s) = 0 Then Exit Function

    Dim n As String: n = NormalizeJPNoSpace(s)
    If n = "会社名" Or n = "社名" Then Exit Function

    ' 数字だけは社名としては不自然なので除外
    If s Like String(Len(s), "#") Then Exit Function

    CleanCompanyText = s
End Function

' 全角/半角スペース除去して正規化
Private Function NormalizeJPNoSpace(ByVal s As String) As String
    s = Replace(s, " ", "")
    s = Replace(s, ChrW(&H3000), "") ' 全角スペース
    NormalizeJPNoSpace = s
End Function

' 指定セル周辺を安全に広げたRangeを返す
Private Function ExpandRangeSafe(ByVal ws As Worksheet, ByVal anchor As Range, ByVal addDown As Long, ByVal addRight As Long) As Range
    Dim r1 As Long, c1 As Long, r2 As Long, c2 As Long
    r1 = anchor.row
    c1 = anchor.Column
    r2 = Application.Min(ws.rows.Count, r1 + addDown)
    c2 = Application.Min(ws.Columns.Count, c1 + addRight)
    Set ExpandRangeSafe = ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2))
End Function

' 範囲内から「それっぽい文字列」を選ぶ（数字だけ、会社名/社名などは除外）
Private Function BestTextInRange(ByVal rng As Range) As String
    Dim best As String: best = ""
    Dim c As Range
    For Each c In rng.Cells
        Dim s As String: s = Trim$(CStr(tl(c).Value2))
        If Len(s) = 0 Then GoTo CONT
        If NormalizeJPNoSpace(s) = "会社名" Or NormalizeJPNoSpace(s) = "社名" Then GoTo CONT
        If s Like String(Len(s), "#") Then GoTo CONT

        If Len(s) > Len(best) Then best = s
CONT:
    Next c
    BestTextInRange = best
End Function

'================================================
' 数量：ヘッダ列の下を、途中空白があっても拾う版
' stopBlank = 連続空白が何回続いたら打ち切るか
'================================================
Private Function GetPlusJoinUnderHeader2(ByVal ws As Worksheet, ByVal headerPatterns As Variant, ByVal maxDown As Long, ByVal stopBlank As Long) As String
    Dim h As Range: Set h = FindAny(ws, headerPatterns)
    If h Is Nothing Then Exit Function
    Set h = tl(h)

    Dim parts() As String, n As Long
    ReDim parts(1 To 1): n = 0

    Dim blankRun As Long: blankRun = 0
    Dim r As Long
    For r = h.row + 1 To h.row + maxDown
        Dim v As Variant: v = ws.Cells(r, h.Column).Value2
        Dim s As String: s = Trim$(CStr(v))

        If Len(s) = 0 Then
            blankRun = blankRun + 1
            If blankRun >= stopBlank Then Exit For
            GoTo CONT
        End If

        blankRun = 0

        ' 「計」などは除外（必要なら増やしてOK）
        If s Like "*計*" Then GoTo CONT

        n = n + 1
        If n = 1 Then
            parts(1) = s
        Else
            ReDim Preserve parts(1 To n)
            parts(n) = s
        End If
CONT:
    Next r

    If n > 0 Then GetPlusJoinUnderHeader2 = Join(parts, "+")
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
    Dim parts() As String
    ReDim parts(1 To 1)
    Dim n As Long: n = 0

    Dim c As Range
    For Each c In rng.Cells
        Dim v As Variant: v = c.Value2
        If IsError(v) Then GoTo CONT

        Dim s As String: s = Trim$(CStr(v))
        If Len(s) = 0 Then GoTo CONT

        ' 「計」「合計」などを除外（必要なら増やせます）
        If s Like "*計*" Or s Like "*合計*" Then GoTo CONT

        ' 数値は 2.0 → 2
        If IsNumeric(v) Then s = CStr(CLng(v))

        n = n + 1
        If n = 1 Then
            parts(1) = s
        Else
            ReDim Preserve parts(1 To n)
            parts(n) = s
        End If

        If n >= maxItems Then Exit For
CONT:
    Next c

    If n = 0 Then
        BuildPlusJoinLimited = ""
    Else
        BuildPlusJoinLimited = Join(parts, "+")
    End If
End Function

' 納期ラベルの右側から「AM/PM（午前/午後含む）」を探す
' maxRight: 右に何セルまで探すか
Private Function GetAMPMRightOfDueLabel(ByVal ws As Worksheet, ByVal patterns As Variant, ByVal maxRight As Long) As String
    Dim f As Range: Set f = FindAny(ws, patterns)
    If f Is Nothing Then Exit Function
    Set f = tl(f) ' 結合なら左上

    Dim j As Long
    Dim foundDateCell As Range

    ' まず「日付セル」を特定（納期の日付が入っている場所）
    For j = 1 To maxRight
        Dim r As Range: Set r = tl(f.Offset(0, j))
        Dim v As Variant: v = r.Value2
        If IsDate(v) Then
            Set foundDateCell = r
            Exit For
        End If
        ' 数値シリアルの可能性も拾う（だいたい 30000～80000）
        If IsNumeric(v) Then
            If CDbl(v) >= 30000 And CDbl(v) <= 80000 Then
                Set foundDateCell = r
                Exit For
            End If
        End If
    Next j

    ' 日付セルが見つからない場合は、ラベル右から直接AM/PM探索
    If foundDateCell Is Nothing Then Set foundDateCell = f

    ' 日付セルのさらに右から AM/PM を探す（ここがポイント）
    For j = 1 To maxRight
        Dim rr As Range: Set rr = tl(foundDateCell.Offset(0, j))

        Dim disp As String
        disp = Trim$(CStr(rr.text))   ' 見た目（表示）優先
        If Len(disp) = 0 Then disp = Trim$(CStr(rr.Value2))

        Dim u As String: u = UCase$(disp)

        If u = "AM" Or u = "PM" Then
            GetAMPMRightOfDueLabel = u
            Exit Function
        End If

        ' 午前/午後や "AM便" "PM便" も吸収
        If InStr(disp, "午前") > 0 Or InStr(u, "AM") > 0 Then
            GetAMPMRightOfDueLabel = "AM"
            Exit Function
        End If
        If InStr(disp, "午後") > 0 Or InStr(u, "PM") > 0 Then
            GetAMPMRightOfDueLabel = "PM"
            Exit Function
        End If
    Next j

    GetAMPMRightOfDueLabel = ""
End Function

' 入荷日を "mm/dd" にして返す（例: 1223 -> 12/23）
Private Function NormalizeMMDD_Slash(ByVal v As Variant) As String
    ' まず Date として解釈できるなら、mm/dd を返す
    Dim d As Variant
    d = CoerceToDate(v)
    If IsDate(d) Then
        NormalizeMMDD_Slash = Format$(CDate(d), "mm") & "/" & Format$(CDate(d), "dd")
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

Public Sub ProgressStage(ByVal stageText As String)
    Application.DisplayStatusBar = True
    Application.StatusBar = stageText
    DoEvents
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
Public Sub IntegrateRecords_KeepExisting(ByVal ws As Worksheet, ByVal dataStartRow As Long, ByVal recs As Collection, ByVal baseDate As Date)
    If ws Is Nothing Then Exit Sub
    If recs Is Nothing Then Exit Sub
    If recs.Count = 0 Then Exit Sub

    Dim n As Long: n = recs.Count
    Dim arr() As Variant
    ReDim arr(1 To n, 1 To 8) ' 1:path 2:dueDate 3:ampm 4:company 5:qty 6:code 7:weight 8:companyKey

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
    Next i

    ' 日付→会社名キーで整列して投入
    IR_QSortRec arr, 1, n

    For i = 1 To n
        IR_InsertOne ws, dataStartRow, CDate(arr(i, 2)), baseDate, _
                     CStr(arr(i, 3)), CStr(arr(i, 4)), CStr(arr(i, 5)), CStr(arr(i, 6)), arr(i, 7)
    Next i
End Sub

'========================================================
' 1件を「日付ブロック」に差し込み（既存は消さない）
'========================================================
Private Sub IR_InsertOne(ByVal ws As Worksheet, ByVal dataStartRow As Long, ByVal dueDate As Date, ByVal baseDate As Date, _
                         ByVal ampm As String, ByVal company As String, ByVal qty As String, ByVal vCode As String, ByVal weight As Variant)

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
    ' ★新規ブロックの先頭が「日付だけの行」なら、その行をそのままデータ行として使う
    If IR_IsDatePlaceholderRow(ws, startRow, md) Then
        IR_WriteDataRow ws, startRow, md, dueDate, ampm, company, qty, vCode, weight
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

    IR_WriteDataRow ws, insertAt, md, dueDate, ampm, company, qty, vCode, weight

    ' 計行を更新（位置がズレるので取り直す）
    startRow = IR_FindBlockStart(ws, dataStartRow, md)
    totalRow = IR_FindTotalRow(ws, startRow, md)
    If totalRow > 0 Then IR_UpdateTotal ws, startRow, totalRow
End Sub

'========================================================
' 書き込み
'========================================================
Private Sub IR_WriteDataRow(ByVal ws As Worksheet, ByVal r As Long, ByVal md As String, ByVal dueDate As Date, _
                            ByVal ampm As String, ByVal company As String, ByVal qty As String, ByVal vCode As String, ByVal weight As Variant)
    ' A列の既存ルールがある場合は空のままでもOK。必要なら "5m"
    If Len(Trim$(CStr(ws.Cells(r, "A").Value2))) = 0 Then ws.Cells(r, "A").Value = "5m"

    ws.Cells(r, "B").Value = md
    ws.Cells(r, "C").Value = IR_JpDow(dueDate)  ' "(月)" 等
    ws.Cells(r, "D").Value = ampm
    ws.Cells(r, "E").Value = company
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

    ' データ行 + 空 + 計 + 空
    ws.rows(insertRow).Resize(4).Insert Shift:=xlShiftDown

    ' データ行は後で入れるのでここでは日付だけ（startRowとして返す）
    ws.Cells(insertRow, "B").Value = md
    ws.Cells(insertRow, "C").Value = IR_JpDow(dueDate)

    ' 計行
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

    Dim r As Long
    For r = dataStartRow To lastRow
        If Trim$(CStr(ws.Cells(r, "B").Value2)) = md Then
            ' 「計」行ではない想定（Bは通常空だが念のため）
            IR_FindBlockStart = r
            Exit Function
        End If
    Next r
End Function

Private Function IR_FindTotalRow(ByVal ws As Worksheet, ByVal startRow As Long, ByVal md As String) As Long
    Dim lastRow As Long
    lastRow = LastUsedRowValues_NoTemplate(ws, "A", "H")
    If lastRow < startRow Then Exit Function

    Dim r As Long
    For r = startRow To lastRow
        If Trim$(CStr(ws.Cells(r, "G").Value2)) = "計" Then
            IR_FindTotalRow = r
            Exit Function
        End If
        ' 次の日付に入ったら打ち切り（計が無いケース）
        If r > startRow Then
            Dim b As String: b = Trim$(CStr(ws.Cells(r, "B").Value2))
            If IR_LooksLikeMD(b) Then
                If b <> md Then Exit Function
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
        Dim b As String: b = Trim$(CStr(ws.Cells(r, "B").Value2))
        If IR_LooksLikeMD(b) And b <> md Then
            ins = r
            Exit For
        End If
    Next r

    ws.rows(ins).Resize(3).Insert Shift:=xlShiftDown
    ws.Cells(ins + 1, "G").Value = "計"
    ws.Cells(ins + 1, "H").Formula = "=SUM(H" & startRow & ":H" & (ins) & ")"

    IR_EnsureTotalRow = ins + 1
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
        md = Trim$(CStr(ws.Cells(r, "B").Value2))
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
    Dim i As Long, ch As String, code As Long, out As String
    out = ""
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
            out = out & ch
        End If
    Next i

    IR_CompanyKey = Trim$(out)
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

' ★新規日付ブロック作成時にできる「日付だけ入った先頭行」を判定
'   （B=md かつ D/E/F/G/H が空 ならプレースホルダ扱い）
Private Function IR_IsDatePlaceholderRow(ByVal ws As Worksheet, ByVal r As Long, ByVal md As String) As Boolean
    If Trim$(CStr(ws.Cells(r, "B").Value2)) <> md Then Exit Function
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
    ' 11月/12月運用で「月が小さい=翌年」扱い
    If Month(baseDate) >= 11 Then
        If m < Month(baseDate) Then y = y + 1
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
    pDate = CDate(a((first + last) \ 2, 2))
    pKey = CStr(a((first + last) \ 2, 8))

    Do While i <= j
        Do While IR_CompareRec(a, i, pDate, pKey) < 0
            i = i + 1
        Loop
        Do While IR_CompareRec(a, j, pDate, pKey) > 0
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

Private Function IR_CompareRec(ByRef a() As Variant, ByVal idx As Long, ByVal pDate As Date, ByVal pKey As String) As Long
    Dim d As Date: d = CDate(a(idx, 2))
    If d < pDate Then
        IR_CompareRec = -1
        Exit Function
    ElseIf d > pDate Then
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
    For c = 1 To 8
        Dim t As Variant
        t = a(i, c)
        a(i, c) = a(j, c)
        a(j, c) = t
    Next c
End Sub

'--- 行が見た目上「何か入っている」か（結合セルも考慮）
' 見た目(Text)で「何か表示されている」行か判定（結合セルも考慮）
Private Function RowHasVisibleValue_v6(ByVal ws As Worksheet, ByVal r As Long, ByVal cFirst As Long, ByVal cLast As Long) As Boolean
    Dim c As Long
    For c = cFirst To cLast
        Dim cell As Range: Set cell = ws.Cells(r, c)

        ' ★Value2ではなくText（表示）を見る
        If Len(Trim$(CStr(cell.text))) > 0 Then
            RowHasVisibleValue_v6 = True
            Exit Function
        End If

        If cell.MergeCells Then
            Dim tl As Range: Set tl = cell.MergeArea.Cells(1, 1)
            If Len(Trim$(CStr(tl.text))) > 0 Then
                RowHasVisibleValue_v6 = True
                Exit Function
            End If
        End If
    Next c
    RowHasVisibleValue_v6 = False
End Function



'--- 最終行検出
Private Function LastUsedRowAny_v6(ByVal ws As Worksheet, ByVal firstCol As String, ByVal lastCol As String) As Long
    Dim f As Range
    On Error Resume Next
    Set f = ws.Range(firstCol & ":" & lastCol).Find(What:="*", LookIn:=xlFormulas, LookAt:=xlPart, _
                                                    SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If f Is Nothing Then
        LastUsedRowAny_v6 = 0
    Else
        LastUsedRowAny_v6 = f.row
    End If
End Function

Private Function LastUsedRowValues_NoTemplate(ByVal ws As Worksheet, ByVal colFirst As String, ByVal colLast As String) As Long
    Dim rng As Range: Set rng = ws.Range(colFirst & ":" & colLast)
    Dim f As Range
    Set f = rng.Find(What:="*", After:=rng.Cells(1, 1), LookIn:=xlValues, LookAt:=xlPart, _
                     SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    If f Is Nothing Then LastUsedRowValues_NoTemplate = 0 Else LastUsedRowValues_NoTemplate = f.row
End Function



'--- 会社名キー：英数字（半角/全角）を無視して比較
Private Function CompanyKey_TextOnly_v6(ByVal s As String) As String
    s = Trim$(s)
    s = Replace(s, " ", "")
    s = Replace(s, ChrW(&H3000), "")

    Dim i As Long, ch As String, code As Long, out As String
    out = ""
    For i = 1 To Len(s)
        ch = mid$(s, i, 1)
        code = AscW(ch): If code < 0 Then code = code + 65536
        If IsAlnumHalfOrFull_v6(code) Then
            'skip
        Else
            out = out & ch
        End If
    Next i
    CompanyKey_TextOnly_v6 = out
End Function

Private Function IsAlnumHalfOrFull_v6(ByVal code As Long) As Boolean
    If (code >= 48 And code <= 57) Or (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Then
        IsAlnumHalfOrFull_v6 = True: Exit Function
    End If
    If (code >= &HFF10 And code <= &HFF19) Or (code >= &HFF21 And code <= &HFF3A) Or (code >= &HFF41 And code <= &HFF5A) Then
        IsAlnumHalfOrFull_v6 = True: Exit Function
    End If
    IsAlnumHalfOrFull_v6 = False
End Function



' 会社名比較用キー：英字・数字（半角/全角）を無視し、それ以外の文字だけで比較
Private Function CompanyKey_TextOnly(ByVal s As String) As String
    s = Trim$(s)
    s = Replace(s, " ", "")
    s = Replace(s, ChrW(&H3000), "") ' 全角スペース

    Dim i As Long, ch As String
    Dim code As Long
    Dim out As String: out = ""

    For i = 1 To Len(s)
        ch = mid$(s, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536 ' AscWが負になる環境対策

        If IsAlnumHalfOrFull(code) Then
            ' 英数字は無視
        Else
            out = out & ch
        End If
    Next i

    CompanyKey_TextOnly = out
End Function

' 半角/全角の英数字か判定
Private Function IsAlnumHalfOrFull(ByVal code As Long) As Boolean
    ' 半角 0-9 A-Z a-z
    If (code >= 48 And code <= 57) _
       Or (code >= 65 And code <= 90) _
       Or (code >= 97 And code <= 122) Then
        IsAlnumHalfOrFull = True
        Exit Function
    End If

    ' 全角 ０-９ Ａ-Ｚ ａ-ｚ
    If (code >= &HFF10 And code <= &HFF19) _
       Or (code >= &HFF21 And code <= &HFF3A) _
       Or (code >= &HFF41 And code <= &HFF5A) Then
        IsAlnumHalfOrFull = True
        Exit Function
    End If

    IsAlnumHalfOrFull = False
End Function







' 表の最後に外枠（下線＋左右）を付ける
Public Sub CloseTableFrameAtEnd(ByVal ws As Worksheet, ByVal startRow As Long, _
                                Optional ByVal firstCol As String = "A", Optional ByVal lastCol As String = "H")
    Dim lastRow As Long
    lastRow = LastUsedRowAny(ws, firstCol, lastCol)
    If lastRow < startRow Then Exit Sub

    Dim rngAll As Range
    Set rngAll = ws.Range(firstCol & startRow & ":" & lastCol & lastRow)

    ' 左右の外枠
    With rngAll.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .weight = xlMedium
    End With
    With rngAll.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .weight = xlMedium
    End With

    ' 最終行の下枠（表を閉じる）
    With ws.Range(firstCol & lastRow & ":" & lastCol & lastRow).Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .weight = xlMedium
    End With
End Sub

' 5行目～最終行を「外枠＝細線」で囲う（内側の罫線は変更しない）
Public Sub ApplyThinFrameFromRow5ToEnd(ByVal ws As Worksheet, _
                                      Optional ByVal startRow As Long = 5, _
                                      Optional ByVal firstCol As String = "A", _
                                      Optional ByVal lastCol As String = "H")
    Dim lastRow As Long
    lastRow = LastUsedRowAny(ws, firstCol, lastCol) ' 既に入っている関数を使用
    If lastRow < startRow Then Exit Sub

    Dim rng As Range
    Set rng = ws.Range(firstCol & startRow & ":" & lastCol & lastRow)

    With rng.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .weight = xlThin
    End With
    With rng.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .weight = xlThin
    End With
    With rng.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .weight = xlThin
    End With
    With rng.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .weight = xlThin
    End With
End Sub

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

    '--- 左外枠（テンプレの左罫線） ※ lastRow → endRowFinal
    CopyBorderStyle ws.Cells(templateRow, cFirst).Borders(xlEdgeLeft), _
                    ws.Range(ws.Cells(startRow, cFirst), ws.Cells(endRowFinal, cFirst)).Borders(xlEdgeLeft)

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
