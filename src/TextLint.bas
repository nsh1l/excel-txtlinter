Attribute VB_Name = "TextLint"
Option Explicit

' Excel文字Lintアドイン
' セル内テキストの表記ゆれ（全角/半角・半角カナ・スペース・記号など）を検出し、
' 結果シートで確認してから適用する。
'
' このファイルはUTF-8で管理する。Excelへインポートする際は build/build.ps1 が
' Shift_JISへ変換してから取り込む（そのままインポートすると日本語が文字化けする）。
' ルール仕様は tests/rules.py（参照実装）と tests/cases.json を正とする。

Private Const REPORT_SHEET As String = "_TextLint結果"
Private Const SETTINGS_SHEET As String = "設定"
Private Const MAX_CELLS As Long = 100000
Private Const MAX_FINDINGS As Long = 50000

Public Type LintConfig
    FullwidthToHalfwidth As Boolean
    HalfwidthKanaToFullwidth As Boolean
    NormalizeSpaces As Boolean
    UnifySymbols As Boolean
    WaveDashToFullwidth As Boolean
    RemoveInvisible As Boolean
    TrimLines As Boolean
End Type

' ============================================================
' リボンコールバック（customUI.xml から呼ばれる）
' ============================================================

Public Sub OnTextLintCheck(ByVal control As Object)
    TextLintCheck
End Sub

Public Sub OnTextLintApply(ByVal control As Object)
    TextLintApply
End Sub

Public Sub OnTextLintSettings(ByVal control As Object)
    TextLintSettings
End Sub

' ============================================================
' チェック
' ============================================================

Public Sub TextLintCheck()
    Dim ws As Worksheet
    Dim target As Range
    Dim cfg As LintConfig
    Dim findings As Collection
    Dim checkedCount As Long
    Dim truncated As Boolean

    If ActiveWorkbook Is Nothing Then
        MsgBox "ブックが開かれていません。", vbExclamation, "文字Lint"
        Exit Sub
    End If
    Set ws = ActiveSheet
    If ws.Name = REPORT_SHEET Then
        MsgBox "結果シート自体はチェック対象にできません。対象シートを選んでから実行してください。", _
               vbExclamation, "文字Lint"
        Exit Sub
    End If

    cfg = LoadConfig()
    Set target = TargetRange(ws)
    Set findings = New Collection

    Application.ScreenUpdating = False
    On Error GoTo CleanUp
    ScanRange target, ws, cfg, findings, checkedCount, truncated
    WriteReport ActiveWorkbook, findings
    Application.ScreenUpdating = True
    On Error GoTo 0

    Dim msg As String
    msg = "チェック対象 " & Format$(checkedCount, "#,##0") & " セル中、" & _
          Format$(findings.Count, "#,##0") & " 件の修正候補が見つかりました。"
    If truncated Then msg = msg & vbCrLf & "※上限に達したため途中で打ち切りました。"
    If findings.Count > 0 Then
        msg = msg & vbCrLf & "「" & REPORT_SHEET & "」シートで内容を確認し、" & _
              "適用する行に○が付いていることを確かめてから「結果を適用」を実行してください。"
    End If
    MsgBox msg, vbInformation, "文字Lint"
    Exit Sub

CleanUp:
    Application.ScreenUpdating = True
    MsgBox "チェック中にエラーが発生しました: " & Err.Description, vbCritical, "文字Lint"
End Sub

Private Function TargetRange(ByVal ws As Worksheet) As Range
    ' 単一セル選択（または範囲以外を選択中）のときはシート全体の使用範囲を対象にする
    If TypeName(Selection) = "Range" Then
        If Selection.Cells.CountLarge > 1 Then
            Set TargetRange = Selection
            Exit Function
        End If
    End If
    Set TargetRange = ws.UsedRange
End Function

Private Sub ScanRange(ByVal target As Range, ByVal ws As Worksheet, _
                      ByRef cfg As LintConfig, ByVal findings As Collection, _
                      ByRef checkedCount As Long, ByRef truncated As Boolean)
    Dim area As Range
    Dim cell As Range
    Dim before As String
    Dim after As String
    Dim applied As String
    Dim row As Variant

    For Each area In target.Areas
        For Each cell In area.Cells
            checkedCount = checkedCount + 1
            If checkedCount > MAX_CELLS Or findings.Count >= MAX_FINDINGS Then
                truncated = True
                Exit Sub
            End If
            If Not cell.HasFormula Then
                If VarType(cell.Value) = vbString Then
                    before = CStr(cell.Value)
                    If Len(before) > 0 Then
                        after = NormalizeText(before, cfg, applied)
                        If after <> before Then
                            row = Array(ws.Name, cell.Address(False, False), _
                                        before, after, applied)
                            findings.Add row
                        End If
                    End If
                End If
            End If
        Next cell
    Next area
End Sub

Private Sub WriteReport(ByVal wb As Workbook, ByVal findings As Collection)
    Dim ws As Worksheet
    Dim i As Long
    Dim row As Variant
    Dim headers As Variant

    On Error Resume Next
    Set ws = wb.Worksheets(REPORT_SHEET)
    On Error GoTo 0
    If Not ws Is Nothing Then
        If MsgBox("「" & REPORT_SHEET & "」シートが既にあります。上書きしますか？", _
                  vbYesNo + vbQuestion, "文字Lint") <> vbYes Then
            Err.Raise vbObjectError + 1, , "結果シートの上書きがキャンセルされました。"
        End If
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
    End If

    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = REPORT_SHEET

    headers = Array("適用", "シート", "セル", "修正前", "修正後", "適用ルール", "状態")
    For i = LBound(headers) To UBound(headers)
        ws.Cells(1, i + 1).Value = headers(i)
        ws.Cells(1, i + 1).Font.Bold = True
    Next i

    For i = 1 To findings.Count
        row = findings(i)
        ws.Cells(i + 1, 1).Value = ChrW(&H25CB) ' ○
        ws.Cells(i + 1, 2).Value = row(0)
        ws.Cells(i + 1, 3).Value = row(1)
        ' 先頭が = や + の文字列を数式として解釈させない
        ws.Cells(i + 1, 4).NumberFormat = "@"
        ws.Cells(i + 1, 4).Value = row(2)
        ws.Cells(i + 1, 5).NumberFormat = "@"
        ws.Cells(i + 1, 5).Value = row(3)
        ws.Cells(i + 1, 6).Value = row(4)
    Next i

    ws.Columns("A").ColumnWidth = 6
    ws.Columns("B").ColumnWidth = 20
    ws.Columns("C").ColumnWidth = 10
    ws.Columns("D").ColumnWidth = 50
    ws.Columns("E").ColumnWidth = 50
    ws.Columns("F").ColumnWidth = 30
    ws.Columns("G").ColumnWidth = 14
    ws.Range("A1:G1").AutoFilter
    ws.Activate
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
End Sub

' ============================================================
' 適用
' ============================================================

Public Sub TextLintApply()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim appliedCount As Long
    Dim skippedCount As Long
    Dim targetSheet As Worksheet
    Dim targetCell As Range

    If ActiveWorkbook Is Nothing Then
        MsgBox "ブックが開かれていません。", vbExclamation, "文字Lint"
        Exit Sub
    End If
    Set wb = ActiveWorkbook
    On Error Resume Next
    Set ws = wb.Worksheets(REPORT_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "「" & REPORT_SHEET & "」シートがありません。先にチェックを実行してください。", _
               vbExclamation, "文字Lint"
        Exit Sub
    End If

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "適用対象がありません。", vbInformation, "文字Lint"
        Exit Sub
    End If
    If MsgBox("「適用」が○の行を反映します。よろしいですか？", _
              vbYesNo + vbQuestion, "文字Lint") <> vbYes Then Exit Sub

    Application.ScreenUpdating = False
    On Error GoTo CleanUp
    For i = 2 To lastRow
        If IsApplyMark(CStr(ws.Cells(i, 1).Value)) Then
            Set targetSheet = Nothing
            On Error Resume Next
            Set targetSheet = wb.Worksheets(CStr(ws.Cells(i, 2).Value))
            On Error GoTo CleanUp
            If targetSheet Is Nothing Then
                ws.Cells(i, 7).Value = "スキップ（シートなし）"
                skippedCount = skippedCount + 1
            Else
                Set targetCell = targetSheet.Range(CStr(ws.Cells(i, 3).Value))
                If targetCell.HasFormula Or VarType(targetCell.Value) <> vbString Or _
                   CStr(targetCell.Value) <> CStr(ws.Cells(i, 4).Value) Then
                    ws.Cells(i, 7).Value = "スキップ（現在値が修正前と不一致）"
                    skippedCount = skippedCount + 1
                Else
                    targetCell.NumberFormat = "@"
                    targetCell.Value = CStr(ws.Cells(i, 5).Value)
                    ws.Cells(i, 7).Value = "反映済み"
                    ws.Cells(i, 1).Value = ""
                    appliedCount = appliedCount + 1
                End If
            End If
        End If
    Next i
    Application.ScreenUpdating = True
    On Error GoTo 0

    MsgBox Format$(appliedCount, "#,##0") & " 件を反映しました。" & _
           IIf(skippedCount > 0, vbCrLf & Format$(skippedCount, "#,##0") & _
               " 件はスキップしました（状態列を確認してください）。", ""), _
           vbInformation, "文字Lint"
    Exit Sub

CleanUp:
    Application.ScreenUpdating = True
    MsgBox "適用中にエラーが発生しました: " & Err.Description, vbCritical, "文字Lint"
End Sub

Private Function IsApplyMark(ByVal value As String) As Boolean
    Dim v As String
    v = Trim$(value)
    IsApplyMark = (v = ChrW(&H25CB) Or v = ChrW(&H25EF)) ' ○ または ◯
End Function

' ============================================================
' 設定
' ============================================================

Public Sub TextLintSettings()
    Dim ws As Worksheet
    Set ws = EnsureSettingsSheet()
    ws.Visible = xlSheetVisible
    ThisWorkbook.Activate
    ws.Activate
    MsgBox "B列の TRUE / FALSE でルールのオン/オフを切り替えられます。" & vbCrLf & _
           "編集後はこのシートを非表示に戻しても構いません（次回チェック時に読み込まれます）。", _
           vbInformation, "文字Lint 設定"
End Sub

' 設定シートが無ければ既定値で作成して返す（build.ps1 からも呼ぶ）
Public Function EnsureSettingsSheet() As Worksheet
    Dim ws As Worksheet
    Dim rows As Variant
    Dim i As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = SETTINGS_SHEET
        ws.Range("A1:C1").Value = Array("ルール", "有効", "説明")
        ws.Range("A1:C1").Font.Bold = True
        rows = Array( _
            Array("FullwidthToHalfwidth", True, "全角英数字・記号を半角に（カタカナは半角化しない）"), _
            Array("HalfwidthKanaToFullwidth", True, "半角カナを全角カナに（濁点・半濁点の合成含む）"), _
            Array("NormalizeSpaces", True, "全角スペースを半角に、前後スペース除去、連続スペース圧縮"), _
            Array("UnifySymbols", True, "記号ゆれ統一（波ダッシュ・ダッシュ類・￥など）"), _
            Array("WaveDashToFullwidth", True, "波ダッシュ方向 TRUE: 〜→～ / FALSE: ～→〜"), _
            Array("RemoveInvisible", True, "制御文字・ゼロ幅文字を除去"), _
            Array("TrimLines", True, "前後の改行を除去、タブをスペースに"))
        For i = LBound(rows) To UBound(rows)
            ws.Cells(i + 2, 1).Value = rows(i)(0)
            ws.Cells(i + 2, 2).Value = rows(i)(1)
            ws.Cells(i + 2, 3).Value = rows(i)(2)
        Next i
        ws.Columns("A").ColumnWidth = 32
        ws.Columns("B").ColumnWidth = 10
        ws.Columns("C").ColumnWidth = 70
        ws.Visible = xlSheetHidden
    End If
    Set EnsureSettingsSheet = ws
End Function

Private Function LoadConfig() As LintConfig
    Dim cfg As LintConfig
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim key As String
    Dim enabled As Boolean

    cfg.FullwidthToHalfwidth = True
    cfg.HalfwidthKanaToFullwidth = True
    cfg.NormalizeSpaces = True
    cfg.UnifySymbols = True
    cfg.WaveDashToFullwidth = True
    cfg.RemoveInvisible = True
    cfg.TrimLines = True

    Set ws = EnsureSettingsSheet()
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For i = 2 To lastRow
        key = Trim$(CStr(ws.Cells(i, 1).Value))
        enabled = CBool(ws.Cells(i, 2).Value)
        Select Case key
            Case "FullwidthToHalfwidth": cfg.FullwidthToHalfwidth = enabled
            Case "HalfwidthKanaToFullwidth": cfg.HalfwidthKanaToFullwidth = enabled
            Case "NormalizeSpaces": cfg.NormalizeSpaces = enabled
            Case "UnifySymbols": cfg.UnifySymbols = enabled
            Case "WaveDashToFullwidth": cfg.WaveDashToFullwidth = enabled
            Case "RemoveInvisible": cfg.RemoveInvisible = enabled
            Case "TrimLines": cfg.TrimLines = enabled
        End Select
    Next i
    LoadConfig = cfg
End Function

' ============================================================
' 変換ルール本体（純粋関数。tests/rules.py と同一仕様）
' ============================================================

Public Function NormalizeText(ByVal text As String, ByRef cfg As LintConfig, _
                              ByRef appliedRules As String) As String
    Dim result As String
    Dim i As Long
    Dim ch As String
    Dim code As Long
    Dim lastChar As String

    appliedRules = ""
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536

        ' e. 制御文字・ゼロ幅文字（改行とタブは f で扱う）
        If cfg.RemoveInvisible And IsInvisible(code) Then
            MarkRule appliedRules, "制御文字・ゼロ幅除去"
            GoTo NextChar
        End If

        ' d. 記号ゆれ統一（a より先に判定する）
        If cfg.UnifySymbols Then
            If code = &H301C And cfg.WaveDashToFullwidth Then
                result = result & ChrW(&HFF5E)
                MarkRule appliedRules, "記号統一"
                GoTo NextChar
            ElseIf code = &HFF5E And Not cfg.WaveDashToFullwidth Then
                result = result & ChrW(&H301C)
                MarkRule appliedRules, "記号統一"
                GoTo NextChar
            ElseIf code = &HFF5E And cfg.WaveDashToFullwidth Then
                result = result & ch ' a で半角化しない
                GoTo NextChar
            ElseIf code = &H2212 Or code = &H2010 Or code = &H2011 Or _
                   code = &H2013 Or code = &H2014 Then
                result = result & "-"
                MarkRule appliedRules, "記号統一"
                GoTo NextChar
            ElseIf code = &HFFE5 Then ' 全角￥ -> 半角円記号 (U+00A5)
                result = result & ChrW(&HA5)
                MarkRule appliedRules, "記号統一"
                GoTo NextChar
            End If
        End If

        ' b. 半角カナ -> 全角カナ（濁点・半濁点は直前のカナと合成）
        If cfg.HalfwidthKanaToFullwidth And code >= &HFF61 And code <= &HFF9F Then
            If (code = &HFF9E Or code = &HFF9F) And Len(result) > 0 Then
                lastChar = Right$(result, 1)
                If code = &HFF9E And DakutenOf(lastChar) <> "" Then
                    result = Left$(result, Len(result) - 1) & DakutenOf(lastChar)
                ElseIf code = &HFF9F And HandakutenOf(lastChar) <> "" Then
                    result = Left$(result, Len(result) - 1) & HandakutenOf(lastChar)
                ElseIf code = &HFF9E Then
                    result = result & ChrW(&H309B)
                Else
                    result = result & ChrW(&H309C)
                End If
            ElseIf code = &HFF9E Then
                result = result & ChrW(&H309B)
            ElseIf code = &HFF9F Then
                result = result & ChrW(&H309C)
            Else
                result = result & HalfKanaToFull(code)
            End If
            MarkRule appliedRules, "半角カナ→全角"
            GoTo NextChar
        End If

        ' a. 全角英数字・記号 -> 半角（カタカナは対象外）
        If cfg.FullwidthToHalfwidth And code >= &HFF01 And code <= &HFF5E Then
            result = result & ChrW(code - &HFEE0)
            MarkRule appliedRules, "全角→半角"
            GoTo NextChar
        End If

        ' c. 全角スペース -> 半角スペース
        If cfg.NormalizeSpaces And code = &H3000 Then
            result = result & " "
            MarkRule appliedRules, "スペース整理"
            GoTo NextChar
        End If

        result = result & ch
NextChar:
    Next i

    ' f. タブ整理・前後の改行除去 / c. 行ごとの前後スペース除去と連続スペース圧縮
    If cfg.TrimLines Or cfg.NormalizeSpaces Then
        Dim cleaned As String
        cleaned = CleanLines(result, cfg)
        If cleaned <> result Then
            If cfg.NormalizeSpaces Then
                MarkRule appliedRules, "スペース整理"
            Else
                MarkRule appliedRules, "改行・タブ整理"
            End If
        End If
        result = cleaned
    End If

    NormalizeText = result
End Function

Private Function CleanLines(ByVal text As String, ByRef cfg As LintConfig) As String
    Dim lines() As String
    Dim i As Long
    Dim first As Long
    Dim last As Long
    Dim joined As String

    text = Replace(text, vbCrLf, vbLf)
    text = Replace(text, vbCr, vbLf)
    lines = Split(text, vbLf)
    For i = LBound(lines) To UBound(lines)
        If cfg.TrimLines Then lines(i) = Replace(lines(i), vbTab, " ")
        If cfg.NormalizeSpaces Then
            Do While InStr(lines(i), "  ") > 0
                lines(i) = Replace(lines(i), "  ", " ")
            Loop
            lines(i) = Trim$(lines(i))
        ElseIf cfg.TrimLines Then
            lines(i) = Trim$(lines(i))
        End If
    Next i

    first = LBound(lines)
    last = UBound(lines)
    If cfg.TrimLines Then
        Do While first <= last And lines(first) = ""
            first = first + 1
        Loop
        Do While last >= first And lines(last) = ""
            last = last - 1
        Loop
    End If
    If last < first Then
        CleanLines = ""
        Exit Function
    End If
    For i = first To last
        If i > first Then joined = joined & vbLf
        joined = joined & lines(i)
    Next i
    CleanLines = joined
End Function

Private Function IsInvisible(ByVal code As Long) As Boolean
    IsInvisible = (code = &H200B Or code = &H200C Or code = &H200D Or _
                   code = &H2060 Or code = &HFEFF Or code = &H7F Or _
                   (code < &H20 And code <> &HA And code <> &H9 And code <> &HD))
End Function

Private Function HalfKanaToFull(ByVal code As Long) As String
    ' U+FF61 .. U+FF9D に対応する全角カナ・記号
    Const TABLE As String = _
        "。「」、・ヲァィゥェォャュョッー" & _
        "アイウエオカキクケコサシスセソタチツテトナニヌネノ" & _
        "ハヒフヘホマミムメモヤユヨラリルレロワン"
    HalfKanaToFull = Mid$(TABLE, code - &HFF61 + 1, 1)
End Function

Private Function DakutenOf(ByVal ch As String) As String
    Const FROM_CHARS As String = "カキクケコサシスセソタチツテトハヒフヘホウ"
    Const TO_CHARS As String = "ガギグゲゴザジズゼゾダヂヅデドバビブベボヴ"
    Dim pos As Long
    pos = InStr(FROM_CHARS, ch)
    If pos > 0 Then DakutenOf = Mid$(TO_CHARS, pos, 1)
End Function

Private Function HandakutenOf(ByVal ch As String) As String
    Const FROM_CHARS As String = "ハヒフヘホ"
    Const TO_CHARS As String = "パピプペポ"
    Dim pos As Long
    pos = InStr(FROM_CHARS, ch)
    If pos > 0 Then HandakutenOf = Mid$(TO_CHARS, pos, 1)
End Function

Private Sub MarkRule(ByRef appliedRules As String, ByVal ruleName As String)
    If InStr("、" & appliedRules & "、", "、" & ruleName & "、") = 0 Then
        If Len(appliedRules) > 0 Then appliedRules = appliedRules & "、"
        appliedRules = appliedRules & ruleName
    End If
End Sub
