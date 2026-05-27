Attribute VB_Name = "AttendanceMacros"
' ============================================================
' Module: AttendanceMacros (VBA版 / Excel .xlsm 用)
' A型事業所 出勤簿 自動化マクロ集
'
' マクロ一覧:
'   1. CreateMonthlySheet  - 月次ロールオーバー（翌月シート自動生成）
'   2. ExportSharoushiPDF  - 社労士サマリ PDF 出力
'   3. ProtectAllSheets    - 全月次シート保護（入力セル以外）
'   4. UnprotectAllSheets  - 全月次シート保護解除
'   5. RecalcAll           - 全シート再計算
'   6. ShowMacroMenu       - マクロメニュー（README ボタン用）
'
' インポート方法:
'   Excel で .xlsm を開く -> Alt+F11 -> ファイル -> ファイルのインポート
'   -> 本ファイル (AttendanceMacrosVBA.bas) を選択 -> 上書き保存
' ============================================================

Option Explicit

' --- レイアウト定数（build_phase2.py と一致） ---
Const MAX_USERS     As Long = 20
Const NUM_EMPLOYEES As Long = 5
Const NUM_PEOPLE    As Long = 25
Const BLOCK_SIZE    As Long = 37
Const FIRST_BLOCK_ROW As Long = 17  ' 1-indexed

' ============================================================
' ユーティリティ関数
' ============================================================

' 指定年月の日数を返す
Function DaysInMonth(nYear As Long, nMonth As Long) As Long
    If nMonth = 12 Then
        DaysInMonth = 31
    Else
        DaysInMonth = Day(DateSerial(nYear, nMonth + 1, 1) - 1)
    End If
End Function

' シート名が月次シート (YYYY-MM) かどうか判定
Function IsMonthlySheet(sName As String) As Boolean
    IsMonthlySheet = False
    If Len(sName) <> 7 Then Exit Function
    If Mid(sName, 5, 1) <> "-" Then Exit Function
    On Error GoTo NotNumeric
    Dim y As Long, m As Long
    y = CLng(Left(sName, 4))
    m = CLng(Right(sName, 2))
    If m >= 1 And m <= 12 And y >= 2000 And y <= 2100 Then
        IsMonthlySheet = True
    End If
    Exit Function
NotNumeric:
    IsMonthlySheet = False
End Function

' 最後の月次シート名を取得
Function GetLastMonthlySheet() As String
    Dim sLast As String
    sLast = ""
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If IsMonthlySheet(ws.Name) Then
            If ws.Name > sLast Then sLast = ws.Name
        End If
    Next ws
    GetLastMonthlySheet = sLast
End Function

' 31日あるソースシートを探す（なければ最長月）
Function FindSourceSheet31() As String
    Dim sBest As String
    Dim nBestDays As Long
    sBest = ""
    nBestDays = 0
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If IsMonthlySheet(ws.Name) Then
            Dim y As Long, m As Long, d As Long
            y = CLng(Left(ws.Name, 4))
            m = CLng(Right(ws.Name, 2))
            d = DaysInMonth(y, m)
            If d > nBestDays Then
                nBestDays = d
                sBest = ws.Name
            End If
            If d = 31 Then
                FindSourceSheet31 = ws.Name
                Exit Function
            End If
        End If
    Next ws
    FindSourceSheet31 = sBest
End Function

' ============================================================
' マクロ 1: 月次ロールオーバー
' ============================================================
Sub CreateMonthlySheet()
    ' --- 次の月を自動検出 ---
    Dim sLast As String
    sLast = GetLastMonthlySheet()
    If sLast = "" Then
        MsgBox "月次シートが見つかりません。" & vbCrLf & _
               "先に月次シートを1つ以上作成してください。", vbCritical, "エラー"
        Exit Sub
    End If

    Dim nLastYear As Long, nLastMonth As Long
    nLastYear = CLng(Left(sLast, 4))
    nLastMonth = CLng(Right(sLast, 2))

    ' 翌月計算
    Dim nNewYear As Long, nNewMonth As Long
    nNewMonth = nLastMonth + 1
    nNewYear = nLastYear
    If nNewMonth > 12 Then
        nNewMonth = 1
        nNewYear = nNewYear + 1
    End If
    Dim sNewName As String
    sNewName = nNewYear & "-" & Format(nNewMonth, "00")

    ' --- ユーザー確認ダイアログ ---
    Dim sInput As String
    sInput = InputBox( _
        "作成する月次シート名を入力してください。" & vbCrLf & _
        "（YYYY-MM 形式、例: " & sNewName & "）" & vbCrLf & vbCrLf & _
        "※ 既存の月次シートをコピーして作成します。", _
        "月次ロールオーバー", sNewName)

    If sInput = "" Then Exit Sub

    If Not IsMonthlySheet(sInput) Then
        MsgBox "形式が正しくありません。YYYY-MM で入力してください。", vbExclamation, "入力エラー"
        Exit Sub
    End If
    sNewName = sInput
    nNewYear = CLng(Left(sNewName, 4))
    nNewMonth = CLng(Right(sNewName, 2))

    ' 既存チェック
    Dim wsCheck As Worksheet
    On Error Resume Next
    Set wsCheck = ThisWorkbook.Worksheets(sNewName)
    On Error GoTo 0
    If Not wsCheck Is Nothing Then
        MsgBox sNewName & " は既に存在します。", vbExclamation, "中止"
        Exit Sub
    End If

    ' --- 31日ソースシートを探す ---
    Dim sSource As String
    sSource = FindSourceSheet31()
    Dim nSourceYear As Long, nSourceMonth As Long
    nSourceYear = CLng(Left(sSource, 4))
    nSourceMonth = CLng(Right(sSource, 2))
    Dim nDaysSource As Long
    nDaysSource = DaysInMonth(nSourceYear, nSourceMonth)
    Dim nDaysNew As Long
    nDaysNew = DaysInMonth(nNewYear, nNewMonth)

    ' --- シートコピー（ブックの末尾に追加）---
    ThisWorkbook.Worksheets(sSource).Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    Dim wsNew As Worksheet
    Set wsNew = ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    wsNew.Name = sNewName

    ' --- J1: 隠し日付セルを更新 ---
    ' J1 = セル(1, 10) 1-indexed
    Dim dateCell As Range
    Set dateCell = wsNew.Cells(1, 10)  ' J1
    dateCell.Value = DateSerial(nNewYear, nNewMonth, 1)
    dateCell.NumberFormat = "yyyy/mm/dd"

    ' --- A1: タイトル更新 ---
    wsNew.Cells(1, 1).Value = nNewYear & "年" & Format(nNewMonth, "00") & "月 出勤簿"

    ' --- 各利用者・社員ブロックを処理（25名）---
    Dim u As Long
    For u = 0 To NUM_PEOPLE - 1
        ' 1-indexed ブロック開始行
        Dim nBlockRow1 As Long
        nBlockRow1 = FIRST_BLOCK_ROW + u * BLOCK_SIZE  ' 1-indexed

        ' (1) 入力セルクリア
        Dim d As Long
        For d = 1 To nDaysSource
            Dim nDayRow1 As Long
            nDayRow1 = nBlockRow1 + 1 + d  ' 1-indexed（ヘッダ行+日番号行）

            ' D列 (出社), E列 (退社), H列 (通所), N列 (時間単位有給)
            wsNew.Cells(nDayRow1, 4).ClearContents   ' D
            wsNew.Cells(nDayRow1, 5).ClearContents   ' E
            wsNew.Cells(nDayRow1, 8).ClearContents   ' H
            wsNew.Cells(nDayRow1, 14).ClearContents  ' N
        Next d

        ' (1b) 利用料請求フラグ (M列=13) を「自動」にリセット（利用者のみ）
        If u < MAX_USERS Then
            Dim nFlagRow1 As Long
            nFlagRow1 = nBlockRow1 + 16  ' 1-indexed
            wsNew.Cells(nFlagRow1, 13).Value = "自動"
        End If

        ' (2) 日数差分: 新月のほうが短い場合 -> 余分な日をグレーアウト
        If nDaysNew < nDaysSource Then
            Dim dGray As Long
            For dGray = nDaysNew + 1 To nDaysSource
                Call GrayOutDay(wsNew, nBlockRow1, dGray)
            Next dGray
        End If

        ' (3) 日数差分: 新月のほうが長い場合 -> グレー行を有効化
        If nDaysNew > nDaysSource Then
            Dim dAct As Long
            For dAct = nDaysSource + 1 To nDaysNew
                Call ActivateDay(wsNew, nBlockRow1, dAct, u + 5)
            Next dAct
        End If

        ' (4) 日数が変わった場合のみサマリ数式を更新
        If nDaysNew <> nDaysSource Then
            Call UpdateSummaryFormulas(wsNew, nBlockRow1, nDaysNew, u + 5)
        End If
    Next u

    MsgBox sNewName & " を作成しました。" & vbCrLf & vbCrLf & _
           "日数: " & nDaysNew & "日" & vbCrLf & _
           "ソース: " & sSource, vbInformation, "月次ロールオーバー完了"
End Sub


' 日次行をグレーアウト（無効化）
' nBlockRow1: 1-indexed ブロック開始行, nDay: 1-31
Sub GrayOutDay(ws As Worksheet, nBlockRow1 As Long, nDay As Long)
    Dim nRow1 As Long
    nRow1 = nBlockRow1 + 1 + nDay  ' 1-indexed

    Dim c As Long
    For c = 1 To 8  ' A-H (1-indexed)
        With ws.Cells(nRow1, c)
            .ClearContents
            .Interior.Color = RGB(217, 217, 217)  ' #D9D9D9
        End With
    Next c

    ' N列 (14)
    With ws.Cells(nRow1, 14)
        .ClearContents
        .Interior.Color = RGB(217, 217, 217)
    End With
End Sub


' 日次行を有効化（グレー解除 + 数式セット）
' nBlockRow1: 1-indexed ブロック開始行, nDay: 1-31, nMasterRow: マスタ行番号(1-indexed)
Sub ActivateDay(ws As Worksheet, nBlockRow1 As Long, nDay As Long, nMasterRow As Long)
    Dim nRow1 As Long
    nRow1 = nBlockRow1 + 1 + nDay  ' 1-indexed

    ' グレー解除
    Dim c As Long
    For c = 1 To 8
        ws.Cells(nRow1, c).Interior.ColorIndex = xlNone
    Next c

    ' A列: 日番号
    With ws.Cells(nRow1, 1)
        .Value = nDay
        .HorizontalAlignment = xlCenter
    End With

    ' B列: 曜日 (VBA では , 区切り)
    ws.Cells(nRow1, 2).Formula = _
        "=TEXT(DATE(YEAR($J$1),MONTH($J$1)," & nDay & "),""aaa"")"
    ws.Cells(nRow1, 2).HorizontalAlignment = xlCenter

    ' C列: カレンダー区分
    ws.Cells(nRow1, 3).Formula = _
        "=IFERROR(INDEX(年度カレンダーマスタ!C:C," & _
        "MATCH(DATE(YEAR($J$1),MONTH($J$1)," & nDay & "),年度カレンダーマスタ!A:A,0)),"""")"

    ' D列: 出社（入力セル）- 書式のみ
    With ws.Cells(nRow1, 4)
        .Interior.Color = RGB(255, 242, 204)
        .NumberFormat = "h:mm"
    End With

    ' E列: 退社（入力セル）- 書式のみ
    With ws.Cells(nRow1, 5)
        .Interior.Color = RGB(255, 242, 204)
        .NumberFormat = "h:mm"
    End With

    ' F列・G列: 直前の有効行からコピー（相対参照が自動調整される）
    Dim srcRow1 As Long
    srcRow1 = nRow1 - 1
    ws.Range(ws.Cells(srcRow1, 6), ws.Cells(srcRow1, 8)).Copy _
        Destination:=ws.Cells(nRow1, 6)

    ' F, G の背景色を計算セル色に
    ws.Cells(nRow1, 6).Interior.Color = RGB(231, 230, 230)
    ws.Cells(nRow1, 7).Interior.Color = RGB(231, 230, 230)
    ' H列: 入力セル色
    ws.Cells(nRow1, 8).Interior.Color = RGB(255, 242, 204)

    ' N列 (時間単位有給): 入力セル色 + 数値書式
    With ws.Cells(nRow1, 14)
        .Interior.Color = RGB(255, 242, 204)
        .NumberFormat = "0.0"
        .Interior.ColorIndex = xlNone
        .Interior.Color = RGB(255, 242, 204)
    End With
End Sub


' サマリ数式を更新
' nBlockRow1: 1-indexed ブロック開始行, nDays: 当月日数, nMasterRow: マスタ行番号
Sub UpdateSummaryFormulas(ws As Worksheet, nBlockRow1 As Long, nDays As Long, nMasterRow As Long)
    ' 日次データ範囲 (1-indexed)
    Dim nFirst1 As Long, nLast1 As Long
    nFirst1 = nBlockRow1 + 2 + 1       ' ヘッダ行スキップ + 1日目
    nLast1 = nBlockRow1 + 2 + nDays    ' 最終日

    ' K列 (11) のサマリ行 (1-indexed)
    Dim nK_Attend As Long  : nK_Attend = nBlockRow1 + 2   ' 出勤日数
    Dim nK_Absent As Long  : nK_Absent = nBlockRow1 + 3   ' 欠勤日数
    Dim nK_Leave  As Long  : nK_Leave  = nBlockRow1 + 4   ' 有給日数
    Dim nK_Hours  As Long  : nK_Hours  = nBlockRow1 + 5   ' 総労働時間
    Dim nK_HLeave As Long  : nK_HLeave = nBlockRow1 + 6   ' 時間単位有給合計
    Dim nK_HBreak As Long  : nK_HBreak = nBlockRow1 + 7   ' 時間単位有給内訳

    ' 出勤日数
    ws.Cells(nK_Attend, 11).Formula = _
        "=COUNTIF(G" & nFirst1 & ":G" & nLast1 & ","">"&"0"")"

    ' 欠勤日数
    ws.Cells(nK_Absent, 11).Formula = _
        "=COUNTIF(D" & nFirst1 & ":D" & nLast1 & ",""欠"")"

    ' 有給日数
    ws.Cells(nK_Leave, 11).Formula = _
        "=COUNTIF(D" & nFirst1 & ":D" & nLast1 & ",""有"")"

    ' 総労働時間
    ws.Cells(nK_Hours, 11).Formula = _
        "=SUM(G" & nFirst1 & ":G" & nLast1 & ")"

    ' 時間単位有給合計
    ws.Cells(nK_HLeave, 11).Formula = _
        "=SUM(N" & nFirst1 & ":N" & nLast1 & ")"

    ' 時間単位有給内訳 (TEXTJOIN)
    Dim sBreak As String
    sBreak = "=TEXTJOIN(""、"",TRUE"
    Dim dr As Long
    For dr = nFirst1 To nLast1
        sBreak = sBreak & ",IF(N" & dr & ">0,A" & dr & "&""日""&N" & dr & "&""時間有休"","""")"
    Next dr
    sBreak = sBreak & ")"
    ws.Cells(nK_HBreak, 11).Formula = sBreak

    ' -- 社員専用: 残業計算数式（nMasterRow >= 25 は社員ブロック）--
    If nMasterRow >= 25 Then
        Dim sContractRef As String
        sContractRef = "INDEX(利用者マスタ!K:K," & nMasterRow & ")"

        ' r+8: 残業時間合計
        Dim nK_OtTotal As Long
        nK_OtTotal = nBlockRow1 + 8
        Dim sOtTotal As String
        sOtTotal = "=SUMPRODUCT(" & _
                   "(G" & nFirst1 & ":G" & nLast1 & "-" & sContractRef & "/24)" & _
                   "*((G" & nFirst1 & ":G" & nLast1 & "-" & sContractRef & "/24)>0))"
        ws.Cells(nK_OtTotal, 11).Formula = sOtTotal

        ' r+9: 残業内訳テキスト
        Dim nK_OtBreak As Long
        nK_OtBreak = nBlockRow1 + 9
        Dim sOtBreak As String
        sOtBreak = "=TEXTJOIN("""",TRUE"
        Dim dr2 As Long
        For dr2 = nFirst1 To nLast1
            Dim sOt As String
            sOt = "MAX(0,G" & dr2 & "-" & sContractRef & "/24)"
            sOtBreak = sOtBreak & ",IF(" & sOt & ">0," & _
                       "A" & dr2 & "&""日""" & _
                       "&TEXT(" & sOt & "*24,""0.#"")&""時間"","""")"
        Next dr2
        Dim nOtTotalRow1 As Long
        nOtTotalRow1 = nK_OtTotal  ' 1-indexed
        sOtBreak = sOtBreak & ")&IF(K" & nOtTotalRow1 & ">0," & _
                   """残業(残業合計""&TEXT(K" & nOtTotalRow1 & "*24,""0.#"")&""時間)"","""")"
        ws.Cells(nK_OtBreak, 11).Formula = sOtBreak
    End If
End Sub


' ============================================================
' マクロ 2: 社労士サマリ PDF 出力
' ============================================================
Sub ExportSharoushiPDF()
    Dim wb As Workbook
    Set wb = ThisWorkbook

    If Not SheetExists("社労士サマリ") Then
        MsgBox "「社労士サマリ」シートが見つかりません。", vbCritical, "エラー"
        Exit Sub
    End If

    Dim ws As Worksheet
    Set ws = wb.Worksheets("社労士サマリ")

    ' B2 セルから月を取得
    Dim sMonth As String
    sMonth = ws.Cells(2, 2).Value
    If sMonth = "" Then sMonth = Format(Now(), "YYYY-MM")

    ' ブックと同じフォルダに保存
    Dim sDir As String
    sDir = wb.Path
    If sDir = "" Then
        MsgBox "先にファイルを保存してください。", vbCritical, "エラー"
        Exit Sub
    End If

    Dim sSavePath As String
    sSavePath = sDir & "\" & "社労士サマリ_" & sMonth & ".pdf"

    ' 社労士サマリシートのみ PDF 出力
    ws.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=sSavePath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=False, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=False

    MsgBox "PDF を出力しました。" & vbCrLf & vbCrLf & sSavePath, vbInformation, "PDF 出力完了"
End Sub


' ============================================================
' マクロ 3: シート保護（入力セル以外をロック）
' ============================================================
Sub ProtectAllSheets()
    Dim sPass As String
    sPass = InputBox( _
        "シート保護パスワードを入力してください。" & vbCrLf & _
        "（空欄でパスワードなし保護）", _
        "シート保護", "")

    Dim nCount As Long
    nCount = 0
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If IsMonthlySheet(ws.Name) Then
            ' 既に保護されていたら一旦解除
            If ws.ProtectContents Then
                ws.Unprotect Password:=sPass
            End If

            ' 全セルをロック
            ws.Cells.Locked = True

            ' 入力セルのアンロック（25名分）
            Dim u As Long
            For u = 0 To NUM_PEOPLE - 1
                Dim nBlockRow1 As Long
                nBlockRow1 = FIRST_BLOCK_ROW + u * BLOCK_SIZE  ' 1-indexed

                Dim d As Long
                For d = 1 To 31
                    Dim nDayRow1 As Long
                    nDayRow1 = nBlockRow1 + 1 + d

                    ws.Cells(nDayRow1, 4).Locked = False   ' D (出社)
                    ws.Cells(nDayRow1, 5).Locked = False   ' E (退社)
                    ws.Cells(nDayRow1, 8).Locked = False   ' H (通所)
                    ws.Cells(nDayRow1, 14).Locked = False  ' N (時間単位有給)
                Next d

                ' M列 (利用料請求フラグ) - 利用者のみ
                If u < MAX_USERS Then
                    Dim nFlagRow1 As Long
                    nFlagRow1 = nBlockRow1 + 16
                    ws.Cells(nFlagRow1, 13).Locked = False
                End If
            Next u

            ' シート保護を有効化
            ws.Protect Password:=sPass, _
                        DrawingObjects:=True, _
                        Contents:=True, _
                        Scenarios:=True, _
                        UserInterfaceOnly:=False
            nCount = nCount + 1
        End If
    Next ws

    MsgBox nCount & " 枚の月次シートを保護しました。" & vbCrLf & _
           "入力可能: D列（出社）・E列（退社）・H列（通所）・N列（時間単位有給）・M列（利用料請求）", _
           vbInformation, "シート保護完了"
End Sub


' ============================================================
' マクロ 4: 全月次シートの保護解除
' ============================================================
Sub UnprotectAllSheets()
    Dim sPass As String
    sPass = InputBox("シート保護パスワードを入力してください。", "シート保護解除", "")

    Dim nCount As Long
    nCount = 0
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If IsMonthlySheet(ws.Name) And ws.ProtectContents Then
            On Error Resume Next
            ws.Unprotect Password:=sPass
            If Not ws.ProtectContents Then
                nCount = nCount + 1
            End If
            On Error GoTo 0
        End If
    Next ws

    If nCount > 0 Then
        MsgBox nCount & " 枚のシートの保護を解除しました。", vbInformation, "保護解除完了"
    Else
        MsgBox "保護解除対象がないか、パスワードが一致しません。", vbExclamation, "保護解除"
    End If
End Sub


' ============================================================
' マクロ 5: 全シート再計算
' ============================================================
Sub RecalcAll()
    Application.CalculateFullRebuild
    MsgBox "全シートの再計算が完了しました。", vbInformation, "再計算完了"
End Sub


' ============================================================
' ボタンメニュー（README シートのボタンから呼び出す用）
' ============================================================
Sub ShowMacroMenu()
    Dim sMsg As String
    sMsg = "実行するマクロを選択してください:" & vbCrLf & vbCrLf & _
           "1: 月次ロールオーバー（翌月シート作成）" & vbCrLf & _
           "2: 社労士サマリ PDF 出力" & vbCrLf & _
           "3: シート保護（入力セル以外をロック）" & vbCrLf & _
           "4: シート保護解除" & vbCrLf & _
           "5: 全シート再計算" & vbCrLf & vbCrLf & _
           "番号を入力:"

    Dim sChoice As String
    sChoice = InputBox(sMsg, "マクロメニュー", "1")

    Select Case sChoice
        Case "1": Call CreateMonthlySheet
        Case "2": Call ExportSharoushiPDF
        Case "3": Call ProtectAllSheets
        Case "4": Call UnprotectAllSheets
        Case "5": Call RecalcAll
        Case Else
            If sChoice <> "" Then
                MsgBox "無効な選択です。", vbExclamation, "エラー"
            End If
    End Select
End Sub


' ============================================================
' 内部ヘルパー
' ============================================================

' シートの存在確認
Function SheetExists(sName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sName)
    On Error GoTo 0
    SheetExists = Not (ws Is Nothing)
End Function
