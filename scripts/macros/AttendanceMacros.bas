' ============================================================
' Module: AttendanceMacros
' A型事業所 出勤簿 自動化マクロ集
'
' マクロ一覧:
'   1. CreateMonthlySheet  - 月次ロールオーバー（翌月シート自動生成）
'   2. ExportSharoushiPDF  - 社労士サマリ PDF 出力
'   3. ProtectAllSheets    - 全月次シート保護（入力セル以外）
'   4. UnprotectAllSheets  - 全月次シート保護解除
'   5. RecalcAll           - 全シート再計算
' ============================================================

Option Explicit

' --- レイアウト定数（build_phase2.py と一致） ---
Const MAX_USERS     As Long = 20   ' 利用者人数
Const NUM_EMPLOYEES As Long = 5    ' 社員人数 (v7.0)
Const NUM_PEOPLE    As Long = 25   ' 利用者 + 社員
Const BLOCK_SIZE    As Long = 37
Const FIRST_BLOCK_ROW As Long = 17  ' 1-indexed

' ============================================================
' ユーティリティ関数
' ============================================================

' 指定年月の日数を返す
Function DaysInMonth(nYear As Long, nMonth As Long) As Long
    ' 翌月1日の前日 = 当月末日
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
    ' 数値チェック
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
Function GetLastMonthlySheet(oDoc As Object) As String
    Dim oSheets As Object
    oSheets = oDoc.Sheets
    Dim sLast As String
    sLast = ""
    Dim i As Long
    For i = 0 To oSheets.Count - 1
        Dim sName As String
        sName = oSheets.getByIndex(i).Name
        If IsMonthlySheet(sName) Then
            If sName > sLast Then sLast = sName
        End If
    Next
    GetLastMonthlySheet = sLast
End Function

' 31日あるソースシートを探す（なければ最長月）
Function FindSourceSheet31(oDoc As Object) As String
    Dim oSheets As Object
    oSheets = oDoc.Sheets
    Dim sBest As String
    Dim nBestDays As Long
    sBest = ""
    nBestDays = 0
    Dim i As Long
    For i = 0 To oSheets.Count - 1
        Dim sName As String
        sName = oSheets.getByIndex(i).Name
        If IsMonthlySheet(sName) Then
            Dim y As Long, m As Long, d As Long
            y = CLng(Left(sName, 4))
            m = CLng(Right(sName, 2))
            d = DaysInMonth(y, m)
            If d > nBestDays Then
                nBestDays = d
                sBest = sName
            End If
            If d = 31 Then
                FindSourceSheet31 = sName
                Exit Function
            End If
        End If
    Next
    FindSourceSheet31 = sBest
End Function

' Calc日付シリアル値を返す（LibreOffice内部形式）
Function CalcDateSerial(nYear As Long, nMonth As Long, nDay As Long) As Long
    ' LibreOffice Calc は 1899-12-30 を基準(0)とする
    Dim d As Date
    d = DateSerial(nYear, nMonth, nDay)
    ' VBA/Basic の DateSerial は 1899-12-30 = 0 ではなく
    ' 1900-01-01 = 2 (Lotus互換)。Calc も同じ体系を使用。
    CalcDateSerial = CLng(d)
End Function

' ============================================================
' マクロ 1: 月次ロールオーバー
' ============================================================
Sub CreateMonthlySheet()
    Dim oDoc As Object
    Dim oSheets As Object
    oDoc = ThisComponent
    oSheets = oDoc.Sheets

    ' --- 次の月を自動検出 ---
    Dim sLast As String
    sLast = GetLastMonthlySheet(oDoc)
    If sLast = "" Then
        MsgBox "月次シートが見つかりません。" & Chr(10) & _
               "先に月次シートを1つ以上作成してください。", _
               16, "エラー"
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
        "作成する月次シート名を入力してください。" & Chr(10) & _
        "（YYYY-MM 形式、例: " & sNewName & "）" & Chr(10) & Chr(10) & _
        "※ 既存の月次シートをコピーして作成します。", _
        "月次ロールオーバー", sNewName)

    If sInput = "" Then Exit Sub  ' キャンセル

    ' 入力値の検証
    If Not IsMonthlySheet(sInput) Then
        MsgBox "形式が正しくありません。YYYY-MM で入力してください。", 48, "入力エラー"
        Exit Sub
    End If
    sNewName = sInput
    nNewYear = CLng(Left(sNewName, 4))
    nNewMonth = CLng(Right(sNewName, 2))

    ' 既存チェック
    If oSheets.hasByName(sNewName) Then
        MsgBox sNewName & " は既に存在します。", 48, "中止"
        Exit Sub
    End If

    ' --- 31日ソースシートを探す ---
    Dim sSource As String
    sSource = FindSourceSheet31(oDoc)
    Dim nSourceYear As Long, nSourceMonth As Long
    nSourceYear = CLng(Left(sSource, 4))
    nSourceMonth = CLng(Right(sSource, 2))
    Dim nDaysSource As Long
    nDaysSource = DaysInMonth(nSourceYear, nSourceMonth)
    Dim nDaysNew As Long
    nDaysNew = DaysInMonth(nNewYear, nNewMonth)

    ' --- シートコピー ---
    oSheets.copyByName(sSource, sNewName, oSheets.Count)
    Dim oNewSheet As Object
    oNewSheet = oSheets.getByName(sNewName)

    ' --- J1: 隠し日付セルを更新 ---
    Dim oDateCell As Object
    oDateCell = oNewSheet.getCellByPosition(9, 0)  ' J1 (col=9, row=0)
    ' DATE関数で設定（setFormula はセミコロン区切り）
    oDateCell.setFormula("=DATE(" & nNewYear & ";" & nNewMonth & ";1)")
    ' 数式を値に変換
    Dim dVal As Double
    dVal = oDateCell.getValue()
    oDateCell.clearContents(com.sun.star.sheet.CellFlags.FORMULA)
    oDateCell.setValue(dVal)
    oDateCell.NumberFormat = GetDateFormat(oDoc)

    ' --- A1: タイトル更新 ---
    oNewSheet.getCellByPosition(0, 0).setString( _
        nNewYear & "年" & Format(nNewMonth, "00") & "月 出勤簿")

    ' --- 各利用者・社員ブロックを処理 (v7.0: 25名) ---
    Dim u As Long
    For u = 0 To NUM_PEOPLE - 1
        Dim nBlockRow As Long
        nBlockRow = FIRST_BLOCK_ROW - 1 + u * BLOCK_SIZE  ' 0-indexed

        ' (1) 入力セルクリア (D列=3, E列=4, H列=7, N列=13)
        Dim d As Long
        For d = 1 To nDaysSource
            Dim nDayRow As Long
            nDayRow = nBlockRow + 1 + d  ' 0-indexed
            ' D列 (出社)
            oNewSheet.getCellByPosition(3, nDayRow).clearContents( _
                com.sun.star.sheet.CellFlags.VALUE + _
                com.sun.star.sheet.CellFlags.DATETIME + _
                com.sun.star.sheet.CellFlags.STRING)
            ' E列 (退社)
            oNewSheet.getCellByPosition(4, nDayRow).clearContents( _
                com.sun.star.sheet.CellFlags.VALUE + _
                com.sun.star.sheet.CellFlags.DATETIME + _
                com.sun.star.sheet.CellFlags.STRING)
            ' H列 (通所マーク)
            oNewSheet.getCellByPosition(7, nDayRow).clearContents( _
                com.sun.star.sheet.CellFlags.VALUE + _
                com.sun.star.sheet.CellFlags.DATETIME + _
                com.sun.star.sheet.CellFlags.STRING)
            ' N列 (時間単位有給) v6.0
            oNewSheet.getCellByPosition(13, nDayRow).clearContents( _
                com.sun.star.sheet.CellFlags.VALUE + _
                com.sun.star.sheet.CellFlags.DATETIME + _
                com.sun.star.sheet.CellFlags.STRING)
        Next

        ' (1b) 利用料請求フラグ (M列=12) を「自動」にリセット（利用者のみ）
        If u < MAX_USERS Then
            Dim nFlagRow As Long
            nFlagRow = nBlockRow + 16  ' 0-indexed
            oNewSheet.getCellByPosition(12, nFlagRow).setString("自動")
        End If

        ' (2) 日数差分: 新月のほうが短い場合 → 余分な日をグレーアウト
        If nDaysNew < nDaysSource Then
            Dim dGray As Long
            For dGray = nDaysNew + 1 To nDaysSource
                Call GrayOutDay(oNewSheet, nBlockRow, dGray)
            Next
        End If

        ' (3) 日数差分: 新月のほうが長い場合 → グレー行を有効化
        '     (31日ソースからコピーするため、通常ここには入らない)
        If nDaysNew > nDaysSource Then
            Dim dAct As Long
            For dAct = nDaysSource + 1 To nDaysNew
                Call ActivateDay(oNewSheet, nBlockRow, dAct, u + 5)
            Next
        End If

        ' (4) 日数が変わった場合のみサマリ範囲を更新
        '     （同じ日数ならコピー元の数式をそのまま使う）
        If nDaysNew <> nDaysSource Then
            Call UpdateSummaryFormulas(oNewSheet, nBlockRow, nDaysNew, u + 5)
        End If
    Next

    MsgBox sNewName & " を作成しました。" & Chr(10) & Chr(10) & _
           "日数: " & nDaysNew & "日" & Chr(10) & _
           "ソース: " & sSource, 64, "月次ロールオーバー完了"
End Sub


' 日付用の NumberFormat ID を取得
Function GetDateFormat(oDoc As Object) As Long
    Dim oFormats As Object
    oFormats = oDoc.getNumberFormats()
    Dim oLocale As New com.sun.star.lang.Locale
    GetDateFormat = oFormats.getStandardFormat( _
        com.sun.star.util.NumberFormat.DATE, oLocale)
End Function


' 日次行をグレーアウト（無効化）
Sub GrayOutDay(oSheet As Object, nBlockRow As Long, nDay As Long)
    Dim nRow As Long
    nRow = nBlockRow + 1 + nDay  ' 0-indexed
    Dim c As Long
    For c = 0 To 7  ' A-H
        Dim oCell As Object
        oCell = oSheet.getCellByPosition(c, nRow)
        ' 内容クリア
        oCell.clearContents( _
            com.sun.star.sheet.CellFlags.VALUE + _
            com.sun.star.sheet.CellFlags.DATETIME + _
            com.sun.star.sheet.CellFlags.STRING + _
            com.sun.star.sheet.CellFlags.FORMULA)
        ' グレー背景
        oCell.CellBackColor = RGB(217, 217, 217)  ' #D9D9D9
    Next
    ' N列 (時間単位有給) v6.0
    Dim oNCell As Object
    oNCell = oSheet.getCellByPosition(13, nRow)
    oNCell.clearContents( _
        com.sun.star.sheet.CellFlags.VALUE + _
        com.sun.star.sheet.CellFlags.DATETIME + _
        com.sun.star.sheet.CellFlags.STRING + _
        com.sun.star.sheet.CellFlags.FORMULA)
    oNCell.CellBackColor = RGB(217, 217, 217)
End Sub


' 日次行を有効化（グレー解除 + 数式セット）
Sub ActivateDay(oSheet As Object, nBlockRow As Long, nDay As Long, nMasterRow As Long)
    Dim nRow As Long
    nRow = nBlockRow + 1 + nDay  ' 0-indexed
    Dim nR As Long
    nR = nRow + 1  ' 1-indexed for formula

    ' グレー解除
    Dim c As Long
    For c = 0 To 7  ' A-H
        oSheet.getCellByPosition(c, nRow).CellBackColor = -1  ' 背景なし
    Next

    ' A列: 日番号
    Dim oCell As Object
    oCell = oSheet.getCellByPosition(0, nRow)
    oCell.setValue(nDay)
    oCell.HoriJustify = com.sun.star.table.CellHoriJustify.CENTER

    ' setFormula() は英語API形式: 引数区切り=セミコロン(;)、シート参照='シート名'.列
    Dim Q As String  : Q  = Chr(34)  ' ダブルクォート（文字列リテラル用）
    Dim SQ As String : SQ = Chr(39)  ' シングルクォート（シート名区切り用）

    ' B列: 曜日
    oCell = oSheet.getCellByPosition(1, nRow)
    oCell.setFormula( _
        "=TEXT(DATE(YEAR($I$1);MONTH($I$1);" & nDay & ");" & Q & "aaa" & Q & ")")
    oCell.HoriJustify = com.sun.star.table.CellHoriJustify.CENTER

    ' C列: カレンダー区分（シート参照は 'シート名'.列 形式）
    oCell = oSheet.getCellByPosition(2, nRow)
    oCell.setFormula( _
        "=IFERROR(INDEX(" & SQ & "年度カレンダーマスタ" & SQ & ".C:C;" & _
        "MATCH(DATE(YEAR($I$1);MONTH($I$1);" & nDay & ");" & _
        SQ & "年度カレンダーマスタ" & SQ & ".A:A;0));" & Q & Q & ")")

    ' D列: 出社（入力セル）- 書式のみ
    oCell = oSheet.getCellByPosition(3, nRow)
    oCell.CellBackColor = RGB(255, 242, 204)  ' INPUT_FILL
    Call SetTimeFormat(oCell)

    ' E列: 退社（入力セル）- 書式のみ
    oCell = oSheet.getCellByPosition(4, nRow)
    oCell.CellBackColor = RGB(255, 242, 204)
    Call SetTimeFormat(oCell)

    ' F列・G列: 直前の有効行からコピー（数式の相対参照が自動調整される）
    Dim nSourceRow As Long
    nSourceRow = nRow - 1  ' 直前行
    Dim oSrcRange As Object
    oSrcRange = oSheet.getCellRangeByPosition(5, nSourceRow, 7, nSourceRow)  ' F-H
    Dim oDstAddr As New com.sun.star.table.CellAddress
    oDstAddr.Sheet = oSheet.getRangeAddress().Sheet
    oDstAddr.Column = 5
    oDstAddr.Row = nRow
    oSheet.copyRange(oDstAddr, oSrcRange.getRangeAddress())

    ' F, G のセル背景を計算セル色に
    oSheet.getCellByPosition(5, nRow).CellBackColor = RGB(231, 230, 230)  ' CALC_FILL
    oSheet.getCellByPosition(6, nRow).CellBackColor = RGB(231, 230, 230)
    ' H列のセル背景を入力セル色に
    oSheet.getCellByPosition(7, nRow).CellBackColor = RGB(255, 242, 204)  ' INPUT_FILL
    ' N列 (時間単位有給) v6.0: 入力セル色 + 数値書式
    Dim oNCell2 As Object
    oNCell2 = oSheet.getCellByPosition(13, nRow)
    oNCell2.CellBackColor = RGB(255, 242, 204)
    Dim oFormats2 As Object
    oFormats2 = ThisComponent.getNumberFormats()
    Dim oLocale2 As New com.sun.star.lang.Locale
    Dim nFmt2 As Long
    nFmt2 = oFormats2.queryKey("0.0", oLocale2, False)
    If nFmt2 = -1 Then
        nFmt2 = oFormats2.addNew("0.0", oLocale2)
    End If
    oNCell2.NumberFormat = nFmt2
End Sub


' 時刻フォーマットを設定
Sub SetTimeFormat(oCell As Object)
    Dim oFormats As Object
    oFormats = ThisComponent.getNumberFormats()
    Dim oLocale As New com.sun.star.lang.Locale
    Dim nFmt As Long
    nFmt = oFormats.queryKey("h:mm", oLocale, False)
    If nFmt = -1 Then
        nFmt = oFormats.addNew("h:mm", oLocale)
    End If
    oCell.NumberFormat = nFmt
End Sub


' サマリ数式を更新（出勤/欠勤/有給/労働時間・時間単位有給の集計範囲）
' setFormula() は英語API形式: 引数区切り=セミコロン(;)
Sub UpdateSummaryFormulas(oSheet As Object, nBlockRow As Long, nDays As Long, nMasterRow As Long)
    ' 1-indexed 行番号
    Dim nFirst As Long, nLast As Long
    nFirst = nBlockRow + 3          ' 0-indexed nBlockRow → 1-indexed: +1, ヘッダ+1=+2, 日初日=+3
    nLast  = nBlockRow + 2 + nDays ' 0-indexed→1-indexed: +1, ヘッダ=+2, 最終日=+2+nDays

    ' K列 (0-indexed=10) の行番号 (0-indexed)
    Dim nJ_Attend  As Long : nJ_Attend  = nBlockRow + 2   ' 出勤日数
    Dim nJ_Absent  As Long : nJ_Absent  = nBlockRow + 3   ' 欠勤日数
    Dim nJ_Leave   As Long : nJ_Leave   = nBlockRow + 4   ' 有給日数
    Dim nJ_Hours   As Long : nJ_Hours   = nBlockRow + 5   ' 総労働時間
    Dim nJ_HLeave  As Long : nJ_HLeave  = nBlockRow + 6   ' 時間単位有給合計 v6.0
    Dim nJ_HBreak  As Long : nJ_HBreak  = nBlockRow + 7   ' 時間単位有給内訳 v6.0

    Dim Q As String : Q = Chr(34)  ' ダブルクォート

    ' 出勤日数: G列の労働時間 > 0 をカウント（セミコロン区切り）
    oSheet.getCellByPosition(10, nJ_Attend).setFormula( _
        "=COUNTIF(G" & nFirst & ":G" & nLast & ";" & Q & ">0" & Q & ")")

    ' 欠勤日数: D列が "欠"
    oSheet.getCellByPosition(10, nJ_Absent).setFormula( _
        "=COUNTIF(D" & nFirst & ":D" & nLast & ";" & Q & "欠" & Q & ")")

    ' 有給日数: D列が "有"
    oSheet.getCellByPosition(10, nJ_Leave).setFormula( _
        "=COUNTIF(D" & nFirst & ":D" & nLast & ";" & Q & "有" & Q & ")")

    ' 総労働時間
    oSheet.getCellByPosition(10, nJ_Hours).setFormula( _
        "=SUM(G" & nFirst & ":G" & nLast & ")")

    ' 時間単位有給合計 v6.0: SUM(N range)
    oSheet.getCellByPosition(10, nJ_HLeave).setFormula( _
        "=SUM(N" & nFirst & ":N" & nLast & ")")

    ' 時間単位有給内訳 v6.0: 各日 IF を並べて TEXTJOIN (配列数式回避)
    Dim sBreak As String
    sBreak = "=TEXTJOIN(" & Q & "、" & Q & ";TRUE"
    Dim dr As Long
    For dr = nFirst To nLast
        sBreak = sBreak & ";IF(N" & dr & ">0;A" & dr & "&" & Q & "日" & Q & _
                 "&N" & dr & "&" & Q & "時間有休" & Q & ";" & Q & Q & ")"
    Next
    sBreak = sBreak & ")"
    oSheet.getCellByPosition(10, nJ_HBreak).setFormula(sBreak)

    ' ── 社員専用: 残業計算数式の更新 (v7.0) ──
    ' nMasterRow >= 25 は社員ブロック
    If nMasterRow >= 25 Then
        ' 契約労働時間列: 利用者マスタ K列 (col=10, 0-indexed)
        ' INDEX参照: 利用者マスタ.K:K の nMasterRow 行
        Dim sContractRef As String
        sContractRef = "INDEX(" & Q & "利用者マスタ" & Q & ".K:K;" & nMasterRow & ")"

        ' r+8 (0-indexed: nBlockRow+8): 残業時間合計
        ' =SUMPRODUCT((G_first:G_last - contract/24) * ((G - contract/24) > 0))
        Dim nJ_OtTotal As Long
        nJ_OtTotal = nBlockRow + 8  ' 0-indexed
        Dim sOtTotal As String
        sOtTotal = "=SUMPRODUCT(" & _
                   "(G" & nFirst & ":G" & nLast & "-" & sContractRef & "/24)" & _
                   "*((G" & nFirst & ":G" & nLast & "-" & sContractRef & "/24)>0))"
        oSheet.getCellByPosition(10, nJ_OtTotal).setFormula(sOtTotal)

        ' r+9 (0-indexed: nBlockRow+9): 残業内訳テキスト
        Dim nJ_OtBreak As Long
        nJ_OtBreak = nBlockRow + 9  ' 0-indexed
        Dim sOtBreak As String
        sOtBreak = "=TEXTJOIN(" & Q & Q & ";TRUE"
        Dim dr2 As Long
        For dr2 = nFirst To nLast
            Dim sOt As String
            sOt = "MAX(0;G" & dr2 & "-" & sContractRef & "/24)"
            sOtBreak = sOtBreak & ";IF(" & sOt & ">0;" & _
                       "A" & dr2 & "&" & Q & "日" & Q & _
                       "&TEXT(" & sOt & "*24;" & Q & "0.#" & Q & ")&" & Q & "時間" & Q & ";" & Q & Q & ")"
        Next dr2
        ' 末尾に "残業(残業合計Xh)" を付加
        ' nJ_OtTotal は 0-indexed → 1-indexed は +1
        Dim nOtTotalRow1 As Long
        nOtTotalRow1 = nJ_OtTotal + 1  ' = nBlockRow + 9 (1-indexed for formula)
        sOtBreak = sOtBreak & ")&IF(K" & nOtTotalRow1 & ">0;" & _
                   Q & "残業(残業合計" & Q & "&TEXT(K" & nOtTotalRow1 & "*24;" & Q & "0.#" & Q & ")&" & Q & "時間)" & Q & ";" & Q & Q & ")"
        oSheet.getCellByPosition(10, nJ_OtBreak).setFormula(sOtBreak)
    End If
End Sub


' ============================================================
' マクロ 2: 社労士サマリ PDF 出力
' ============================================================
Sub ExportSharoushiPDF()
    Dim oDoc As Object
    oDoc = ThisComponent

    If Not oDoc.Sheets.hasByName("社労士サマリ") Then
        MsgBox "「社労士サマリ」シートが見つかりません。", 16, "エラー"
        Exit Sub
    End If

    Dim oSheet As Object
    oSheet = oDoc.Sheets.getByName("社労士サマリ")

    ' B2 セルから月を取得（ファイル名に使用）
    Dim sMonth As String
    sMonth = oSheet.getCellByPosition(1, 1).getString()
    If sMonth = "" Then sMonth = Format(Now(), "YYYY-MM")

    ' ドキュメントURL から保存先URLを生成
    Dim sDocURL As String
    sDocURL = oDoc.getURL()
    If sDocURL = "" Then
        MsgBox "先にファイルを保存してください。", 16, "エラー"
        Exit Sub
    End If

    ' InStrRev は LO Basic 非対応のため InStr ループで最後の "/" を探す
    Dim nPos As Long
    Dim nLast As Long
    nLast = 0
    nPos = InStr(sDocURL, "/")
    Do While nPos > 0
        nLast = nPos
        nPos = InStr(nPos + 1, sDocURL, "/")
    Loop

    Dim sSaveURL As String
    sSaveURL = Left(sDocURL, nLast) & "社労士サマリ_" & sMonth & ".pdf"

    ' 社労士サマリシートをアクティブに
    oDoc.getCurrentController().setActiveSheet(oSheet)

    ' 社労士サマリシートのみを PDF 出力対象に指定
    Dim aFilterData(0) As New com.sun.star.beans.PropertyValue
    aFilterData(0).Name = "Selection"
    aFilterData(0).Value = oSheet

    Dim aArgs(1) As New com.sun.star.beans.PropertyValue
    aArgs(0).Name = "FilterName"
    aArgs(0).Value = "calc_pdf_Export"
    aArgs(1).Name = "FilterData"
    aArgs(1).Value = aFilterData()

    oDoc.storeToURL(sSaveURL, aArgs())

    MsgBox "PDF を出力しました。" & Chr(10) & Chr(10) & _
           ConvertFromURL(sSaveURL), 64, "PDF 出力完了"
End Sub


' ============================================================
' マクロ 3: シート保護（入力セル以外をロック）
' ============================================================
Sub ProtectAllSheets()
    Dim oDoc As Object
    oDoc = ThisComponent

    ' パスワード入力
    Dim sPass As String
    sPass = InputBox( _
        "シート保護パスワードを入力してください。" & Chr(10) & _
        "（空欄でパスワードなし保護）", _
        "シート保護", "")

    Dim nCount As Long
    nCount = 0
    Dim i As Long
    For i = 0 To oDoc.Sheets.Count - 1
        Dim oSheet As Object
        oSheet = oDoc.Sheets.getByIndex(i)
        If IsMonthlySheet(oSheet.Name) Then
            ' 既に保護されていたら一旦解除
            If oSheet.isProtected() Then
                oSheet.unprotect(sPass)
            End If

            ' 全セルをロック
            Dim oAll As Object
            oAll = oSheet.getCellRangeByPosition(0, 0, 1023, 1048575)
            Dim aProt As New com.sun.star.util.CellProtection
            aProt.IsLocked = True
            oAll.CellProtection = aProt

            ' 入力セルのアンロック（利用者 + 社員 = 25名）
            Dim u As Long
            For u = 0 To NUM_PEOPLE - 1
                Dim nBlockRow As Long
                nBlockRow = FIRST_BLOCK_ROW - 1 + u * BLOCK_SIZE  ' 0-indexed
                Dim aUnlock As New com.sun.star.util.CellProtection
                aUnlock.IsLocked = False
                Dim d As Long
                For d = 1 To 31
                    Dim nDayRow As Long
                    nDayRow = nBlockRow + 1 + d
                    ' D列 (出社, col=3)
                    oSheet.getCellByPosition(3, nDayRow).CellProtection = aUnlock
                    ' E列 (退社, col=4)
                    oSheet.getCellByPosition(4, nDayRow).CellProtection = aUnlock
                    ' H列 (通所マーク, col=7)
                    oSheet.getCellByPosition(7, nDayRow).CellProtection = aUnlock
                    ' N列 (時間単位有給, col=13) v6.0
                    oSheet.getCellByPosition(13, nDayRow).CellProtection = aUnlock
                Next
                ' M列 (利用料請求フラグ, col=12) — 利用者のみ
                If u < MAX_USERS Then
                    Dim nFlagRow2 As Long
                    nFlagRow2 = nBlockRow + 16  ' 0-indexed
                    oSheet.getCellByPosition(12, nFlagRow2).CellProtection = aUnlock
                End If
            Next

            ' シート保護を有効化
            oSheet.protect(sPass)
            nCount = nCount + 1
        End If
    Next

    MsgBox nCount & " 枚の月次シートを保護しました。" & Chr(10) & _
           "入力可能: D列（出社）・E列（退社）・H列（通所）・N列（時間単位有給）・M列（利用料請求）", _
           64, "シート保護完了"
End Sub


' シート保護の一括解除
Sub UnprotectAllSheets()
    Dim oDoc As Object
    oDoc = ThisComponent

    Dim sPass As String
    sPass = InputBox("シート保護パスワードを入力してください。", _
                     "シート保護解除", "")

    Dim nCount As Long
    nCount = 0
    Dim i As Long
    For i = 0 To oDoc.Sheets.Count - 1
        Dim oSheet As Object
        oSheet = oDoc.Sheets.getByIndex(i)
        If IsMonthlySheet(oSheet.Name) And oSheet.isProtected() Then
            On Error Resume Next
            oSheet.unprotect(sPass)
            If Not oSheet.isProtected() Then
                nCount = nCount + 1
            End If
            On Error GoTo 0
        End If
    Next

    If nCount > 0 Then
        MsgBox nCount & " 枚のシートの保護を解除しました。", 64, "保護解除完了"
    Else
        MsgBox "保護解除対象がないか、パスワードが一致しません。", 48, "保護解除"
    End If
End Sub


' ============================================================
' マクロ 4: 全シート再計算
' ============================================================
Sub RecalcAll()
    Dim oDoc As Object
    oDoc = ThisComponent
    oDoc.calculateAll()
    MsgBox "全シートの再計算が完了しました。", 64, "再計算完了"
End Sub


' ============================================================
' ボタンメニュー（README シートから呼び出す用）
' ============================================================
Sub ShowMacroMenu()
    Dim sMsg As String
    sMsg = "実行するマクロを選択してください:" & Chr(10) & Chr(10) & _
           "1: 月次ロールオーバー（翌月シート作成）" & Chr(10) & _
           "2: 社労士サマリ PDF 出力" & Chr(10) & _
           "3: シート保護（入力セル以外をロック）" & Chr(10) & _
           "4: シート保護解除" & Chr(10) & _
           "5: 全シート再計算" & Chr(10) & Chr(10) & _
           "番号を入力:"

    Dim sChoice As String
    sChoice = InputBox(sMsg, "マクロメニュー", "1")

    Select Case sChoice
        Case "1": CreateMonthlySheet()
        Case "2": ExportSharoushiPDF()
        Case "3": ProtectAllSheets()
        Case "4": UnprotectAllSheets()
        Case "5": RecalcAll()
        Case Else
            If sChoice <> "" Then
                MsgBox "無効な選択です。", 48, "エラー"
            End If
    End Select
End Sub
