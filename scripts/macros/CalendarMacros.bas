' ============================================================
' Module: CalendarMacros
' 年度カレンダー設定 シート用マクロ群 (Phase 5.9 / F18)
'
' 機能:
'   配布先事業所が年度カレンダーマスタを自力生成できるUI支援。
'   国民の祝日（振替休日・国民の休日含む）を年度から自動計算し、
'   カレンダーグリッドの操作で年度カレンダーマスタを生成する。
'
' 公開マクロ:
'   ShowCalendarMenu   - メニュー（1〜5の選択）
'   RegenHolidayList   - 国民の祝日リスト再生成
'   BuildCalendarGrid  - 年間カレンダーグリッド再生成
'   BuildCalendarMaster- 年度カレンダーマスタを生成
'   ResetCalendar      - グリッドをリセット
'   ToggleSelected     - 選択セルの 営業/休業 を切替
' ============================================================

Option Explicit

' --- シート名 ---
Const SHEET_SETTING As String = "年度カレンダー設定"
Const SHEET_MASTER  As String = "年度カレンダーマスタ"

' --- レイアウト定数 (build_phase1.py と一致, 0-indexed) ---
Const FY_ROW           As Long = 3   ' B4 (年度)
Const HOLIDAY_FIRST_ROW As Long = 9   ' Row 10 (1-indexed)
Const HOLIDAY_LAST_ROW  As Long = 30  ' Row 31 (1-indexed) - 22行枠
Const GRID_FIRST_ROW   As Long = 35  ' Row 36 (1-indexed)
Const GRID_BLOCK_HEIGHT As Long = 8
Const GRID_BLOCK_WIDTH  As Long = 8
Const GRID_NUM_ROWS    As Long = 4
Const GRID_NUM_COLS    As Long = 3

' --- 色 (RGB long) ---
Function ColorClosed() As Long
    ColorClosed = RGB(255, 199, 206)  ' 薄赤 (休業)
End Function

Function ColorOpen() As Long
    ColorOpen = RGB(255, 255, 255)  ' 白 (営業)
End Function

Function ColorSundayWeak() As Long
    ColorSundayWeak = RGB(255, 235, 235)  ' 日曜休業を薄く
End Function

' ============================================================
' メニュー
' ============================================================
Sub ShowCalendarMenu()
    Dim choice As String
    choice = InputBox(_
        "年度カレンダー設定 メニュー" & Chr(10) & _
        "  1. 祝日リスト再生成 (Section 2)" & Chr(10) & _
        "  2. カレンダー再生成 (Section 3)" & Chr(10) & _
        "  3. カレンダー確定 (年度カレンダーマスタを更新)" & Chr(10) & _
        "  4. カレンダーリセット" & Chr(10) & _
        "  5. 選択セルの営業/休業切替" & Chr(10) & _
        Chr(10) & "番号を入力 (キャンセルで終了):", "カレンダーマクロ", "1")

    Select Case Trim(choice)
        Case "1": RegenHolidayList()
        Case "2": BuildCalendarGrid()
        Case "3": BuildCalendarMaster()
        Case "4": ResetCalendar()
        Case "5": ToggleSelected()
        Case "": Exit Sub
        Case Else: MsgBox "不正な選択です: " & choice
    End Select
End Sub

' ============================================================
' ユーティリティ
' ============================================================

' 指定シートを取得
Function GetSheet(sName As String) As Object
    GetSheet = ThisComponent.Sheets.getByName(sName)
End Function

' 設定シートから年度を取得
Function GetFiscalYear() As Long
    Dim oSheet As Object
    oSheet = GetSheet(SHEET_SETTING)
    Dim v As Double
    v = oSheet.getCellByPosition(1, FY_ROW).getValue()
    GetFiscalYear = CLng(v)
End Function

' 月の第N指定曜日 (weekday: 0=日, 1=月, ..., 6=土)
Function NthWeekdayOfMonth(nYear As Long, nMonth As Long, _
                            nWeekday As Long, nNth As Long) As Date
    Dim d As Date
    d = DateSerial(nYear, nMonth, 1)
    ' Weekday(): 1=Sun..7=Sat -> normalize to 0..6
    Dim wd0 As Long
    wd0 = Weekday(d) - 1
    Dim offset As Long
    offset = ((nWeekday - wd0 + 7) Mod 7) + (nNth - 1) * 7
    NthWeekdayOfMonth = DateAdd("d", offset, d)
End Function

' 春分の日 (1980〜2099年で精度保証)
Function SpringEquinox(nYear As Long) As Date
    Dim dy As Long
    dy = Int(20.8431 + 0.242194 * (nYear - 1980)) - Int((nYear - 1980) / 4)
    SpringEquinox = DateSerial(nYear, 3, dy)
End Function

' 秋分の日
Function AutumnEquinox(nYear As Long) As Date
    Dim dy As Long
    dy = Int(23.2488 + 0.242194 * (nYear - 1980)) - Int((nYear - 1980) / 4)
    AutumnEquinox = DateSerial(nYear, 9, dy)
End Function

' 配列に祝日を追加 (count はインデックス)
Sub AddHoliday(ByRef aDates() As Date, ByRef aNames() As String, _
                ByRef nCount As Long, dDate As Date, sName As String)
    aDates(nCount) = dDate
    aNames(nCount) = sName
    nCount = nCount + 1
End Sub

' 配列に該当日付があるか判定
Function HasDate(aDates() As Date, nCount As Long, dTarget As Date) As Boolean
    Dim i As Long
    HasDate = False
    For i = 0 To nCount - 1
        If aDates(i) = dTarget Then
            HasDate = True
            Exit Function
        End If
    Next i
End Function

' 祝日配列を日付順にソート
Sub SortHolidays(ByRef aDates() As Date, ByRef aNames() As String, nCount As Long)
    Dim i As Long, j As Long
    Dim td As Date, tn As String
    For i = 0 To nCount - 2
        For j = 0 To nCount - 2 - i
            If aDates(j) > aDates(j + 1) Then
                td = aDates(j) : aDates(j) = aDates(j + 1) : aDates(j + 1) = td
                tn = aNames(j) : aNames(j) = aNames(j + 1) : aNames(j + 1) = tn
            End If
        Next j
    Next i
End Sub

' ============================================================
' 祝日計算 (基本祝日 + 振替休日 + 国民の休日)
' nFiscalYear の年度 (4/1〜翌3/31) 内の祝日を返す
' ============================================================
Sub CalcFiscalYearHolidays(nFiscalYear As Long, _
                            ByRef aDates() As Date, _
                            ByRef aNames() As String, _
                            ByRef nCount As Long)
    ReDim aDates(0 To 49)
    ReDim aNames(0 To 49)
    nCount = 0

    ' 当年 (4月〜12月) と 翌年 (1月〜3月) の両方を計算
    Dim ys(1) As Long
    ys(0) = nFiscalYear
    ys(1) = nFiscalYear + 1

    Dim k As Long
    For k = 0 To 1
        Dim y As Long
        y = ys(k)
        Call AddHoliday(aDates, aNames, nCount, DateSerial(y, 1, 1), "元日")
        Call AddHoliday(aDates, aNames, nCount, NthWeekdayOfMonth(y, 1, 1, 2), "成人の日")
        Call AddHoliday(aDates, aNames, nCount, DateSerial(y, 2, 11), "建国記念の日")
        Call AddHoliday(aDates, aNames, nCount, DateSerial(y, 2, 23), "天皇誕生日")
        Call AddHoliday(aDates, aNames, nCount, SpringEquinox(y), "春分の日")
        Call AddHoliday(aDates, aNames, nCount, DateSerial(y, 4, 29), "昭和の日")
        Call AddHoliday(aDates, aNames, nCount, DateSerial(y, 5, 3), "憲法記念日")
        Call AddHoliday(aDates, aNames, nCount, DateSerial(y, 5, 4), "みどりの日")
        Call AddHoliday(aDates, aNames, nCount, DateSerial(y, 5, 5), "こどもの日")
        Call AddHoliday(aDates, aNames, nCount, NthWeekdayOfMonth(y, 7, 1, 3), "海の日")
        Call AddHoliday(aDates, aNames, nCount, DateSerial(y, 8, 11), "山の日")
        Call AddHoliday(aDates, aNames, nCount, NthWeekdayOfMonth(y, 9, 1, 3), "敬老の日")
        Call AddHoliday(aDates, aNames, nCount, AutumnEquinox(y), "秋分の日")
        Call AddHoliday(aDates, aNames, nCount, NthWeekdayOfMonth(y, 10, 1, 2), "スポーツの日")
        Call AddHoliday(aDates, aNames, nCount, DateSerial(y, 11, 3), "文化の日")
        Call AddHoliday(aDates, aNames, nCount, DateSerial(y, 11, 23), "勤労感謝の日")
    Next k

    ' 振替休日: 祝日が日曜の場合、翌平日(非祝日)を振替休日として追加
    Dim baseCount As Long
    baseCount = nCount
    Dim i As Long
    For i = 0 To baseCount - 1
        If Weekday(aDates(i)) = 1 Then  ' 1=Sunday
            Dim newD As Date
            newD = DateAdd("d", 1, aDates(i))
            ' 既に祝日なら次の日へ
            Do While HasDate(aDates, nCount, newD)
                newD = DateAdd("d", 1, newD)
            Loop
            Call AddHoliday(aDates, aNames, nCount, newD, "振替休日")
        End If
    Next i

    ' ソート
    Call SortHolidays(aDates, aNames, nCount)

    ' 国民の休日: 隣接する2つの祝日の間隔が2日 かつ 中間日が日曜でない・既に祝日でない平日の場合
    Dim originalCount As Long
    originalCount = nCount
    For i = 0 To originalCount - 2
        If DateDiff("d", aDates(i), aDates(i + 1)) = 2 Then
            Dim middle As Date
            middle = DateAdd("d", 1, aDates(i))
            If Weekday(middle) <> 1 Then  ' 日曜は除外
                If Not HasDate(aDates, nCount, middle) Then
                    Call AddHoliday(aDates, aNames, nCount, middle, "国民の休日")
                End If
            End If
        End If
    Next i

    ' 最終ソート
    Call SortHolidays(aDates, aNames, nCount)

    ' 年度範囲 (4/1〜翌3/31) でフィルタ
    Dim startD As Date, endD As Date
    startD = DateSerial(nFiscalYear, 4, 1)
    endD = DateSerial(nFiscalYear + 1, 3, 31)
    Dim filtered() As Date
    Dim filteredNames() As String
    ReDim filtered(0 To nCount - 1)
    ReDim filteredNames(0 To nCount - 1)
    Dim fc As Long
    fc = 0
    For i = 0 To nCount - 1
        If aDates(i) >= startD And aDates(i) <= endD Then
            filtered(fc) = aDates(i)
            filteredNames(fc) = aNames(i)
            fc = fc + 1
        End If
    Next i
    ReDim aDates(0 To fc - 1)
    ReDim aNames(0 To fc - 1)
    For i = 0 To fc - 1
        aDates(i) = filtered(i)
        aNames(i) = filteredNames(i)
    Next i
    nCount = fc
End Sub

' ============================================================
' 公開マクロ 1: 祝日リスト再生成 (Section 2)
' ============================================================
Sub RegenHolidayList()
    Dim oSheet As Object
    oSheet = GetSheet(SHEET_SETTING)

    Dim fy As Long
    fy = GetFiscalYear()
    If fy < 2020 Or fy > 2100 Then
        MsgBox "年度 (B4) が不正です: " & fy & Chr(10) & "2020〜2100 の整数を入力してください。", _
               48, "祝日リスト再生成"
        Exit Sub
    End If

    Dim aDates() As Date
    Dim aNames() As String
    Dim nCount As Long
    Call CalcFiscalYearHolidays(fy, aDates, aNames, nCount)

    Dim weekdaysJp(6) As String
    weekdaysJp(0) = "日" : weekdaysJp(1) = "月" : weekdaysJp(2) = "火"
    weekdaysJp(3) = "水" : weekdaysJp(4) = "木" : weekdaysJp(5) = "金"
    weekdaysJp(6) = "土"

    ' 既存の17行をクリア
    Dim r As Long
    For r = HOLIDAY_FIRST_ROW To HOLIDAY_LAST_ROW
        oSheet.getCellByPosition(0, r).setString("")  ' A: 日付
        oSheet.getCellByPosition(0, r).clearContents(31)  ' VALUE+STRING+DATE
        oSheet.getCellByPosition(1, r).setString("")  ' B: 曜日
        oSheet.getCellByPosition(2, r).setString("")  ' C: 祝日名
        oSheet.getCellByPosition(3, r).setString("")  ' D: 休業にする
    Next r

    ' 書き出し (最大22件)
    Dim limit As Long
    limit = nCount
    If limit > 22 Then limit = 22

    Dim i As Long
    For i = 0 To limit - 1
        Dim row As Long
        row = HOLIDAY_FIRST_ROW + i
        ' 日付
        oSheet.getCellByPosition(0, row).setValue(CDbl(aDates(i)))
        ' 曜日
        oSheet.getCellByPosition(1, row).setString(weekdaysJp(Weekday(aDates(i)) - 1))
        ' 祝日名
        oSheet.getCellByPosition(2, row).setString(aNames(i))
        ' 休業にする (空欄=営業)
        oSheet.getCellByPosition(3, row).setString("")
    Next i

    MsgBox "祝日リストを再生成しました (" & limit & " 件)。" & Chr(10) & _
           Chr(10) & "次に Section 2 の D 列で「休業にする」祝日に「○」を入力し、" & _
           Chr(10) & "「カレンダー再生成」を実行してください。", _
           64, "祝日リスト再生成"
End Sub

' ============================================================
' 公開マクロ 2: 年間カレンダーグリッド再生成 (Section 3)
' ============================================================
Sub BuildCalendarGrid()
    Dim oSheet As Object
    oSheet = GetSheet(SHEET_SETTING)

    Dim fy As Long
    fy = GetFiscalYear()
    If fy < 2020 Or fy > 2100 Then
        MsgBox "年度 (B4) が不正です: " & fy, 48, "カレンダー再生成"
        Exit Sub
    End If

    ' Section 2 から「休業にする」祝日を取得
    Dim closedHolidays() As Date
    ReDim closedHolidays(0 To 30)
    Dim chCount As Long
    chCount = 0
    Dim r As Long
    For r = HOLIDAY_FIRST_ROW To HOLIDAY_LAST_ROW
        Dim mark As String
        mark = oSheet.getCellByPosition(3, r).getString()
        If mark = "○" Then
            Dim dv As Double
            dv = oSheet.getCellByPosition(0, r).getValue()
            If dv > 0 Then
                closedHolidays(chCount) = CDate(dv)
                chCount = chCount + 1
            End If
        End If
    Next r

    ' グリッドをクリアして再描画
    Dim fiscalMonths(11) As Long
    fiscalMonths(0) = 4 : fiscalMonths(1) = 5 : fiscalMonths(2) = 6
    fiscalMonths(3) = 7 : fiscalMonths(4) = 8 : fiscalMonths(5) = 9
    fiscalMonths(6) = 10 : fiscalMonths(7) = 11 : fiscalMonths(8) = 12
    fiscalMonths(9) = 1 : fiscalMonths(10) = 2 : fiscalMonths(11) = 3

    Dim rowBlock As Long, colBlock As Long
    For rowBlock = 0 To GRID_NUM_ROWS - 1
        For colBlock = 0 To GRID_NUM_COLS - 1
            Dim monthIdx As Long
            monthIdx = rowBlock * GRID_NUM_COLS + colBlock
            Dim m As Long
            m = fiscalMonths(monthIdx)
            Dim y As Long
            If m >= 4 Then
                y = fy
            Else
                y = fy + 1
            End If

            Dim baseRow As Long, baseCol As Long
            baseRow = GRID_FIRST_ROW + rowBlock * GRID_BLOCK_HEIGHT
            baseCol = colBlock * GRID_BLOCK_WIDTH  ' 0-indexed

            ' 日付セル領域 (baseRow+2 〜 baseRow+7, 6週)
            ' クリア
            Dim wk As Long, dc As Long
            For wk = 0 To 5
                For dc = 0 To 6
                    Dim cell As Object
                    cell = oSheet.getCellByPosition(baseCol + dc, baseRow + 2 + wk)
                    cell.setString("")
                    cell.CellBackColor = -1  ' default
                Next dc
            Next wk

            ' 月初の曜日を計算 (0=Sun..6=Sat)
            Dim firstDay As Date
            firstDay = DateSerial(y, m, 1)
            Dim startWd As Long
            startWd = Weekday(firstDay) - 1  ' 0..6

            ' その月の日数
            Dim lastDay As Long
            If m = 12 Then
                lastDay = 31
            Else
                lastDay = Day(DateSerial(y, m + 1, 1) - 1)
            End If

            ' 各日を配置
            Dim dayN As Long
            For dayN = 1 To lastDay
                Dim pos As Long
                pos = startWd + dayN - 1   ' 0始まりインデックス
                Dim weekRow As Long, weekCol As Long
                weekRow = pos \ 7
                weekCol = pos Mod 7

                Dim cellD As Object
                cellD = oSheet.getCellByPosition(baseCol + weekCol, baseRow + 2 + weekRow)
                cellD.setValue(CDbl(dayN))

                ' 色決定
                Dim curDate As Date
                curDate = DateSerial(y, m, dayN)
                Dim isClosed As Boolean
                isClosed = False
                If Weekday(curDate) = 1 Or Weekday(curDate) = 7 Then  ' 日曜・土曜 = 休業
                    isClosed = True
                ElseIf HasDate(closedHolidays, chCount, curDate) Then
                    isClosed = True
                End If

                If isClosed Then
                    cellD.CellBackColor = ColorClosed()
                Else
                    cellD.CellBackColor = ColorOpen()
                End If
            Next dayN
        Next colBlock
    Next rowBlock

    MsgBox "カレンダーグリッドを再生成しました。" & Chr(10) & _
           Chr(10) & "土日は自動で休業日に設定されました。" & Chr(10) & _
           "特別休業日 (お盆・年末年始等) は、各セルを選択して" & Chr(10) & _
           "「選択セルの営業/休業切替」を実行することで個別に設定できます。" & Chr(10) & _
           "完了したら「カレンダー確定」を実行してください。", _
           64, "カレンダー再生成"
End Sub

' ============================================================
' 公開マクロ 3: カレンダー確定 (年度カレンダーマスタを生成)
' ============================================================
Sub BuildCalendarMaster()
    Dim oSet As Object, oMst As Object
    oSet = GetSheet(SHEET_SETTING)
    oMst = GetSheet(SHEET_MASTER)

    Dim fy As Long
    fy = GetFiscalYear()
    If fy < 2020 Or fy > 2100 Then
        MsgBox "年度 (B4) が不正です: " & fy, 48, "カレンダー確定"
        Exit Sub
    End If

    Dim fiscalMonths(11) As Long
    fiscalMonths(0) = 4 : fiscalMonths(1) = 5 : fiscalMonths(2) = 6
    fiscalMonths(3) = 7 : fiscalMonths(4) = 8 : fiscalMonths(5) = 9
    fiscalMonths(6) = 10 : fiscalMonths(7) = 11 : fiscalMonths(8) = 12
    fiscalMonths(9) = 1 : fiscalMonths(10) = 2 : fiscalMonths(11) = 3

    Dim weekdaysJp(6) As String
    weekdaysJp(0) = "日" : weekdaysJp(1) = "月" : weekdaysJp(2) = "火"
    weekdaysJp(3) = "水" : weekdaysJp(4) = "木" : weekdaysJp(5) = "金"
    weekdaysJp(6) = "土"

    ' マスタ:行5から年度の全日を順次書き出す
    Dim masterRow As Long
    masterRow = 4   ' 0-indexed: row 5
    Dim totalDays As Long
    totalDays = 0
    Dim closedDays As Long
    closedDays = 0

    Dim rowBlock As Long, colBlock As Long
    Dim monthIdx As Long, m As Long, y As Long
    For monthIdx = 0 To 11
        m = fiscalMonths(monthIdx)
        If m >= 4 Then
            y = fy
        Else
            y = fy + 1
        End If

        ' この月の baseRow / baseCol
        rowBlock = monthIdx \ GRID_NUM_COLS
        colBlock = monthIdx Mod GRID_NUM_COLS
        Dim baseRow As Long, baseCol As Long
        baseRow = GRID_FIRST_ROW + rowBlock * GRID_BLOCK_HEIGHT
        baseCol = colBlock * GRID_BLOCK_WIDTH

        Dim firstDay As Date
        firstDay = DateSerial(y, m, 1)
        Dim startWd As Long
        startWd = Weekday(firstDay) - 1

        Dim lastDay As Long
        If m = 12 Then
            lastDay = 31
        Else
            lastDay = Day(DateSerial(y, m + 1, 1) - 1)
        End If

        Dim dayN As Long
        For dayN = 1 To lastDay
            Dim pos As Long
            pos = startWd + dayN - 1
            Dim weekRow As Long, weekCol As Long
            weekRow = pos \ 7
            weekCol = pos Mod 7

            Dim gCell As Object
            gCell = oSet.getCellByPosition(baseCol + weekCol, baseRow + 2 + weekRow)
            Dim bg As Long
            bg = gCell.CellBackColor

            Dim curDate As Date
            curDate = DateSerial(y, m, dayN)

            Dim kind As String
            If bg = ColorClosed() Then
                kind = "休業日"
                closedDays = closedDays + 1
            Else
                kind = "営業日"
            End If

            ' マスタに書き出し: A=日付, B=曜日, C=区分, D=備考
            oMst.getCellByPosition(0, masterRow).setValue(CDbl(curDate))
            oMst.getCellByPosition(1, masterRow).setString(weekdaysJp(Weekday(curDate) - 1))
            oMst.getCellByPosition(2, masterRow).setString(kind)
            ' 備考は既存値を保持しない（再生成のため）
            oMst.getCellByPosition(3, masterRow).setString("")

            ' 背景色
            If kind = "休業日" Then
                oMst.getCellByPosition(0, masterRow).CellBackColor = ColorClosed()
                oMst.getCellByPosition(1, masterRow).CellBackColor = ColorClosed()
                oMst.getCellByPosition(2, masterRow).CellBackColor = ColorClosed()
                oMst.getCellByPosition(3, masterRow).CellBackColor = ColorClosed()
            Else
                oMst.getCellByPosition(0, masterRow).CellBackColor = -1
                oMst.getCellByPosition(1, masterRow).CellBackColor = -1
                oMst.getCellByPosition(2, masterRow).CellBackColor = -1
                oMst.getCellByPosition(3, masterRow).CellBackColor = -1
            End If

            masterRow = masterRow + 1
            totalDays = totalDays + 1
        Next dayN
    Next monthIdx

    MsgBox "年度カレンダーマスタを更新しました。" & Chr(10) & _
           Chr(10) & "年度: " & fy & Chr(10) & _
           "総日数: " & totalDays & Chr(10) & _
           "営業日: " & (totalDays - closedDays) & " / 休業日: " & closedDays, _
           64, "カレンダー確定"
End Sub

' ============================================================
' 公開マクロ 4: カレンダーリセット
' Section 2 の祝日チェック (D列の○) を全消去し、グリッドを初期状態に
' ============================================================
Sub ResetCalendar()
    Dim resp As Long
    resp = MsgBox("カレンダー設定をリセットします。" & Chr(10) & _
                  "Section 2 の「休業にする」チェックがすべて空欄になり、" & Chr(10) & _
                  "グリッドが初期状態 (土日のみ赤) に戻ります。" & Chr(10) & Chr(10) & _
                  "実行してよろしいですか？", _
                  4 + 32, "カレンダーリセット")
    If resp <> 6 Then Exit Sub  ' 6 = Yes

    Dim oSheet As Object
    oSheet = GetSheet(SHEET_SETTING)

    ' Section 2 D列をクリア
    Dim r As Long
    For r = HOLIDAY_FIRST_ROW To HOLIDAY_LAST_ROW
        oSheet.getCellByPosition(3, r).setString("")
    Next r

    ' グリッド再生成 (日曜のみ赤)
    Call BuildCalendarGrid()
End Sub

' ============================================================
' 公開マクロ 5: 選択セルの 営業/休業 切替 (複数選択対応)
' 単一セル / 矩形範囲 (ドラッグ) / 複数範囲 (Ctrl+クリック) のいずれにも対応。
' グリッド範囲外のセルや日数値を持たないセルは自動でスキップ。
' ============================================================
Sub ToggleSelected()
    Dim oSel As Object
    oSel = ThisComponent.getCurrentSelection()

    If IsNull(oSel) Then
        MsgBox "セルを選択してから実行してください。", 48, "営業/休業切替"
        Exit Sub
    End If

    Dim toggled As Long
    toggled = 0
    Dim wasMulti As Boolean
    wasMulti = False

    ' 選択タイプを判定して全セルを走査
    If oSel.supportsService("com.sun.star.sheet.SheetCell") Then
        ' 単一セル
        If TryToggleCell(oSel) Then toggled = toggled + 1

    ElseIf oSel.supportsService("com.sun.star.sheet.SheetCellRange") Then
        ' 矩形範囲 (ドラッグ選択)
        Dim addr As Object
        addr = oSel.getRangeAddress()
        Dim totalCells As Long
        totalCells = (addr.EndRow - addr.StartRow + 1) * (addr.EndColumn - addr.StartColumn + 1)
        If totalCells > 1 Then wasMulti = True
        Dim r As Long, c As Long
        For r = 0 To addr.EndRow - addr.StartRow
            For c = 0 To addr.EndColumn - addr.StartColumn
                If TryToggleCell(oSel.getCellByPosition(c, r)) Then
                    toggled = toggled + 1
                End If
            Next c
        Next r

    ElseIf oSel.supportsService("com.sun.star.sheet.SheetCellRanges") Then
        ' 複数範囲 (Ctrl+クリックによる非連続選択)
        wasMulti = True
        Dim oRanges As Object
        oRanges = oSel
        Dim i As Long
        For i = 0 To oRanges.Count - 1
            Dim oRange As Object
            oRange = oRanges.getByIndex(i)
            Dim raddr As Object
            raddr = oRange.getRangeAddress()
            Dim rr As Long, cc As Long
            For rr = 0 To raddr.EndRow - raddr.StartRow
                For cc = 0 To raddr.EndColumn - raddr.StartColumn
                    If TryToggleCell(oRange.getCellByPosition(cc, rr)) Then
                        toggled = toggled + 1
                    End If
                Next cc
            Next rr
        Next i

    Else
        MsgBox "セルを選択してから実行してください。", 48, "営業/休業切替"
        Exit Sub
    End If

    ' 結果のフィードバック
    If toggled = 0 Then
        MsgBox "切替対象のセルがありませんでした。" & Chr(10) & _
               "Section 3 のグリッド内の日付セルを選択してください。", _
               48, "営業/休業切替"
    ElseIf wasMulti Then
        ' 複数選択時のみ件数表示 (単一クリックの作業を妨げないため)
        ' 必要に応じてコメントアウト可能
        ' MsgBox toggled & " 件のセルを切替えました。", 64, "営業/休業切替"
    End If
End Sub

' --- ヘルパー: 1セルをトグル試行 (グリッド範囲内・日数値ありの場合のみ) ---
' 対象外なら何もせず False を返す。例外発生時も False。
Function TryToggleCell(oCell As Object) As Boolean
    TryToggleCell = False
    On Error GoTo Failed

    ' シート名チェック
    Dim sheet As Object
    sheet = oCell.getSpreadsheet()
    If sheet.getName() <> SHEET_SETTING Then Exit Function

    ' 位置チェック
    Dim cellAddr As Object
    cellAddr = oCell.getCellAddress()
    Dim cr As Long, cc As Long
    cr = cellAddr.Row     ' 0-indexed
    cc = cellAddr.Column

    Dim gridLastRow As Long
    gridLastRow = GRID_FIRST_ROW + GRID_NUM_ROWS * GRID_BLOCK_HEIGHT - 1
    Dim gridLastCol As Long
    gridLastCol = GRID_NUM_COLS * GRID_BLOCK_WIDTH - 1

    If cr < GRID_FIRST_ROW + 2 Or cr > gridLastRow Then Exit Function
    If cc < 0 Or cc > gridLastCol Then Exit Function

    ' 日数値チェック
    Dim v As Double
    v = oCell.getValue()
    If v < 1 Or v > 31 Then Exit Function

    ' トグル
    Dim bg As Long
    bg = oCell.CellBackColor
    If bg = ColorClosed() Then
        oCell.CellBackColor = ColorOpen()
    Else
        oCell.CellBackColor = ColorClosed()
    End If
    TryToggleCell = True
    Exit Function
Failed:
    TryToggleCell = False
End Function
