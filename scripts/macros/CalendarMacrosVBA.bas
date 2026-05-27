Attribute VB_Name = "CalendarMacros"
' ============================================================
' Module: CalendarMacrosVBA  (Excel VBA 版)
' 年度カレンダー設定 シート用マクロ群 (Phase 5.9 / F18)
'
' Excel 用 .xlsm ブックに埋め込み、CalendarMacros.bas (LO Basic 版)
' と同じ機能を Excel ネイティブ環境で提供する。
'
' 公開マクロ:
'   ShowCalendarMenu   - メニュー（1～5の選択）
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

' --- レイアウト定数 (build_phase1.py と一致, 1-indexed for VBA) ---
Const FY_ROW_VBA As Long = 4              ' B4 (年度)
Const FY_COL_VBA As Long = 2
Const HOLIDAY_FIRST_ROW_VBA As Long = 10  ' Row 10
Const HOLIDAY_LAST_ROW_VBA As Long = 31   ' Row 31 - 22行枠
Const GRID_FIRST_ROW_VBA As Long = 36     ' Row 36
Const GRID_BLOCK_HEIGHT_VBA As Long = 8
Const GRID_BLOCK_WIDTH_VBA As Long = 8
Const GRID_NUM_ROWS_VBA As Long = 4
Const GRID_NUM_COLS_VBA As Long = 3

' --- 色 (RGB long) ---
Function ColorClosedV() As Long
    ColorClosedV = RGB(255, 199, 206)  ' 薄赤 (休業)
End Function

Function ColorOpenV() As Long
    ColorOpenV = RGB(255, 255, 255)  ' 白 (営業)
End Function

' ============================================================
' メニュー
' ============================================================
Sub ShowCalendarMenu()
    Dim choice As String
    choice = InputBox( _
        "年度カレンダー設定 メニュー" & vbCrLf & _
        "  1. 祝日リスト再生成 (Section 2)" & vbCrLf & _
        "  2. カレンダー再生成 (Section 3)" & vbCrLf & _
        "  3. カレンダー確定 (年度カレンダーマスタを更新)" & vbCrLf & _
        "  4. カレンダーリセット" & vbCrLf & _
        "  5. 選択セルの営業/休業切替" & vbCrLf & _
        vbCrLf & "番号を入力 (キャンセルで終了):", "カレンダーマクロ", "1")

    Select Case Trim(choice)
        Case "1": RegenHolidayList
        Case "2": BuildCalendarGrid
        Case "3": BuildCalendarMaster
        Case "4": ResetCalendar
        Case "5": ToggleSelected
        Case "": Exit Sub
        Case Else: MsgBox "不正な選択です: " & choice
    End Select
End Sub

' ============================================================
' ユーティリティ
' ============================================================

Function GetSheetV(sName As String) As Worksheet
    Set GetSheetV = ThisWorkbook.Worksheets(sName)
End Function

Function GetFiscalYearV() As Long
    Dim ws As Worksheet
    Set ws = GetSheetV(SHEET_SETTING)
    GetFiscalYearV = CLng(ws.Cells(FY_ROW_VBA, FY_COL_VBA).Value)
End Function

Function NthWeekdayOfMonthV(nYear As Long, nMonth As Long, _
                             nWeekday As Long, nNth As Long) As Date
    Dim d As Date
    d = DateSerial(nYear, nMonth, 1)
    Dim wd0 As Long
    wd0 = Weekday(d) - 1
    Dim offset As Long
    offset = ((nWeekday - wd0 + 7) Mod 7) + (nNth - 1) * 7
    NthWeekdayOfMonthV = DateAdd("d", offset, d)
End Function

Function SpringEquinoxV(nYear As Long) As Date
    Dim dy As Long
    dy = Int(20.8431 + 0.242194 * (nYear - 1980)) - Int((nYear - 1980) / 4)
    SpringEquinoxV = DateSerial(nYear, 3, dy)
End Function

Function AutumnEquinoxV(nYear As Long) As Date
    Dim dy As Long
    dy = Int(23.2488 + 0.242194 * (nYear - 1980)) - Int((nYear - 1980) / 4)
    AutumnEquinoxV = DateSerial(nYear, 9, dy)
End Function

Sub AddHolidayV(ByRef aDates() As Date, ByRef aNames() As String, _
                 ByRef nCount As Long, dDate As Date, sName As String)
    aDates(nCount) = dDate
    aNames(nCount) = sName
    nCount = nCount + 1
End Sub

Function HasDateV(aDates() As Date, nCount As Long, dTarget As Date) As Boolean
    Dim i As Long
    HasDateV = False
    For i = 0 To nCount - 1
        If aDates(i) = dTarget Then
            HasDateV = True
            Exit Function
        End If
    Next i
End Function

Sub SortHolidaysV(ByRef aDates() As Date, ByRef aNames() As String, nCount As Long)
    Dim i As Long, j As Long
    Dim td As Date, tn As String
    For i = 0 To nCount - 2
        For j = 0 To nCount - 2 - i
            If aDates(j) > aDates(j + 1) Then
                td = aDates(j): aDates(j) = aDates(j + 1): aDates(j + 1) = td
                tn = aNames(j): aNames(j) = aNames(j + 1): aNames(j + 1) = tn
            End If
        Next j
    Next i
End Sub

' ============================================================
' 祝日計算
' ============================================================
Sub CalcFiscalYearHolidaysV(nFiscalYear As Long, _
                              ByRef aDates() As Date, _
                              ByRef aNames() As String, _
                              ByRef nCount As Long)
    ReDim aDates(0 To 49)
    ReDim aNames(0 To 49)
    nCount = 0

    Dim ys(1) As Long
    ys(0) = nFiscalYear
    ys(1) = nFiscalYear + 1

    Dim k As Long, y As Long
    For k = 0 To 1
        y = ys(k)
        AddHolidayV aDates, aNames, nCount, DateSerial(y, 1, 1), "元日"
        AddHolidayV aDates, aNames, nCount, NthWeekdayOfMonthV(y, 1, 1, 2), "成人の日"
        AddHolidayV aDates, aNames, nCount, DateSerial(y, 2, 11), "建国記念の日"
        AddHolidayV aDates, aNames, nCount, DateSerial(y, 2, 23), "天皇誕生日"
        AddHolidayV aDates, aNames, nCount, SpringEquinoxV(y), "春分の日"
        AddHolidayV aDates, aNames, nCount, DateSerial(y, 4, 29), "昭和の日"
        AddHolidayV aDates, aNames, nCount, DateSerial(y, 5, 3), "憲法記念日"
        AddHolidayV aDates, aNames, nCount, DateSerial(y, 5, 4), "みどりの日"
        AddHolidayV aDates, aNames, nCount, DateSerial(y, 5, 5), "こどもの日"
        AddHolidayV aDates, aNames, nCount, NthWeekdayOfMonthV(y, 7, 1, 3), "海の日"
        AddHolidayV aDates, aNames, nCount, DateSerial(y, 8, 11), "山の日"
        AddHolidayV aDates, aNames, nCount, NthWeekdayOfMonthV(y, 9, 1, 3), "敬老の日"
        AddHolidayV aDates, aNames, nCount, AutumnEquinoxV(y), "秋分の日"
        AddHolidayV aDates, aNames, nCount, NthWeekdayOfMonthV(y, 10, 1, 2), "スポーツの日"
        AddHolidayV aDates, aNames, nCount, DateSerial(y, 11, 3), "文化の日"
        AddHolidayV aDates, aNames, nCount, DateSerial(y, 11, 23), "勤労感謝の日"
    Next k

    ' 振替休日
    Dim baseCount As Long
    baseCount = nCount
    Dim i As Long
    For i = 0 To baseCount - 1
        If Weekday(aDates(i)) = 1 Then
            Dim newD As Date
            newD = DateAdd("d", 1, aDates(i))
            Do While HasDateV(aDates, nCount, newD)
                newD = DateAdd("d", 1, newD)
            Loop
            AddHolidayV aDates, aNames, nCount, newD, "振替休日"
        End If
    Next i

    SortHolidaysV aDates, aNames, nCount

    ' 国民の休日
    Dim originalCount As Long
    originalCount = nCount
    For i = 0 To originalCount - 2
        If DateDiff("d", aDates(i), aDates(i + 1)) = 2 Then
            Dim middle As Date
            middle = DateAdd("d", 1, aDates(i))
            If Weekday(middle) <> 1 Then
                If Not HasDateV(aDates, nCount, middle) Then
                    AddHolidayV aDates, aNames, nCount, middle, "国民の休日"
                End If
            End If
        End If
    Next i

    SortHolidaysV aDates, aNames, nCount

    ' 年度範囲フィルタ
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
' 公開マクロ 1: 祝日リスト再生成
' ============================================================
Sub RegenHolidayList()
    Dim ws As Worksheet
    Set ws = GetSheetV(SHEET_SETTING)

    Dim fy As Long
    fy = GetFiscalYearV()
    If fy < 2020 Or fy > 2100 Then
        MsgBox "年度 (B4) が不正です: " & fy & vbCrLf & "2020～2100 の整数を入力してください。", _
               vbExclamation, "祝日リスト再生成"
        Exit Sub
    End If

    Dim aDates() As Date
    Dim aNames() As String
    Dim nCount As Long
    CalcFiscalYearHolidaysV fy, aDates, aNames, nCount

    Dim weekdaysJp(6) As String
    weekdaysJp(0) = "日": weekdaysJp(1) = "月": weekdaysJp(2) = "火"
    weekdaysJp(3) = "水": weekdaysJp(4) = "木": weekdaysJp(5) = "金"
    weekdaysJp(6) = "土"

    Dim r As Long
    For r = HOLIDAY_FIRST_ROW_VBA To HOLIDAY_LAST_ROW_VBA
        ws.Cells(r, 1).ClearContents
        ws.Cells(r, 2).ClearContents
        ws.Cells(r, 3).ClearContents
        ws.Cells(r, 4).ClearContents
    Next r

    Dim limit As Long
    limit = nCount
    If limit > 22 Then limit = 22

    Dim i As Long
    For i = 0 To limit - 1
        Dim row As Long
        row = HOLIDAY_FIRST_ROW_VBA + i
        ws.Cells(row, 1).Value = aDates(i)
        ws.Cells(row, 1).NumberFormat = "yyyy-mm-dd"
        ws.Cells(row, 2).Value = weekdaysJp(Weekday(aDates(i)) - 1)
        ws.Cells(row, 3).Value = aNames(i)
        ws.Cells(row, 4).Value = ""
    Next i

    MsgBox "祝日リストを再生成しました (" & limit & " 件)。" & vbCrLf & _
           vbCrLf & "次に Section 2 の D 列で「休業にする」祝日に「○」を入力し、" & _
           vbCrLf & "「カレンダー再生成」を実行してください。", _
           vbInformation, "祝日リスト再生成"
End Sub

' ============================================================
' 公開マクロ 2: 年間カレンダーグリッド再生成
' ============================================================
Sub BuildCalendarGrid()
    Dim ws As Worksheet
    Set ws = GetSheetV(SHEET_SETTING)

    Dim fy As Long
    fy = GetFiscalYearV()
    If fy < 2020 Or fy > 2100 Then
        MsgBox "年度 (B4) が不正です: " & fy, vbExclamation, "カレンダー再生成"
        Exit Sub
    End If

    ' Section 2 から「休業にする」祝日を取得
    Dim closedHolidays() As Date
    ReDim closedHolidays(0 To 30)
    Dim chCount As Long
    chCount = 0
    Dim r As Long
    For r = HOLIDAY_FIRST_ROW_VBA To HOLIDAY_LAST_ROW_VBA
        If Trim(CStr(ws.Cells(r, 4).Value)) = "○" Then
            Dim dv As Variant
            dv = ws.Cells(r, 1).Value
            If IsDate(dv) Then
                closedHolidays(chCount) = CDate(dv)
                chCount = chCount + 1
            End If
        End If
    Next r

    Dim fiscalMonths(11) As Long
    fiscalMonths(0) = 4: fiscalMonths(1) = 5: fiscalMonths(2) = 6
    fiscalMonths(3) = 7: fiscalMonths(4) = 8: fiscalMonths(5) = 9
    fiscalMonths(6) = 10: fiscalMonths(7) = 11: fiscalMonths(8) = 12
    fiscalMonths(9) = 1: fiscalMonths(10) = 2: fiscalMonths(11) = 3

    Application.ScreenUpdating = False

    Dim rowBlock As Long, colBlock As Long
    For rowBlock = 0 To GRID_NUM_ROWS_VBA - 1
        For colBlock = 0 To GRID_NUM_COLS_VBA - 1
            Dim monthIdx As Long
            monthIdx = rowBlock * GRID_NUM_COLS_VBA + colBlock
            Dim m As Long
            m = fiscalMonths(monthIdx)
            Dim y As Long
            If m >= 4 Then
                y = fy
            Else
                y = fy + 1
            End If

            Dim baseRow As Long, baseCol As Long
            baseRow = GRID_FIRST_ROW_VBA + rowBlock * GRID_BLOCK_HEIGHT_VBA
            baseCol = 1 + colBlock * GRID_BLOCK_WIDTH_VBA  ' 1-indexed

            ' 日付セル領域 (baseRow+2 ～ baseRow+7)
            Dim wk As Long, dc As Long
            For wk = 0 To 5
                For dc = 0 To 6
                    Dim cell As Range
                    Set cell = ws.Cells(baseRow + 2 + wk, baseCol + dc)
                    cell.ClearContents
                    cell.Interior.Color = ColorOpenV()
                Next dc
            Next wk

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

                Dim cellD As Range
                Set cellD = ws.Cells(baseRow + 2 + weekRow, baseCol + weekCol)
                cellD.Value = dayN

                Dim curDate As Date
                curDate = DateSerial(y, m, dayN)
                Dim isClosed As Boolean
                isClosed = False
                If Weekday(curDate) = 1 Or Weekday(curDate) = 7 Then
                    isClosed = True
                ElseIf HasDateV(closedHolidays, chCount, curDate) Then
                    isClosed = True
                End If

                If isClosed Then
                    cellD.Interior.Color = ColorClosedV()
                Else
                    cellD.Interior.Color = ColorOpenV()
                End If
            Next dayN
        Next colBlock
    Next rowBlock

    Application.ScreenUpdating = True

    MsgBox "カレンダーグリッドを再生成しました。" & vbCrLf & _
           vbCrLf & "土日は自動で休業日に設定されました。" & vbCrLf & _
           "特別休業日 (お盆・年末年始等) は、各セルを選択して" & vbCrLf & _
           "「選択セルの営業/休業切替」を実行することで個別に設定できます。" & vbCrLf & _
           "完了したら「カレンダー確定」を実行してください。", _
           vbInformation, "カレンダー再生成"
End Sub

' ============================================================
' 公開マクロ 3: カレンダー確定
' ============================================================
Sub BuildCalendarMaster()
    Dim wsSet As Worksheet, wsMst As Worksheet
    Set wsSet = GetSheetV(SHEET_SETTING)
    Set wsMst = GetSheetV(SHEET_MASTER)

    Dim fy As Long
    fy = GetFiscalYearV()
    If fy < 2020 Or fy > 2100 Then
        MsgBox "年度 (B4) が不正です: " & fy, vbExclamation, "カレンダー確定"
        Exit Sub
    End If

    Dim fiscalMonths(11) As Long
    fiscalMonths(0) = 4: fiscalMonths(1) = 5: fiscalMonths(2) = 6
    fiscalMonths(3) = 7: fiscalMonths(4) = 8: fiscalMonths(5) = 9
    fiscalMonths(6) = 10: fiscalMonths(7) = 11: fiscalMonths(8) = 12
    fiscalMonths(9) = 1: fiscalMonths(10) = 2: fiscalMonths(11) = 3

    Dim weekdaysJp(6) As String
    weekdaysJp(0) = "日": weekdaysJp(1) = "月": weekdaysJp(2) = "火"
    weekdaysJp(3) = "水": weekdaysJp(4) = "木": weekdaysJp(5) = "金"
    weekdaysJp(6) = "土"

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Dim totalDays As Long
    totalDays = DateDiff("d", DateSerial(fy, 4, 1), DateSerial(fy + 1, 3, 31)) + 1

    Dim arr() As Variant
    ReDim arr(1 To totalDays, 1 To 4)
    Dim isClosedArr() As Boolean
    ReDim isClosedArr(1 To totalDays)

    Dim dayIdx As Long: dayIdx = 0
    Dim closedDays As Long: closedDays = 0

    Dim monthIdx As Long, m As Long, y As Long
    For monthIdx = 0 To 11
        m = fiscalMonths(monthIdx)
        If m >= 4 Then y = fy Else y = fy + 1

        Application.StatusBar = "処理中... " & y & "年" & m & "月 (" & (monthIdx + 1) & "/12)"

        Dim rowBlock As Long, colBlock As Long
        rowBlock = monthIdx \ GRID_NUM_COLS_VBA
        colBlock = monthIdx Mod GRID_NUM_COLS_VBA
        Dim baseRow As Long, baseCol As Long
        baseRow = GRID_FIRST_ROW_VBA + rowBlock * GRID_BLOCK_HEIGHT_VBA
        baseCol = 1 + colBlock * GRID_BLOCK_WIDTH_VBA

        Dim firstDay As Date
        firstDay = DateSerial(y, m, 1)
        Dim startWd As Long
        startWd = Weekday(firstDay) - 1

        Dim lastDay As Long
        If m = 12 Then lastDay = 31 Else lastDay = Day(DateSerial(y, m + 1, 1) - 1)

        Dim dayN As Long
        For dayN = 1 To lastDay
            Dim pos As Long
            pos = startWd + dayN - 1
            Dim weekRow As Long, weekCol As Long
            weekRow = pos \ 7
            weekCol = pos Mod 7

            Dim gCell As Range
            Set gCell = wsSet.Cells(baseRow + 2 + weekRow, baseCol + weekCol)
            Dim curDate As Date
            curDate = DateSerial(y, m, dayN)
            Dim isClosed As Boolean
            isClosed = (gCell.Interior.Color = ColorClosedV())

            dayIdx = dayIdx + 1
            arr(dayIdx, 1) = curDate
            arr(dayIdx, 2) = weekdaysJp(Weekday(curDate) - 1)
            If isClosed Then
                arr(dayIdx, 3) = "休業日"
                closedDays = closedDays + 1
            Else
                arr(dayIdx, 3) = "営業日"
            End If
            arr(dayIdx, 4) = ""
            isClosedArr(dayIdx) = isClosed
        Next dayN
    Next monthIdx

    ' 値を一括書き込み (365回→1回)
    Dim masterRange As Range
    Set masterRange = wsMst.Range(wsMst.Cells(5, 1), wsMst.Cells(5 + totalDays - 1, 4))
    masterRange.Value = arr
    wsMst.Range(wsMst.Cells(5, 1), wsMst.Cells(5 + totalDays - 1, 1)).NumberFormat = "yyyy-mm-dd"

    ' 色をUnionで一括設定 (1460回→2回)
    Dim rClosed As Range, rOpen As Range
    Dim i As Long
    For i = 1 To totalDays
        Dim rowRange As Range
        Set rowRange = wsMst.Cells(4 + i, 1).Resize(1, 4)
        If isClosedArr(i) Then
            If rClosed Is Nothing Then Set rClosed = rowRange Else Set rClosed = Union(rClosed, rowRange)
        Else
            If rOpen Is Nothing Then Set rOpen = rowRange Else Set rOpen = Union(rOpen, rowRange)
        End If
    Next i
    If Not rClosed Is Nothing Then rClosed.Interior.Color = ColorClosedV()
    If Not rOpen Is Nothing Then rOpen.Interior.ColorIndex = xlNone

    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.CalculateFull

    MsgBox "年度カレンダーマスタを更新しました。" & vbCrLf & _
           vbCrLf & "年度: " & fy & vbCrLf & _
           "総日数: " & totalDays & vbCrLf & _
           "営業日: " & (totalDays - closedDays) & " / 休業日: " & closedDays, _
           vbInformation, "カレンダー確定"
End Sub


' ============================================================
' 公開マクロ 4: カレンダーリセット
' ============================================================
Sub ResetCalendar()
    Dim resp As VbMsgBoxResult
    resp = MsgBox("カレンダー設定をリセットします。" & vbCrLf & _
                  "Section 2 の「休業にする」チェックがすべて空欄になり、" & vbCrLf & _
                  "グリッドが初期状態 (土日のみ赤) に戻ります。" & vbCrLf & vbCrLf & _
                  "実行してよろしいですか？", _
                  vbYesNo + vbQuestion, "カレンダーリセット")
    If resp <> vbYes Then Exit Sub

    Dim ws As Worksheet
    Set ws = GetSheetV(SHEET_SETTING)

    Dim r As Long
    For r = HOLIDAY_FIRST_ROW_VBA To HOLIDAY_LAST_ROW_VBA
        ws.Cells(r, 4).Value = ""
    Next r

    BuildCalendarGrid
End Sub

' ============================================================
' 公開マクロ 5: 選択セルの 営業/休業 切替 (複数選択対応)
' 単一セル / 矩形範囲 (ドラッグ) / 複数範囲 (Ctrl+クリック) のいずれにも対応。
' グリッド範囲外のセルや日数値を持たないセルは自動でスキップ。
' ============================================================
Sub ToggleSelected()
    If TypeName(Selection) <> "Range" Then
        MsgBox "セルを選択してから実行してください。", vbExclamation, "営業/休業切替"
        Exit Sub
    End If

    Dim oSel As Range
    Set oSel = Selection

    If oSel.Worksheet.Name <> SHEET_SETTING Then
        MsgBox "「年度カレンダー設定」シートのグリッドセルを選択してください。", vbExclamation, "営業/休業切替"
        Exit Sub
    End If

    Application.ScreenUpdating = False

    Dim toggled As Long
    toggled = 0
    Dim cellCount As Long
    cellCount = 0

    ' Ctrl+クリックの非連続選択も Areas で網羅
    Dim oArea As Range, oCell As Range
    For Each oArea In oSel.Areas
        For Each oCell In oArea.Cells
            cellCount = cellCount + 1
            If TryToggleCellV(oCell) Then toggled = toggled + 1
        Next oCell
    Next oArea

    Application.ScreenUpdating = True

    If toggled = 0 Then
        MsgBox "切替対象のセルがありませんでした。" & vbCrLf & _
               "Section 3 のグリッド内の日付セルを選択してください。", _
               vbExclamation, "営業/休業切替"
    End If
End Sub

' --- ヘルパー: 1セルをトグル試行 (グリッド範囲内・日数値ありの場合のみ) ---
Function TryToggleCellV(oCell As Range) As Boolean
    TryToggleCellV = False
    On Error GoTo Failed

    Dim r As Long, c As Long
    r = oCell.Row
    c = oCell.Column

    Dim gridLastRow As Long
    gridLastRow = GRID_FIRST_ROW_VBA + GRID_NUM_ROWS_VBA * GRID_BLOCK_HEIGHT_VBA - 1
    Dim gridLastCol As Long
    gridLastCol = GRID_NUM_COLS_VBA * GRID_BLOCK_WIDTH_VBA

    If r < GRID_FIRST_ROW_VBA + 2 Or r > gridLastRow Then Exit Function
    If c < 1 Or c > gridLastCol Then Exit Function

    Dim v As Variant
    v = oCell.Value
    If Not IsNumeric(v) Then Exit Function
    Dim n As Long
    n = CLng(v)
    If n < 1 Or n > 31 Then Exit Function

    Dim bg As Long
    bg = oCell.Interior.Color
    If bg = ColorClosedV() Then
        oCell.Interior.Color = ColorOpenV()
    Else
        oCell.Interior.Color = ColorClosedV()
    End If
    TryToggleCellV = True
    Exit Function
Failed:
    TryToggleCellV = False
End Function
