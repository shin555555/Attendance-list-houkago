# -*- coding: utf-8 -*-
"""
Phase 2: 月次個人出勤簿テンプレートの作成
Phase 1 ブックに 12 か月分の月次シートを追加する。

レイアウト: 1シート = 全利用者 × 1か月（利用者ごとに縦ブロック配置）
  行 1-3:  シートヘッダ（タイトル・営業日数）
  行 4-15: 利用者ナビゲーション（クリックでジャンプ）
  行 16+:  利用者ブロック（37行/人 × 20人）
  列 A-H:  日次データ（日/曜/区分/出社/退社/休憩/労働時間/通所）
  列 J-K:  月次集計・給与計算（右側サマリ）
"""
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

import calendar
from datetime import date
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.formatting.rule import FormulaRule

INPUT_FILE  = "A型出勤簿_2026年度_v1.2.xlsx"
OUTPUT_FILE = "A型出勤簿_2026年度_v7.0.xlsx"

# ============================================================
# スタイル定義
# ============================================================
HEADER_FILL   = PatternFill("solid", fgColor="4472C4")
HEADER_FONT   = Font(bold=True, color="FFFFFF", size=11)
INPUT_FILL    = PatternFill("solid", fgColor="FFF2CC")
CALC_FILL     = PatternFill("solid", fgColor="E7E6E6")
WEEKEND_FILL  = PatternFill("solid", fgColor="FFE4E1", bgColor="FFE4E1")
PENDING_FILL  = PatternFill("solid", fgColor="FFEB9C", bgColor="FFEB9C")
SALARY_FILL   = PatternFill("solid", fgColor="D6E4F0")
NAV_FILL      = PatternFill("solid", fgColor="EDF2F9")   # ナビ背景(極薄青)
EMP_NAV_FILL  = PatternFill("solid", fgColor="F2FCF0")   # 職員ナビ背景(極薄緑)
TITLE_FONT    = Font(bold=True, size=14, color="1F3864")
SECTION_FONT  = Font(bold=True, size=11, color="1F3864")
NOTE_FONT     = Font(italic=True, size=9, color="595959")
TOTAL_FONT    = Font(bold=True, size=12, color="1F3864")
LINK_FONT     = Font(underline="single", color="0563C1", size=10)
GRAY_FILL     = PatternFill("solid", fgColor="D9D9D9")

thin = Side(border_style="thin", color="808080")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
THICK_BOTTOM = Border(left=thin, right=thin, top=thin,
                      bottom=Side(border_style="medium", color="4472C4"))

def style_header(cell):
    cell.fill = HEADER_FILL
    cell.font = HEADER_FONT
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = BORDER

def style_input(cell):
    cell.fill = INPUT_FILL
    cell.border = BORDER
    cell.alignment = Alignment(horizontal="center", vertical="center")

def style_calc(cell):
    cell.fill = CALC_FILL
    cell.border = BORDER
    cell.alignment = Alignment(horizontal="center", vertical="center")

def style_label(cell):
    cell.border = BORDER
    cell.font = Font(size=10)
    cell.alignment = Alignment(horizontal="left", vertical="center")

def style_value(cell, fmt=None):
    cell.border = BORDER
    cell.font = Font(bold=True)
    cell.alignment = Alignment(horizontal="right", vertical="center")
    if fmt:
        cell.number_format = fmt

# ============================================================
# レイアウト定数
# ============================================================
MAX_USERS = 20
NUM_EMPLOYEES = 5        # 社員最大人数 (ID 21〜25)
BLOCK_SIZE = 37          # 行/ブロック
SHEET_HEADER_ROWS = 3    # タイトル+営業日+空行
NAV_ROWS = 13            # ナビヘッダ(1) + エントリ左右10+10(10行) + 空行(1) + 凡例(1)
FIRST_BLOCK_ROW = SHEET_HEADER_ROWS + NAV_ROWS + 1  # = 17

# 列インデックス (1-based)
COL_DAY     = 1   # A
COL_WDAY    = 2   # B
COL_KIND    = 3   # C
COL_IN      = 4   # D
COL_OUT     = 5   # E
COL_BREAK   = 6   # F
COL_HOURS   = 7   # G
COL_COMMUTE = 8   # H (通所マーク: 在宅利用者用)
COL_LABEL   = 10  # J
COL_VALUE   = 11  # K
COL_FLAG_LABEL = 12  # L (「利用料請求:」)
COL_FLAG_VALUE = 13  # M (自動/はい/いいえ)
COL_PAID_HR = 14  # N (時間単位有給: 日ごとの取得時間数)


# ============================================================
# ナビゲーション生成
# ============================================================
def _nav_entry(ws, nav_row, user_id, master_row, block_row, col_offset):
    """ナビゲーション1エントリ分（番号+氏名リンク+支給総額）を配置。"""
    # 支給総額はK列(COL_VALUE=11)のblock_row+16 (v6.0 で+2シフト)
    c0 = col_offset  # 左列: 0, 右列: 5

    # 番号
    c = ws.cell(row=nav_row, column=c0 + 1, value=user_id)
    c.alignment = Alignment(horizontal="center")
    c.border = BORDER
    c.fill = NAV_FILL

    # 氏名（HYPERLINK でジャンプ）
    c = ws.cell(row=nav_row, column=c0 + 2)
    c.value = (
        f'=IF(INDEX(利用者マスタ!B:B,{master_row})<>"",'
        f'HYPERLINK("#A{block_row}",INDEX(利用者マスタ!B:B,{master_row})),"")'
    )
    c.font = LINK_FONT
    c.border = BORDER
    c.fill = NAV_FILL

    # 支給総額
    total_k_row = block_row + 16
    c = ws.cell(row=nav_row, column=c0 + 3)
    c.value = f'=IF(INDEX(利用者マスタ!B:B,{master_row})<>"",K{total_k_row},"")'
    c.number_format = "¥#,##0"
    c.font = Font(bold=True, size=10)
    c.border = BORDER
    c.fill = NAV_FILL
    c.alignment = Alignment(horizontal="right")


def _emp_nav_entry(ws, nav_row, emp_id, master_row, block_row, col_offset=9):
    """職員ナビゲーション1エントリ（番号+氏名リンク+残業時間）を配置。"""
    c0 = col_offset

    c = ws.cell(row=nav_row, column=c0 + 1, value=emp_id)
    c.alignment = Alignment(horizontal="center")
    c.border = BORDER
    c.fill = EMP_NAV_FILL

    c = ws.cell(row=nav_row, column=c0 + 2)
    c.value = (
        f'=IF(INDEX(利用者マスタ!B:B,{master_row})<>"",'
        f'HYPERLINK("#A{block_row}",INDEX(利用者マスタ!B:B,{master_row})),"")'
    )
    c.font = LINK_FONT
    c.border = BORDER
    c.fill = EMP_NAV_FILL

    # 残業時間合計 (K at block_row + 8)
    ot_k_row = block_row + 8
    c = ws.cell(row=nav_row, column=c0 + 3)
    c.value = (
        f'=IF(INDEX(利用者マスタ!B:B,{master_row})<>"",'
        f'IFERROR(K{ot_k_row},0),"")'
    )
    c.number_format = "[h]:mm"
    c.font = Font(bold=True, size=10, color="C00000")
    c.border = BORDER
    c.fill = EMP_NAV_FILL
    c.alignment = Alignment(horizontal="right")


def build_navigation(ws):
    """利用者・職員ナビゲーションを生成。利用者20名(A-G列)＋職員5名(J-L列)。"""
    nav_start = SHEET_HEADER_ROWS + 1  # 行4

    # ── 利用者ナビ ヘッダ ──
    ws.cell(row=nav_start, column=1, value="利用者ナビゲーション").font = SECTION_FONT
    ws.cell(row=nav_start, column=5, value="（クリックでジャンプ）").font = NOTE_FONT

    # 左列: 利用者 1-10 (A-C)、右列: 利用者 11-20 (E-G)
    for i in range(10):
        nav_row = nav_start + 1 + i

        # 左列 (cols A-C)
        uid_l = i + 1
        _nav_entry(ws, nav_row, uid_l, uid_l + 4,
                   FIRST_BLOCK_ROW + i * BLOCK_SIZE, col_offset=0)

        # 右列 (cols E-G) — D列を1列セパレータ
        uid_r = i + 11
        _nav_entry(ws, nav_row, uid_r, uid_r + 4,
                   FIRST_BLOCK_ROW + (i + 10) * BLOCK_SIZE, col_offset=4)

    # 凡例行
    legend_row = nav_start + 11
    ws.cell(row=legend_row, column=1,
            value="※ 利用者マスタに氏名を追加すると自動でリンク・計算が有効になります").font = NOTE_FONT

    # ── 職員ナビ ヘッダ (J-L列) ──
    ws.cell(row=nav_start, column=10, value="職員ナビゲーション").font = SECTION_FONT
    ws.cell(row=nav_start, column=12, value="残業時間").font = NOTE_FONT

    # 職員 ID 21-25 (5名) を rows 5-9 (col_offset=9 → J,K,L列) に配置
    for e in range(NUM_EMPLOYEES):
        emp_id    = 21 + e
        mr        = 25 + e
        block_row = FIRST_BLOCK_ROW + (MAX_USERS + e) * BLOCK_SIZE
        nav_row   = nav_start + 1 + e   # rows 5-9
        _emp_nav_entry(ws, nav_row, emp_id, mr, block_row, col_offset=9)


# ============================================================
# 利用者ブロック生成
# ============================================================
def build_user_block(ws, start_row, user_id, master_row, days_in_month):
    """1利用者分のブロック（37行）を生成する。"""
    r = start_row

    # ── 行0: 利用者情報ヘッダ ──
    ws.cell(row=r, column=1, value=f"▼ 利用者 {user_id}").font = SECTION_FONT
    c = ws.cell(row=r, column=2)
    c.value = f'=IFERROR(INDEX(利用者マスタ!B:B,{master_row}),"")'
    c.font = Font(bold=True, size=11)
    ws.cell(row=r, column=4, value="区分:").font = NOTE_FONT
    ws.cell(row=r, column=5).value = f'=IFERROR(INDEX(利用者マスタ!G:G,{master_row}),"")'  # 通所区分(旧F→G)
    ws.cell(row=r, column=6, value="契約:").font = NOTE_FONT
    ws.cell(row=r, column=7).value = f'=IFERROR(INDEX(利用者マスタ!K:K,{master_row})&"h","")'  # 契約労働時間(旧J→K)

    # 先頭に戻るリンク (I列に移動)
    c = ws.cell(row=r, column=9)
    c.value = '=HYPERLINK("#A1","▲ 先頭へ")'
    c.font = Font(underline="single", color="0563C1", size=9)
    c.alignment = Alignment(horizontal="left")

    # ── 行1: 列ヘッダ ──
    for i, h in enumerate(["日", "曜", "区分", "出社", "退社", "休憩", "労働時間", "通所"], 1):
        style_header(ws.cell(row=r+1, column=i, value=h))
    # N列「時間単位有給」ヘッダ
    style_header(ws.cell(row=r+1, column=COL_PAID_HR, value="時間単位\n有給"))

    # ── 行2〜32: 日次データ (31行) ──
    for d in range(1, 32):
        dr = r + 1 + d

        if d <= days_in_month:
            c = ws.cell(row=dr, column=COL_DAY, value=d)
            c.border = BORDER
            c.alignment = Alignment(horizontal="center")

            c = ws.cell(row=dr, column=COL_WDAY)
            c.value = f'=TEXT(DATE(YEAR($J$1),MONTH($J$1),{d}),"aaa")'
            c.border = BORDER
            c.alignment = Alignment(horizontal="center")

            c = ws.cell(row=dr, column=COL_KIND)
            c.value = (
                f'=IFERROR(INDEX(年度カレンダーマスタ!C:C,'
                f'MATCH(DATE(YEAR($J$1),MONTH($J$1),{d}),'
                f'年度カレンダーマスタ!A:A,0)),"")'
            )
            c.border = BORDER
            c.alignment = Alignment(horizontal="center")
            c.font = Font(size=9)

            c = ws.cell(row=dr, column=COL_IN)
            style_input(c)
            c.number_format = "h:mm"

            c = ws.cell(row=dr, column=COL_OUT)
            style_input(c)
            c.number_format = "h:mm"

            # 丸め後時刻
            n = f"CEILING(D{dr},出社丸め単位)"
            q = f"FLOOR(E{dr},退社丸め単位)"
            # キャップ（契約開始・終了で制限）
            mr = master_row
            cs = f"INDEX(利用者マスタ!L:L,{mr})"   # 契約開始時刻(旧K→L)
            ce = f"INDEX(利用者マスタ!M:M,{mr})"   # 契約終了時刻(旧L→M)
            cap_in = f"MAX({n},{cs})"
            cap_out = f"MIN({q},{ce})"
            bf = f"INDEX(利用者マスタ!N:N,{mr})"   # 休憩適用(旧M→N)

            # F: 休憩 (重なり計算 + 休憩適用フラグ + 通所/在宅区分別休憩テーブル)
            # v7.1: 利用者マスタ G列(通所区分) を見て通所組/在宅組の休憩枠を切替
            region = f"INDEX(利用者マスタ!G:G,{mr})"
            c = ws.cell(row=dr, column=COL_BREAK)
            c.value = (
                f'=IF(OR(D{dr}="欠",D{dr}="有",D{dr}="",E{dr}=""),"",'
                f'IF({bf}<>"はい",0,'
                f'IF({region}="通所",'
                f'(IF(AND(通所開始1<>"",通所終了1<>""),MAX(0,MIN({cap_out},通所終了1)-MAX({cap_in},通所開始1)),0)'
                f'+IF(AND(通所開始2<>"",通所終了2<>""),MAX(0,MIN({cap_out},通所終了2)-MAX({cap_in},通所開始2)),0)'
                f'+IF(AND(通所開始3<>"",通所終了3<>""),MAX(0,MIN({cap_out},通所終了3)-MAX({cap_in},通所開始3)),0)),'
                f'(IF(AND(在宅開始1<>"",在宅終了1<>""),MAX(0,MIN({cap_out},在宅終了1)-MAX({cap_in},在宅開始1)),0)'
                f'+IF(AND(在宅開始2<>"",在宅終了2<>""),MAX(0,MIN({cap_out},在宅終了2)-MAX({cap_in},在宅開始2)),0)'
                f'+IF(AND(在宅開始3<>"",在宅終了3<>""),MAX(0,MIN({cap_out},在宅終了3)-MAX({cap_in},在宅開始3)),0)))))'
            )
            style_calc(c)
            c.number_format = "h:mm"

            # G: 労働時間 (キャップ後退社 - キャップ後出社 - 休憩)
            k = f"F{dr}"
            c = ws.cell(row=dr, column=COL_HOURS)
            c.value = (
                f'=IF(OR(D{dr}="欠",D{dr}="有"),0,'
                f'IF(OR(D{dr}="",E{dr}=""),"",'
                f'MAX(0,{cap_out}-{cap_in}-{k})))'
            )
            style_calc(c)
            c.number_format = "[h]:mm"

            # H: 通所マーク（在宅利用者用、「○」を入力）
            c = ws.cell(row=dr, column=COL_COMMUTE)
            style_input(c)

            # N: 時間単位有給（当日取得した有給の時間数、例: 2, 3）
            c = ws.cell(row=dr, column=COL_PAID_HR)
            style_input(c)
            c.number_format = "0.0"
        else:
            for col in range(1, 9):  # A-H をグレーアウト
                c = ws.cell(row=dr, column=col)
                c.border = BORDER
                c.fill = GRAY_FILL
            # N列もグレーアウト
            c = ws.cell(row=dr, column=COL_PAID_HR)
            c.border = BORDER
            c.fill = GRAY_FILL

    # ── 右側サマリ (J=ラベル, K=値) ──
    # v7.0 レイアウト (施設利用料を支給総額の2行下へ分離):
    #   r+1: ヘッダ (月次集計 / 値)
    #   r+2: 出勤日数
    #   r+3: 欠勤日数
    #   r+4: 有給日数 (全日有給 COUNTIF(D,"有") のみ)
    #   r+5: 総労働時間
    #   r+6: 時間単位有給(h)
    #   r+7: 時間単位有給内訳 (赤字)
    #   r+8: (空行)
    #   r+9: 給与計算ヘッダ
    #   r+10: 基本給
    #   r+11: 有給支給額
    #   r+12: 時間単位有給支給額
    #   r+13: 皆勤手当
    #   r+14: 交通費
    #   r+15: (空行)
    #   r+16: 支給総額 (施設利用料を含まない)
    #   r+17: (空行)
    #   r+18: 施設利用料 (支給総額とは独立表示)
    first_day = r + 2
    last_day  = r + 1 + days_in_month

    style_header(ws.cell(row=r+1, column=COL_LABEL, value="月次集計"))
    style_header(ws.cell(row=r+1, column=COL_VALUE, value="値"))

    metrics = [
        ("出勤日数",       f'=COUNTIF(G{first_day}:G{last_day},">"&0)', None),
        ("欠勤日数",       f'=COUNTIF(D{first_day}:D{last_day},"欠")',  None),
        ("有給日数",       f'=COUNTIF(D{first_day}:D{last_day},"有")',  None),
        ("総労働時間",     f'=SUM(G{first_day}:G{last_day})',           "[h]:mm"),
        ("時間単位有給(h)", f'=SUM(N{first_day}:N{last_day})',           "0.0"),
    ]
    for i, (label, formula, fmt) in enumerate(metrics):
        mr_row = r + 2 + i
        style_label(ws.cell(row=mr_row, column=COL_LABEL, value=label))
        style_value(ws.cell(row=mr_row, column=COL_VALUE, value=formula), fmt)

    # r+7: 時間単位有給 内訳（赤字・TEXTJOIN で生成）
    breakdown_row = r + 7
    c = ws.cell(row=breakdown_row, column=COL_LABEL, value="内訳")
    c.border = BORDER
    c.font = Font(size=9, color="C00000")
    c.alignment = Alignment(horizontal="left", vertical="center")
    c = ws.cell(row=breakdown_row, column=COL_VALUE)
    # LibreOffice は IF の implicit array 評価が不安定なため、
    # 各日の IF 式を並べて TEXTJOIN に渡す (配列数式回避)。
    # _xlfn. プレフィックスは Excel 2016+ 新関数の .xlsx 互換形式
    # (LibreOffice もこのプレフィックス有り/無し両方を認識するが、
    #  openpyxl 経由では明示的に付けないと LibreOffice で #NAME? になる)
    parts = [
        f'IF(N{dr}>0,A{dr}&"日"&N{dr}&"時間有休","")'
        for dr in range(first_day, last_day + 1)
    ]
    c.value = '=_xlfn.TEXTJOIN("、",TRUE,' + ",".join(parts) + ')'
    c.font = Font(size=9, color="C00000")
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
    c.border = BORDER

    # r+8: 空行
    ws.cell(row=r+8, column=COL_LABEL).border = BORDER
    ws.cell(row=r+8, column=COL_VALUE).border = BORDER

    # r+9: 給与計算ヘッダ
    for col in [COL_LABEL, COL_VALUE]:
        c = ws.cell(row=r+9, column=col)
        c.fill = SALARY_FILL
        c.border = BORDER
    ws.cell(row=r+9, column=COL_LABEL, value="給与計算").font = SECTION_FONT
    ws.cell(row=r+9, column=COL_VALUE, value="金額").font = Font(bold=True, size=10)

    hours_cell       = f"K{r+5}"
    days_cell        = f"K{r+2}"
    absent_cell      = f"K{r+3}"
    leave_cell       = f"K{r+4}"
    hourly_leave_cell = f"K{r+6}"  # 時間単位有給合計(h)
    mr = master_row

    salary_items = [
        ("基本給",
         f'={hours_cell}*24*基本時給',
         "¥#,##0"),
        ("有給支給額",
         f'={leave_cell}*基本時給*IFERROR(INDEX(利用者マスタ!K:K,{mr}),0)',  # 契約労働時間(旧J→K)
         "¥#,##0"),
        ("時間単位有給支給額",
         f'={hourly_leave_cell}*基本時給',
         "¥#,##0"),
        ("皆勤手当",
         f'=IF(AND({days_cell}>0,{absent_cell}=0),皆勤手当額,0)',
         "¥#,##0"),
        ("交通費",
         f'=IFERROR(IF(INDEX(利用者マスタ!I:I,{mr})<>"",'         # 個別月額上限(旧H→I)
         f'MIN(IF(INDEX(利用者マスタ!G:G,{mr})="在宅",COUNTIF(H{first_day}:H{last_day},"○"),{days_cell})*INDEX(利用者マスタ!H:H,{mr}),INDEX(利用者マスタ!I:I,{mr})),'  # 通所区分(旧F→G), 往復交通費(旧G→H)
         f'IF(INDEX(利用者マスタ!G:G,{mr})="通所",'               # 通所区分(旧F→G)
         f'MIN({days_cell}*INDEX(利用者マスタ!H:H,{mr}),通所組交通費上限),'  # 往復交通費(旧G→H)
         f'COUNTIF(H{first_day}:H{last_day},"○")*INDEX(利用者マスタ!H:H,{mr}))),0)',  # 往復交通費(旧G→H)
         "¥#,##0"),
    ]
    for i, (label, formula, fmt) in enumerate(salary_items):
        sr = r + 10 + i
        style_label(ws.cell(row=sr, column=COL_LABEL, value=label))
        style_value(ws.cell(row=sr, column=COL_VALUE, value=formula), fmt)

    # r+15: 空行（支給総額との区切り）
    ws.cell(row=r+15, column=COL_LABEL).border = BORDER
    ws.cell(row=r+15, column=COL_VALUE).border = BORDER

    # r+16: 支給総額 (v7.0: 施設利用料を含まない)
    # = 基本給 + 有給支給額 + 時間単位有給支給額 + 皆勤手当 + 交通費
    # 利用料請求フラグ(M列):
    #   いいえ → 空白
    #   はい   → 強制計算
    #   自動(それ以外) → 出勤日数>0 or 有給日数>0 or 時間単位有給(h)>0 のとき計算、それ以外は空白
    total_row = r + 16
    c = ws.cell(row=total_row, column=COL_LABEL, value="支給総額")
    c.font = TOTAL_FONT
    c.border = THICK_BOTTOM

    calc_expr = f'K{r+10}+K{r+11}+K{r+12}+K{r+13}+K{r+14}'
    c = ws.cell(row=total_row, column=COL_VALUE)
    c.value = (
        f'=IF(M{total_row}="いいえ","",'
        f'IF(OR(M{total_row}="はい",{days_cell}>0,{leave_cell}>0,{hourly_leave_cell}>0),'
        f'{calc_expr},""))'
    )
    c.font = TOTAL_FONT
    c.number_format = "¥#,##0"
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.border = THICK_BOTTOM

    # ── 利用料請求フラグ（L列=ラベル, M列=値） ──
    c = ws.cell(row=total_row, column=COL_FLAG_LABEL, value="利用料請求:")
    c.font = NOTE_FONT
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.border = BORDER

    c = ws.cell(row=total_row, column=COL_FLAG_VALUE, value="自動")
    c.font = Font(bold=True, size=10, color="1F3864")
    c.fill = INPUT_FILL
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = BORDER

    # r+17: 空行（支給総額と施設利用料の区切り）
    ws.cell(row=r+17, column=COL_LABEL).border = BORDER
    ws.cell(row=r+17, column=COL_VALUE).border = BORDER

    # r+18: 施設利用料 (支給総額とは独立に表示)
    facil_row = r + 18
    style_label(ws.cell(row=facil_row, column=COL_LABEL, value="施設利用料"))
    style_value(
        ws.cell(row=facil_row, column=COL_VALUE,
                value=f'=IFERROR(INDEX(利用者マスタ!J:J,{mr}),0)'),
        "¥#,##0"
    )


# ============================================================
# 社員ブロック生成 (v7.0 D-025)
# ============================================================
def build_employee_block(ws, start_row, emp_id, master_row, days_in_month):
    """社員1名分のブロック（37行）を生成する。
    利用者ブロックと同じ日次入力レイアウトだが、給与計算は省略し
    残業時間・有休/残業内訳テキストを出力する。
    master_row = emp_id + 4 (利用者マスタ内の行番号 1-indexed)
    """
    r = start_row
    mr = master_row

    # ── 行0: 社員情報ヘッダ ──
    ws.cell(row=r, column=1, value=f"▼ 社員 {emp_id}").font = SECTION_FONT
    c = ws.cell(row=r, column=2)
    c.value = f'=IFERROR(INDEX(利用者マスタ!B:B,{mr}),"")'
    c.font = Font(bold=True, size=11)
    ws.cell(row=r, column=4, value="種別:").font = NOTE_FONT
    ws.cell(row=r, column=5).value = f'=IFERROR(INDEX(利用者マスタ!D:D,{mr}),"")'  # 種別
    ws.cell(row=r, column=6, value="契約:").font = NOTE_FONT
    ws.cell(row=r, column=7).value = f'=IFERROR(INDEX(利用者マスタ!K:K,{mr})&"h","")'  # 契約労働時間

    c = ws.cell(row=r, column=9)
    c.value = '=HYPERLINK("#A1","▲ 先頭へ")'
    c.font = Font(underline="single", color="0563C1", size=9)
    c.alignment = Alignment(horizontal="left")

    # ── 行1: 列ヘッダ (利用者ブロックと同一) ──
    for i, h in enumerate(["日", "曜", "区分", "出社", "退社", "休憩", "労働時間", "通所"], 1):
        style_header(ws.cell(row=r+1, column=i, value=h))
    style_header(ws.cell(row=r+1, column=COL_PAID_HR, value="時間単位\n有給"))

    # ── 行2〜32: 日次データ (利用者ブロックと同一) ──
    for d in range(1, 32):
        dr = r + 1 + d
        if d <= days_in_month:
            c = ws.cell(row=dr, column=COL_DAY, value=d)
            c.border = BORDER
            c.alignment = Alignment(horizontal="center")

            c = ws.cell(row=dr, column=COL_WDAY)
            c.value = f'=TEXT(DATE(YEAR($J$1),MONTH($J$1),{d}),"aaa")'
            c.border = BORDER
            c.alignment = Alignment(horizontal="center")

            c = ws.cell(row=dr, column=COL_KIND)
            c.value = (
                f'=IFERROR(INDEX(年度カレンダーマスタ!C:C,'
                f'MATCH(DATE(YEAR($J$1),MONTH($J$1),{d}),'
                f'年度カレンダーマスタ!A:A,0)),"")'
            )
            c.border = BORDER
            c.alignment = Alignment(horizontal="center")
            c.font = Font(size=9)

            c = ws.cell(row=dr, column=COL_IN)
            style_input(c)
            c.number_format = "h:mm"

            c = ws.cell(row=dr, column=COL_OUT)
            style_input(c)
            c.number_format = "h:mm"

            # v7.2: 正社員のみ 0:15 単位で丸め (種別判定で分岐)。パート・利用者は 0:30 のまま。
            kind = f'INDEX(利用者マスタ!D:D,{mr})'
            in_unit  = f'IF({kind}="正社員",出社丸め単位_社員,出社丸め単位)'
            out_unit = f'IF({kind}="正社員",退社丸め単位_社員,退社丸め単位)'
            n = f"CEILING(D{dr},{in_unit})"
            q = f"FLOOR(E{dr},{out_unit})"
            cs = f"INDEX(利用者マスタ!L:L,{mr})"   # 契約開始時刻
            # 社員: 契約終了キャップなし → 残業を記録できる
            cap_in  = f"MAX({n},{cs})"
            cap_out = q   # 退社丸め後の実時刻（上限キャップ不要）
            bf = f"INDEX(利用者マスタ!N:N,{mr})"   # 休憩適用

            # v7.1: 社員も通所/在宅区分別休憩テーブルに対応
            # v7.2: 社員のみ D="公"（公休）を 欠/有 と同様に扱う（休憩=空、労働=0）
            region = f"INDEX(利用者マスタ!G:G,{mr})"
            c = ws.cell(row=dr, column=COL_BREAK)
            c.value = (
                f'=IF(OR(D{dr}="欠",D{dr}="有",D{dr}="公",D{dr}="",E{dr}=""),"",'
                f'IF({bf}<>"はい",0,'
                f'IF({region}="通所",'
                f'(IF(AND(通所開始1<>"",通所終了1<>""),MAX(0,MIN({cap_out},通所終了1)-MAX({cap_in},通所開始1)),0)'
                f'+IF(AND(通所開始2<>"",通所終了2<>""),MAX(0,MIN({cap_out},通所終了2)-MAX({cap_in},通所開始2)),0)'
                f'+IF(AND(通所開始3<>"",通所終了3<>""),MAX(0,MIN({cap_out},通所終了3)-MAX({cap_in},通所開始3)),0)),'
                f'(IF(AND(在宅開始1<>"",在宅終了1<>""),MAX(0,MIN({cap_out},在宅終了1)-MAX({cap_in},在宅開始1)),0)'
                f'+IF(AND(在宅開始2<>"",在宅終了2<>""),MAX(0,MIN({cap_out},在宅終了2)-MAX({cap_in},在宅開始2)),0)'
                f'+IF(AND(在宅開始3<>"",在宅終了3<>""),MAX(0,MIN({cap_out},在宅終了3)-MAX({cap_in},在宅開始3)),0)))))'
            )
            style_calc(c)
            c.number_format = "h:mm"

            c = ws.cell(row=dr, column=COL_HOURS)
            c.value = (
                f'=IF(OR(D{dr}="欠",D{dr}="有",D{dr}="公"),0,'
                f'IF(OR(D{dr}="",E{dr}=""),"",'
                f'MAX(0,{cap_out}-{cap_in}-F{dr})))'
            )
            style_calc(c)
            c.number_format = "[h]:mm"

            c = ws.cell(row=dr, column=COL_COMMUTE)
            style_input(c)

            c = ws.cell(row=dr, column=COL_PAID_HR)
            style_input(c)
            c.number_format = "0.0"
        else:
            for col in range(1, 9):
                c = ws.cell(row=dr, column=col)
                c.border = BORDER
                c.fill = GRAY_FILL
            c = ws.cell(row=dr, column=COL_PAID_HR)
            c.border = BORDER
            c.fill = GRAY_FILL

    # ── 右側サマリ (J=ラベル, K=値) ──
    # 社員レイアウト (v7.0):
    #   r+1: ヘッダ
    #   r+2: 出勤日数
    #   r+3: 欠勤日数
    #   r+4: 有給日数
    #   r+5: 総労働時間
    #   r+6: 時間単位有給(h)
    #   r+7: 有休内訳テキスト (全日有給+時間単位有給、赤字)
    #   r+8: 残業時間合計 (赤字)
    #   r+9: 残業内訳テキスト (赤字)
    #   r+10〜r+16: 空行 (給与計算なし)
    first_day = r + 2
    last_day  = r + 1 + days_in_month

    style_header(ws.cell(row=r+1, column=COL_LABEL, value="月次集計"))
    style_header(ws.cell(row=r+1, column=COL_VALUE, value="値"))

    metrics = [
        ("出勤日数",        f'=COUNTIF(G{first_day}:G{last_day},">"&0)', None),
        ("欠勤日数",        f'=COUNTIF(D{first_day}:D{last_day},"欠")',  None),
        ("有給日数",        f'=COUNTIF(D{first_day}:D{last_day},"有")',  None),
        ("総労働時間",      f'=SUM(G{first_day}:G{last_day})',           "[h]:mm"),
        ("時間単位有給(h)", f'=SUM(N{first_day}:N{last_day})',           "0.0"),
    ]
    for i, (label, formula, fmt) in enumerate(metrics):
        mr_row = r + 2 + i
        style_label(ws.cell(row=mr_row, column=COL_LABEL, value=label))
        style_value(ws.cell(row=mr_row, column=COL_VALUE, value=formula), fmt)

    # r+7: 有休内訳テキスト (全日有給 + 時間単位有給の統合)
    # 形式: "14日有休、16日2時間有休(有休時間合計7時間)"
    contract_ref = f'INDEX(利用者マスタ!K:K,{mr})'  # 契約労働時間
    breakdown_row = r + 7
    c = ws.cell(row=breakdown_row, column=COL_LABEL, value="有休内訳")
    c.border = BORDER
    c.font = Font(size=9, color="C00000")
    c.alignment = Alignment(horizontal="left", vertical="center")
    c = ws.cell(row=breakdown_row, column=COL_VALUE)
    leave_parts = []
    for dr in range(first_day, last_day + 1):
        leave_parts.append(f'IF(D{dr}="有",A{dr}&"日有休","")')
        leave_parts.append(f'IF(N{dr}>0,A{dr}&"日"&N{dr}&"時間有休","")')
    total_h = f'K{r+4}*{contract_ref}+K{r+6}'
    suffix = f'&IF(({total_h})>0,"(有休時間合計"&TEXT({total_h},"0")&"時間)","")'
    c.value = ('=_xlfn.TEXTJOIN("、",TRUE,' + ','.join(leave_parts) + ')' + suffix)
    c.font = Font(size=9, color="C00000")
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
    c.border = BORDER

    # r+8: 残業時間合計
    # = SUMPRODUCT((G - contract/24) * ((G - contract/24) > 0))
    ot_row = r + 8
    c = ws.cell(row=ot_row, column=COL_LABEL, value="残業時間合計")
    c.border = BORDER
    c.font = Font(size=10, color="C00000", bold=True)
    c.alignment = Alignment(horizontal="left", vertical="center")
    c = ws.cell(row=ot_row, column=COL_VALUE)
    # IF(ISNUMBER(G), G, 0) で空セル/テキスト("") を 0 に変換してから計算。
    # LibreOffice では IFERROR が SUMPRODUCT 内で要素単位評価されない互換問題があるため
    # ISNUMBER チェックを使用する。
    _v  = f'INDEX(利用者マスタ!K:K,{mr})/24'
    _ng = f'IF(ISNUMBER(G{first_day}:G{last_day}),G{first_day}:G{last_day},0)'
    c.value = f'=SUMPRODUCT(({_ng}-{_v})*(({_ng}-{_v})>0))'
    c.font = Font(bold=True, color="C00000")
    c.number_format = "[h]:mm"
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.border = BORDER

    # r+9: 残業内訳テキスト
    # 形式: "30日1.5時間31日1.5時間残業(残業合計3時間)"
    otb_row = r + 9
    c = ws.cell(row=otb_row, column=COL_LABEL, value="残業内訳")
    c.border = BORDER
    c.font = Font(size=9, color="C00000")
    c.alignment = Alignment(horizontal="left", vertical="center")
    c = ws.cell(row=otb_row, column=COL_VALUE)
    ot_parts = []
    for dr in range(first_day, last_day + 1):
        # IF(ISNUMBER(G), G, 0) で空/テキストを 0 に変換してから残業計算
        # (G - contract/24) > 0 のときのみ表示
        _ot = f'(IF(ISNUMBER(G{dr}),G{dr},0)-{contract_ref}/24)'
        ot_parts.append(
            f'IF({_ot}>0,A{dr}&"日"&TEXT({_ot}*24,"0.#")&"時間","")'
        )
    ot_total_ref  = f'K{ot_row}'            # K{r+8} = 残業時間合計 (ot_row = r+8)
    ot_total_safe = f'IFERROR({ot_total_ref},0)'  # K{r+8} が #VALUE! でも安全
    c.value = (
        '=_xlfn.TEXTJOIN("",TRUE,' + ','.join(ot_parts) + ')'
        + f'&IF({ot_total_safe}>0,"残業(残業合計"&TEXT({ot_total_safe}*24,"0.#")&"時間)","")'
    )
    c.font = Font(size=9, color="C00000")
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
    c.border = BORDER

    # r+10〜r+16: 空行 (正社員は給与計算なし、枠線のみ)
    # v7.2: パート (種別="パート") のみ r+13/r+14 に交通費あり日・交通費を表示
    kind_ref = f'INDEX(利用者マスタ!D:D,{mr})'
    fare_ref = f'INDEX(利用者マスタ!H:H,{mr})'  # 往復交通費

    for off in range(10, 17):
        ws.cell(row=r+off, column=COL_LABEL).border = BORDER
        ws.cell(row=r+off, column=COL_VALUE).border = BORDER

    # r+13: 交通費あり日 (パートのみ、H列COUNTIF)
    pl_row = r + 13
    c = ws.cell(row=pl_row, column=COL_LABEL)
    c.value = f'=IF({kind_ref}="パート","交通費あり日","")'
    c.border = BORDER
    c.font = Font(size=10)
    c.alignment = Alignment(horizontal="left", vertical="center")
    c = ws.cell(row=pl_row, column=COL_VALUE)
    c.value = (
        f'=IF({kind_ref}="パート",'
        f'COUNTIF(H{first_day}:H{last_day},"○"),"")'
    )
    c.border = BORDER
    c.font = Font(size=10)
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.number_format = "0"

    # r+14: 交通費 (パートのみ、H列COUNTIF × 往復交通費、個別上限なし)
    pf_row = r + 14
    c = ws.cell(row=pf_row, column=COL_LABEL)
    c.value = f'=IF({kind_ref}="パート","交通費","")'
    c.border = BORDER
    c.font = Font(size=10)
    c.alignment = Alignment(horizontal="left", vertical="center")
    c = ws.cell(row=pf_row, column=COL_VALUE)
    c.value = (
        f'=IF({kind_ref}="パート",'
        f'COUNTIF(H{first_day}:H{last_day},"○")*{fare_ref},"")'
    )
    c.border = BORDER
    c.font = Font(size=10)
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.number_format = "¥#,##0"


# ============================================================
# 月次シート生成
# ============================================================
def build_monthly_sheet(wb, year, month):
    """1か月分の月次出勤簿シートを生成する。"""
    sheet_name = f"{year}-{month:02d}"
    ws = wb.create_sheet(sheet_name)
    days_in_month = calendar.monthrange(year, month)[1]

    # 列幅
    for col, w in {'A': 16, 'B': 12, 'C': 8, 'D': 9, 'E': 9,
                   'F': 10, 'G': 12, 'H': 6, 'I': 2,
                   'J': 14, 'K': 22, 'L': 11, 'M': 8,
                   'N': 8}.items():
        ws.column_dimensions[col].width = w

    # ── シートヘッダ (行1-3) ──
    ws['A1'] = f"{year}年{month:02d}月 出勤簿"
    ws['A1'].font = TITLE_FONT

    ws['J1'] = date(year, month, 1)
    ws['J1'].number_format = "yyyy-mm-dd"
    ws['J1'].font = Font(color="FFFFFF", size=1)

    ws['A2'] = "当月営業日数:"
    ws['A2'].font = Font(bold=True)
    ws['B2'] = (
        '=COUNTIFS(年度カレンダーマスタ!A:A,">="&$J$1,'
        '年度カレンダーマスタ!A:A,"<="&EOMONTH($J$1,0),'
        '年度カレンダーマスタ!C:C,"営業日")'
    )
    ws['C2'] = "日"

    # ── ナビゲーション (行4-15) ──
    build_navigation(ws)

    # ── 利用者ブロック (行16+, 20名分) ──
    for u in range(MAX_USERS):
        block_row  = FIRST_BLOCK_ROW + u * BLOCK_SIZE
        master_row = u + 5
        build_user_block(ws, block_row, u + 1, master_row, days_in_month)

    # ── 社員ブロック (v7.0, 5名分) ──
    for e in range(NUM_EMPLOYEES):
        emp_idx    = MAX_USERS + e                      # 0-indexed: 20〜24
        block_row  = FIRST_BLOCK_ROW + emp_idx * BLOCK_SIZE
        master_row = 25 + e                             # ID 21〜25 → masterRow 25〜29
        build_employee_block(ws, block_row, 21 + e, master_row, days_in_month)

    # ── 条件付き書式: 休業日/未確定 (利用者 + 社員) ──
    for u in range(MAX_USERS + NUM_EMPLOYEES):
        br = FIRST_BLOCK_ROW + u * BLOCK_SIZE
        first = br + 2
        last  = br + 32
        rng   = f"A{first}:H{last}"
        ws.conditional_formatting.add(rng,
            FormulaRule(formula=[f'$C{first}="休業日"'], fill=WEEKEND_FILL))
        ws.conditional_formatting.add(rng,
            FormulaRule(formula=[f'$C{first}="未確定"'], fill=PENDING_FILL))

    ws.freeze_panes = "A4"

    # ── H列「通所」ドロップダウン（「○」のみ選択可） ──
    from openpyxl.worksheet.datavalidation import DataValidation
    for u in range(MAX_USERS + NUM_EMPLOYEES):
        br = FIRST_BLOCK_ROW + u * BLOCK_SIZE
        first_h = br + 2
        last_h  = br + 1 + days_in_month
        dv = DataValidation(type="list", formula1='"\u25cb"', allow_blank=True)
        dv.showDropDown = False
        dv.add(f"H{first_h}:H{last_h}")
        ws.add_data_validation(dv)

    # ── M列「利用料請求」ドロップダウン（利用者のみ） ──
    dv_flag = DataValidation(type="list", formula1='"自動,はい,いいえ"', allow_blank=True)
    dv_flag.showDropDown = False
    for u in range(MAX_USERS):
        br = FIRST_BLOCK_ROW + u * BLOCK_SIZE
        total_row = br + 16
        dv_flag.add(f"M{total_row}")
    ws.add_data_validation(dv_flag)

    # ── N列「時間単位有給」数値バリデーション（利用者 + 社員） ──
    dv_hr = DataValidation(
        type="decimal",
        operator="between",
        formula1="0",
        formula2="8",
        allow_blank=True,
    )
    dv_hr.errorTitle = "入力エラー"
    dv_hr.error = "時間単位有給は 0〜8 の数値で入力してください"
    for u in range(MAX_USERS + NUM_EMPLOYEES):
        br = FIRST_BLOCK_ROW + u * BLOCK_SIZE
        first_n = br + 2
        last_n  = br + 1 + days_in_month
        dv_hr.add(f"N{first_n}:N{last_n}")
    ws.add_data_validation(dv_hr)

    print(f"  ✓ {sheet_name} ({days_in_month}日)")
    return ws


# ============================================================
# メイン
# ============================================================
print(f"📂 読み込み: {INPUT_FILE}")
wb = load_workbook(INPUT_FILE)

for sn in list(wb.sheetnames):
    if len(sn) == 7 and sn[4] == '-':
        del wb[sn]

print("\n📝 月次出勤簿シート作成中...")
months = [(2026, m) for m in range(4, 13)] + [(2027, m) for m in range(1, 4)]

for year, month in months:
    build_monthly_sheet(wb, year, month)

ws_readme = wb["README"]
ws_readme['B3'] = "【バージョン】 v7.0"

wb.save(OUTPUT_FILE)
print(f"\n✅ 保存完了: {OUTPUT_FILE}")
print(f"   シート数: {len(wb.sheetnames)}")
print(f"   シート: {wb.sheetnames}")
