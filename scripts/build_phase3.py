# -*- coding: utf-8 -*-
"""
Phase 3: 集計・出力シートの追加
Phase 2 ブック (v2.0) に以下の3シートを追加する:
  1. 月間勤務表（シフト俯瞰） - 20名×31日マトリクス、月選択ドロップダウン
  2. 年間ダッシュボード        - 月別総括 + 利用者別×12か月マトリクス
  3. 社労士サマリ（月次提出用） - A4印刷対応の月次給与サマリ

出力: A型出勤簿_2026年度_v3.0.xlsx
"""
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

INPUT_FILE  = "A型出勤簿_2026年度_v7.0.xlsx"
OUTPUT_FILE = "A型出勤簿_2026年度_v7.0.xlsx"

# ============================================================
# Phase 2 レイアウト定数（build_phase2.py と一致させる）
# ============================================================
MAX_USERS       = 20
NUM_EMPLOYEES   = 5    # v7.0: 社員 (ID 21〜25)
BLOCK_SIZE      = 37
FIRST_BLOCK_ROW = 17

# ブロック内オフセット（block_start + offset → J列のセル行）
# v6.0 レイアウト (時間単位有給対応、+2 シフト)
OFF_ATTEND  = 2    # 出勤日数
OFF_ABSENT  = 3    # 欠勤日数
OFF_LEAVE   = 4    # 有給日数 (全日有給のみ)
OFF_HOURS   = 5    # 総労働時間
OFF_HLEAVE  = 6    # 時間単位有給合計(h)       ← v6.0 新規
OFF_HBREAK  = 7    # 時間単位有給内訳 (文字列) ← v6.0 新規
# 社員専用オフセット (v7.0)
OFF_EMP_HLEAVE_BREAK = 7   # 有休内訳テキスト (利用者のOFF_HBREAKと同位置)
OFF_EMP_OT_TOTAL     = 8   # 残業時間合計
OFF_EMP_OT_BREAK     = 9   # 残業内訳テキスト

OFF_BASE    = 10   # 基本給
OFF_LPAY    = 11   # 有給支給額
OFF_HPAY    = 12   # 時間単位有給支給額
OFF_BONUS   = 13   # 皆勤手当
OFF_COMMUTE = 14   # 交通費
OFF_TOTAL   = 16   # 支給総額 (v7.0: 施設利用料を含まない)
OFF_FACIL   = 18   # 施設利用料 (v7.0: 支給総額の2行下へ分離)

# 12か月分のシート名
MONTHS = [(2026, m) for m in range(4, 13)] + [(2027, m) for m in range(1, 4)]
SHEET_NAMES = [f"{y}-{m:02d}" for y, m in MONTHS]

# ============================================================
# スタイル定義
# ============================================================
HEADER_FILL   = PatternFill("solid", fgColor="4472C4")
HEADER_FONT   = Font(bold=True, color="FFFFFF", size=11)
INPUT_FILL    = PatternFill("solid", fgColor="FFF2CC")
CALC_FILL     = PatternFill("solid", fgColor="E7E6E6")
SALARY_FILL   = PatternFill("solid", fgColor="D6E4F0")
SUMMARY_FILL  = PatternFill("solid", fgColor="EDF2F9")
TITLE_FONT    = Font(bold=True, size=14, color="1F3864")
SECTION_FONT  = Font(bold=True, size=11, color="1F3864")
NOTE_FONT     = Font(italic=True, size=9, color="595959")
TOTAL_FONT    = Font(bold=True, size=12, color="1F3864")

thin = Side(border_style="thin", color="808080")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
THICK_BOTTOM = Border(left=thin, right=thin, top=thin,
                      bottom=Side(border_style="medium", color="4472C4"))


def style_header(cell):
    cell.fill = HEADER_FILL
    cell.font = HEADER_FONT
    cell.alignment = Alignment(horizontal="center", vertical="center",
                               wrap_text=True)
    cell.border = BORDER


def style_cell(cell, bold=False):
    cell.border = BORDER
    cell.alignment = Alignment(horizontal="center", vertical="center")
    if bold:
        cell.font = Font(bold=True)


# ============================================================
# ヘルパー関数
# ============================================================
def iref(col, row, month_cell="$B$2"):
    """月選択セル経由の INDIRECT 参照を生成する。"""
    return 'INDIRECT("\'"&' + month_cell + '&"\'!' + str(col) + str(row) + '")'


def user_row(u, offset):
    """ユーザー u (0-indexed) の月次シート内セル行番号を返す。"""
    return FIRST_BLOCK_ROW + u * BLOCK_SIZE + offset


def sum_users(sheet_name, offset, col="K"):
    """指定シートの全ユーザー(氏名ありのみ)の指定メトリクスを合計する数式。

    IFERROR(N(ref),0) で "" (未入力月の支給総額) も 0 として扱う。
    N() は空文字/テキストを 0 に変換し、エラーは IFERROR が捕捉する。
    """
    parts = []
    for u in range(MAX_USERS):
        mr = u + 5
        row = user_row(u, offset)
        ref = "'" + sheet_name + "'!" + col + str(row)
        part = ('IF(INDEX(利用者マスタ!B:B,' + str(mr) + ')<>"",'
                'IFERROR(N(' + ref + '),0),0)')
        parts.append(part)
    return "=" + "+".join(parts)


def user_ref(sheet_name, u, offset, col="K"):
    """指定シートの1ユーザーのメトリクス参照（氏名チェック + IFERROR付き）。"""
    mr = u + 5
    row = user_row(u, offset)
    ref = "'" + sheet_name + "'!" + col + str(row)
    return ('=IF(INDEX(利用者マスタ!B:B,' + str(mr) + ')<>"",'
            'IFERROR(' + ref + ',0),"")')


def emp_row(e, offset):
    """社員 e (0-indexed) の月次シート内セル行番号を返す (v7.0)。"""
    return FIRST_BLOCK_ROW + (MAX_USERS + e) * BLOCK_SIZE + offset


def emp_ref_text(sheet_name, e, offset, col="K"):
    """社員の K列テキスト参照（氏名チェック付き、0 変換なし）。"""
    mr = 25 + e   # 社員マスタ行 25〜29
    row = emp_row(e, offset)
    ref = "'" + sheet_name + "'!" + col + str(row)
    return ('=IF(INDEX(利用者マスタ!B:B,' + str(mr) + ')<>"",'
            + ref + ',"")')


# ============================================================
# シート1: 月間勤務表（シフト俯瞰）
# ============================================================
def build_attendance_table(wb):
    """月間勤務表シートを作成する。"""
    ws = wb.create_sheet("月間勤務表")

    # ── 列幅 ──
    ws.column_dimensions['A'].width = 12  # ID + "表示月:" ラベルを表示できる幅
    ws.column_dimensions['B'].width = 14  # 氏名 + 月選択ドロップダウン
    for d in range(1, 32):
        ws.column_dimensions[get_column_letter(d + 2)].width = 3.5
    ws.column_dimensions[get_column_letter(34)].width = 7   # AH: 出勤
    ws.column_dimensions[get_column_letter(35)].width = 7   # AI: 欠勤
    ws.column_dimensions[get_column_letter(36)].width = 7   # AJ: 有給

    # ── タイトル・月選択 ──
    ws['A1'] = "月間勤務表（シフト俯瞰）"
    ws['A1'].font = TITLE_FONT
    ws.merge_cells('A1:F1')

    ws['A2'] = "表示月:"
    ws['A2'].font = Font(bold=True)
    ws['A2'].alignment = Alignment(horizontal="left", vertical="center")
    c = ws.cell(row=2, column=2, value=SHEET_NAMES[0])
    c.fill = INPUT_FILL
    c.border = BORDER
    c.font = Font(bold=True, size=11)
    dv = DataValidation(type="list",
                        formula1='"' + ','.join(SHEET_NAMES) + '"',
                        allow_blank=False)
    dv.add("B2")
    ws.add_data_validation(dv)

    # 「営業日数: XX日」を D2:G2 マージセルに表示（日列は幅 3.5 のため単独では表示不可）
    ws.merge_cells('D2:G2')
    ws['D2'].value = '="営業日数: "&' + iref("B", 2) + '&"日"'
    ws['D2'].font = Font(bold=True, size=11)
    ws['D2'].alignment = Alignment(horizontal="left", vertical="center")

    # 凡例: I2 以降の空き日列にオーバーフロー表示
    ws['I2'] = "◎=出勤  ×=欠勤  有=有給"
    ws['I2'].font = NOTE_FONT

    # 隠しセル: 当月の日数（INDIRECT 呼び出し削減用）H2 は参照されるため移動不可
    ws['H2'].value = '=DAY(EOMONTH(' + iref("J", 1) + ',0))'
    ws['H2'].font = Font(color="FFFFFF", size=1)

    # ── 列ヘッダ (row 4) ──
    HR = 4
    style_header(ws.cell(row=HR, column=1, value="ID"))
    style_header(ws.cell(row=HR, column=2, value="氏名"))
    for d in range(1, 32):
        style_header(ws.cell(row=HR, column=d + 2, value=d))
    style_header(ws.cell(row=HR, column=34, value="出勤"))
    style_header(ws.cell(row=HR, column=35, value="欠勤"))
    style_header(ws.cell(row=HR, column=36, value="有給"))

    # ── ユーザー行 (rows 5-24) ──
    for u in range(MAX_USERS):
        r = 5 + u
        mr = u + 5
        mc = 'INDEX(利用者マスタ!B:B,' + str(mr) + ')'

        style_cell(ws.cell(row=r, column=1, value=u + 1))

        c = ws.cell(row=r, column=2)
        c.value = '=IF(' + mc + '<>"",' + mc + ',"")'
        c.border = BORDER
        c.alignment = Alignment(horizontal="left", vertical="center")

        for d in range(1, 32):
            day_r = FIRST_BLOCK_ROW + u * BLOCK_SIZE + 1 + d
            din = iref("D", day_r)
            hrs = iref("G", day_r)

            c = ws.cell(row=r, column=d + 2)
            c.value = (
                '=IF(' + mc + '="","",IF(' + str(d) + '>$H$2,"",'
                'IF(' + din + '="","",'
                'IF(' + din + '="欠","×",'
                'IF(' + din + '="有","有",'
                'IF(AND(ISNUMBER(' + hrs + '),' + hrs + '>0),"◎",""))))))'
            )
            style_cell(c)
            c.font = Font(size=9)

        for ci, off in [(34, OFF_ATTEND), (35, OFF_ABSENT), (36, OFF_LEAVE)]:
            c = ws.cell(row=r, column=ci)
            c.value = '=IF(' + mc + '="","",' + iref("K", user_row(u, off)) + ')'
            style_cell(c, bold=True)

    # ── 社員行 (rows 25-29, v7.0) ──
    for e in range(NUM_EMPLOYEES):
        r = 25 + e
        mr = 25 + e   # 社員マスタ行
        mc = 'INDEX(利用者マスタ!B:B,' + str(mr) + ')'

        style_cell(ws.cell(row=r, column=1, value=21 + e))

        c = ws.cell(row=r, column=2)
        c.value = '=IF(' + mc + '<>"",' + mc + ',"")'
        c.border = BORDER
        c.alignment = Alignment(horizontal="left", vertical="center")

        for d in range(1, 32):
            day_r = FIRST_BLOCK_ROW + (MAX_USERS + e) * BLOCK_SIZE + 1 + d
            din = iref("D", day_r)
            hrs = iref("G", day_r)

            # v7.2: 社員のみ "公" → "公休" 表示
            c = ws.cell(row=r, column=d + 2)
            c.value = (
                '=IF(' + mc + '="","",IF(' + str(d) + '>$H$2,"",'
                'IF(' + din + '="","",'
                'IF(' + din + '="公","公休",'
                'IF(' + din + '="欠","×",'
                'IF(' + din + '="有","有",'
                'IF(AND(ISNUMBER(' + hrs + '),' + hrs + '>0),"◎","")))))))'
            )
            style_cell(c)
            c.font = Font(size=9)

        for ci, off in [(34, OFF_ATTEND), (35, OFF_ABSENT), (36, OFF_LEAVE)]:
            c = ws.cell(row=r, column=ci)
            c.value = '=IF(' + mc + '="","",' + iref("K", emp_row(e, off)) + ')'
            style_cell(c, bold=True)

    # ── 日別集計 (rows 31-32, 利用者のみ集計) ──
    SUMM_ROW_ATTEND = 31
    SUMM_ROW_ABSENT = 32
    summaries = [("出勤者数", "◎", SUMM_ROW_ATTEND), ("欠勤者数", "×", SUMM_ROW_ABSENT)]
    for label, symbol, sr in summaries:
        ws.cell(row=sr, column=1).border = BORDER
        ws.cell(row=sr, column=1).fill = SUMMARY_FILL
        c = ws.cell(row=sr, column=2, value=label)
        c.font = Font(bold=True, size=9)
        c.border = BORDER
        c.fill = SUMMARY_FILL

        for d in range(1, 32):
            cl = get_column_letter(d + 2)
            c = ws.cell(row=sr, column=d + 2)
            # 利用者のみ (rows 5-24)、職員は含めない
            c.value = '=COUNTIF(' + cl + '5:' + cl + '24,"' + symbol + '")'
            style_cell(c, bold=True)
            c.fill = SUMMARY_FILL

    # 出勤/欠勤/有給 の列合計（SUMM_ROW_ATTEND のみ）
    last_person_row = 24 + NUM_EMPLOYEES
    for tc in [34, 35, 36]:
        tcl = get_column_letter(tc)
        c = ws.cell(row=SUMM_ROW_ATTEND, column=tc)
        c.value = '=SUM(' + tcl + '5:' + tcl + str(last_person_row) + ')'
        style_cell(c, bold=True)
        c.fill = SUMMARY_FILL
        ws.cell(row=SUMM_ROW_ABSENT, column=tc).border = BORDER
        ws.cell(row=SUMM_ROW_ABSENT, column=tc).fill = SUMMARY_FILL

    # ── 第2テーブル: 労働時間（小数表記） ── v7.1
    # 38行目: ヘッダ、39行目〜: 利用者20名＋社員5名
    # G列の労働時間を小数化 (5:00→5, 3:30→3.5, 2:15→2.25)
    # G=0かつD=欠/有 → "欠"/"有"、G空欄 → 空欄
    HRS_HEAD = 38
    HRS_FIRST = 39

    style_header(ws.cell(row=HRS_HEAD, column=1, value="ID"))
    style_header(ws.cell(row=HRS_HEAD, column=2, value="氏名"))
    for d in range(1, 32):
        style_header(ws.cell(row=HRS_HEAD, column=d + 2, value=d))

    def _hours_formula(mc_expr, day, day_r):
        din = iref("D", day_r)
        hrs = iref("G", day_r)
        return (
            '=IF(' + mc_expr + '="","",IF(' + str(day) + '>$H$2,"",'
            'IF(' + hrs + '="","",'
            'IF(' + din + '="欠","欠",'
            'IF(' + din + '="有","有休",'
            + hrs + '*24)))))'
        )

    def _hours_formula_employee(mc_expr, day, day_r):
        """社員専用: D="公" → "公休" 表示を追加 (v7.2)。"""
        din = iref("D", day_r)
        hrs = iref("G", day_r)
        return (
            '=IF(' + mc_expr + '="","",IF(' + str(day) + '>$H$2,"",'
            'IF(' + din + '="公","公休",'
            'IF(' + hrs + '="","",'
            'IF(' + din + '="欠","欠",'
            'IF(' + din + '="有","有休",'
            + hrs + '*24))))))'
        )

    for u in range(MAX_USERS):
        r = HRS_FIRST + u
        mr = u + 5
        mc = 'INDEX(利用者マスタ!B:B,' + str(mr) + ')'

        style_cell(ws.cell(row=r, column=1, value=u + 1))
        c = ws.cell(row=r, column=2)
        c.value = '=IF(' + mc + '<>"",' + mc + ',"")'
        c.border = BORDER
        c.alignment = Alignment(horizontal="left", vertical="center")

        for d in range(1, 32):
            day_r = FIRST_BLOCK_ROW + u * BLOCK_SIZE + 1 + d
            c = ws.cell(row=r, column=d + 2)
            c.value = _hours_formula(mc, d, day_r)
            style_cell(c)
            c.font = Font(size=9)
            c.number_format = "0.##"

    for e in range(NUM_EMPLOYEES):
        r = HRS_FIRST + MAX_USERS + e
        mr = 25 + e
        mc = 'INDEX(利用者マスタ!B:B,' + str(mr) + ')'

        style_cell(ws.cell(row=r, column=1, value=21 + e))
        c = ws.cell(row=r, column=2)
        c.value = '=IF(' + mc + '<>"",' + mc + ',"")'
        c.border = BORDER
        c.alignment = Alignment(horizontal="left", vertical="center")

        for d in range(1, 32):
            day_r = FIRST_BLOCK_ROW + (MAX_USERS + e) * BLOCK_SIZE + 1 + d
            c = ws.cell(row=r, column=d + 2)
            c.value = _hours_formula_employee(mc, d, day_r)  # v7.2: 社員のみ 公→公休
            style_cell(c)
            c.font = Font(size=9)
            c.number_format = "0.##"

    ws.freeze_panes = "C5"
    ws.sheet_view.showGridLines = False
    print("✓ 月間勤務表 シート作成")
    return ws


# ============================================================
# シート2: 年間ダッシュボード
# ============================================================
def build_dashboard(wb):
    """年間ダッシュボードシートを作成する。"""
    ws = wb.create_sheet("年間ダッシュボード")

    ws.column_dimensions['A'].width = 18  # "利用者別 出勤日数" などのセクションラベルを表示
    ws.column_dimensions['B'].width = 14
    for ci in range(3, 16):
        ws.column_dimensions[get_column_letter(ci)].width = 11

    # ── セクション1: 月別総括 ──
    ws['A1'] = "年間ダッシュボード"
    ws['A1'].font = TITLE_FONT
    ws['A2'] = "2026年度 (2026年4月 〜 2027年3月)"
    ws['A2'].font = NOTE_FONT
    ws.cell(row=3, column=1, value="月別総括").font = SECTION_FONT

    S1H = 4   # セクション1ヘッダ行
    sec1_headers = ["月", "営業日数", "総出勤日数", "総欠勤日数",
                    "総有給日数", "総労働時間", "支給総額合計"]
    for i, h in enumerate(sec1_headers, 1):
        style_header(ws.cell(row=S1H, column=i, value=h))

    for mi, sn in enumerate(SHEET_NAMES):
        r = S1H + 1 + mi

        # 月名
        ws.cell(row=r, column=1, value=sn).border = BORDER

        # 営業日数（月次シート B2 を直接参照）
        c = ws.cell(row=r, column=2)
        c.value = "='" + sn + "'!B2"
        style_cell(c)

        # 出勤/欠勤/有給（全ユーザー合計）
        for ci, off in [(3, OFF_ATTEND), (4, OFF_ABSENT), (5, OFF_LEAVE)]:
            c = ws.cell(row=r, column=ci)
            c.value = sum_users(sn, off)
            style_cell(c)

        # 総労働時間
        c = ws.cell(row=r, column=6)
        c.value = sum_users(sn, OFF_HOURS)
        style_cell(c)
        c.number_format = "[h]:mm"

        # 支給総額合計
        # 出勤日数合計 + 有給日数合計 が 0 のとき（= 誰も入力していない月）は空白
        c = ws.cell(row=r, column=7)
        attend_sum = sum_users(sn, OFF_ATTEND).lstrip("=")
        leave_sum  = sum_users(sn, OFF_LEAVE).lstrip("=")
        total_sum  = sum_users(sn, OFF_TOTAL).lstrip("=")
        c.value = f'=IF(({attend_sum})+({leave_sum})=0,"",{total_sum})'
        style_cell(c)
        c.number_format = "¥#,##0"

    # 年間合計行
    TR = S1H + 13   # row 17
    c = ws.cell(row=TR, column=1, value="年間合計")
    c.font = TOTAL_FONT
    c.border = THICK_BOTTOM
    for ci in range(2, 8):
        cl = get_column_letter(ci)
        c = ws.cell(row=TR, column=ci)
        c.value = '=SUM(' + cl + str(S1H + 1) + ':' + cl + str(TR - 1) + ')'
        c.font = Font(bold=True)
        c.border = THICK_BOTTOM
        if ci == 6:
            c.number_format = "[h]:mm"
        elif ci == 7:
            c.number_format = "¥#,##0"

    # ── セクション2〜5: 利用者別マトリクス ──
    # v7.0: 支給額と施設利用料を独立マトリクスで表示
    sections = [
        ("利用者別 出勤日数",   OFF_ATTEND, None),
        ("利用者別 総労働時間", OFF_HOURS,  "[h]:mm"),
        ("利用者別 支給額",     OFF_TOTAL,  "¥#,##0"),
        ("利用者別 施設利用料", OFF_FACIL,  "¥#,##0"),
    ]

    next_row = TR + 2
    for title, offset, fmt in sections:
        ws.cell(row=next_row, column=1, value=title).font = SECTION_FONT
        hr = next_row + 1

        # ヘッダ
        style_header(ws.cell(row=hr, column=1, value="ID"))
        style_header(ws.cell(row=hr, column=2, value="氏名"))
        for mi in range(12):
            _, month = MONTHS[mi]
            style_header(ws.cell(row=hr, column=3 + mi, value=str(month) + "月"))
        style_header(ws.cell(row=hr, column=15, value="年間合計"))

        # ユーザー行
        for u in range(MAX_USERS):
            r = hr + 1 + u
            mr = u + 5

            style_cell(ws.cell(row=r, column=1, value=u + 1))

            c = ws.cell(row=r, column=2)
            c.value = '=IFERROR(INDEX(利用者マスタ!B:B,' + str(mr) + '),"")'
            c.border = BORDER
            c.alignment = Alignment(horizontal="left", vertical="center")

            for mi, sn in enumerate(SHEET_NAMES):
                c = ws.cell(row=r, column=3 + mi)
                c.value = user_ref(sn, u, offset)
                style_cell(c)
                if fmt:
                    c.number_format = fmt

            # 年間合計
            c = ws.cell(row=r, column=15)
            c.value = '=SUM(C' + str(r) + ':N' + str(r) + ')'
            style_cell(c, bold=True)
            if fmt:
                c.number_format = fmt

        next_row = hr + MAX_USERS + 2

    ws.freeze_panes = "C5"
    ws.sheet_view.showGridLines = False
    print("✓ 年間ダッシュボード シート作成")
    return ws


# ============================================================
# シート3: 社労士サマリ（月次提出用）
# ============================================================
def build_sr_summary(wb):
    """社労士提出用 月次サマリシートを作成する。"""
    ws = wb.create_sheet("社労士サマリ")

    # A4 横 に収まる列幅
    col_widths = {'A': 10, 'B': 14, 'C': 8, 'D': 12,
                  'E': 12, 'F': 12, 'G': 12, 'H': 12, 'I': 12, 'J': 14,
                  'K': 32}  # K: 時間単位有給内訳 / 有休+残業内訳 (v7.0)
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w

    # ── タイトル ──
    ws['A1'] = "社労士提出用 月次給与サマリ"
    ws['A1'].font = TITLE_FONT
    ws.merge_cells('A1:E1')

    ws['H1'] = "事業所: エナベル長堀橋"
    ws['H1'].font = Font(bold=True)
    ws.merge_cells('H1:J1')

    # ── 月選択 ──
    ws['A2'] = "対象月:"
    ws['A2'].font = Font(bold=True)
    c = ws.cell(row=2, column=2, value=SHEET_NAMES[0])
    c.fill = INPUT_FILL
    c.border = BORDER
    c.font = Font(bold=True, size=11)
    dv = DataValidation(type="list",
                        formula1='"' + ','.join(SHEET_NAMES) + '"',
                        allow_blank=False)
    dv.add("B2")
    ws.add_data_validation(dv)

    ws['D2'] = "営業日数:"
    ws['D2'].font = Font(bold=True)
    ws['E2'].value = '=' + iref("B", 2)
    ws['E2'].font = Font(bold=True, size=11)

    # ── ヘッダ (row 4) ──
    # v7.0: 月次シートに合わせ 支給総額 → 施設利用料 の順に並べ替え
    headers = ["ID", "氏名", "出勤\n日数", "総労働\n時間",
               "基本給", "有給\n支給額", "皆勤\n手当", "交通費",
               "支給総額", "施設\n利用料",
               "時間単位\n有給内訳"]
    for i, h in enumerate(headers, 1):
        style_header(ws.cell(row=4, column=i, value=h))
    ws.row_dimensions[4].height = 28

    # ── ユーザー行 (rows 5-24) ──
    # v7.0: 列9=支給総額、列10=施設利用料 (月次シートの表示順と一致)
    metric_cols = [
        (3,  OFF_ATTEND,  None),
        (4,  OFF_HOURS,   "[h]:mm"),
        (5,  OFF_BASE,    "¥#,##0"),
        (6,  OFF_LPAY,    "¥#,##0"),
        (7,  OFF_BONUS,   "¥#,##0"),
        (8,  OFF_COMMUTE, "¥#,##0"),
        (9,  OFF_TOTAL,   "¥#,##0"),
        (10, OFF_FACIL,   "¥#,##0"),
    ]

    for u in range(MAX_USERS):
        r = 5 + u
        mr = u + 5
        mc = 'INDEX(利用者マスタ!B:B,' + str(mr) + ')'

        style_cell(ws.cell(row=r, column=1, value=u + 1))

        c = ws.cell(row=r, column=2)
        c.value = '=IF(' + mc + '<>"",' + mc + ',"")'
        c.border = BORDER
        c.alignment = Alignment(horizontal="left", vertical="center")

        for ci, off, fmt in metric_cols:
            c = ws.cell(row=r, column=ci)
            c.value = '=IF(' + mc + '="","",' + iref("K", user_row(u, off)) + ')'
            style_cell(c)
            if fmt:
                c.number_format = fmt

        # K列: 時間単位有給内訳 (v6.0)
        c = ws.cell(row=r, column=11)
        c.value = ('=IF(' + mc + '="","",'
                   + iref("K", user_row(u, OFF_HBREAK)) + ')')
        c.border = BORDER
        c.alignment = Alignment(horizontal="left", vertical="center",
                                wrap_text=False)
        c.font = Font(color="C00000", size=9)

    # ── 社員行 (rows 25-29, v7.0) ──
    for e in range(NUM_EMPLOYEES):
        r = 25 + e
        mr = 25 + e
        mc = 'INDEX(利用者マスタ!B:B,' + str(mr) + ')'

        style_cell(ws.cell(row=r, column=1, value=21 + e))

        c = ws.cell(row=r, column=2)
        c.value = '=IF(' + mc + '<>"",' + mc + ',"")'
        c.border = BORDER
        c.alignment = Alignment(horizontal="left", vertical="center")

        # 出勤日数・総労働時間のみ表示
        for ci, off, fmt in [(3, OFF_ATTEND, None), (4, OFF_HOURS, "[h]:mm")]:
            c = ws.cell(row=r, column=ci)
            c.value = '=IF(' + mc + '="","",' + iref("K", emp_row(e, off)) + ')'
            style_cell(c)
            if fmt:
                c.number_format = fmt

        # 給与計算列 (E〜J) は空欄
        for ci in range(5, 11):
            c = ws.cell(row=r, column=ci)
            c.value = '=IF(' + mc + '="","","-")'
            style_cell(c)

        # K列: 有休内訳 & " / " & 残業内訳 (赤字テキスト, IFERROR で #VALUE! 回避)
        c = ws.cell(row=r, column=11)
        hleave_ref  = iref("K", emp_row(e, OFF_EMP_HLEAVE_BREAK))
        ot_ref      = iref("K", emp_row(e, OFF_EMP_OT_BREAK))
        hleave_safe = 'IFERROR(' + hleave_ref + ',"")'
        ot_safe     = 'IFERROR(' + ot_ref     + ',"")'
        c.value = ('=IF(' + mc + '="","",IF(' + hleave_safe + '<>"",'
                   + hleave_safe + '&IF(' + ot_safe + '<>""," / "&' + ot_safe + ',""),'
                   + ot_safe + '))')
        c.border = BORDER
        c.alignment = Alignment(horizontal="left", vertical="center",
                                wrap_text=False)
        c.font = Font(color="C00000", size=9)

    # ── 合計行 (row 30, v7.0) ──
    TR = 30
    ws.cell(row=TR, column=1).border = THICK_BOTTOM
    c = ws.cell(row=TR, column=2, value="合計")
    c.font = TOTAL_FONT
    c.border = THICK_BOTTOM
    # 利用者のみ合計 (給与計算対象は利用者20名)
    for ci in range(3, 11):
        cl = get_column_letter(ci)
        c = ws.cell(row=TR, column=ci)
        c.value = '=SUM(' + cl + '5:' + cl + '24)'
        c.font = Font(bold=True)
        c.border = THICK_BOTTOM
        if ci == 4:
            c.number_format = "[h]:mm"
        elif ci >= 5:
            c.number_format = "¥#,##0"
    ws.cell(row=TR, column=11).border = THICK_BOTTOM

    # ── 印刷設定 ──
    ws.print_area = "A1:K30"
    ws.page_setup.paperSize = 9        # A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.fitToPage = True
    ws.print_title_rows = "1:4"

    ws.sheet_view.showGridLines = False
    print("✓ 社労士サマリ シート作成")
    return ws


# ============================================================
# メイン
# ============================================================
print(f"📂 読み込み: {INPUT_FILE}")
wb = load_workbook(INPUT_FILE)

# 既存 Phase 3 シートを削除（再実行対応）
for sn in ["月間勤務表", "年間ダッシュボード", "社労士サマリ"]:
    if sn in wb.sheetnames:
        del wb[sn]

print("\n📝 Phase 3 集計・出力シート作成中...")
build_attendance_table(wb)
build_dashboard(wb)
build_sr_summary(wb)

# README バージョン更新
wb["README"]['B3'] = "【バージョン】 v7.0"

wb.save(OUTPUT_FILE)
print(f"\n✅ 保存完了: {OUTPUT_FILE}")
print(f"   シート数: {len(wb.sheetnames)}")
print(f"   シート: {wb.sheetnames}")
