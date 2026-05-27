# -*- coding: utf-8 -*-
"""
Phase 1: 新規 .xlsx ブックの作成
- README / 設定マスタ / 利用者マスタ / 年度カレンダーマスタ の4シート
対象年度: 2026-04-01 〜 2027-03-31
"""
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

from datetime import date, time as dt_time, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, NamedStyle
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUTPUT = "A型出勤簿_2026年度_v1.2.xlsx"

# ============================================================
# スタイル定義
# ============================================================
HEADER_FILL = PatternFill("solid", fgColor="4472C4")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")   # 入力セル(薄黄)
MASTER_FILL = PatternFill("solid", fgColor="E7E6E6")  # マスタ参照(薄グレー)
WEEKEND_FILL = PatternFill("solid", fgColor="FFE4E1") # 休業日(薄赤)
PENDING_FILL = PatternFill("solid", fgColor="FFEB9C") # 未確定(薄橙)
TITLE_FONT = Font(bold=True, size=14, color="1F3864")
NOTE_FONT = Font(italic=True, size=9, color="595959")

thin = Side(border_style="thin", color="808080")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

def style_header(cell):
    cell.fill = HEADER_FILL
    cell.font = HEADER_FONT
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = BORDER

def style_input(cell):
    cell.fill = INPUT_FILL
    cell.border = BORDER
    cell.alignment = Alignment(horizontal="center", vertical="center")

# ============================================================
# ブック作成
# ============================================================
wb = Workbook()
wb.remove(wb.active)  # デフォルトシート削除

# ============================================================
# シート1: README
# ============================================================
def build_readme(wb):
    ws = wb.create_sheet("README")
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 90

    rows = [
        ("", "A型事業所 出勤簿・給与計算ブック"),
        ("", ""),
        ("", "【バージョン】 v1.2"),
        ("", "【作成日】 2026-04-09"),
        ("", "【対象年度】 2026年度 (2026年4月 〜 2027年3月)"),
        ("", "【事業所】 一般社団法人パピヨン"),
        ("", ""),
        ("", "━━━ 使い方（5ステップ）━━━"),
        ("", ""),
        ("", "① 月初めに対応する月次シート（例: 2026-04）を開く"),
        ("", "② 各利用者の出社時刻・退社時刻を入力する（「欠」「有」も可）"),
        ("", "③ 月末に自動計算された支給総額を確認"),
        ("", "④ 社労士サマリシートで月次提出用データを確認・印刷"),
        ("", ""),
        ("", "━━━ 利用者マスタの設定について ━━━"),
        ("", ""),
        ("", "■ 通常の利用者（10時〜15時 / 10時〜16時）"),
        ("", "   利用者マスタの「契約開始時刻」: 10:00 / 「契約終了時刻」: 15:00（または16:00）/ 「休憩適用」: はい"),
        ("", "   → 出社が10時前でも10:00扱い。退社が契約終了後でも終了時刻で打ち切り。"),
        ("", ""),
        ("", "■ フレキシブル勤務者（曜日で勤務パターンが異なる方）"),
        ("", "   例: 月水金 9:00〜13:00、火木 13:30〜16:30 または 14:00〜17:00"),
        ("", "   「契約開始時刻」: 9:00（全パターン中の最も早い開始）"),
        ("", "   「契約終了時刻」: 17:00（全パターン中の最も遅い終了）/ 「休憩適用」: いいえ"),
        ("", "   → キャップが発動せず、入力した出退勤時刻がそのまま労働時間に反映（休憩控除なし）"),
        ("", "   → 曜日ごとの違いは日次入力で対応。マスタ変更は不要。"),
        ("", ""),
        ("", "━━━ シート一覧 ━━━"),
        ("", ""),
        ("", "● README               このシート（使い方・仕様）"),
        ("", "● 設定マスタ           時給・単価・上限・休憩時間帯テーブルの定数管理"),
        ("", "● 利用者マスタ         利用者情報・個別単価・契約時間"),
        ("", "● 年度カレンダーマスタ 営業日・休業日の管理"),
        ("", "● 2026-04 〜 2027-03   月次個人出勤簿（Phase 2で追加予定）"),
        ("", "● 月間勤務表           シフト俯瞰（Phase 3で追加予定）"),
        ("", "● 年間ダッシュボード   年間サマリ（Phase 3で追加予定）"),
        ("", "● 社労士サマリ         月次提出用（Phase 3で追加予定）"),
        ("", ""),
        ("", "━━━ 色分け凡例 ━━━"),
        ("", ""),
        ("", "■ 黄色セル  : ユーザー入力欄（ここを編集）"),
        ("", "■ 青色ヘッダ: 列見出し（編集不可）"),
        ("", "■ 灰色セル  : マスタ参照セル（自動計算）"),
        ("", "■ 薄赤セル  : 休業日"),
        ("", "■ 薄橙セル  : 未確定（カレンダー未入手期間）"),
        ("", ""),
        ("", "━━━ 年度カレンダー更新の手順 (F18) ━━━"),
        ("", ""),
        ("", "年度更新時は「年度カレンダー設定」シートで以下の手順を実行してください："),
        ("", ""),
        ("", "① B4の年度を翌年度に変更 (例: 2026 → 2027)"),
        ("", "② 「年度カレンダーメニュー」ボタンを押し「1.祝日リスト再生成」を選択"),
        ("", "   → Section 2 に新年度の国民の祝日17件が自動表示されます"),
        ("", "③ Section 2 の D列「休業にする」で、休業にする祝日に「○」を入力"),
        ("", "④ 同メニューから「2.カレンダー再生成」を選択"),
        ("", "   → Section 3 に12ヶ月分のカレンダーが表示されます (日曜・休業祝日 = 赤)"),
        ("", "⑤ 特別休業日 (お盆・年末年始等) を選択し「5.選択セルの営業/休業切替」"),
        ("", "    → ドラッグで範囲選択 / Ctrl+クリックで複数選択すると一括切替できます"),
        ("", "⑥ 同メニューから「3.カレンダー確定」を選択"),
        ("", "   → 年度カレンダーマスタが自動生成され、月次シート全体に反映されます"),
        ("", ""),
        ("", "※ 振替休日・国民の休日は自動計算されます (一般カレンダーで赤字の日すべて)"),
        ("", "※ 春分の日・秋分の日は天文計算で算出されます (2099年まで精度保証)"),
        ("", ""),
        ("", "━━━ トラブル時 ━━━"),
        ("", ""),
        ("", "・計算結果がおかしい → 設定マスタ・利用者マスタの値を確認"),
        ("", "・数式が#REF!になる → ブックを開き直して再計算(Ctrl+Shift+F9)"),
        ("", "・シート保護解除が必要 → 管理者にパスワードを問い合わせ"),
        ("", ""),
        ("", "━━━ 更新履歴 ━━━"),
        ("", ""),
        ("", "v1.0  2026-04-09  初版作成 (Phase 1: マスタ3シート)"),
        ("", "v1.1  2026-04-10  設定マスタに休憩時間帯テーブル追加 (D-018対応)"),
        ("", "v1.2  2026-04-13  利用者マスタに契約開始/終了時刻・休憩適用列追加"),
        ("", "v7.3  2026-05-08  年度カレンダー設定シート追加 (Phase 5.9 / F18)"),
    ]
    for i, (c1, c2) in enumerate(rows, start=1):
        ws.cell(row=i, column=1, value=c1)
        ws.cell(row=i, column=2, value=c2)

    ws['B1'].font = TITLE_FONT
    # ━━━ で始まるセクション見出し行を自動検出して太字化
    for r_idx, (_, txt) in enumerate(rows, start=1):
        if isinstance(txt, str) and txt.startswith("━━━"):
            ws.cell(row=r_idx, column=2).font = Font(bold=True, color="1F3864", size=11)

    ws.sheet_view.showGridLines = False
    print("✓ README シート作成")
    return ws

# ============================================================
# シート2: 設定マスタ
# ============================================================
def build_settings(wb):
    ws = wb.create_sheet("設定マスタ")
    ws.column_dimensions['A'].width = 30
    ws.column_dimensions['B'].width = 15
    ws.column_dimensions['C'].width = 10
    ws.column_dimensions['D'].width = 60

    # タイトル
    ws['A1'] = "設定マスタ"
    ws['A1'].font = TITLE_FONT
    ws['A2'] = "全シートから参照される定数を集中管理します。値を変更すると全シートに即反映されます。"
    ws['A2'].font = NOTE_FONT
    ws.merge_cells('A2:D2')

    # ヘッダー
    headers = ["項目", "値", "単位", "備考"]
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=4, column=i, value=h)
        style_header(c)

    # 基本設定項目
    settings = [
        ("年度",                       2026,            "年",    "4月開始の年度"),
        ("基本時給",                   1177,            "円",    "時間単価"),
        ("皆勤手当(月額)",             3000,            "円",    "欠勤0の月に支給(一律)"),
        ("通所組 交通費上限",          5000,            "円",    "通所組のデフォルト月額上限"),
        ("在宅組 交通費上限",          "",              "円",    "空欄=無制限"),
        ("出社時刻 丸め単位",          dt_time(0, 30),  "時:分", "CEILING(切上)で適用 (利用者・パート用)"),
        ("退社時刻 丸め単位",          dt_time(0, 30),  "時:分", "FLOOR(切捨)で適用 (利用者・パート用)"),
        ("社員用 出社時刻 丸め単位",   dt_time(0, 15),  "時:分", "CEILING(切上)で適用 (正社員のみ)"),
        ("社員用 退社時刻 丸め単位",   dt_time(0, 15),  "時:分", "FLOOR(切捨)で適用 (正社員のみ、残業計算精度向上)"),
    ]
    for i, (name, val, unit, note) in enumerate(settings, start=5):
        ws.cell(row=i, column=1, value=name).border = BORDER
        c = ws.cell(row=i, column=2, value=val)
        style_input(c)
        if isinstance(val, dt_time):
            c.number_format = "h:mm"
        ws.cell(row=i, column=3, value=unit).border = BORDER
        ws.cell(row=i, column=4, value=note).border = BORDER

    # ── 休憩時間帯テーブル（v7.1: 通所組/在宅組の2区分、各最大3枠） ──
    # v7.2: 社員用丸め単位 2行追加で +2 シフト (旧 13 → 新 15)
    break_title_row = 15
    ws.cell(row=break_title_row, column=1, value="休憩時間帯テーブル").font = Font(bold=True, size=11, color="1F3864")
    ws.cell(row=break_title_row, column=4, value="区分(通所/在宅)別に最大3枠まで設定。出勤時刻と重なる部分のみ控除（D-018）").font = NOTE_FONT

    break_headers = ["区分", "休憩開始", "休憩終了", "備考"]
    for i, h in enumerate(break_headers, start=1):
        c = ws.cell(row=break_title_row + 1, column=i, value=h)
        style_header(c)

    # 休憩データ行（通所×3, 在宅×3 = 行15-20）
    break_data = [
        ("通所組", dt_time(12, 0),  dt_time(12, 45), "枠1"),
        ("通所組", dt_time(13, 45), dt_time(14, 0),  "枠2"),
        ("通所組", None,            None,            "枠3 (予備)"),
        ("在宅組", dt_time(12, 0),  dt_time(13, 0),  "枠1"),
        ("在宅組", None,            None,            "枠2 (予備)"),
        ("在宅組", None,            None,            "枠3 (予備)"),
    ]
    for idx, (region, start_t, end_t, note) in enumerate(break_data):
        row = break_title_row + 2 + idx  # 行15-20
        c_region = ws.cell(row=row, column=1, value=region)
        c_region.border = BORDER
        c_region.alignment = Alignment(horizontal="center", vertical="center")
        c_region.font = Font(bold=True)
        c_start = ws.cell(row=row, column=2, value=start_t)
        style_input(c_start)
        c_start.number_format = "h:mm"
        c_end = ws.cell(row=row, column=3, value=end_t)
        style_input(c_end)
        c_end.number_format = "h:mm"
        ws.cell(row=row, column=4, value=note).border = BORDER

    # 休憩控除方式の注記（v7.2: 行24、+2シフト）
    note_row = break_title_row + 9  # 行24
    ws.cell(row=note_row, column=1, value="休憩控除方式").border = BORDER
    ws.cell(row=note_row, column=2, value="重なり計算").border = BORDER
    ws.cell(row=note_row, column=2).font = Font(bold=True)
    ws.cell(row=note_row, column=4, value="勤務時間帯と休憩時間帯の重なり部分のみ控除。利用者マスタ「休憩適用=はい」の場合のみ").font = NOTE_FONT

    # 名前付き範囲（v7.2: 休憩テーブル +2 シフト、社員用丸め単位 追加）
    defined_names = {
        "年度":              "設定マスタ!$B$5",
        "基本時給":          "設定マスタ!$B$6",
        "皆勤手当額":        "設定マスタ!$B$7",
        "通所組交通費上限":  "設定マスタ!$B$8",
        "在宅組交通費上限":  "設定マスタ!$B$9",
        "出社丸め単位":      "設定マスタ!$B$10",
        "退社丸め単位":      "設定マスタ!$B$11",
        "出社丸め単位_社員": "設定マスタ!$B$12",  # v7.2 新規: 正社員用
        "退社丸め単位_社員": "設定マスタ!$B$13",  # v7.2 新規: 正社員用
        # 通所組 休憩枠1〜3 (v7.2: +2 シフト 15→17, 16→18, 17→19)
        "通所開始1":         "設定マスタ!$B$17",
        "通所終了1":         "設定マスタ!$C$17",
        "通所開始2":         "設定マスタ!$B$18",
        "通所終了2":         "設定マスタ!$C$18",
        "通所開始3":         "設定マスタ!$B$19",
        "通所終了3":         "設定マスタ!$C$19",
        # 在宅組 休憩枠1〜3 (v7.2: +2 シフト 18→20, 19→21, 20→22)
        "在宅開始1":         "設定マスタ!$B$20",
        "在宅終了1":         "設定マスタ!$C$20",
        "在宅開始2":         "設定マスタ!$B$21",
        "在宅終了2":         "設定マスタ!$C$21",
        "在宅開始3":         "設定マスタ!$B$22",
        "在宅終了3":         "設定マスタ!$C$22",
    }
    for name, ref in defined_names.items():
        wb.defined_names[name] = DefinedName(name=name, attr_text=ref)

    ws.sheet_view.showGridLines = False
    print("✓ 設定マスタ シート作成")
    return ws

# ============================================================
# シート3: 利用者マスタ
# ============================================================
def build_users(wb):
    ws = wb.create_sheet("利用者マスタ")

    # 列幅設定（v7.0: D列に「種別」を挿入, 旧D-N→E-O）
    widths = {'A': 6, 'B': 14, 'C': 16, 'D': 10,
              'E': 12, 'F': 12, 'G': 10,
              'H': 14, 'I': 14, 'J': 14, 'K': 14,
              'L': 14, 'M': 14, 'N': 10, 'O': 24}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    ws['A1'] = "利用者マスタ"
    ws['A1'].font = TITLE_FONT
    ws['A2'] = "最大25名まで登録可能（利用者20名 + 社員5名）。氏名・通所区分・単価等を変更すると全シートに反映されます。"
    ws['A2'].font = NOTE_FONT
    ws.merge_cells('A2:O2')

    # v7.0: D列「種別」追加、旧D-N→E-O にシフト
    headers = [
        "ID", "氏名", "ふりがな",
        "種別",                              # D: NEW v7.0
        "入所日", "退所日",                  # E, F
        "通所区分",                          # G
        "往復交通費\n(円/日)", "個別月額上限\n(円)",  # H, I
        "月額施設利用料\n(円)",               # J
        "契約労働時間\n(時間/日)",            # K
        "契約開始\n時刻", "契約終了\n時刻",  # L, M
        "休憩\n適用",                        # N
        "備考"                               # O
    ]
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=4, column=i, value=h)
        style_header(c)
    ws.row_dimensions[4].height = 32

    # 利用者データ: 実データ16名 (v7.1: 9番=在宅に修正)
    # 順序: ID, 氏名, ふりがな, 種別, 入所日, 退所日, 通所区分,
    #        往復交通費, 個別月額上限, 月額施設利用料, 契約労働時間,
    #        契約開始時刻, 契約終了時刻, 休憩適用, 備考
    real_users = [
        (1,  "平山淳子",   "", "利用者", date(2023, 4, 1), "", "通所", 240,  10000, 0,    5, dt_time(10, 0), dt_time(16, 0), "はい", ""),
        (2,  "鴨田周作",   "", "利用者", date(2023, 4, 1), "", "通所", 580,  5000,  0,    5, dt_time(10, 0), dt_time(16, 0), "はい", ""),
        (3,  "中村一城",   "", "利用者", date(2023, 4, 1), "", "通所", 580,  5000,  0,    5, dt_time(10, 0), dt_time(16, 0), "はい", ""),
        (4,  "岩政一輝",   "", "利用者", date(2023, 4, 1), "", "通所", 1100, 5000,  0,    4, dt_time(10, 0), dt_time(15, 0), "はい", ""),
        (5,  "林尚史",     "", "利用者", date(2023, 4, 1), "", "通所", 1460, 5000,  0,    4, dt_time(10, 0), dt_time(15, 0), "はい", ""),
        (6,  "竹内有美",   "", "利用者", date(2023, 4, 1), "", "通所", 290,  5000,  0,    4, dt_time(10, 0), dt_time(15, 0), "はい", ""),
        (7,  "小野寺麻央", "", "利用者", date(2023, 4, 2), "", "通所", 240,  5000,  0,    4, dt_time(10, 0), dt_time(15, 0), "はい", ""),
        (8,  "崎濱龍樹",   "", "利用者", date(2023, 4, 1), "", "通所", 940,  15000, 0,    5, dt_time(10, 0), dt_time(16, 0), "はい", ""),
        (9,  "仲野良典",   "", "利用者", date(2023, 4, 1), "", "在宅", 2380, 5000,  0,    4, dt_time(10, 0), dt_time(15, 0), "はい", "在宅勤務"),
        (10, "西谷大志",   "", "利用者", date(2023, 4, 1), "", "在宅", 1320, 5000,  9300, 4, dt_time(10, 0), dt_time(15, 0), "はい", "在宅勤務"),
        (11, "松浦陽子",   "", "利用者", date(2023, 4, 1), "", "在宅", 1100, 5000,  0,    4, dt_time(10, 0), dt_time(15, 0), "はい", "在宅勤務"),
        (12, "広川萌枝",   "", "利用者", date(2023, 4, 1), "", "在宅", 1560, 5000,  9300, 5, dt_time(10, 0), dt_time(16, 0), "はい", "在宅勤務"),
        (13, "川本尚弥",   "", "利用者", date(2023, 4, 1), "", "在宅", 1040, 5000,  0,    4, dt_time(10, 0), dt_time(15, 0), "はい", "在宅勤務"),
        (14, "樋口健太",   "", "利用者", date(2023, 4, 1), "", "在宅", 190,  5000,  0,    4, dt_time(10, 0), dt_time(15, 0), "はい", "在宅勤務"),
        (15, "西山祐介",   "", "利用者", date(2023, 4, 1), "", "在宅", 960,  5000,  0,    4, dt_time(10, 0), dt_time(15, 0), "はい", "在宅勤務"),
        (16, "福田弘美",   "", "利用者", date(2023, 4, 1), "", "在宅", 480,  5000,  0,    4, dt_time(9, 0),  dt_time(17, 0), "いいえ", "在宅勤務"),
    ]
    for idx, u in enumerate(real_users, start=5):
        for col_idx, val in enumerate(u, start=1):
            c = ws.cell(row=idx, column=col_idx, value=val)
            c.border = BORDER
            if col_idx in (5, 6):    # 入所日, 退所日
                c.number_format = "yyyy-mm-dd"
            elif col_idx in (12, 13):  # 契約開始/終了時刻
                c.number_format = "h:mm"
            c.alignment = Alignment(horizontal="center", vertical="center")

    # 空テンプレート行 (17-20番、計4行): 15列分
    for idx in range(21, 25):
        for col_idx in range(1, 16):
            c = ws.cell(row=idx, column=col_idx, value="")
            c.border = BORDER
            style_input(c)
            if col_idx in (5, 6):
                c.number_format = "yyyy-mm-dd"
            elif col_idx in (12, 13):
                c.number_format = "h:mm"

    # ── 社員データ (v7.1: 実データ3名) ──
    # 22番武藤夢奈の契約労働時間=6 (修正済)
    employee_data = [
        (21, "石丸真吾", "", "正社員", date(2020, 4, 1), "", "通所", 1060, 20000, "", 7, dt_time(9, 0),  dt_time(17, 0), "はい",   ""),
        (22, "武藤夢奈", "", "パート", date(2020, 4, 1), "", "通所", 380,  "",    "", 6, dt_time(10, 0), dt_time(16, 0), "いいえ", ""),
        (23, "林智美",   "", "正社員", date(2021, 4, 1), "", "通所", "",   20000, "", 7, dt_time(9, 0),  dt_time(17, 0), "はい",   ""),
    ]
    for idx, e in enumerate(employee_data, start=25):
        for col_idx, val in enumerate(e, start=1):
            c = ws.cell(row=idx, column=col_idx, value=val)
            c.border = BORDER
            if col_idx in (5, 6):
                c.number_format = "yyyy-mm-dd"
            elif col_idx in (12, 13):
                c.number_format = "h:mm"
            c.alignment = Alignment(horizontal="center", vertical="center")

    # 空社員テンプレート行 (24, 25番): 15列分
    for idx in range(28, 30):
        for col_idx in range(1, 16):
            c = ws.cell(row=idx, column=col_idx, value="")
            c.border = BORDER
            style_input(c)
            if col_idx in (5, 6):
                c.number_format = "yyyy-mm-dd"
            elif col_idx in (12, 13):
                c.number_format = "h:mm"

    # データ検証
    # 種別: 利用者/正社員/パート (D列 = col4)
    dv_type = DataValidation(type="list", formula1='"利用者,正社員,パート"', allow_blank=True)
    dv_type.add("D5:D29")
    ws.add_data_validation(dv_type)

    # 通所区分: G列 (旧F)
    dv_category = DataValidation(type="list", formula1='"通所,在宅"', allow_blank=True)
    dv_category.add("G5:G24")
    ws.add_data_validation(dv_category)

    # 契約労働時間: K列 (旧J) — 利用者は4/5のみ
    dv_hours = DataValidation(type="list", formula1='"4,5"', allow_blank=True)
    dv_hours.add("K5:K24")
    ws.add_data_validation(dv_hours)

    # 社員の契約労働時間: K列 (数値、任意)
    dv_emp_hours = DataValidation(
        type="decimal", operator="between", formula1="0", formula2="24", allow_blank=True)
    dv_emp_hours.add("K25:K29")
    ws.add_data_validation(dv_emp_hours)

    # 休憩適用: N列 (旧M)
    dv_break = DataValidation(type="list", formula1='"はい,いいえ"', allow_blank=True)
    dv_break.add("N5:N29")
    ws.add_data_validation(dv_break)

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A5"
    print("✓ 利用者マスタ シート作成 (利用者16名 + 4行テンプレート + 社員3名 + 2行テンプレート)")
    return ws

# ============================================================
# シート4: 年度カレンダーマスタ
# ============================================================
def build_calendar(wb):
    ws = wb.create_sheet("年度カレンダーマスタ")
    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 8
    ws.column_dimensions['C'].width = 12
    ws.column_dimensions['D'].width = 40

    ws['A1'] = "年度カレンダーマスタ"
    ws['A1'].font = TITLE_FONT
    ws['A2'] = "2026年度 (2026-04-01 〜 2027-03-31)。2027年1〜3月は2027年カレンダーPDF公開後に更新してください。"
    ws['A2'].font = NOTE_FONT
    ws.merge_cells('A2:D2')

    headers = ["日付", "曜日", "区分", "備考"]
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=4, column=i, value=h)
        style_header(c)

    # 2026年度の休日データ (PDFから読み取り)
    holidays_2026 = {
        4:  [4, 5, 11, 12, 19, 25, 26, 29],
        5:  [3, 4, 5, 6, 10, 17, 24, 31],
        6:  [6, 7, 13, 14, 20, 21, 27, 28],
        7:  [5, 11, 12, 18, 19, 20, 25, 26],
        8:  [2, 9, 11, 14, 15, 16, 23, 30],
        9:  [5, 6, 13, 20, 21, 22, 23, 27],
        10: [4, 10, 11, 12, 18, 24, 25, 31],
        11: [1, 3, 8, 15, 21, 22, 23, 29],
        12: [6, 13, 20, 27, 28, 29, 30, 31],
    }
    weekdays_jp = ["月", "火", "水", "木", "金", "土", "日"]

    start = date(2026, 4, 1)
    end = date(2027, 3, 31)
    d = start
    row = 5
    while d <= end:
        is_2026 = (d.year == 2026)
        if is_2026:
            is_holiday = d.day in holidays_2026.get(d.month, [])
            kind = "休業日" if is_holiday else "営業日"
            note = ""
        else:
            # 2027-01〜03 は未確定
            kind = "未確定"
            note = "2027年カレンダーPDF公開後に更新"

        ws.cell(row=row, column=1, value=d).number_format = "yyyy-mm-dd"
        ws.cell(row=row, column=2, value=weekdays_jp[d.weekday()])
        ws.cell(row=row, column=3, value=kind)
        ws.cell(row=row, column=4, value=note)

        for col in range(1, 5):
            c = ws.cell(row=row, column=col)
            c.border = BORDER
            c.alignment = Alignment(horizontal="center", vertical="center")
            if kind == "休業日":
                c.fill = WEEKEND_FILL
            elif kind == "未確定":
                c.fill = PENDING_FILL

        row += 1
        d += timedelta(days=1)

    # データ検証
    dv_kind = DataValidation(type="list", formula1='"営業日,休業日,未確定"', allow_blank=False)
    dv_kind.add(f"C5:C{row-1}")
    ws.add_data_validation(dv_kind)

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A5"
    print(f"✓ 年度カレンダーマスタ シート作成 ({(end-start).days + 1}日分)")
    # 集計プリント
    business = sum(1 for _ in [1])  # placeholder
    return ws

# ============================================================
# シート5: 年度カレンダー設定 (F18 - Phase 5.9)
# ============================================================
def build_calendar_settings(wb):
    """
    配布先事業所が年度更新を自力完結するためのUIシート。
    Section 1: 基本設定 (年度・事業所名)
    Section 2: 国民の祝日リスト (17行、自動生成)
    Section 3: 年間カレンダーグリッド (3×4 月レイアウト)
    Section 4: 制御ボタンの説明 (実ボタンは無し、マクロメニューから操作)
    """
    from openpyxl.formatting.rule import FormulaRule

    ws = wb.create_sheet("年度カレンダー設定")

    # 列幅: 24列 (3ヶ月 × 8列 = 24)
    # Section 2 で使う A:D は少し広めに
    ws.column_dimensions['A'].width = 13   # 日付
    ws.column_dimensions['B'].width = 6    # 曜日
    ws.column_dimensions['C'].width = 18   # 祝日名
    ws.column_dimensions['D'].width = 11   # 休業にする
    # E〜X (5〜24列) はカレンダーグリッド用
    for i in range(5, 25):
        ws.column_dimensions[get_column_letter(i)].width = 5

    # ────────────────────────────────────────────────
    # Section 1: 基本設定 (rows 1-5)
    # ────────────────────────────────────────────────
    ws['A1'] = "年度カレンダー設定"
    ws['A1'].font = TITLE_FONT
    ws.merge_cells('A1:F1')

    ws['A2'] = ("配布先事業所がここで年度更新を完結します。マクロメニューから "
                "①祝日リスト再生成 → ②カレンダー再生成 → ③カレンダー確定 を順に実行してください。")
    ws['A2'].font = NOTE_FONT
    ws['A2'].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells('A2:X2')
    ws.row_dimensions[2].height = 30

    # 年度入力 (B4)
    ws['A4'] = "年度"
    ws['A4'].font = Font(bold=True)
    ws['A4'].border = BORDER
    ws['A4'].alignment = Alignment(horizontal="center", vertical="center")
    c = ws.cell(row=4, column=2, value=2026)  # デフォルト2026
    style_input(c)

    # 事業所名入力 (B5)
    ws['A5'] = "事業所名"
    ws['A5'].font = Font(bold=True)
    ws['A5'].border = BORDER
    ws['A5'].alignment = Alignment(horizontal="center", vertical="center")
    c = ws.cell(row=5, column=2, value="")
    style_input(c)
    ws.merge_cells('B5:D5')

    # 行6 はマクロボタン配置用に高さを確保 (build_phase4.py の add_calendar_buttons 参照)
    ws.row_dimensions[6].height = 54   # ~19mm: 11mm のボタンを余裕で収める (隣接行はみ出し防止)

    # ────────────────────────────────────────────────
    # Section 2: 国民の祝日リスト (rows 7-26)
    # ────────────────────────────────────────────────
    ws['A7'] = "【Section 2】 国民の祝日リスト"
    ws['A7'].font = Font(bold=True, size=12, color="1F3864")
    ws.merge_cells('A7:D7')

    ws['A8'] = ("「祝日リスト再生成」で自動生成されます。"
                "D列に「○」を入力するとその祝日を休業日に設定できます (空欄=営業日)。")
    ws['A8'].font = NOTE_FONT
    ws['A8'].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells('A8:X8')
    ws.row_dimensions[8].height = 30

    # ヘッダー (row 9)
    holiday_headers = ["日付", "曜日", "祝日名", "休業にする"]
    for i, h in enumerate(holiday_headers, start=1):
        c = ws.cell(row=9, column=i, value=h)
        style_header(c)

    # 22行分の祝日エントリ枠 (rows 10-31)
    # 注: 振替休日・国民の休日を含めると年度内で最大19〜20件発生する。
    # 2026年度実績: 19件 (固定10 + ハッピーマンデー4 + 春秋分2 + 振替2 + 国民の休日1)
    # 余裕をもって22行確保。
    HOLIDAY_FIRST_ROW = 10
    HOLIDAY_LAST_ROW = 31  # 22行 (10..31)
    for r in range(HOLIDAY_FIRST_ROW, HOLIDAY_LAST_ROW + 1):
        for col in range(1, 5):
            c = ws.cell(row=r, column=col)
            c.border = BORDER
            c.alignment = Alignment(horizontal="center", vertical="center")
            if col == 1:
                c.number_format = "yyyy-mm-dd"
            elif col == 4:
                style_input(c)  # 入力セル(黄)

    # データ検証: D列(休業にする)は ○ または 空欄
    dv_close = DataValidation(type="list", formula1='"○"', allow_blank=True)
    dv_close.add(f"D{HOLIDAY_FIRST_ROW}:D{HOLIDAY_LAST_ROW}")
    ws.add_data_validation(dv_close)

    # 条件付き書式: D列に ○ がある祝日行を赤系背景
    red_fill = PatternFill("solid", fgColor="FFC7CE")
    rule_holiday = FormulaRule(formula=[f'$D{HOLIDAY_FIRST_ROW}="○"'], fill=red_fill)
    ws.conditional_formatting.add(
        f"A{HOLIDAY_FIRST_ROW}:D{HOLIDAY_LAST_ROW}",
        rule_holiday
    )

    # ────────────────────────────────────────────────
    # Section 3: 年間カレンダーグリッド (rows 33-)
    # ────────────────────────────────────────────────
    GRID_TITLE_ROW = 33
    ws.cell(row=GRID_TITLE_ROW, column=1, value="【Section 3】 年間カレンダーグリッド").font = Font(bold=True, size=12, color="1F3864")
    ws.merge_cells(start_row=GRID_TITLE_ROW, start_column=1, end_row=GRID_TITLE_ROW, end_column=24)

    desc = ws.cell(row=GRID_TITLE_ROW + 1, column=1, value=(
        "「カレンダー再生成」で日付が埋まります。"
        "セルを選択して直下の【⑤営業/休業切替】ボタンで 営業(白)↔休業(赤) を切替えられます。"
        "ドラッグで範囲選択 / Ctrl+クリックで複数選択 → ボタン1回で一括切替も可能です。"
        "日曜は自動で休業、Section 2 で休業設定した祝日も自動で赤になります。"
    ))
    desc.font = NOTE_FONT
    desc.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=GRID_TITLE_ROW + 1, start_column=1, end_row=GRID_TITLE_ROW + 1, end_column=24)
    ws.row_dimensions[GRID_TITLE_ROW + 1].height = 32

    # 行35 はグリッド操作ボタン (③④⑤) 配置用に高さを確保
    # build_phase4.py の add_calendar_buttons 参照
    ws.row_dimensions[GRID_TITLE_ROW + 2].height = 54   # ~19mm: ボタンを余裕で収める

    # 3列×4段の月グリッド
    # 各月ブロック: 1ヘッダ行 + 1曜日行 + 6週行 = 8行
    # 各月ブロック: 7曜日列 + 1空白列 = 8列
    weekday_labels = ["日", "月", "火", "水", "木", "金", "土"]
    fiscal_months = [4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3]

    GRID_START_ROW = GRID_TITLE_ROW + 3   # row 31
    BLOCK_HEIGHT = 8
    BLOCK_WIDTH = 8  # 7曜日 + 1空白
    SUNDAY_HEADER_FILL = PatternFill("solid", fgColor="C00000")
    SATURDAY_HEADER_FILL = PatternFill("solid", fgColor="0070C0")
    WEEKDAY_HEADER_FILL = PatternFill("solid", fgColor="595959")
    MONTH_TITLE_FONT = Font(bold=True, size=11, color="1F3864")

    for row_block in range(4):
        for col_block in range(3):
            month_idx = row_block * 3 + col_block  # 0..11
            month_num = fiscal_months[month_idx]

            base_row = GRID_START_ROW + row_block * BLOCK_HEIGHT
            base_col = 1 + col_block * BLOCK_WIDTH  # 1, 9, 17

            # 月見出し行
            month_label = ws.cell(row=base_row, column=base_col, value=f"{month_num}月")
            month_label.font = MONTH_TITLE_FONT
            month_label.alignment = Alignment(horizontal="center", vertical="center")
            month_label.border = BORDER
            ws.merge_cells(
                start_row=base_row, start_column=base_col,
                end_row=base_row, end_column=base_col + 6
            )

            # 曜日見出し行 (base_row+1)
            for i, w in enumerate(weekday_labels):
                c = ws.cell(row=base_row + 1, column=base_col + i, value=w)
                c.font = Font(bold=True, color="FFFFFF", size=10)
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = BORDER
                if i == 0:
                    c.fill = SUNDAY_HEADER_FILL
                elif i == 6:
                    c.fill = SATURDAY_HEADER_FILL
                else:
                    c.fill = WEEKDAY_HEADER_FILL

            # 6週分の日付セル (base_row+2 〜 base_row+7)
            for week in range(6):
                for day_col in range(7):
                    c = ws.cell(row=base_row + 2 + week, column=base_col + day_col)
                    c.border = BORDER
                    c.alignment = Alignment(horizontal="center", vertical="center")
                    c.font = Font(size=10)

    # ────────────────────────────────────────────────
    # Section 4: 操作手順ガイド (rows after grid)
    # ※ 実ボタンは行6に配置 (build_phase4.py の add_calendar_buttons 参照)
    # ────────────────────────────────────────────────
    BTN_TITLE_ROW = GRID_START_ROW + 4 * BLOCK_HEIGHT + 1  # 69
    ws.cell(row=BTN_TITLE_ROW, column=1, value="【Section 4】 操作手順ガイド").font = Font(bold=True, size=12, color="1F3864")
    ws.merge_cells(start_row=BTN_TITLE_ROW, start_column=1, end_row=BTN_TITLE_ROW, end_column=24)

    guide_lines = [
        "1. B4 に年度を入力 (例: 2026)",
        "2. 行6の【①祝日リスト再生成】ボタンを押す → Section 2 に祝日が表示されます",
        "3. Section 2 の D列「休業にする」で、休業にする祝日に「○」を入力",
        "4. 【②カレンダー再生成】ボタンを押す → Section 3 にカレンダーが表示されます",
        "5. 特別休業日 (お盆・年末年始等) を選択し【⑤営業/休業切替】ボタンを押す",
        "    ・連続日: ドラッグで範囲選択 → ⑤ボタン1回で一括切替",
        "    ・離れた日: Ctrl+クリックで複数選択 → ⑤ボタン1回で一括切替",
        "    ・1日だけ: そのセルを選択 → ⑤ボタン",
        "6. 【③カレンダー確定】ボタンを押す → 年度カレンダーマスタが自動生成されます",
        "",
        "※ ボタンが反応しない場合: ツール→マクロ→マクロを実行 から直接呼び出せます。",
        "※ やり直したい場合は【④カレンダーリセット】ボタンで初期状態に戻せます。",
    ]
    for i, txt in enumerate(guide_lines):
        r = BTN_TITLE_ROW + 1 + i
        ws.cell(row=r, column=1, value=txt).font = NOTE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=24)

    # 名前付き範囲 (マクロから参照)
    wb.defined_names.add(DefinedName('カレンダー設定_年度', attr_text="年度カレンダー設定!$B$4"))
    wb.defined_names.add(DefinedName('カレンダー設定_事業所名', attr_text="年度カレンダー設定!$B$5"))
    wb.defined_names.add(DefinedName('カレンダー設定_祝日先頭行',
        attr_text=f"年度カレンダー設定!$A${HOLIDAY_FIRST_ROW}"))
    wb.defined_names.add(DefinedName('カレンダー設定_祝日末尾行',
        attr_text=f"年度カレンダー設定!$A${HOLIDAY_LAST_ROW}"))
    wb.defined_names.add(DefinedName('カレンダー設定_グリッド開始行',
        attr_text=f"年度カレンダー設定!$A${GRID_START_ROW}"))

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A4"

    print(f"✓ 年度カレンダー設定 シート作成 (祝日17行枠 + 12ヶ月3×4グリッド)")
    return ws


# ============================================================
# 実行
# ============================================================
build_readme(wb)
build_settings(wb)
build_users(wb)
build_calendar(wb)
build_calendar_settings(wb)

# シート順序を README が先頭になるように
wb.save(OUTPUT)
print(f"\n✅ 保存完了: {OUTPUT}")
print(f"   シート: {wb.sheetnames}")
