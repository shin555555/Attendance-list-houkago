# -*- coding: utf-8 -*-
"""
Phase 5 単体テスト (要件定義書 §9.1): 数式レベルの動作検証

対象: A型出勤簿_2026年度_v6.0.xlsx の月次シート「2026-04」利用者1
前提マスタ:
  - 利用者1 契約: 10:00-16:00, 休憩適用=はい
  - 出社丸め=30分(CEILING), 退社丸め=30分(FLOOR)
  - 休憩1: 12:00-13:00

テストケース (契約時刻キャップ適用後の期待値):
  T1. 10:00-16:00                → 労働 5h (基本パターン、1h休憩控除)
  T2. 9:00-17:00                 → 労働 5h (契約外時間は 10:00/16:00 にキャップ)
  T3. 10:15-16:00                → 労働 4.5h (出社切上 10:15→10:30)
  T4. 10:00-15:55                → 労働 4.5h (退社切捨 15:55→15:30)
  T5. 13:00-16:00                → 労働 3h (午後のみ勤務、休憩時間外)
  T7. D19="欠"                   → 労働=0, 欠勤日数+1
  T8. D19="有"                   → 労働=0, 有給日数+1
  T9. N19=2 (時間単位有給のみ)    → 時間単位有給合計=2h, 有給日数=0
  T10. D19=10:00 E19=12:00 N21=3 → 労働 2h + 時間単位有給合計 3h (別計上)
  T11. N19=2 → 内訳 = "1日2時間有休" (TEXTJOIN 表示)

※ 日またぎ勤務（夜勤）は D-023 で要件除外のためテスト対象外。
※ 時間単位有給は D-024 (v6.0) で追加。

実行:
  "C:\\Program Files\\LibreOffice\\program\\python.exe" scripts/test_phase5_unit.py
"""

import sys, io, os, shutil, time, subprocess, socket
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_DIR = os.path.dirname(SCRIPT_DIR)
SRC_FILE = os.path.join(PROJECT_DIR, "A型出勤簿_2026年度_v7.0.xlsx")
TEST_FILE = os.path.join(PROJECT_DIR, "_test_phase5_temp.xlsx")
REPORT_FILE = os.path.join(PROJECT_DIR, "docs", "05_テスト結果.md")

LO_PROGRAM = r"C:\Program Files\LibreOffice\program"
LO_SOFFICE = os.path.join(LO_PROGRAM, "soffice.exe")
LISTEN_HOST, LISTEN_PORT = "localhost", 2002

# 利用者1 Day1 のセル位置 (0-indexed for UNO)
# start_row=17 (1-indexed) → Day1 は 1-indexed row 19 → 0-indexed row 18
USER1_DAY1_ROW = 18
COL_D = 3   # 出社
COL_E = 4   # 退社
COL_F = 5   # 休憩(計算)
COL_G = 6   # 労働時間(計算)
COL_K = 10  # サマリ値列
COL_N = 13  # 時間単位有給 (v6.0)

# サマリセル (0-indexed)
ROW_ATTEND = 18  # K19 = 出勤日数
ROW_ABSENT = 19  # K20 = 欠勤日数
ROW_LEAVE  = 20  # K21 = 有給日数
ROW_HOURS  = 21  # K22 = 総労働時間
ROW_HLEAVE = 22  # K23 = 時間単位有給合計 (v6.0)
ROW_HBREAK = 23  # K24 = 時間単位有給内訳 (v6.0)

# Day3 = Day1 + 2 (0-indexed row 20 = 1-indexed row 21)
USER1_DAY3_ROW = USER1_DAY1_ROW + 2

# 社員1 (ID 21) ブロック定数 (v7.0)
# FIRST_BLOCK_ROW=17, BLOCK_SIZE=37, MAX_USERS=20
# Employee 1 block start: 17 + 20*37 = 757 (1-indexed) = 756 (0-indexed)
EMP1_BLOCK_R_1IDX = 17 + 20 * 37          # = 757 (1-indexed)
EMP1_DAY1_ROW = EMP1_BLOCK_R_1IDX + 2 - 1  # r+2 → 759 (1-indexed) = 758 (0-indexed)
EMP1_DAY2_ROW = EMP1_DAY1_ROW + 1          # 759 (0-indexed)
ROW_EMP1_OT_TOTAL = EMP1_BLOCK_R_1IDX + 8 - 1   # r+8 → 765 (1-indexed) = 764 (0-indexed)
ROW_EMP1_OT_BREAK = EMP1_BLOCK_R_1IDX + 9 - 1   # r+9 → 766 (1-indexed) = 765 (0-indexed)


def is_port_open(host, port):
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        s.settimeout(1)
        s.connect((host, port)); s.close()
        return True
    except Exception:
        return False


def start_libreoffice():
    if is_port_open(LISTEN_HOST, LISTEN_PORT):
        print("  LibreOffice は既に起動中")
        return None
    print("  LibreOffice を headless 起動中...")
    cmd = [LO_SOFFICE, "--headless", "--invisible", "--nocrashreport",
           "--nodefault", "--nofirststartwizard", "--nologo", "--norestore",
           f"--accept=socket,host={LISTEN_HOST},port={LISTEN_PORT};urp;StarOffice.ComponentContext"]
    proc = subprocess.Popen(cmd)
    for _ in range(30):
        time.sleep(1)
        if is_port_open(LISTEN_HOST, LISTEN_PORT):
            print("  起動完了")
            return proc
    raise RuntimeError("LibreOffice 起動タイムアウト")


def connect_uno():
    import uno
    ctx0 = uno.getComponentContext()
    resolver = ctx0.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", ctx0)
    ctx = resolver.resolve(
        f"uno:socket,host={LISTEN_HOST},port={LISTEN_PORT};urp;StarOffice.ComponentContext")
    return ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)


def file_url(path):
    import uno
    return uno.systemPathToFileUrl(os.path.abspath(path))


def time_serial(h, m):
    """時:分 → シリアル値 (0.0〜1.0)"""
    return (h * 60 + m) / (24 * 60)


def fmt_hours(serial):
    """シリアル値を労働時間 H:MM 表示に"""
    total_min = round(serial * 24 * 60)
    h, m = divmod(total_min, 60)
    return f"{h}:{m:02d}"


class TestHarness:
    def __init__(self, sheet, doc):
        self.sheet = sheet
        self.doc = doc
        self.results = []  # [(passed, name, expected, actual, note)]

    def set_time(self, col, row, h, m):
        self.sheet.getCellByPosition(col, row).setValue(time_serial(h, m))

    def set_text(self, col, row, text):
        self.sheet.getCellByPosition(col, row).setString(text)

    def clear(self, col, row):
        # 文字列も数値も両方クリアするため、setString("") でリセット
        cell = self.sheet.getCellByPosition(col, row)
        cell.setString("")
        # 空文字も残してしまうので、明示的に setFormula("") で完全クリア
        cell.setFormula("")

    def get_value(self, col, row):
        return self.sheet.getCellByPosition(col, row).getValue()

    def get_string(self, col, row):
        return self.sheet.getCellByPosition(col, row).getString()

    def recalc(self):
        self.doc.calculateAll()

    def clear_day1(self):
        self.clear(COL_D, USER1_DAY1_ROW)
        self.clear(COL_E, USER1_DAY1_ROW)
        self.clear(COL_N, USER1_DAY1_ROW)  # v6.0 時間単位有給

    def clear_day(self, day_row):
        """指定行の入力セルをクリア。"""
        self.clear(COL_D, day_row)
        self.clear(COL_E, day_row)
        self.clear(COL_N, day_row)

    def check_hours(self, name, expected_hours, tol=0.01):
        """G19 (労働時間) の期待値チェック"""
        actual_serial = self.get_value(COL_G, USER1_DAY1_ROW)
        actual_str = self.get_string(COL_G, USER1_DAY1_ROW)
        actual_hours = actual_serial * 24

        if expected_hours is None:
            passed = (actual_str == "" or actual_hours == 0)
            expected_str = "空白 or 0"
        else:
            passed = abs(actual_hours - expected_hours) < tol
            expected_str = f"{expected_hours}h"

        mark = "✅" if passed else "❌"
        print(f"  {mark} {name}")
        print(f"     期待: {expected_str}, 実測: {fmt_hours(actual_serial)} ({actual_hours:.4f}h)")
        return passed, actual_str, expected_str

    def record(self, passed, name, expected, actual, note=""):
        self.results.append((passed, name, expected, actual, note))


def run_all_tests(harness):
    H = harness

    print("\n【単体テスト 9.1: 数式レベル】")
    print("=" * 60)

    # ──────────────────────────────────────────────
    # ケース1: 10:00-16:00 休憩1h → 労働 5h
    # ──────────────────────────────────────────────
    H.clear_day1()
    H.set_time(COL_D, USER1_DAY1_ROW, 10, 0)
    H.set_time(COL_E, USER1_DAY1_ROW, 16, 0)
    H.recalc()
    passed, actual, expected = H.check_hours(
        "T1: 10:00-16:00 (基本) → 労働 5h", 5.0)
    H.record(passed, "T1: 10:00-16:00 基本パターン", expected, actual,
             "契約時間内 + 休憩1h控除")

    # ──────────────────────────────────────────────
    # ケース2: 9:00-17:00 → 契約キャップで労働 5h
    # ──────────────────────────────────────────────
    H.clear_day1()
    H.set_time(COL_D, USER1_DAY1_ROW, 9, 0)
    H.set_time(COL_E, USER1_DAY1_ROW, 17, 0)
    H.recalc()
    passed, actual, expected = H.check_hours(
        "T2: 9:00-17:00 (契約外早出/残業) → 労働 5h (キャップ)", 5.0)
    H.record(passed, "T2: 9:00-17:00 契約時間キャップ", expected, actual,
             "契約外の早出・遅退は無視")

    # ──────────────────────────────────────────────
    # ケース3: 10:15-16:00 → 切上で10:30開始、労働 4.5h
    # ──────────────────────────────────────────────
    H.clear_day1()
    H.set_time(COL_D, USER1_DAY1_ROW, 10, 15)
    H.set_time(COL_E, USER1_DAY1_ROW, 16, 0)
    H.recalc()
    passed, actual, expected = H.check_hours(
        "T3: 10:15-16:00 (出社切上 10:30) → 労働 4.5h", 4.5)
    H.record(passed, "T3: 出社時刻の切上丸め(30分)", expected, actual,
             "10:15 → CEILING(30分) → 10:30")

    # ──────────────────────────────────────────────
    # ケース4: 10:00-15:55 → 切捨で15:30終了、労働 4.5h
    # ──────────────────────────────────────────────
    H.clear_day1()
    H.set_time(COL_D, USER1_DAY1_ROW, 10, 0)
    H.set_time(COL_E, USER1_DAY1_ROW, 15, 55)
    H.recalc()
    passed, actual, expected = H.check_hours(
        "T4: 10:00-15:55 (退社切捨 15:30) → 労働 4.5h", 4.5)
    H.record(passed, "T4: 退社時刻の切捨丸め(30分)", expected, actual,
             "15:55 → FLOOR(30分) → 15:30")

    # ──────────────────────────────────────────────
    # ケース5: 13:00-16:00 (午後のみ) → 労働 3h
    # ──────────────────────────────────────────────
    H.clear_day1()
    H.set_time(COL_D, USER1_DAY1_ROW, 13, 0)
    H.set_time(COL_E, USER1_DAY1_ROW, 16, 0)
    H.recalc()
    passed, actual, expected = H.check_hours(
        "T5: 13:00-16:00 (午後のみ・休憩時間外) → 労働 3h", 3.0)
    H.record(passed, "T5: 休憩時間帯外の勤務", expected, actual,
             "12:00-13:00 休憩と重ならない")

    # ──────────────────────────────────────────────
    # ケース6 (日またぎ) は D-023 により要件除外 → テスト対象外

    # ──────────────────────────────────────────────
    # ケース7: "欠" → 労働=0, 欠勤+1
    # ──────────────────────────────────────────────
    H.clear_day1()
    H.set_text(COL_D, USER1_DAY1_ROW, "欠")
    H.recalc()
    actual_hours = H.get_value(COL_G, USER1_DAY1_ROW) * 24
    absent_days = H.get_value(COL_K, ROW_ABSENT)
    p1 = (actual_hours == 0)
    p2 = (absent_days == 1)
    passed = p1 and p2
    mark = "✅" if passed else "❌"
    print(f"  {mark} T7: D19=\"欠\" → 労働0, 欠勤日数+1")
    print(f"     労働時間: {actual_hours:.2f}h ({'✓' if p1 else '✗'}), 欠勤日数: {absent_days} ({'✓' if p2 else '✗'})")
    H.record(passed, "T7: \"欠\" 欠勤の特殊処理",
             "労働0 + 欠勤+1", f"労働{actual_hours:.1f}h / 欠勤{absent_days}", "")

    # ──────────────────────────────────────────────
    # ケース8: "有" → 労働=0, 有給+1
    # ──────────────────────────────────────────────
    H.clear_day1()
    H.set_text(COL_D, USER1_DAY1_ROW, "有")
    H.recalc()
    actual_hours = H.get_value(COL_G, USER1_DAY1_ROW) * 24
    leave_days = H.get_value(COL_K, ROW_LEAVE)
    p1 = (actual_hours == 0)
    p2 = (leave_days == 1)
    passed = p1 and p2
    mark = "✅" if passed else "❌"
    print(f"  {mark} T8: D19=\"有\" → 労働0, 有給日数+1")
    print(f"     労働時間: {actual_hours:.2f}h ({'✓' if p1 else '✗'}), 有給日数: {leave_days} ({'✓' if p2 else '✗'})")
    H.record(passed, "T8: \"有\" 有給の特殊処理",
             "労働0 + 有給+1", f"労働{actual_hours:.1f}h / 有給{leave_days}", "")

    # ──────────────────────────────────────────────
    # ケース9 (v6.0): N19=2 (時間単位有給のみ) → 合計=2h, 有給日数=0
    # ──────────────────────────────────────────────
    H.clear_day1()
    H.sheet.getCellByPosition(COL_N, USER1_DAY1_ROW).setValue(2.0)
    H.recalc()
    hleave = H.get_value(COL_K, ROW_HLEAVE)
    leave_days = H.get_value(COL_K, ROW_LEAVE)
    work_hours = H.get_value(COL_G, USER1_DAY1_ROW) * 24
    p1 = abs(hleave - 2.0) < 0.01
    p2 = (leave_days == 0)
    p3 = (work_hours == 0)
    passed = p1 and p2 and p3
    mark = "✅" if passed else "❌"
    print(f"  {mark} T9: N19=2 (時間単位有給のみ) → 合計2h, 有給日数=0, 労働0h")
    print(f"     時間単位有給: {hleave:.2f}h ({'✓' if p1 else '✗'}), "
          f"有給日数: {leave_days} ({'✓' if p2 else '✗'}), "
          f"労働: {work_hours:.2f}h ({'✓' if p3 else '✗'})")
    H.record(passed, "T9: 時間単位有給単独",
             "合計2h / 有給日数0 / 労働0",
             f"合計{hleave:.1f}h / 有給{leave_days} / 労働{work_hours:.1f}h",
             "時間単位有給は有給日数に加算しない")

    # ──────────────────────────────────────────────
    # ケース10 (v6.0): Day1=10:00-12:00勤務, Day3 N列=3 → 労働2h + 時間単位有給3h
    # ──────────────────────────────────────────────
    H.clear_day1()
    H.clear_day(USER1_DAY3_ROW)
    H.set_time(COL_D, USER1_DAY1_ROW, 10, 0)
    H.set_time(COL_E, USER1_DAY1_ROW, 12, 0)
    H.sheet.getCellByPosition(COL_N, USER1_DAY3_ROW).setValue(3.0)
    H.recalc()
    total_hours = H.get_value(COL_K, ROW_HOURS) * 24
    hleave = H.get_value(COL_K, ROW_HLEAVE)
    # 10:00-12:00 は休憩12:00-13:00と接するが、退社=12:00のため休憩控除なし → 2h
    p1 = abs(total_hours - 2.0) < 0.01
    p2 = abs(hleave - 3.0) < 0.01
    passed = p1 and p2
    mark = "✅" if passed else "❌"
    print(f"  {mark} T10: 勤務2h + 時間単位有給3h → 別計上")
    print(f"     総労働時間: {total_hours:.2f}h ({'✓' if p1 else '✗'}), "
          f"時間単位有給: {hleave:.2f}h ({'✓' if p2 else '✗'})")
    H.record(passed, "T10: 労働+時間単位有給の別計上",
             "労働2h / 時間単位有給3h",
             f"労働{total_hours:.1f}h / 時間単位有給{hleave:.1f}h",
             "労働時間と時間単位有給は独立に集計")

    # ──────────────────────────────────────────────
    # ケース11 (v6.0): N19=2 → K24 内訳 = "1日2時間有休"
    # ──────────────────────────────────────────────
    H.clear_day1()
    H.clear_day(USER1_DAY3_ROW)
    H.sheet.getCellByPosition(COL_N, USER1_DAY1_ROW).setValue(2.0)
    H.recalc()
    breakdown = H.get_string(COL_K, ROW_HBREAK)
    expected_str = "1日2時間有休"
    passed = (breakdown == expected_str)
    mark = "✅" if passed else "❌"
    print(f"  {mark} T11: 時間単位有給内訳 TEXTJOIN 表示")
    print(f"     期待: {expected_str!r}, 実測: {breakdown!r}")
    H.record(passed, "T11: 時間単位有給内訳の自動生成",
             expected_str, breakdown,
             "TEXTJOIN + IF による赤字表示の検証")

    # 後始末
    H.clear_day1()
    H.clear_day(USER1_DAY3_ROW)
    H.recalc()


def run_employee_tests(harness):
    """社員テストケース TE1〜TE3（v7.0 社員対応 D-025）"""
    H = harness

    print("\n【社員テスト: 残業計算 (D-025 v7.0)】")
    print("=" * 60)
    print("前提: 社員1 (ID 21) 契約8h, 9:00-18:00, 休憩1 12:00-13:00")

    # TE1: 9:00-19:00 (9h勤務) → 残業1h
    H.clear(COL_D, EMP1_DAY1_ROW)
    H.clear(COL_E, EMP1_DAY1_ROW)
    H.set_time(COL_D, EMP1_DAY1_ROW, 9, 0)
    H.set_time(COL_E, EMP1_DAY1_ROW, 19, 0)
    H.recalc()
    ot_serial = H.get_value(COL_K, ROW_EMP1_OT_TOTAL)
    ot_hours = ot_serial * 24
    expected_ot = 1.0
    passed = abs(ot_hours - expected_ot) < 0.01
    mark = "✅" if passed else "❌"
    print(f"  {mark} TE1: 9:00-19:00 (契約8h) → 残業1h")
    print(f"     期待: {expected_ot}h, 実測: {ot_hours:.4f}h")
    H.record(passed, "TE1: 社員残業時間基本", f"{expected_ot}h", f"{ot_hours:.2f}h",
             "9:00-19:00 = 9h勤務(休憩1h控除) - 8h契約 = 1h残業")

    # TE2: 9:00-18:00 (8h勤務) → 残業なし
    H.clear(COL_D, EMP1_DAY1_ROW)
    H.clear(COL_E, EMP1_DAY1_ROW)
    H.set_time(COL_D, EMP1_DAY1_ROW, 9, 0)
    H.set_time(COL_E, EMP1_DAY1_ROW, 18, 0)
    H.recalc()
    ot_serial = H.get_value(COL_K, ROW_EMP1_OT_TOTAL)
    ot_hours = ot_serial * 24
    expected_ot = 0.0
    passed = abs(ot_hours - expected_ot) < 0.01
    mark = "✅" if passed else "❌"
    print(f"  {mark} TE2: 9:00-18:00 (契約8h) → 残業なし")
    print(f"     期待: {expected_ot}h, 実測: {ot_hours:.4f}h")
    H.record(passed, "TE2: 社員残業なし", f"{expected_ot}h", f"{ot_hours:.2f}h",
             "9:00-18:00 = 8h勤務(休憩1h控除) - 8h契約 = 0h残業")

    # TE3: Day1=9:00-19:00(1h残業), Day2=9:00-20:00(2h残業) → 内訳テキスト
    H.clear(COL_D, EMP1_DAY1_ROW)
    H.clear(COL_E, EMP1_DAY1_ROW)
    H.clear(COL_D, EMP1_DAY2_ROW)
    H.clear(COL_E, EMP1_DAY2_ROW)
    H.set_time(COL_D, EMP1_DAY1_ROW, 9, 0)
    H.set_time(COL_E, EMP1_DAY1_ROW, 19, 0)   # 1h残業
    H.set_time(COL_D, EMP1_DAY2_ROW, 9, 0)
    H.set_time(COL_E, EMP1_DAY2_ROW, 20, 0)   # 2h残業
    H.recalc()
    breakdown = H.get_string(COL_K, ROW_EMP1_OT_BREAK)
    expected_break = "1日1時間2日2時間残業(残業合計3時間)"
    passed = (breakdown == expected_break)
    mark = "✅" if passed else "❌"
    print(f"  {mark} TE3: 残業内訳テキスト自動生成")
    print(f"     期待: {expected_break!r}")
    print(f"     実測: {breakdown!r}")
    H.record(passed, "TE3: 残業内訳テキスト自動生成", expected_break, breakdown,
             "Day1:1h + Day2:2h → TEXTJOIN で合計テキスト生成")

    # 後始末
    H.clear(COL_D, EMP1_DAY1_ROW)
    H.clear(COL_E, EMP1_DAY1_ROW)
    H.clear(COL_D, EMP1_DAY2_ROW)
    H.clear(COL_E, EMP1_DAY2_ROW)
    H.recalc()


def write_report(results):
    """テスト結果を docs/05_テスト結果.md に書き出す。"""
    total = len(results)
    passed_count = sum(1 for r in results if r[0])
    failed_count = total - passed_count

    lines = []
    lines.append("# Phase 5 テスト結果\n")
    lines.append("**最終実施日**: 2026-04-17\n")
    lines.append("**対象ブック**: A型出勤簿_2026年度_v7.0.xlsx / v7.0.ods\n")
    lines.append("**テスト環境**: LibreOffice headless (UNO API)\n")
    lines.append("")
    lines.append("---\n")

    lines.append("## 1. 単体テスト (§9.1 数式レベル)\n")
    lines.append(f"**結果サマリ**: {passed_count}/{total} 合格 (失敗 {failed_count})\n")
    lines.append("")
    lines.append("### 前提条件\n")
    lines.append("- 対象セル: 月次シート「2026-04」利用者1 Day1 (D19-G19, サマリ K19-K22)")
    lines.append("- 利用者1 マスタ: 契約時刻 10:00-16:00, 休憩適用=はい, 契約労働時間=5h")
    lines.append("- 設定マスタ: 出社/退社丸め単位=30分, 休憩1 12:00-13:00")
    lines.append("")
    lines.append("### テスト結果詳細\n")
    lines.append("| # | テスト名 | 期待値 | 実測値 | 結果 | 備考 |")
    lines.append("|---|---------|--------|--------|------|------|")
    for i, (passed, name, expected, actual, note) in enumerate(results, 1):
        mark = "✅ 合格" if passed else "❌ 不合格"
        lines.append(f"| {i} | {name} | {expected} | {actual} | {mark} | {note} |")
    lines.append("")

    if failed_count > 0:
        lines.append("### 不合格ケースの扱い\n")
        for passed, name, expected, actual, note in results:
            if not passed:
                lines.append(f"- **{name}**")
                lines.append(f"  - 期待: {expected}, 実測: {actual}")
                lines.append(f"  - {note}")
        lines.append("")

    lines.append("---\n")
    lines.append("## 2. マクロE2Eテスト (§9.2 関連)\n")
    lines.append("🔄 未実施 (次セッションで test_phase5_macro.py を作成予定)\n")
    lines.append("")
    lines.append("---\n")
    lines.append("## 3. シナリオテスト (§9.2)\n")
    lines.append("🔄 未実施\n")
    lines.append("")
    lines.append("---\n")
    lines.append("## 4. 回帰テスト (§9.3)\n")
    lines.append("🔄 未実施 (旧ブックの過去データ準備待ち)\n")
    lines.append("")
    lines.append("---\n")
    lines.append("## 5. 視覚確認チェックリスト\n")
    lines.append("🔄 未作成 (次セッションで docs/06_E2Eチェックリスト.md を作成予定)\n")

    os.makedirs(os.path.dirname(REPORT_FILE), exist_ok=True)
    with open(REPORT_FILE, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print(f"\n📄 レポート出力: {REPORT_FILE}")


def main():
    print("=" * 60)
    print("Phase 5 単体テスト実行")
    print("=" * 60)

    if not os.path.exists(SRC_FILE):
        print(f"❌ ソースファイルが見つかりません: {SRC_FILE}")
        sys.exit(1)

    # テスト用コピー
    shutil.copy(SRC_FILE, TEST_FILE)
    print(f"\n📋 テストコピー: {os.path.basename(TEST_FILE)}")

    lo_proc = start_libreoffice()
    try:
        desktop = connect_uno()
        print("  UNO 接続成功")

        from com.sun.star.beans import PropertyValue
        load_props = []
        p = PropertyValue(); p.Name = "Hidden"; p.Value = True
        load_props.append(p)

        doc = desktop.loadComponentFromURL(
            file_url(TEST_FILE), "_blank", 0, tuple(load_props))

        try:
            sheet = doc.Sheets.getByName("2026-04")
            harness = TestHarness(sheet, doc)
            run_all_tests(harness)
            run_employee_tests(harness)

            # サマリ
            total = len(harness.results)
            passed = sum(1 for r in harness.results if r[0])
            print("\n" + "=" * 60)
            print(f"結果: {passed}/{total} 合格")
            print("=" * 60)

            write_report(harness.results)

        finally:
            doc.close(False)  # 保存せずに閉じる

    finally:
        # テストコピーを削除
        if os.path.exists(TEST_FILE):
            try:
                os.remove(TEST_FILE)
                print(f"🗑️  テストコピー削除: {os.path.basename(TEST_FILE)}")
            except Exception as e:
                print(f"⚠️  テストコピー削除失敗: {e}")


if __name__ == "__main__":
    main()
