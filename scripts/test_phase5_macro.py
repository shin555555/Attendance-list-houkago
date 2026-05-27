# -*- coding: utf-8 -*-
"""
test_phase5_macro.py  —  Phase 5 マクロ E2E テスト (§9.4)

テスト対象: AttendanceMacros.bas の関数・サブルーチン

テスト一覧:
  TM1: IsMonthlySheet — YYYY-MM バリデーション (6 ケース)
  TM2: DaysInMonth    — 月日数計算（うるう年含む 5 ケース）
  TM3: GetLastMonthlySheet — 最新月次シート = 2027-03
  TM4: FindSourceSheet31  — 31日シートを正しく検出
  TM5: GrayOutDay     — A-H列・N列が #D9D9D9 になること
  TM6: calculateAll() — 例外なく全シート再計算
  TM7: UpdateSummaryFormulas (利用者) — 28日月サマリ数式の範囲が G19:G46
  TM8: UpdateSummaryFormulas (社員)   — 30日月の残業数式に SUMPRODUCT が含まれること

実行方法:
  "C:\\Program Files\\LibreOffice\\program\\python.exe" scripts/test_phase5_macro.py

注意:
  CreateMonthlySheet / ProtectAllSheets / ExportSharoushiPDF は InputBox/FilePicker を
  使うため headless モードでの直接呼び出しは不可。
  代わりに、それらが依存するサブルーチン (GrayOutDay, UpdateSummaryFormulas) を
  個別にテストする。
"""

import sys, io, os, time, subprocess, socket
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')

SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
PROJECT_DIR = os.path.dirname(SCRIPT_DIR)
ODS_FILE    = os.path.join(PROJECT_DIR, "A型出勤簿_2026年度_v7.0.ods")

LO_PROGRAM   = r"C:\Program Files\LibreOffice\program"
LO_SOFFICE   = os.path.join(LO_PROGRAM, "soffice.exe")
LISTEN_HOST  = "localhost"
LISTEN_PORT  = 2004   # シナリオテスト(2002)と競合しないポート

# レイアウト定数
BLOCK_SIZE      = 37
FIRST_BLOCK_ROW = 17   # 1-indexed
MAX_USERS       = 20
NUM_EMPLOYEES   = 5


# ============================================================
# LO 接続ユーティリティ
# ============================================================

def is_port_open(host, port):
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        s.settimeout(1); s.connect((host, port)); s.close(); return True
    except Exception:
        return False


def start_libreoffice():
    if is_port_open(LISTEN_HOST, LISTEN_PORT):
        print("  LibreOffice は既に起動中"); return None
    print("  LibreOffice を headless 起動中...")
    cmd = [LO_SOFFICE,
           "--headless", "--invisible", "--nocrashreport",
           "--nodefault", "--nofirststartwizard", "--nologo", "--norestore",
           f"--accept=socket,host={LISTEN_HOST},port={LISTEN_PORT}"
           ";urp;StarOffice.ComponentContext"]
    proc = subprocess.Popen(cmd)
    for _ in range(30):
        time.sleep(1)
        if is_port_open(LISTEN_HOST, LISTEN_PORT):
            print("  起動完了"); return proc
    raise RuntimeError("LibreOffice 起動タイムアウト")


def connect_uno():
    import uno
    ctx0 = uno.getComponentContext()
    resolver = ctx0.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", ctx0)
    ctx = resolver.resolve(
        f"uno:socket,host={LISTEN_HOST},port={LISTEN_PORT}"
        ";urp;StarOffice.ComponentContext")
    smgr = ctx.ServiceManager
    desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
    return desktop, ctx


def open_ods(desktop):
    import uno
    from com.sun.star.beans import PropertyValue
    url = uno.systemPathToFileUrl(ODS_FILE)
    p0 = PropertyValue(); p0.Name = "MacroExecutionMode"; p0.Value = 4  # ALWAYS_EXECUTE
    p1 = PropertyValue(); p1.Name = "Hidden";             p1.Value = True
    doc = desktop.loadComponentFromURL(url, "_blank", 0, (p0, p1))
    # マクロライブラリをロード
    doc.BasicLibraries.loadLibrary("Standard")
    return doc


# ============================================================
# Basic スクリプト呼び出しヘルパー
# ============================================================

def call_basic(doc, func_name, *args):
    """
    AttendanceMacros モジュール内の関数/Subを UNO 経由で呼び出す。
    返り値は (result, outArgs) のタプル。
    """
    url = (f"vnd.sun.star.script:Standard.AttendanceMacros.{func_name}"
           f"?language=Basic&location=document")
    script = doc.getScriptProvider().getScript(url)
    result, out_args, _ = script.invoke(args, (), ())
    return result


# ============================================================
# テストハーネス
# ============================================================

class MacroTestHarness:
    def __init__(self, doc):
        self.doc = doc
        self.results = []

    def ok(self, passed, name, expected="", actual="", note=""):
        mark = "✅" if passed else "❌"
        print(f"  {mark} {name}")
        if expected != "" or actual != "":
            print(f"     期待: {expected}  実測: {actual}" +
                  (f"  ({note})" if note else ""))
        self.results.append((passed, name))
        return passed

    def recalc(self):
        self.doc.calculateAll()

    def summary(self):
        total  = len(self.results)
        passed = sum(1 for ok, _ in self.results if ok)
        print()
        print("=" * 60)
        print(f"マクロ E2E テスト結果: {passed}/{total} 合格")
        print("=" * 60)
        if passed < total:
            print("\n失敗したテスト:")
            for ok, name in self.results:
                if not ok:
                    print(f"  ❌ {name}")
        return passed == total


# ============================================================
# TM1: IsMonthlySheet
# ============================================================

def test_tm1(h):
    print("\n[TM1] IsMonthlySheet — YYYY-MM バリデーション")
    cases = [
        ("2026-04", True,  "正常な月次シート名"),
        ("2027-03", True,  "年度末"),
        ("2026-13", False, "月が 13 → 無効"),
        ("abc-04",  False, "年が非数値"),
        ("2026-4",  False, "月が1桁"),
        ("月間勤務表", False, "集計シート名"),
    ]
    all_ok = True
    for name, expected, desc in cases:
        result = call_basic(h.doc, "IsMonthlySheet", name)
        ok = (bool(result) == expected)
        if not ok:
            all_ok = False
            h.ok(False, f"TM1 IsMonthlySheet({name})",
                 expected, bool(result), desc)
    h.ok(all_ok, f"TM1 IsMonthlySheet — {len(cases)} ケース",
         "全合格", "全合格" if all_ok else "一部失敗")


# ============================================================
# TM2: DaysInMonth
# ============================================================

def test_tm2(h):
    print("\n[TM2] DaysInMonth — 月日数計算")
    cases = [
        (2026,  4, 30, "4月 = 30日"),
        (2026,  7, 31, "7月 = 31日"),
        (2026, 12, 31, "12月 = 31日"),
        (2026,  2, 28, "2026年2月 = 28日（平年）"),
        (2024,  2, 29, "2024年2月 = 29日（うるう年）"),
    ]
    all_ok = True
    for year, month, expected, desc in cases:
        result = int(call_basic(h.doc, "DaysInMonth", year, month))
        ok = (result == expected)
        if not ok:
            all_ok = False
            h.ok(False, f"TM2 DaysInMonth({year}-{month:02d})",
                 expected, result, desc)
    h.ok(all_ok, f"TM2 DaysInMonth — {len(cases)} ケース",
         "全合格", "全合格" if all_ok else "一部失敗")


# ============================================================
# TM3: GetLastMonthlySheet
# ============================================================

def test_tm3(h):
    print("\n[TM3] GetLastMonthlySheet — 最新月次シート")
    result = str(call_basic(h.doc, "GetLastMonthlySheet", h.doc))
    expected = "2027-03"
    h.ok(result == expected, "TM3 GetLastMonthlySheet", expected, result)


# ============================================================
# TM4: FindSourceSheet31
# ============================================================

def test_tm4(h):
    print("\n[TM4] FindSourceSheet31 — 31日シート検出")
    result = str(call_basic(h.doc, "FindSourceSheet31", h.doc))
    # 返却シートが 31日の月であることを確認
    months_31 = {1, 3, 5, 7, 8, 10, 12}
    try:
        year  = int(result[:4])
        month = int(result[5:])
        is_31 = (month in months_31)
    except Exception:
        is_31 = False
        month = -1
    h.ok(is_31, "TM4 FindSourceSheet31",
         "31日の月", f"{result}（{month}月）",
         "31日月: 1,3,5,7,8,10,12")


# ============================================================
# TM5: GrayOutDay — セル背景色
# ============================================================

def test_tm5(h):
    print("\n[TM5] GrayOutDay — グレーアウト効果")
    ws        = h.doc.Sheets.getByName("2026-04")
    block_r0  = FIRST_BLOCK_ROW - 1          # 0-indexed = 16 (user 1)
    test_day  = 15                            # 15日をグレーアウト
    test_row  = block_r0 + 1 + test_day      # 0-indexed

    # GrayOutDay 実行
    call_basic(h.doc, "GrayOutDay", ws, block_r0, test_day)

    GRAY = 0xD9D9D9  # RGB(217,217,217)

    # A列 (col=0) の背景色
    col_a_color = ws.getCellByPosition(0, test_row).CellBackColor
    h.ok(col_a_color == GRAY, "TM5 GrayOutDay A列背景色",
         f"#{GRAY:06X}", f"#{col_a_color & 0xFFFFFF:06X}")

    # H列 (col=7) の背景色
    col_h_color = ws.getCellByPosition(7, test_row).CellBackColor
    h.ok(col_h_color == GRAY, "TM5 GrayOutDay H列背景色",
         f"#{GRAY:06X}", f"#{col_h_color & 0xFFFFFF:06X}")

    # N列 (col=13) の背景色
    col_n_color = ws.getCellByPosition(13, test_row).CellBackColor
    h.ok(col_n_color == GRAY, "TM5 GrayOutDay N列背景色",
         f"#{GRAY:06X}", f"#{col_n_color & 0xFFFFFF:06X}")

    # A列の内容がクリアされていること（値=0 かつ 数式=空）
    cell_a = ws.getCellByPosition(0, test_row)
    content_cleared = (cell_a.getFormula() == "" and cell_a.getValue() == 0)
    h.ok(content_cleared, "TM5 GrayOutDay A列コンテンツクリア",
         "空", f"formula={cell_a.getFormula()!r} val={cell_a.getValue()}")


# ============================================================
# TM6: calculateAll() — 全シート再計算
# ============================================================

def test_tm6(h):
    print("\n[TM6] calculateAll() — 全シート再計算")
    try:
        h.doc.calculateAll()
        h.ok(True, "TM6 calculateAll() 例外なし完了")
    except Exception as e:
        h.ok(False, "TM6 calculateAll()", "成功", f"例外: {e}")


# ============================================================
# TM7: UpdateSummaryFormulas (利用者, 28日月)
# ============================================================

def test_tm7(h):
    print("\n[TM7] UpdateSummaryFormulas — 利用者 28日月サマリ数式")
    ws         = h.doc.Sheets.getByName("2026-04")
    block_r0   = FIRST_BLOCK_ROW - 1   # 0-indexed = 16 (user 1)
    n_days     = 28
    master_row = 5                      # 利用者1のマスタ行 (1-indexed)

    call_basic(h.doc, "UpdateSummaryFormulas", ws, block_r0, n_days, master_row)
    h.recalc()

    # nFirst = block_r0 + 3 = 19 (1-indexed)
    # nLast  = block_r0 + 2 + 28 = 46 (1-indexed)
    # 出勤日数セル: col=10, row=block_r0+2 (0-indexed) = 18
    attend_cell  = ws.getCellByPosition(10, block_r0 + 2)
    formula      = attend_cell.getFormula()
    has_g19      = "G19" in formula.upper()
    has_g46      = "G46" in formula.upper()
    h.ok(has_g19 and has_g46,
         "TM7 出勤日数 COUNTIF 範囲 G19:G46",
         "G19:G46", formula[:80] if formula else "(空)")

    # 総労働時間セル (nBlockRow+5, col=10)
    hours_cell   = ws.getCellByPosition(10, block_r0 + 5)
    hours_formula = hours_cell.getFormula()
    has_sum_hours = "SUM" in hours_formula.upper()
    h.ok(has_sum_hours, "TM7 総労働時間 SUM 数式あり",
         "SUM(...)", hours_formula[:60] if hours_formula else "(空)")

    # 時間単位有給内訳 (nBlockRow+7, col=10) に TEXTJOIN が含まれること
    hleave_cell    = ws.getCellByPosition(10, block_r0 + 7)
    hleave_formula = hleave_cell.getFormula()
    has_textjoin   = "TEXTJOIN" in hleave_formula.upper()
    h.ok(has_textjoin, "TM7 時間単位有給内訳 TEXTJOIN 数式あり",
         "TEXTJOIN(...)", hleave_formula[:60] if hleave_formula else "(空)")


# ============================================================
# TM8: UpdateSummaryFormulas (社員, 30日月) — 残業数式
# ============================================================

def test_tm8(h):
    print("\n[TM8] UpdateSummaryFormulas — 社員 30日月 残業数式")
    ws          = h.doc.Sheets.getByName("2026-04")
    # 社員1: u=20 → block_r0 = 16 + 20*37 = 756 (0-indexed)
    emp_block_r0  = FIRST_BLOCK_ROW - 1 + MAX_USERS * BLOCK_SIZE   # = 756
    n_days        = 30
    emp_master_row = 25     # 社員1のマスタ行 (1-indexed: MAX_USERS+5 = row 25)

    call_basic(h.doc, "UpdateSummaryFormulas", ws, emp_block_r0, n_days, emp_master_row)
    h.recalc()

    # nFirst = emp_block_r0 + 3 = 759 (1-indexed)
    # nLast  = emp_block_r0 + 2 + 30 = 788 (1-indexed)

    # 残業時間合計: r+8 (0-indexed: emp_block_r0+8 = 764), col=10
    ot_total_cell    = ws.getCellByPosition(10, emp_block_r0 + 8)
    ot_total_formula = ot_total_cell.getFormula()
    has_sumproduct   = "SUMPRODUCT" in ot_total_formula.upper()
    h.ok(has_sumproduct,
         "TM8 残業時間合計 SUMPRODUCT 数式あり",
         "SUMPRODUCT(...)", ot_total_formula[:80] if ot_total_formula else "(空)")

    # 残業時間合計 数式に G759:G788 が含まれること
    has_g759 = "G759" in ot_total_formula
    has_g788 = "G788" in ot_total_formula
    h.ok(has_g759 and has_g788,
         "TM8 残業時間合計の集計範囲 G759:G788",
         "G759:G788", ot_total_formula[:80] if ot_total_formula else "(空)")

    # 残業内訳テキスト: r+9 (0-indexed: emp_block_r0+9 = 765), col=10
    ot_break_cell    = ws.getCellByPosition(10, emp_block_r0 + 9)
    ot_break_formula = ot_break_cell.getFormula()
    has_textjoin_ot  = "TEXTJOIN" in ot_break_formula.upper()
    h.ok(has_textjoin_ot,
         "TM8 残業内訳テキスト TEXTJOIN 数式あり",
         "TEXTJOIN(...)", ot_break_formula[:80] if ot_break_formula else "(空)")


# ============================================================
# メイン
# ============================================================

def main():
    print("=" * 60)
    print("Phase 5 マクロ E2E テスト (§9.4)")
    print("=" * 60)

    start_libreoffice()
    desktop, ctx = connect_uno()

    print(f"\n📂 ODS ファイルを開く: {os.path.basename(ODS_FILE)}")
    doc = open_ods(desktop)
    print(f"  シート数: {doc.Sheets.Count}")

    h = MacroTestHarness(doc)

    try:
        test_tm1(h)
        test_tm2(h)
        test_tm3(h)
        test_tm4(h)
        test_tm5(h)
        test_tm6(h)
        test_tm7(h)
        test_tm8(h)
    finally:
        try:
            doc.close(False)
        except Exception:
            pass
        try:
            ctx.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", ctx).terminate()
        except Exception:
            pass

    all_passed = h.summary()
    sys.exit(0 if all_passed else 1)


if __name__ == "__main__":
    main()
