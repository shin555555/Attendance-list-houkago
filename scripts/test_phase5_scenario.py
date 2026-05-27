# -*- coding: utf-8 -*-
"""
Phase 5 シナリオテスト (要件定義書 §9.2)

実行:
  "C:\\Program Files\\LibreOffice\\program\\python.exe" scripts/test_phase5_scenario.py

シナリオ一覧:
  S1: 欠勤0の月 → 皆勤手当=3,000円
  S2: 欠勤1日の月 → 皆勤手当=0円
  S3: 交通費個別上限ありの利用者 → 上限額で頭打ち
  S4: 在宅利用者 通所マーク(H列) → 通所回数×往復交通費
  S5: 月途中で利用者追加 → 月間勤務表・社労士サマリに即反映
  S6: 10名出勤入力 → 月間勤務表の◎カウントが正確

§9.3 回帰テストはスクリプト末尾のコメントを参照。
"""
import sys, io, os, shutil, time, subprocess, socket
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')

SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
PROJECT_DIR = os.path.dirname(SCRIPT_DIR)
SRC_FILE    = os.path.join(PROJECT_DIR, "A型出勤簿_2026年度_v7.0.xlsx")
TEST_FILE   = os.path.join(PROJECT_DIR, "_test_scenario_temp.xlsx")

LO_PROGRAM = r"C:\Program Files\LibreOffice\program"
LO_SOFFICE = os.path.join(LO_PROGRAM, "soffice.exe")
LISTEN_HOST, LISTEN_PORT = "localhost", 2002

# ============================================================
# レイアウト定数 (build_phase2/3 と同一)
# ============================================================
BLOCK_SIZE      = 37
FIRST_BLOCK_ROW = 17   # 1-indexed

# 列 (0-indexed)
COL_D = 3   # 出社
COL_E = 4   # 退社
COL_G = 6   # 労働時間(計算)
COL_H = 7   # 通所マーク
COL_K = 10  # サマリ値

# ブロック内オフセット (0-indexed: block_r_0 + offset)
OFF_ATTEND  = 2    # 出勤日数
OFF_ABSENT  = 3    # 欠勤日数
OFF_HOURS   = 5    # 総労働時間
OFF_BONUS   = 13   # 皆勤手当
OFF_COMMUTE = 14   # 交通費
OFF_TOTAL   = 16   # 支給総額


def block_r0(user_1idx):
    """利用者ID(1-indexed) → ブロック開始行 (0-indexed)"""
    return FIRST_BLOCK_ROW - 1 + (user_1idx - 1) * BLOCK_SIZE


def day_r0(user_1idx, day):
    """利用者ID + 日(1-indexed) → 日次入力行 (0-indexed)"""
    return block_r0(user_1idx) + 1 + day  # r+2 for day1 in 1-indexed → +1+day in 0-indexed


# 各利用者のブロック開始 (0-indexed)
# Aさん(1), Dさん(4), Iさん(9), 空スロット(11)
U1_R0  = block_r0(1)   # = 16
U4_R0  = block_r0(4)   # = 127
U9_R0  = block_r0(9)   # = 312
U11_R0 = block_r0(11)  # = 386


# ============================================================
# 利用者マスタ値 (test assertions 用)
# ============================================================
KIHON_JIKYU = 969      # 基本時給
KAIKIN_TEATE = 3000    # 皆勤手当額
U4_COMMUTE_DAILY = 800 # Dさん往復交通費/日
U4_COMMUTE_CAP   = 20000  # Dさん個別月額上限
U9_COMMUTE_DAILY = 1500  # Iさん往復交通費/日


# ============================================================
# LO 接続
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
    cmd = [LO_SOFFICE, "--headless", "--invisible", "--nocrashreport",
           "--nodefault", "--nofirststartwizard", "--nologo", "--norestore",
           f"--accept=socket,host={LISTEN_HOST},port={LISTEN_PORT};urp;StarOffice.ComponentContext"]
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
        f"uno:socket,host={LISTEN_HOST},port={LISTEN_PORT};urp;StarOffice.ComponentContext")
    return ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)


def file_url(path):
    import uno
    return uno.systemPathToFileUrl(os.path.abspath(path))


def time_serial(h, m):
    return (h * 60 + m) / (24 * 60)


# ============================================================
# テストハーネス
# ============================================================
class ScenarioHarness:
    def __init__(self, doc):
        self.doc   = doc
        self.month_ws  = doc.Sheets.getByName("2026-04")
        self.master_ws = doc.Sheets.getByName("利用者マスタ")
        self.kintai_ws = doc.Sheets.getByName("月間勤務表")
    self_results = None  # set in __init__ below

    def __init__(self, doc):
        self.doc       = doc
        self.month_ws  = doc.Sheets.getByName("2026-04")
        self.master_ws = doc.Sheets.getByName("利用者マスタ")
        self.kintai_ws = doc.Sheets.getByName("月間勤務表")
        self.sr_ws     = doc.Sheets.getByName("社労士サマリ")
        self.results   = []

    def recalc(self):
        self.doc.calculateAll()

    def set_time(self, ws, col, row, h, m):
        ws.getCellByPosition(col, row).setValue(time_serial(h, m))

    def set_str(self, ws, col, row, text):
        ws.getCellByPosition(col, row).setString(text)

    def clear(self, ws, col, row):
        ws.getCellByPosition(col, row).setFormula("")

    def get_val(self, ws, col, row):
        return ws.getCellByPosition(col, row).getValue()

    def get_str(self, ws, col, row):
        return ws.getCellByPosition(col, row).getString()

    def ok(self, passed, name, expected, actual, note=""):
        mark = "✅" if passed else "❌"
        print(f"  {mark} {name}")
        print(f"     期待: {expected}  実測: {actual}" + (f"  ({note})" if note else ""))
        self.results.append((passed, name, str(expected), str(actual), note))
        return passed

    # ── 月次シート ──
    def set_work(self, user_id, day, h_in, m_in, h_out, m_out):
        dr = day_r0(user_id, day)
        self.set_time(self.month_ws, COL_D, dr, h_in, m_in)
        self.set_time(self.month_ws, COL_E, dr, h_out, m_out)

    def set_absence(self, user_id, day):
        self.set_str(self.month_ws, COL_D, day_r0(user_id, day), "欠")

    def set_commute_mark(self, user_id, day):
        self.set_str(self.month_ws, COL_H, day_r0(user_id, day), "○")

    def clear_work(self, user_id, day):
        dr = day_r0(user_id, day)
        self.clear(self.month_ws, COL_D, dr)
        self.clear(self.month_ws, COL_E, dr)
        self.clear(self.month_ws, COL_H, dr)

    def k_val(self, user_id, offset):
        """月次シート K{r+offset} の値"""
        return self.get_val(self.month_ws, COL_K, block_r0(user_id) + offset)


# ============================================================
# 各シナリオ
# ============================================================
def s1_kaikin_ari(H):
    """S1: 出勤のみ1日 → 皆勤手当=3,000円"""
    H.set_work(1, 1, 10, 0, 16, 0)
    H.recalc()
    bonus = H.k_val(1, OFF_BONUS)
    passed = abs(bonus - KAIKIN_TEATE) < 0.5
    H.ok(passed, "S1: 欠勤0の月 → 皆勤手当3,000円",
         f"¥{KAIKIN_TEATE:,}", f"¥{bonus:,.0f}",
         "出勤1日・欠勤0 → 皆勤手当支給")
    H.clear_work(1, 1)
    H.recalc()


def s2_kaikin_nashi(H):
    """S2: 欠勤1日あり → 皆勤手当=0円"""
    H.set_work(1, 1, 10, 0, 16, 0)   # 出勤
    H.set_absence(1, 2)               # 欠勤
    H.recalc()
    bonus = H.k_val(1, OFF_BONUS)
    passed = abs(bonus - 0) < 0.5
    H.ok(passed, "S2: 欠勤1日あり → 皆勤手当0円",
         "¥0", f"¥{bonus:,.0f}",
         "出勤1 + 欠勤1 → AND条件不成立")
    H.clear_work(1, 1); H.clear_work(1, 2)
    H.recalc()


def s3_commute_cap(H):
    """S3: 交通費個別上限 (Dさん: 800/日, 上限20,000) — 26日入力 → 20,000円"""
    # 26日 × 800 = 20,800 > 上限20,000 → cap at 20,000
    for day in range(1, 27):
        H.set_work(4, day, 10, 0, 16, 0)
    H.recalc()
    commute = H.k_val(4, OFF_COMMUTE)
    passed = abs(commute - U4_COMMUTE_CAP) < 0.5
    H.ok(passed, "S3: 交通費個別上限 → ¥20,000で頭打ち",
         f"¥{U4_COMMUTE_CAP:,}", f"¥{commute:,.0f}",
         f"26日×¥{U4_COMMUTE_DAILY}=¥{26*U4_COMMUTE_DAILY:,} → 上限¥{U4_COMMUTE_CAP:,}")
    for day in range(1, 27):
        H.clear_work(4, day)
    H.recalc()


def s4_remote_commute(H):
    """S4: 在宅利用者 Iさん (1,500/日, 上限15,000) — H列○3日 → 交通費4,500円"""
    # 在宅利用者はH列「○」の日数で交通費計算。出退勤は未入力
    for day in [1, 5, 10]:
        H.set_commute_mark(9, day)
    H.recalc()
    commute = H.k_val(9, OFF_COMMUTE)
    expected = 3 * U9_COMMUTE_DAILY   # 4500
    passed = abs(commute - expected) < 0.5
    H.ok(passed, "S4: 在宅利用者 通所マーク3日 → 交通費¥4,500",
         f"¥{expected:,}", f"¥{commute:,.0f}",
         f"COUNTIF(H列,\"○\")=3 × ¥{U9_COMMUTE_DAILY:,}")
    for day in [1, 5, 10]:
        H.clear_work(9, day)
    H.recalc()


def s5_add_user(H):
    """S5: 月途中で利用者追加 → 月間勤務表・社労士サマリに即反映"""
    # 利用者11 (ID=11) は現在空スロット。利用者マスタ行15 (0-indexed: 14)
    MASTER_ROW_0 = 14   # 利用者マスタ row 15 (1-idx) = 14 (0-idx)
    KINTAI_ROW_0 = 14   # 月間勤務表 row 15 (user 11 = 5+10) = 14 (0-idx)
    SR_ROW_0     = 14   # 社労士サマリ row 15 = 14 (0-idx)
    TEST_NAME    = "テスト太郎"

    # 追加前: 月間勤務表・社労士サマリ は空欄であること
    before_kintai = H.get_str(H.kintai_ws, 1, KINTAI_ROW_0)
    before_sr     = H.get_str(H.sr_ws,     1, SR_ROW_0)  # noqa: F841 (used in note)

    # 利用者マスタに氏名を書き込む
    H.set_str(H.master_ws, 1, MASTER_ROW_0, TEST_NAME)
    H.recalc()

    after_kintai = H.get_str(H.kintai_ws, 1, KINTAI_ROW_0)
    after_sr     = H.get_str(H.sr_ws,     1, SR_ROW_0)

    p1 = (before_kintai == "")
    p2 = (after_kintai == TEST_NAME)
    p3 = (after_sr == TEST_NAME)
    passed = p1 and p2 and p3
    H.ok(passed, "S5: 利用者追加 → 月間勤務表に即反映",
         TEST_NAME, after_kintai,
         f"追加前=\"{before_kintai}\" 追加後=\"{after_kintai}\"")
    H.ok(p3, "S5b: 利用者追加 → 社労士サマリに即反映",
         TEST_NAME, after_sr)

    # 後始末
    H.clear(H.master_ws, 1, MASTER_ROW_0)
    H.recalc()


def s6_all_users_attend(H):
    """S6: 利用者10名(Aさん-Jさん)全員 Day1 に出勤入力 → 月間勤務表◎カウント=10"""
    # 月間勤務表の Day1 列 = column C = col index 2 (0-indexed)
    # 出勤者数集計行 = row 31 (1-indexed) = 30 (0-indexed)
    KINTAI_SUMM_ROW_0 = 30   # 出勤者数行 (0-idx)
    DAY1_COL_0        = 2    # C列 = Day1 (0-idx)

    for uid in range(1, 11):   # ID 1〜10 (Aさん〜Jさん)
        H.set_work(uid, 1, 10, 0, 16, 0)
    H.recalc()

    count = H.get_val(H.kintai_ws, DAY1_COL_0, KINTAI_SUMM_ROW_0)
    passed = abs(count - 10) < 0.5
    H.ok(passed, "S6: 全10名 Day1 出勤入力 → 月間勤務表 ◎カウント=10",
         10, int(count),
         "COUNTIF(C5:C24,\"◎\") で利用者10名分を集計")

    # 各利用者の月次サマリも抽出確認 (利用者1 出勤日数=1)
    attend1 = H.k_val(1, OFF_ATTEND)
    H.ok(abs(attend1 - 1.0) < 0.5, "S6b: 利用者1 出勤日数=1",
         1, int(attend1), "K19 = COUNTIF(G19:G48,\">\"&0)")

    for uid in range(1, 11):
        H.clear_work(uid, 1)
    H.recalc()


# ============================================================
# メイン
# ============================================================
def main():
    print("=" * 60)
    print("Phase 5 シナリオテスト (§9.2)")
    print("=" * 60)

    if not os.path.exists(SRC_FILE):
        print(f"❌ ソースファイルが見つかりません: {SRC_FILE}"); sys.exit(1)

    shutil.copy(SRC_FILE, TEST_FILE)
    print(f"📋 テストコピー: {os.path.basename(TEST_FILE)}")

    start_libreoffice()  # LO プロセス (メイン終了時に自動解放)
    try:
        desktop = connect_uno()
        print("  UNO 接続成功")

        from com.sun.star.beans import PropertyValue
        p = PropertyValue(); p.Name = "Hidden"; p.Value = True
        doc = desktop.loadComponentFromURL(
            file_url(TEST_FILE), "_blank", 0, (p,))

        try:
            H = ScenarioHarness(doc)

            print("\n【シナリオテスト §9.2】")
            print("=" * 60)
            s1_kaikin_ari(H)
            s2_kaikin_nashi(H)
            s3_commute_cap(H)
            s4_remote_commute(H)
            s5_add_user(H)
            s6_all_users_attend(H)

            total  = len(H.results)
            passed = sum(1 for r in H.results if r[0])
            print("\n" + "=" * 60)
            print(f"シナリオテスト結果: {passed}/{total} 合格")
            print("=" * 60)

            _write_scenario_report(H.results)

        finally:
            try:
                doc.close(False)
            except Exception:
                pass  # UNO 接続切断時の DisposedException を無視

    finally:
        if os.path.exists(TEST_FILE):
            try:
                os.remove(TEST_FILE)
                print(f"🗑️  テストコピー削除: {os.path.basename(TEST_FILE)}")
            except Exception as e:
                print(f"⚠️  削除失敗: {e}")


def _write_scenario_report(results):
    import datetime
    report_path = os.path.join(PROJECT_DIR, "docs", "07_シナリオテスト結果.md")
    total  = len(results)
    passed = sum(1 for r in results if r[0])
    today  = datetime.date.today().strftime("%Y-%m-%d")

    lines = [
        "# Phase 5 シナリオテスト結果 (§9.2)\n",
        f"**実施日**: {today}\n",
        "**対象ブック**: A型出勤簿_2026年度_v7.0.xlsx\n",
        "**テスト環境**: LibreOffice headless (UNO API)\n",
        "",
        "---\n",
        f"## 結果サマリ: {passed}/{total} 合格\n",
        "",
        "| # | シナリオ | 期待値 | 実測値 | 結果 | 備考 |",
        "|---|---------|--------|--------|------|------|",
    ]
    for i, (ok, name, exp, act, note) in enumerate(results, 1):
        mark = "✅ 合格" if ok else "❌ 不合格"
        lines.append(f"| {i} | {name} | {exp} | {act} | {mark} | {note} |")

    lines += [
        "",
        "---\n",
        "## §9.3 回帰テストについて\n",
        "原本 `R8-A型出勤簿(改良版)→原紙＆見本.xls` にはサンプル1日分のデータのみ存在し、",
        "「過去3か月分データとの突合」を自動化する十分なデータがありません。\n",
        "",
        "### 手動回帰チェックリスト\n",
        "実際の過去データを入手できた場合、以下の項目を確認してください。\n",
        "",
        "| # | 確認項目 | 方法 |",
        "|---|---------|------|",
        "| 1 | 出退勤と労働時間の一致 | 旧ブック各人の総就業時間 vs 新ブック K{r+5} 総労働時間 |",
        "| 2 | 基本給の一致 | 旧ブック基本給 vs 新ブック K{r+10} (時給969×労働時間h) |",
        "| 3 | 有給支給額の一致 | 旧ブック有給支給額 vs 新ブック K{r+11} |",
        "| 4 | 皆勤手当の一致 | 旧ブック皆勤手当 vs 新ブック K{r+13} |",
        "| 5 | 交通費の一致 | 旧ブック交通費 vs 新ブック K{r+14} |",
        "| 6 | 支給総額の一致 | 旧ブック支給総額 vs 新ブック K{r+16} |",
        "| 7 | 丸め差異の確認 | 新ブックは30分単位丸め、旧ブックとの差異は仕様による差異として記録 |",
        "",
        "> ℹ️ 旧ブックは休憩控除・時刻丸めのロジックが異なるため、",
        "> 差異があれば「仕様変更による意図的差異」か「バグ」かを区別して記録してください。",
        "",
        "### 利用可能サンプルデータ (A型見本シート 2023-04-01)",
        "",
        "| 項目 | 原本値 | 新ブック期待値 | 差異原因 |",
        "|------|--------|---------------|---------|",
        "| 出社 | 09:50 | **丸め後 10:00** (CEILING 30分) | 丸め |",
        "| 退社 | 16:01 | **丸め後 16:00** (FLOOR 30分) | 丸め |",
        "| 労働時間 | 5:11 (原本計算) | **5:00** (キャップ 10:00-16:00 ‒ 休憩1h) | 丸め＋キャップ |",
        "",
        "> 上記の差異はすべて設計通りです。",
    ]

    os.makedirs(os.path.dirname(report_path), exist_ok=True)
    with open(report_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print(f"📄 レポート出力: {report_path}")


if __name__ == "__main__":
    main()
