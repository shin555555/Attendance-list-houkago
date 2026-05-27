# -*- coding: utf-8 -*-
"""
Phase 4: マクロ自動化 — LibreOffice Basic マクロをブックに埋め込む

手順:
  1. LibreOffice を headless + listening モードで起動
  2. UNO 経由で v5.0.xlsx を開く
  3. AttendanceMacros.bas をドキュメント内 Basic ライブラリに追加
  4. .xlsm (マクロ有効ブック) として保存

実行方法:
  LibreOffice の Python で実行する必要がある:
  > "C:\\Program Files\\LibreOffice\\program\\python.exe" build_phase4.py

  または通常の Python で実行（LibreOffice を自動起動）:
  > python build_phase4.py
"""
import sys
import os
import io
import time
import subprocess
import socket

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')

# ============================================================
# 設定
# ============================================================
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_DIR = os.path.dirname(SCRIPT_DIR)

INPUT_FILE = os.path.join(PROJECT_DIR, "A型出勤簿_2026年度_v7.0.xlsx")
OUTPUT_FILE = os.path.join(PROJECT_DIR, "A型出勤簿_2026年度_v7.0.ods")
MACRO_FILE = os.path.join(SCRIPT_DIR, "macros", "AttendanceMacros.bas")
CALENDAR_MACRO_FILE = os.path.join(SCRIPT_DIR, "macros", "CalendarMacros.bas")  # Phase 5.9 / F18

LO_PROGRAM = r"C:\Program Files\LibreOffice\program"
LO_PYTHON = os.path.join(LO_PROGRAM, "python.exe")
LO_SOFFICE = os.path.join(LO_PROGRAM, "soffice.exe")

LISTEN_HOST = "localhost"
LISTEN_PORT = 2002


def is_port_open(host, port):
    """ポートが開いているか確認"""
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        s.settimeout(1)
        s.connect((host, port))
        s.close()
        return True
    except (socket.error, socket.timeout):
        return False


def start_libreoffice():
    """LibreOffice を headless + listening モードで起動"""
    if is_port_open(LISTEN_HOST, LISTEN_PORT):
        print("  LibreOffice は既に起動中（ポート 2002）")
        return None

    print("  LibreOffice を headless モードで起動中...")
    cmd = [
        LO_SOFFICE,
        "--headless",
        "--invisible",
        "--nocrashreport",
        "--nodefault",
        "--nofirststartwizard",
        "--nologo",
        "--norestore",
        f"--accept=socket,host={LISTEN_HOST},port={LISTEN_PORT};urp;StarOffice.ComponentContext",
    ]
    proc = subprocess.Popen(cmd)

    # 接続待ち
    for i in range(30):
        time.sleep(1)
        if is_port_open(LISTEN_HOST, LISTEN_PORT):
            print("  LibreOffice 起動完了")
            return proc
        if i % 5 == 4:
            print(f"  待機中... ({i+1}秒)")

    raise RuntimeError("LibreOffice の起動がタイムアウトしました")


def connect_uno():
    """UNO 経由で LibreOffice に接続"""
    try:
        import uno
        from com.sun.star.beans import PropertyValue
    except ImportError:
        raise ImportError(
            "UNO モジュールが見つかりません。\n"
            "LibreOffice の Python で実行してください:\n"
            f'  "{LO_PYTHON}" {__file__}'
        )

    localContext = uno.getComponentContext()
    resolver = localContext.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", localContext
    )

    ctx = resolver.resolve(
        f"uno:socket,host={LISTEN_HOST},port={LISTEN_PORT};"
        "urp;StarOffice.ComponentContext"
    )
    smgr = ctx.ServiceManager
    desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
    return desktop


def file_to_url(filepath):
    """ファイルパスを file:/// URL に変換"""
    import uno
    return uno.systemPathToFileUrl(os.path.abspath(filepath))


def add_macro_buttons(doc):
    """
    README シートにマクロ実行ボタンを5個追加する。
    各ボタンをクリックすると対応するマクロが直接起動する。

    フィードバック対応 (Session 15):
      「PCに強くないユーザーがツール→マクロを使うのは難しい」
      → README シートにわかりやすいボタンを配置して1クリックで実行可能にする。
    """
    import uno

    if not doc.Sheets.hasByName("README"):
        print("  ⚠️  README シートが見つからないためボタン追加をスキップ")
        return

    readme_sheet = doc.Sheets.getByName("README")
    draw_page = readme_sheet.DrawPage

    # フォームコンテナは DrawPage.Forms 経由でアクセス
    oForms = draw_page.Forms
    form_name = "MacroButtonsForm"
    if oForms.hasByName(form_name):
        oForm = oForms.getByName(form_name)
    else:
        oForm = doc.createInstance("com.sun.star.form.component.Form")
        oForms.insertByName(form_name, oForm)

    # ボタン定義: (ラベル, マクロ名, ツールチップ)
    BTN_DEFS = [
        (
            "翌月シート作成（月次ロールオーバー）",
            "Standard.AttendanceMacros.CreateMonthlySheet",
            "翌月の出勤簿シートを自動作成します。月末後に実行してください。",
        ),
        (
            "シート保護（入力セル以外をロック）",
            "Standard.AttendanceMacros.ProtectAllSheets",
            "計算セルを保護し誤入力を防ぎます。入力セル（出社・退社・通所・有給）は引き続き編集できます。",
        ),
        (
            "シート保護解除",
            "Standard.AttendanceMacros.UnprotectAllSheets",
            "全月次シートの保護を解除します。",
        ),
        (
            "社労士サマリ PDF出力",
            "Standard.AttendanceMacros.ExportSharoushiPDF",
            "社労士サマリシートを PDF ファイルとして保存します。",
        ),
        (
            "全シート再計算",
            "Standard.AttendanceMacros.RecalcAll",
            "数式の計算結果がおかしい場合にクリックしてください。全シートを再計算します。",
        ),
        (
            "年度カレンダーメニュー (F18)",
            "Standard.CalendarMacros.ShowCalendarMenu",
            "年度カレンダー設定シートのUI操作メニューを開きます。年度更新時に使用してください。",
        ),
    ]

    # B列の最終使用行を動的に検出し、その2行下にヘッダーを配置
    last_used_row = 0
    for row_idx in range(300):
        cell = readme_sheet.getCellByPosition(1, row_idx)  # B列
        if cell.getString() != "":
            last_used_row = row_idx
    HEADER_ROW    = last_used_row + 2   # 0-indexed: 最終行+2行空ける
    BTN_START_ROW = HEADER_ROW + 2      # 0-indexed: ヘッダー2行分の下
    print(f"  README 最終行: {last_used_row + 1}行目 → ボタン開始: {BTN_START_ROW + 1}行目")

    # セクションヘッダー文字列を追加
    hdr_cell = readme_sheet.getCellByPosition(1, HEADER_ROW)
    hdr_cell.setString("━━━ マクロ実行ボタン ━━━")
    hdr2_cell = readme_sheet.getCellByPosition(1, HEADER_ROW + 1)
    hdr2_cell.setString("以下のボタンをクリックするとマクロが実行されます（マクロを有効にする必要があります）")

    # ボタン寸法 (1/100 mm)
    BTN_W = 9000   # 幅 90mm
    BTN_H = 1400   # 高さ 14mm

    from com.sun.star.awt import Point as AwtPoint
    from com.sun.star.awt import Size as AwtSize

    # B列 X 座標をセル位置から取得
    ref_cell = readme_sheet.getCellByPosition(1, BTN_START_ROW)
    X = ref_cell.Position.X  # B列の X 座標 (1/100 mm)

    for i, (label, macro_code, tooltip) in enumerate(BTN_DEFS):
        # ボタン開始行のセル Y 座標を取得
        row_cell = readme_sheet.getCellByPosition(1, BTN_START_ROW + i * 3)
        Y = row_cell.Position.Y

        # ボタンコントロールモデル作成
        oBtn = doc.createInstance("com.sun.star.form.component.CommandButton")
        oBtn.Label = label
        oBtn.HelpText = tooltip

        btn_name = f"btn_{i}"
        oForm.insertByName(btn_name, oBtn)

        # コントロールシェイプ作成・配置
        oShape = doc.createInstance("com.sun.star.drawing.ControlShape")
        oShape.setPosition(AwtPoint(X, Y))
        oShape.setSize(AwtSize(BTN_W, BTN_H))
        oShape.Control = oBtn
        draw_page.add(oShape)

        # マクロイベント登録（ボタンクリック → マクロ実行）
        # ScriptType="Script" + vnd.sun.star.script: URI が ODS 保存後も正しく動作する
        oEvt = uno.createUnoStruct("com.sun.star.script.ScriptEventDescriptor")
        oEvt.AddListenerParam = ""
        oEvt.EventMethod = "actionPerformed"
        oEvt.ListenerType = "XActionListener"
        oEvt.ScriptCode = (
            f"vnd.sun.star.script:{macro_code}"
            f"?language=Basic&location=document"
        )
        oEvt.ScriptType = "Script"

        btn_idx = oForm.Count - 1
        oForm.registerScriptEvent(btn_idx, oEvt)

    print(f"  README シートに {len(BTN_DEFS)} 個のマクロボタンを追加しました")


def add_calendar_buttons(doc):
    """
    「年度カレンダー設定」シートにカレンダー操作ボタンを直接配置する (Phase 5.9 / F18)。
    操作タイミングに応じて2つのグループに分けて配置:
      - 行6  (シート上部):    ①祝日リスト再生成 / ②カレンダー再生成   (前準備)
      - 行35 (グリッド直上):  ③カレンダー確定 / ④カレンダーリセット / ⑤営業/休業切替   (グリッド操作)
    """
    import uno

    SHEET_NAME = "年度カレンダー設定"
    if not doc.Sheets.hasByName(SHEET_NAME):
        print(f"  ⚠️  「{SHEET_NAME}」シートが見つからないためカレンダーボタン追加をスキップ")
        return

    sheet = doc.Sheets.getByName(SHEET_NAME)
    draw_page = sheet.DrawPage

    forms = draw_page.Forms
    form_name = "CalendarButtonsForm"
    if forms.hasByName(form_name):
        form = forms.getByName(form_name)
    else:
        form = doc.createInstance("com.sun.star.form.component.Form")
        forms.insertByName(form_name, form)

    from com.sun.star.awt import Point as AwtPoint
    from com.sun.star.awt import Size as AwtSize

    # 配置パラメータ (1/100 mm)
    BTN_W = 4500   # 幅 45mm
    BTN_H = 1100   # 高さ 11mm
    GAP   = 200    # ボタン間の隙間 2mm

    def place_button_group(button_defs, anchor_row_0idx, name_prefix, y_top_offset=200):
        """指定行のセルを基点にボタンを左詰めで配置。
        - 横方向: 列A左端から左詰め（X = cell_pos.X）
        - 縦方向: 行上端から y_top_offset (1/100mm) 下
        """
        ref_cell = sheet.getCellByPosition(0, anchor_row_0idx)
        cell_pos = ref_cell.Position

        # 横: 列A左端から左詰め
        base_X = cell_pos.X

        # 縦: 行上端から y_top_offset だけ下
        base_Y = cell_pos.Y + y_top_offset

        for i, (label, macro_code, tooltip) in enumerate(button_defs):
            btn = doc.createInstance("com.sun.star.form.component.CommandButton")
            btn.Label = label
            btn.HelpText = tooltip

            btn_name = f"{name_prefix}{i}"
            if form.hasByName(btn_name):
                form.removeByName(btn_name)
            form.insertByName(btn_name, btn)

            shape = doc.createInstance("com.sun.star.drawing.ControlShape")
            shape.setPosition(AwtPoint(base_X + i * (BTN_W + GAP), base_Y))
            shape.setSize(AwtSize(BTN_W, BTN_H))
            shape.Control = btn
            draw_page.add(shape)
            # 注: shape.Anchor を設定すると LibreOffice が座標を相対値に再計算してしまうため
            # 絶対座標のまま保存する

            evt = uno.createUnoStruct("com.sun.star.script.ScriptEventDescriptor")
            evt.AddListenerParam = ""
            evt.EventMethod = "actionPerformed"
            evt.ListenerType = "XActionListener"
            evt.ScriptCode = (
                f"vnd.sun.star.script:{macro_code}"
                f"?language=Basic&location=document"
            )
            evt.ScriptType = "Script"

            btn_idx = form.Count - 1
            form.registerScriptEvent(btn_idx, evt)

    # ── 上部ボタン (行6, 0-indexed=5): ① ② 前準備 ──
    TOP_BTNS = [
        (
            "① 祝日リスト再生成",
            "Standard.CalendarMacros.RegenHolidayList",
            "B4 の年度の国民の祝日 (振替休日・国民の休日含む) を Section 2 に書き出します",
        ),
        (
            "② カレンダー再生成",
            "Standard.CalendarMacros.BuildCalendarGrid",
            "Section 2 の設定を反映して年間カレンダーグリッドを再描画します (日曜・休業祝日 = 赤)",
        ),
    ]

    # ── グリッド直上ボタン (行35, 0-indexed=34): ③ ④ ⑤ グリッド操作 ──
    GRID_BTNS = [
        (
            "③ カレンダー確定",
            "Standard.CalendarMacros.BuildCalendarMaster",
            "グリッドの設定から年度カレンダーマスタ (365日分) を生成します",
        ),
        (
            "④ カレンダーリセット",
            "Standard.CalendarMacros.ResetCalendar",
            "Section 2 の休業設定を消去し、グリッドを初期状態に戻します",
        ),
        (
            "⑤ 営業/休業切替（範囲可）",
            "Standard.CalendarMacros.ToggleSelected",
            "選択した日付セルを 営業 (白) ↔ 休業 (赤) で切替えます。"
            "ドラッグで範囲選択 / Ctrl+クリックで複数選択した上で押すと一括切替します。",
        ),
    ]

    place_button_group(TOP_BTNS,  anchor_row_0idx=5,  name_prefix="cal_top_")
    place_button_group(GRID_BTNS, anchor_row_0idx=34, name_prefix="cal_grid_", y_top_offset=-800)

    total = len(TOP_BTNS) + len(GRID_BTNS)
    print(f"  「{SHEET_NAME}」シートに {total} 個のカレンダーボタンを追加しました "
          f"(上部 {len(TOP_BTNS)} 個 + グリッド直上 {len(GRID_BTNS)} 個)")


def main():
    print("=" * 60)
    print("Phase 4: マクロ埋め込みビルド")
    print("=" * 60)

    # 入力ファイル確認
    if not os.path.exists(INPUT_FILE):
        print(f"❌ 入力ファイルが見つかりません: {INPUT_FILE}")
        sys.exit(1)

    if not os.path.exists(MACRO_FILE):
        print(f"❌ マクロファイルが見つかりません: {MACRO_FILE}")
        sys.exit(1)

    if not os.path.exists(CALENDAR_MACRO_FILE):
        print(f"❌ カレンダーマクロファイルが見つかりません: {CALENDAR_MACRO_FILE}")
        sys.exit(1)

    # マクロコード読み込み
    print(f"\n📄 マクロ読み込み: {os.path.basename(MACRO_FILE)}")
    with open(MACRO_FILE, "r", encoding="utf-8") as f:
        macro_code = f.read()
    print(f"  {len(macro_code)} 文字, {macro_code.count(chr(10))+1} 行")

    print(f"📄 カレンダーマクロ読み込み: {os.path.basename(CALENDAR_MACRO_FILE)}")
    with open(CALENDAR_MACRO_FILE, "r", encoding="utf-8") as f:
        calendar_macro_code = f.read()
    print(f"  {len(calendar_macro_code)} 文字, {calendar_macro_code.count(chr(10))+1} 行")

    # LibreOffice 起動
    print(f"\n🚀 LibreOffice 接続")
    lo_proc = start_libreoffice()

    try:
        desktop = connect_uno()
        print("  UNO 接続成功")

        # ファイルを開く
        print(f"\n📂 ファイルを開く: {os.path.basename(INPUT_FILE)}")
        from com.sun.star.beans import PropertyValue

        load_props = []
        p = PropertyValue()
        p.Name = "Hidden"
        p.Value = True
        load_props.append(p)

        input_url = file_to_url(INPUT_FILE)
        doc = desktop.loadComponentFromURL(input_url, "_blank", 0, tuple(load_props))

        if doc is None:
            raise RuntimeError("ドキュメントを開けませんでした")
        print(f"  シート数: {doc.Sheets.Count}")

        # Basic ライブラリにマクロを追加
        print("\n🔧 マクロ埋め込み中...")
        basic_libs = doc.BasicLibraries
        lib_name = "Standard"

        if not basic_libs.hasByName(lib_name):
            basic_libs.createLibrary(lib_name)
            print(f"  ライブラリ '{lib_name}' を作成")

        # ライブラリをロード（未ロードの場合）
        if not basic_libs.isLibraryLoaded(lib_name):
            basic_libs.loadLibrary(lib_name)

        lib = basic_libs.getByName(lib_name)
        module_name = "AttendanceMacros"

        # 既存モジュールがあれば置き換え
        if lib.hasByName(module_name):
            lib.replaceByName(module_name, macro_code)
            print(f"  モジュール '{module_name}' を更新")
        else:
            lib.insertByName(module_name, macro_code)
            print(f"  モジュール '{module_name}' を追加")

        # CalendarMacros モジュールを追加 (Phase 5.9 / F18)
        calendar_module_name = "CalendarMacros"
        if lib.hasByName(calendar_module_name):
            lib.replaceByName(calendar_module_name, calendar_macro_code)
            print(f"  モジュール '{calendar_module_name}' を更新")
        else:
            lib.insertByName(calendar_module_name, calendar_macro_code)
            print(f"  モジュール '{calendar_module_name}' を追加")

        # README シートにマクロ実行ボタンを追加
        print("\n🔘 マクロボタン追加中...")
        add_macro_buttons(doc)

        # 年度カレンダー設定 シートにカレンダーボタンを追加 (Phase 5.9 / F18)
        print("\n📅 カレンダーボタン追加中...")
        add_calendar_buttons(doc)

        # .ods として保存
        print(f"\n💾 保存: {os.path.basename(OUTPUT_FILE)}")
        output_url = file_to_url(OUTPUT_FILE)

        save_props = []
        p = PropertyValue()
        p.Name = "FilterName"
        p.Value = "calc8"  # .ods フィルタ（LibreOffice Basic ネイティブ対応）
        save_props.append(p)

        p = PropertyValue()
        p.Name = "Overwrite"
        p.Value = True
        save_props.append(p)

        doc.storeToURL(output_url, tuple(save_props))
        print("  保存完了")

        # ドキュメントを閉じる
        doc.close(True)
        print("  ドキュメントを閉じました")

        # 出力ファイルのサイズ確認
        if os.path.exists(OUTPUT_FILE):
            size_kb = os.path.getsize(OUTPUT_FILE) / 1024
            print(f"\n✅ ビルド成功: {os.path.basename(OUTPUT_FILE)} ({size_kb:.0f} KB)")
        else:
            print("\n❌ 出力ファイルが生成されませんでした")
            sys.exit(1)

    finally:
        # LibreOffice を終了（自分で起動した場合のみ）
        if lo_proc is not None:
            print("\n🔄 LibreOffice を終了中...")
            try:
                desktop.terminate()
            except Exception:
                lo_proc.terminate()
            lo_proc.wait(timeout=10)
            print("  終了完了")

    print("\n" + "=" * 60)
    print("Phase 4 完了")
    print("=" * 60)
    print(f"\n📋 含まれるマクロ:")
    print("  [AttendanceMacros]")
    print("  1. CreateMonthlySheet  - 月次ロールオーバー")
    print("  2. ExportSharoushiPDF  - 社労士サマリ PDF 出力")
    print("  3. ProtectAllSheets    - シート保護")
    print("  4. UnprotectAllSheets  - シート保護解除")
    print("  5. RecalcAll           - 全シート再計算")
    print("  6. ShowMacroMenu       - マクロメニュー")
    print("  [CalendarMacros] (Phase 5.9 / F18)")
    print("  7. RegenHolidayList    - 祝日リスト再生成")
    print("  8. BuildCalendarGrid   - 年間カレンダーグリッド再生成")
    print("  9. BuildCalendarMaster - 年度カレンダーマスタ生成")
    print("  10. ResetCalendar      - カレンダーリセット")
    print("  11. ToggleSelected     - 選択セルの 営業/休業 切替")
    print("  12. ShowCalendarMenu   - カレンダーメニュー")
    print(f"\n💡 LibreOffice で {os.path.basename(OUTPUT_FILE)} を開き、")
    print("   ツール → マクロ で AttendanceMacros.ShowMacroMenu を実行。")
    print("   Alt+F11 → Standard → AttendanceMacros / CalendarMacros でソース確認も可能。")


if __name__ == "__main__":
    main()
