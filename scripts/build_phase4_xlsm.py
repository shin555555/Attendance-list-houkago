# -*- coding: utf-8 -*-
"""
build_phase4_xlsm.py — Excel マクロ有効ブック (.xlsm) の生成

アプローチ: ZIP 直接操作（2ソースマージ）
  - A型出勤簿_v7.0.xlsx    : データソース (全シートの内容・スタイル)
  - templates/template_v7.0.xlsm : VBA・ボタンのソース

実行方法:
  python scripts/build_phase4_xlsm.py

生成物:
  A型出勤簿_2026年度_v7.0.xlsm
"""
import sys
import io
import zipfile
import re
import os

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

# ============================================================
# 設定
# ============================================================
SCRIPT_DIR    = os.path.dirname(os.path.abspath(__file__))
PROJECT_DIR   = os.path.dirname(SCRIPT_DIR)

SOURCE_XLSX   = os.path.join(PROJECT_DIR, "A型出勤簿_2026年度_v7.0.xlsx")
TEMPLATE_XLSM = os.path.join(PROJECT_DIR, "templates", "template_v7.0.xlsm")
OUTPUT_XLSM   = os.path.join(PROJECT_DIR, "A型出勤簿_2026年度_v7.0.xlsm")

# ============================================================
# bgColor パッチ
# openpyxl の FormulaRule が fgColor のみ書くため、
# Excel CF の solid fill 表示には bgColor が必要。
# ============================================================
BGC_PAT = re.compile(
    r'<patternFill patternType="solid">'
    r'<fgColor rgb="([0-9A-Fa-f]{8})"/>'
    r'</patternFill>'
)

def patch_bgcolor(data: bytes) -> bytes:
    text = data.decode('utf-8')
    def repl(m):
        rgb = m.group(1)
        return (
            f'<patternFill patternType="solid">'
            f'<fgColor rgb="{rgb}"/>'
            f'<bgColor rgb="{rgb}"/>'
            f'</patternFill>'
        )
    return BGC_PAT.sub(repl, text).encode('utf-8')


# ============================================================
# シート XML へのボタン参照注入
# xlsx の sheet.xml にはボタン参照がない。テンプレートの
# <drawing r:id="rId1"/> と <legacyDrawing r:id="rId2"/> を
# </worksheet> 直前に挿入する。
# ============================================================
R_NS = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
BUTTON_FRAGMENT = '<drawing r:id="rId1"/><legacyDrawing r:id="rId2"/>'

def inject_drawing_ref(data: bytes) -> bytes:
    text = data.decode('utf-8')
    if '<drawing' in text:
        return data  # 既に参照あり、スキップ
    # r: プレフィックスが未宣言なら <worksheet> 開始タグに名前空間を追加
    if 'xmlns:r=' not in text:
        text = text.replace('<worksheet ', f'<worksheet {R_NS} ', 1)
        # スペースなしの場合も対応
        if 'xmlns:r=' not in text:
            text = text.replace('<worksheet>', f'<worksheet {R_NS}>', 1)
    text = text.replace('</worksheet>', BUTTON_FRAGMENT + '</worksheet>')
    return text.encode('utf-8')


# ============================================================
# メイン
# ============================================================
print(f"📂 データソース : {os.path.basename(SOURCE_XLSX)}")
print(f"📂 VBAテンプレート: {os.path.basename(TEMPLATE_XLSM)}")

if not os.path.exists(SOURCE_XLSX):
    print(f"❌ エラー: {SOURCE_XLSX} が見つかりません")
    sys.exit(1)
if not os.path.exists(TEMPLATE_XLSM):
    print(f"❌ エラー: {TEMPLATE_XLSM} が見つかりません")
    sys.exit(1)

# ── テンプレートから VBA インフラファイルを全て取得 ──────────
print("\n📦 テンプレートから VBA インフラを読み込み中...")
template_files: dict[str, bytes] = {}
with zipfile.ZipFile(TEMPLATE_XLSM, 'r') as zt:
    for name in zt.namelist():
        template_files[name] = zt.read(name)

# VBA インフラ = テンプレートから注入するファイル群
VBA_INFRA: set[str] = set()
for name in template_files:
    if (name == 'xl/vbaProject.bin'
            or name.startswith('xl/drawings/')
            or name.startswith('xl/ctrlProps/')
            or name == 'xl/worksheets/_rels/sheet1.xml.rels'
            or name == 'xl/worksheets/_rels/sheet5.xml.rels'):
        VBA_INFRA.add(name)

for name in sorted(VBA_INFRA):
    kb = len(template_files[name]) / 1024
    print(f"  {name}  ({kb:.1f} KB)")

# ── マージして xlsm を生成 ────────────────────────────────────
print("\n🔧 xlsm を生成中...")
tmp_path = OUTPUT_XLSM + ".tmp"

with zipfile.ZipFile(SOURCE_XLSX, 'r') as zx, \
     zipfile.ZipFile(tmp_path, 'w', compression=zipfile.ZIP_DEFLATED) as zo:

    for item in zx.infolist():
        name = item.filename

        # VBA インフラはあとで注入するのでスキップ
        if name in VBA_INFRA:
            continue

        if name == '[Content_Types].xml':
            # テンプレート版を使用 (VBA/drawing/ctrlProp の定義が済み)
            zo.writestr(name, template_files[name])
            print(f"  [Content_Types].xml → テンプレート版を使用")

        elif name == 'xl/workbook.xml':
            # テンプレート版を使用
            # VBA ランタイムのバインドに必須な属性を保持:
            #   fileVersion codeName="{GUID}"  → VBAプロジェクト識別子
            #   workbookPr  codeName="ThisWorkbook" → ThisWorkbook オブジェクト紐付け
            # openpyxl 生成版にはこれらがなく error 429 の原因になる
            zo.writestr(name, template_files[name])
            print(f"  xl/workbook.xml → テンプレート版を使用 (VBA codeName 保持)")

        elif name == 'xl/_rels/workbook.xml.rels':
            # テンプレート版を使用 (VBA relationship を含む)
            zo.writestr(name, template_files[name])
            print(f"  xl/_rels/workbook.xml.rels → テンプレート版を使用")

        elif name == 'xl/styles.xml':
            # bgColor パッチを適用
            raw = zx.read(name)
            patched = patch_bgcolor(raw)
            n_before = len(BGC_PAT.findall(raw.decode('utf-8')))
            print(f"  xl/styles.xml → bgColor パッチ {n_before} 箇所適用")
            zo.writestr(name, patched)

        elif name in ('xl/worksheets/sheet1.xml', 'xl/worksheets/sheet5.xml'):
            # README / 年度カレンダー設定: ボタン参照を注入
            raw = zx.read(name)
            patched = inject_drawing_ref(raw)
            label = "README" if "sheet1" in name else "年度カレンダー設定"
            print(f"  {name} ({label}) → drawing 参照を注入")
            zo.writestr(name, patched)

        else:
            zo.writestr(item, zx.read(name))

    # VBA インフラファイルを注入
    print("\n  VBAインフラを注入中...")
    for name in sorted(VBA_INFRA):
        zo.writestr(name, template_files[name])
        kb = len(template_files[name]) / 1024
        print(f"    + {name}  ({kb:.1f} KB)")

# 既存 xlsm を置換
if os.path.exists(OUTPUT_XLSM):
    bak = OUTPUT_XLSM + ".bak"
    if os.path.exists(bak):
        os.remove(bak)
    os.rename(OUTPUT_XLSM, bak)
    print(f"\n  旧ファイルをバックアップ: {os.path.basename(bak)}")

os.rename(tmp_path, OUTPUT_XLSM)

# バックアップ削除
bak = OUTPUT_XLSM + ".bak"
if os.path.exists(bak):
    os.remove(bak)

size_mb = os.path.getsize(OUTPUT_XLSM) / 1024 / 1024
print(f"\n✅ 生成完了: {os.path.basename(OUTPUT_XLSM)}  ({size_mb:.1f} MB)")
