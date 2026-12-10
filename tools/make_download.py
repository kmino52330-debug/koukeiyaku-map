"""公開用ダウンロードデータ（CSV・Excel）を data.csv から作る。
使い方: python3 make_download.py <dist ディレクトリ>
"""
import csv, os, re, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

DIST = sys.argv[1] if len(sys.argv) > 1 else '.'
BASE = 'https://lap-chihyo.github.io/koukeiyaku-map/'
AS_OF = '2026年12月時点'
NAME = 'koukeiyaku-tokyo-2026-12'

rows = list(csv.DictReader(open(os.path.join(DIST, 'data.csv'), encoding='utf-8-sig')))
cols = list(rows[0].keys())
tokyo = next(r for r in rows if r['自治体'] == '東京都')
rows = [r for r in rows if r['自治体'] != '東京都']

def pub(r):
    r = dict(r)
    r['資料_労働報酬下限額'] = '\n'.join(BASE + u for u in r['資料_労働報酬下限額'].split() if re.match(r'^pdf/[\w.-]+\.pdf$', u))
    return r
rows = [pub(r) for r in rows]

os.makedirs(os.path.join(DIST, 'data'), exist_ok=True)

# CSV（Excelで文字化けしないようBOM付きUTF-8）
with open(os.path.join(DIST, 'data', NAME + '.csv'), 'w', encoding='utf-8-sig', newline='') as f:
    w = csv.DictWriter(f, fieldnames=cols)
    w.writeheader(); w.writerows(rows)

# Excel
FONT = 'Arial'
G = '1A8839'; GD = '006600'; TINT = 'EAF5EC'
thin = Side(style='thin', color='C9D6CC')
wb = Workbook()
ws = wb.active; ws.title = '一覧'
ws.append(cols)
NUM = {'人口', '下限額_工事（熟練以外）', '委託時給_R8', '委託時給_R7', '委託時給_R6', '委託時給_R5'}
for r in rows:
    vals = []
    for c in cols:
        v = r[c]
        if c in NUM and re.fullmatch(r'\d+', v or ''):
            v = int(v)
        vals.append(v if v != '' else None)
    ws.append(vals)
for c in ws[1]:
    c.font = Font(name=FONT, bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor=GD)
    c.alignment = Alignment(wrap_text=True, vertical='center')
for row in ws.iter_rows(min_row=2):
    for c in row:
        c.font = Font(name=FONT); c.alignment = Alignment(wrap_text=True, vertical='top'); c.border = Border(bottom=thin)
        if cols[c.column - 1] in NUM and isinstance(c.value, int):
            c.number_format = '#,##0'
WIDTH = {'自治体': 12, '区分': 12, '条例制定日': 16, '人口': 11, '委託時給_注記': 18, '目的条文': 60, 'リンク': 40, '資料_労働報酬下限額': 50}
for i, c in enumerate(cols, 1):
    ws.column_dimensions[get_column_letter(i)].width = WIDTH.get(c, 11 if c in NUM else 26)
ws.row_dimensions[1].height = 32
ws.freeze_panes = 'B2'
ws.auto_filter.ref = ws.dimensions

# 説明シート
ex = wb.create_sheet('説明', 0)
ex.column_dimensions['A'].width = 26; ex.column_dimensions['B'].width = 90
lines = [
    ('東京都内の公契約条例 一覧データ', None, 'title'),
    ('作成', '東京地評（東京地方労働組合評議会）', ''),
    ('時点', AS_OF, ''),
    ('もとにした資料', '各自治体の条例・規則・公表資料。最新の内容は各自治体のページ（「リンク」列）で確認できます。', ''),
    ('人口', '東京都「東京都の人口（推計）」2026年11月1日現在。東京都全体は ' + format(int(tokyo['人口']), ',') + ' 人。', ''),
    ('ウェブ版', BASE, ''),
    ('利用条件', '出典を明記すれば、自由に利用できます。', ''),
    ('出典の書き方（例）', '東京地評「東京都内の公契約条例マップ」（' + AS_OF + '）', ''),
    (None, None, ''),
    ('区分', None, 'head'),
    ('賃金条項型', '労働報酬下限額（現場で働く人の賃金の下限）を定めた条例', ''),
    ('理念型', '公契約の基本理念などを定め、賃金の下限は定めていない条例', ''),
    ('検討中', '条例制定に向けた検討組織を設置している自治体', ''),
    ('未制定', '公契約条例がない自治体', ''),
    (None, None, ''),
    ('列', None, 'head'),
    ('自治体', '区市町村名（都内62区市町村のうち、地図に載せている自治体）', ''),
    ('区分', '上の「区分」のいずれか', ''),
    ('条例制定日', '公契約条例の制定日（和暦）', ''),
    ('人口', '上記「人口」の時点の人口（人）', ''),
    ('対象_工事・製造請負', '条例の対象となる工事・製造の請負契約の範囲', ''),
    ('対象_委託等', '条例の対象となる委託等の契約の範囲', ''),
    ('対象_指定管理', '指定管理者協定の扱い', ''),
    ('下限額_工事（熟練）', '工事の熟練労働者の労働報酬下限額の決め方', ''),
    ('下限額_工事（熟練以外）', '工事の熟練労働者以外の労働報酬下限額（円／時間）', ''),
    ('委託時給_R8〜R5', '委託等の労働報酬下限額（円／時間）。R8＝令和8年、R5＝令和5年。職種・業務別に設定している自治体は「委託時給_注記」を参照', ''),
    ('委託時給_注記', '委託等の下限額についての補足', ''),
    ('下限額_指定管理', '指定管理の労働報酬下限額の扱い', ''),
    ('備考', '適用時期などの補足', ''),
    ('目的条文', '条例の目的を定めた条文（多くは第1条）の本文', ''),
    ('リンク', '自治体の公契約条例のページ', ''),
    ('資料_労働報酬下限額', '自治体が公表した労働報酬下限額の資料（PDF）。複数ある場合は改行で区切っています', ''),
    (None, None, ''),
    ('ファイル形式', 'CSV版は同じ内容をUTF-8（BOM付き）で保存しています。セル内の改行を含みます。', ''),
]
for i, (a, b, kind) in enumerate(lines, 1):
    ex.cell(i, 1, a); ex.cell(i, 2, b)
    for c in (ex.cell(i, 1), ex.cell(i, 2)):
        c.font = Font(name=FONT); c.alignment = Alignment(wrap_text=True, vertical='top')
    if kind == 'title':
        ex.cell(i, 1).font = Font(name=FONT, bold=True, size=14, color=GD); ex.row_dimensions[i].height = 26
    elif kind == 'head':
        for c in (ex.cell(i, 1), ex.cell(i, 2)):
            c.font = Font(name=FONT, bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor=G)
    elif a:
        ex.cell(i, 1).font = Font(name=FONT, bold=True)
wb.active = 1
wb.save(os.path.join(DIST, 'data', NAME + '.xlsx'))
print(len(rows), 'rows')
