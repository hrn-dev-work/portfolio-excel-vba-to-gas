"""手順書（docs/ja/procedure.md）に沿って、期待される結果を作る。
GAS版とは別に、Pythonで手順書どおりに書いた実装。Excelでマクロを動かした結果ではない。
実行：python3 tools/make_expected.py 2026 12
出力：expected/detail.csv, expected/by-staff.csv, expected/mail.txt
"""
import csv, sys
from decimal import Decimal, ROUND_HALF_EVEN
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
STAFF = ['佐藤', '鈴木', '高橋']  # マクロの STAFF_SHEETS と同じ順番
year, month = int(sys.argv[1]), int(sys.argv[2])


def num(v):
    # 手順書 3：空のセルは 0 として扱う
    return Decimal(v) if v != '' else Decimal(0)


def fmt(d):
    # VBAで数値を文字列にしたときと同じく、余分な 0 を付けない
    d = d.normalize()
    return format(d, 'f')


detail = []
for no, name in enumerate(STAFF, start=1):
    with open(ROOT / 'data' / 'input' / f'{name}.csv', encoding='utf-8') as f:
        rows = list(csv.reader(f))[1:]
    for r in rows:
        if r[0] == '':
            break  # 手順書 2：日付が空の行で、そのシートを読むのをやめる
        y, m, _ = map(int, r[0].split('/'))
        if (y, m) == (year, month):
            detail.append({'date': r[0], 'no': no, 'name': name, 'client': r[1], 'work': r[2],
                           'hours': num(r[3]), 'count': num(r[4])})

# 手順書 4：日付の古い順、同じ日付なら担当者の順番
detail.sort(key=lambda d: (d['date'], d['no']))

summary = []
for no, name in enumerate(STAFF, start=1):
    mine = [d for d in detail if d['name'] == name]
    days = len(mine)
    hours = sum((d['hours'] for d in mine), Decimal(0))
    count = sum((d['count'] for d in mine), Decimal(0))
    # 手順書 5：VBAの Round は「偶数への丸め」（7.25 → 7.2）
    avg = (hours / days).quantize(Decimal('0.1'), rounding=ROUND_HALF_EVEN) if days else Decimal(0)
    summary.append({'name': name, 'days': days, 'hours': hours, 'count': count, 'avg': avg})
# 手順書 6：合計時間の多い順
summary.sort(key=lambda s: -s['hours'])

out = ROOT / 'expected'
out.mkdir(exist_ok=True)
with open(out / 'detail.csv', 'w', newline='', encoding='utf-8') as f:
    w = csv.writer(f, lineterminator='\n')
    w.writerow(['日付', '担当No', '担当者', '取引先', '作業内容', '時間', '件数'])
    for d in detail:
        w.writerow([d['date'], d['no'], d['name'], d['client'], d['work'], fmt(d['hours']), fmt(d['count'])])
with open(out / 'by-staff.csv', 'w', newline='', encoding='utf-8') as f:
    w = csv.writer(f, lineterminator='\n')
    w.writerow(['担当者', '日数', '合計時間', '合計件数', '平均時間'])
    for s in summary:
        w.writerow([s['name'], s['days'], fmt(s['hours']), fmt(s['count']), fmt(s['avg'])])
lines = [f'{year}年{month}月の日報集計です。', '']
for s in summary:
    lines.append(f"{s['name']}：{s['days']}日、{fmt(s['hours'])}時間、{fmt(s['count'])}件（1日平均 {fmt(s['avg'])}時間）")
(out / 'mail.txt').write_text('\n'.join(lines) + '\n', encoding='utf-8')
print(len(detail), 'rows')
