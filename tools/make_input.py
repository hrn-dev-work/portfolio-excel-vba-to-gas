"""架空の日報データ（担当者3人、2026年11月24日〜12月28日の平日）を作る。
実行：python3 tools/make_input.py
出力：data/input/<担当者>.csv
"""
import csv, datetime, random
from pathlib import Path

random.seed(20261201)
STAFF = ['佐藤', '鈴木', '高橋']          # 架空の担当者
CLIENTS = ['みどり商事（架空）', 'あおば工務店（架空）', 'さくら書房（架空）', 'ひかり運輸（架空）']
WORK = ['訪問', '見積作成', '電話対応', '資料作成', '打ち合わせ']
HOURS = [6.0, 6.5, 7.0, 7.5, 8.0, 8.5]
HOLIDAYS = {datetime.date(2026, 11, 24)}  # 振替休日は休み（架空の会社の都合）

start, end = datetime.date(2026, 11, 24), datetime.date(2026, 12, 28)
days = [start + datetime.timedelta(d) for d in range((end - start).days + 1)]
days = [d for d in days if d.weekday() < 5 and d not in HOLIDAYS]

out = Path(__file__).resolve().parent.parent / 'data' / 'input'
out.mkdir(parents=True, exist_ok=True)
for name in STAFF:
    rows = []
    for d in days:
        if random.random() < 0.08:
            continue  # 休みの日
        rows.append([d.strftime('%Y/%m/%d'), random.choice(CLIENTS), random.choice(WORK),
                     random.choice(HOURS), random.randint(0, 9)])
    if name == '佐藤':
        # 12月の平均がちょうど 7.25 時間になるように最後の行を調整（四捨五入の違いを確かめるため）
        dec = [r for r in rows if r[0].startswith('2026/12')]
        target = 7.25 * len(dec)
        i = 0
        while True:
            last = target - sum(r[3] for r in dec[:-1])
            if 6.0 <= last <= 8.5:
                break
            step = 0.5 if last > 8.5 else -0.5
            r = dec[i % (len(dec) - 1)]
            if 6.0 <= r[3] + step <= 8.5:
                r[3] += step
            i += 1
        dec[-1][3] = last
    if name == '鈴木':
        # 件数が空のセル（VBAでは0として足される）
        [r for r in rows if r[0].startswith('2026/12')][3][4] = ''
    if name == '高橋':
        # 途中に空行。元のマクロは空行で読むのをやめるため、これより後は集計されない
        idx = next(i for i, r in enumerate(rows) if r[0] >= '2026/12/22')
        rows.insert(idx, ['', '', '', '', ''])
    with open(out / f'{name}.csv', 'w', newline='', encoding='utf-8') as f:
        w = csv.writer(f, lineterminator='\n')
        w.writerow(['日付', '取引先', '作業内容', '時間', '件数'])
        for r in rows:
            h = r[3]
            w.writerow([r[0], r[1], r[2], ('' if h == '' else (int(h) if float(h).is_integer() else h)), r[4]])
print('ok', len(days), 'days')
