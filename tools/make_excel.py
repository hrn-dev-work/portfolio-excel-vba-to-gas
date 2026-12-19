"""Excelで試すための入力ブック（excel/daily-report-input.xlsx）と、
Excelに取り込める形のマクロ（excel/DailyReport_import.bas：Shift_JIS、改行CRLF）を作る。
実行：python3 tools/make_excel.py
"""
import csv, datetime
from pathlib import Path
from openpyxl import Workbook

ROOT = Path(__file__).resolve().parent.parent
STAFF = ['佐藤', '鈴木', '高橋']

wb = Workbook()
s = wb.active
s.title = '設定'
s['A1'], s['B1'] = '集計する月', datetime.datetime(2026, 12, 1)
s['B1'].number_format = 'yyyy/mm'
s['A2'], s['B2'] = 'メールの宛先', 'manager@example.com'
for name in STAFF:
    ws = wb.create_sheet(name)
    with open(ROOT / 'data' / 'input' / f'{name}.csv', encoding='utf-8') as f:
        rows = list(csv.reader(f))
    ws.append(rows[0])
    for r in rows[1:]:
        if r[0] == '':
            ws.append([None] * 5)
            continue
        d = datetime.datetime.strptime(r[0], '%Y/%m/%d')
        h = float(r[3])
        ws.append([d, r[1], r[2], int(h) if h.is_integer() else h, int(r[4]) if r[4] != '' else None])
        ws.cell(ws.max_row, 1).number_format = 'yyyy/mm/dd'
wb.create_sheet('集計')
wb.create_sheet('担当者別')
wb.save(ROOT / 'excel' / 'daily-report-input.xlsx')

src = (ROOT / 'src-vba' / 'DailyReport.bas').read_text(encoding='utf-8')
(ROOT / 'excel' / 'DailyReport_import.bas').write_bytes(src.replace('\n', '\r\n').encode('cp932'))
print('ok')
