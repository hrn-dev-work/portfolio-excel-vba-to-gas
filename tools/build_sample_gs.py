"""data/input と expected の CSV から src/SampleData.gs を作る（GASの「サンプルデータを入れる」用）。
実行：python3 tools/build_sample_gs.py
"""
import csv, json
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
STAFF = ['佐藤', '鈴木', '高橋']


def cell(v):
    try:
        f = float(v)
        return int(f) if f.is_integer() else f
    except ValueError:
        return v


def read(p):
    with open(p, encoding='utf-8') as f:
        return [[cell(c) for c in r] for r in list(csv.reader(f))[1:]]


data = {n: read(ROOT / 'data' / 'input' / f'{n}.csv') for n in STAFF}
lines = ['// 自動生成（tools/build_sample_gs.py）。手で編集しない。データはすべて架空。',
         'var SAMPLE_DATA = ' + json.dumps(data, ensure_ascii=False) + ';',
         'var EXPECTED_DETAIL = ' + json.dumps(read(ROOT / 'expected' / 'detail.csv'), ensure_ascii=False) + ';',
         'var EXPECTED_SUMMARY = ' + json.dumps(read(ROOT / 'expected' / 'by-staff.csv'), ensure_ascii=False) + ';', '']
(ROOT / 'src' / 'SampleData.gs').write_text('\n'.join(lines), encoding='utf-8')
print('ok')
