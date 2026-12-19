// GASのコード（src/*.gs）をそのまま読み込み、シートに依存しない関数をテストする。
// 最後に、架空の入力データからGAS版の結果を作り、期待結果（expected/*.csv）と1セルずつ比べる。
// 実行：node test/run.js
// ※ vm の中で作られた配列は別の世界の Array なので、比べるときは JSON で作り直す
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const ROOT = path.join(__dirname, '..');
const ctx = { module: { exports: {} }, console, Date };
vm.runInNewContext(fs.readFileSync(path.join(ROOT, 'src', 'SampleData.gs'), 'utf8'), ctx);
vm.runInNewContext(fs.readFileSync(path.join(ROOT, 'src', 'Code.gs'), 'utf8'), ctx);
const f = ctx.module.exports;
const plain = (x) => JSON.parse(JSON.stringify(x));

let passed = 0;
function test(name, fn) {
  try {
    fn();
    passed++;
    console.log('  ok  ' + name);
  } catch (e) {
    console.error('  NG  ' + name + '\n' + e.stack);
    process.exitCode = 1;
  }
}

function readCsv(file) {
  // このリポジトリのCSVは「,」と「"」を値に含まないので、単純に分割する
  return fs
    .readFileSync(file, 'utf8')
    .trim()
    .split('\n')
    .map((l) => l.split(','));
}

test('ちょうど .5 のとき、VBAと同じく偶数へ丸める（7.25 → 7.2、7.75 → 7.8）', () => {
  assert.strictEqual(f.vbaRound(7.25, 1), 7.2);
  assert.strictEqual(f.vbaRound(7.75, 1), 7.8);
  assert.strictEqual(f.vbaRound(7.26, 1), 7.3);
  assert.strictEqual(f.vbaRound(2.5, 0), 2);
  assert.strictEqual(f.vbaRound(3.5, 0), 4);
  assert.strictEqual(Math.round(72.5) / 10, 7.3, 'Math.round のままだと結果が変わることの確認');
});

test('セルが空のとき、0 として数える（文字列の連結にならない）', () => {
  assert.strictEqual(f.toNumber(''), 0);
  assert.strictEqual(f.toNumber(null), 0);
  assert.strictEqual(f.toNumber('3') + 1, 4);
  assert.throws(() => f.toNumber('三'), /数値/);
});

test('日付が Date でも文字列でも、同じ日付になる', () => {
  assert.strictEqual(f.formatDate(f.toDate('2026/12/01')), '2026/12/01');
  assert.strictEqual(f.formatDate(f.toDate(new Date(2026, 11, 1))), '2026/12/01');
  assert.throws(() => f.toDate('12月1日'), /日付/);
});

test('別の月が混ざっているとき、対象月だけが日付・担当Noの順に並ぶ', () => {
  const sheets = [
    {
      name: 'A',
      rows: [
        ['2026/12/02', 'x', 'y', 7, 1],
        ['2026/11/30', 'x', 'y', 8, 1],
      ],
    },
    {
      name: 'B',
      rows: [
        ['2026/12/01', 'x', 'y', 6, 2],
        ['2026/12/02', 'x', 'y', 5, 3],
      ],
    },
  ];
  const d = f.extractMonth(sheets, 2026, 12);
  assert.deepStrictEqual(plain(d.map((x) => [f.formatDate(x.date), x.name])), [
    ['2026/12/01', 'B'],
    ['2026/12/02', 'A'],
    ['2026/12/02', 'B'],
  ]);
});

test('日付が空の行があるとき、マクロと同じくそこで読むのをやめる', () => {
  const sheets = [
    {
      name: 'A',
      rows: [
        ['2026/12/01', 'x', 'y', 7, 1],
        ['', '', '', '', ''],
        ['2026/12/03', 'x', 'y', 7, 1],
      ],
    },
  ];
  assert.strictEqual(f.extractMonth(sheets, 2026, 12).length, 1);
});

test('0.1 + 0.2 のような時間を足したとき、誤差のない合計で多い順に並ぶ', () => {
  const detail = [
    { name: 'A', hours: 0.1, count: 1 },
    { name: 'A', hours: 0.2, count: 0 },
    { name: 'B', hours: 1, count: 2 },
  ];
  const s = plain(f.summarize(detail, ['A', 'B']));
  assert.deepStrictEqual(
    s.map((x) => [x.name, x.hours]),
    [
      ['B', 1],
      ['A', 0.3],
    ],
  );
});

test('集計結果からメールを作るとき、件名と本文がマクロと同じ形になる', () => {
  const m = f.buildMail([{ name: 'A', days: 2, hours: 14.5, count: 3, avg: 7.2 }], 2026, 12);
  assert.strictEqual(m.subject, '2026年12月の日報集計');
  assert.strictEqual(
    m.body,
    '2026年12月の日報集計です。\n\nA：2日、14.5時間、3件（1日平均 7.2時間）\n',
  );
});

test('違うセルや足りない行があるとき、差分として数える', () => {
  const d = plain(
    f.diffTables(
      [
        ['a', 1],
        ['b', 2],
      ],
      [
        ['a', 1.0],
        ['b', 3],
      ],
    ),
  );
  assert.deepStrictEqual(d, [{ row: 2, col: 2, expected: '2', actual: '3' }]);
  assert.strictEqual(f.diffTables([['a'], ['b']], [['a']]).length, 1);
});

// ---------- 期待結果との差分チェック ----------
const sheets = f.STAFF_SHEETS.map((name) => ({
  name,
  rows: readCsv(path.join(ROOT, 'data', 'input', name + '.csv'))
    .slice(1)
    .map((r) => [r[0], r[1], r[2], r[3], r[4]]),
}));
const t0 = process.hrtime.bigint();
const detail = f.extractMonth(sheets, 2026, 12);
const summary = f.summarize(detail, f.STAFF_SHEETS);
const ms = Number(process.hrtime.bigint() - t0) / 1e6;

const checks = [
  ['集計（明細）', 'detail.csv', f.detailToRows(detail)],
  ['担当者別', 'by-staff.csv', f.summaryToRows(summary)],
];
let totalDiffs = 0;
checks.forEach(([label, file, rows]) => {
  test('同じ入力のとき、' + label + ' が期待結果と一致する', () => {
    const expected = readCsv(path.join(ROOT, 'expected', file)).slice(1);
    const diffs = plain(f.diffTables(expected, rows));
    totalDiffs += diffs.length;
    diffs
      .slice(0, 10)
      .forEach((d) =>
        console.error(`    ${d.row}行${d.col}列: 期待 ${d.expected} / GAS ${d.actual}`),
      );
    assert.strictEqual(diffs.length, 0);
    console.log(`        ${expected.length}行 × ${expected[0].length}列、差分0`);
  });
});
test('同じ入力のとき、メール本文が期待結果と一致する', () => {
  const expected = fs.readFileSync(path.join(ROOT, 'expected', 'mail.txt'), 'utf8');
  assert.strictEqual(f.buildMail(summary, 2026, 12).body, expected);
});

console.log(
  `\n${passed}件のテストが通りました。差分 ${totalDiffs}件（集計の計算 ${ms.toFixed(1)}ミリ秒）`,
);
