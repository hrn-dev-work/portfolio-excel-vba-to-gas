/* global SAMPLE_DATA, EXPECTED_DETAIL, EXPECTED_SUMMARY -- src/SampleData.gs で定義（GASではファイルをまたいで共有される） */

/**
 * 日報集計（GAS版）
 * Excelマクロ src-vba/DailyReport.bas を移したもの。同じ入力で同じ結果になることを
 * test/run.js（Node.js）とスプレッドシートの「差分チェック」で確かめる。
 * データはすべて架空。メールは Gmail の下書きを作るだけで、送信しない。
 */

var STAFF_SHEETS = ['佐藤', '鈴木', '高橋']; // マクロの STAFF_SHEETS と同じ順番
var DETAIL_HEADER = ['日付', '担当No', '担当者', '取引先', '作業内容', '時間', '件数'];
var SUMMARY_HEADER = ['担当者', '日数', '合計時間', '合計件数', '平均時間'];

// ---------- シートに依存しない処理（Node.jsでテストする） ----------

/** セルの値を日付にする。GASは日付セルを Date で返す。CSV由来の文字列 'yyyy/mm/dd' も受け付ける */
function toDate(v) {
  if (v instanceof Date) return v;
  if (Object.prototype.toString.call(v) === '[object Date]') return v; // 別の実行環境で作られた Date
  var m = String(v).match(/^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/);
  if (!m) throw new Error('日付として読めません: ' + v);
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

/** VBAと同じく、空のセルは 0 として数える（JavaScriptでは '' + 1 が '1' になるため） */
function toNumber(v) {
  if (v === '' || v === null || v === undefined) return 0;
  var n = Number(v);
  if (isNaN(n)) throw new Error('数値として読めません: ' + v);
  return n;
}

/**
 * VBAの Round と同じ「偶数への丸め」。7.25 → 7.2、7.35 → 7.4。
 * Math.round は 7.25 → 7.3 になるので、そのままでは結果が変わる。
 */
function vbaRound(x, digits) {
  var p = Math.pow(10, digits || 0);
  var y = x * p;
  var r = Math.round(y);
  if (Math.abs(y % 1) === 0.5 && r % 2 !== 0) r -= 1; // ちょうど .5 なら偶数へ
  return r / p;
}

/** 浮動小数点の誤差を消す（0.1 + 0.2 のような足し算の後に使う） */
function clean(n) {
  return Math.round(n * 1e9) / 1e9;
}

function formatDate(d) {
  return (
    d.getFullYear() +
    '/' +
    ('0' + (d.getMonth() + 1)).slice(-2) +
    '/' +
    ('0' + d.getDate()).slice(-2)
  );
}

/**
 * 担当者ごとの日報（見出しを除いた行の配列）から、対象月の明細を作る。
 * マクロと同じく、日付が空の行でそのシートを読むのをやめる。
 * @param {Array<{name:string, rows:Array<Array>}>} sheets STAFF_SHEETS の順番
 */
function extractMonth(sheets, year, month) {
  var out = [];
  sheets.forEach(function (sheet, i) {
    for (var r = 0; r < sheet.rows.length; r++) {
      var row = sheet.rows[r];
      if (row[0] === '' || row[0] === null) break;
      var d = toDate(row[0]);
      if (d.getFullYear() === year && d.getMonth() + 1 === month) {
        out.push({
          date: d,
          no: i + 1,
          name: sheet.name,
          client: row[1],
          work: row[2],
          hours: toNumber(row[3]),
          count: toNumber(row[4]),
        });
      }
    }
  });
  // 日付、担当No の順。Array.prototype.sort は安定ソート（V8）
  out.sort(function (a, b) {
    return a.date - b.date || a.no - b.no;
  });
  return out;
}

/** 担当者ごとの合計。合計時間の多い順 */
function summarize(detail, staffNames) {
  var list = staffNames.map(function (name) {
    var mine = detail.filter(function (d) {
      return d.name === name;
    });
    var hours = clean(
      mine.reduce(function (s, d) {
        return s + d.hours;
      }, 0),
    );
    var count = clean(
      mine.reduce(function (s, d) {
        return s + d.count;
      }, 0),
    );
    var days = mine.length;
    return {
      name: name,
      days: days,
      hours: hours,
      count: count,
      avg: days > 0 ? vbaRound(hours / days, 1) : 0,
    };
  });
  list.sort(function (a, b) {
    return b.hours - a.hours;
  });
  return list;
}

function detailToRows(detail) {
  return detail.map(function (d) {
    return [d.date, d.no, d.name, d.client, d.work, d.hours, d.count];
  });
}

function summaryToRows(summary) {
  return summary.map(function (s) {
    return [s.name, s.days, s.hours, s.count, s.avg];
  });
}

function buildMail(summary, year, month) {
  var lines = [year + '年' + month + '月の日報集計です。', ''];
  summary.forEach(function (s) {
    lines.push(
      s.name +
        '：' +
        s.days +
        '日、' +
        s.hours +
        '時間、' +
        s.count +
        '件（1日平均 ' +
        s.avg +
        '時間）',
    );
  });
  return { subject: year + '年' + month + '月の日報集計', body: lines.join('\n') + '\n' };
}

/** 比べるために、セルの値を文字列にそろえる（日付は yyyy/mm/dd、数値は余分な 0 なし） */
function cellText(v) {
  if (v instanceof Date || Object.prototype.toString.call(v) === '[object Date]')
    return formatDate(v);
  if (typeof v === 'number') return String(clean(v));
  return String(v);
}

/**
 * 期待結果と実際の結果を1セルずつ比べる。違いの一覧を返す（空なら一致）。
 * 行数が違う場合も、足りない行・余分な行を違いとして数える。
 */
function diffTables(expected, actual) {
  var diffs = [];
  var n = Math.max(expected.length, actual.length);
  for (var r = 0; r < n; r++) {
    var e = expected[r] || [],
      a = actual[r] || [];
    var m = Math.max(e.length, a.length);
    for (var c = 0; c < m; c++) {
      var et = e[c] === undefined ? '（なし）' : cellText(e[c]);
      var at = a[c] === undefined ? '（なし）' : cellText(a[c]);
      if (et !== at) diffs.push({ row: r + 1, col: c + 1, expected: et, actual: at });
    }
  }
  return diffs;
}

// ---------- スプレッドシートとつなぐ部分 ----------

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('日報')
    .addItem('集計を実行', 'runReport')
    .addItem('差分チェック（期待結果と比べる）', 'runDiffCheck')
    .addSeparator()
    .addItem('サンプルデータを入れる', 'loadSampleData')
    .addToUi();
}

function readSettings_(ss) {
  var v = ss.getSheetByName('設定').getRange('B1:B2').getValues();
  var target = toDate(v[0][0]);
  return { year: target.getFullYear(), month: target.getMonth() + 1, mailTo: String(v[1][0]) };
}

function readStaffSheets_(ss) {
  return STAFF_SHEETS.map(function (name) {
    var sh = ss.getSheetByName(name);
    var last = sh.getLastRow();
    var rows = last >= 2 ? sh.getRange(2, 1, last - 1, 5).getValues() : []; // 一括で読む
    return { name: name, rows: rows };
  });
}

function writeTable_(sheet, header, rows) {
  sheet.clearContents();
  sheet.getRange(1, 1, 1, header.length).setValues([header]);
  if (rows.length) sheet.getRange(2, 1, rows.length, header.length).setValues(rows); // 一括で書く
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function runReport() {
  var started = Date.now();
  var ss = SpreadsheetApp.getActive();
  var settings = readSettings_(ss);
  var detail = extractMonth(readStaffSheets_(ss), settings.year, settings.month);
  var summary = summarize(detail, STAFF_SHEETS);

  var out = getOrCreateSheet_(ss, '集計');
  writeTable_(out, DETAIL_HEADER, detailToRows(detail));
  out.getRange('A:A').setNumberFormat('yyyy/mm/dd');
  writeTable_(getOrCreateSheet_(ss, '担当者別'), SUMMARY_HEADER, summaryToRows(summary));

  var mail = buildMail(summary, settings.year, settings.month);
  GmailApp.createDraft(settings.mailTo, mail.subject, mail.body); // 送信はしない

  var seconds = (Date.now() - started) / 1000;
  ss.getSheetByName('設定')
    .getRange('A4:B4')
    .setValues([['前回の処理時間（秒）', seconds]]);
  SpreadsheetApp.getUi().alert(
    '集計しました（' +
      detail.length +
      '件、' +
      seconds +
      '秒）。\nGmailに下書きを作りました（送信はしていません）。',
  );
}

function runDiffCheck() {
  var ss = SpreadsheetApp.getActive();
  var pairs = [
    ['期待_集計', '集計'],
    ['期待_担当者別', '担当者別'],
  ];
  var result = [['比べたシート', '行', '列', '期待結果', 'GAS版の結果']];
  var total = 0;
  pairs.forEach(function (p) {
    var e = ss.getSheetByName(p[0]).getDataRange().getValues();
    var a = ss.getSheetByName(p[1]).getDataRange().getValues();
    var diffs = diffTables(e, a);
    total += diffs.length;
    diffs.forEach(function (d) {
      result.push([p[1], d.row, d.col, d.expected, d.actual]);
    });
    if (!diffs.length) result.push([p[1], '', '', '一致（' + (e.length - 1) + '行）', '']);
  });
  var sh = getOrCreateSheet_(ss, '差分チェック');
  sh.clearContents();
  sh.getRange(1, 1, result.length, 5).setValues(result);
  sh.getRange(result.length + 2, 1).setValue('差分：' + total + '件');
  sh.activate();
  SpreadsheetApp.getUi().alert('差分：' + total + '件');
}

function loadSampleData() {
  var ss = SpreadsheetApp.getActive();
  var settings = getOrCreateSheet_(ss, '設定');
  settings.clearContents();
  settings.getRange('A1:B2').setValues([
    ['集計する月', new Date(2026, 11, 1)],
    ['メールの宛先', 'manager@example.com'],
  ]);
  settings.getRange('B1').setNumberFormat('yyyy/mm');
  STAFF_SHEETS.forEach(function (name) {
    var rows = SAMPLE_DATA[name].map(function (r) {
      return [r[0] === '' ? '' : toDate(r[0])].concat(r.slice(1));
    });
    writeTable_(getOrCreateSheet_(ss, name), ['日付', '取引先', '作業内容', '時間', '件数'], rows);
    ss.getSheetByName(name).getRange('A:A').setNumberFormat('yyyy/mm/dd');
  });
  writeTable_(getOrCreateSheet_(ss, '期待_集計'), DETAIL_HEADER, EXPECTED_DETAIL);
  writeTable_(getOrCreateSheet_(ss, '期待_担当者別'), SUMMARY_HEADER, EXPECTED_SUMMARY);
  SpreadsheetApp.getUi().alert('サンプルデータを入れました（架空のデータです）。');
}

if (typeof module !== 'undefined') {
  module.exports = {
    toDate: toDate,
    toNumber: toNumber,
    vbaRound: vbaRound,
    extractMonth: extractMonth,
    summarize: summarize,
    detailToRows: detailToRows,
    summaryToRows: summaryToRows,
    buildMail: buildMail,
    cellText: cellText,
    diffTables: diffTables,
    formatDate: formatDate,
    STAFF_SHEETS: STAFF_SHEETS,
  };
}
