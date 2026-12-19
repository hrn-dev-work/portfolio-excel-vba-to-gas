# ExcelのVBAマクロ（日報集計）をGASへ移し、移す前と後で結果が同じことを確かめる（見本アプリ）

[![日本語](https://img.shields.io/badge/%E6%97%A5%E6%9C%AC%E8%AA%9E-0969da?style=for-the-badge)](./README.md) [![English](https://img.shields.io/badge/English-57606a?style=for-the-badge)](./README.en.md)

## これは何か

Excelのマクロ（VBA）で動いていた「日報の集計」を、Googleスプレッドシートで動くプログラム（Google Apps Script、GAS）に移した見本です。
ただ書き直すのではなく、**他の人が書いたマクロを読んで手順書にし、同じ入力で同じ結果になることを1セルずつ確かめながら移す** やり方を見せています。
架空のデータ54件で比べ、**差分は0件** でした。

| 移行元のマクロ（VBA） | 移行前後の差分チェック |
|---|---|
| ![VBAのコード](docs/screenshots/1-vba.png) | ![差分チェックの結果](docs/screenshots/3-diff-check.png) |

| GAS版のメニュー「日報」 | GAS版の結果（担当者別） |
|---|---|
| ![GAS版のメニュー](docs/screenshots/2-gas-menu.png) | ![担当者別の集計](docs/screenshots/2-gas-result.png) |

Googleスプレッドシートで動かした「集計」シート（明細）：

![集計シート](docs/screenshots/2-gas-detail.png)

## 誰向けか

- ExcelからGoogleスプレッドシートに移って、今までのマクロが使えなくなった会社
- 前任者が作ったマクロの中身が分からず、移すのが不安な人

## できること

- 担当者3人の日報シートから、指定した月の分だけを「集計」シートに集める
- 担当者ごとに日数・合計時間・件数・1日平均を出し、合計時間の多い順に並べる
- 結果を書いたメールを **Gmailの下書き** にする
- メニュー「日報」→「差分チェック」で、期待結果とGAS版の結果を比べ、違うセルを一覧にする

## やらないこと

- **メールは送信しません。** 下書きを作るだけです（元のマクロはすぐ送信していた想定です）。
- パスワードで保護されたマクロの解除はしません。発注者さまに解除していただきます。
- **データはすべて架空**です。担当者・取引先は実在しません。

## 移行の進め方

1. **読む**：マクロを上から読み、どのシートの何を、どこへ、どの順で動かすかを確かめる
2. **手順書にする**：[手順書](docs/ja/procedure.md) に日本語で書き出す。気づいた点もここに残す
3. **期待結果を作る**：手順書どおりに、GAS版とは別に作った小さなプログラム（`tools/make_expected.py`）で期待結果を作る
4. **移す**：GASに書き直す。計算の部分は関数に分け、Node.jsでテストする
5. **差分を確かめる**：同じ入力で、期待結果とGAS版の結果を1セルずつ比べる（差分0件）

期待結果は **手順書から作ったもの** です。この見本ではExcelでマクロを実行していません。実際の案件では、発注者さまのExcelで動かした結果を期待結果にします。

## 読んでいて気づいたこと

移すときに結果が変わりやすい点です。どれもテストで確かめています。

| 気づいたこと | GAS版での扱い |
|---|---|
| VBAの `Round` は「偶数への丸め」で、7.25 は 7.2 になる。JavaScriptの `Math.round` では 7.3 になる | 同じ丸め方の関数 `vbaRound` を用意。架空データの佐藤さんの平均がちょうど 7.25 時間で、この違いが出る |
| 空のセルは VBA では 0 として足されるが、JavaScriptではそのまま足すと文字列がつながる | 数値に変えてから足す |
| 日付が空の行で読むのをやめるので、途中に空行があると、それより下が集計されない | 同じ結果にするため同じ動きにした。直すかどうかは発注者さまに確認する点として報告する |
| 元のマクロはメールをすぐ送信していた想定 | Gmailの下書きにした |

## VBAとGASの対応表

| やること | VBA | GAS |
|---|---|---|
| シートを取る | `ThisWorkbook.Sheets("集計")` | `SpreadsheetApp.getActive().getSheetByName('集計')` |
| 値を読む | 1セルずつ `ws.Cells(r, 1).Value` | 一括で `getRange(2, 1, n, 5).getValues()` |
| 値を書く | 1セルずつ `.Cells(r, c).Value = ...` | 一括で `setValues(rows)` |
| シートを空にする | `Cells.Clear` | `clearContents()` |
| 並べ替え | `Range.Sort Key1:=..., Key2:=...` | 配列の `sort()`（書き込む前に並べる） |
| 年・月 | `Year(d)` / `Month(d)` | `d.getFullYear()` / `d.getMonth() + 1` |
| 四捨五入 | `Round(x, 1)`（偶数への丸め） | `vbaRound(x, 1)`（自作） |
| 文字列を分ける | `Split(s, ",")` | `s.split(',')` |
| メール | `CreateObject("Outlook.Application")` | `GmailApp.createDraft(...)` |
| メッセージ | `MsgBox` | `SpreadsheetApp.getUi().alert` |
| ボタン・メニュー | ボタンにマクロを登録 | `onOpen` でメニュー「日報」を追加 |

## 移せないものと代わりの案

| 移せないもの | 代わりの案 |
|---|---|
| Outlook・Wordなど、Windowsのアプリを動かす処理 | Gmail・Googleドキュメントで作り直す |
| パソコンの中のファイル（`C:\...`）を開く処理 | Googleドライブに置いて `DriveApp` で開く |
| 長い処理（GASは1回6分まで） | 分けて動かす、または途中から続ける仕組みにする |
| ユーザーフォーム（入力画面） | サイドバーやダイアログ（HTML）で作り直す |
| どうしてもExcelのまま使いたい場合 | Microsoft 365 の Office Scripts へ移す |

## 安全のための工夫

| 工夫 | 理由 |
|---|---|
| メールは下書きを作るだけ | 移したばかりの段階で、誤った内容が届かないように |
| 読み書きは一括（`getValues` / `setValues`） | 1セルずつだと遅く、6分の上限に近づくため |
| 権限は必要なものだけ（このスプレッドシート、画面、Gmailの下書き） | `appsscript.json` で範囲をしぼる |
| お預かりしたマクロやファイルは、作業後に削除する | 社内の情報を手元に残さない |
| パスワード保護は自分で解除しない | 発注者さまに解除していただく |

## テスト

[![test](https://github.com/hrn-dev-work/portfolio-excel-vba-to-gas/actions/workflows/test.yml/badge.svg)](https://github.com/hrn-dev-work/portfolio-excel-vba-to-gas/actions/workflows/test.yml) [![secret-audit](https://github.com/hrn-dev-work/portfolio-excel-vba-to-gas/actions/workflows/secret-audit.yml/badge.svg)](https://github.com/hrn-dev-work/portfolio-excel-vba-to-gas/actions/workflows/secret-audit.yml)

```bash
npm test
```

11件のテスト（偶数への丸め、空セルの扱い、空行で止まる動き、並べ替え、メール本文、差分チェックそのもの）と、期待結果との差分チェック（明細54行×7列、担当者別3行×5列、メール本文）を行います。GitHub Actionsでは、期待結果が手順書どおりに作り直せるかも確かめます。

## 動かし方

**Googleスプレッドシートで試す**
1. 新しいGoogleスプレッドシートを作り、「ファイル」→「設定」でタイムゾーンを「(GMT+09:00) 東京」にする
2. 「拡張機能」→「Apps Script」を開き、`src/Code.gs` と `src/SampleData.gs` を同じ名前のファイルとして貼り付けて保存
3. スプレッドシートを再読み込みすると、メニューに「日報」が出る
4. 「日報」→「サンプルデータを入れる」（初回は権限の確認が出ます）
5. 「日報」→「集計を実行」→ 集計シートと担当者別シートができ、Gmailに下書きができる
6. 「日報」→「差分チェック」→「差分：0件」

**Excelで移行元のマクロを試す（Windows・任意）**
1. `excel/daily-report-input.xlsx` を開き、「.xlsm」形式で保存し直す
2. Alt+F11 → 「ファイル」→「ファイルのインポート」で `excel/DailyReport_import.bas`（Excelに取り込めるようShift_JISで保存したもの）を取り込む
3. 「日報集計」を実行する（Outlookのメール画面が開くだけで、送信はしません）

**clasp で開発する場合**
```bash
npm install -g @google/clasp
clasp login
cp .clasp.json.example .clasp.json   # scriptId を書き換える
clasp push
```

## 使った技術

Excel VBA（移行元）/ Google Apps Script（SpreadsheetApp、GmailApp）/ clasp / Node.js（テスト）/ Python（期待結果と架空データの作成）/ GitHub Actions

## 主なファイル

| ファイル | 役割 |
|---|---|
| `src-vba/DailyReport.bas` | 移行元のマクロ（読みやすいようUTF-8） |
| `docs/ja/procedure.md` | マクロの手順書と、読んでいて気づいたこと |
| `src/Code.gs` | GAS版 |
| `expected/*.csv`、`expected/mail.txt` | 期待結果 |
| `tools/make_expected.py` | 手順書どおりに期待結果を作る |
| `test/run.js` | テストと差分チェック |
| `data/input/*.csv` | 架空の日報データ |

エージェント（AI）向けのメモは英語のみです（`CONTEXT.md`、`docs/agents/`）。

---

作成：HRN（ポートフォリオ用のサンプル）
