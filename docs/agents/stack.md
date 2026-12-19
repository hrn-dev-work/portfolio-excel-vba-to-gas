# Stack

| Layer | Choice |
|-------|--------|
| Source | Excel VBA (`src-vba/DailyReport.bas`, UTF-8; `excel/DailyReport_import.bas` is the cp932/CRLF copy for import) |
| Target | Google Apps Script (V8), container-bound; scopes in `src/appsscript.json` |
| Deploy | clasp, `rootDir: src` (`.clasp.json` local only) |
| Tests | Node.js, `test/run.js` loads `src/*.gs` with `vm` |
| Tooling | Python 3.12 + openpyxl (`tools/`) for fictional data, expected result, Excel workbook |
| CI | GitHub Actions: `test.yml` (npm test + expected result rebuild check), `secret-audit.yml` |

## Commands

```bash
npm test
python3 tools/make_expected.py 2026 12 && git diff --exit-code expected
```

## Formatting and lint

Prettier (`.prettierrc.json`) and ESLint `@eslint/js` recommended (`eslint.config.js`). CI runs `npm ci`, `npm run lint`, `npm run format:check`, `npm test`. Test names follow "〜のとき、〜になる".
