# excel-explain

**What did the AI (or your colleague) change in this Excel, Word or CSV file?** In plain language, cell by cell.

```
npx github:atg06/excel-explain budget-old.xlsx budget-new.xlsx
```

```
Check these first:
  ! Gelir!B4: formula replaced by a fixed value

New sheet: "Özet"
Sheet "Gelir": 2 cells changed
  B3: 1700 -> 2900   ! value changed by 50 % or more
  B4: =SUM(B2:B3) -> 3200   ! formula was replaced by a fixed value - it will no longer update
```

Word files are compared paragraph by paragraph, showing only the words that changed:

```
Paragraph 2 edited:
  removed: "3"
  added:   "5"
Paragraph 3 added: "Saygılarımızla."
```

## Install
**Install only from this GitHub repository.** We have no npm account, so `excel-explain` is not on npm. A package with the same name there is not ours; do not use `npx excel-explain` or `npm install excel-explain`. Install from GitHub (needs Node.js 18+ and git):

```
npm install -g github:atg06/excel-explain
```

Then run `excel-explain ...`. To try it once without installing: `npx github:atg06/excel-explain ...`

## Why
AI tools that "fix" spreadsheets love to replace formulas with the numbers they show today, and nobody notices until next month.
`excel-explain` puts the risky changes at the top: formulas turned into fixed values, new `#REF!` errors, values that jumped by 50 % or more, deleted sheets and paragraphs.

## Works with
- `.xlsx` `.xlsm` (all sheets, formulas including filled-down ones, shared strings), `.docx` (body text), `.csv` (comma or semicolon, quoted fields, header names)
- [undo-ai](https://github.com/atg06/undo-ai): `excel-explain --undo report.xlsx` compares with your last undo-ai snapshot (the automatic ones a restore makes are skipped), so you do not need to keep the old copy yourself.
- `--json` for scripts, `--all` to show more than 50 changes, `--version`.

No dependencies (its own small zip reader), no network, nothing uploaded. Windows, macOS, Linux, Node.js 18+.

## Limits (honest)
- Cell values and formulas only: formatting, charts, comments and macros are not compared.
- Word: text only; tables are read as paragraphs, images and tracked changes are ignored.
- Excel files saved by some tools (for example scripts) do not store formula results; then only the formula is shown.

## Türkçe
İki Excel, Word veya CSV dosyası arasında neyin değiştiğini hücre hücre, sade bir dille anlatır.
Önce riskli değişiklikleri gösterir: formülün sabit sayıya dönmesi, yeni `#REF!` hataları, %50'den fazla değişen değerler, silinen sayfa ve paragraflar.
`undo-ai` ile birlikte: `excel-explain --undo rapor.xlsx` dosyayı son kayıtla karşılaştırır.

## License
Apache-2.0

Previously released under MIT; since 2026-12-17 licensed under Apache-2.0.
