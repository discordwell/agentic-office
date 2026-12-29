# What others publish of Excel's functions

| File | What it is | Checked by |
| --- | --- | --- |
| `ironcalc-0.9.1-functions.tsv`, `functions-sources.md` | IronCalc's Function enum and the catalog's sources | `src/sheet/functions.test.ts` |
| `ms-xlsx-later-functions.txt` | The functions added after Excel 2007, each named as a file holds it, from [MS-XLSX] 2.2.3 | `src/sheet/functions.test.ts` |
| `excel-text-readings.tsv` | 98 texts through TIMEVALUE, DATEVALUE, VALUE, text*1, text+0, N and --text, as Excel 16.115 for Mac, set to a US English region, showed them on 2026-12-15: `ERR` where it showed an error, each value as General shows it | `engine/service/src/core/calc/as-excel.test.ts` |
| `excel-text-readings-2.tsv` | 40 more texts through the same formulas, from the same Excel on the same day | `engine/service/src/core/calc/as-excel.test.ts` |
| `excel-formula-readings.tsv` | 34 formulas that hand a text to a function or an operator, each inside `IFERROR(…,"ERR")`, and what the same Excel showed on the same day | `engine/service/src/core/calc/as-excel.test.ts` |
