# Workbook goldens

Written by hand, as the texts the workbook code must reproduce.

| File | What it is | Checked by |
| --- | --- | --- |
| `golden-sheet.ts` | One fixed `SheetProjection` of the FY27 stormwater fixture at draft 0 | `src/sheet/golden.test.ts` |
| `xa.txt`, `xb.txt` | That value as X-A and as X-B, through the MCP CallRenderer over the workbook tools | `src/sheet-view/golden.test.ts` |
| `ask-1.txt`, `ask-6.txt` | The receipts of asks 1 and 6; 6 runs after 1, in one turn | `src/sheet/golden.test.ts` |
| `ask-2.txt`, `ask-7.txt` | The receipts of asks 2 and 7, each from draft 0 of a fresh session | `src/sheet/golden.test.ts` |
| `ironcalc-0.9.1-functions.tsv`, `functions-sources.md` | IronCalc's Function enum and the catalog's sources | `src/sheet/functions.test.ts` |
| `ms-xlsx-later-functions.txt` | The functions added after Excel 2007, each named as a file holds it, from [MS-XLSX] 2.2.3 | `src/sheet/functions.test.ts` |
| `excel-text-readings.tsv` | 98 texts through TIMEVALUE, DATEVALUE, VALUE, text*1, text+0, N and --text, as Excel 16.115 for Mac, set to a US English region, showed them on 2026-12-15: `ERR` where it showed an error, each value as General shows it | `cli/src/xlsx-text-readings.test.ts` |
| `excel-text-readings-2.tsv` | 40 more texts through the same formulas, from the same Excel on the same day | `cli/src/xlsx-text-readings.test.ts` |
| `excel-formula-readings.tsv` | 34 formulas that hand a text to a function or an operator, each inside `IFERROR(…,"ERR")`, and what the same Excel showed on the same day | `cli/src/xlsx-text-readings.test.ts` |

`src/sheet-view/golden.test.ts` renders the projection and compares X-A and X-B byte for byte. The receipts are checked
for their shape only.

The fixture workbook is `engine/testing/src/fixtures/fy27-stormwater.xlsx`, built from `fy27-stormwater.lines.ts`; ask
2's memo is `fy27-stormwater.memo.txt` beside it. Ask 2 is one `sheet_set` of the ten cells the memo names, in its
order; ask 7 is one `sheet_delete` of rows 160 and 161 with their labels as `expect`.

## Rules the texts follow where examples differ

A golden follows one rule everywhere.

- A cell outside a region prints its class unless it is the workbook's default class (`WorkbookHeader.defaultClass`,
  S2 here), so Lines' A1 shows `· S1` as Rates' A1 does.
- Every kept part names what a structural edit does to it, so the note shows `(moves with inserted rows)` too.
- A region's column lines and its total line are padded to one width: the longest of their labels plus two. Rates' lines
  are padded to 14.
- X-B prints one line per row. X-B's window is the one of the projection value, so its END line is X-A's, and its sheet
  line carries the facts of X-A's with the count of cells with content.
- S6 "total" has a money format, and the total row's F212 and Rates' B11 show percents, so those two cells hold S5 and
  S8; the total line names the class of the row's label cell.
- A receipt's recalculated cells carry their row's label and column's header, as its written cells do, not the address
  alone.
- A window's count is the rows the sheet's content spans, its used range: `rows 5 to 9 of 1 to 212`, not the region's
  data rows, `of 207`, which a reader takes for the last row.

## The render rules the texts follow

- Header: the workbook line, the data notice, the values line, `names:`, `kept as is:`, then in X-A only `styles:`.
- A sheet: its line (`· a form and one region` when it holds forms), then the cells above its first region, its form
  pairs, each region (region line; one line per column; the total line), the cells beside a region as `outside the
  region:`, the window, and the cells below its last region.
- A region line counts its data rows, `(207)`, only when the window shows fewer than all of them.
- A column line: `label`, `label, key`, `input · <type>` or `formula <formula> in <fills>`; then the class; then its
  facts; then `departs:` and its departures; each rule on a line of its own under it, as `highlight: <rule>`.
- X-B: each row's cells as `address value [number format]`, a text cell as `address "text"`, a formula as
  `=formula → raw`, General left out, and a merge as `[merged range]`. A raw number prints as stored when it is whole,
  else to four decimal places with trailing zeros dropped.
- A receipt's proven-unchanged line names four surfaces, each for its parts, and counts every other unchanged part
  once. Sheet Rates is `xl/worksheets/sheet2.xml`; the chart is `xl/charts/chart1.xml` and `xl/drawings/drawing1.xml`;
  styles is `xl/styles.xml`; names is `xl/workbook.xml`. Ask 1 changes only `xl/worksheets/sheet1.xml`, so 14 of the
  fixture's 15 parts are unchanged: 5 named, and 9 other.
- A receipt's rewritten references count each formula cell, defined name, conditional format and validation whose text
  changes, once. A column's fill (`formula <formula> in <fills>`) counts once, and only when its formula changes, not
  its extent. Ask 7's fills read `=D5-C5` and `=IF(C5=0,"",E5/C5)` before and after, so it counts the total row's four
  cells, H2, the conditional format's range and the validation's range, and no moved row of a fill.
- A structural op's receipt prints no proven-unchanged line.
