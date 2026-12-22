# Sources of FUNCTION_CATALOG

`src/sheet/function-rows-a.ts` and `function-rows-b.ts` were written on 2026-11-23 from four public sources. Each row
is `NAME|prefix|flags|arguments`; `src/sheet/functions.ts` says what each field means.

| Source | What it gave | Licence |
| --- | --- | --- |
| Microsoft Support, "Excel functions (alphabetical)", `support.microsoft.com/en-us/office/excel-functions-alphabetical-b3944572-255d-4efb-bb96-c6d90033e188`, fetched 2026-11-23, and each function's syntax page | 521 function names, the version that added each, which sets the `_xlfn.` prefix of a function added after Excel 2007, and which arguments are required, optional or repeated | Public documentation |
| IronCalc 0.9.1, `base/src/functions/mod.rs` at tag `v0.9.1` of `github.com/ironcalc/IronCalc` | The 497 variants of `pub enum Function`, which set `engine`, and `to_xlsx_string`, the 152 prefixed names IronCalc writes | MIT or Apache-2.0 |
| Apache POI, `poi/src/main/resources/org/apache/poi/ss/formula/function/functionMetadata.txt` on trunk, fetched 2026-11-23 from `svn.apache.org/repos/asf/poi/trunk` | Excel's own parameter class of each argument of the 272 functions of the BIFF8 function table (from OpenOffice's `excelfileformat` documentation): the reference and array classes read as `array`, the value class as `value` | Apache-2.0 |
| IronCalc 0.9.1, `webapp/IronCalc/src/components/FormulaHelper/functions.json` at the same tag | A first draft of the arguments of the functions added after BIFF8, each then checked against Microsoft's syntax page | MIT or Apache-2.0 |

`ironcalc-0.9.1-functions.tsv` beside this file lists the enum's variants in source order with the Excel name each
maps to: the name of `to_xlsx_string` without its prefix where it gives one, else the helper's key, else the legacy
name of a `*Compat` variant (`BetaDistCompat` is `BETADIST`). `functions.test.ts` reads it.

## What an argument's kind means

A legacy formula intersects a range of more than one cell only where Excel's
function table gives the value class. So the kind is that class, not the argument's meaning: `IF`'s two results and
`CHOOSE`'s values are of the reference class and pass a range through, as in `=SUM(IF(A1>0,B5:B9,0))`, and so are
`MATCH`'s match type, `VLOOKUP`'s column number and a D-function's field. A function added after BIFF8 has no row
there; its kinds follow its syntax page, where an argument named a range, an array or a reference reads as `array`.
`SUMIFS`'s criteria read as values, because a legacy `SUMIFS` intersects a range there.

## Corrections to the sources

- `CEILING` and `GAMMALN` take no prefix. IronCalc writes `_xlfn.CEILING` and `_xlfn.GAMMALN`; both are Excel 2003
  functions, which Excel writes bare.
- `NETWORKDAYS.INTL`, `WORKDAY.INTL`, `ISO.CEILING` and `ECMA.CEILING` take no prefix, though Excel 2010 added them:
  [MS-XLSX] 2.2.3 lists them bare among the later functions. `DBCS` takes none either: [MS-XLSX] 2.2.2 has it among
  the first functions. `ms-xlsx-later-functions.txt` is the list of 2.2.3, fetched 2026-12-22 from
  `learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5d1b6d44-6fc1-4ecd-8fef-0b27406cc2bf`, each name as
  a file holds it; `functions.test.ts` holds the rows to it, both ways.
- `AGGREGATE` (Excel 2010) and `STOCKHISTORY` (Microsoft 365) take `_xlfn.`; Microsoft's page gives them no version.
- `FILTER` and `SORT` take `_xlfn._xlws.`, as IronCalc writes them.
- The function table lets `SUM`, `PRODUCT`, `SUMSQ`, `COUNT`, `COUNTA` and `CONCATENATE` take no argument; their
  syntax pages require the first, and the rows follow the pages.
- Functions after BIFF8 the helper typed as one value and Microsoft's pages say take a range or an array: `XOR`,
  `CONCAT` and the texts of `TEXTJOIN`, `GCD`, `LCM` and `MULTINOMIAL`; and `ISFORMULA`, `FORMULATEXT`, `SHEET` and
  `SHEETS`, which take a reference.
- The helper's argument counts were wrong for 41 functions after BIFF8 (`EDATE`, `FILTER`, `SEQUENCE`,
  `XLOOKUP`, the criteria pairs of the `*IFS` functions and others); each row now follows its syntax page. The pairs of
  `SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, `MAXIFS`, `MINIFS`, `IFS`, `SWITCH`, `SORTBY`, `LET` and `GETPIVOTDATA` repeat as
  a group, written `(a v)*`.
- `NOW` and `TODAY` take no argument (the helper lists IronCalc's own time-zone argument).
- The 25 functions Excel has and IronCalc lacks (`AGGREGATE`, `BAHTTEXT`, the seven `CUBE*`, `GETPIVOTDATA`,
  `WEBSERVICE` and others) have their arguments from Microsoft's syntax pages, and `engine` false.
- `functions.test.ts` pins the kinds and required counts of 59 common functions, written from Microsoft's pages and
  the function table and not from these rows.
