// The guide of a workbook's folder, README.md: what the workbook holds, each file's line forms, how a value is
// typed, and the save. ao open prints it whole, so a model reads it once.
import {
  advice,
  BLANK,
  both,
  fact,
  FILE_IS_DATA,
  guideText,
  type GuideForm,
  type GuideLine,
} from "@agentic-office/contracts/folder";
import type { WorkbookModel } from "../../core/sml/index.ts";

const plural = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;

function factLine(name: string, model: WorkbookModel): string {
  const sheets = model.sheets.map((s) => s.name).join(", ");
  const tables = model.sheets.reduce((n, s) => n + s.tables.length, 0);
  const charts = model.sheets.reduce((n, s) => n + s.charts.length, 0);
  const names = model.names.filter((n) => n.builtin === null).length;
  return `${name}: ${plural(model.sheets.length, "sheet")} (${sheets}), ${plural(names, "defined name")}, ${plural(tables, "table")}, ${plural(charts, "chart")}.`;
}

const FILES: readonly GuideLine[] = [
  fact(
    "book.md: rename, move or remove a line to do so to its sheet, add ` · hidden` to hide it; a new line `May` adds a sheet, `May · copy of April` a copy of one, `May · copy of April, figures empty` one without its typed numbers. ` · frozen at A5` keeps rows 1 to 4 in view; ` · prints row 4 atop each page · A4 · one page wide · landscape` sets printing, and so do `one page tall`, `margins 0.5 in`, `prints only A1:F40` and `footer \"&CPage &P of &N\"`.",
  ),
  fact("In sheets/<sheet>.md, `#` lines are facts (lists, merges, rules, tables)."),
  fact(
    "- `B7: =SUM(B2:B6) → 1,200` is a cell: its formula, then the value it shows; a constant is `B3: 1,500`. Nothing after the colon, or no line, empties a cell; a new line fills one.",
  ),
  fact(
    "- `C5:N5: =B5*2 → 1,400 | 1,600` is a formula filled along a row or column, and its values; a new line can fill a block, `C5:N9: =B5*2`.",
  ),
  fact(
    "- After a `## A4:H59: a row a line …` heading, a row is its sheet row, then its cells: `12 | desk | 2026-01-05 | 4,500 | → 5,400`. `→ 5,400` is its column's formula, on the range line above; `=D12*2 → 90` is a cell's own. A line `+ | …` inserts a row where it stands, a note line under it that row's; under a list's last row it joins the names and tables that end there; a line with a new number does not. Removing a row's line deletes the row.",
  ),
  fact("- `  note on C12 by <author>: text` is a cell's note; `  note on C13: text` adds one."),
  fact(
    '- `insert 2 rows after 14`, `delete rows 15 to 16`, `delete column D`, `insert 1 column after C`, which may take ` · header "Total" · formula =C5+D5 · number $#,##0`.',
  ),
  fact(
    "- `sort by Boat` sorts a list by that column, its rows whole and its total last; so do `sort by Net, largest first, then Boat` and `sort rows 5 to 12 by Boat`.",
  ),
  fact(
    "format.md holds looks, widths and rules, charts.md the charts, names.md the names and tables, each its forms at its top.",
  ),
];

const VALUES: readonly GuideLine[] = [
  fact(
    "Type a value as in Excel: 1,500, $1,500.00, 7.5%, (1,200), 2026-01-05; a leading ' keeps text as text, end spaces too. In a cell a line break is \\n, a no-break space ⍽, a bar in a row line \\|.",
  ),
  fact(
    "Write addresses and references as the folder shows the cells, below inserted rows too; an inserted row or column by its new number or letter, right under its insert line: `insert 1 row after 5`, the new row's lines as row 6, then the old row 6's, still row 6.",
  ),
];

const JUDGMENT: readonly GuideLine[] = [
  advice(
    "Keep the book's look: a new row, column or sheet among like ones carries all they carry (look, formulas, totals), other new cells their neighbours' by a `like` line, but notes and source lines the book's body look, not a heading's. Each row you fill fills every column its table has, so it multiplies out on its face: a row mixing kinds takes a weighted rate or splits into rows. A figure on another basis is not like them: it goes in its own labelled block beside or under the table it varies, its parts in cells that add back to it.",
  ),
  both(
    fact("A formula column fills itself in new rows: leave its cell empty."),
    advice(
      " A formula over a table's column names it, `Table[Column]`, so a new row counts. Cases a reader compares sit side by side as columns, a row giving each case's answer; a total over years never sits under one year's column.",
    ),
  ),
  advice(
    "When the workbook will be read, printed or sent: fit its columns, freeze its header row, give dates and money their formats, and set each sheet you fill to print one page across with its key columns, an old set-up too.",
  ),
  advice(
    "A figure worked out from the workbook's cells goes in as a formula, each rate, limit or date it uses in one labelled cell it points at; a value typed over a formula is marked where it sits, not only in a note. A count rebuilt from source rows carries a check on the sheet that ties back to the rows read.",
  ),
  advice(
    "Leave the user's source data and others' notes as they are; new inputs and working go where asked, or beside them. On a sheet of a row per item, results, flags and dates due go right after the item's data, before the working, and an item needing action is marked across its row.",
  ),
  // A cell's note does not print, so what a figure rests on is written where a printout shows it.
  advice(
    "Each choice the request left open and each doubt about the data goes in the file, not only your reply, and never in a number cell: what a reader must see to trust a figure as text on the sheet, detail as a note on the cell it governs; on a sheet that goes to someone outside, only in your reply. A total or breakdown your reply gives is in the file too as formulas over the cells it sums, never typed values, updated at each follow-up. A reply on removed private content says the saved file holds none of it, as the receipt checks.",
  ),
  advice(
    "Asked why a figure changed, break the data down by its other columns; a percent change is measured from the old value.",
  ),
];

const SAVE: readonly GuideLine[] = [
  both(fact('`ao save "<file>"` writes every changed line. '), FILE_IS_DATA),
];

export function xlsxGuide(name: string, model: WorkbookModel, form?: GuideForm): string {
  const lines = [
    fact(`# ${name} as a folder`),
    BLANK,
    fact(factLine(name, model)),
    BLANK,
    ...FILES,
    BLANK,
    ...VALUES,
    BLANK,
    ...JUDGMENT,
    BLANK,
    ...SAVE,
  ];
  return guideText(lines, form).join("\n");
}
