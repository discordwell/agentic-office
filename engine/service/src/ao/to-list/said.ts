// What the receipt says of a sheet made a list: which cells it holds, where its text is not what the cells show, what
// Excel would make of it, and what of the sheet no list can hold.
import { columnLetters, formatA1 } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { readList } from "../from-list/list.ts";
import { startsFormula, turnedByExcel } from "./excel.ts";
import type { Grid, GridCell } from "./grid.ts";
import type { SheetAsk } from "./settings.ts";
import type { Separator } from "../from-list/rows.ts";

/** What a line needs of the list made: its sheet, its cells, what was asked, and the bytes written. */
export interface Made {
  readonly model: WorkbookModel;
  readonly sheet: SheetModel;
  readonly grid: Grid;
  readonly ask: SheetAsk;
  readonly separator: Separator;
  readonly bytes: Uint8Array;
}

/** The line that makes the list another way, by the setting added. */
export type Another = (setting: string) => string;

const SHOWN = 5;
const count = (n: number): string => n.toLocaleString("en-US");
const plural = (n: number, one: string): string => `${count(n)} ${one}${n === 1 ? "" : "s"}`;
const listed = (xs: readonly string[]): string => (xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`);
const some = (xs: readonly string[]): string => (xs.length > SHOWN ? `${xs.slice(0, SHOWN).join(", ")} and ${count(xs.length - SHOWN)} more` : listed(xs));
const cut = (s: string): string => (s.length > 40 ? `${s.slice(0, 39)}…` : s).replaceAll("\n", " ");

/** Numbers that follow one another as spans: 5 to 9, 12. */
function spans(ns: readonly number[], name: (n: number) => string): string[] {
  const out: [number, number][] = [];
  for (const n of ns) {
    const last = out.at(-1);
    if (last !== undefined && last[1] === n - 1) last[1] = n;
    else out.push([n, n]);
  }
  return out.map(([a, b]) => (a === b ? name(a) : `${name(a)} to ${name(b)}`));
}

interface Named {
  readonly header: number | null;
  readonly name: (k: number) => string;
}

/** The list's header row, from 0, and how a receipt names each of its columns. */
function namesOf({ bytes, separator, ask, grid }: Made): Named {
  const read = readList(bytes, separator, { separator, order: null, decimal: ask.decimal, header: true });
  return {
    header: read?.header ?? null,
    name: (k) => {
      const [letters, name] = [columnLetters(grid.cols[k] ?? 1), read?.columns[k]?.name ?? null];
      return name === null ? `column ${letters}` : `${cut(name)} (column ${letters})`;
    },
  };
}

/** The first cell of each column that `is` picks, as `say` writes it. */
function byColumn(made: Made, named: Named, say: (c: GridCell) => string | null): string[] {
  const { cells, cols } = made.grid;
  return cols.flatMap((_, k) => {
    for (const row of cells) {
      const c = row[k] ?? null;
      const said = c === null ? null : say(c);
      if (said !== null) return [`${named.name(k)} ${said}`];
    }
    return [];
  });
}

const placeOf = (c: GridCell): string => `${columnLetters(c.cell.at.col)}${c.cell.at.row}`;

function hiddenSaid({ grid: { hidden }, ask }: Made, another: Another): string[] {
  const all = [
    ...(hidden.cols.length === 0 ? [] : [`${hidden.cols.length === 1 ? "column" : "columns"} ${some(spans(hidden.cols, columnLetters))}`]),
    ...(hidden.rows.length === 0 ? [] : [`${hidden.rows.length === 1 ? "row" : "rows"} ${some(spans(hidden.rows, String))}`]),
  ];
  if (all.length === 0) return [];
  return [
    ask.withoutHidden
      ? `Left out, as the sheet hides them: ${listed(all)}.`
      : `The sheet hides ${listed(all)}, and the list holds them, so whoever gets it reads them. To leave them out: ${another("without hidden")}.`,
  ];
}

/** What of the sheet and its workbook the list does not hold. */
function lackSaid({ model, sheet, grid }: Made): string {
  const within = (row: number, col: number): boolean => grid.rows.includes(row) && grid.cols.includes(col);
  const formulas = grid.cells.flat().filter((c) => c !== null && c.cell.formula !== null).length;
  const notes = sheet.notes.filter((n) => within(n.at.row, n.at.col)).length;
  const others = model.sheets.filter((s) => s !== sheet).map((s) => `"${s.name}"${s.state === "visible" ? "" : " (hidden)"}`);
  return `Not in it, as a list holds values alone: ${[
    ...(formulas === 0 ? [] : [`${plural(formulas, "formula")} (${formulas === 1 ? "its value is" : "their values are"})`]),
    ...(notes === 0 ? [] : [plural(notes, "note")]),
    ...(sheet.charts.length === 0 ? [] : [plural(sheet.charts.length, "chart")]),
    "number formats, colours and widths",
    ...(others.length === 0 ? [] : [`the ${others.length === 1 ? "sheet" : "sheets"} ${some(others)}`]),
  ].join("; ")}.`;
}

const CUT_AT: Readonly<Record<Separator, string>> = { comma: "commas", semicolon: "semicolons", tab: "tabs", bar: "bars" };

/** "sheet "Stock" of book.xlsx: 41 rows and 5 columns, A1:E41, as UTF-8 with the mark Excel reads it by, cut at commas". */
export const gridSaid = ({ sheet, grid, separator }: Made, book: string): string =>
  `sheet "${sheet.name}" of ${book}: ${plural(grid.rows.length, "row")} and ${plural(grid.cols.length, "column")}, ${formatA1(grid.area, null)}, as UTF-8 with the mark Excel reads it by, cut at ${CUT_AT[separator]}`;

/** What to know of the list beside its cells, a line each. */
export function gridNotes(made: Made, another: Another, back: string): string[] {
  const { grid, ask, sheet } = made;
  const named = namesOf(made);
  const cells = grid.cells.flat().filter((c) => c !== null);
  const other = byColumn(made, named, (c) => (c.other === null ? null : `"${cut(c.text)}" where the ${ask.shown ? "cell holds" : "sheet shows"} ${c.other === "" ? "nothing" : `"${cut(c.other)}"`}`));
  const turned = byColumn(made, named, (c) => {
    const to = c.cell.input.kind === "number" && c.text !== "" && !/^0\d/u.test(c.text) ? null : turnedByExcel(c.text);
    return to === null ? null : `"${cut(c.text)}" ${/^[\d.E+-]+$/u.test(to) ? "to" : "into"} ${to}`;
  });
  const run = cells.filter((c) => c.cell.input.kind !== "number" && startsFormula(c.text)).map((c) => `${placeOf(c)} "${cut(c.text)}"`);
  const changed = [...(turned.length === 0 ? [] : [some(turned)]), ...(run.length === 0 ? [] : [`${some(run)}, worked out as ${run.length === 1 ? "a formula" : "formulas"}`])];
  const empty = cells.filter((c) => c.cell.input.kind === "formula" && c.cell.cached === null).map(placeOf);
  const faults = cells.filter((c) => c.cell.cached?.kind === "error" || c.cell.input.kind === "error").map((c) => `${placeOf(c)} ${c.text}`);
  const merged = sheet.merges.filter((m) => m.bottom >= grid.area.top && m.top <= grid.area.bottom && m.right >= grid.area.left && m.left <= grid.area.right).map((m) => formatA1(m, null));
  const top = grid.rows[named.header ?? 0] ?? grid.area.top;
  return [
    ...(other.length === 0 ? [] : [ask.shown ? `Written as the cells show them: ${some(other)}.` : `Written in full and plain: ${some(other)}. To write what the sheet shows: ${another("as shown")}.`]),
    ...(changed.length === 0
      ? []
      : [`Excel changes some words by itself when it opens the list: ${changed.join("; ")}. They stay as they are in Excel by Data > From Text/CSV with "Do not detect data types", or in a workbook by ${back}.`]),
    ...((named.header ?? 0) === 0
      ? []
      : [`${named.header === 1 ? "Row" : "Rows"} ${some(spans(grid.rows.slice(0, named.header ?? 0), String))} ${named.header === 1 ? "stands" : "stand"} above the header, and a program that takes the list reads its first row as the header. Without: ${another(`cells ${formatA1({ ...grid.area, top }, null)}`)}.`]),
    ...hiddenSaid(made, another),
    ...(faults.length === 0 ? [] : [`${plural(faults.length, "cell")} ${faults.length === 1 ? "holds" : "hold"} an error, written as it stands: ${some(faults)}.`]),
    ...(empty.length === 0 ? [] : [`${plural(empty.length, "formula")} ${empty.length === 1 ? "has" : "have"} no value in the file, and ${empty.length === 1 ? "is" : "are"} empty in the list: ${some(empty)}.`]),
    ...(merged.length === 0 ? [] : [`Merged cells hold their value in the first alone, and the rest are empty: ${some(merged)}.`]),
    lackSaid(made),
  ];
}
