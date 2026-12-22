// What the receipt says of a sorted block: which row went where, what stayed in its place, what the order rests on
// where the column holds more than one kind of value, and what elsewhere names some of its rows and reads others now.
import { columnLetters, formatA1 } from "@agentic-office/types";
import { isFilled, regionsOf, shownText, valueOf } from "../../core/regions/index.ts";
import { numberFromText } from "../../core/sheet-ops/index.ts";
import { formatKind, type CellModel, type SheetModel } from "../../core/sml/index.ts";
import { labelOf, listed, sheetOf, short, type Sorted } from "./sorted.ts";
import { elsewhereSaid, valuesSaid } from "./sorted-elsewhere.ts";

/** Rows named one by one. */
const ROWS = 12;

const at = (c: CellModel): string => `${columnLetters(c.at.col)}${c.at.row}`;

/** The sorted rows' cells of one column that hold something, top down. */
function columnCells(x: Sorted, sheet: SheetModel, col: number): CellModel[] {
  const { first, from } = x.rows;
  return from.flatMap((_, k) => {
    const c = sheet.cells.get(first + k, col);
    return c !== undefined && isFilled(c) && valueOf(c) !== null ? [c] : [];
  });
}

const headingOf = (x: Sorted, sheet: SheetModel, col: number): string =>
  regionsOf(sheet, x.after)
    .flatMap((r) => (r.range.top <= x.rows.first && r.range.bottom >= x.rows.first ? r.columns : []))
    .find((c) => c.col === col)?.header ?? `column ${columnLetters(col)}`;

const WAYS = {
  number: ["smallest first", "largest first"],
  date: ["oldest first", "newest first"],
  text: ["A to Z", "Z to A"],
} as const;
const dated = (x: Sorted, c: CellModel): boolean =>
  formatKind(x.after.styles.xf(c.xf)?.code ?? "General") === "date";

function wayOf(x: Sorted, cells: readonly CellModel[], descending: boolean): string {
  const numbers = cells.filter((c) => valueOf(c)?.kind === "number");
  const kind = numbers.length === 0 ? "text" : numbers.every((c) => dated(x, c)) ? "date" : "number";
  return WAYS[kind][descending ? 1 : 0];
}

/** Words that are numbers or dates to a reader, where going letter by letter puts them out of their order. */
function typedAsWords(x: Sorted, texts: readonly CellModel[], mixed: boolean, descending: boolean): CellModel[] {
  const shown = (c: CellModel): string => shownText(c, x.after).shown.trim();
  const dates = texts.filter((c) => /^\d{1,2}[-/. ]\d{1,2}[-/. ]\d{2,4}$/u.test(shown(c)));
  if (dates.length > 0) return dates;
  const numbers = texts.filter((c) => numberFromText(shown(c)) !== null);
  const values = numbers.map((c) => numberFromText(shown(c)) ?? 0);
  const out = values.some((n, k) => k > 0 && (descending ? n > (values[k - 1] ?? n) : n < (values[k - 1] ?? n)));
  return mixed || out ? numbers : [];
}

/** What the order of one column rests on where a reader could take it for another. */
function keyNotes(x: Sorted, sheet: SheetModel, col: number, descending: boolean): string[] {
  const cells = columnCells(x, sheet, col);
  const name = headingOf(x, sheet, col);
  const texts = cells.filter((c) => valueOf(c)?.kind === "text");
  const mixed = texts.length > 0 && texts.length < cells.length;
  const blank = x.rows.from.length - cells.length;
  const words = texts.map((c) => shownText(c, x.after).shown.trim());
  const said = (cs: readonly CellModel[]): string =>
    listed(cs.map((c) => `${at(c)} "${short(shownText(c, x.after).shown)}"`), 4);
  const typed = typedAsWords(x, texts, mixed, descending);
  const months = words.length > 1 && !mixed && words.every((s) => MONTH.test(s));
  const steps = words.some((s, k) => k > 0 && outOfStep(words[k - 1] ?? "", s, descending));
  return [
    ...(blank === 0
      ? []
      : [`${blank === 1 ? "the row" : `the ${blank} rows`} with nothing in ${name} ${blank === 1 ? "goes" : "go"} last`]),
    ...(mixed
      ? [`${name} holds numbers and words, and ${descending ? "words go before numbers" : "numbers go before words"}, as in Excel: ${said(texts)}`]
      : []),
    ...(typed.length > 0
      ? [`${name} holds numbers or dates kept as words, which go letter by letter: ${said(typed)}; type them as values, as 1,200 or 2026-03-05, and sort again`]
      : []),
    ...(months ? [`the months in ${name} go in the year's order`] : []),
    ...(!months && typed.length === 0 && steps
      ? [`${name} goes letter by letter, as in Excel, so a word with 10 stands before one with 2: write 02 for 2 to have them count up`]
      : []),
  ];
}
const MONTH =
  /^(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)$/iu;

/** Whether two words one after another, alike up to a number, have those numbers the wrong way round. */
function outOfStep(a: string, b: string, descending: boolean): boolean {
  const [x, y] = [/^(\D*)(\d+)/u.exec(a), /^(\D*)(\d+)/u.exec(b)];
  if (x === null || y === null || x[1]?.toLowerCase() !== y[1]?.toLowerCase()) return false;
  return descending ? Number(x[2]) < Number(y[2]) : Number(x[2]) > Number(y[2]);
}

/** Which row went where, by what names each: "row 5 Pelt, was 9". */
function movedSaid(x: Sorted, sheet: SheetModel): string {
  const { first, from, cols } = x.rows;
  const rows = from.flatMap((was, k) => {
    const now = first + k;
    if (was === now) return [];
    const label = labelOf(x.after, sheet, now, cols);
    return [`row ${now}${label === "" ? "" : ` "${label}"`} was ${was}`];
  });
  const stay = from.length - rows.length;
  return `${listed(rows, ROWS)}${stay === 0 ? "" : `; ${stay === 1 ? "one row was" : `${stay} rows were`} in ${stay === 1 ? "its" : "their"} place already`}`;
}

/** The numbers of a column that counted its rows, 1, 2, 3, and went with them. */
function countedSaid(x: Sorted): string[] {
  const { first, from, cols } = x.rows;
  const was = sheetOf(x.before, x);
  if (was === undefined || from.length < 3) return [];
  for (let col = cols[0]; col <= cols[1]; col++) {
    if (x.op.by.some((k) => k.col === col)) continue;
    const values = from.map((_, k) => was.cells.get(first + k, col)?.input);
    const [one] = values;
    const start = one?.kind === "number" ? one.n : null;
    if (start === null || !values.every((v, k) => v?.kind === "number" && v.n === start + k)) continue;
    const range = formatA1({ top: first, bottom: first + from.length - 1, left: col, right: col }, null);
    return [`${range} counted ${start} to ${start + from.length - 1} down the rows, and each number went with its row: where it only counts them, write it anew`];
  }
  return [];
}

function staysSaid(x: Sorted, sheet: SheetModel): string[] {
  const { first, from, cols, running } = x.rows;
  const last = first + from.length - 1;
  const under = labelOf(x.after, sheet, last + 1, cols);
  const beside = sheet.cells
    .rowNumbers()
    .filter((r) => r >= first && r <= last)
    .flatMap((r) => sheet.cells.row(r).filter((c) => isFilled(c) && (c.at.col < cols[0] || c.at.col > cols[1])));
  return [
    ...(under === "" ? [] : [`row ${last + 1} "${under}" stays under them`]),
    ...running.map((col) => {
      const range = formatA1({ top: first, bottom: last, left: col, right: col }, null);
      return `${range} (${headingOf(x, sheet, col)}) reads the rows above each cell, so its formulas stay in place and are worked out again for the new order`;
    }),
    ...(beside.length === 0
      ? []
      : [`${listed(beside.map(at), 4)} beside the block ${beside.length === 1 ? "stays in its row" : "stay in their rows"}`]),
  ];
}

/** Two lists side by side that went as one, as each row goes whole across an empty column. */
function acrossSaid(x: Sorted, sheet: SheetModel): string[] {
  const { first, from, cols } = x.rows;
  const last = first + from.length - 1;
  const [head] = regionsOf(sheet, x.after).filter((r) => r.range.top <= first && r.range.bottom >= first);
  const filled = (col: number): boolean =>
    sheet.cells.rowNumbers().some((r) => {
      const c = r < (head?.range.top ?? first) || r > last ? undefined : sheet.cells.get(r, col);
      return c !== undefined && isFilled(c);
    });
  const gap = Array.from({ length: cols[1] - cols[0] + 1 }, (_, k) => cols[0] + k).find((col) => !filled(col));
  const [key] = x.op.by;
  if (gap === undefined || key === undefined) return [];
  const [left, right] = key.col < gap ? [cols[0], gap - 1] : [gap + 1, cols[1]];
  const by = `${columnLetters(key.col)}${key.descending ? " descending" : ""}`;
  return [
    `${columnLetters(cols[0])} to ${columnLetters(cols[1])} went as one, also across the empty column ${columnLetters(gap)}: where its two sides are lists of their own, undo and write \`sort ${formatA1({ top: first, bottom: last, left, right }, null)} by ${by}\``,
  ];
}

/** The lines on one sort but what stands elsewhere, the first naming it. */
function blockSaid(x: Sorted): string[] {
  const sheet = sheetOf(x.after, x);
  if (sheet === undefined) return [];
  const { first, from } = x.rows;
  const by = x.op.by.map((k) => {
    const cells = columnCells(x, sheet, k.col);
    return `${headingOf(x, sheet, k.col)}, ${wayOf(x, cells, k.descending)}`;
  });
  return [
    `${sheet.name} rows ${first} to ${first + from.length - 1} by ${by.join(", then ")}: ${movedSaid(x, sheet)}`,
    ...x.op.by.flatMap((k) => keyNotes(x, sheet, k.col, k.descending)),
    ...acrossSaid(x, sheet),
    ...staysSaid(x, sheet),
    ...countedSaid(x),
  ];
}

/** The lines of the receipt on a save's sorts, and what they changed outside the sorted rows. */
export function sortedSaid(xs: readonly Sorted[]): string[] {
  const elsewhere = xs.map(elsewhereSaid);
  return [
    ...xs.flatMap((x, k) => [...blockSaid(x), ...(elsewhere[k]?.said ?? [])]),
    ...valuesSaid(xs, new Set(elsewhere.flatMap((e) => [...e.cells]))),
  ];
}
