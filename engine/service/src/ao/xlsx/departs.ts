// The receipt's line of cells a save left unlike the rest of their column, with, for cells whose look is their own,
// the format.md line that gives them their column's look. A long sheet's format.md folds its ranges, so "G1023 has
// the look …" alone does not lead to the line to write. A look a look line of the save gave is what it asked for, as
// is the formula a range line of the save gave its cells: naming it, or the line that takes it off, would invite
// undoing it. So would naming a look the cell had before the save (looks-kept.ts), as a total's bold. Text in a row the
// folder names a block's header row is that block's header, whatever column it heads, and a count among amounts is no
// amount.
import { departuresAt, formOf, givesPlain } from "../../core/sheet-ops/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters, formatA1, parseA1, type Area, type CellAt, type XfIndex } from "@agentic-office/types";
import { blocksOf, type Block } from "./blocks.ts";
import type { LooksKept } from "./looks-kept.ts";
import { partTotals } from "./part-totals.ts";

/** Departures named one by one; past this many the rest are counted. */
const NAMED = 8;
/** Rows either side of a cell searched for its column's look. */
const NEAR = 50;

const LOOK = /^(.+)!([A-Z]+)(\d+) is (S\d+)$/u;
const HOLDS = /^(.+)!([A-Z]+)(\d+) holds =/u;
const AT = /^(.+)!([A-Z]+\d+)[: ]/u;
const TEXT = /^(.+)!([A-Z]+)(\d+) holds the text "/u;
const unquoteSheet = (s: string): string =>
  s.startsWith("'") && s.endsWith("'") ? s.slice(1, -1).replaceAll("''", "'") : s;
/** A departure's cell, as its sheet's name and address. */
const cellOf = (d: string): string => {
  const m = AT.exec(d);
  return m === null ? "" : `${m[1] ?? ""}!${m[2] ?? ""}`;
};
/** A departure's cell and kind: a look's class id is left out, as each draft of a session numbers classes its own way. */
const kindOf = (d: string): string => d.replace(/ is S\d+$/u, " is S");

/**
 * The departures the calls named that the saved workbook still holds, in its own words. A call names a look by the
 * session's class ids, which a fresh read of the saved file numbers otherwise: read through it, they would name looks
 * the cells do not have.
 */
function stillTrue(model: WorkbookModel, departs: readonly string[]): string[] {
  const cells = departs.flatMap((d): CellAt[] => {
    const m = AT.exec(d);
    const p = m === null ? null : parseA1(m[2] ?? "");
    const s =
      m === null ? undefined : model.sheets.find((x) => x.name === unquoteSheet(m[1] ?? ""));
    return s === undefined || p?.ok !== true
      ? []
      : [{ sheet: s.key, row: p.range.top, col: p.range.left }];
  });
  const named = new Set(departs.map(kindOf));
  return [...departuresAt(model, cells)].filter((d) => named.has(kindOf(d)));
}

/** The nearest cell of the column, other than `rows`, holding the look most cells near it share; null for none. */
function columnLook(
  model: WorkbookModel,
  s: SheetModel,
  col: number,
  rows: readonly number[],
): string | null {
  const skip = new Set(rows);
  const [top, bottom] = [Math.min(...rows), Math.max(...rows)];
  const count = new Map<string, number>();
  const near: { row: number; id: string }[] = [];
  for (let row = Math.max(1, top - NEAR); row <= bottom + NEAR; row++) {
    const c = s.cells.get(row, col);
    if (c === undefined || skip.has(row) || c.input.kind === "empty") continue;
    const id = String(model.styles.classOf(c.xf)?.id ?? "");
    count.set(id, (count.get(id) ?? 0) + 1);
    near.push({ row, id });
  }
  const most = [...count].toSorted((a, b) => b[1] - a[1])[0]?.[0];
  const pick = near
    .filter((x) => x.id === most)
    .toSorted((a, b) => Math.abs(a.row - top) - Math.abs(b.row - top))[0];
  return pick === undefined ? null : `${columnLetters(col)}${pick.row}`;
}

/** Rows in a row, as the first and last of each run. */
function runsOf(rows: readonly number[]): [number, number][] {
  const out: [number, number][] = [];
  for (const row of rows.toSorted((a, b) => a - b)) {
    const last = out.at(-1);
    if (last !== undefined && last[1] + 1 === row) last[1] = row;
    else out.push([row, row]);
  }
  return out;
}

/** "write `G1023:G1026: like G1022` in format.md" for each run of one column's cells of one look of their own. */
function likeLines(model: WorkbookModel, departs: readonly string[]): string[] {
  const runs = new Map<string, { sheet: string; col: number; rows: number[] }>();
  for (const d of departs) {
    const m = LOOK.exec(d);
    const p = m === null ? null : parseA1(`${m[2]}${m[3]}`);
    if (m === null || p?.ok !== true) continue;
    const key = `${m[1]}|${m[2]}|${m[4]}`;
    const run = runs.get(key) ?? { sheet: unquoteSheet(m[1] ?? ""), col: p.range.left, rows: [] };
    run.rows.push(p.range.top);
    runs.set(key, run);
  }
  return [...runs.values()].flatMap((r) => {
    const s = model.sheets.find((x) => x.name === r.sheet);
    const like = s === undefined ? null : columnLook(model, s, r.col, r.rows);
    if (like === null) return [];
    // The cells between two runs have another look, a total's or a heading's, and keep it.
    return runsOf(r.rows).map(([top, bottom]) => {
      const area = formatA1({ top, left: r.col, bottom, right: r.col }, null);
      return `\`${area}: like ${like}\` under ## ${r.sheet}`;
    });
  });
}

type Areas = readonly { readonly sheet: string; readonly area: Area }[];
/** The cells the save's look lines gave their looks, its range lines their formulas, and those that kept their look. */
export interface Asked {
  readonly looks: Areas;
  readonly fills: Areas;
  readonly kept: LooksKept;
}

/**
 * Whether a departure is what a line of the save asked for, the look of a cell inside a range a look line of the save
 * gave its look, or the formula of a cell inside a range a range line of the save filled; or a look the cell had before.
 */
function asked(d: string, looked: Asked): boolean {
  if (inside(d, LOOK, looked.looks) || inside(d, HOLDS, looked.fills)) return true;
  const m = LOOK.exec(d);
  const p = m === null ? null : parseA1(`${m[2]}${m[3]}`);
  return p?.ok === true && looked.kept(unquoteSheet(m?.[1] ?? ""), p.range.top, p.range.left);
}

/** Whether the departure, read by `re`, is of a cell inside one of `areas`. */
function inside(d: string, re: RegExp, areas: Areas): boolean {
  const m = re.exec(d);
  const p = m === null ? null : parseA1(`${m[2]}${m[3]}`);
  if (m === null || p?.ok !== true) return false;
  const [sheet, { top: row, left: col }] = [unquoteSheet(m[1] ?? ""), p.range];
  return areas.some(
    ({ area: a, ...l }) =>
      l.sheet === sheet && row >= a.top && row <= a.bottom && col >= a.left && col <= a.right,
  );
}

/**
 * Whether a departure is the look of a plain number a formula gives among amounts, dates or times: the days between
 * two dates, or the share of one amount in another. The column's look would show 35 days as 1900-02-04.
 */
function plainResult(model: WorkbookModel, d: string): boolean {
  const m = LOOK.exec(d);
  const p = m === null ? null : parseA1(`${m[2]}${m[3]}`);
  const s = model.sheets.find((x) => x.name === unquoteSheet(m?.[1] ?? ""));
  if (s === undefined || p?.ok !== true) return false;
  const { top: row, left: col } = p.range;
  const codeAt = (r: number, c: number): string =>
    model.styles.xf(s.cells.get(r, c)?.xf ?? (0 as XfIndex))?.code ?? "General";
  if (s.cells.get(row, col)?.formula == null || codeAt(row, col) !== "General") return false;
  const like = parseA1(columnLook(model, s, col, [row]) ?? "");
  const kind = like.ok ? formOf(codeAt(like.range.top, col))?.kind : undefined;
  return (
    (kind === "unit" || kind === "date" || kind === "time") &&
    givesPlain(model, { sheet: s.key, row, col })
  );
}

/** Whether a departure is text in a header row of a block of its sheet, as the folder lays the sheet out. */
function headerText(model: WorkbookModel): (d: string) => boolean {
  const blocks = new Map<string, readonly Block[]>();
  return (d) => {
    const m = TEXT.exec(d);
    const p = m === null ? null : parseA1(`${m[2]}${m[3]}`);
    const name = unquoteSheet(m?.[1] ?? "");
    const s = model.sheets.find((x) => x.name === name);
    if (m === null || s === undefined || p?.ok !== true) return false;
    const { top: row, left: col } = p.range;
    const known = blocks.get(name) ?? blocksOf(s, model);
    blocks.set(name, known);
    return known.some((b) => b.header === row && col >= b.left && col <= b.right);
  };
}

/**
 * The line of cells unlike the rest of their column in the saved workbook `model`, of those the calls named, and the
 * look lines that make them alike; none for none. The look of a cell in `looked.looks`, which a look line of the save
 * gave it, the formula of a cell in `looked.fills`, which a range line of the save gave it, and a look `looked.kept`
 * finds the cell had before are not named. A total over part of its rows has a line of its own.
 */
export function departedLines(
  model: WorkbookModel,
  called: readonly string[],
  looked: Asked,
): string[] {
  const all = called.length === 0 ? [] : stillTrue(model, called);
  const header = headerText(model);
  const { rest: departs, said } = partTotals(
    model,
    all.filter((d) => !asked(d, looked) && !header(d) && !plainResult(model, d)),
  );
  if (departs.length === 0) return said;
  // A cell unlike its column two ways, a typed text in a formula column of numbers, is named once, by the first.
  const once = departs.filter((d, k) => departs.findIndex((x) => cellOf(x) === cellOf(d)) === k);
  const named = `${once.slice(0, NAMED).join("; ")}${once.length > NAMED ? ` and ${once.length - NAMED} more` : ""}`;
  const likes = likeLines(model, departs);
  const fix =
    likes.length === 0
      ? ""
      : `; to give them their column's look, write in format.md ${likes.join(", ")}`;
  return [
    `unlike the rest of their column now (a value, formula or look of their own): ${named}${fix}`,
    ...said,
  ];
}
