// What stands outside a sorted block and names some of its rows: a formula, a name, a chart or a rule. It stays as it
// was, as Excel leaves it, and reads the rows that stand there now, so the receipt says how to follow the old ones.
// And each value outside the block that is another than before, for whatever reason.
import { columnLetters, formatA1, quoteSheet, type SheetKey } from "@agentic-office/types";
import { shownFormula } from "../../core/formula/index.ts";
import { shownText } from "../../core/regions/index.ts";
import { following, readOf, refsIn, type Read, type Rows } from "../../core/sheet-ops/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { labelOf, listed, sheetOf, type Sorted } from "./sorted.ts";

const LISTED = 6;

function boxOf(x: Sorted, sheet: SheetModel): Rows {
  const { first, from, cols } = x.rows;
  return { sheet, top: first, bottom: first + from.length - 1, left: cols[0], right: cols[1] };
}

/** The reads of a formula that name some of the rows, not all of them, but those of a column that stayed. */
function partial(stored: string, box: Rows, host: SheetKey, x: Sorted): Read[] {
  return refsIn(stored)
    .flatMap((k) => readOf(k, box, host) ?? [])
    .filter((r) => (r.first > box.top || r.last < box.bottom) && !(r.left === r.right && x.rows.running.includes(r.left)));
}

/** The row a row of the block went to. */
const goesTo = (x: Sorted, row: number): number => {
  const k = x.rows.from.indexOf(row);
  return k < 0 ? row : x.rows.first + k;
};

/**
 * What a formula that names some of the rows reads now: `now`, the formula that follows the rows it named, or null
 * where it reads a run of them; null for one whose rows did not move.
 */
function followed(
  x: Sorted,
  sheet: SheetModel,
  stored: string,
  host: SheetKey,
): { readonly read: string; readonly now: string | null; readonly many: boolean } | null {
  const box = boxOf(x, sheet);
  const reads = partial(stored, box, host, x);
  const wide = reads.find((r) => r.first !== r.last);
  if (wide !== undefined) {
    const [a, b] = [Math.max(wide.first, box.top), Math.min(wide.last, box.bottom)];
    return { read: `reads rows ${a} to ${b}, some of the sorted ones, whichever stand there now`, now: null, many: true };
  }
  const now = following(stored, box, host, (row, r) =>
    r.left === r.right && x.rows.running.includes(r.left) ? null : goesTo(x, row),
  );
  if (reads.length === 0 || now === stored) return null;
  const rows = [...new Set(reads.map((r) => r.first))].filter((row) => goesTo(x, row) !== row);
  const went = rows.map((row) => {
    const label = labelOf(x.after, sheet, goesTo(x, row), x.rows.cols);
    return `row ${row}${label === "" ? "" : ` "${label}"`}, now row ${goesTo(x, row)}`;
  });
  return { read: `read ${listed(went, 3)}`, now: shownFormula(now), many: rows.length > 1 };
}

/** Where a cell is, for a reader of the whole book. */
const placeOf = (s: SheetModel, c: CellModel): string => `${quoteSheet(s.name)}!${columnLetters(c.at.col)}${c.at.row}`;

const outside = (x: Sorted, s: SheetModel, c: CellModel): boolean => {
  const { first, from, cols } = x.rows;
  const inRows = c.at.row >= first && c.at.row < first + from.length;
  return s.key !== x.op.sheet || !inRows || c.at.col < cols[0] || c.at.col > cols[1];
};

const shownIn = (m: WorkbookModel, c: CellModel | undefined): string => (c === undefined ? "" : shownText(c, m).shown);

/** "1,180 → 1,260", what a cell showed and what it shows now; null where that is the same. */
function changed(x: Sorted, s: SheetModel, c: CellModel): string | null {
  const was = x.before.sheets.find((b) => b.key === s.key)?.cells.get(c.at.row, c.at.col);
  const [a, b] = [shownIn(x.before, was), shownIn(x.after, c)];
  return a === b ? null : `${a === "" ? "no value" : a} → ${b === "" ? "no value" : b}`;
}

function formulasSaid(x: Sorted, sheet: SheetModel): { readonly said: string[]; readonly cells: ReadonlySet<string> } {
  const said: string[] = [];
  const cells = new Set<string>();
  for (const s of x.after.sheets)
    for (const r of s.cells.rowNumbers())
      for (const c of s.cells.row(r)) {
        const stored = c.formula?.stored;
        if (stored === undefined || !outside(x, s, c)) continue;
        const f = followed(x, sheet, stored, s.key);
        if (f === null) continue;
        cells.add(placeOf(s, c));
        const how = f.now === null ? "" : `: write =${f.now} to follow ${f.many ? "them" : "it"}`;
        const value = changed(x, s, c);
        said.push(`${placeOf(s, c)} =${shownFormula(stored)}${value === null ? "" : ` (${value})`} ${f.read}${how}`);
      }
  return { said, cells };
}

function namesSaid(x: Sorted, sheet: SheetModel): string[] {
  const nowhere = -1 as unknown as SheetKey;
  return x.after.names.flatMap((n) => {
    const f = n.builtin === null ? followed(x, sheet, n.formula, nowhere) : null;
    if (f === null) return [];
    const how = f.now === null ? "" : `: ao writes no name, so a formula that is to follow ${f.many ? "them" : "it"} reads =${f.now}`;
    return [`the name ${n.name}, =${n.formula}, ${f.read}${how}`];
  });
}

function chartsSaid(x: Sorted, sheet: SheetModel): string[] {
  const box = boxOf(x, sheet);
  return x.after.sheets.flatMap((s) =>
    s.charts.flatMap((c) => {
      const drawn = c.series
        .flatMap((k) => [k.values, k.categories, k.name])
        .filter((f): f is string => f !== null && f.includes("!"));
      if (!drawn.some((f) => refsIn(f).some((k) => readOf(k, box, s.key) !== null))) return [];
      const [one] = drawn.flatMap((f) => partial(f, box, s.key, x));
      const chart = `chart ${c.n} on ${s.name}${c.title === null ? "" : ` "${c.title}"`} draws`;
      if (one === undefined) return [`${chart} them in their new order`];
      const rows = one.first === one.last ? `row ${one.first}` : `rows ${Math.max(one.first, box.top)} to ${Math.min(one.last, box.bottom)}`;
      return [`${chart} ${rows}, whichever stand there now`];
    }),
  );
}

/** The rules that hold on some of the rows, which stay on those rows as Excel leaves them. */
function rulesSaid(x: Sorted, sheet: SheetModel): string[] {
  const box = boxOf(x, sheet);
  const some = (r: { top: number; bottom: number; left: number; right: number }): boolean =>
    r.left <= box.right && r.right >= box.left && r.top <= box.bottom && r.bottom >= box.top && (r.top > box.top || r.bottom < box.bottom);
  const rules = [
    ...sheet.conditional.map((c) => ({ at: c.at, what: `the colour rule ${c.summary}` })),
    ...sheet.validations.map((v) => ({ at: v.at, what: "the list or limit" })),
  ];
  return rules.flatMap(({ at, what }) => {
    // One rule on a run of cells each names its own rows, and stands on all of them together.
    const rows = new Set(at.flatMap((r) => Array.from({ length: Math.min(r.bottom, box.bottom) - Math.max(r.top, box.top) + 1 }, (_, k) => Math.max(r.top, box.top) + k)));
    const part = at.filter(some);
    if (part.length === 0 || rows.size === box.bottom - box.top + 1) return [];
    return [`${what} on ${listed(part.map((r) => formatA1(r, null)), 3)} stays on those cells, whichever row stands there now`];
  });
}

/** The other cells whose value the new order of a save's sorted blocks changed, but `named`. */
export function valuesSaid(xs: readonly Sorted[], named: ReadonlySet<string>): string[] {
  const [one] = xs;
  const out: string[] = [];
  for (const s of one?.after.sheets ?? [])
    for (const r of s.cells.rowNumbers())
      for (const c of s.cells.row(r)) {
        if (one === undefined || c.formula === null || named.has(placeOf(s, c)) || !xs.every((x) => outside(x, s, c))) continue;
        const value = changed(one, s, c);
        if (value !== null) out.push(`${placeOf(s, c)} ${value}`);
      }
  return out.length === 0 ? [] : [`other cells the new order changed: ${listed(out, LISTED)}`];
}

/** What elsewhere names some of the rows, and the formula cells among it. */
export function elsewhereSaid(x: Sorted): { readonly said: readonly string[]; readonly cells: ReadonlySet<string> } {
  const sheet = sheetOf(x.after, x);
  if (sheet === undefined) return { said: [], cells: new Set() };
  const formulas = formulasSaid(x, sheet);
  const more = formulas.said.length - LISTED;
  const said = [
    ...formulas.said.slice(0, LISTED),
    ...(more > 0 ? [`${more} more formulas elsewhere name rows of the block one by one, and read what stands there now`] : []),
    ...namesSaid(x, sheet),
    ...chartsSaid(x, sheet),
    ...rulesSaid(x, sheet),
  ];
  return { said, cells: formulas.cells };
}
