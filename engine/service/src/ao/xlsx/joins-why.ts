// Why a row a save typed under a list is none of its rows, and what the receipt says of it: a total of the list, a note
// or a heading, words where the list has figures, or rows another formula reads on their own.
import { isFilled } from "../../core/regions/index.ts";
import type { CellModel, SheetModel } from "../../core/sml/index.ts";
import { columnLetters, formatA1, type Area } from "@agentic-office/types";
import type { Joining, List } from "./joins.ts";
import type { Spans } from "./joins-spans.ts";

/** A total's label. "All" and the like begin the names of rows of a list as well. */
const TOTAL = /^(?:grand\s+|sub-?\s?)?totals?\b|^sum\b|^average\b/iu;

/** Why a row is none of the list's, where the receipt or the caller says more of it. */
export const TOTALS = "it totals them";
export const GAP = "gap";
export const UNDER_TOTAL = "under total";

/** Words that stand for a figure not there yet. */
const NONE_YET = /^(?:n\/?a|tb[acd]|none|nil|\?+|[-\u2013\u2014.]+)$/iu;

const cellsIn = (s: SheetModel, row: number, a: Area): CellModel[] =>
  s.cells.row(row).filter((c) => c.at.col >= a.left && c.at.col <= a.right && isFilled(c));

const wordsOf = (c: CellModel): string | null => {
  if (c.input.kind === "text") return c.input.s.trim();
  return c.formula !== null && c.cached?.kind === "text" ? c.cached.s.trim() : null;
};

/** Whether the row's first words in the list's columns say a total, with something beside them. */
export function labelsTotal(s: SheetModel, row: number, a: Area): boolean {
  const cells = cellsIn(s, row, a);
  const label = cells[0] === undefined ? null : wordsOf(cells[0]);
  return cells.length > 1 && label !== null && TOTAL.test(label);
}

const address = (c: CellModel): string => `${columnLetters(c.at.col)}${c.at.row}`;

/** Whether the cell totals rows of the list, which no formula of its own column right above it does. */
function totals(s: SheetModel, c: CellModel, a: Area): boolean {
  if (c.formula === null) return false;
  if (s.cells.get(c.at.row - 1, c.at.col)?.formula?.relative === c.formula.relative) return false;
  return c.formula.refs.some(
    (r) =>
      r.kind === "range" &&
      (r.sheet === null || r.sheet === s.key) &&
      r.range.top < r.range.bottom &&
      r.range.top <= a.bottom &&
      r.range.bottom >= a.top &&
      r.range.left <= a.right &&
      r.range.right >= a.left,
  );
}

/** Of the row's cells, those with words under a column whose last row holds a figure, and those with a figure there. */
function kinds(s: SheetModel, cells: readonly CellModel[], a: Area): { readonly words: CellModel[]; readonly figures: number } {
  const words: CellModel[] = [];
  let figures = 0;
  for (const c of cells) {
    const above = s.cells.get(a.bottom, c.at.col);
    if (!isFilled(above) || wordsOf(above) !== null) continue;
    const w = wordsOf(c);
    if (w === null) figures++;
    else if (!NONE_YET.test(w)) words.push(c);
  }
  return { words, figures };
}

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** Why the row is no row of the list; null when it reads as one more. */
export function whyNone(s: SheetModel, list: List, row: number, spans: Spans): string | null {
  const a = list.area;
  const cells = cellsIn(s, row, a);
  const [first] = cells;
  if (first === undefined) return "it is empty";
  if (labelsTotal(s, row, a) || cells.some((c) => totals(s, c, a))) return TOTALS;
  const within = (n: number, r: Area): boolean => n >= r.top && n <= r.bottom;
  const own = spans.under.find((r) => within(row, r.area) && !(r.at?.sheet === s.key && within(r.at.row, r.area)));
  if (own !== undefined) return `${own.by} reads ${formatA1(own.area, null)} on its own`;
  // A list's formula cells are the save's to fill, so a row is measured by the cells a person types.
  const typed = cellsIn(s, a.bottom, a).filter((c) => c.formula === null);
  const count = cells.filter((c) => c.formula === null).length;
  if (count * 2 < typed.length || wordsOf(first)?.endsWith(":") === true)
    return `it fills ${listed(cells.map(address))} alone`;
  const { words, figures } = kinds(s, cells, a);
  const [odd] = words;
  return odd !== undefined && words.length > figures
    ? `${address(odd)} holds words where the column holds figures`
    : null;
}

/** What a row past the list stays out of, in words, and whether that is several things; null when nothing named ends there. */
function ends(s: SheetModel, { table: name, area }: List, spans: Spans): readonly [string, boolean] | null {
  const table = s.tables.find((t) => t.name === name);
  const names = spans.names.map((n) => n.name);
  const all = [
    ...(table === undefined ? [] : [`the table ${table.name} (${formatA1({ ...table.range, bottom: area.bottom }, null)})`]),
    ...(names.length === 0 ? [] : [`the name${names.length === 1 ? "" : "s"} ${listed(names)}`]),
  ];
  return all.length === 0 ? null : [all.join(" and "), all.length > 1 || names.length > 1];
}

/**
 * The receipt's line for a row that stays outside of `list`, as the save leaves it; none where nothing but formulas ends
 * above it (left-out.ts).
 */
export function outsideSaid(s: SheetModel, list: List, spans: Spans, row: number, why: string): string[] {
  const what = ends(s, list, spans);
  if (what === null) return [];
  const { bottom } = list.area;
  const head = `${s.name} row ${row} is outside ${what[0]}`;
  const putIn = `: to put it in, write it as a \`+ |\` line under row ${bottom}'s`;
  if (why === GAP) return [`${head}, as row ${bottom + 1} above it is empty: to put it in, write it as row ${bottom + 1}`];
  if (why === UNDER_TOTAL) return [`${head}, as it stands under their total in row ${bottom + 1}${putIn}`];
  return [`${head}, which ${what[1] ? "end" : "ends"} in row ${bottom}, as ${why}${why === TOTALS ? "" : putIn}`];
}

/** The formulas put in the cells the rows left empty. */
export function filledSaid(s: SheetModel, fills: Joining["fills"]): string[] {
  const parts = fills.map(({ area, formula }) => {
    const one = area.top === area.bottom;
    return `${formatA1(area, s.name)} ${one ? "takes" : "take"} the formula of the column, ${one ? "" : "from "}=${formula}`;
  });
  return parts.length === 0 ? [] : [parts.join("; ")];
}

/** The names that end at the list's last row and start elsewhere, which rows that join the list do not grow. */
export function keptSaid(s: SheetModel, spans: Spans, row: number, count: number): string[] {
  const names = spans.names.filter((n) => !n.exact).map((n) => `${n.name} (${formatA1(n.area, null)})`);
  if (names.length === 0) return [];
  const rows = count === 1 ? `row ${row}` : `rows ${row} to ${row + count - 1}`;
  return [
    `${s.name} ${rows} ${count === 1 ? "is" : "are"} outside the name${names.length === 1 ? "" : "s"} ${listed(names)}, over a part of the list`,
  ];
}
