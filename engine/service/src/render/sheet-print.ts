// How a workbook's sheets sit on their printed pages: a sheet printed so small
// its text is hard to read, measured from the drawn type against the cells' own size; and a page that holds one row,
// or one column, of a sheet whose other cells print elsewhere. A row or column is named only when its cells alone
// account for every word the page shows.
import type { LayoutNote } from "@agentic-office/contracts/render";
import type { DrawnLine } from "./facts.ts";

/** A sheet printed below this share of its size is noted: 11 pt text prints under 8 pt. */
export const SMALL_SCALE = 0.7;
/** Lines whose baselines are this close, in points, are one row of the sheet. */
const SAME_ROW = 2;

/** A cell that prints, by the keys its drawn words may take (wordKeys). */
export interface PrintedCell {
  readonly row: number;
  readonly col: number;
  readonly keys: readonly string[];
}

/** One printing sheet and its pages. */
export interface SheetPages {
  readonly name: string;
  /** Its cells' most common font size, in points. */
  readonly fontSize: number;
  /** It is set to fit one page wide. */
  readonly fitWidth: boolean;
  readonly cells: readonly PrintedCell[];
  /** Its pages in order, each with its body lines. */
  readonly pages: readonly { readonly page: number; readonly lines: readonly DrawnLine[] }[];
}

/** A word as cells are matched by: its digits when it has any, since a number prints in its cell's format. */
export const wordKey = (word: string): string =>
  /\d/u.test(word) ? word.replace(/\D/gu, "") : word.normalize("NFKC").toLowerCase();

/** The keys a number's printed forms may take: up to three decimals, or a percentage with up to two. */
export function numberKeys(n: number): string[] {
  const a = Math.abs(n);
  const forms = [0, 1, 2, 3].map((d) => a.toFixed(d));
  const pct = [0, 1, 2].map((d) => (a * 100).toFixed(d));
  return [...new Set([...forms, ...pct].map(wordKey))];
}

const words = (lines: readonly DrawnLine[]): string[] =>
  lines.flatMap((l) => l.text.split(/\s+/u)).filter((w) => w !== "");

/** The size most of the text is drawn at, by characters. */
function drawnSize(lines: readonly DrawnLine[]): number | null {
  const by = new Map<number, number>();
  for (const l of lines) {
    const size = Math.round(l.size * 10) / 10;
    by.set(size, (by.get(size) ?? 0) + l.text.length);
  }
  return [...by].sort((a, b) => b[1] - a[1])[0]?.[0] ?? null;
}

const points = (n: number): string => `${Math.round(n * 10) / 10} pt`;

function scaleNote(s: SheetPages): LayoutNote[] {
  // Only lines of the cells' own words: a chart's labels are drawn at the chart's sizes.
  const keys = new Set(s.cells.flatMap((c) => c.keys));
  const cellText = s.pages
    .flatMap((p) => p.lines)
    .filter((l) => words([l]).every((w) => keys.has(wordKey(w))));
  const drawn = drawnSize(cellText);
  const first = s.pages[0]?.page;
  if (drawn === null || first === undefined || s.fontSize <= 0) return [];
  const scale = drawn / s.fontSize;
  if (scale >= SMALL_SCALE) return [];
  const how = s.fitWidth ? "fits one page wide" : "prints";
  return [
    {
      kind: "small_scale",
      page: first,
      text: `sheet ${JSON.stringify(s.name)} ${how} at about ${Math.round(scale * 100)}% scale: its ${points(s.fontSize)} text prints at ${points(drawn)}`,
    },
  ];
}

/** The one line (row or column) whose cells hold a key for every word, or null when none or several do. */
function onlyLine(
  cells: readonly PrintedCell[],
  by: "row" | "col",
  shown: readonly string[],
): number | null {
  const keys = new Map<number, Set<string>>();
  for (const c of cells) {
    const set = keys.get(c[by]) ?? new Set<string>();
    for (const k of c.keys) set.add(k);
    keys.set(c[by], set);
  }
  const wanted = shown.map(wordKey);
  const fits = [...keys].filter(([, set]) => wanted.every((k) => set.has(k))).map(([n]) => n);
  return fits.length === 1 ? (fits[0] ?? null) : null;
}

const columnName = (n: number): string => {
  let s = "";
  for (let k = n; k > 0; k = Math.floor((k - 1) / 26))
    s = String.fromCharCode(65 + ((k - 1) % 26)) + s;
  return s;
};

const oneRow = (lines: readonly DrawnLine[]): boolean =>
  lines.length > 0 &&
  Math.max(...lines.map((l) => l.base)) - Math.min(...lines.map((l) => l.base)) <= SAME_ROW;

/** Every line on a baseline of its own: one cell a row. */
const oneCellRows = (lines: readonly DrawnLine[]): boolean =>
  lines.every((a, i) => lines.every((b, j) => i === j || Math.abs(a.base - b.base) > SAME_ROW));

/** The column a page holds alone, when a row it shows has cells printed elsewhere; else null. */
function strayColumn(s: SheetPages, lines: readonly DrawnLine[]): number | null {
  if (lines.length < 2 || !oneCellRows(lines)) return null;
  const col = onlyLine(s.cells, "col", words(lines));
  if (col === null) return null;
  const mine = s.cells.filter((c) => c.col === col);
  const rows = new Set(
    lines.flatMap((l) => {
      const keys = words([l]).map(wordKey);
      const at = mine.filter((c) => keys.every((k) => c.keys.includes(k)));
      return at.length === 1 ? [at[0]?.row ?? 0] : [];
    }),
  );
  return s.cells.some((c) => c.col !== col && rows.has(c.row)) ? col : null;
}

/** Pages in a row that each hold the same column alone, as one run each. */
function columnRuns(
  found: readonly { readonly page: number; readonly col: number }[],
): { first: number; last: number; col: number }[] {
  const runs: { first: number; last: number; col: number }[] = [];
  for (const f of found) {
    const run = runs.at(-1);
    if (run !== undefined && run.col === f.col && run.last + 1 === f.page) run.last = f.page;
    else runs.push({ first: f.page, last: f.page, col: f.col });
  }
  return runs;
}

function strayNotes(s: SheetPages): LayoutNote[] {
  if (s.pages.length < 2) return [];
  const sheet = JSON.stringify(s.name);
  const rows: LayoutNote[] = [];
  const cols: { page: number; col: number }[] = [];
  for (const { page, lines } of s.pages) {
    // Words no single row's cells hold are not a row's: a fragment, or a drawing's text.
    const row = oneRow(lines) ? onlyLine(s.cells, "row", words(lines)) : null;
    if (row !== null)
      rows.push({
        kind: "stray_row",
        page,
        text: `page ${page} of sheet ${sheet} holds one row alone, row ${row}`,
      });
    const col = row === null ? strayColumn(s, lines) : null;
    if (col !== null) cols.push({ page, col });
  }
  const columns = columnRuns(cols).map(({ first, last, col }): LayoutNote => {
    const where =
      first === last
        ? `page ${first} of sheet ${sheet} holds`
        : `pages ${first} to ${last} of sheet ${sheet} each hold`;
    return {
      kind: "stray_column",
      page: first,
      text: `${where} one column alone, column ${columnName(col)}, apart from the rest of its rows`,
    };
  });
  return [...rows, ...columns].sort((a, b) => (a.page ?? 0) - (b.page ?? 0));
}

export function printNotes(sheets: readonly SheetPages[]): LayoutNote[] {
  return sheets.flatMap((s) => [...scaleNote(s), ...strayNotes(s)]);
}
