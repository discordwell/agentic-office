// How a table of a PDF's page looks, once its words are in their rows and columns: each cell's words and fill, how its
// lines stand in their column, its first row its header row where it is set apart, its rules down the table dark, light
// or none, and its columns' widths and the room beside their words (widths.ts).
import type { Drawn, PageModel, TextLine, TextSpan } from "../../core/pdf/read/index.ts";
import type { RawTable } from "../book-from-pdf/raw.ts";
import { acrossOf, lineRowHeight, type Row, type Word } from "./rows.ts";
import { mainFace, partsOf, partTokens } from "./text.ts";
import type { CellAlign, Face, TableCell, TableLook } from "./types.ts";
import { alignOf, cellAlign, tableWidths, type Span } from "./widths.ts";

/** A table read as a grid: its rows of cells and its look, and where each column stands. */
export interface Grid {
  readonly look: TableLook;
  readonly columns: readonly Span[];
  /** Its cells, where they were read before its look (cell-grid.ts). */
  readonly cells: RawTable | null;
}

/** A fill's colour, six upper-case hex digits; null for white, as the paper is. */
const colourOf = (f: Drawn): string | null => {
  const hex = f.color.replace(/^#/u, "").toUpperCase();
  return hex === "FFFFFF" ? null : hex;
};

/** The colour of the smallest fill under a point, but white; null for none. */
function fillAt(fills: readonly Drawn[], x: number, y: number): string | null {
  const under = fills.filter((f) => f.x0 <= x && x <= f.x1 && f.top <= y && y <= f.bottom);
  const area = (f: Drawn): number => (f.x1 - f.x0) * (f.bottom - f.top);
  const [best] = under.sort((a, b) => area(a) - area(b));
  return best === undefined ? null : colourOf(best);
}

/** Whether a cell's words are all bold: it holds words, each marked bold. */
const bold = (c: TableCell): boolean =>
  c.text.some((t) => t.t === "text" && t.text.trim() !== "") &&
  c.text.every((t) => t.t !== "text" || t.text.trim() === "" || t.marks.includes("b"));

/** Whether a table's first row is set apart as its head: all bold, or filled, where the row under it is not so. */
function headed(rows: readonly (readonly TableCell[])[]): boolean {
  const [head, next] = rows;
  if (head === undefined || next === undefined) return false;
  const boldRow = (r: readonly TableCell[]): boolean => r.some(bold) && r.every((c) => bold(c) || c.text.length === 0);
  const fillOf = (r: readonly TableCell[]): string => r.map((c) => c.fill ?? "").join();
  return (boldRow(head) && !boldRow(next)) || (head.some((c) => c.fill !== null) && fillOf(head) !== fillOf(next));
}

/** A table's words in their rows and columns. */
export interface Reading {
  /** Its rows, each its lines. */
  readonly groups: readonly (readonly Row[])[];
  readonly columns: readonly Span[];
  /** The columns are the room between the rules the page draws down the table. */
  readonly ruled: boolean;
  /** The rules it draws down some of its columns, or round them all. */
  readonly rules: readonly number[];
  /** The column of each word. */
  readonly at: ReadonlyMap<Word, number>;
  /** How many columns the cell of a word takes from there on, for a word of one that takes several. */
  readonly wide: ReadonlyMap<Word, number>;
  /** Its columns' lines on all of its pages; null for a table of one page. */
  readonly lines: readonly (readonly Span[])[] | null;
}

/** What a line's words in column `j` span, or those there of a cell over several; none where it has none there. */
function spanAt(r: Row, j: number, { at, wide }: Pick<Reading, "at" | "wide">, over = false): Span[] {
  const mine = r.words.filter((w) => at.get(w) === j && wide.has(w) === over);
  return mine.length === 0 ? [] : [{ x0: Math.min(...mine.map((w) => w.x0)), x1: Math.max(...mine.map((w) => w.x1)) }];
}

/** The lines of each column's words, without those of cells over several columns. */
export const columnLines = (rows: readonly Row[], cols: number, reading: Pick<Reading, "at" | "wide">): Span[][] =>
  Array.from({ length: cols }, (_, j) => rows.flatMap((r) => spanAt(r, j, reading)));

/** The fills of a page that show on its paper. */
export const shadedOn = (page: Pick<PageModel, "fills">): Drawn[] => page.fills.filter((f) => colourOf(f) !== null);

/** The table as its page draws it, its cells' words marked bold or italic against `own`, the body text's face. */
export function gridIn(
  { groups, columns, ruled, rules, lines: over, ...reading }: Reading,
  page: Pick<PageModel, "strokes" | "fills">,
  own: Face,
  face: (s: TextSpan) => Face,
): Grid {
  const rows = groups.flat();
  const { at, wide } = reading;
  const byLine = over ?? columnLines(rows, columns.length, reading);
  const boxes = byLine.map((ls) => ({ x0: Math.min(...ls.map((l) => l.x0)), x1: Math.max(...ls.map((l) => l.x1)) }));
  const stands = byLine.map(alignOf);
  const alignAt = (group: readonly Row[], j: number): CellAlign => {
    const merged = group.flatMap((r) => spanAt(r, j, reading, true));
    if (merged.length === 0) return cellAlign(group.flatMap((r) => spanAt(r, j, reading)), boxes[j] as Span, stands[j] ?? "left");
    const to = j + Math.max(...group.flatMap((r) => r.words.map((w) => (at.get(w) === j ? (wide.get(w) ?? 1) : 1)))) - 1;
    return cellAlign(merged, { x0: boxes[j]?.x0 ?? 0, x1: boxes[to]?.x1 ?? 0 }, "centre");
  };
  const cells = groups.map((group) => {
    const y = (Math.min(...group.map((r) => r.top)) + Math.max(...group.map((r) => r.bottom))) / 2;
    return columns.map(
      (c, j): TableCell => ({
        text: partTokens(partsOf(group.flatMap((r) => r.words.filter((w) => at.get(w) === j))), own, face),
        fill: fillAt(page.fills, (c.x0 + c.x1) / 2, y),
        align: alignAt(group, j),
      }),
    );
  });
  // The columns' words on each line and the sides of the fills drawn over the table set its widths.
  const [top, bottom] = [Math.min(...rows.map((r) => r.top)), Math.max(...rows.map((r) => r.bottom))];
  const sides = shadedOn(page)
    .filter((f) => f.bottom > top && f.top < bottom)
    .flatMap((f) => [f.x0, f.x1]);
  const frame = rules.length < 2 ? null : { x0: rules[0] ?? 0, x1: rules.at(-1) ?? 0 };
  const { widths, gutter } = tableWidths(byLine, ruled ? columns : null, [...sides, ...rules], frame);
  const downs = page.strokes.filter(
    (s) => s.x1 - s.x0 <= 3 && s.bottom > top && s.top < bottom && s.x0 >= (frame ?? columns[0] ?? { x0: 0 }).x0 - 1,
  );
  const lines = !ruled && frame === null ? "none" : darkest(downs) ? "dark" : "light";
  const height = lineRowHeight(groups, acrossOf(page.strokes, shadedOn(page), columns));
  const words = mainFace([...new Set(rows.flatMap((r) => r.words.map((w) => w.line)))], face);
  return { look: { rows: cells, header: headed(cells), widths, gutter, lines, height, face: words }, columns, cells: null };
}

/** Whether rules are drawn dark: their commonest colour darker than a mid grey (#909090). */
function darkest(rules: readonly Drawn[]): boolean {
  const counts = new Map<string, number>();
  for (const r of rules) counts.set(r.color, (counts.get(r.color) ?? 0) + 1);
  const [color = "#000000"] = [...counts].sort((a, b) => b[1] - a[1])[0] ?? [];
  const rgb = [1, 3, 5].map((k) => Number.parseInt(color.slice(k, k + 2), 16) || 0);
  return rgb.reduce((a, b) => a + b, 0) / 3 < 0x90;
}

/** A row's words, their marks left out. */
const rowWords = (r: readonly TableCell[]): string =>
  r.map((c) => c.text.map((t) => (t.t === "text" ? t.text : "")).join("").trim()).join("|");

/** Whether `next` starts with the first row of `table`, as a head row a PDF repeats on each page does. */
export function repeatsHead(table: Grid | null, next: Grid): boolean {
  const [head, first] = [table?.look.rows[0], next.look.rows[0]];
  return head !== undefined && first !== undefined && rowWords(head) === rowWords(first);
}

/**
 * The table `table` with the rows of `next`, which starts the page after it, as one: where they have as many columns,
 * each over the other's, or where `next` starts with `table`'s first row, which the PDF repeats as the head row of each
 * page and which is left out, `table`'s first row then its head row. Null where `next` is another table.
 */
export function goneOn(table: Grid, next: Grid): Grid | null {
  if (table.columns.length !== next.columns.length) return null;
  const [, ...rest] = next.look.rows;
  const repeated = repeatsHead(table, next);
  const over = table.columns.every((c, j) => {
    const o = next.columns[j];
    return o !== undefined && Math.min(c.x1, o.x1) > Math.max(c.x0, o.x0);
  });
  if (!repeated && !over) return null;
  const rows = [...table.look.rows, ...(repeated ? rest : next.look.rows)];
  return { ...table, look: { ...table.look, rows, header: table.look.header || repeated } };
}
