// Two tables compared: their rows and columns paired by the ids PowerPoint gives them where both have them, else by
// their words, then the cells both have, their words and looks, and the widths and heights.
import { align, bagOf, similarity, type Item } from "../compare/align.ts";
import { plainText } from "../pieces/text.ts";
import type { PieceModel, SlideModel } from "../pml/index.ts";
import { A, attr, descendants, kid, kids } from "../pml/xml.ts";
import type { Ctx, PropDiff, Properties, SideCtx } from "./ctx.ts";
import { BETWEEN, type Said } from "./news.ts";
import { cellSeen } from "./seen.ts";
import { CELL, TABLE } from "./stated.ts";
import { compareBodies, outOfOrder, type BodyDiff } from "./text.ts";

type Table = NonNullable<PieceModel["table"]>;
export interface TableAt {
  readonly side: SideCtx;
  readonly slide: SlideModel | null;
  readonly path: readonly number[];
  readonly piece: PieceModel;
  readonly table: Table;
  /** One of the two decks was written anew by another program. */
  readonly isAnew: boolean;
}

/** Rows or columns of both: which are one, which of them went elsewhere, and which only one table has. */
export interface Lines {
  readonly pairs: ReadonlyMap<number, number>;
  readonly moved: ReadonlySet<number>;
  readonly gone: readonly number[];
  readonly added: readonly number[];
}
export interface CellDiff {
  readonly row: number;
  readonly col: number;
  readonly rowB: number;
  readonly colB: number;
  readonly body: BodyDiff;
  readonly props: readonly PropDiff[];
}
export interface TableDiff {
  readonly rows: Lines;
  readonly cols: Lines;
  readonly cells: readonly CellDiff[];
  readonly props: readonly PropDiff[];
  /** Columns of another width and rows of another height, by their places in `a`. */
  readonly widths: readonly number[];
  readonly heights: readonly number[];
}

const A16 = "http://schemas.microsoft.com/office/drawing/2014/main";
const cellWords = (t: Table, r: number, c: number): string => (t.rows[r]?.cells[c]?.text.paragraphs ?? []).map(plainText).join("↵");

/** The ids the file gives its columns or rows; null where one has none or two share one. */
function idsOf(x: TableAt, axis: "col" | "row"): string[] | null {
  const t = x.side.tokens(x.piece.src.part);
  const tbl = descendants(t, x.piece.src.token, "tbl", A)[0];
  if (tbl === undefined) return null;
  const grid = kid(t, tbl, "tblGrid", A);
  const els = axis === "row" ? kids(t, tbl, "tr", A) : grid === undefined ? [] : kids(t, grid, "gridCol", A);
  const ids = els.flatMap((el) => {
    const list = kid(t, el, "extLst", A);
    const id = list === undefined ? undefined : descendants(t, list, axis === "row" ? "rowId" : "colId", A16)[0];
    return id === undefined ? [] : (attr(t, id, "val") ?? []);
  });
  return ids.length === els.length && new Set(ids).size === ids.length ? ids : null;
}

const lineItem = (words: string, index: number): Item => ({ index, anchor: null, cls: "text", nested: false, text: words, key: words, row: -1, column: -1 });

/** Lines whose words stand once in both first, wherever they stand; then equal ones, each at its own place or in order; then those alike in what is between. */
function byWords(p: readonly string[], q: readonly string[], news: Said | null): Map<number, number> {
  const filled = (w: string): number => w.split(BETWEEN).filter((c) => c.trim() !== "").length;
  // Of a table without words the emptiest lines are those that were there.
  if (p.length <= q.length && p.every((w) => filled(w) === 0)) {
    const there = q.map((w, k) => [k, filled(w)] as const).sort((x, y) => x[1] - y[1] || x[0] - y[0]).slice(0, p.length);
    return new Map(there.map(([k]) => k).sort((x, y) => x - y).map((k, i) => [i, k] as const));
  }
  const pairs = new Map<number, number>();
  // A line that the other version put in is none of those before.
  const taken = new Set<number>(q.flatMap((w, j) => (news?.added.has(w) === true && !p.includes(w) ? [j] : [])));
  const take = (i: number, j: number): void => {
    pairs.set(i, j);
    taken.add(j);
  };
  const once = (list: readonly string[], w: string): boolean => list.indexOf(w) === list.lastIndexOf(w);
  p.forEach((w, i) => q.includes(w) && once(p, w) && once(q, w) && take(i, q.indexOf(w)));
  // What the other version made of a line, which it may be here too.
  q.forEach((w, j) => {
    const was = taken.has(j) || p.includes(w) ? undefined : news?.was.get(w);
    const i = was === undefined || q.includes(was) ? -1 : p.indexOf(was);
    if (i >= 0 && !pairs.has(i)) take(i, j);
  });
  if (p.length === q.length) p.forEach((w, k) => !pairs.has(k) && !taken.has(k) && q[k] === w && take(k, k));
  p.forEach((w, i) => {
    const j = pairs.has(i) ? -1 : q.findIndex((v, k) => v === w && !taken.has(k));
    if (j >= 0) take(i, j);
  });
  // One with half its cells or more as they stood in one other alone is that one, whatever went from before it.
  const cells = (w: string): string[] => w.split(" ⇥ ");
  const share = (x: string, y: string): number => {
    const [a, b] = [cells(x), cells(y)];
    return a.length !== b.length ? 0 : a.filter((c, k) => c === b[k] && c !== "").length / a.length;
  };
  q.forEach((v, j) => {
    if (taken.has(j)) return;
    const near = p.map((w, i) => [i, pairs.has(i) ? 0 : share(w, v)] as const).sort((x, y) => y[1] - x[1]);
    if ((near[0]?.[1] ?? 0) >= 0.5 && near[0]?.[1] !== near[1]?.[1]) take(near[0]?.[0] ?? 0, j);
  });
  const [as, bs] = [p.map((_, k) => k).filter((k) => !pairs.has(k)), q.map((_, k) => k).filter((k) => !taken.has(k))];
  // One that says something else altogether is the same line only between the same two.
  const stands = (i: number, j: number): boolean => (i === 0 ? j === 0 : pairs.get(i - 1) === j - 1) && (i === p.length - 1 ? j === q.length - 1 : pairs.get(i + 1) === j + 1);
  for (const [n, m] of align(as.map((k, x) => lineItem(p[k] ?? "", x)), bs.map((k, x) => lineItem(q[k] ?? "", x)), false)) {
    const [i, j] = [as[n] ?? 0, bs[m] ?? 0];
    const bag = (line: string | undefined): ReturnType<typeof bagOf> => bagOf((line ?? "").replaceAll(BETWEEN, " "));
    if (similarity(bag(p[i]), bag(q[j])) > 0 || stands(i, j)) take(i, j);
  }
  if (as.length === bs.length && as.every((k, n) => k === bs[n])) for (const k of as) if (!pairs.has(k) && !taken.has(k)) take(k, k);
  return pairs;
}

/** By the ids both files give their lines, unless the words say more plainly which is which, as after a sort. */
function pairLines(p: readonly string[], q: readonly string[], ids: readonly string[] | null, idsB: readonly string[] | null, news: Said | null): Map<number, number> {
  const words = byWords(p, q, news);
  if (ids === null || idsB === null) return words;
  const known = new Map(ids.flatMap((id, k): [number, number][] => (idsB.includes(id) ? [[k, idsB.indexOf(id)]] : [])));
  const same = (pairs: ReadonlyMap<number, number>): number => [...pairs].filter(([i, j]) => p[i] === q[j]).length;
  return known.size > 0 && same(known) >= same(words) ? known : words;
}

/**
 * Lines that are left over on both sides and are one that moved and was written in: most of its cells say what they
 * said. `other`: the pairs of the lines across them.
 */
function withLike(x: TableAt, y: TableAt, axis: "col" | "row", own: Lines, other: Lines): Lines {
  if (own.gone.length === 0 || own.added.length === 0) return own;
  const words = (t: TableAt, line: number, k: number): string => (axis === "row" ? cellWords(t.table, line, k) : cellWords(t.table, k, line));
  const alike = own.gone
    .flatMap((i) =>
      own.added.map((j) => {
        const cells = [...other.pairs].map(([k, l]) => [words(x, i, k), words(y, j, l)] as const).filter(([a, b]) => a + b !== "");
        return { i, j, same: cells.filter(([a, b]) => a === b).length, of: cells.length };
      }),
    )
    .filter((s) => s.same >= 2 && s.same * 2 > s.of)
    .sort((a, b) => b.same - a.same);
  const pairs = new Map(own.pairs);
  const taken = new Set(pairs.values());
  for (const { i, j } of alike) {
    if (pairs.has(i) || taken.has(j)) continue;
    pairs.set(i, j);
    taken.add(j);
  }
  return pairs.size === own.pairs.size ? own : { pairs, moved: outOfOrder([...pairs]), gone: own.gone.filter((i) => !pairs.has(i)), added: own.added.filter((j) => !taken.has(j)) };
}

function linesOf(x: TableAt, y: TableAt, axis: "col" | "row", news: Said | null): Lines {
  const words = ({ table }: TableAt): string[] =>
    axis === "row"
      ? table.rows.map((r, i) => r.cells.map((_, c) => cellWords(table, i, c)).join(BETWEEN))
      : table.cols.map((_, c) => table.rows.map((_r, i) => cellWords(table, i, c)).join(BETWEEN));
  const [p, q] = [words(x), words(y)];
  const pairs = pairLines(p, q, idsOf(x, axis), idsOf(y, axis), news);
  const taken = new Set(pairs.values());
  return {
    pairs,
    moved: outOfOrder([...pairs]),
    gone: p.map((_, k) => k).filter((k) => !pairs.has(k)),
    added: q.map((_, k) => k).filter((k) => !taken.has(k)),
  };
}

function cellProperties(x: TableAt, r: number, c: number): Properties {
  const cell = x.table.rows[r]?.cells[c];
  if (cell === undefined) return { stated: new Map(), seen: new Map() };
  const t = x.side.tokens(cell.src.part);
  const stated = new Map(x.side.stated(cell.src.part, kid(t, cell.src.token, "tcPr", A), CELL));
  // A program that writes a deck anew says what lies between a cell's edge and its words by its own measure.
  if (x.isAnew) for (const side of ["Left", "Right", "Top", "Bottom"]) stated.delete(`inset${side}`);
  const { hMerge, vMerge } = cell;
  // A cell spans no more rows and columns than the table has, whatever it says.
  const [gridSpan, rowSpan] = [Math.min(cell.gridSpan, x.table.cols.length - c), Math.min(cell.rowSpan, x.table.rows.length - r)];
  if (gridSpan > 1 || rowSpan > 1 || hMerge || vMerge) stated.set("joined", `${gridSpan} ${rowSpan} ${hMerge} ${vMerge}`);
  return { stated, seen: x.slide === null ? new Map() : cellSeen(x.side.s, x.slide, x.piece, r, c), of: r === 0 ? "head" : "cell" };
}

function tableProperties(x: TableAt): Properties {
  const t = x.side.tokens(x.piece.src.part);
  const tbl = descendants(t, x.piece.src.token, "tbl", A)[0];
  const pr = tbl === undefined ? undefined : kid(t, tbl, "tblPr", A);
  const stated = new Map(x.side.stated(x.piece.src.part, pr, TABLE));
  for (const [k, v] of stated) if (v === "0" || v === "false") stated.delete(k);
  return { stated, seen: new Map() };
}

export function compareTables(ctx: Ctx, x: TableAt, y: TableAt): TableDiff {
  const news = x.slide === null ? null : (ctx.news?.on.get(x.slide.key)?.cells ?? null);
  const [byRow, byCol] = [linesOf(x, y, "row", news), linesOf(x, y, "col", news)];
  const cols = withLike(x, y, "col", byCol, byRow);
  const rows = withLike(x, y, "row", byRow, cols);
  const cells = [...rows.pairs].flatMap(([row, rowB]) =>
    [...cols.pairs].flatMap(([col, colB]): CellDiff[] => {
      const [p, q] = [x.table.rows[row]?.cells[col], y.table.rows[rowB]?.cells[colB]];
      if (p === undefined || q === undefined) return [];
      const body = compareBodies(
        ctx,
        { side: x.side, part: p.src.part, slide: x.slide, at: { piece: x.path, cell: [row, col] }, body: p.text },
        { side: y.side, part: q.src.part, slide: y.slide, at: { piece: y.path, cell: [rowB, colB] }, body: q.text },
      );
      const props = ctx.differing("cell", cellProperties(x, row, col), cellProperties(y, rowB, colB));
      const isSame = props.length + body.gone.length + body.added.length === 0 && body.pairs.every((k) => !k.moved && k.regions.length + k.looks.length + k.props.length === 0);
      return isSame ? [] : [{ row, col, rowB, colB, body, props }];
    }),
  );
  const near = (a: number | undefined, b: number | undefined): boolean => Math.abs((a ?? 0) - (b ?? 0)) <= 1600;
  return {
    rows,
    cols,
    cells,
    props: ctx.differing("table", tableProperties(x), tableProperties(y)),
    widths: [...cols.pairs].filter(([i, j]) => !near(x.table.cols[i], y.table.cols[j])).map(([i]) => i),
    heights: [...rows.pairs].filter(([i, j]) => !near(x.table.rows[i]?.h, y.table.rows[j]?.h)).map(([i]) => i),
  };
}
