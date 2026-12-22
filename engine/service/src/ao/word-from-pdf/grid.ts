// A table of a PDF's page read as a grid of rows and columns. Its words stand in columns: where the page draws rules
// down the table, between them, but for a frame round it or a room whose words stand in columns of their own; else where the most of its lines part their words into as many cells (a gap wider than
// most of a letter), and each word goes in the column it stands in, so figures set close together still part. Its
// lines are rows as rows.ts parts them. A table whose words do not fall into columns is no grid. Its look is the PDF's: each cell's
// fill, its first row its header row where it is set apart, its rules down the table dark, light or none, and its
// columns' widths and the room beside their words (widths.ts).
import type { Drawn, PageModel, TextLine, TextSpan } from "../../core/pdf/read/index.ts";
import { acrossOf, FIGURE, lineRowHeight, rowGroups, type Row, type Word } from "./rows.ts";
import { charXs, mainFace, partTokens, type LinePart } from "./text.ts";
import type { Face, TableCell, TableLook } from "./types.ts";
import { alignOf, cellAlign, tableWidths, type Span } from "./widths.ts";

/** A table read as a grid: its rows of cells and its look, and where each column stands. */
export interface Grid {
  readonly look: TableLook;
  readonly columns: readonly Span[];
}

/** A gap between words wider than this share of their size parts two cells; a word space is narrower (inferred). */
const CELL_GAP = 0.8;
/** A gap narrower than this share of the words' size is a word space, as one cell's words stand (inferred). */
const WORD_SPACE = 0.4;
/** A rule within this many points of the table's words is the table's. */
const NEAR = 12;

/** A line's words, where its characters are drawn; a word no span draws stands where its line does. */
function wordsOf(line: TextLine): Word[] {
  const xs = charXs(line);
  const size = line.spans[0]?.size ?? 10;
  return [...line.text.matchAll(/\S+/gu)].map((m) => {
    const [from, to] = [m.index, m.index + m[0].length];
    const drawn = xs.slice(from, to).filter((x): x is readonly [number, number] => x !== null);
    if (drawn.length === 0) return { line, from, to, size, x0: line.rect.x0, x1: line.rect.x1 };
    return { line, from, to, size, x0: Math.min(...drawn.map((x) => x[0])), x1: Math.max(...drawn.map((x) => x[1])) };
  });
}

/** The table's lines grouped by baseline, top down, each one's words left to right. */
export function baselines(lines: readonly TextLine[]): Row[] {
  const out: { base: number; lines: TextLine[] }[] = [];
  for (const l of [...lines].sort((a, b) => a.base - b.base)) {
    const row = out.at(-1);
    const size = l.spans[0]?.size ?? 10;
    if (row !== undefined && Math.abs(row.base - l.base) <= 0.4 * size) row.lines.push(l);
    else out.push({ base: l.base, lines: [l] });
  }
  return out.map((r) => {
    const words = r.lines.flatMap(wordsOf).sort((a, b) => a.x0 - b.x0);
    const sizes = words.map((w) => w.size).sort((a, b) => a - b);
    return {
      base: r.base,
      top: Math.min(...r.lines.map((l) => l.rect.top)),
      bottom: Math.max(...r.lines.map((l) => l.rect.bottom)),
      size: sizes[Math.floor(sizes.length / 2)] ?? 10,
      words,
    };
  });
}

/** A line's words as the cells they stand in: words a gap narrower than CELL_GAP apart are one. */
function chunks(words: readonly Word[]): Span[] {
  const out: Span[] = [];
  for (const w of words) {
    const last = out.at(-1);
    if (last !== undefined && w.x0 - last.x1 <= CELL_GAP * w.size) out[out.length - 1] = { ...last, x1: w.x1 };
    else out.push({ x0: w.x0, x1: w.x1 });
  }
  return out;
}

/**
 * How far the table reaches across the page: its words, and the rules drawn across it from side to side, each beside
 * or over the last, as cells' borders are. A last column of short words ends well inside its rule.
 */
function reachOf(words: Span, top: number, bottom: number, strokes: readonly Drawn[]): Span {
  const flat = strokes
    .filter((s) => s.bottom - s.top <= 3 && s.x1 - s.x0 > 6 && s.bottom >= top - NEAR && s.top <= bottom + NEAR)
    .sort((a, b) => a.x0 - b.x0);
  let [x0, x1] = [words.x0, words.x1];
  for (const s of flat) if (s.x0 <= x1 + 2 && s.x1 >= x0 - 2) [x0, x1] = [Math.min(x0, s.x0), Math.max(x1, s.x1)];
  for (const s of [...flat].reverse()) if (s.x0 <= x1 + 2 && s.x1 >= x0 - 2) [x0, x1] = [Math.min(x0, s.x0), Math.max(x1, s.x1)];
  return { x0, x1 };
}

/**
 * Columns where the page draws rules down the table across at least half its height: the room between each two rules,
 * an empty column too. Null where it draws fewer than two, or a word stands across one or outside them.
 */
export function ruledColumns(rows: readonly Row[], strokes: readonly Drawn[]): Span[] | null {
  const words = rows.flatMap((r) => r.words);
  const top = Math.min(...rows.map((r) => r.top));
  const bottom = Math.max(...rows.map((r) => r.bottom));
  const [x0, x1] = [Math.min(...words.map((w) => w.x0)), Math.max(...words.map((w) => w.x1))];
  const reach = reachOf({ x0, x1 }, top, bottom, strokes);
  const upright = strokes.filter((s) => s.x1 - s.x0 <= 3 && s.bottom - s.top > 6);
  const within = upright.filter((s) => s.x1 >= Math.min(reach.x0 - 2, x0 - NEAR) && s.x0 <= Math.max(reach.x1 + 2, x1 + NEAR));
  // With no rule across, a side as high as the rules between the columns is the table's.
  const downs = upright.filter(
    (s) => within.includes(s) || within.some((o) => Math.abs(o.top - s.top) <= 2 && Math.abs(o.bottom - s.bottom) <= 2),
  );
  const xs: { at: number; length: number }[] = [];
  for (const s of [...downs].sort((a, b) => a.x0 - b.x0)) {
    const at = (s.x0 + s.x1) / 2;
    const length = Math.max(0, Math.min(s.bottom, bottom) - Math.max(s.top, top));
    const near = xs.find((x) => Math.abs(x.at - at) <= 2);
    if (near === undefined) xs.push({ at, length });
    else near.length += length;
  }
  const edges = xs.filter((x) => x.length >= 0.5 * (bottom - top)).map((x) => x.at);
  if (edges.length < 2) return null;
  const across = (w: Word): boolean => edges.some((e) => w.x0 < e - 1 && w.x1 > e + 1);
  const outside = (w: Word): boolean => (w.x0 + w.x1) / 2 < (edges[0] ?? 0) || (w.x0 + w.x1) / 2 > (edges.at(-1) ?? 0);
  if (words.some((w) => across(w) || outside(w))) return null;
  // Two rules a hair apart are one drawn double, no column between.
  return edges.slice(1).flatMap((e, k) => (e - (edges[k] ?? 0) < 4 ? [] : [{ x0: edges[k] ?? 0, x1: e }]));
}

/** How many lines part their words into each number of cells, two or more. */
function cellCounts(rows: readonly Row[]): Map<number, number> {
  const counts = new Map<number, number>();
  for (const r of rows) {
    const n = chunks(r.words).length;
    if (n >= 2) counts.set(n, (counts.get(n) ?? 0) + 1);
  }
  return counts;
}

/** Columns from the lines of `n` cells: each from the left and right of the cells in its place. Null where they overlap. */
function columnsBy(rows: readonly Row[], n: number): Span[] | null {
  const full = rows.map((r) => chunks(r.words)).filter((c) => c.length === n);
  const spans = Array.from({ length: n }, (_, j) => ({
    x0: Math.min(...full.map((c) => c[j]?.x0 ?? Infinity)),
    x1: Math.max(...full.map((c) => c[j]?.x1 ?? -Infinity)),
  }));
  return spans.every((s, j) => j === 0 || (spans[j - 1]?.x1 ?? 0) < s.x0) ? spans : null;
}

/** Columns from the lines that part their words into the most common number of cells; null where fewer than two lines do. */
export function textColumns(rows: readonly Row[]): Span[] | null {
  const [n, lines] = [...cellCounts(rows)].sort((a, b) => b[1] - a[1] || b[0] - a[0])[0] ?? [0, 0];
  return lines < 2 ? null : columnsBy(rows, n);
}

/** A cell's sign alone, as a currency's before its figure, is no column's word. */
const SAYS = /[\p{L}\p{N}]/u;

/**
 * The columns the words of one room between two rules stand in, where no rule parts them: the most cells two lines or
 * more part them into that every line's words fit, each with words of its own, and with `headed` one on the first line,
 * as columns with a head have. Null where they are one column's.
 */
function columnsWithin(rows: readonly Row[], room: Span, headed: boolean): Span[] | null {
  const own = rows
    .map((r) => ({ ...r, words: r.words.filter((w) => w.x0 >= room.x0 - 1 && w.x1 <= room.x1 + 1) }))
    .filter((r) => r.words.length > 0);
  const says = (s: Span): boolean =>
    own.filter((r) => r.words.some((w) => w.x1 > s.x0 && w.x0 < s.x1 && SAYS.test(w.line.text.slice(w.from, w.to)))).length >= 2;
  const most = [...cellCounts(own)].filter(([, lines]) => lines >= 2).sort((a, b) => b[0] - a[0]);
  for (const [n] of most) {
    const spans = columnsBy(own, n);
    if (spans === null || !spans.every(says) || own.some((r) => placed(r.words, spans) === null)) continue;
    if (!headed || new Set(placed(own[0]?.words ?? [], spans)).size === n) return spans;
  }
  return null;
}

/** A table's columns: between its rules (`ruled`), or as its words stand, with the rules drawn down it all the same. */
interface Standing {
  readonly columns: readonly Span[];
  readonly ruled: boolean;
  readonly rules: readonly number[];
}

/**
 * Where a table's columns stand: in each room between two rules as its words do, for a frame round a table, or a rule
 * beside its first column alone, parts none of the others. Between more rules a room is one column, a cell's words set
 * apart or not, unless its first line heads several. Null where most lines of a framed table part their words and some
 * run across, as a table with a row of one wide cell: it is no grid.
 */
function standingOf(rows: readonly Row[], strokes: readonly Drawn[]): Standing | null {
  const rooms = ruledColumns(rows, strokes);
  if (rooms === null) {
    const columns = textColumns(rows);
    return columns === null ? null : { columns, ruled: false, rules: [] };
  }
  const within = rooms.map((r) => columnsWithin(rows, r, rooms.length > 2));
  if (within.every((c) => c === null)) {
    const parted = [...cellCounts(rows).values()].reduce((a, b) => a + b, 0);
    return rooms.length === 1 && parted > 0.5 * rows.length ? null : { columns: rooms, ruled: true, rules: [] };
  }
  const rules = [...rooms.map((r) => r.x0), rooms.at(-1)?.x1 ?? 0];
  return { columns: rooms.flatMap((r, k) => within[k] ?? [r]), ruled: false, rules };
}

/**
 * The column each of a line's words stands in: the one it overlaps most. A word in the room between two columns goes
 * with the word beside it in its cell (closer than CELL_GAP), the one before it first, else with the nearest column.
 * Null where a word stands across two columns, or words a word space apart fall in two, as a sentence run across them.
 */
export function placed(words: readonly Word[], spans: readonly Span[]): number[] | null {
  const overlaps = words.map((w) => spans.map((s) => Math.min(s.x1, w.x1) - Math.max(s.x0, w.x0)));
  const across = (w: Word, k: number): boolean =>
    (overlaps[k] ?? []).filter((o) => o > 0.25 * Math.max(1, w.x1 - w.x0)).length > 1;
  if (words.some(across)) return null;
  const at = overlaps.map((o) => ((o[o.indexOf(Math.max(...o))] ?? 0) > 0 ? o.indexOf(Math.max(...o)) : null));
  const beside = (a: Word | undefined, b: Word | undefined): boolean =>
    a !== undefined && b !== undefined && b.x0 - a.x1 <= CELL_GAP * b.size;
  for (let k = 1; k < words.length; k++)
    if (at[k] === null && beside(words[k - 1], words[k])) at[k] = at[k - 1] ?? null;
  for (let k = words.length - 2; k >= 0; k--)
    if (at[k] === null && beside(words[k], words[k + 1])) at[k] = at[k + 1] ?? null;
  const out = words.map((w, k) => {
    const distance = spans.map((s) => Math.max(s.x0 - w.x1, w.x0 - s.x1));
    return at[k] ?? distance.indexOf(Math.min(...distance));
  });
  return words.some((b, k) => k > 0 && out[k] !== out[k - 1] && runsOn(words[k - 1] as Word, b)) ? null : out;
}

/** Whether two words of a line run on as one cell's words: a word space apart, not both figures. */
const runsOn = (a: Word, b: Word): boolean => {
  const text = (w: Word): string => w.line.text.slice(w.from, w.to);
  return b.x0 - a.x1 < WORD_SPACE * b.size && !(FIGURE.test(text(a)) && FIGURE.test(text(b)));
};

/** A cell's words as parts of their lines, a part a run of one line's words. */
export function partsOf(words: readonly Word[]): LinePart[] {
  const out: LinePart[] = [];
  for (const w of words) {
    const last = out.at(-1);
    if (last !== undefined && last.line === w.line && last.to <= w.from) out[out.length - 1] = { ...last, to: w.to };
    else out.push({ line: w.line, from: w.from, to: w.to });
  }
  return out;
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

/**
 * A table's lines read as a grid, its cells' words marked bold or italic against `own`, the body text's face, and
 * each cell's fill as the page draws it; null where its words do not fall into columns, a word stands across two, or a
 * line is turned. `before`: the table it goes on from over a page's end, whose columns one row alone takes.
 */
export function gridOf(
  lines: readonly TextLine[],
  page: Pick<PageModel, "strokes" | "fills">,
  own: Face,
  face: (s: TextSpan) => Face,
  before: Grid | null = null,
): Grid | null {
  if (lines.some((l) => l.dir !== 0)) return null;
  const rows = baselines(lines);
  if (rows.length < 2 && before === null) return null;
  const standing = standingOf(rows, page.strokes);
  const columns = standing?.columns ?? before?.columns ?? null;
  if (columns === null) return null;
  const ruled = standing?.ruled === true ? columns : null;
  const rules = standing?.rules ?? [];
  const at = new Map<Word, number>();
  for (const r of rows) {
    const columnsAt = placed(r.words, columns);
    if (columnsAt === null) return null;
    r.words.forEach((w, k) => at.set(w, columnsAt[k] ?? 0));
  }
  // Each line's words in column j, where they stand; the column's lines, its words' span and how they stand.
  const spanAt = (r: Row, j: number): Span[] => {
    const mine = r.words.filter((w) => at.get(w) === j);
    return mine.length === 0 ? [] : [{ x0: Math.min(...mine.map((w) => w.x0)), x1: Math.max(...mine.map((w) => w.x1)) }];
  };
  const byLine = columns.map((_, j) => rows.flatMap((r) => spanAt(r, j)));
  const boxes = byLine.map((ls) => ({ x0: Math.min(...ls.map((l) => l.x0)), x1: Math.max(...ls.map((l) => l.x1)) }));
  const stands = byLine.map(alignOf);
  const shaded = page.fills.filter((f) => colourOf(f) !== null);
  const across = acrossOf(page.strokes, shaded, columns);
  const groups = rowGroups(rows, across, { spans: columns, ruled: ruled !== null, at });
  const cells = groups.map((group) => {
    const y = (Math.min(...group.map((r) => r.top)) + Math.max(...group.map((r) => r.bottom))) / 2;
    return columns.map(
      (c, j): TableCell => ({
        text: partTokens(partsOf(group.flatMap((r) => r.words.filter((w) => at.get(w) === j))), own, face),
        fill: fillAt(page.fills, (c.x0 + c.x1) / 2, y),
        align: cellAlign(group.flatMap((r) => spanAt(r, j)), boxes[j] as Span, stands[j] ?? "left"),
      }),
    );
  });
  // The columns' words on each line and the sides of the fills drawn over the table set its widths.
  const [top, bottom] = [Math.min(...rows.map((r) => r.top)), Math.max(...rows.map((r) => r.bottom))];
  const sides = shaded
    .filter((f) => f.bottom > top && f.top < bottom)
    .flatMap((f) => [f.x0, f.x1]);
  const frame = rules.length < 2 ? null : { x0: rules[0] ?? 0, x1: rules.at(-1) ?? 0 };
  const { widths, gutter } = tableWidths(byLine, ruled, [...sides, ...rules], frame);
  const downs = page.strokes.filter(
    (s) => s.x1 - s.x0 <= 3 && s.bottom > top && s.top < bottom && s.x0 >= (frame ?? columns[0] ?? { x0: 0 }).x0 - 1,
  );
  const drawn = ruled === null && frame === null ? "none" : darkest(downs) ? "dark" : "light";
  const height = lineRowHeight(groups, across);
  return { look: { rows: cells, header: headed(cells), widths, gutter, lines: drawn, height, face: mainFace(lines, face) }, columns };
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
