// A table of a PDF's page read as a grid of rows and columns. Its words stand in columns: where the page draws rules
// down the table, between them; else where the most of its lines part their words into as many cells (a gap wider than
// most of a letter), and each word goes in the column it stands in, so figures set close together still part. Its
// lines are rows: where the page draws rules across most of them, the lines between two rules are one row; else a line
// closer to the one above than lines are pitched is that row's, as a cell's wrapped line or figures centred beside a
// label of two lines. A table whose words do not fall into columns is no grid. Its look is the PDF's: each cell's
// fill, its first row its header row where it is set apart, its rules down the table dark, light or none, and its
// columns' widths and the room beside their words (widths.ts).
import type { Drawn, PageModel, TextLine, TextSpan } from "../../core/pdf/read/index.ts";
import { charXs, partTokens, type LinePart } from "./text.ts";
import type { Face, TableCell, TableLook } from "./types.ts";
import { alignOf, cellAlign, tableWidths, type Span } from "./widths.ts";

/** A word of a table's line: its characters in the line's text, and where it is drawn. */
interface Word extends LinePart {
  readonly x0: number;
  readonly x1: number;
  readonly size: number;
}

/** The words a table draws on one baseline, left to right. */
interface Row {
  readonly base: number;
  readonly top: number;
  readonly bottom: number;
  readonly size: number;
  readonly words: readonly Word[];
}

/** A table read as a grid: its rows of cells and its look, and where each column stands. */
export interface Grid {
  readonly look: TableLook;
  readonly columns: readonly Span[];
}

/** A gap between words wider than this share of their size parts two cells; a word space is narrower (inferred). */
const CELL_GAP = 0.8;
/** A gap narrower than this share of the words' size is a word space, as one cell's words stand (inferred). */
const WORD_SPACE = 0.4;
/** Lines closer than this share of their size are one row: no row's text can stand so close to the next. */
const TOUCHING = 0.8;
/** A cell's next line follows at a line's pitch, no more than this share of its size (single to 1.15 spacing). */
const PITCH = 1.3;
/** A cell's next line follows closer than rows stand apart, by at least this share of its size (inferred). */
const ROOM = 0.15;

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
function baselines(lines: readonly TextLine[]): Row[] {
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
 * Columns where the page draws rules down the table across at least half its height: the room between each two rules,
 * an empty column too. Null where it draws fewer than two, or a word stands across one or outside them.
 */
function ruledColumns(rows: readonly Row[], strokes: readonly Drawn[]): Span[] | null {
  const words = rows.flatMap((r) => r.words);
  const top = Math.min(...rows.map((r) => r.top));
  const bottom = Math.max(...rows.map((r) => r.bottom));
  const [x0, x1] = [Math.min(...words.map((w) => w.x0)), Math.max(...words.map((w) => w.x1))];
  const downs = strokes.filter(
    (s) => s.x1 - s.x0 <= 3 && s.bottom - s.top > 6 && s.x1 >= x0 - 12 && s.x0 <= x1 + 12,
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

/**
 * Columns from the lines that part their words into the most common number of cells, two or more: each column from
 * the left and right of those lines' cells in its place. Null where fewer than two lines do, or the columns overlap.
 */
function textColumns(rows: readonly Row[]): Span[] | null {
  const parted = rows.map((r) => chunks(r.words)).filter((c) => c.length >= 2);
  const counts = new Map<number, number>();
  for (const c of parted) counts.set(c.length, (counts.get(c.length) ?? 0) + 1);
  const [n, lines] = [...counts].sort((a, b) => b[1] - a[1] || b[0] - a[0])[0] ?? [0, 0];
  if (n < 2 || lines < 2) return null;
  const full = parted.filter((c) => c.length === n);
  const spans = Array.from({ length: n }, (_, j) => ({
    x0: Math.min(...full.map((c) => c[j]?.x0 ?? Infinity)),
    x1: Math.max(...full.map((c) => c[j]?.x1 ?? -Infinity)),
  }));
  return spans.every((s, j) => j === 0 || (spans[j - 1]?.x1 ?? 0) < s.x0) ? spans : null;
}

/**
 * The column each of a line's words stands in: the one it overlaps most. A word in the room between two columns goes
 * with the word beside it in its cell (closer than CELL_GAP), the one before it first, else with the nearest column.
 * Null where a word stands across two columns, or words a word space apart fall in two, as a sentence run across them.
 */
function placed(words: readonly Word[], spans: readonly Span[]): number[] | null {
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

/** A figure: digits, maybe grouped, signed, in brackets, with a decimal part, a currency sign or a percent. */
const FIGURE = /^[-+−(]?\p{Sc}?\d[\d,.'\u00A0\u202F]*\)?[%\p{Sc}]?\)?$/u;

/** Whether two words of a line run on as one cell's words: a word space apart, not both figures. */
const runsOn = (a: Word, b: Word): boolean => {
  const text = (w: Word): string => w.line.text.slice(w.from, w.to);
  return b.x0 - a.x1 < WORD_SPACE * b.size && !(FIGURE.test(text(a)) && FIGURE.test(text(b)));
};

/**
 * Where the page draws rules across the table, at least half as wide as its columns, top down; rules within 2 pt of
 * each other are one, as two cells' edges drawn on one line.
 */
function acrossOf(strokes: readonly Drawn[], spans: readonly Span[]): number[] {
  const [x0, x1] = [spans[0]?.x0 ?? 0, spans.at(-1)?.x1 ?? 0];
  const ys = strokes
    .filter((s) => s.bottom - s.top <= 3 && Math.min(s.x1, x1) - Math.max(s.x0, x0) >= 0.5 * (x1 - x0))
    .map((s) => (s.top + s.bottom) / 2)
    .sort((a, b) => a - b);
  const out: number[][] = [];
  for (const y of ys) {
    const last = out.at(-1);
    if (last !== undefined && y - (last.at(-1) ?? y) <= 2) last.push(y);
    else out.push([y]);
  }
  return out.map((g) => g.reduce((a, b) => a + b, 0) / g.length);
}

/** Rows of `rows`, each its lines: parted at a rule across the table (`across`), and as lines are pitched (see the head). */
function rowGroups(rows: readonly Row[], across: readonly number[]): Row[][] {
  const pairs = rows.slice(1).map((b, k) => ({ a: rows[k] as Row, b }));
  const ruled = (a: Row, b: Row): boolean => across.some((y) => y > a.base && y <= b.top + 1);
  const allRuled = pairs.length > 0 && pairs.filter((p) => ruled(p.a, p.b)).length >= 0.5 * pairs.length;
  const steps = pairs.map((p) => p.b.base - p.a.base).filter((d, k) => d >= TOUCHING * (pairs[k]?.b.size ?? 10));
  const sorted = [...steps].sort((a, b) => a - b);
  const rowStep = sorted[Math.floor(0.75 * (sorted.length - 1))] ?? 0;
  const sameRow = (a: Row, b: Row): boolean => {
    if (ruled(a, b)) return false;
    if (allRuled) return true;
    const d = b.base - a.base;
    return d < TOUCHING * b.size || (d <= PITCH * b.size && d <= rowStep - ROOM * b.size);
  };
  const out: Row[][] = [];
  rows.forEach((r, k) => {
    const prev = rows[k - 1];
    const group = out.at(-1);
    if (prev !== undefined && group !== undefined && sameRow(prev, r)) group.push(r);
    else out.push([r]);
  });
  return out;
}

/** A cell's words as parts of their lines, a part a run of one line's words. */
function partsOf(words: readonly Word[]): LinePart[] {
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
 * line is turned.
 */
export function gridOf(
  lines: readonly TextLine[],
  drawn: Pick<PageModel, "strokes" | "fills">,
  own: Face,
  face: (s: TextSpan) => Face,
): Grid | null {
  if (lines.some((l) => l.dir !== 0)) return null;
  const rows = baselines(lines);
  if (rows.length < 2) return null;
  const ruled = ruledColumns(rows, drawn.strokes);
  const columns = ruled ?? textColumns(rows);
  if (columns === null) return null;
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
  const across = acrossOf(drawn.strokes, columns);
  const groups = rowGroups(rows, across);
  const cells = groups.map((group) => {
    const y = (Math.min(...group.map((r) => r.top)) + Math.max(...group.map((r) => r.bottom))) / 2;
    return columns.map(
      (c, j): TableCell => ({
        text: partTokens(partsOf(group.flatMap((r) => r.words.filter((w) => at.get(w) === j))), own, face),
        fill: fillAt(drawn.fills, (c.x0 + c.x1) / 2, y),
        align: cellAlign(group.flatMap((r) => spanAt(r, j)), boxes[j] as Span, stands[j] ?? "left"),
      }),
    );
  });
  // The columns' words on each line and the sides of the fills drawn over the table set its widths.
  const [top, bottom] = [Math.min(...rows.map((r) => r.top)), Math.max(...rows.map((r) => r.bottom))];
  const sides = drawn.fills
    .filter((f) => colourOf(f) !== null && f.bottom > top && f.top < bottom)
    .flatMap((f) => [f.x0, f.x1]);
  const { widths, gutter } = tableWidths(byLine, ruled, sides);
  const downs = drawn.strokes.filter(
    (s) => s.x1 - s.x0 <= 3 && s.bottom > top && s.top < bottom && s.x0 >= (columns[0]?.x0 ?? 0) - 1,
  );
  const rules = ruled === null ? "none" : darkest(downs) ? "dark" : "light";
  const height = lineRowHeight(groups, across);
  return { look: { rows: cells, header: headed(cells), widths, gutter, lines: rules, height }, columns };
}

/**
 * How high the table's rows of one line stand, in points, the median of them: from the rule across the table above
 * one to the rule below it, where both are drawn; else from one such row's baseline to the next's. Null where no such
 * row stands between two rules or after another.
 */
function lineRowHeight(groups: readonly (readonly Row[])[], across: readonly number[]): number | null {
  const heights = groups.flatMap((g, k): number[] => {
    const [row] = g;
    if (row === undefined || g.length > 1) return [];
    const above = across.filter((y) => y <= row.top + 1).at(-1);
    const below = across.find((y) => y >= row.bottom - 1);
    if (above !== undefined && below !== undefined) return [below - above];
    const prev = groups[k - 1];
    return prev?.length === 1 && prev[0] !== undefined ? [row.base - prev[0].base] : [];
  });
  const sorted = heights.sort((a, b) => a - b);
  const mid = sorted[Math.floor(sorted.length / 2)];
  return mid === undefined ? null : Math.round(mid * 2) / 2;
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

/**
 * The table `table` with the rows of `next`, which starts the page after it, as one: where they have as many columns,
 * each over the other's, or where `next` starts with `table`'s first row, which the PDF repeats as the head row of each
 * page and which is left out, `table`'s first row then its head row. Null where `next` is another table.
 */
export function goneOn(table: Grid, next: Grid): Grid | null {
  if (table.columns.length !== next.columns.length) return null;
  const [head] = table.look.rows;
  const [first, ...rest] = next.look.rows;
  const repeated = head !== undefined && first !== undefined && rowWords(head) === rowWords(first);
  const over = table.columns.every((c, j) => {
    const o = next.columns[j];
    return o !== undefined && Math.min(c.x1, o.x1) > Math.max(c.x0, o.x0);
  });
  if (!repeated && !over) return null;
  const rows = [...table.look.rows, ...(repeated ? rest : next.look.rows)];
  return { ...table, look: { ...table.look, rows, header: table.look.header || repeated } };
}
