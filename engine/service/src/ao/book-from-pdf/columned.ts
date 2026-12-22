// A table no rules part into cells, read from where its words stand: its columns from the rules drawn down it or from
// the lines that part their words into the most common number of cells (ao/word-from-pdf/grid.ts), its rows from the
// rules and shades across it and from how lines are pitched, its heading rows from heads.ts. A place the words alone
// cannot settle is a doubt, by cell; a table most of whose lines do not fall into its columns is not read.
import type { PageModel, TextLine } from "../../core/pdf/read/index.ts";
import { placed, standingOf, textColumns } from "../word-from-pdf/grid.ts";
import { acrossOf, FIGURE, rowGroups, type Row, type Word } from "../word-from-pdf/rows.ts";
import type { Span } from "../word-from-pdf/widths.ts";
import { cellRows } from "./cell-rows.ts";
import { cutInTwo } from "./cut.ts";
import { beside, besideRows, gutterColumns, inGutters } from "./gutters.ts";
import { headCells } from "./heads.ts";
import { beforeSection, headsOverFigures, MOST_HEADS, rowsWithout, runTexts, valuesTogether, wordsText } from "./kinds.ts";
import { isBold, shadeAt, type FaceOf } from "./look.ts";
import { isTable, type RawCell, type RawTable } from "./raw.ts";

interface Columns {
  readonly spans: Span[];
  /** Parted by rules; by rules or a frame and wide gaps in the room between two; by wide gaps between cells; or by strips as narrow as a space. */
  readonly by: "rules" | "rooms" | "gaps" | "strips";
}

/** The columns with one of signs alone, "+" or "$" set at a cell's left side, as part of the figures' beside it. */
function withSigns(spans: readonly Span[] | null, body: readonly Row[]): Span[] | null {
  if (spans === null) return null;
  const signs = spans.map((s) => {
    const its = body.map((r) => wordsText(r.words.filter((w) => w.x1 > s.x0 && w.x0 < s.x1))).filter((t) => t !== "");
    return its.length > 0 && its.every((t) => !/[\p{L}\p{N}.\u2026*]/u.test(t));
  });
  const out: Span[] = [];
  spans.forEach((s, j) => {
    const last = out.at(-1);
    if (last !== undefined && signs[j - 1] === true) out[out.length - 1] = { x0: last.x0, x1: s.x1 };
    else out.push(s);
  });
  return out;
}

/** The columns of a table's lines: those it had on the page before, else between its rules or in the rooms they make, those under its first few lines where a heading over several crosses one, else as its words stand. */
function columnsOf(rows: readonly Row[], page: PageModel, heads: number, before: readonly Span[] | null): Columns | null {
  if (before !== null) return { spans: [...before], by: "strips" };
  for (let skip = 0; skip <= 3 && rows.length - skip >= 2; skip++) {
    const ruled = standingOf(rows.slice(skip), page.strokes);
    if (ruled !== null && (ruled.ruled || ruled.rules.length > 0) && ruled.columns.length > 1) return { spans: [...ruled.columns], by: ruled.ruled ? "rules" : "rooms" };
  }
  const close = gutterColumns(besideRows(rows.slice(heads)).filter((r) => r.words.length > 1), rows.slice(0, heads));
  const wide = withSigns(textColumns(rows), rows.slice(heads));
  if (close !== null && close.length > (wide?.length ?? 0)) return { spans: close, by: "strips" };
  return wide === null ? null : { spans: wide, by: "gaps" };
}

/** How many of a table's first lines head its columns: those set in bold or on a shade of their own, else those of words over its figures. */
function headLines(rows: readonly Row[], page: PageModel, n: number, face: FaceOf): number {
  const bold = rows.slice(0, MOST_HEADS + 1).map((r) => isBold(r.words.map((w) => ({ ...w, page: n })), face));
  const shades = rows.map((r) => shadeAt(page, (r.words[0]?.x0 ?? 0) + 1, r.base - 0.3 * r.size));
  const lead = (own: (k: number) => boolean): number => {
    let k = 0;
    while (k < Math.min(rows.length, MOST_HEADS + 1) && own(k)) k++;
    return k;
  };
  const inBold = lead((k) => bold[k] === true);
  const shaded = shades[0] === null || shades[0] === undefined ? 0 : lead((k) => shades[k] === shades[0]);
  const alone = shades.slice(shaded).every((s) => s !== shades[0]);
  const texts = rows.map(runTexts);
  const left = Math.min(...rows.map((r) => r.words[0]?.x0 ?? Infinity));
  // A name of rows stands as far under the headings as rows stand apart; a heading's next line, closer.
  const first = (k: number): boolean => {
    const [above, row] = [rows[k - 1], rows[k]];
    return above !== undefined && row !== undefined && (row.words[0]?.x0 ?? 0) - left <= 3 && row.base - above.base >= 1.3 * row.size;
  };
  for (const k of [inBold, alone ? shaded : 0]) if (k > 0 && k <= MOST_HEADS && k < rows.length) return beforeSection(texts, k, first);
  return headsOverFigures(texts, first);
}

interface BodyRow {
  readonly lines: Row[];
  /** Its words by column. */
  readonly cells: Map<number, Word[]>;
  doubt: string | null;
}

const columnsHeld = (r: BodyRow): number[] => [...r.cells.keys()];

const wordsOn = (r: BodyRow, line: Row, j: number): Word[] => (r.cells.get(j) ?? []).filter((w) => line.words.includes(w));

/** Whether a cell's last line had room for the first word of the same column's on the next row. */
function hadRoom(prev: BodyRow, r: BodyRow, j: number, spans: readonly Span[]): boolean {
  const last = prev.lines.at(-1);
  const above = last === undefined ? [] : wordsOn(prev, last, j);
  const next = r.cells.get(j)?.[0];
  const right = Math.max(...above.map((w) => w.x1));
  return next !== undefined && right + 0.28 * next.size + (next.x1 - next.x0) <= (spans[j]?.x1 ?? 0) + 1;
}

const leftOf = (r: BodyRow): number => r.lines[0]?.words[0]?.x0 ?? 0;

/** Whether a row's name may have started on the line above, its figures beside its last line. */
function labelOn(prev: BodyRow, r: BodyRow, spans: readonly Span[]): boolean {
  const [held, above] = [columnsHeld(r), columnsHeld(prev)];
  const first = Math.min(...held);
  return held.length > 1 && above.length === 1 && above[0] === first && !FIGURE.test(wordsText(r.cells.get(first) ?? [])) && !hadRoom(prev, r, first, spans);
}

/** Whether a row's words go on in the row above's cells, and whether that is sure: closer than rows stand, or in lower case. `starts`: where the names of the rows that stand by themselves start. */
function goesOn(prev: BodyRow, r: BodyRow, step: number, spans: readonly Span[], starts: readonly number[]): "yes" | "no" | "maybe" {
  const held = columnsHeld(r);
  const [last, first] = [prev.lines.at(-1), r.lines[0]];
  if (last === undefined || first === undefined) return "no";
  const near = first.base - last.base;
  const cut = held.some((j) => cutInTwo(wordsText(wordsOn(prev, last, j)), wordsText(r.cells.get(j) ?? [])));
  if (cut && near <= 1.6 * first.size && held.every((j) => prev.cells.has(j))) return "yes";
  if (labelOn(prev, r, spans) && near <= 1.6 * first.size) {
    if (/^\p{Ll}/u.test(wordsText(r.cells.get(Math.min(...held)) ?? []))) return "yes";
    // Names of rows start where it does.
    return starts.some((x) => Math.abs(x - leftOf(r)) <= 1.5) ? "no" : "maybe";
  }
  if (held.length >= Math.max(2, columnsHeld(prev).length)) return "no";
  if (held.some((j) => !prev.cells.has(j) || FIGURE.test(wordsText(r.cells.get(j) ?? [])))) return "no";
  if (near <= step - 0.12 * first.size && near <= 1.6 * first.size) return "yes";
  // Rows further apart than a cell's lines are set.
  if (near > step + 0.12 * first.size || step >= 1.35 * first.size) return "no";
  if (held.every((j) => hadRoom(prev, r, j, spans))) return "no";
  return held.every((j) => /^\p{Ll}/u.test(wordsText(r.cells.get(j) ?? []))) ? "yes" : "maybe";
}

const median = (ns: readonly number[]): number | null => [...ns].sort((a, b) => a - b)[Math.floor(ns.length / 2)] ?? null;

/** Lines that stand beside one another as one row: a cell of one line stands at the middle of one of two beside it. */
function besideOne(rows: readonly BodyRow[]): BodyRow[] {
  const out: BodyRow[] = [];
  for (const r of rows) {
    const [prev, first] = [out.at(-1), r.lines[0]];
    const base = Math.max(...(prev?.lines ?? []).map((l) => l.base));
    if (prev === undefined || first === undefined || !beside(base, first)) out.push(r);
    else {
      prev.lines.push(...r.lines);
      prev.doubt ??= r.doubt;
      for (const [j, ws] of r.cells) prev.cells.set(j, [...(prev.cells.get(j) ?? []), ...ws]);
    }
  }
  return out;
}

/** How far apart the baselines of rows stand that hold most columns, each on a line of its own; null where too few do. */
function pitchOf(rows: readonly BodyRow[], columns: number): number | null {
  const full = (r: BodyRow | undefined): boolean => r !== undefined && r.lines.length === 1 && columnsHeld(r).length >= 0.5 * columns;
  const steps = rows.flatMap((r, k) => (full(rows[k - 1]) && full(r) ? [(r.lines[0]?.base ?? 0) - (rows[k - 1]?.lines[0]?.base ?? 0)] : []));
  return steps.length < 3 ? null : median(steps);
}

/** Rows whose words only go on from the row above joined to it. */
function wrapped(rows: readonly BodyRow[], spans: readonly Span[]): BodyRow[] {
  const step = pitchOf(rows, spans.length) ?? 0;
  const starts = rows.flatMap((r, k) => (columnsHeld(r).length > 1 && columnsHeld(rows[k - 1] ?? r).length > 1 ? [leftOf(r)] : []));
  const out: BodyRow[] = [];
  for (const r of rows) {
    const prev = out.at(-1);
    const on = prev === undefined ? "no" : goesOn(prev, r, step, spans, starts);
    if (prev === undefined || on === "no") out.push(r);
    else if (on === "yes") {
      prev.lines.push(...r.lines);
      for (const [j, ws] of r.cells) prev.cells.set(j, [...(prev.cells.get(j) ?? []), ...ws]);
    } else out.push({ ...r, doubt: `"${wordsText(r.cells.get(Math.min(...columnsHeld(r))) ?? [])}" may go on from the cell above it` });
  }
  return out;
}

/** Whether a column of a row holds figures one under another: rows that no rule parts. */
const stacked = (r: BodyRow): boolean =>
  [...r.cells.values()].some((ws) => r.lines.filter((l) => FIGURE.test(wordsText(ws.filter((w) => l.words.includes(w))))).length > 1);

/** A row's lines as rows of their own. */
const linesOf = (r: BodyRow): BodyRow[] =>
  r.lines.map((l) => ({
    lines: [l],
    cells: new Map([...r.cells].flatMap(([j, ws]) => (ws.some((w) => l.words.includes(w)) ? [[j, ws.filter((w) => l.words.includes(w))] as const] : []))),
    doubt: r.doubt,
  }));

/** The columns of a line whose words run over more than one: each run of words in the column its left side is in. */
function runsAt(row: Row, spans: readonly Span[]): Map<number, Word[]> {
  const out = new Map<number, Word[]>();
  let at = 0;
  row.words.forEach((w, k) => {
    const prior = row.words[k - 1];
    if (prior === undefined || w.x0 - prior.x1 > 0.8 * w.size) {
      const far = spans.map((s) => (w.x0 >= s.x0 - 2 && w.x0 <= s.x1 ? 0 : Math.min(Math.abs(w.x0 - s.x0), Math.abs(w.x0 - s.x1))));
      at = far.indexOf(Math.min(...far));
    }
    out.set(at, [...(out.get(at) ?? []), w]);
  });
  return out;
}

/** A table's lines on one page as rows and columns; null where its words do not fall into columns. `before`: the columns of the one that goes on here from the page before. */
export function columnedTable(lines: readonly TextLine[], page: PageModel, n: number, face: FaceOf, before: readonly Span[] | null): RawTable | null {
  if (lines.some((l) => l.dir !== 0)) return null;
  const { rows } = rowsWithout(lines);
  const heads = headLines(rows, page, n, face);
  const columns = columnsOf(rows, page, heads, before);
  if (columns === null) return null;
  const { spans } = columns;
  const ruled = columns.by === "rules";
  const body = rows.slice(heads);
  const at = new Map<Word, number>();
  const crossing = new Set<Row>();
  for (const r of body) {
    const its = columns.by === "strips" ? inGutters(r.words, spans) : placed(r.words, spans);
    if (its === null) crossing.add(r);
    else r.words.forEach((w, k) => at.set(w, its[k] ?? 0));
  }
  if (crossing.size > 0.25 * body.length) return null;
  const shaded = page.fills.filter((f) => !/^#?f{6}$/iu.test(f.color));
  const across = acrossOf(page.strokes, shaded, spans);
  const whole = body.filter((r) => !crossing.has(r));
  const byColumn = (ls: readonly Row[]): Map<number, Word[]> => {
    const cells = new Map<number, Word[]>();
    for (const w of ls.flatMap((l) => l.words)) cells.set(at.get(w) ?? 0, [...(cells.get(at.get(w) ?? 0) ?? []), w]);
    return cells;
  };
  // Rules under few of the lines part groups of rows, not each: how lines are pitched is then `wrapped`'s to say.
  const edges = whole.filter((r, k) => k > 0 && across.some((y) => y > (whole[k - 1]?.base ?? 0) && y <= r.top + 1)).length;
  const single = whole.map((r): BodyRow => ({ lines: [r], cells: byColumn([r]), doubt: null }));
  const parted = ruled || edges >= 0.3 * (whole.length - 1);
  const cellwise = parted ? null : cellRows(whole, spans, at);
  const groups = cellwise ?? (parted || pitchOf(single, spans.length) === null ? rowGroups(whole, across, { spans, ruled, at }) : whole.map((r) => [r]));
  const read = [
    ...groups.map((ls): BodyRow => ({ lines: [...ls], cells: byColumn(ls), doubt: null })),
    ...[...crossing].map((r): BodyRow => {
      const cells = runsAt(r, spans);
      return { lines: [r], cells, doubt: cells.size === 1 ? null : `"${wordsText(r.words)}" runs over the columns` };
    }),
  ].sort((a, b) => (a.lines[0]?.base ?? 0) - (b.lines[0]?.base ?? 0));
  const joined = cellwise !== null || (ruled && !read.some((r) => r.lines.length > 1 && stacked(r))) ? read : wrapped(besideOne(ruled ? read.flatMap((r) => (stacked(r) ? linesOf(r) : [r])) : read), spans);
  const crowded = joined.filter((r) => [...r.cells.values()].some((ws) => valuesTogether(ws) > 1));
  if (crowded.length > 0.25 * joined.length) return null;
  const head = heads === 0 ? { rows: 0, cells: [] } : headCells(rows.slice(0, heads), spans, page.strokes);
  const paged = (ws: readonly Word[]) => ws.map((w) => ({ ...w, page: n }));
  const cells: RawCell[] = [
    ...head.cells.map(({ unsure: _, words, ...c }) => ({ ...c, words: paged(words) })),
    ...joined.flatMap((r, k) => [...r.cells].map(([col, ws]) => ({ row: head.rows + k, col, rows: 1, cols: 1, words: paged(ws) }))),
  ];
  if (before === null && !isTable(cells)) return null;
  const doubts = [
    ...head.cells.flatMap((c) => (c.unsure ? [{ row: c.row, col: c.col, why: `"${wordsText(c.words)}" may head other columns than those it stands over` }] : [])),
    ...joined.flatMap((r, k) => {
      const first = Math.min(...columnsHeld(r));
      const two = [...r.cells].filter(([, ws]) => valuesTogether(ws) > 1).map(([col, ws]) => ({ row: head.rows + k, col, why: `"${wordsText(ws)}" may be two cells' words` }));
      return [...(r.doubt === null ? [] : [{ row: head.rows + k, col: first, why: r.doubt }]), ...two];
    }),
  ];
  return { page: n, last: n, rows: head.rows + joined.length, cols: spans.length, cells, head: heads === 0 ? null : head.rows, caption: "", lines: new Set(lines), doubts, across: crossing.size > 0, ruled, part: null };
}
