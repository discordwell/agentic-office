// Words a note quotes, found on the page as pdf_read prints it: where they start, and their box on each line they
// cross (notes/resolve.ts).
import type { QuoteInput, RefusalReason } from "@agentic-office/contracts";
import { foldLookalikes, foldMap } from "@agentic-office/contracts/fold";
import {
  tableCells,
  type PageModel,
  type PdfModel,
  type TextLine,
  type TextSpan,
} from "../read/index.ts";

/** A box on the page, as a line's. */
type Box = TextLine["rect"];

export const flat = (s: string): string => foldLookalikes(s).folded.replace(/\s+/gu, " ").trim();

/** The folded text of a line or a span of the page, folded once: every quote of a save is sought in it. */
const folded = new WeakMap<TextLine | TextSpan, string>();
function flatOf(x: TextLine | TextSpan): string {
  const hit = folded.get(x);
  if (hit !== undefined) return hit;
  const out = flat(x.text);
  folded.set(x, out);
  return out;
}

export interface Hit {
  readonly page: PageModel;
  readonly line: number;
  readonly x: number;
  readonly top: number;
  /** The quoted words' box on each line they cross. */
  readonly words: readonly Box[];
  /** The words as found on the page. */
  readonly quoted: string;
}

/**
 * Each character of the span's folded text, as flat() folds it, with its glyph's left and right (TextSpan.xs); null
 * where the boxes do not match its characters.
 */
function glyphsOf(s: TextSpan): (readonly [number, number])[] | null {
  if (s.xs.length !== 2 * s.text.length) return null;
  const m = foldMap(s.text);
  const out: (readonly [number, number])[] = [];
  let blank = false;
  for (let i = 0; i < m.folded.length; i++) {
    const src = m.source[i] ?? 0;
    const box = [s.xs[2 * src] ?? 0, s.xs[2 * src + 1] ?? 0] as const;
    if (/\s/u.test(m.folded[i] ?? "")) {
      blank = true;
      continue;
    }
    const last = out.at(-1);
    if (blank && last !== undefined) out.push([last[1], box[0]]);
    blank = false;
    out.push(box);
  }
  return out;
}

/**
 * The glyph box of a line's folded character `at`, a line that runs across the page as it is shown; null where its span
 * gives none: a line joins its spans by one space, which spans the gap between them.
 */
function glyphOn(line: TextLine, at: number): readonly [number, number] | null {
  if (line.dir === 90 || line.dir === 270) return null;
  let seen = 0;
  for (const [k, s] of line.spans.entries()) {
    const n = flatOf(s).length;
    if (at < seen + n) return glyphsOf(s)?.[at - seen] ?? null;
    const next = line.spans[k + 1];
    if (at === seen + n && next !== undefined) return line.dir === 180 ? [next.rect.x1, s.rect.x0] : [s.rect.x1, next.rect.x0];
    seen += n + 1;
  }
  return null;
}

/** Where on a line its folded text's character `at` sits: its glyph's left, else its span's share before it. */
function xOn(line: TextLine, at: number): number {
  const glyph = glyphOn(line, at);
  if (glyph !== null) return glyph[0];
  let seen = 0;
  for (const s of line.spans) {
    const n = flatOf(s).length;
    if (at <= seen + n) {
      const share = n === 0 ? 0 : (at - seen) / n;
      return s.rect.x0 + (s.rect.x1 - s.rect.x0) * share;
    }
    seen += n + 1;
  }
  return line.rect.x0;
}

/** The box of a line's folded characters from `start` up to `end`, a line that does not run as the page is read. */
function turnedOn(line: TextLine, start: number, end: number, first: readonly [number, number] | null, last: readonly [number, number] | null): Box {
  const r = line.rect;
  if (first !== null && last !== null) return { ...r, x0: Math.min(first[0], last[0]), x1: Math.max(first[1], last[1]) };
  const chars = Math.max(1, flatOf(line).length);
  const [from, to] = line.dir === 90 ? [start / chars, end / chars] : [1 - end / chars, 1 - start / chars];
  if (line.dir === 180) return { ...r, x0: r.x0 + (r.x1 - r.x0) * from, x1: r.x0 + (r.x1 - r.x0) * to };
  return { ...r, top: r.top + (r.bottom - r.top) * from, bottom: r.top + (r.bottom - r.top) * to };
}

/** A run of lines a quote may cross, each with the text that joins it to the line before it, "" for the first. */
type Run = readonly { readonly line: number; readonly join: string }[];

/**
 * The box of `length` folded characters from character `from` of the run's line `i`, one a line they cross: no line
 * holds the text that joins it to the next. A character's place is its glyph's box, as its font sets it; where a span
 * gives none, its span's share, so each end reaches half a character further, inside the line: the read takes the
 * characters whose centres the box holds.
 */
function wordsOn(page: PageModel, run: Run, i: number, from: number, length: number): Box[] {
  const out: Box[] = [];
  let [k, start, left] = [i, from, length];
  while (left > 0 && k < run.length) {
    const line = page.lines[run[k]?.line ?? -1];
    if (line === undefined) break;
    const chars = flatOf(line).length;
    const end = Math.min(chars, start + left);
    const half = (line.rect.x1 - line.rect.x0) / Math.max(1, chars) / 2;
    const first = glyphOn(line, start);
    const last = glyphOn(line, end - 1);
    if (line.dir !== 0 && end > start) out.push(turnedOn(line, start, end, first, last));
    const x0 = first?.[0] ?? Math.max(line.rect.x0, xOn(line, start) - half);
    const x1 = last?.[1] ?? Math.min(line.rect.x1, xOn(line, end) + half);
    if (line.dir === 0 && end > start) out.push({ x0, top: line.rect.top, x1, bottom: line.rect.bottom });
    left -= end - start + (run[k + 1]?.join.length ?? 0);
    [k, start] = [k + 1, 0];
  }
  return out;
}

/** Lines joined by one space, as a block's are. */
const spaced = (lines: readonly number[]): Run =>
  lines.map((line, k) => ({ line, join: k === 0 ? "" : " " }));

/** A table's lines as pages/NN.md prints them: a cell's lines joined by a space, its cells by " | ", its rows by " · ". */
const tableRun = (page: PageModel, lines: readonly number[]): Run =>
  tableCells(page.lines, lines).flatMap((row, r) =>
    row.flatMap((cell, c) =>
      cell.map((line, k) => ({ line, join: k > 0 ? " " : c > 0 ? " | " : r > 0 ? " · " : "" })),
    ),
  );

/**
 * The runs of lines a quote may cross: each block's lines, each table's as pages/NN.md prints it, so a quote over
 * cells or a cell's wrapped label is found, and each line no block holds, alone.
 */
function runsOf(page: PageModel): Run[] {
  const held = new Set(page.blocks.flatMap((b) => b.lines));
  const tables = page.blocks.filter((b) => b.kind === "table");
  return [
    ...page.blocks.map((b) => spaced(b.lines)),
    ...tables.map((b) => tableRun(page, b.lines)),
    ...page.lines.flatMap((_, k) => (held.has(k) ? [] : [spaced([k])])),
  ];
}

/**
 * Where the quote starts, once a line, in line order. A run is searched as its lines' folded texts with what joins
 * them, so a quote over a line break or across a table's cells is found on the line where its words start.
 */
function hitsOn(page: PageModel, quote: string): Hit[] {
  const want = flat(quote);
  const hits = new Map<number, Hit>();
  for (const run of want === "" ? [] : runsOf(page)) {
    const texts = run.map((r) => {
      const line = page.lines[r.line];
      return r.join + (line === undefined ? "" : flatOf(line));
    });
    // Where each line's join starts in the run's text, and where its own text does.
    const starts = [0];
    for (const t of texts) starts.push((starts.at(-1) ?? 0) + t.length);
    const own = (i: number): number => (starts[i] ?? 0) + (run[i]?.join.length ?? 0);
    const joined = texts.join("");
    for (let at = joined.indexOf(want); at >= 0; at = joined.indexOf(want, at + 1)) {
      let i = 0;
      while (i < run.length - 1 && at >= (starts[i + 1] ?? 0)) i++;
      const into = at - own(i);
      const k = run[i]?.line;
      const line = k === undefined ? undefined : page.lines[k];
      if (k !== undefined && line !== undefined && !hits.has(k))
        hits.set(k, {
          page,
          line: k,
          x: xOn(line, Math.max(0, into)),
          top: line.rect.top,
          words: wordsOn(page, run, i, Math.max(0, into), want.length + Math.min(0, into)),
          quoted: quote,
        });
    }
  }
  return [...hits.values()].sort((a, b) => a.line - b.line);
}

/** The first cell of the row a table's line is in, its lines joined by a space; null where the line is in that cell. */
function rowOf(page: PageModel, table: readonly number[], line: number): string | null {
  const first = tableCells(page.lines, table).find((r) => r.some((c) => c.includes(line)))?.[0];
  if (first === undefined || first.includes(line)) return null;
  return first.map((k) => page.lines[k]?.text ?? "").join(" ");
}

export function quoted(model: PdfModel, q: QuoteInput): Hit | RefusalReason {
  const n = q.page === undefined ? null : Number.parseInt(q.page, 10);
  const pages = n === null ? model.pages : model.pages.filter((_, k) => k + 1 === n);
  const hits = pages.flatMap((p) => hitsOn(p, q.text));
  const pick = q.occurrence === undefined ? undefined : hits[q.occurrence - 1];
  if (pick !== undefined) return pick;
  if (hits.length === 1 && hits[0] !== undefined) return hits[0];
  // pages/NN.md starts a heading with "# ", which is not the page's words: a quote copied with it is found without it.
  const bare = q.text.replace(/^# +/u, "");
  if (hits.length === 0 && bare !== q.text) {
    const found = quoted(model, { ...q, text: bare });
    // A refusal names the quote as it was sent, by which a save tells the line it holds for.
    return "code" in found && (found.code === "quote_not_found" || found.code === "quote_ambiguous")
      ? { ...found, quote: q.text }
      : found;
  }
  if (hits.length === 0)
    return { code: "quote_not_found", quote: q.text, page: n, closest: [], onPages: [] };
  return {
    code: "quote_ambiguous",
    quote: q.text,
    matches: hits.flatMap((h, k) => {
      const block = h.page.blocks.find((b) => b.lines.includes(h.line));
      return block === undefined
        ? []
        : [
            {
              page: model.pages.indexOf(h.page) + 1,
              block: block.anchor,
              kind: block.kind,
              occurrence: k + 1,
              context: h.page.lines[h.line]?.text ?? "",
              row: block.kind === "table" ? rowOf(h.page, block.lines, h.line) : null,
            },
          ];
    }),
  };
}
