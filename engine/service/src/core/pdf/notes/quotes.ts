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
 * The glyph box of a line's folded character `at`, a line in the page's reading direction alone; null where its span
 * gives none: a line joins its spans by one space, which spans the gap between them.
 */
function glyphOn(line: TextLine, at: number): readonly [number, number] | null {
  if (line.dir !== 0) return null;
  let seen = 0;
  for (const [k, s] of line.spans.entries()) {
    const n = flat(s.text).length;
    if (at < seen + n) return glyphsOf(s)?.[at - seen] ?? null;
    const next = line.spans[k + 1];
    if (at === seen + n && next !== undefined) return [s.rect.x1, next.rect.x0];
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
    const n = flat(s.text).length;
    if (at <= seen + n) {
      const share = n === 0 ? 0 : (at - seen) / n;
      return s.rect.x0 + (s.rect.x1 - s.rect.x0) * share;
    }
    seen += n + 1;
  }
  return line.rect.x0;
}

/**
 * The box of `length` folded characters from character `from` of the run's line `i`, one a line they cross: a block
 * joins its lines by one space, which no line holds. A character's place is its glyph's box, as its font sets it;
 * where a span gives none, its span's share, so each end reaches half a character further, inside the line: the read
 * takes the characters whose centres the box holds.
 */
function wordsOn(
  page: PageModel,
  run: readonly number[],
  i: number,
  from: number,
  length: number,
): Box[] {
  const out: Box[] = [];
  let [k, start, left] = [i, from, length];
  while (left > 0 && k < run.length) {
    const line = page.lines[run[k] ?? -1];
    if (line === undefined) break;
    const chars = flat(line.text).length;
    const end = Math.min(chars, start + left);
    const half = (line.rect.x1 - line.rect.x0) / Math.max(1, chars) / 2;
    const first = glyphOn(line, start);
    const last = glyphOn(line, end - 1);
    const x0 = first?.[0] ?? Math.max(line.rect.x0, xOn(line, start) - half);
    const x1 = last?.[1] ?? Math.min(line.rect.x1, xOn(line, end) + half);
    if (end > start) out.push({ x0, top: line.rect.top, x1, bottom: line.rect.bottom });
    left -= end - start + 1;
    [k, start] = [k + 1, 0];
  }
  return out;
}

/**
 * The runs of lines a quote may cross: each block's lines, each line no block holds, alone, and each table cell's
 * lines, as a label that wraps in its cell reads.
 */
function runsOf(page: PageModel): (readonly number[])[] {
  const held = new Set(page.blocks.flatMap((b) => b.lines));
  const tables = page.blocks.filter((b) => b.kind === "table");
  return [
    ...page.blocks.map((b) => b.lines),
    ...tables.flatMap((b) => tableCells(page.lines, b.lines).flat().filter((c) => c.length > 1)),
    ...page.lines.flatMap((_, k) => (held.has(k) ? [] : [[k]])),
  ];
}

/**
 * Where the quote starts, once a line, in line order. A block is searched as its lines joined by one space, as
 * pdf_read prints it, so a quote over a line break is found on the line where it starts.
 */
function hitsOn(page: PageModel, quote: string): Hit[] {
  const want = flat(quote);
  const hits = new Map<number, Hit>();
  for (const run of want === "" ? [] : runsOf(page)) {
    const texts = run.map((k) => flat(page.lines[k]?.text ?? ""));
    const joined = texts.join(" ");
    for (let at = joined.indexOf(want); at >= 0; at = joined.indexOf(want, at + 1)) {
      let [i, start] = [0, 0];
      while (i < texts.length - 1 && at > start + (texts[i]?.length ?? 0))
        start += (texts[i++]?.length ?? 0) + 1;
      const k = run[i];
      const line = k === undefined ? undefined : page.lines[k];
      if (k !== undefined && line !== undefined && !hits.has(k))
        hits.set(k, {
          page,
          line: k,
          x: xOn(line, at - start),
          top: line.rect.top,
          words: wordsOn(page, run, i, at - start, want.length),
          quoted: quote,
        });
    }
  }
  return [...hits.values()].sort((a, b) => a.line - b.line);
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
  if (hits.length === 0 && bare !== q.text) return quoted(model, { ...q, text: bare });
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
            },
          ];
    }),
  };
}
