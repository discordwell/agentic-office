// The printed text a label finder reads: each horizontal line a person sees, as PDFium's characters, cut into pieces at
// dot and underscore leaders, at word gaps wider than a tab stop, and at every widget drawn across the line, so "(c)
// [box] Single" gives "(c)" left of the box and "Single" right of it. Characters inside a widget's box are that
// widget's hint, such as "mm/dd/yyyy". A piece remembers where a leader after it ends: a label whose dots run up to its
// box reaches the box. A line of leader dots alone is kept as a leader, which joins what it runs between.
import type { EngineDoc } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import { isGenerated, type EngineChar, type PageModel, type TextLine } from "../read/index.ts";

export interface Piece {
  /** The line's index in its page's lines. */
  readonly line: number;
  readonly text: string;
  readonly rect: Rect;
  /** Where the piece's words, and a leader after them, end. */
  readonly reach: number;
  /** A leader runs from the piece before it on its line to this one. */
  readonly led: boolean;
  /** The size of the line's text, in points. */
  readonly size: number;
  readonly bold: boolean;
  /** The line is inside a paragraph of three lines or more, neither its first nor its last: running text, no label. */
  readonly inPara: boolean;
}
export interface PageText {
  /** The pieces outside every widget. */
  readonly pieces: readonly Piece[];
  /** Runs of leader dots or underscores alone, which join a label to what follows it on its band. */
  readonly leaders: readonly Rect[];
  /** By widget index: the pieces inside its box. */
  readonly inside: ReadonlyMap<number, readonly Piece[]>;
}

// Three dots or more with blanks between them, three underscores or more, two ellipses or more, or the arrow that
// points from a label to its box.
const LEADER_RUN = /(?:\.\s*){3,}|_{3,}|(?:…\s*){2,}|[▶►▸]+/gu;
const WORDY = /[\p{L}\p{N}]/u;
const GAP_EM = 1.2;
// Glyph boxes are tight, so a word gap is read from PDFium's own blanks between two glyphs; only glyphs out of order,
// or this far apart, are parted by their distance.
const SPACE_EM = 0.3;
const FAR_EM = 0.6;

interface Glyph {
  /** PDFium's index of the character. */
  readonly i: number;
  readonly ch: string;
  readonly rect: Rect;
  readonly bold: boolean;
}

const centre = (r: Rect): { x: number; y: number } => ({
  x: (r.x0 + r.x1) / 2,
  y: (r.top + r.bottom) / 2,
});
const holds = (r: Rect, c: { x: number; y: number }): boolean =>
  c.x > r.x0 && c.x < r.x1 && c.y > r.top && c.y < r.bottom;

/** A line's characters in reading order: each span's from PDFium's own, those that sit inside the span's box. */
function glyphsOf(line: TextLine, chars: readonly EngineChar[]): Glyph[] {
  const out: Glyph[] = [];
  for (const s of line.spans) {
    const box = {
      x0: s.rect.x0 - 1,
      top: s.rect.top - 1,
      x1: s.rect.x1 + 1,
      bottom: s.rect.bottom + 1,
    };
    for (let i = s.chars.first; i < s.chars.first + s.chars.count; i++) {
      const c = chars[i];
      if (c === undefined || isGenerated(c) || c.ch.trim() === "") continue;
      if (!holds(box, centre(c.rect))) continue;
      out.push({ i, ch: c.ch === "\u0002" ? "-" : c.ch, rect: c.rect, bold: s.bold });
    }
  }
  return out.sort((a, b) => a.rect.x0 - b.rect.x0);
}

/**
 * Runs of glyphs with no widget between them, no edge of a ruled box across their line between them, and no gap wider
 * than GAP_EM; each run in a widget or outside all. A glyph is in a widget by its own middle across and its line's
 * middle down (`y`): a line a box's edge cuts goes whole to one side, not glyph by glyph into both. A table's two
 * headings set close in neighbouring cells are two runs, each its own column's.
 */
function runsOf(
  glyphs: readonly Glyph[],
  widgets: readonly Rect[],
  boxes: typeof widgets,
  size: number,
  y: number,
): { run: Glyph[]; widget: number }[] {
  const out: { run: Glyph[]; widget: number }[] = [];
  let cur: Glyph[] = [];
  let curIn = -1;
  for (const g of glyphs) {
    const c = { x: centre(g.rect).x, y };
    const inW = widgets.findIndex((w) => holds(w, c));
    const prev = cur.at(-1);
    const between =
      prev !== undefined &&
      widgets.some(
        (w) => w.x0 >= prev.rect.x1 - 1 && w.x1 <= g.rect.x0 + 1 && w.top < c.y && w.bottom > c.y,
      );
    const far = prev !== undefined && g.rect.x0 - prev.rect.x1 > GAP_EM * size;
    const ruled =
      prev !== undefined &&
      boxes.some(
        (b) =>
          b.top < y &&
          b.bottom > y &&
          [b.x0, b.x1].some((x) => x >= prev.rect.x1 - 0.5 && x <= g.rect.x0 + 0.5),
      );
    if (prev !== undefined && (inW !== curIn || between || far || ruled)) {
      out.push({ run: cur, widget: curIn });
      cur = [];
    }
    cur.push(g);
    curIn = inW;
  }
  if (cur.length > 0) out.push({ run: cur, widget: curIn });
  return out;
}

/** Whether a word gap parts two glyphs that follow each other on a line. */
function parted(prev: Glyph, g: Glyph, chars: readonly EngineChar[], size: number): boolean {
  const gap = g.rect.x0 - prev.rect.x1;
  if (gap > FAR_EM * size) return true;
  if (g.i <= prev.i) return gap > SPACE_EM * size;
  for (let k = prev.i + 1; k < g.i; k++) if ((chars[k]?.ch ?? "").trim() === "") return true;
  return false;
}

/** A run's text with a blank where its glyphs part by a word gap, and each text position's glyph. */
function spell(
  run: readonly Glyph[],
  chars: readonly EngineChar[],
  size: number,
): { text: string; at: Glyph[] } {
  let text = "";
  const at: Glyph[] = [];
  run.forEach((g, i) => {
    const prev = run[i - 1];
    if (prev !== undefined && parted(prev, g, chars, size)) {
      text += " ";
      at.push(prev);
    }
    text += g.ch;
    at.push(g);
  });
  return { text, at };
}

/** A run cut at its leaders into pieces, each with the reach of the leader after it. */
function piecesOf(
  run: readonly Glyph[],
  chars: readonly EngineChar[],
  line: number,
  size: number,
  inPara: boolean,
): Piece[] {
  const { text, at } = spell(run, chars, size);
  const out: Piece[] = [];
  const top = Math.min(...run.map((g) => g.rect.top));
  const bottom = Math.max(...run.map((g) => g.rect.bottom));
  let from = 0;
  let led = false;
  const push = (to: number, reach: number | null): void => {
    const part = text.slice(from, to);
    const lead = part.length - part.trimStart().length;
    const trimmed = part.trim();
    const glyphs = at.slice(from + lead, from + lead + trimmed.length);
    const first = glyphs[0];
    const last = glyphs.at(-1);
    if (!WORDY.test(trimmed) || first === undefined || last === undefined) return;
    out.push({
      line,
      text: trimmed,
      rect: { x0: first.rect.x0, top, x1: last.rect.x1, bottom },
      reach: reach ?? last.rect.x1,
      led,
      size,
      bold: glyphs.every((g) => g.bold || !/\p{L}/u.test(g.ch)),
      inPara,
    });
  };
  for (const m of text.matchAll(LEADER_RUN)) {
    const end = at[m.index + m[0].length - 1];
    push(m.index, end?.rect.x1 ?? null);
    from = m.index + m[0].length;
    led = true;
  }
  push(text.length, null);
  return out;
}

/** The pieces of every horizontal line a person sees on the page, cut by its widgets, and its leaders. */
export async function pageText(
  engine: EngineDoc,
  page: PageModel,
  index: number,
  widgets: readonly Rect[],
  boxes: typeof widgets = [],
): Promise<PageText> {
  const chars = index < engine.pageCount ? await engine.chars(index) : [];
  // A line a person sees: drawn, and not all in white. Block membership is not asked: the block reader leaves some
  // form lines out of every block, such as "Add lines 5 and 6 and enter the result" on Form 9465.
  const seen = new Set(
    page.lines.flatMap((l, i) =>
      !l.invisible && l.spans.some((s) => s.color.toLowerCase() !== "#ffffff") ? [i] : [],
    ),
  );
  // Running text: the inner lines of a paragraph of three lines or more, each of four words or more; not a column of
  // labels the block reader took for one, each line of it ending where a box on its band starts.
  const words = (i: number): number =>
    (page.lines[i]?.spans.map((s) => s.text).join(" ") ?? "").split(/\s+/u).filter((w) => w !== "")
      .length;
  const boxed = (i: number): boolean => {
    const r = page.lines[i]?.rect;
    return r !== undefined && widgets.some((w) => w.top < r.bottom && w.bottom > r.top && w.x0 >= r.x1 - 2);
  };
  const inPara = new Set(
    page.blocks.flatMap((b) =>
      (b.kind === "paragraph" || b.kind === "list_item") && b.lines.length >= 3 && !b.lines.every(boxed)
        ? b.lines.slice(1, -1).filter((i) => words(i) >= 4)
        : [],
    ),
  );
  const pieces: Piece[] = [];
  const leaders: Rect[] = [];
  const inside = new Map<number, Piece[]>();
  page.lines.forEach((line, i) => {
    if (line.dir !== 0) return;
    const size = Math.max(1, ...line.spans.map((s) => s.size));
    // Dots set far apart fall into runs of one; the runs of dots alone on a line, close in turn, are one leader.
    const dots = { x0: 0, x1: 0, n: 0 };
    const endDots = (): void => {
      if (dots.n >= 2)
        leaders.push({ x0: dots.x0, top: line.rect.top, x1: dots.x1, bottom: line.rect.bottom });
      dots.n = 0;
    };
    const middle = (line.rect.top + line.rect.bottom) / 2;
    for (const { run, widget } of runsOf(glyphsOf(line, chars), widgets, boxes, size, middle)) {
      const made = seen.has(i) ? piecesOf(run, chars, i, size, inPara.has(i)) : [];
      const x0 = Math.min(...run.map((g) => g.rect.x0));
      const x1 = Math.max(...run.map((g) => g.rect.x1));
      if (widget < 0 && made.length === 0 && run.every((g) => /[._…]/u.test(g.ch))) {
        if (dots.n === 0 || x0 - dots.x1 > 3 * size) {
          endDots();
          dots.x0 = x0;
        }
        dots.x1 = x1;
        dots.n += run.length;
        continue;
      }
      endDots();
      if (widget >= 0) inside.set(widget, [...(inside.get(widget) ?? []), ...made]);
      else pieces.push(...made);
    }
    endDots();
  });
  return { pieces, leaders, inside };
}

/** The body size of a page: the size most of its characters are set in. */
export function bodySizeOf(pieces: readonly Piece[]): number {
  const bySize = new Map<number, number>();
  for (const p of pieces) bySize.set(p.size, (bySize.get(p.size) ?? 0) + p.text.length);
  let best = 10;
  let most = 0;
  for (const [s, n] of bySize)
    if (n > most) {
      best = s;
      most = n;
    }
  return best;
}
