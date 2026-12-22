// Characters into lines: PDFium's characters grouped by direction, visibility and baseline, ordered along the line, and
// split where a gap is wider than a column gap, or stands in the gutter of two columns set closer (gutters.ts), but
// not where it is set to both edges (justified.ts). A line's spans share a font, size, weight and fill. Characters
// outside the crop box are left out: no person sees them, and hidden.ts counts them.
import type { EngineDoc } from "@agentic-office/contracts";
import type { ObjRef, Rect } from "@agentic-office/types";
import { isBold } from "./bold.ts";
import { fontNamed } from "./fonts.ts";
import { guttersOf, type Gutter } from "./gutters.ts";
import { stretched } from "./justified.ts";
import type { TextLine, TextSpan } from "./model.ts";
import { scriptOf, withScripts } from "./raised.ts";

export type EngineChar = Awaited<ReturnType<EngineDoc["chars"]>>[number];
type Dir = TextLine["dir"];

/** A character the reader keeps: PDFium's index, its direction in display space, and where it sits on its line. */
export interface PlacedChar {
  readonly i: number;
  readonly c: EngineChar;
  readonly dir: Dir;
  /** The baseline, across the line's direction. */
  readonly base: number;
  /** Where the glyph starts and ends along the line's direction. */
  readonly from: number;
  readonly to: number;
  readonly invisible: boolean;
  readonly bold: boolean;
}

/** A line with what block reading needs: its characters, size, weight and where its words start. */
export interface LineInfo extends TextLine {
  readonly chars: readonly PlacedChar[];
  readonly text: string;
  readonly base: number;
  /** The most common font size, by characters. */
  readonly size: number;
  readonly bold: boolean;
  /** Most characters in a font named italic or oblique. */
  readonly italic: boolean;
}

const ITALIC_NAME = /italic|oblique/iu;
// Wider than any word gap of justified text, narrower than a column gutter or a form's tab stop (inferred).
const SPLIT_GAP_EM = 1.6;
const LETTER = /\p{L}/u;
const SPACE_GAP_EM = 0.22;
const MARKER = /^(?:[•◦▪▫‣⁃●○■□\-–—*]|\(?\d{1,3}[.)]|\(?[a-zA-Z][.)]|\([ivxlcIVXLC]+\)|§+)$/u;

/** A letter of a script written to the left, as Hebrew's and Arabic's are. */
export const runsLeft = (ch: string): boolean =>
  /[\p{Script=Hebrew}\p{Script=Arabic}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Nko}]/u.test(ch) && LETTER.test(ch);

const isSpace = (ch: string): boolean => /^\s*$/u.test(ch);
/** PDFium's own characters between lines carry no object and no render mode. */
export const isGenerated = (c: EngineChar): boolean => c.obj === -1 && c.mode === -1;

/** A character's direction in display space, clockwise: PDFium's angle, which turns the same way, then /Rotate. */
function dirOf(angle: number, rotate: number): Dir {
  const quarter = Math.round(angle / 90) * 90;
  return ((((rotate + quarter) % 360) + 360) % 360) as Dir;
}

export function outsideCrop(r: Rect, w: number, h: number): boolean {
  return r.x1 <= 0 || r.x0 >= w || r.bottom <= 0 || r.top >= h;
}

function place(i: number, c: EngineChar, rotate: number): PlacedChar {
  const dir = dirOf(c.angle < 0 ? 0 : c.angle, rotate);
  const across = dir === 0 || dir === 180;
  const r = c.rect;
  const [from, to] =
    dir === 0
      ? [r.x0, r.x1]
      : dir === 180
        ? [-r.x1, -r.x0]
        : dir === 90
          ? [r.top, r.bottom]
          : [-r.bottom, -r.top];
  return {
    i,
    c,
    dir,
    base: across ? c.origin.y : c.origin.x,
    from,
    to,
    invisible: c.mode === 3 || c.mode === 7 || c.alpha === 0,
    bold: isBold(c.font, c.weight),
  };
}

/** The characters a page shows text with: no generated character, no blank, nothing outside the crop box. */
export function placedChars(
  chars: readonly EngineChar[],
  page: { readonly w: number; readonly h: number; readonly rotate: number },
): PlacedChar[] {
  const out: PlacedChar[] = [];
  chars.forEach((c, i) => {
    if (isGenerated(c) || isSpace(c.ch) || outsideCrop(c.rect, page.w, page.h)) return;
    // PDFium reports a hyphen that ends a line as U+0002.
    out.push(place(i, c.ch === "\u0002" ? { ...c, ch: "-" } : c, page.rotate));
  });
  return out;
}

/**
 * Characters of one direction and visibility sharing a baseline, within a third of an em, or within six tenths where
 * the higher one is set much smaller, as a superscript or a footnote's mark is; each group then ordered along its
 * line, so a superscript on its own baseline still falls between its neighbours. A much smaller character under the
 * line is of it only while its top is above the line's baseline, as a subscript's is, so within seven tenths of its
 * own em: further down it is the next line, as a caption under a large figure is.
 */
function baselineGroups(chars: readonly PlacedChar[]): PlacedChar[][] {
  const sorted = [...chars].sort(
    (a, b) =>
      a.dir - b.dir ||
      Number(a.invisible) - Number(b.invisible) ||
      a.base - b.base ||
      a.from - b.from,
  );
  const groups: PlacedChar[][] = [];
  let group: PlacedChar[] = [];
  let sum = 0;
  for (const p of sorted) {
    const head = group[0];
    const mean = sum / Math.max(1, group.length);
    const [big, small] = [
      Math.max(p.c.size, head?.c.size ?? 0),
      Math.min(p.c.size, head?.c.size ?? 0),
    ];
    const under = head !== undefined && p.c.size < head.c.size;
    const tol = Math.max(1, small >= 0.8 * big ? 0.33 * big : under ? 0.7 * small : 0.6 * big);
    if (
      head !== undefined &&
      (head.dir !== p.dir || head.invisible !== p.invisible || Math.abs(p.base - mean) > tol)
    ) {
      groups.push(group);
      group = [];
      sum = 0;
    }
    group.push(p);
    sum += p.base;
  }
  if (group.length > 0) groups.push(group);
  return groups.map((g) => g.sort((a, b) => a.from - b.from));
}

/**
 * Whether the content draws a blank between two neighbours, one of them a letter that runs to the left: PDFium's order
 * goes from the right letter to the left one there, and round a number, so the blank is next to either.
 */
function blankBetween(a: PlacedChar, b: PlacedChar, all: readonly EngineChar[]): boolean {
  return [a.i - 1, a.i + 1, b.i - 1, b.i + 1].some((k) => {
    const c = all[k];
    if (c === undefined || c.ch !== " " || isGenerated(c)) return false;
    const mid = (c.rect.x0 + c.rect.x1) / 2;
    return a.dir === 0 && mid > a.to - 1 && mid < b.from + 1;
  });
}

/**
 * Whether a space separates two neighbours. Next to each other in PDFium's order, only a blank between them, which
 * PDFium generates for a word gap the content draws without one: a tight glyph box makes gaps unreliable. Out of
 * order, a gap wider than a quarter em.
 */
function spaced(a: PlacedChar, b: PlacedChar, all: readonly EngineChar[]): boolean {
  const step = b.i - a.i;
  if (runsLeft(a.c.ch) || runsLeft(b.c.ch)) {
    const next = step <= -1 && step >= -3;
    if (blankBetween(a, b, all) || (next && all.slice(b.i + 1, a.i).some((c) => isSpace(c.ch)))) return true;
    return b.from - a.to > (next ? 0.8 : SPACE_GAP_EM) * Math.max(a.c.size, b.c.size);
  }
  // PDFium ends a line where a script leaves the baseline or the words go back to it: no space.
  const script = scriptOf(a, b) || scriptOf(b, a);
  if (step >= 1 && step <= 3 && !(script && all.slice(a.i + 1, b.i).every((c) => /^[\r\n]$/u.test(c.ch)))) {
    for (let k = a.i + 1; k < b.i; k++) if (isSpace(all[k]?.ch ?? "x")) return true;
    return b.from - a.to > 0.8 * Math.max(a.c.size, b.c.size);
  }
  return b.from - a.to > SPACE_GAP_EM * Math.max(a.c.size, b.c.size);
}

/**
 * A gap wide enough to part two lines: past a gutter's width, or narrower where the font or its size changes, as
 * between a margin note and the heading beside it. An OCR layer sizes each word to its box, so there only width counts.
 */
function wide(last: PlacedChar, p: PlacedChar): boolean {
  const gap = p.from - last.to;
  const em = Math.max(last.c.size, p.c.size);
  if (gap > SPLIT_GAP_EM * em) return true;
  const changed = em > 1.15 * Math.min(last.c.size, p.c.size) || last.c.font !== p.c.font;
  return !p.invisible && changed && gap > 0.3 * em;
}

/** The baseline groups just above and below a group, within a line and a half: where a gutter would also be empty. */
function neighbours(
  group: readonly PlacedChar[],
  groups: readonly (readonly PlacedChar[])[],
): (readonly PlacedChar[])[] {
  const head = group[0];
  if (head === undefined) return [];
  const reach = 1.6 * head.c.size;
  return groups.filter((g) => {
    const h = g[0];
    return (
      g !== group && h !== undefined && h.dir === head.dir && Math.abs(h.base - head.base) <= reach
    );
  });
}

/**
 * A gap is a gutter when the neighbouring lines leave some stretch of it, `min` wide, empty too: a justified line's
 * wide word gap has text above and below it; a column's or a table's does not, though an indented first line or a
 * longer cell reaches into its edge.
 */
function gutter(
  from: number,
  to: number,
  near: readonly (readonly PlacedChar[])[],
  min: number,
): boolean {
  const covered = near
    .flat()
    .filter((p) => p.to > from && p.from < to)
    .map((p) => [Math.max(p.from, from), Math.min(p.to, to)] as const)
    .sort((x, y) => x[0] - y[0]);
  let reach = from;
  for (const [a, b] of covered) {
    if (a - reach >= min) return true;
    reach = Math.max(reach, b);
  }
  return to - reach >= min;
}

/** A list marker alone, after any quotation marks an amending text opens with: its item's text follows a tab. */
const markerOnly = (left: readonly string[]): boolean =>
  left.length === 1 && MARKER.test((left[0] ?? "").replace(/^[‘’“”„‚'"«»]+/u, ""));

/** Whether two neighbours stand on the two sides of a gutter between columns. */
const across = (a: PlacedChar, b: PlacedChar, gutters: readonly Gutter[]): boolean =>
  gutters.some((g) => a.to <= g.from + 0.1 && b.from >= g.to - 0.1 && b.base >= g.first - 1 && b.base <= g.last + 1);

/** A run cut before each character `apart` tells from the one before it, but not after a list marker alone. */
function cutAt(run: readonly PlacedChar[], all: readonly EngineChar[], apart: (a: PlacedChar, b: PlacedChar) => boolean): PlacedChar[][] {
  const out: PlacedChar[][] = [];
  for (const p of run) {
    const cur = out.at(-1);
    const last = cur?.at(-1);
    if (cur === undefined || (last !== undefined && apart(last, p) && !markerOnly(words(cur, all)))) out.push([p]);
    else cur.push(p);
  }
  return out;
}

/** One baseline group cut at the gutters between columns, then at each wide gap that is a gutter to the lines beside. */
function splitAtGaps(group: readonly PlacedChar[], all: readonly EngineChar[], near: readonly (readonly PlacedChar[])[], gutters: readonly Gutter[]): PlacedChar[][] {
  return cutAt(group, all, (a, b) => across(a, b, gutters)).flatMap((part) => {
    const goes = stretched(part, near);
    return cutAt(part, all, (a, b) => wide(a, b) && !goes.has(a.i) && gutter(a.to, b.from, near, 0.6 * b.c.size));
  });
}

/** A line's largest size: small capitals and superscripts do not shrink their line. */
const lineSize = (run: readonly PlacedChar[]): number =>
  Math.max(...run.map((p) => Math.round(p.c.size * 10) / 10));

function words(run: readonly PlacedChar[], all: readonly EngineChar[]): string[] {
  let text = "";
  run.forEach((p, k) => {
    const prev = run[k - 1];
    if (prev !== undefined && spaced(prev, p, all)) text += " ";
    text += p.c.ch;
  });
  return text.split(" ");
}

/**
 * The spans of a line's text, as `words` builds it, whose characters `covered` holds: a run of covered characters, the
 * blanks between them included, is one span.
 */
export function coveredSpans(
  line: LineInfo,
  covered: ReadonlySet<number>,
  all: readonly EngineChar[],
): { from: number; to: number }[] {
  const out: { from: number; to: number }[] = [];
  let at = 0;
  line.chars.forEach((p, k) => {
    const prev = line.chars[k - 1];
    if (prev !== undefined && spaced(prev, p, all)) at += 1;
    const last = out.at(-1);
    if (covered.has(p.i) && p.c.ch.trim() !== "") {
      if (last !== undefined && last.to >= at - 1 && covered.has(prev?.i ?? -1))
        last.to = at + p.c.ch.length;
      else out.push({ from: at, to: at + p.c.ch.length });
    }
    at += p.c.ch.length;
  });
  return out;
}

const union = (rects: readonly Rect[]): Rect => ({
  x0: Math.min(...rects.map((r) => r.x0)),
  top: Math.min(...rects.map((r) => r.top)),
  x1: Math.max(...rects.map((r) => r.x1)),
  bottom: Math.max(...rects.map((r) => r.bottom)),
});

const spanKey = (p: PlacedChar): string =>
  `${p.c.font}|${Math.round(p.c.size * 10)}|${p.bold ? 1 : 0}|${p.c.color}`;

/** A line's baseline: that of its characters of its own size, a script's left out. */
function baseOf(run: readonly PlacedChar[]): number {
  const size = lineSize(run);
  const own = run.filter((p) => p.c.size >= 0.9 * size);
  return own.reduce((n, p) => n + p.base, 0) / own.length;
}

function spansOf(
  run: readonly PlacedChar[],
  all: readonly EngineChar[],
  fonts: ReadonlyMap<ObjRef, string>,
): TextSpan[] {
  const base = baseOf(run);
  const spans: TextSpan[] = [];
  let cur: PlacedChar[] = [];
  let text = "";
  let xs: number[] = [];
  const flush = (): void => {
    const head = cur[0];
    if (head === undefined) return;
    const idx = cur.map((p) => p.i);
    const first = Math.min(...idx);
    spans.push({
      text,
      font: fontNamed(fonts, head.c.font),
      size: Math.round(head.c.size * 100) / 100,
      bold: head.bold,
      color: head.c.color,
      rect: union(cur.map((p) => p.c.rect)),
      chars: { first, count: Math.max(...idx) - first + 1 },
      xs,
      rise: (head.dir === 0 || head.dir === 270 ? 1 : -1) * (base - head.base),
    });
    cur = [];
    text = "";
    xs = [];
  };
  run.forEach((p, k) => {
    const prev = run[k - 1];
    const gap = prev !== undefined && spaced(prev, p, all);
    const jump = prev !== undefined && Math.abs(p.i - prev.i) > 3;
    if (prev !== undefined && (spanKey(prev) !== spanKey(p) || jump)) flush();
    else if (gap && prev !== undefined) {
      text += " ";
      xs.push(prev.c.rect.x1, p.c.rect.x0);
    }
    cur.push(p);
    text += p.c.ch;
    for (let u = 0; u < p.c.ch.length; u++) xs.push(p.c.rect.x0, p.c.rect.x1);
  });
  flush();
  return spans;
}

/** A page's lines, in no particular order: blocks.ts orders them. */
export function linesOf(
  chars: readonly EngineChar[],
  placed: readonly PlacedChar[],
  fonts: ReadonlyMap<ObjRef, string>,
): LineInfo[] {
  const groups = withScripts(baselineGroups(placed));
  const gutters = guttersOf(groups);
  return groups.flatMap((group) =>
    splitAtGaps(group, chars, neighbours(group, groups), gutters).map((run): LineInfo => {
      const spans = spansOf(run, chars, fonts);
      const head = run[0] as PlacedChar;
      return {
        rect: union(run.map((p) => p.c.rect)),
        dir: head.dir,
        invisible: head.invisible,
        spans,
        chars: run,
        text: words(run, chars).join(" "),
        // What a box covers needs the page's drawing order: read.ts gives each line its covered spans.
        covered: [],
        base: baseOf(run),
        size: lineSize(run),
        // Bold only when every letter is: a body line that sets a term in bold capitals stays a body line.
        bold:
          run.some((p) => LETTER.test(p.c.ch)) && run.every((p) => p.bold || !LETTER.test(p.c.ch)),
        italic: run.filter((p) => ITALIC_NAME.test(p.c.font)).length * 2 > run.length,
      };
    }),
  );
}
