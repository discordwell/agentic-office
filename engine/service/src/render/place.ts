// Where the draft's blocks fall on the drawn pages. A page's body is its lines inside the text area, less the running
// heads and feet; the body lines, in the order the converter wrote them, make one text stream, and each block is
// found in it by the longest start of its text after the block before (pages.ts). A block found too weakly is left
// unplaced: every note built on a placement then says nothing of it.
import type { Rect } from "@agentic-office/types";
import type { DrawnLine, DrawnPage } from "./facts.ts";
import { keyOf, longestStart, normal, SHORTEST, STRONG } from "./pages.ts";

/** The text area's distance from each edge of the page, in points. */
export interface Margins {
  readonly top: number;
  readonly bottom: number;
  readonly left: number;
  readonly right: number;
}

/** A running head or foot is drawn in this share of the page's top or bottom, at one height, digits aside, on more
 * than one page: like paragraphs set like lines at like heights in mid-page too, so no rule reaches the middle. */
const RUNNING_BAND = 0.12;
/** With no header or footer text to match, a line must repeat on more than this many pages to be running. */
const RUNNING_PAGES = 2;

const runningKey = (l: DrawnLine): string =>
  `${Math.round(l.rect.top)}|${l.text.replace(/\d+/gu, "#")}`;
/** The words of a running line or of a header's text, digits and spacing aside, which a page number changes. */
export const runningText = (text: string): string => normal(text).replace(/\d+/gu, "");

/**
 * Each page's body lines, in the converter's order: inside the text area when the margins are known, less the
 * running heads and feet. `running` is the file's header and footer texts (runningText): a line in the page's top or
 * bottom band that repeats is running when one of them holds its words, or with none given, when it repeats on more
 * than RUNNING_PAGES pages.
 */
export function bodyLines(
  pages: readonly DrawnPage[],
  margins: Margins | null,
  running: readonly string[] = [],
): readonly (readonly DrawnLine[])[] {
  const band = (l: DrawnLine, p: DrawnPage): boolean =>
    l.rect.bottom <= p.h * RUNNING_BAND || l.rect.top >= p.h * (1 - RUNNING_BAND);
  const seen = new Map<string, number>();
  for (const p of pages)
    for (const k of new Set(p.lines.filter((l) => band(l, p)).map(runningKey)))
      seen.set(k, (seen.get(k) ?? 0) + 1);
  const isRunning = (l: DrawnLine, p: DrawnPage): boolean => {
    if (!band(l, p)) return false;
    const pagesWith = seen.get(runningKey(l)) ?? 0;
    if (running.length === 0) return pagesWith > RUNNING_PAGES;
    const words = runningText(l.text);
    return (
      (pagesWith > 1 || pages.length === 1) &&
      words !== "" &&
      running.some((r) => r.includes(words))
    );
  };
  const inside = (l: DrawnLine, p: DrawnPage): boolean => {
    if (margins === null) return true;
    const mid = (l.rect.top + l.rect.bottom) / 2;
    return mid >= margins.top && mid <= p.h - margins.bottom;
  };
  return pages.map((p) => p.lines.filter((l) => inside(l, p) && !isRunning(l, p)));
}

/** A body line with its place in the stream. */
export interface StreamLine {
  readonly page: number;
  readonly line: DrawnLine;
  readonly from: number;
  readonly to: number;
}

/** Where a block's text starts in the stream, and where its contiguous match ends. */
export interface Located {
  readonly page: number;
  readonly from: number;
  readonly to: number;
  /** The whole of the block's text matched where it starts. */
  readonly whole: boolean;
}

export interface Placement {
  readonly stream: string;
  readonly lines: readonly StreamLine[];
  readonly located: ReadonlyMap<string, Located>;
  /** The page a stream offset is on. */
  pageAt(at: number): number;
  /** The body lines that hold any of the stream between `from` and `to`. */
  linesIn(from: number, to: number): readonly StreamLine[];
  /** Of each of those lines, the part its characters between `from` and `to` take, at the line's height. */
  partsIn(from: number, to: number): readonly Rect[];
}

/** The part of a line its stream between `from` and `to` takes; the whole line where its places miss a character. */
function partOf(l: StreamLine, from: number, to: number): Rect {
  const { xs, rect } = l.line;
  if (xs.length !== 2 * (l.to - l.from)) return rect;
  let [x0, x1] = [Number.POSITIVE_INFINITY, Number.NEGATIVE_INFINITY];
  for (let k = Math.max(from, l.from) - l.from; k < Math.min(to, l.to) - l.from; k++) {
    x0 = Math.min(x0, xs[2 * k] ?? x0);
    x1 = Math.max(x1, xs[2 * k + 1] ?? x1);
  }
  return x0 <= x1 ? { ...rect, x0, x1 } : rect;
}

export interface TextBlock {
  readonly anchor: string;
  readonly text: string;
}

export function place(
  body: readonly (readonly DrawnLine[])[],
  blocks: readonly TextBlock[],
): Placement {
  let stream = "";
  const lines: StreamLine[] = [];
  const starts: number[] = [];
  body.forEach((pageLines, i) => {
    starts.push(stream.length);
    for (const line of pageLines) {
      const from = stream.length;
      stream += normal(line.text);
      lines.push({ page: i + 1, line, from, to: stream.length });
    }
  });
  const pageAt = (at: number): number => Math.max(1, starts.findLastIndex((s) => s <= at) + 1);
  const located = new Map<string, Located>();
  let cursor = 0;
  for (const block of blocks) {
    const key = keyOf(block.text);
    if (key.length < SHORTEST) continue;
    const found = longestStart(stream, key, cursor);
    if (found === null || found.length < Math.min(STRONG, key.length)) continue;
    const to = found.at + found.length;
    located.set(block.anchor, {
      page: pageAt(found.at),
      from: found.at,
      to,
      whole: found.length === key.length,
    });
    cursor = to;
  }
  return {
    stream,
    lines,
    located,
    pageAt,
    linesIn: (from, to) => lines.filter((l) => l.to > from && l.from < to),
    partsIn: (from, to) =>
      lines.filter((l) => l.to > from && l.from < to).map((l) => partOf(l, from, to)),
  };
}
