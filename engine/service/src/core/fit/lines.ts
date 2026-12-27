// Line breaking: greedy, at spaces, after hyphens and dashes and between East Asian letters (east-asian.ts); a word
// longer than a line breaks between characters; a:br forces a line; with wrap="none" only a:br breaks. A subset of
// UAX #14, inferred to match PowerPoint on Latin text.
import type { Glyph } from "./measure.ts";

/** PowerPoint's default tab stops, every inch from the text's left edge (inferred from defTabSz's default). */
const TAB = 914_400;

export interface Line {
  /** Where the text starts, from the column's left edge. */
  readonly start: number;
  /** The width of its characters, trailing spaces left out. */
  readonly width: number;
  /** How much of it the spaces and tabs before its first word take. */
  readonly lead: number;
  /** The width it may fill. */
  readonly avail: number;
  /** Its single-spacing height: the tallest character's. */
  readonly lh: number;
  /** The characters it holds, spaces after its last word included; a forced break's is in no line. */
  readonly count: number;
}

export interface BreakOptions {
  /** Where the first line's text starts, and every other line's. */
  readonly first: number;
  readonly rest: number;
  readonly column: number;
  readonly wrap: boolean;
  /** The height of a line that holds no character. */
  readonly emptyLh: number;
}

interface Open {
  start: number;
  x: number;
  visible: number;
  lead: number;
  lh: number;
  count: number;
}

interface State {
  readonly o: BreakOptions;
  readonly lines: Line[];
  cur: Open;
  forcedLast: boolean;
}

const open = (start: number): Open => ({ start, x: 0, visible: 0, lead: 0, lh: 0, count: 0 });
const avail = (s: State): number => Math.max(s.o.column - s.cur.start, 1);

function close(s: State, lh?: number): void {
  const c = s.cur;
  const height = c.count === 0 ? (lh ?? s.o.emptyLh) : Math.max(c.lh, lh ?? 0);
  s.lines.push({ start: c.start, width: c.visible, lead: c.lead, avail: avail(s), lh: height, count: c.count });
  s.cur = open(s.o.rest);
}

function put(s: State, x: Glyph): void {
  if (s.cur.visible === 0) s.cur.lead = s.cur.x;
  s.cur.x += x.w;
  s.cur.visible = s.cur.x;
  s.cur.lh = Math.max(s.cur.lh, x.lh);
  s.cur.count++;
}

/** A word on the line it fits, the next line, or broken between characters when no line holds it. */
function placeWord(s: State, word: readonly Glyph[]): void {
  const width = word.reduce((n, x) => n + x.w, 0);
  if (s.o.wrap && s.cur.count > 0 && s.cur.x + width > avail(s)) close(s);
  if (!s.o.wrap || s.cur.count > 0 || width <= avail(s)) {
    for (const x of word) put(s, x);
    return;
  }
  for (const x of word) {
    if (s.cur.count > 0 && s.cur.x + x.w > avail(s)) close(s);
    put(s, x);
  }
}

/** The character that ended the word: a space or tab moves the pen, a:br closes the line. */
function placeStop(s: State, stop: Glyph | undefined): void {
  s.forcedLast = stop?.brk === "forced";
  if (stop === undefined) return;
  if (stop.brk === "forced") close(s, stop.lh);
  if (stop.brk !== "space" && stop.brk !== "tab") return;
  const at = s.cur.start + s.cur.x;
  s.cur.x = stop.brk === "tab" ? (Math.floor(at / TAB) + 1) * TAB - s.cur.start : s.cur.x + stop.w;
  s.cur.lh = Math.max(s.cur.lh, stop.lh);
  s.cur.count++;
}

export function breakLines(g: readonly Glyph[], o: BreakOptions): Line[] {
  const s: State = { o, lines: [], cur: open(o.first), forcedLast: false };
  for (let i = 0; i < g.length;) {
    let j = i;
    while (j < g.length && g[j]?.brk === "none") j++;
    const stop = g[j];
    const held = stop?.brk === "after" || stop?.brk === "between";
    placeWord(s, g.slice(i, held ? j + 1 : j));
    placeStop(s, held ? undefined : stop);
    i = j + 1;
  }
  if (s.cur.count > 0 || s.lines.length === 0 || s.forcedLast) close(s);
  return s.lines;
}
