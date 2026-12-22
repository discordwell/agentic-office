// What a page is to show once its lines are changed: every letter in its place, and the boxes its drawing may differ in.
import type { Rect } from "@agentic-office/types";
import { displaySize, isGenerated } from "../read/index.ts";
import type { Show } from "../content/walk.ts";
import type { LineChange, Page } from "./page.ts";
import { along } from "./side.ts";

/** A letter a page is to show: its size, and where it starts on its baseline. */
export interface PlannedLetter {
  readonly ch: string;
  readonly size: number;
  readonly x: number;
  readonly y: number;
}
/** How far a letter's ink reaches past the box its font gives it, in ems: an italic's tail, an accent. */
const INK = 0.3;

/** The boxes of a line's letters and of its new words. */
export function boxesOf(p: Page, c: LineChange): Rect[] {
  const l = p.page.lines[c.line.line];
  if (l === undefined) return [];
  const box = along(l.rect, c.dir, displaySize(p.page));
  const own = p.lines.at[c.line.line] ?? box;
  const at = { from: Math.min(box.from, own.from), to: Math.max(box.to, own.to) };
  const from = Math.min(at.from, ...c.laid.words.map((w) => w.from), at.from + Math.min(0, ...c.laid.moves.map((m) => m ?? 0)));
  const to = Math.max(at.to, ...c.laid.words.map((w) => w.to), at.to + Math.max(0, ...c.laid.moves.map((m) => m ?? 0)));
  const ink = INK * Math.max(1, ...l.spans.map((s) => s.size));
  const [less, more] = [at.from - from + ink, to - at.to + ink];
  // A large first letter reaches down past its line's own box.
  const changed = c.line.letters.flatMap((x, k) => {
    const down = p.down.get(x.i) ?? 0;
    return c.laid.moves[k] === 0 ? [] : [{ ...x.c.rect, top: x.c.rect.top + down, bottom: x.c.rect.bottom + down }];
  });
  const [x0, x1] = [Math.min(l.rect.x0, ...changed.map((r) => r.x0)), Math.max(l.rect.x1, ...changed.map((r) => r.x1))];
  const [top, bottom] = [Math.min(l.rect.top, ...changed.map((r) => r.top)), Math.max(l.rect.bottom, ...changed.map((r) => r.bottom))];
  if (c.dir === 0) return [{ x0: x0 - less, top: top - ink, x1: x1 + more, bottom: bottom + ink }];
  if (c.dir === 180) return [{ x0: x0 - more, top: top - ink, x1: x1 + less, bottom: bottom + ink }];
  if (c.dir === 90) return [{ x0: x0 - ink, top: top - less, x1: x1 + ink, bottom: bottom + more }];
  return [{ x0: x0 - ink, top: top - more, x1: x1 + ink, bottom: bottom + less }];
}

/** Where the words of a level line stand once it is changed. */
export function nowOf(p: Page, c: LineChange): Rect[] {
  const l = p.page.lines[c.line.line];
  if (l === undefined || c.dir !== 0) return [];
  const { x0, x1, top, bottom } = l.rect;
  return c.laid.words.map((w) => ({ x0: Math.min(x0, w.from), x1: Math.max(x1, w.to), top, bottom }));
}

/**
 * The letters a page is to show once its lines are changed: each it showed, moved or gone, and the new ones. A letter
 * of a changed line, or of a show operator in `placed`, is read where its glyph stands; another where it was read.
 * `gone`: the characters taken out.
 */
export function plannedLetters(p: Page, lines: readonly LineChange[], placed: ReadonlySet<Show>, gone: ReadonlySet<number>): PlannedLetter[] {
  const moved = (c: LineChange, by: number): { x: number; y: number } => {
    const on = c.dir === 0 || c.dir === 90 ? by : -by;
    return c.dir % 180 === 0 ? { x: on, y: 0 } : { x: 0, y: on };
  };
  const at = new Map<number, { x: number; y: number } | null>([...gone].map((i) => [i, null]));
  const fresh: PlannedLetter[] = [];
  for (const c of lines) {
    c.line.letters.forEach((l, k) => {
      const move = c.laid.moves[k] ?? null;
      at.set(l.i, move === null ? null : moved(c, move));
    });
    for (const n of c.laid.words) {
      const like = c.line.letters[n.like];
      const from = like?.glyphs[0]?.from;
      if (like === undefined || from === undefined) continue;
      for (const l of n.letters) {
        const d = moved(c, l.at - (c.space.start[n.like] ?? 0));
        if (l.ch.trim() !== "") fresh.push({ ch: l.ch, size: like.c.size, x: from.x + d.x, y: from.y + d.y + (p.down.get(like.i) ?? 0) });
      }
    }
  }
  const stay = p.chars.flatMap((c, i) => {
    const d = at.has(i) ? (at.get(i) ?? null) : { x: 0, y: 0 };
    if (d === null || isGenerated(c) || c.ch.trim() === "") return [];
    const glyph = p.glyphs[i]?.[0];
    const from = glyph !== undefined && (at.has(i) || placed.has(glyph.show)) ? glyph.from : c.origin;
    return [{ ch: c.ch, size: c.size, x: from.x + d.x, y: from.y + d.y }];
  });
  return [...stay, ...fresh];
}
