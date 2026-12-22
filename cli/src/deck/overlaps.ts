// What a save's receipt says of text drawn over another piece on the slides the save changed: each overlap the slide's
// files show, the engine's ⚑ between two pieces, the folder's words over what the layout or master draws (over.ts) and
// under a piece in front of them (under.ts), with the move or size that clears it. Each is a fault to clear, one the file had before the save too: only a new one
// is marked, since "already so" reads as leave it, and one the save made worse, with how much. Words just above a
// drawing's ink are the same fault as words over it, keyed by the drawing alone.
import { moveAllowance } from "./fit-facts.ts";
import type { DeckBase, Layout } from "./folder.ts";

interface Box {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}
/** A fault a slide file shows: the piece it is on, a key that stays while the fault does, and its line. */
export interface Overlap {
  readonly piece: string;
  readonly key: string;
  readonly text: string;
  readonly line: number;
}

const PIECE = /^ *(\{([a-z0-9]+)\} .*?) · x ([\d.-]+) y ([\d.-]+) w ([\d.-]+) h ([\d.-]+)/u;
/** Words over a drawing, or within PowerPoint's margin above its ink (over.ts), or under a piece in front (under.ts). */
const OVER = /^words (?:over |under |\d+\.\d\d in above )/u;
/** One fault, whatever its distance and the stretch of ink it names: the drawing and its frame. */
const overKey = (fact: string): string =>
  fact.replace(/^words \d+\.\d\d in above /u, "words over ").split(/ \(|, /u)[0] ?? fact;

const IN_FRONT =
  /^ *⚑ (in front of .*\{([a-z0-9]+)\}, overlapping it by ([\d.]+) × ([\d.]+) in.*)$/u;

/** The move a fault's words name to clear it, in inches; null when they name none. */
export const reachOf = (text: string): number | null => {
  const m = /\b(?:up|down|left|right) (\d+\.\d\d) in clears it/u.exec(text);
  return m === null ? null : Number(m[1]);
};

/**
 * A fault's mark in a receipt, against the move that cleared it before the save (`was`, undefined when the file did
 * not have it): new with this save, worse with it by how much, or none when the save left it as it was. `allow`: the
 * most it can have grown by (moveAllowance), null for no bound.
 */
export function sinceSave(was: number | null | undefined, text: string, allow: number | null = null): string {
  if (was === undefined) return " (new with this save)";
  const now = reachOf(text);
  if (was === null || now === null) return "";
  const by = allow === null ? now - was : Math.min(now - was, allow);
  if (by < 0.01) return "";
  return ` (this save made it ${by.toFixed(2)} in worse: ${was.toFixed(2)} in cleared it before)`;
}

/**
 * Each fault by its key, with its size: a key's largest, since the stretches a key gathers (words over one drawing,
 * or over several the line names alike) are one fault, cleared by the move that clears them all.
 */
export function largestByKey(
  faults: readonly { readonly key: string; readonly size: number | null }[],
): Map<string, number | null> {
  const out = new Map<string, number | null>();
  for (const { key, size } of faults) {
    const was = out.get(key) ?? null;
    out.set(key, was === null || size === null ? (size ?? was) : Math.max(was, size));
  }
  return out;
}

/** Each fault of a slide file before the save, by its key, with the move that cleared it. */
export const reachByKey = <T extends { readonly key: string; readonly text: string }>(
  faults: readonly T[],
): Map<string, number | null> =>
  largestByKey(faults.map((f) => ({ key: f.key, size: reachOf(f.text) })));

/**
 * How far a piece goes each way along one axis to clear another, `over` the length the two share there: that length,
 * from the side it comes in by, but where one covers the other end to end it has the rest of the way to go too. Words
 * past a box reach further than the box tells, so a way by the boxes that is less than the length shared is not used.
 */
function waysOut(front: readonly [number, number], other: readonly [number, number], over: number): [number, number] {
  const [back, on] = [front[0] + front[1] - other[0], other[0] + other[1] - front[0]];
  const covers = front[0] <= other[0] + 0.01 && front[0] + front[1] >= other[0] + other[1] - 0.01;
  if ((covers || over >= front[1] - 0.01) && Math.min(back, on) >= over - 0.01) return [back, on];
  return front[0] + front[1] / 2 < other[0] + other[1] / 2 ? [over, Infinity] : [Infinity, over];
}

/** A piece as its slide's file shows it: its box, its name, and whether its foot has a ⚑ with its own way to clear it. */
interface Placed {
  readonly anchor: string;
  readonly box: Box;
  readonly name: string;
  readonly tooTall: boolean;
}

/** The pieces that stand where their layout has them on every slide, which no other piece's overlap moves. */
const LAID: ReadonlySet<string> = new Set(["title", "subtitle", "date", "footer", "slide number"]);

/** What clears an overlap of w × h inches of two pieces: the front one's least move, or the other's where that is laid. */
function clears(front: Placed | undefined, other: Placed | undefined, w: string, h: string): string {
  if (front === undefined || other === undefined) return "";
  const [a, b] = [LAID.has(front.name), LAID.has(other.name)];
  const tall = a && other.tooTall ? other : b && front.tooTall ? front : null;
  if (tall !== null) return `; the ⚑ on {${tall.anchor}}'s foot says what clears it`;
  if (a && b) return "";
  return a ? `; moving {${other.anchor}} ${moveOf(other.box, front.box, w, h)}` : `; moving it ${moveOf(front.box, other.box, w, h)}`;
}

/** The least move of the front piece that clears an overlap of w × h inches. */
function moveOf(front: Box, other: Box, w: string, h: string): string {
  const [up, down] = waysOut([front.y, front.h], [other.y, other.h], Number(h));
  const [left, right] = waysOut([front.x, front.w], [other.x, other.w], Number(w));
  const ways = [["up", up], ["down", down], ["left", left], ["right", right]] as const;
  const [side, by] = ways.reduce((best, x) => (x[1] < best[1] - 0.001 ? x : best));
  return `${side} ${by.toFixed(2)} in clears it`;
}

/** Whether the piece whose line is at `i` holds no words: a panel, or a picture with its alt text. */
function isBare(lines: readonly string[], i: number): boolean {
  const own = lines[i] ?? "";
  const depth = (l: string): number => l.length - l.trimStart().length;
  const end = lines.findIndex((l, k) => k > i && depth(l) <= depth(own));
  const under = lines.slice(i + 1, end < 0 ? undefined : end);
  return !/: |:$/u.test(own) && under.every((l) => /^ *(?:⚑|alt(?: title)?:)/u.test(l));
}

/** Each overlap a slide file shows, by the piece it is on. */
export function overlapsIn(text: string): Overlap[] {
  const placed = new Map<string, Placed>();
  const lines = text.split("\n");
  let last = "";
  for (const l of lines) {
    const m = PIECE.exec(l);
    if (m !== null) {
      const [, head = "", anchor = "", x, y, w, h] = m;
      const name = head.replace(/^\{[a-z0-9]+\} /u, "").split(" · ")[0] ?? "";
      placed.set(anchor, { anchor, name, box: { x: Number(x), y: Number(y), w: Number(w), h: Number(h) }, tooTall: false });
      last = anchor;
    } else if (/^ *⚑ the table's foot runs /u.test(l)) {
      const own = placed.get(last);
      if (own !== undefined) placed.set(last, { ...own, tooTall: true });
    }
  }
  const out: Overlap[] = [];
  let piece: { readonly head: string; readonly anchor: string; readonly at: number } | null = null;
  for (const [i, l] of lines.entries()) {
    const m = PIECE.exec(l);
    if (m !== null) {
      piece = { head: m[1] ?? "", anchor: m[2] ?? "", at: i };
      // A piece's own words follow its facts after ": ", which no fact holds.
      const facts = l.split(": ")[0]?.split(" · ") ?? [];
      for (const f of facts.filter((x) => OVER.test(x)))
        out.push({ piece: piece.head, key: `${piece.anchor}>${overKey(f)}`, text: f, line: i + 1 });
      continue;
    }
    const f = IN_FRONT.exec(l);
    if (f === null || piece === null) continue;
    const [, said = "", other = "", w = "", h = ""] = f;
    const move = clears(placed.get(piece.anchor), placed.get(other), w, h);
    const hides = said.includes("covering its text") && isBare(lines, piece.at);
    const behind = hides ? `${move === "" ? ";" : ", or"} its line moved above {${other}}'s draws it behind` : "";
    out.push({
      piece: piece.head,
      key: `${piece.anchor}>${other}`,
      text: `${said}${move}${behind}`,
      line: i + 1,
    });
  }
  return out;
}

/** The receipt's lines for the overlaps on the touched slides, each marked when this save made it or made it worse. */
export function overlapLines(
  base: DeckBase,
  layout: Layout,
  touched: ReadonlySet<string>,
): string[] {
  return layout.base.slides
    .filter((s) => touched.has(s.anchor))
    .flatMap((s) => {
      const was = base.slides.find((b) => b.anchor === s.anchor)?.file;
      const before = was === undefined ? "" : (base.files[was] ?? "");
      const now = layout.files.get(s.file)?.text ?? "";
      const had = reachByKey(overlapsIn(before));
      const allow = moveAllowance(before, now);
      return overlapsIn(now).map(
        (o) => `- ${s.file} ${o.piece}: ${o.text}${sinceSave(had.get(o.key), o.text, allow(o.key, o.text))}`,
      );
    });
}
