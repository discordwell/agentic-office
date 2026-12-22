// The units a slide repeats: cards, figures, steps or numbered lines, each made of the same pieces at the same offsets,
// in a row, a column or a grid. Pieces that draw alike at one size form a series; series of one count whose members stand
// at one offset from each other are the parts of one unit. A piece found one time fewer, between them, joins them.
import type { Box } from "@agentic-office/types";
import { around, holds, IN, near, type Seen } from "./seen.ts";

export type Way = "row" | "column" | "grid";
export interface Units {
  readonly way: Way;
  /** How many stand side by side. */
  readonly across: number;
  /** Each unit's pieces, back to front, the same parts in the same order in each. */
  readonly units: readonly (readonly Seen[])[];
  /** What stands between one unit and the next: an arrow, a line. */
  readonly joins: readonly Seen[];
  /** What stands in a unit and in no other: a badge, a mark. */
  readonly strays: readonly Seen[];
  readonly box: Box;
}

interface Series {
  readonly way: Way;
  readonly across: number;
  readonly pieces: readonly Seen[];
}

const members = (s: Seen): string => s.piece.children.map((c) => `${c.kind}${c.geometry ?? ""}${c.text === null ? "" : "t"}`).join(",");
/** What two pieces of one series share beside their size: the kind of piece, its geometry, and how its words are set. */
const kindOf = (s: Seen): string => {
  const drawsBox = s.piece.fill !== "none" && s.piece.fill !== "inherited";
  const words = s.look === null ? "" : `${s.look.sizePt}${s.look.bold ? "b" : ""}`;
  return [s.piece.kind, s.piece.geometry, drawsBox, words, members(s)].join("|");
};
const alike = (a: Seen, b: Seen): boolean =>
  near(a.box.w, b.box.w, 0.12) && (a.look !== null && a.piece.fill === "none" ? true : near(a.box.h, b.box.h, 0.12));

/** Values that repeat, each once, in order. */
function lines(values: readonly number[]): number[] {
  const out: number[] = [];
  for (const v of [...values].sort((a, b) => a - b)) if (out.length === 0 || !near(out.at(-1) ?? 0, v)) out.push(v);
  return out;
}

function arranged(pieces: readonly Seen[]): Series | null {
  if (pieces.length < 2) return null;
  const xs = lines(pieces.map((p) => p.box.x));
  const ys = lines(pieces.map((p) => p.box.y));
  const sorted = [...pieces].sort((a, b) => (near(a.box.y, b.box.y) ? a.box.x - b.box.x : a.box.y - b.box.y));
  if (ys.length === 1 && xs.length === pieces.length) return { way: "row", across: xs.length, pieces: sorted };
  if (xs.length === 1 && ys.length === pieces.length) return { way: "column", across: 1, pieces: sorted };
  // A grid is full but for its last row, which starts at the left.
  const full = pieces.length > xs.length * (ys.length - 1) && pieces.length <= xs.length * ys.length;
  const placed = sorted.every((p, i) => near(p.box.x, xs[i % xs.length] ?? 0) && near(p.box.y, ys[Math.floor(i / xs.length)] ?? 0));
  return full && placed ? { way: "grid", across: xs.length, pieces: sorted } : null;
}

function seriesOf(pieces: readonly Seen[]): Series[] {
  const groups: Seen[][] = [];
  for (const p of pieces) {
    const g = groups.find((x) => x[0] !== undefined && kindOf(x[0]) === kindOf(p) && alike(x[0], p));
    if (g === undefined) groups.push([p]);
    else g.push(p);
  }
  return groups.flatMap((g) => {
    const whole = arranged(g);
    if (whole !== null) return [whole];
    // Pieces of one kind that stand in no one order may stand in several rows, each its own part.
    const rows = lines(g.map((p) => p.box.y)).map((y) => arranged(g.filter((p) => near(p.box.y, y))));
    return rows.filter((r): r is Series => r !== null);
  });
}

/** Whether every piece of `b` stands at one offset from its fellow in `a`. */
function together(a: Series, b: Series): boolean {
  if (a.pieces.length !== b.pieces.length || a.way !== b.way) return false;
  const off = (i: number): [number, number] => {
    const [p, q] = [a.pieces[i]?.box, b.pieces[i]?.box];
    return p === undefined || q === undefined ? [NaN, NaN] : [q.x + q.w / 2 - p.x - p.w / 2, q.y - p.y];
  };
  const [dx, dy] = off(0);
  return a.pieces.every((_, i) => near(off(i)[0], dx, 0.15) && near(off(i)[1], dy, 0.15));
}

const between = (s: Seen, units: readonly Box[]): boolean =>
  units.some((u, i) => {
    const next = units[i + 1];
    const mid = { x: s.box.x + s.box.w / 2, y: s.box.y + s.box.h / 2 };
    return next !== undefined && mid.x > u.x && mid.x < next.x + next.w && mid.y > u.y - 0.1 * IN && mid.y < next.y + next.h + 0.1 * IN && !holds(u, s.box) && !holds(next, s.box);
  });

/** Whether a set of parts is a unit: three of them, or two that are boxes of their own. */
function counts(parts: readonly Series[]): boolean {
  const n = parts[0]?.pieces.length ?? 0;
  const worded = parts.some((s) => s.pieces.some((p) => p.look !== null || p.piece.kind === "group"));
  const boxed = parts.some((s) => s.pieces.some((p) => p.piece.kind === "group" || (p.piece.fill !== "none" && p.piece.fill !== "inherited" && p.piece.kind !== "picture")));
  return worded && (n > 2 || (n === 2 && boxed)) && (parts.length > 1 || boxed);
}

/** The units most of the pieces make, or null where nothing repeats. */
export function unitsOf(pieces: readonly Seen[]): Units | null {
  const all = seriesOf(pieces);
  const sets: Series[][] = [];
  for (const s of all) {
    const set = sets.find((x) => x[0] !== undefined && together(x[0], s));
    if (set === undefined) sets.push([s]);
    else set.push(s);
  }
  const best = sets.filter(counts).sort((a, b) => b.length * (b[0]?.pieces.length ?? 0) - a.length * (a[0]?.pieces.length ?? 0))[0];
  const first = best?.[0];
  if (best === undefined || first === undefined) return null;
  const units = first.pieces.map((_, i) => best.flatMap((s) => s.pieces[i] ?? []).sort((a, b) => a.at - b.at));
  const taken = new Set(units.flat());
  const boxes = units.map((u) => around(u.map((p) => p.box)));
  const others = pieces.filter((p) => !taken.has(p));
  const wide = Math.max(...boxes.map((b) => Math.max(b.w, b.h)));
  const joins = others.filter((p) => (p.look === null || p.look.words.length < 3) && Math.max(p.box.w, p.box.h) <= wide && between(p, boxes));
  const strays = others.filter((p) => !joins.includes(p) && boxes.some((b) => holds(b, p.box, 0.15)));
  return { way: first.way, across: first.across, units, joins, strays, box: around(boxes) };
}
