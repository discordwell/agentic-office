// A line's dashes that say something by where they fall: a ring drawn round for 62 % of its way, a wheel in twelve
// parts. No dash PowerPoint names keeps its place, so such a line is cut into the stretches it draws. Dashes that only
// give a line its look are left to the line.
import type { Segment } from "../icons/index.ts";

type Point = readonly [number, number];
/** One stroke of an outline: straight, or a curve with its two handles. */
type Stroke = readonly [Point, Point] | readonly [Point, Point, Point, Point];

/** How many straight steps a curve is measured in. */
const STEPS = 24;
/** More stretches than this are a pattern, whatever the line's width. */
const MOST = 120;

const between = (a: Point, b: Point, t: number): Point => [a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t];

/** A stroke's part before `t`, and its part after. */
function split(s: Stroke, t: number): readonly [Stroke, Stroke] {
  if (s.length === 2) {
    const at = between(s[0], s[1], t);
    return [[s[0], at], [at, s[1]]];
  }
  const [a, b, c] = [between(s[0], s[1], t), between(s[1], s[2], t), between(s[2], s[3], t)];
  const [d, e] = [between(a, b, t), between(b, c, t)];
  const at = between(d, e, t);
  return [[s[0], a, d, at], [at, e, c, s[3]]];
}

const endOf = (s: Stroke): Point => (s.length === 2 ? s[1] : s[3]);

/** How far along a stroke each of its steps ends. */
function milestones(s: Stroke): number[] {
  const n = s.length === 2 ? 1 : STEPS;
  let [at, run] = [s[0], 0];
  return Array.from({ length: n }, (_, k) => {
    const to = k + 1 === n ? endOf(s) : split(s, (k + 1) / n)[0].at(-1) ?? at;
    run += Math.hypot(to[0] - at[0], to[1] - at[1]);
    at = to;
    return run;
  });
}
const lengthOf = (s: Stroke): number => milestones(s).at(-1) ?? 0;

/** The share of a stroke that is its first `want`. */
function shareAt(s: Stroke, want: number): number {
  const m = milestones(s);
  const k = m.findIndex((x) => x >= want);
  if (k < 0) return 1;
  const [from, to] = [m[k - 1] ?? 0, m[k] ?? 0];
  return (k + (to > from ? (want - from) / (to - from) : 0)) / m.length;
}

/** The part of a stroke from one length along it to another. */
function part(s: Stroke, from: number, to: number): Stroke {
  const rest = from <= 0 ? s : split(s, shareAt(s, from))[1];
  const left = to - Math.max(0, from);
  return left >= lengthOf(rest) - 1e-6 ? rest : split(rest, shareAt(rest, left))[0];
}

/** A stroke and how long it is. */
interface Measured {
  readonly s: Stroke;
  readonly long: number;
}

/** The strokes of each outline a path draws, the one that closes it included. */
function outlines(segments: readonly Segment[]): Measured[][] {
  const out: Measured[][] = [];
  let [start, at]: [Point, Point] = [[0, 0], [0, 0]];
  for (const s of segments) {
    if (s[0] === "M") {
      start = at = [s[1], s[2]];
      out.push([]);
      continue;
    }
    const stroke: Stroke =
      s[0] === "C" ? [at, [s[1], s[2]], [s[3], s[4]], [s[5], s[6]]] : [at, s[0] === "Z" ? start : [s[1], s[2]]];
    at = endOf(stroke);
    const long = lengthOf(stroke);
    if (long > 1e-6) out.at(-1)?.push({ s: stroke, long });
  }
  return out.filter((o) => o.length > 0);
}

/** The stretches of an outline that are drawn, each from one length along it to another. */
function drawnOf(dash: readonly number[], offset: number, total: number): (readonly [number, number])[] {
  const period = dash.reduce((a, b) => a + b, 0);
  const out: (readonly [number, number])[] = [];
  let at = -(((offset % period) + period) % period);
  for (let k = 0; at < total; k++) {
    const to = at + (dash[k % dash.length] ?? 0);
    if (k % 2 === 0 && to > 0 && to > at) out.push([Math.max(0, at), Math.min(total, to)]);
    at = to;
  }
  return out;
}

const typedOf = (strokes: readonly Stroke[]): Segment[] => {
  const [first] = strokes;
  if (first === undefined) return [];
  const go = (s: Stroke): Segment => (s.length === 2 ? ["L", ...s[1]] : ["C", ...s[1], ...s[2], ...s[3]]);
  return [["M", ...first[0]], ...strokes.map(go)];
};

/** An outline's strokes between two lengths along it. */
function stretch(outline: readonly Measured[], from: number, to: number): Stroke[] {
  let at = 0;
  return outline.flatMap(({ s, long }) => {
    const a = at;
    at += long;
    return to - a <= 1e-6 || from - at >= -1e-6 ? [] : [part(s, from - a, to - a)];
  });
}

export interface Dashes {
  readonly dash: readonly number[];
  readonly offset: number;
  readonly width: number;
  /** The length its element says its outline has, which its dashes are measured in; null for its own. */
  readonly said: number | null;
}

/**
 * A line cut where its dashes fall: `segments` null where they only give it its look, which `dash` then names in the
 * outline's own units; none left for a line drawn whole.
 */
export function cut(typed: readonly Segment[], d: Dashes): { readonly segments: Segment[] | null; readonly dash: readonly number[] } {
  const all = outlines(typed);
  const [only] = all;
  const twice = d.dash.length % 2 === 0 ? d.dash : [...d.dash, ...d.dash];
  const total = (only ?? []).reduce((n, s) => n + s.long, 0);
  const k = d.said === null || d.said <= 0 ? 1 : total / d.said;
  const dash = twice.map((x) => x * k);
  const period = dash.reduce((a, b) => a + b, 0);
  if (period <= 0 || total <= 0) return { segments: null, dash: [] };
  if (only === undefined || all.length > 1 || total / period > MOST) return { segments: null, dash };
  const straight = only.length === 1 && only[0]?.s.length === 2;
  const few = total < 3 * period && Math.max(...dash) > 10 * d.width;
  const band = !straight && d.width > 0.02 * total;
  if (!few && !band) return { segments: null, dash };
  const drawn = drawnOf(dash, d.offset * k, total);
  if (drawn.some(([a, b]) => a <= 0 && b >= total - 1e-6 * total)) return { segments: null, dash: [] };
  const [first, last] = [drawn[0], drawn.at(-1)];
  const closed = typed.at(-1)?.[0] === "Z";
  // The stretch that runs through where a closed outline begins is one.
  if (closed && drawn.length > 1 && first?.[0] === 0 && last?.[1] === total) {
    const joined = [...stretch(only, last[0], total), ...stretch(only, 0, first[1])];
    return { segments: [...typedOf(joined), ...drawn.slice(1, -1).flatMap(([a, b]) => typedOf(stretch(only, a, b)))], dash: [] };
  }
  return { segments: drawn.flatMap(([a, b]) => typedOf(stretch(only, a, b))), dash: [] };
}
