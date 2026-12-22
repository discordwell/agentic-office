// A part of a page moved down for a line put in over it: its letters by the rise their show operators draw them with,
// its rules and boxes by a move round each. No operator but those is touched, so what the page says and marks stays.
import type { Rect } from "@agentic-office/types";
import { point, times, type Drawer, type Matrix, type Show } from "../content/walk.ts";
import type { ObjectDoc } from "../objects/index.ts";
import { toDisplayPoint, type PageNode } from "../read/index.ts";
import { contentStreams } from "../read/pages.ts";
import type { DrawnGlyph } from "../words/drawn.ts";
import type { Move, Page, PathAt } from "../words/page.ts";
import { lineChars } from "../words/printed.ts";
import { exact } from "../words/rewrite.ts";
import type { Splice } from "../words/write.ts";

/** A move of a page's part, and what goes with it. */
export interface Opening extends Move {
  /** By their place among the page's lines. */
  readonly lines: ReadonlySet<number>;
  readonly moved: ReadonlySet<PathAt>;
  /** Boxes and rules that reach from over the part to its end, and are that much longer. */
  readonly grown: ReadonlySet<PathAt>;
  /** Rules and boxes of a row that the new one has too, and where. */
  readonly copies: readonly { readonly of: PathAt; readonly to: Rect }[];
}

export const down = (r: Rect, by: number): Rect => ({ ...r, top: r.top + by, bottom: r.bottom + by });
const lower = (by: number): Matrix => [1, 0, 0, 1, 0, by];
/** What makes a box `by` longer at its foot. */
function longer(r: Rect, by: number): Matrix {
  const k = (r.bottom - r.top + by) / (r.bottom - r.top);
  return [1, 0, 0, k, 0, r.top * (1 - k)];
}

/** What makes a box stand where another does; a rule, which has no height or no width, is as thick as it was. */
function onto(a: Rect, b: Rect): Matrix {
  const [w, h] = [a.x1 - a.x0, a.bottom - a.top];
  const [kx, ky] = [w < 0.01 ? 1 : (b.x1 - b.x0) / w, h < 0.01 ? 1 : (b.bottom - b.top) / h];
  return [kx, 0, 0, ky, b.x0 - kx * a.x0, b.top - ky * a.top];
}

/** How far past the part it stands in a box may reach, as a highlight does past its words, in points. */
const PAST = 6;
/** Whether something stands in the part a move takes down. */
export const within = (m: Pick<Move, "level" | "end">, r: Rect): boolean => {
  const middle = (r.top + r.bottom) / 2;
  return middle > m.level && middle < m.end && r.bottom <= m.end + PAST;
};

function pathsNow(p: Page, o: Opening): PathAt[] {
  const now = p.paths.map((x) => {
    if (o.moved.has(x)) return { ...x, rect: down(x.rect, o.by), to: times(x.to, lower(o.by)) };
    return o.grown.has(x) ? { ...x, rect: { ...x.rect, bottom: x.rect.bottom + o.by }, to: times(x.to, longer(x.rect, o.by)) } : x;
  });
  const stands = (r: Rect): boolean =>
    now.some((x) => x.drawn.painted && [x.rect.x0 - r.x0, x.rect.x1 - r.x1, x.rect.top - r.top, x.rect.bottom - r.bottom].every((d) => Math.abs(d) < 1.5));
  const copies = o.copies.flatMap(({ of, to }) => (stands(to) ? [] : [{ ...of, rect: to, to: times(of.to, onto(of.rect, to)), copy: true }]));
  return [...now, ...copies];
}

/** The page with a part of it moved down. */
export function shifted(p: Page, o: Opening): Page {
  const chars = new Set([...o.lines].flatMap((k) => (p.page.lines[k] === undefined ? [] : (lineChars(p.page.lines[k], p.chars) ?? []))));
  const glyphs = new Map<DrawnGlyph, DrawnGlyph>();
  const glyphNow = (g: DrawnGlyph): DrawnGlyph => {
    const now = glyphs.get(g) ?? { ...g, from: { ...g.from, y: g.from.y + o.by }, to: { ...g.to, y: g.to.y + o.by } };
    glyphs.set(g, now);
    return now;
  };
  const page = {
    ...p.page,
    lines: p.page.lines.map((l, k) =>
      o.lines.has(k) ? { ...l, base: l.base + o.by, rect: down(l.rect, o.by), spans: l.spans.map((s) => ({ ...s, rect: down(s.rect, o.by) })) } : l,
    ),
    blocks: p.page.blocks.map((b) => (b.lines.length > 0 && b.lines.every((k) => o.lines.has(k)) ? { ...b, rect: down(b.rect, o.by) } : b)),
  };
  const paths = pathsNow(p, o);
  const stay = p.paths.flatMap((x) => (x.drawn.painted && !o.moved.has(x) && !o.grown.has(x) && x.rect.bottom > o.level && x.rect.top < o.end ? [x.rect] : []));
  const grows = (r: Rect): boolean => [...o.grown].some((x) => Math.abs(x.rect.top - r.top) < 2 && Math.abs(x.rect.bottom - r.bottom) < 2 && Math.abs(x.rect.x0 - r.x0) < 2);
  return {
    ...p,
    page,
    chars: p.chars.map((c, i) => (chars.has(i) ? { ...c, rect: down(c.rect, o.by), origin: { ...c.origin, y: c.origin.y + o.by } } : c)),
    glyphs: p.glyphs.map((gs, i) => (chars.has(i) ? gs.map(glyphNow) : gs)),
    lines: { page, at: p.lines.at.map((a, k) => (o.lines.has(k) ? { ...a, top: a.top + o.by, bottom: a.bottom + o.by } : a)) },
    objects: p.objects.map((x) => {
      if (x.kind !== "path") return x;
      return within(o, x.rect) ? { ...x, rect: down(x.rect, o.by) } : grows(x.rect) ? { ...x, rect: { ...x.rect, bottom: x.rect.bottom + o.by } } : x;
    }),
    links: p.links.map((r) => (within(o, r) ? down(r, o.by) : r)),
    annots: p.annots.map((r) => (within(o, r) ? down(r, o.by) : r)),
    paths,
    moves: [...p.moves, { level: o.level, end: o.end, by: o.by }],
    redrawn: [...p.redrawn.map((r) => (within(o, r) ? down(r, o.by) : r)), ...paths.slice(p.paths.length).map((x) => x.rect), ...stay.map((r) => down(r, o.by))],
    down: new Map([...p.down, ...[...chars].map((i) => [i, (p.down.get(i) ?? 0) + o.by] as const)]),
  };
}

/** Where something of the file stands once the page's parts are moved. */
export const movedRect = (moves: readonly Move[], r: Rect): Rect => moves.reduce((at, m) => (within(m, at) ? down(at, m.by) : at), r);

function inverse(m: Matrix): Matrix {
  const d = m[0] * m[3] - m[1] * m[2];
  const [a, b, c, e] = [m[3] / d, -m[1] / d, -m[2] / d, m[0] / d];
  return [a, b, c, e, -(m[4] * a + m[5] * c), -(m[4] * b + m[5] * e)];
}

/** User space to display space. */
function shownBy(node: PageNode): Matrix {
  const [o, x, y] = [toDisplayPoint(node, 0, 0), toDisplayPoint(node, 1, 0), toDisplayPoint(node, 0, 1)];
  return [x.x - o.x, x.y - o.y, y.x - o.x, y.y - o.y, o.x, o.y];
}
const written = (m: Matrix): string => `${m.map((n) => exact(n)).join(" ")} cm`;

/** How far one more unit of rise lifts the letters of a show operator, down the page. */
function liftOf(show: Show, node: PageNode): number {
  const [a, b] = [point(show.start, 0, 0), point(show.start, 0, 1)];
  return toDisplayPoint(node, b.x, b.y).y - toDisplayPoint(node, a.x, a.y).y;
}

/** The bytes of the page's content that move the parts of `p` that are not where the file has them. */
export function movedSplices(doc: ObjectDoc, p: Page): Splice[] {
  const out: Splice[] = [];
  const put = (where: Drawer, at: number, text: string): void => void out.push({ in: where, at, end: at, text });
  const shows = new Map([...p.down].flatMap(([i, by]) => (p.glyphs[i] ?? []).map((g) => [g.show, by] as const)));
  for (const [show, by] of shows) {
    put(show.in, show.at, `${exact(show.state.rise + by / liftOf(show, p.node))} Ts`);
    put(show.in, show.end, `${exact(show.state.rise)} Ts`);
  }
  const streams = contentStreams(doc, p.node);
  const shown = shownBy(p.node);
  for (const x of p.paths) {
    if (x.to.every((n, k) => n === ([1, 0, 0, 1, 0, 0][k] ?? 0)) && !x.copy) continue;
    const { drawn } = x;
    const all = times(drawn.ctm, shown);
    const local = times(times(all, x.to), inverse(all));
    const [there, back] = [written(local), written(inverse(local))];
    if (x.copy) {
      const ref = "form" in drawn.in ? drawn.in.form.ref : streams[drawn.in.stream];
      const data = ref === undefined ? null : doc.decoded(ref);
      if (data instanceof Uint8Array) put(drawn.in, drawn.end, `${there} ${new TextDecoder("latin1").decode(data.subarray(drawn.at, drawn.end))} ${back}`);
    } else {
      put(drawn.in, drawn.at, there);
      put(drawn.in, drawn.end, back);
    }
  }
  return out.map((s, k) => ({ s, k })).sort((a, b) => a.s.at - b.s.at || a.k - b.k).map((x) => x.s);
}
