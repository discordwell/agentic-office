// What a page draws under boxes that are to be blacked out, found in its own content: the letters, the drawings and the
// pictures, each with the bytes that draw it, also in the forms it draws and where no viewer shows it. What cannot be
// taken out so that nothing of it is left is named, with a box that would do.
import type { PdfBox, Rect } from "@agentic-office/types";
import { placedTokens } from "../fill/decode.ts";
import { point, times, walkContent, type Drawer, type ImageDrawn, type Mark, type Matrix, type Show } from "../content/walk.ts";
import type { PathDrawn } from "../content/path.ts";
import type { DrawFont } from "../fill/fonts.ts";
import { nameOf, pdfDict, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { at } from "../read/values.ts";
import { contentStreams, toDisplayPoint, type PageNode } from "../read/pages.ts";
import type { Splice } from "../words/write.ts";

/** A box in user space, its lower left corner and its upper right one. */
export type Area = PdfBox;

export const meets = (a: Area, b: Area, by = 0): boolean => Math.min(a[2], b[2]) - Math.max(a[0], b[0]) > by && Math.min(a[3], b[3]) - Math.max(a[1], b[1]) > by;
const holds = (a: Area, b: Area, by: number): boolean => b[0] >= a[0] - by && b[1] >= a[1] - by && b[2] <= a[2] + by && b[3] <= a[3] + by;
const size = (a: Area): number => Math.max(0, a[2] - a[0]) * Math.max(0, a[3] - a[1]);
const common = (a: Area, b: Area): Area => [Math.max(a[0], b[0]), Math.max(a[1], b[1]), Math.min(a[2], b[2]), Math.min(a[3], b[3])];
const round = (points: readonly { readonly x: number; readonly y: number }[]): Area => {
  const [xs, ys] = [points.map((p) => p.x), points.map((p) => p.y)];
  return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
};

/** A letter's body, of its size: from under its line to over it. A box that only grazes a line's edge takes none of it. */
const [FOOT, HEAD] = [-0.2, 0.75];
/** The share of a letter that a box covers from which on the letter is under it. */
const UNDER = 0.12;

/** The box round a letter that a show operator draws, in user space. */
export function letterBox(s: Show, k: number): Area {
  const g = s.glyphs[k];
  const { rise, size: em } = s.state;
  const [x0, x1] = [g?.x ?? 0, (g?.x ?? 0) + (g?.w ?? 0)];
  return round([x0, x1].flatMap((x) => [FOOT * em + rise, HEAD * em + rise].map((y) => point(s.start, x, y))));
}

/** Where a letter's ink may reach: past the room it takes on its line. */
function inkOf(s: Show, k: number): Area {
  const [x0, y0, x1, y1] = letterBox(s, k);
  const by = 0.4 * (y1 - y0 > x1 - x0 ? y1 - y0 : x1 - x0);
  return [x0 - by, y0 - by, x1 + by, y1 + by];
}

const under = (letter: Area, areas: readonly Area[]): boolean => {
  const least = Math.max(size(letter), 0.01);
  return areas.some((a) => meets(letter, a) && size(common(letter, a)) / least >= UNDER);
};

export type Kept =
  /** A drawing that goes on past the box, whose lines say what is under it. */
  | { readonly why: "drawing"; readonly box: Rect }
  /** A picture inside the content that goes on past the box. */
  | { readonly why: "picture"; readonly box: Rect }
  /** Letters in a typeface that is not read, or that run down, whose places cannot be told. */
  | { readonly why: "letters" }
  /** A part of the content that cannot be read. */
  | { readonly why: "unread" }
  /** Something drawn with a pattern, which has a content of its own. */
  | { readonly why: "pattern" }
  /** A drawing that says how much of others shows there. */
  | { readonly why: "mask" };

export interface Under {
  /** The letters of each show operator that go, by their places in it. */
  readonly letters: ReadonlyMap<Show, ReadonlySet<number>>;
  /** The marked content open round each show operator. */
  readonly marks: ReadonlyMap<Show, readonly Mark[]>;
  /** The bytes of drawings and of pictures in the content that go. */
  readonly splices: readonly Splice[];
  readonly images: readonly ImageDrawn[];
  readonly kept: readonly Kept[];
  /** What the page loses besides: boxes of letters and drawings that reach past those that are blacked out. */
  readonly more: readonly Area[];
}

/** One part of a path: its bytes, the box round it, and whether a line of it leans or bends in one of the areas. */
interface Sub {
  readonly at: number;
  readonly end: number;
  readonly box: Area;
  readonly tells: boolean;
}

const nums = (ops: readonly { readonly t: string; readonly v?: unknown }[]): number[] => ops.flatMap((t) => (t.t === "num" ? [t.v as number] : []));

/** The parts of a path, each from where a new one begins. */
function subsOf(data: Uint8Array, p: PathDrawn, areas: readonly Area[]): { readonly subs: readonly Sub[]; readonly paintAt: number } {
  const bytes = data.subarray(p.at, p.end);
  const subs: Sub[] = [];
  let [from, points, tells, pen, paintAt]: [number | null, { x: number; y: number }[], boolean, { x: number; y: number }, number] = [null, [], false, { x: 0, y: 0 }, p.end];
  const shut = (end: number): void => {
    if (from !== null && points.length > 0) subs.push({ at: p.at + from, end: p.at + end, box: round(points), tells });
    [from, points, tells] = [null, [], false];
  };
  let [ops, start]: [ReturnType<typeof placedTokens>, number | null] = [[], null];
  for (const t of placedTokens(bytes)) {
    if (t.token.t !== "op") {
      start ??= t.at;
      ops.push(t);
      continue;
    }
    const op = t.token.v;
    const n = nums(ops.map((o) => o.token));
    const at = start ?? t.at;
    const to = (k: number): { x: number; y: number } => point(p.ctm, n[k] ?? 0, n[k + 1] ?? 0);
    /** A line or a curve that is not along the page's sides tells its shape where it stands in an area. */
    const leans = (on: readonly { x: number; y: number }[], bent: boolean): void => {
      const box = round(on);
      const along = !bent && (Math.abs(box[2] - box[0]) < 0.01 || Math.abs(box[3] - box[1]) < 0.01);
      if (!along && areas.some((a) => box[2] > a[0] && box[0] < a[2] && box[3] > a[1] && box[1] < a[3])) tells = true;
    };
    if (op === "m") {
      shut(at);
      [from, pen] = [at, to(0)];
      points = [pen];
    } else if (op === "re") {
      shut(at);
      const [x = 0, y = 0, w = 0, h = 0] = n;
      const corners = [[x, y], [x + w, y], [x + w, y + h], [x, y + h]].map(([a = 0, b = 0]) => point(p.ctm, a, b));
      from = at;
      points = corners;
      for (const [k, c] of corners.entries()) leans([c, corners[(k + 1) % 4] ?? c], false);
      shut(t.end);
    } else if (op === "l") {
      const next = to(0);
      leans([pen, next], false);
      points.push(next);
      pen = next;
    } else if (op === "c" || op === "v" || op === "y") {
      const on = Array.from({ length: n.length >> 1 }, (_, k) => to(2 * k));
      leans([pen, ...on], true);
      points.push(...on);
      pen = on.at(-1) ?? pen;
    } else if (op !== "h") {
      shut(at);
      paintAt = Math.min(paintAt, p.at + at);
    }
    [ops, start] = [[], null];
  }
  return { subs, paintAt };
}

/** The mostly covered share of a drawing from which on all of it goes. */
const MOSTLY = 0.5;

/** Whether a typeface sets its letters one under the other: their places are told only of those that run along a line. */
const runsDown = (doc: ObjectDoc, font: DrawFont): boolean => nameOf(at(doc, font.entry, "Encoding"))?.endsWith("V") === true;

/** Where a letter begins on its line, in user space, and how large it is. */
export interface Origin {
  readonly x: number;
  readonly y: number;
  readonly size: number;
}

/**
 * What stands under the areas on a page. `also`: letters that another reader has there, whose place in the content is
 * told by where they begin.
 */
export function underOn(doc: ObjectDoc, node: PageNode, areas: readonly Area[], also: readonly Origin[] = []): Under {
  const begins = (s: Show, k: number): boolean => {
    const at = point(s.start, s.glyphs[k]?.x ?? 0, s.state.rise);
    return also.some((o) => Math.hypot(o.x - at.x, o.y - at.y) < 0.1 * o.size);
  };
  const letters = new Map<Show, Set<number>>();
  const marks = new Map<Show, readonly Mark[]>();
  const [splices, images, kept, more]: [Splice[], ImageDrawn[], Kept[], Area[]] = [[], [], [], []];
  const streams = contentStreams(doc, node);
  const dataOf = (d: Drawer): Uint8Array => {
    const ref = "form" in d ? d.form.ref : streams[d.stream];
    const data = ref === undefined ? null : doc.decoded(ref);
    return data instanceof Uint8Array ? data : new Uint8Array();
  };
  const shown = (a: Area): Rect => {
    const [p, q] = [toDisplayPoint(node, a[0], a[1]), toDisplayPoint(node, a[2], a[3])];
    return { x0: Math.min(p.x, q.x), x1: Math.max(p.x, q.x), top: Math.min(p.y, q.y), bottom: Math.max(p.y, q.y) };
  };
  let open: Mark[] = [];
  const masked = (form: PdfValue, ctm: Matrix): void => {
    // Whatever such a drawing has under a box would show its shape to who takes the file apart.
    const [inside, no] = [pdfDict([["XObject", pdfDict([["G", form]])]]), (): void => void kept.push({ why: "mask" })];
    const near = (b: Area): boolean => areas.some((a) => meets(a, b, 0.01));
    walkContent(doc, [latin1Bytes(`${ctm.join(" ")} cm /G Do`)], inside, {
      paint: () => undefined,
      enters: () => true,
      mark: () => undefined,
      unread: no,
      show: (s) => (s.glyphs.some((_, k) => near(letterBox(s, k))) ? no() : undefined),
      image: (i) => (near(round([[0, 0], [1, 0], [0, 1], [1, 1]].map(([x = 0, y = 0]) => point(i.ctm, x, y)))) ? no() : undefined),
      path: (p) => (areas.some((a) => holds(a, p.box, 1)) ? no() : undefined),
    });
  };
  walkContent(doc, streams.map((s) => doc.decoded(s)), node.resources, {
    paint: () => undefined,
    enters: () => true,
    unread: () => kept.push({ why: "unread" }),
    masked,
    mark: (m) => {
      open = m.op === "EMC" ? open.slice(0, -1) : [...open, m];
    },
    show: (s) => {
      const strings = s.parts.some((p) => p.t === "str" && p.v.length > 0);
      if (s.state.font === null || runsDown(doc, s.state.font)) return void (strings && kept.push({ why: "letters" }));
      const gone = s.glyphs.flatMap((_, k) => (under(letterBox(s, k), areas) || begins(s, k) ? [k] : []));
      marks.set(s, open);
      if (gone.length > 0) letters.set(s, new Set(gone));
      // A letter that stands half under a box goes whole.
      more.push(...gone.map((k) => inkOf(s, k)));
    },
    path: (p) => {
      if (!areas.some((a) => p.box[2] >= a[0] && p.box[0] <= a[2] && p.box[3] >= a[1] && p.box[1] <= a[3])) return;
      if (p.painted && p.tiled === true) return void kept.push({ why: "pattern" });
      const { subs, paintAt } = subsOf(dataOf(p.in), p, areas);
      const out = subs.filter((s) => {
        const area = areas.find((a) => holds(a, s.box, 1));
        if (area !== undefined) return true;
        if (!s.tells) return false;
        const covered = areas.reduce((n, a) => n + size(common(s.box, a)), 0) / Math.max(size(s.box), 0.01);
        if (covered >= MOSTLY) {
          more.push(s.box);
          return true;
        }
        kept.push({ why: "drawing", box: shown(s.box) });
        return false;
      });
      if (out.length === 0) return;
      // Where nothing of the path is left, nothing is painted; a clip of nothing lets nothing through, as it did there.
      if (out.length === subs.length) splices.push({ in: p.in, at: p.at, end: p.end, text: p.clips ? "0 0 0 0 re W n" : "" });
      else for (const s of out) splices.push({ in: p.in, at: s.at, end: Math.min(s.end, paintAt), text: "" });
    },
    image: (i) => {
      const box = round([[0, 0], [1, 0], [0, 1], [1, 1]].map(([x = 0, y = 0]) => point(i.ctm, x, y)));
      if (!areas.some((a) => meets(a, box, 0.01))) return;
      if (i.name !== null) images.push(i);
      else if (areas.some((a) => holds(a, box, 1))) splices.push({ in: i.in, at: i.at, end: i.end, text: "" });
      else kept.push({ why: "picture", box: shown(box) });
    },
  });
  return { letters, marks, splices, images, kept, more };
}

/** Where a picture's own pixels lie under the areas: `on` says it of the pixel in column x of row y, both from the top left. */
export function pixelsUnder(ctm: Matrix, w: number, h: number, areas: readonly Area[]): (x: number, y: number) => boolean {
  // From pixels to user space: the picture's first row is at the top of the unit square.
  const to = times([1 / w, 0, 0, -1 / h, 0, 1], ctm);
  const [half, tall] = [(Math.abs(to[0]) + Math.abs(to[2])) / 2, (Math.abs(to[1]) + Math.abs(to[3])) / 2];
  // A pixel that a box touches goes, but for one so large that it shows beside the box what it is.
  const [byX, byY] = [half, tall].map((n) => (n > 0.5 ? 0.01 - n : n)) as [number, number];
  return (x, y) => {
    const p = point(to, x + 0.5, y + 0.5);
    return areas.some((a) => p.x > a[0] - byX && p.x < a[2] + byX && p.y > a[1] - byY && p.y < a[3] + byY);
  };
}
