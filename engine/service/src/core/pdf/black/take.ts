// What a page draws under boxes that are to be blacked out, found in its own content: the letters, the drawings and the
// pictures, each with the bytes that draw it, also in the forms it draws and where no viewer shows it. What cannot be
// taken out so that nothing of it is left is named, with a box that would do.
import type { PdfBox, Rect } from "@agentic-office/types";
import { num } from "../fill/appearance.ts";
import { placedTokens } from "../fill/decode.ts";
import { point, times, walkContent, type Drawer, type ImageDrawn, type Mark, type Matrix, type Show } from "../content/walk.ts";
import type { PathDrawn } from "../content/path.ts";
import type { DrawFont } from "../fill/fonts.ts";
import { dictOf, nameOf, pdfDict, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { at } from "../read/values.ts";
import { resolve } from "../read/index.ts";
import { contentStreams, toDisplayPoint, type PageNode } from "../read/pages.ts";
import type { Splice } from "../words/write.ts";
import { isLetter } from "./quiet.ts";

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

/** The corners of the box of a letter that a show operator draws, in user space, one after another: it leans as its line does. */
function cornersOf(s: Show, k: number): Point[] {
  const g = s.glyphs[k];
  const { rise, size: em } = s.state;
  const [x0, x1, y0, y1] = [g?.x ?? 0, (g?.x ?? 0) + (g?.w ?? 0), FOOT * em + rise, HEAD * em + rise];
  return [point(s.start, x0, y0), point(s.start, x1, y0), point(s.start, x1, y1), point(s.start, x0, y1)];
}
/** The upright box round it. */
export const letterBox = (s: Show, k: number): Area => round(cornersOf(s, k));

/** Where a letter's ink may reach: past the room it takes on its line. */
function inkOf(s: Show, k: number): Area {
  const [x0, y0, x1, y1] = letterBox(s, k);
  const by = 0.4 * (y1 - y0 > x1 - x0 ? y1 - y0 : x1 - x0);
  return [x0 - by, y0 - by, x1 + by, y1 + by];
}

/** The part of a shape on one side of an upright or a level line. */
const beyond = (shape: readonly Point[], far: (p: Point) => number): Point[] =>
  shape.flatMap((p, i) => {
    const q = shape[(i + 1) % shape.length] ?? p;
    const [a, b] = [far(p), far(q)];
    const cut = a >= 0 === b >= 0 ? [] : [{ x: p.x + (a / (a - b)) * (q.x - p.x), y: p.y + (a / (a - b)) * (q.y - p.y) }];
    return a >= 0 ? [p, ...cut] : cut;
  });
const sizeOf = (shape: readonly Point[]): number => Math.abs(shape.reduce((n, p, i) => { const q = shape[(i + 1) % shape.length] ?? p; return n + p.x * q.y - q.x * p.y; }, 0)) / 2;
/** Whether so much of a letter is under an area that it goes. */
const under = (s: Show, k: number, areas: readonly Area[]): boolean => {
  const box = letterBox(s, k);
  const near = areas.filter((a) => meets(box, a));
  if (near.length === 0) return false;
  const letter = cornersOf(s, k);
  const least = Math.max(sizeOf(letter), 0.01);
  const parts = near.map(([x0, y0, x1, y1]) => sizeOf([(p: Point) => p.x - x0, (p: Point) => x1 - p.x, (p: Point) => p.y - y0, (p: Point) => y1 - p.y].reduce(beyond, letter)));
  return parts.reduce((n, x) => n + x, 0) / least >= UNDER;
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
  /** Letters that others are drawn through. */
  | { readonly why: "clip" }
  /** A drawing that says how much of others shows there. */
  | { readonly why: "mask" };

export interface Under {
  /** The letters of each show operator that go, by their places in it. */
  readonly letters: ReadonlyMap<Show, ReadonlySet<number>>;
  /** The marked content that holds anything that goes, and marks in the content that say something. */
  readonly holding: ReadonlySet<Mark>;
  readonly saying: ReadonlySet<Mark>;
  /** The bytes of drawings and of pictures in the content that go. */
  readonly splices: readonly Splice[];
  readonly images: readonly ImageDrawn[];
  readonly kept: readonly Kept[];
  /** What the page loses besides: boxes of letters and drawings that reach past those that are blacked out. */
  readonly more: readonly Area[];
}

interface Point {
  readonly x: number;
  readonly y: number;
}
/** One part of a path: its bytes, the box round it, and its lines. */
interface Sub {
  readonly at: number;
  readonly end: number;
  readonly box: Area;
  readonly lines: readonly { readonly from: Point; readonly to: Point; readonly bent: boolean; readonly box: Area }[];
}

const nums = (ops: readonly { readonly t: string; readonly v?: unknown }[]): number[] => ops.flatMap((t) => (t.t === "num" ? [t.v as number] : []));

/** The parts of a path, each from where a new one begins, and the operator that paints it with where it stands. */
function subsOf(data: Uint8Array, p: PathDrawn): { readonly subs: readonly Sub[]; readonly paint: string; readonly paintAt: number } {
  const bytes = data.subarray(p.at, p.end);
  const subs: Sub[] = [];
  let lines: Sub["lines"][number][] = [];
  let from: number | null = null;
  let [first, pen]: [Point, Point] = [{ x: 0, y: 0 }, { x: 0, y: 0 }];
  let [paint, paintAt] = ["", p.end];
  const shut = (end: number): void => {
    if (from !== null && lines.length > 0) subs.push({ at: p.at + from, end: p.at + end, box: round(lines.flatMap((l) => [{ x: l.box[0], y: l.box[1] }, { x: l.box[2], y: l.box[3] }])), lines });
    [from, lines] = [null, []];
  };
  const line = (to: Point, on: readonly Point[] = []): void => {
    lines.push({ from: pen, to, bent: on.length > 0, box: round([pen, ...on, to]) });
    pen = to;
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
    const to = (k: number): Point => point(p.ctm, n[k] ?? 0, n[k + 1] ?? 0);
    if (op === "m") {
      shut(at);
      [from, first, pen] = [at, to(0), to(0)];
    } else if (op === "re") {
      shut(at);
      const [x = 0, y = 0, w = 0, h = 0] = n;
      const corners = [[x, y], [x + w, y], [x + w, y + h], [x, y + h]].map(([a = 0, b = 0]) => point(p.ctm, a, b));
      [from, first, pen] = [at, corners[0] ?? pen, corners[0] ?? pen];
      for (const c of [...corners.slice(1), first]) line(c);
      shut(t.end);
    } else if (op === "l") line(to(0));
    else if (op === "c" || op === "v" || op === "y") {
      const on = Array.from({ length: n.length >> 1 }, (_, k) => to(2 * k));
      line(on.at(-1) ?? pen, on.slice(0, -1).length === 0 ? [pen] : on.slice(0, -1));
    } else if (op === "h") line(first);
    else {
      shut(at);
      if (op !== "W" && op !== "W*") paint = op;
      paintAt = Math.min(paintAt, p.at + at);
    }
    [ops, start] = [[], null];
  }
  return { subs, paint, paintAt };
}

/** How far into a box a line may reach and tell nothing: it ends at the box's edge. */
const EDGE = 0.15;
const inArea = (a: Area, p: Point): boolean => p.x > a[0] + EDGE && p.x < a[2] - EDGE && p.y > a[1] + EDGE && p.y < a[3] - EDGE;
const level = (l: Sub["lines"][number]): boolean => !l.bent && (Math.abs(l.box[2] - l.box[0]) < 0.01 || Math.abs(l.box[3] - l.box[1]) < 0.01);

/**
 * Whether a drawing that goes on past the areas tells something of what is under them: a line that leans or bends
 * there, or one that ends or turns there. A rule or a ground that goes straight through shows on both sides.
 */
const tells = (s: Sub, areas: readonly Area[]): boolean =>
  s.lines.some((l) => areas.some((a) => (level(l) ? inArea(a, l.from) || inArea(a, l.to) : l.box[2] > a[0] + EDGE && l.box[0] < a[2] - EDGE && l.box[3] > a[1] + EDGE && l.box[1] < a[3] - EDGE)));

/** A box less another one, in up to four parts. */
function less(b: Area, a: Area): Area[] {
  if (!meets(a, b)) return [b];
  const [x0, x1] = [Math.max(a[0], b[0]), Math.min(a[2], b[2])];
  return ([[b[0], b[1], x0, b[3]], [x1, b[1], b[2], b[3]], [x0, b[1], x1, Math.max(a[1], b[1])], [x0, Math.min(a[3], b[3]), x1, b[3]]] as Area[]).filter((r) => r[2] - r[0] > 0.001 && r[3] - r[1] > 0.001);
}

/** What is left of a drawing of level lines or of one filled box beside the areas, as a path of its own; null for any other. */
function cut(s: Sub, paint: string, ctm: Matrix, areas: readonly Area[]): string | null {
  const [a, b, c, d, e, f] = ctm;
  const det = a * d - b * c;
  if (det === 0 || !s.lines.every(level)) return null;
  const own = (x: number, y: number): string => [(d * (x - e) - c * (y - f)) / det, (a * (y - f) - b * (x - e)) / det].map(num).join(" ");
  if (paint === "S" || paint === "s") {
    const out = s.lines.flatMap((l) => {
      const across = Math.abs(l.box[2] - l.box[0]) >= Math.abs(l.box[3] - l.box[1]);
      const [from, to, at] = across ? [l.box[0], l.box[2], l.from.y] : [l.box[1], l.box[3], l.from.x];
      let parts: [number, number][] = [[from, to]];
      for (const r of areas) {
        const [lo, hi, low, high] = across ? [r[0], r[2], r[1], r[3]] : [r[1], r[3], r[0], r[2]];
        if (at > low && at < high) parts = parts.flatMap(([p, q]): [number, number][] => ([[p, Math.min(q, lo)], [Math.max(p, hi), q]] as [number, number][]).filter(([u, v]) => v - u > 0.001));
      }
      return parts.map(([p, q]) => (across ? `${own(p, at)} m ${own(q, at)} l` : `${own(at, p)} m ${own(at, q)} l`));
    });
    return out.join(" ");
  }
  const corners = new Set(s.lines.flatMap((l) => [l.from, l.to]).map((p) => `${p.x.toFixed(2)} ${p.y.toFixed(2)}`));
  const isBox = corners.size === 4 && s.lines.length <= 5 && [...corners].every((k) => { const [x = 0, y = 0] = k.split(" ").map(Number); return (Math.abs(x - s.box[0]) < 0.02 || Math.abs(x - s.box[2]) < 0.02) && (Math.abs(y - s.box[1]) < 0.02 || Math.abs(y - s.box[3]) < 0.02); });
  if (!isBox || !["f", "F", "f*"].includes(paint)) return null;
  const parts = areas.reduce<Area[]>((left, r) => left.flatMap((x) => less(x, r)), [s.box]);
  return parts.map(([x0, y0, x1, y1]) => `${own(x0, y0)} m ${own(x1, y0)} l ${own(x1, y1)} l ${own(x0, y1)} l h`).join(" ");
}

/** The mostly covered share of a drawing from which on all of it goes. */
const MOSTLY = 0.5;

/** Whether a typeface sets its letters one under the other: their places are told only of those that run along a line. */
const runsDown = (doc: ObjectDoc, font: DrawFont): boolean => nameOf(at(doc, font.entry, "Encoding"))?.endsWith("V") === true;

/** Whether some letters are written in one byte and others in two, as the older encodings of East Asia have it: which are which is not read here. */
const mixed = (doc: ObjectDoc, s: Show): boolean => {
  const encoding = s.state.font?.twoByte === true ? dictOf(resolve(doc, s.state.font.entry))?.get("Encoding") : undefined;
  const name = nameOf(resolve(doc, encoding));
  const table = name === null && encoding?.t === "ref" ? doc.decoded(encoding.v) : null;
  const both = name === null ? table instanceof Uint8Array && /codespacerange[^a-z]*<[\da-f]{2}>/iu.test(new TextDecoder("latin1").decode(table)) : /RKSJ|EUC|UHC|B5|GBK|HKscs/u.test(name);
  return both && s.parts.some((p) => p.t === "str" && (p.v.length % 2 === 1 || p.v.some((b, i) => i % 2 === 0 && b < 0x80)));
};
/** Whether an area meets the line that a show operator writes, which may be twice as long as its letters are measured; always where it does not run to the right. */
const besideLine = (s: Show, areas: readonly Area[]): boolean => {
  const [x0, y0, , y1] = letterBox(s, 0);
  const end = Math.max(...s.glyphs.map((_, k) => letterBox(s, k)[2]));
  return s.start[0] <= 0 || Math.abs(s.start[1]) > 0.01 * s.start[0] || areas.some((a) => a[1] < y1 && a[3] > y0 && a[2] > x0 && a[0] < 2 * end - x0);
};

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
  const from = (s: Show, k: number): Point => point(s.start, s.glyphs[k]?.x ?? 0, s.state.rise);
  const begins = (s: Show, k: number): boolean => {
    const at = from(s, k);
    return also.some((o) => Math.hypot(o.x - at.x, o.y - at.y) < 0.1 * o.size);
  };
  /** Where letters with a width of their own begin that go. A vowel without one, of the letter before, may begin there too. */
  const begun: { readonly at: Point; readonly size: number }[] = [];
  const letters = new Map<Show, Set<number>>();
  const [holding, saying] = [new Set<Mark>(), new Set<Mark>()];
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
  /** What draws one letter in pieces, by the mark round it, with what of each stands under a box. */
  const pieces = new Map<Mark, { readonly s: Show; readonly within: readonly Mark[]; readonly gone: readonly number[] }[]>();
  const goes = (s: Show, gone: readonly number[], within: readonly Mark[]): void => {
    letters.set(s, new Set(gone));
    for (const m of within) holding.add(m);
    // A letter that stands half under a box goes whole.
    more.push(...gone.map((k) => inkOf(s, k)));
  };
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
      shaded: no,
      path: (p) => (p.painted && areas.some((a) => meets(a, p.box)) && !areas.every((a) => !meets(a, p.box) || holds(p.box, a, 0)) ? no() : undefined),
    });
  };
  walkContent(doc, streams.map((s) => doc.decoded(s)), node.resources, {
    paint: () => undefined,
    enters: () => true,
    unread: () => kept.push({ why: "unread" }),
    masked,
    mark: (m) => {
      open = m.op === "EMC" ? open.slice(0, -1) : [...open, m];
      if (m.op === "BDC") saying.add(m);
      if (areas.length > 0 && isLetter(doc, m)) pieces.set(m, []);
    },
    show: (s) => {
      if (areas.length === 0) return;
      const strings = s.parts.some((p) => p.t === "str" && p.v.length > 0);
      const { tiled, mode } = s.state;
      if (tiled !== undefined && ((tiled.fill && [0, 2, 4, 6].includes(mode)) || (tiled.stroke && [1, 2, 5, 6].includes(mode))) && s.glyphs.some((_, k) => areas.some((a) => meets(a, letterBox(s, k))))) return void kept.push({ why: "pattern" });
      if (s.state.font === null || runsDown(doc, s.state.font) || (mixed(doc, s) && besideLine(s, areas))) return void (strings && kept.push({ why: "letters" }));
      const gone = s.glyphs.flatMap((_, k) => (under(s, k, areas) || begins(s, k) ? [k] : []));
      for (const k of gone) if ((s.glyphs[k]?.w ?? 0) > 0) begun.push({ at: from(s, k), size: 0.1 * s.state.size * Math.hypot(s.start[0], s.start[1]) });
      const piece = open.findLast((m) => pieces.has(m));
      if (piece !== undefined) return void pieces.get(piece)?.push({ s, within: open, gone });
      if (gone.length === 0) return;
      if (s.state.mode >= 4) return void kept.push({ why: "clip" });
      goes(s, gone, open);
    },
    path: (p) => {
      if (!areas.some((a) => p.box[2] >= a[0] && p.box[0] <= a[2] && p.box[3] >= a[1] && p.box[1] <= a[3])) return;
      // A clip of nothing has no shape.
      if (!p.painted && p.box[0] === p.box[2] && p.box[1] === p.box[3]) return;
      if (p.painted && p.tiled === true) return void kept.push({ why: "pattern" });
      const { subs, paint, paintAt } = subsOf(dataOf(p.in), p);
      // Each part that does not stay as it is, with what is left of it.
      const now = subs.flatMap((s): { readonly s: Sub; readonly text: string }[] => {
        if (areas.some((a) => holds(a, s.box, EDGE))) return [{ s, text: "" }];
        if (!(p.painted ? tells(s, areas) : s.lines.some((l) => l.bent && areas.some((a) => meets(a, l.box))))) return [];
        const left = p.clips ? null : cut(s, paint, p.ctm, areas);
        if (left !== null) return [{ s, text: left }];
        const covered = areas.reduce((n, a) => n + size(common(s.box, a)), 0) / Math.max(size(s.box), 0.01);
        if (covered >= MOSTLY) {
          more.push(s.box);
          return [{ s, text: "" }];
        }
        kept.push({ why: "drawing", box: shown(s.box) });
        return [];
      });
      if (now.length === 0) return;
      for (const m of open) holding.add(m);
      // Where nothing of the path is left, nothing is painted; a clip of nothing lets nothing through, as it did there.
      if (now.length === subs.length && now.every((x) => x.text === "")) splices.push({ in: p.in, at: p.at, end: p.end, text: p.clips ? "0 0 0 0 re W n" : "" });
      else for (const { s, text } of now) splices.push({ in: p.in, at: s.at, end: Math.min(s.end, paintAt), text });
    },
    shaded: (clip) => {
      if (areas.some((a) => clip === null || meets(a, clip))) kept.push({ why: "pattern" });
    },
    point: (m) => {
      if (m.operands.length > 1) saying.add(m);
    },
    image: (i) => {
      const box = round([[0, 0], [1, 0], [0, 1], [1, 1]].map(([x = 0, y = 0]) => point(i.ctm, x, y)));
      if (!areas.some((a) => meets(a, box, 0.01))) return;
      for (const m of open) holding.add(m);
      if (i.name !== null) images.push(i);
      else if (areas.some((a) => holds(a, box, 1))) splices.push({ in: i.in, at: i.at, end: i.end, text: "" });
      else kept.push({ why: "picture", box: shown(box) });
    },
  });
  for (const all of pieces.values()) {
    // Of a letter that only reaches over the black from beside it nothing is taken: what of it is under there refuses the call.
    const own = (s: Show, k: number): boolean => (s.glyphs[k]?.w ?? 0) > 0 ? under(s, k, areas) : !begun.some((b) => Math.hypot(b.at.x - from(s, k).x, b.at.y - from(s, k).y) < b.size);
    if (!all.some(({ s, gone }) => gone.some((k) => own(s, k)))) continue;
    for (const { s, within } of all) {
      if (s.state.mode >= 4) kept.push({ why: "clip" });
      else goes(s, [...s.glyphs.keys()], within);
    }
  }
  return { letters, holding, saying, splices, images, kept, more };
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
