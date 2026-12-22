// A drawing typed as SVG, read into native shapes: `svg` itself or the bare elements, `g`, `use` of an element of the
// drawing, rect, circle, ellipse, line, polyline, polygon, path and text, each under its transforms and in its style.
// What no native shape is, a filter, a mask, a picture, HTML, is named by its line and the rest is drawn.
import { compose, IDENTITY, type Affine } from "../fit/geometry.ts";
import type { Segment } from "../icons/index.ts";
import type { Drawing, DrawnPart, DrawnShape, Geometry, Area } from "./model.ts";
import { arcsOn } from "./svg-arc.ts";
import { cut } from "./svg-dash.ts";
import { dataOf, outlineOf, pathParts, pointsOf } from "./svg-path.ts";
import { readMarkup, type SvgNode } from "./svg-markup.ts";
import { declared, fillInk, idOf, lengthOf, PLAIN, strokeOf, styleOf, unseen, type Style } from "./svg-style.ts";
import { fitted, isSkewed, moved, placed, scaleOf, settled, transformOf } from "./svg-transform.ts";
import { presetsOf } from "./svg-preset.ts";
import { textsOf, type WordKit } from "./svg-words.ts";
import { wordsIn } from "./words-in.ts";

export type SvgDrawing =
  | { readonly ok: true; readonly drawing: Drawing }
  | { readonly ok: false; readonly line: number; readonly why: string };

interface Ctx extends WordKit {
  /** What a percentage across, and one down, is of. */
  readonly whole: { readonly w: number; readonly h: number };
  /** The ids of the elements a `use` is drawing, so that none draws itself. */
  readonly using: readonly string[];
  /** How many elements were met, each `use` counting what it draws again, and how many shapes they made. */
  readonly met: { elements: number; shapes: number };
  /** Every circle drawn, which an arc along it is an arc of. */
  readonly circles: Area[];
}
interface Here {
  readonly style: Style;
  readonly m: Affine;
}
type Draw = (c: Ctx, n: SvgNode, h: Here) => DrawnPart[];

/** The most shapes a drawing makes, and the most elements read for them, `use` counted each time. */
const MAX_PARTS = 2_000;
const MAX_MET = 10_000;

/** What an element no native shape is asks for, and where it goes instead. */
const LEFT: Readonly<Record<string, string>> = {
  image: "`<image>` is not drawn: a picture goes on a line of its own, `picture · x … y … w … h …: photo.png`",
  foreignObject: "`<foreignObject>` is not drawn: its words go in a `<text>`",
  style: "`<style>` is not read: write each colour on its shape, `fill=\"accent1\"`",
  script: "`<script>` is left out",
};
const SILENT: ReadonlySet<string> = new Set([
  ...["title", "desc", "defs", "metadata", "marker", "symbol", "linearGradient", "radialGradient", "pattern"],
  ...["filter", "mask", "clipPath", "animate", "animateTransform", "animateMotion", "set"],
]);
const EFFECTS: readonly (readonly [string, string])[] = [
  ["filter", "filter"],
  ["mask", "mask"],
  ["clip-path", "clip path"],
];

const wordsOf = (n: SvgNode | undefined): string =>
  (n?.children ?? []).map((c) => (typeof c === "string" ? c : wordsOf(c))).join("").replace(/\s+/gu, " ").trim();
const kid = (n: SvgNode, name: string): SvgNode | undefined =>
  n.children.find((c): c is SvgNode => typeof c !== "string" && c.name === name);

/** The name an element says it has, as a person reads it in a list of shapes: its label, its title or its id. */
function nameOf(n: SvgNode): string | null {
  const said = n.attributes.get("aria-label") ?? wordsOf(kid(n, "title"));
  const id = (n.attributes.get("id") ?? "").replace(/[-_]+/gu, " ").trim();
  return (said === "" ? id : said).slice(0, 80) || null;
}

const num = (c: Ctx, n: SvgNode, key: string, along: "w" | "h" = "w"): number =>
  lengthOf(n.attributes.get(key), c.whole[along]) ?? 0;

/** An element with its line cut where its dashes fall, over its fill; or as it is, where they only give it its look. */
function inDashes(c: Ctx, n: SvgNode, h: Here, typed: readonly Segment[], draw: (h: Here) => DrawnPart[]): DrawnPart[] {
  const s = h.style;
  if (s.stroke === null || s.dash.length === 0 || s.heads.start || s.heads.end) return draw(h);
  const said = lengthOf(n.attributes.get("pathLength"));
  const { segments, dash } = cut(typed, { dash: s.dash, offset: s.dashFrom, width: s.width, said });
  if (segments === null) return draw({ ...h, style: { ...s, dash } });
  const filled = s.fill !== null && typed.length > 2 && (s.fill !== undefined || typed.at(-1)?.[0] === "Z");
  const ground = filled ? draw({ ...h, style: { ...s, stroke: null } }) : [];
  return [...ground, ...pathParts(c, n, { ...h, style: { ...s, fill: null, dash } }, segments, nameOf(n))];
}
const pathed = (c: Ctx, n: SvgNode, h: Here, typed: readonly Segment[]): DrawnPart[] =>
  inDashes(c, n, h, typed, (as) => pathParts(c, n, as, typed, nameOf(n)));

/** A shape of a box, as its preset, or, skewed, as the outline of it. */
const boxed = (c: Ctx, n: SvgNode, h: Here, r: Area, own: Geometry): DrawnPart[] =>
  r.w <= 0 || r.h <= 0 ? [] : inDashes(c, n, h, outlineOf(r, own), (as) => boxIn(c, n, as, r, own));

function boxIn(c: Ctx, n: SvgNode, h: Here, r: Area, own: Geometry): DrawnPart[] {
  const geometry = own.kind === "round" ? { ...own, radius: own.radius * scaleOf(h.m) } : own;
  if (fillInk(h.style) === null && strokeOf(h.style, 1) === null) return [];
  if (isSkewed(h.m)) return pathParts(c, n, h, outlineOf(r, own), nameOf(n));
  const shape: DrawnShape = {
    kind: "shape",
    name: nameOf(n),
    line: n.line,
    at: settled(placed(h.m, r)),
    geometry,
    fill: fillInk(h.style),
    stroke: strokeOf(h.style, scaleOf(h.m)),
    words: [],
  };
  return [shape];
}

const DRAW: Readonly<Record<string, Draw>> = {
  rect: (c, n, h) => {
    const [w, height] = [num(c, n, "width"), num(c, n, "height", "h")];
    const [rx, ry] = [lengthOf(n.attributes.get("rx"), w), lengthOf(n.attributes.get("ry"), height)];
    const radius = Math.min(rx ?? ry ?? 0, w / 2, height / 2);
    const r = { x: num(c, n, "x"), y: num(c, n, "y", "h"), w, h: height };
    return boxed(c, n, h, r, radius > 0 ? { kind: "round", radius } : { kind: "preset", prst: "rect" });
  },
  circle: (c, n, h) => {
    const [x, y, r] = [num(c, n, "cx"), num(c, n, "cy", "h"), num(c, n, "r")];
    const box = { x: x - r, y: y - r, w: 2 * r, h: 2 * r };
    const at = placed(h.m, box);
    if (r > 0 && !isSkewed(h.m) && Math.abs(at.w - at.h) < 0.005 * at.w) c.circles.push(at);
    return boxed(c, n, h, box, { kind: "preset", prst: "ellipse" });
  },
  ellipse: (c, n, h) => {
    const [x, y, rx, ry] = [num(c, n, "cx"), num(c, n, "cy", "h"), num(c, n, "rx"), num(c, n, "ry", "h")];
    return boxed(c, n, h, { x: x - rx, y: y - ry, w: 2 * rx, h: 2 * ry }, { kind: "preset", prst: "ellipse" });
  },
  line: (c, n, h) => {
    const from = [num(c, n, "x1"), num(c, n, "y1", "h")] as const;
    const to = [num(c, n, "x2"), num(c, n, "y2", "h")] as const;
    return pathed(c, n, h, [["M", ...from], ["L", ...to]]);
  },
  polyline: (c, n, h) => pathed(c, n, h, pointsOf(n, false)),
  polygon: (c, n, h) => pathed(c, n, h, pointsOf(n, true)),
  path: (c, n, h) => pathed(c, n, h, dataOf(c, n)),
  use: used,
  text: (c, n, h) => {
    if (kid(n, "textPath") !== undefined) c.say(n.line, "words along a path are drawn straight");
    return textsOf(c, n, h.style, h.m, n.attributes.has("id") ? nameOf(n) : null);
  },
  g: groupOf,
  a: groupOf,
  switch: groupOf,
  svg: (c, n, h) => asOne(n, true, inView(c, n, n, h)),
};

/** An element's parts: one group where it is a thing of its own, named or moved as one; else its parts themselves. */
function groupOf(c: Ctx, n: SvgNode, h: Here): DrawnPart[] {
  return asOne(n, n.attributes.has("transform"), childParts(c, n, h));
}

/**
 * What a drawing or a symbol inside this one draws, its own area fitted in the box that `by` gives it: itself, or the
 * `use` that draws it.
 */
function inView(c: Ctx, n: SvgNode, by: SvgNode, h: Here): DrawnPart[] {
  const [x, y] = [num(c, by, "x"), num(c, by, "y", "h")];
  const side = (key: "width" | "height", along: "w" | "h"): number =>
    lengthOf(by.attributes.get(key) ?? n.attributes.get(key), c.whole[along]) ?? c.whole[along];
  const [box, view] = [{ x, y, w: side("width", "w"), h: side("height", "h") }, viewBoxOf(n)];
  if (view === null || box.w <= 0 || box.h <= 0) return childParts(c, n, { ...h, m: compose(h.m, moved(x, y)) });
  const m = compose(h.m, fitted(view, box, n.attributes.get("preserveAspectRatio")));
  return childParts({ ...c, whole: view }, n, { ...h, m });
}

/** An element of the drawing drawn again where a `use` puts it. */
function used(c: Ctx, n: SvgNode, h: Here): DrawnPart[] {
  const id = idOf(n.attributes.get("href"));
  const of = id === null ? undefined : c.byId.get(id);
  if (id === null || of === undefined || c.using.includes(id)) {
    c.say(n.line, `\`<use>\` names no element of this drawing to draw again: write \`href="#oak"\` for one with \`id="oak"\``);
    return [];
  }
  const again: Ctx = { ...c, using: [...c.using, id] };
  const parts =
    of.name === "symbol" || of.name === "svg"
      ? inView(again, of, n, { ...h, style: styleOf(c, of, h.style) })
      : partsOf(again, of, { ...h, m: compose(h.m, moved(num(c, n, "x"), num(c, n, "y", "h"))) });
  const [only] = parts;
  // Each copy keeps the name of what it copies, or takes its own.
  const name = nameOf(n);
  if (parts.length === 1 && only !== undefined) return name === null ? [only] : [{ ...only, name }];
  return asOne(name === null ? of : n, true, parts);
}

function asOne(n: SvgNode, moves: boolean, parts: readonly DrawnPart[]): DrawnPart[] {
  const name = nameOf(n);
  const [only] = parts;
  if (parts.length === 1 && only !== undefined) return [{ ...only, name: only.name ?? name }];
  return parts.length > 1 && (name !== null || moves) ? [{ kind: "group", name, line: n.line, parts }] : [...parts];
}

const childParts = (c: Ctx, n: SvgNode, h: Here): DrawnPart[] =>
  n.children.flatMap((x) => (typeof x === "string" ? strayWords(c, n, x) : partsOf(c, x, h)));

/** Words typed straight in a group, which SVG draws nowhere. */
function strayWords(c: Ctx, n: SvgNode, words: string): DrawnPart[] {
  const shown = words.trim();
  if (shown !== "") c.say(n.line, `"${shown.slice(0, 40)}" stands in no \`<text>\`, so it is not drawn`);
  return [];
}

function partsOf(c: Ctx, n: SvgNode, up: Here): DrawnPart[] {
  if (++c.met.elements > MAX_MET) throw new TooMany(n.line);
  if (LEFT[n.name] !== undefined) c.say(n.line, LEFT[n.name] ?? "");
  if (LEFT[n.name] !== undefined || SILENT.has(n.name) || unseen(n)) return [];
  const draw = DRAW[n.name];
  if (draw === undefined) {
    c.say(n.line, `\`<${n.name.slice(0, 40)}>\` is no element a drawing takes: rect, circle, ellipse, line, polyline, polygon, path, text and g`);
    return [];
  }
  const a = declared(n);
  for (const [key, what] of EFFECTS)
    if ((a.get(key) ?? "none") !== "none") c.say(n.line, `its ${what} is left out: a native shape has none`);
  const h = { style: styleOf(c, n, up.style), m: compose(up.m, transformOf(a.get("transform"))) };
  const parts = draw(c, n, h);
  c.met.shapes += parts.length;
  if (c.met.shapes > MAX_PARTS) throw new TooMany(n.line);
  return parts;
}

class TooMany extends Error {
  readonly line: number;
  constructor(line: number) {
    super("too many shapes");
    this.line = line;
  }
}

function viewBoxOf(n: SvgNode): Area | null {
  const [x, y, w, h] = (n.attributes.get("viewBox") ?? "").trim().split(/[\s,]+/u).map(Number);
  const read = x !== undefined && y !== undefined && w !== undefined && h !== undefined && w > 0 && h > 0;
  return read && [x, y, w, h].every(Number.isFinite) ? { x, y, w, h } : null;
}

/** The area an `svg` element names: its viewBox, else its width and height. */
function viewOf(root: SvgNode): Area | null {
  const view = viewBoxOf(root);
  if (view !== null) return view;
  const [width, height] = [lengthOf(root.attributes.get("width")), lengthOf(root.attributes.get("height"))];
  return width !== null && height !== null && width > 0 && height > 0 ? { x: 0, y: 0, w: width, h: height } : null;
}

const everyNode = (n: SvgNode): SvgNode[] => [n, ...n.children.flatMap((c) => (typeof c === "string" ? [] : everyNode(c)))];

/** What reading a drawing needs to know of the page it goes on. */
export interface Page {
  /** The size of the box it goes in, in points; null where none is said. */
  readonly size: { readonly w: number; readonly h: number } | null;
  readonly measure: WordKit["measure"];
  readonly ascent: number;
}

/** The SVG typed, as native shapes in its own units; or its first fault of form, by its line. */
export function readSvg(typed: string, page: Page): SvgDrawing {
  const read = readMarkup(typed);
  if (!read.ok) return read;
  const { root } = read;
  const left: { line: number; what: string }[] = [];
  const view = viewOf(root);
  const c: Ctx = {
    byId: new Map(everyNode(root).flatMap((n) => (n.attributes.has("id") ? [[n.attributes.get("id") ?? "", n] as const] : []))),
    say: (line, what) => void (left.some((x) => x.line === line && x.what === what) || left.push({ line, what })),
    measure: page.measure,
    ascent: page.ascent,
    whole: view ?? page.size ?? { w: 0, h: 0 },
    using: [],
    met: { elements: 0, shapes: 0 },
    circles: [],
  };
  try {
    const h = { style: styleOf(c, root, PLAIN), m: IDENTITY };
    const worded = wordsIn(arcsOn(childParts(c, root, h), c.circles), page.ascent);
    const parts = presetsOf(worded, page.measure, page.ascent);
    if (parts.length === 0) return { ok: false, line: 1, why: "it draws nothing" };
    const shows = wordsOf(kid(root, "desc")) || null;
    return { ok: true, drawing: { view, parts, name: nameOf(root), shows, left } };
  } catch (e) {
    if (!(e instanceof TooMany)) throw e;
    return { ok: false, line: e.line, why: `it draws more than ${MAX_PARTS} shapes` };
  }
}
