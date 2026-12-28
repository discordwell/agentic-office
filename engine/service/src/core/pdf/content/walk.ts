// A page's content walked operator by operator: the graphics state saved and restored, the text state, and each show
// operator with where it puts every glyph, into the form XObjects it draws. What the content means is its visitor's:
// the stamps a page carries (core/pdf/stamp), and the words a page prints (core/pdf/words).
import type { ObjRef } from "@agentic-office/types";
import { placedTokens, type PlacedToken, type Token } from "../fill/decode.ts";
import { fontFrom, type DrawFont } from "../fill/fonts.ts";
import { dictOf, nameOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { at, numbers } from "../read/values.ts";
import { PathWalk, type PathDrawn } from "./path.ts";

export type Matrix = readonly [number, number, number, number, number, number];
export const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];

/** `a` then `b`: a point goes through a, then through b. */
export const times = (a: Matrix, b: Matrix): Matrix => [
  a[0] * b[0] + a[1] * b[2],
  a[0] * b[1] + a[1] * b[3],
  a[2] * b[0] + a[3] * b[2],
  a[2] * b[1] + a[3] * b[3],
  a[4] * b[0] + a[5] * b[2] + b[4],
  a[4] * b[1] + a[5] * b[3] + b[5],
];
export const point = (m: Matrix, x: number, y: number): { x: number; y: number } => ({
  x: m[0] * x + m[2] * y + m[4],
  y: m[1] * x + m[3] * y + m[5],
});

/** Lower left, then upper right, in user space. */
export type Box = readonly [number, number, number, number];

/** What a show operator draws with. */
export interface TextState {
  readonly ctm: Matrix;
  /** Nothing drawn outside it shows: the box round each clip set so far, where they meet; null where none is set. */
  readonly clip: Box | null;
  /** The font a Tf named, as the resources hold it; null where they hold none that can be read. */
  readonly font: DrawFont | null;
  readonly size: number;
  readonly charSpace: number;
  readonly wordSpace: number;
  /** 1 for 100 %. */
  readonly scale: number;
  readonly leading: number;
  readonly rise: number;
  readonly mode: number;
  /** How light the colour is that areas are filled with, 0 for black to 1; null where only its colour space says. */
  readonly light: number | null;
  /** What is filled, or drawn, takes a tile that has a content of its own, or a shading with points of its own. */
  readonly tiled?: { readonly fill: boolean; readonly stroke: boolean };
}

/** A form XObject drawn, by the name its Do gives and where that operator stands in the content that draws it. */
export interface FormDrawn {
  readonly ref: ObjRef;
  readonly name: string;
  readonly at: number;
  readonly end: number;
  readonly by: Drawer;
  /** Its own resources, or those of the content that draws it. */
  readonly resources: PdfValue | null;
}
/** The content an operator is in: one of the page's own streams, by its place among them, or a form XObject's. */
export type Drawer = { readonly stream: number } | { readonly form: FormDrawn };

/** One glyph of a show operator: its code, the part of the operand it is in, and in text space its start and advance. */
export interface Glyph {
  readonly code: number;
  readonly part: number;
  readonly x: number;
  readonly w: number;
}
export interface Show {
  readonly op: "Tj" | "TJ" | "'" | '"';
  readonly in: Drawer;
  /** Its operands and operator, as bytes of the content it is in. */
  readonly at: number;
  readonly end: number;
  readonly operands: readonly Token[];
  /** The strings and numbers it shows: TJ's array, or the one string of the others. */
  readonly parts: readonly Token[];
  /** Set before its first glyph. */
  readonly state: TextState;
  /** Text space at its first glyph, in user space, and how far it moves along in text space. */
  readonly start: Matrix;
  readonly glyphs: readonly Glyph[];
  readonly width: number;
}

/** A marked-content operator, with its operands and its bytes. */
export interface Mark {
  readonly op: "BMC" | "BDC" | "EMC" | "MP" | "DP";
  readonly in: Drawer;
  readonly operands: readonly Token[];
  readonly at: number;
  readonly end: number;
  readonly resources: PdfValue | null;
}

/** A picture drawn over the unit square of `ctm`: an XObject's, or one that stands in the content itself. */
export interface ImageDrawn extends Placed {
  readonly ref: ObjRef | null;
  readonly name: string | null;
  readonly ctm: Matrix;
  /** The resources of the content it is drawn by. */
  readonly resources: PdfValue | null;
}

export interface Visitor {
  show(s: Show): void;
  mark(m: Mark): void;
  /** A mark at a point of the content, which holds nothing. */
  point?(m: Mark): void;
  /** A path, a shading or an inline image painted, or an XObject drawn that is no form. */
  paint(): void;
  /** A path painted or set as the clip, whole. */
  path?(p: PathDrawn): void;
  image?(i: ImageDrawn): void;
  /** A shading painted that is made of points of its own, as far as the clip goes; null for all of the page. */
  shaded?(clip: Box | null): void;
  /** What is drawn from here on shows as far as a form lets it, whose own content is drawn under `ctm`. */
  masked?(form: PdfValue, ctm: Matrix): void;
  /** A form XObject or another part of the content that is drawn and cannot be walked. */
  unread?(): void;
  /** Whether to walk into a form XObject the content draws. */
  enters(): boolean;
}

interface Walk {
  readonly doc: ObjectDoc;
  readonly to: Visitor;
  resources: PdfValue | null;
  fonts: (name: string) => DrawFont | null;
  state: TextState;
  saved: TextState[];
  tm: Matrix;
  tlm: Matrix;
  readonly path: PathWalk;
}

const PATHS = new Set(["f", "F", "f*", "B", "B*", "b", "b*", "S", "s"]);
const FILLS = new Set(["f", "F", "f*", "B", "B*", "b", "b*"]);
const PAINT = new Set([...PATHS, "sh", "EI"]);
/** The operators that set a colour. */
const COLOURS = new Set(["g", "G", "rg", "RG", "k", "K", "cs", "CS", "sc", "SC", "scn", "SCN"]);
/** Form XObjects drawn in one another, past which a file draws itself. */
const DEEP = 8;

/** A name as the resources hold it, its #xx escapes read. */
export const nameRead = (name: string): string =>
  name.replace(/#([\da-f]{2})/giu, (_, hex: string) => String.fromCharCode(Number.parseInt(hex, 16)));

const nums = (ops: readonly Token[]): number[] => ops.flatMap((t) => (t.t === "num" ? [t.v] : []));

/** The fonts of a resources dictionary, each read once. */
function fontsOf(doc: ObjectDoc, resources: PdfValue | null): (name: string) => DrawFont | null {
  const cache = new Map<string, DrawFont | null>();
  const fonts = dictOf(at(doc, resources, "Font"));
  return (name) => {
    if (!cache.has(name)) cache.set(name, fontFrom(doc, name, fonts?.get(name) ?? null));
    return cache.get(name) ?? null;
  };
}

/** The codes a string shows in the font: two bytes a code in a composite font. */
export function codesOf(font: DrawFont, bytes: Uint8Array): number[] {
  if (!font.twoByte) return [...bytes];
  const out: number[] = [];
  for (let i = 0; i + 1 < bytes.length; i += 2)
    out.push(((bytes[i] ?? 0) << 8) | (bytes[i + 1] ?? 0));
  return out;
}

/** How far a glyph moves along, in text space: its width, the space set after each and after a blank, scaled. */
export function advance(s: TextState, font: DrawFont, code: number): number {
  const blank = !font.twoByte && code === 32 ? s.wordSpace : 0;
  return ((font.width(code) / 1000) * s.size + s.charSpace + blank) * s.scale;
}

/** Each glyph of the parts a show operator is given, and how far they all move along. */
function glyphsOf(s: TextState, parts: readonly Token[]): { glyphs: Glyph[]; width: number } {
  const glyphs: Glyph[] = [];
  let x = 0;
  parts.forEach((part, k) => {
    if (part.t === "num") x += (-part.v / 1000) * s.size * s.scale;
    if (part.t !== "str" || s.font === null) return;
    for (const code of codesOf(s.font, part.v)) {
      const w = advance(s, s.font, code);
      glyphs.push({ code, part: k, x, w });
      x += w;
    }
  });
  return { glyphs, width: x };
}

/** An operator's place: the content it is in and its bytes there, its operands' included. */
export interface Placed {
  readonly in: Drawer;
  readonly at: number;
  readonly end: number;
}

function showOp(w: Walk, op: Show["op"], ops: readonly Token[], where: Placed): void {
  const n = nums(ops);
  if (op === "'" || op === '"') nextLine(w, 0, -w.state.leading);
  if (op === '"') w.state = { ...w.state, wordSpace: n[0] ?? 0, charSpace: n[1] ?? 0 };
  const shown = ops.at(-1);
  const parts = shown?.t === "array" ? shown.v : shown === undefined ? [] : [shown];
  const { glyphs, width } = glyphsOf(w.state, parts);
  const start = times(w.tm, w.state.ctm);
  w.to.show({ op, ...where, operands: ops, parts, state: w.state, start, glyphs, width });
  w.tm = times([1, 0, 0, 1, width, 0], w.tm);
}

function nextLine(w: Walk, tx: number, ty: number): void {
  w.tlm = times([1, 0, 0, 1, tx, ty], w.tlm);
  w.tm = w.tlm;
}

/** How light a colour of a device's own space is, by its numbers: grey, red green blue, or cyan magenta yellow black. */
const lightOf = (n: readonly number[]): number | null => {
  const [a = 0, b = 0, c = 0, k = 0] = n;
  if (n.length === 1) return a;
  return n.length === 3 ? 0.3 * a + 0.59 * b + 0.11 * c : n.length === 4 ? Math.max(0, 1 - (0.3 * a + 0.59 * b + 0.11 * c) - k) : null;
};

/** The operators that set one number of the text state. */
const SETS: Readonly<Record<string, (n: number | undefined) => Partial<TextState>>> = {
  TL: (n) => ({ leading: n ?? 0 }),
  Tc: (n) => ({ charSpace: n ?? 0 }),
  Tw: (n) => ({ wordSpace: n ?? 0 }),
  Tz: (n) => ({ scale: (n ?? 100) / 100 }),
  Ts: (n) => ({ rise: n ?? 0 }),
  Tr: (n) => ({ mode: n ?? 0 }),
};

/** The text operators that show nothing: the font, the text state, and where the next line starts. */
function textOp(w: Walk, op: string, ops: readonly Token[]): void {
  const n = nums(ops);
  const [a = 0, b = 0] = n;
  const set = SETS[op];
  if (set !== undefined) w.state = { ...w.state, ...set(n[0]) };
  else if (op === "BT") [w.tm, w.tlm] = [IDENTITY, IDENTITY];
  else if (op === "Tf") {
    const name = ops.find((t) => t.t === "name");
    const font = name?.t === "name" ? w.fonts(nameRead(name.v)) : null;
    w.state = { ...w.state, font, size: n[0] ?? w.state.size };
  } else if (op === "Tm" && n.length === 6) w.tm = w.tlm = n as unknown as Matrix;
  else if (op === "Td") nextLine(w, a, b);
  else if (op === "TD") {
    w.state = { ...w.state, leading: -b };
    nextLine(w, a, b);
  } else if (op === "T*") nextLine(w, 0, -w.state.leading);
}

const meet = (a: Box | null, b: Box): Box => (a === null ? b : [Math.max(a[0], b[0]), Math.max(a[1], b[1]), Math.min(a[2], b[2]), Math.min(a[3], b[3])]);

/** The box round another one that a matrix turns. */
function boxThrough(m: Matrix, [x0, y0, x1, y1]: Box): Box {
  const all = [point(m, x0, y0), point(m, x1, y0), point(m, x0, y1), point(m, x1, y1)];
  const [xs, ys] = [all.map((p) => p.x), all.map((p) => p.y)];
  return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
}

/** An XObject drawn: a form's content under its matrix with its own resources, and nothing it sets outlasting it. */
function draw(w: Walk, name: string, where: Placed, depth: number): void {
  const entry = dictOf(at(w.doc, w.resources, "XObject"))?.get(name) ?? null;
  if (nameOf(at(w.doc, entry, "Subtype")) !== "Form") {
    if (entry !== null) w.to.image?.({ ...where, ref: entry.t === "ref" ? entry.v : null, name, ctm: w.state.ctm, resources: w.resources });
    return w.to.paint();
  }
  const data = entry?.t === "ref" && w.doc.get(entry.v)?.t === "stream" ? w.doc.decoded(entry.v) : null;
  if (entry?.t !== "ref" || !(data instanceof Uint8Array) || depth >= DEEP) return w.to.unread?.();
  if (!w.to.enters()) return;
  const outer = { ...w };
  const own = at(w.doc, entry, "Resources");
  if (own !== null) [w.resources, w.fonts] = [own, fontsOf(w.doc, own)];
  const matrix = numbers(w.doc, at(w.doc, entry, "Matrix")) ?? [];
  if (matrix.length === 6)
    w.state = { ...w.state, ctm: times(matrix as unknown as Matrix, w.state.ctm) };
  const bounds = numbers(w.doc, at(w.doc, entry, "BBox")) ?? [];
  if (bounds.length === 4) w.state = { ...w.state, clip: meet(w.state.clip, boxThrough(w.state.ctm, bounds as unknown as Box)) };
  w.saved = [];
  const { at: from, end, in: by } = where;
  const form = { ref: entry.v, name, at: from, end, by, resources: w.resources };
  content(w, data, { form }, depth + 1);
  Object.assign(w, outer);
}

/** Whether a shading is made of points of its own, or of a function of the place, and not of a run of colours from one end to the other. */
function pointed(doc: ObjectDoc, shading: PdfValue | null): boolean {
  const kind = at(doc, shading, "ShadingType");
  return kind?.t === "num" && kind.v !== 2 && kind.v !== 3;
}

function operate(w: Walk, op: string, ops: readonly Token[], where: Placed, depth: number): void {
  const path = w.path.hears(op, ops, where, w.state.ctm, PATHS.has(op));
  const tiled = (w.state.tiled?.fill === true && /^[bBfF]/u.test(op)) || (w.state.tiled?.stroke === true && /^[bBsS]/u.test(op));
  const filled = FILLS.has(op) && path !== null ? { box: meet(w.state.clip, path.box), light: w.state.light } : null;
  if (path !== null) w.to.path?.({ ...path, filled, ...(tiled ? { tiled } : {}) });
  if (COLOURS.has(op)) {
    const name = ops.at(-1);
    const pattern = name?.t === "name" && /^scn$/iu.test(op) ? (dictOf(at(w.doc, w.resources, "Pattern"))?.get(nameRead(name.v)) ?? null) : null;
    const kind = pattern === null ? null : at(w.doc, pattern, "PatternType");
    const holds = kind?.t === "num" && (kind.v === 1 || pointed(w.doc, at(w.doc, pattern, "Shading")));
    const had = w.state.tiled ?? { fill: false, stroke: false };
    w.state = { ...w.state, tiled: op === op.toLowerCase() ? { ...had, fill: holds } : { ...had, stroke: holds } };
  }
  if (op === "sh") {
    const name = ops.at(-1);
    if (name?.t === "name" && pointed(w.doc, dictOf(at(w.doc, w.resources, "Shading"))?.get(nameRead(name.v)) ?? null)) w.to.shaded?.(w.state.clip);
  }
  if (path?.clips === true) w.state = { ...w.state, clip: meet(w.state.clip, path.box) };
  if (op === "gs" && w.to.masked !== undefined) {
    const name = ops.at(-1);
    const mask = name?.t === "name" ? at(w.doc, dictOf(at(w.doc, w.resources, "ExtGState"))?.get(nameRead(name.v)) ?? null, "SMask") : null;
    const form = dictOf(mask)?.get("G");
    if (form !== undefined) w.to.masked(form, w.state.ctm);
  }
  if (op === "q") w.saved.push(w.state);
  else if (op === "Q") w.state = w.saved.pop() ?? w.state;
  else if (op === "cm" && ops.length === 6)
    w.state = { ...w.state, ctm: times(nums(ops) as unknown as Matrix, w.state.ctm) };
  else if (op === "Do") {
    const name = ops.at(-1);
    if (name?.t === "name") draw(w, nameRead(name.v), where, depth);
  } else if (PAINT.has(op)) {
    if (op === "EI") w.to.image?.({ ...where, ref: null, name: null, ctm: w.state.ctm, resources: w.resources });
    w.to.paint();
  }
  else if (op === "g" || op === "rg" || op === "k") w.state = { ...w.state, light: lightOf(nums(ops)) };
  else if (op === "cs") w.state = { ...w.state, light: null };
  // One number may be of an ink of its own, whose 1 is dark; three are red, green and blue, whatever profile they go by.
  else if (op === "sc" || op === "scn") w.state = { ...w.state, light: ops.length > 2 ? lightOf(nums(ops)) : null };
  else if (op === "MP" || op === "DP") w.to.point?.({ op, ...where, operands: ops, resources: w.resources });
  else if (op === "BMC" || op === "BDC" || op === "EMC")
    w.to.mark({ op, ...where, operands: ops, resources: w.resources });
  else if (op === "Tj" || op === "TJ" || op === "'" || op === '"') showOp(w, op, ops, where);
  else textOp(w, op, ops);
}

function content(w: Walk, data: Uint8Array, by: Drawer, depth: number): void {
  let ops: PlacedToken[] = [];
  // A picture that stands in the content begins at its BI.
  let inline: number | null = null;
  for (const t of placedTokens(data)) {
    if (t.token.t !== "op") {
      ops.push(t);
      continue;
    }
    if (t.token.v === "BI") inline = t.at;
    const where = { in: by, at: t.token.v === "EI" && inline !== null ? inline : (ops[0]?.at ?? t.at), end: t.end };
    operate(w, t.token.v, ops.map((o) => o.token), where, depth);
    ops = [];
  }
}

/** The content streams `data` of a page, drawn in order with `resources`; a stream that cannot be read is skipped. */
export function walkContent(
  doc: ObjectDoc,
  data: readonly unknown[],
  resources: PdfValue | null,
  to: Visitor,
): void {
  const state: TextState = {
    ctm: IDENTITY,
    clip: null,
    font: null,
    size: 0,
    charSpace: 0,
    wordSpace: 0,
    scale: 1,
    leading: 0,
    rise: 0,
    mode: 0,
    light: 0,
  };
  const fonts = fontsOf(doc, resources);
  const w: Walk = { doc, to, resources, fonts, state, saved: [], tm: IDENTITY, tlm: IDENTITY, path: new PathWalk() };
  for (const [stream, d] of data.entries())
    if (d instanceof Uint8Array) content(w, d, { stream }, 0);
    else to.unread?.();
}
