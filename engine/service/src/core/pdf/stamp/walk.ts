// A page's content walked for the sections a stamp is: each section marked `/Artifact` with /Type /Pagination at the
// content's top level, as a header and footer tool writes one. Within it, each run of text it shows is read through
// the font it is drawn in, from where the text and graphics matrices put it, into form XObjects it draws; anything it
// paints that is not text is noted, since a stamp draws text only.
import type { ObjRef } from "@agentic-office/types";
import { placedTokens, type PlacedToken, type Token } from "../fill/decode.ts";
import { fontFrom, type DrawFont } from "../fill/fonts.ts";
import { arrayOf, dictOf, nameOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { at, numbers } from "../read/values.ts";

type Matrix = readonly [number, number, number, number, number, number];
const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];

/** `a` then `b`: a point goes through a, then through b. */
const times = (a: Matrix, b: Matrix): Matrix => [
  a[0] * b[0] + a[1] * b[2],
  a[0] * b[1] + a[1] * b[3],
  a[2] * b[0] + a[3] * b[2],
  a[2] * b[1] + a[3] * b[3],
  a[4] * b[0] + a[5] * b[2] + b[4],
  a[4] * b[1] + a[5] * b[3] + b[5],
];
const point = (m: Matrix, x: number, y: number): { x: number; y: number } => ({
  x: m[0] * x + m[2] * y + m[4],
  y: m[1] * x + m[3] * y + m[5],
});

/**
 * A run of text one show operator draws: its characters, its baseline's ends in user space, its size as drawn, and its
 * font as the resources it was drawn with hold it.
 */
export interface Run {
  readonly text: string;
  readonly from: { readonly x: number; readonly y: number };
  readonly to: { readonly x: number; readonly y: number };
  readonly size: number;
  readonly ascent: number;
  readonly descent: number;
  readonly font: { readonly name: string; readonly entry: PdfValue };
}

/**
 * One marked section of the content ao reads: a pagination artifact, or an answer ao wrote in a place a page prints
 * for one (core/pdf/answer); where it starts and ends, by stream and byte, the page edges its /Attached names (Top,
 * Bottom, Left, Right), an answer's properties, and what it draws.
 */
export interface Section {
  readonly tag: "pagination" | "answer";
  readonly start: { readonly stream: number; readonly at: number };
  end: { readonly stream: number; readonly at: number } | null;
  readonly attached: readonly string[];
  /** An answer's /BBox, the place's box in user space, and its /ActualText, the answer's own text. */
  readonly answer: { readonly box: readonly number[]; readonly text: Uint8Array | null } | null;
  readonly runs: Run[];
  /** It paints a path, an image or a shading, or shows text no one can see or no font of it reads. */
  painted: boolean;
}

interface State {
  ctm: Matrix;
  font: DrawFont | null;
  size: number;
  charSpace: number;
  wordSpace: number;
  scale: number;
  leading: number;
  rise: number;
  mode: number;
}

interface Walk {
  readonly doc: ObjectDoc;
  resources: PdfValue | null;
  fonts: (name: string) => DrawFont | null;
  state: State;
  readonly saved: State[];
  tm: Matrix;
  tlm: Matrix;
  /** Marked-content depth at the page's top level. */
  depth: number;
  open: Section | null;
  readonly sections: Section[];
}

const PAINT = new Set(["f", "F", "f*", "B", "B*", "b", "b*", "S", "s", "sh", "EI"]);
const SHOW = new Set(["Tj", "TJ", "'", '"']);

const nums = (ops: readonly Token[]): number[] => ops.flatMap((t) => (t.t === "num" ? [t.v] : []));
const lastName = (ops: readonly Token[]): string | null => {
  const t = ops.at(-1);
  return t?.t === "name" ? t.v : null;
};

/** The tag ao writes an answer under, in a place a page prints for one: a tag of its own (core/pdf/answer). */
export const ANSWER_TAG = "AOAnswer";

/** An answer's properties as its BDC writes them inline: /BBox's numbers and /ActualText's bytes. */
function answerOf(ops: readonly Token[]): NonNullable<Section["answer"]> {
  const after = (key: string): Token | undefined => {
    const k = ops.findIndex((t) => t.t === "name" && t.v === key);
    return k < 0 ? undefined : ops[k + 1];
  };
  const box = after("BBox");
  const text = after("ActualText");
  return {
    box: box?.t === "array" ? box.v.flatMap((t) => (t.t === "num" ? [t.v] : [])) : [],
    text: text?.t === "str" ? text.v : null,
  };
}

/** The section a BDC opens that ao reads: a pagination artifact or an answer of ao's; null for any other. */
function tagOf(
  doc: ObjectDoc,
  ops: readonly Token[],
  resources: PdfValue | null,
): Section["tag"] | null {
  if (ops[0]?.t === "name" && ops[0].v === ANSWER_TAG) return "answer";
  return isPagination(doc, ops, resources) ? "pagination" : null;
}

/** Whether a BDC's operands mark a pagination artifact: inline, or as a property list of the resources. */
function isPagination(doc: ObjectDoc, ops: readonly Token[], resources: PdfValue | null): boolean {
  if (ops[0]?.t !== "name" || ops[0].v !== "Artifact") return false;
  const rest = ops.slice(1);
  const named = rest.length === 1 && rest[0]?.t === "name" ? rest[0].v : null;
  if (named !== null)
    return (
      nameOf(at(doc, at(doc, at(doc, resources, "Properties"), named), "Type")) === "Pagination"
    );
  return rest.some(
    (t, k) =>
      t.t === "name" &&
      t.v === "Type" &&
      rest[k + 1]?.t === "name" &&
      rest[k + 1]?.v === "Pagination",
  );
}

/** The page edges a pagination BDC's /Attached names: in its inline properties, or in its resources' property list. */
function attachedOf(doc: ObjectDoc, ops: readonly Token[], resources: PdfValue | null): string[] {
  const rest = ops.slice(1);
  const named = rest.length === 1 && rest[0]?.t === "name" ? rest[0].v : null;
  if (named !== null) {
    const listed = at(doc, at(doc, at(doc, resources, "Properties"), named), "Attached");
    return (arrayOf(listed) ?? []).flatMap((v) => (v.t === "name" ? [v.v] : []));
  }
  const list = rest.find((_, k) => rest[k - 1]?.t === "name" && rest[k - 1]?.v === "Attached");
  return list?.t === "array" ? list.v.flatMap((t) => (t.t === "name" ? [t.v] : [])) : [];
}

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
function codesOf(font: DrawFont, bytes: Uint8Array): number[] {
  if (!font.twoByte) return [...bytes];
  const out: number[] = [];
  for (let i = 0; i + 1 < bytes.length; i += 2)
    out.push(((bytes[i] ?? 0) << 8) | (bytes[i + 1] ?? 0));
  return out;
}

/** One show operator: its text, and the text matrix moved past it. A large backward kern is a word space. */
function show(w: Walk, parts: readonly Token[]): void {
  const s = w.state;
  const font = s.font;
  // Text in a font that cannot be read is not a stamp's line that can be said.
  if (font === null) {
    if (w.open !== null) w.open.painted = true;
    return;
  }
  const start = times(w.tm, s.ctm);
  let text = "";
  const move = (tx: number): void => {
    w.tm = times([1, 0, 0, 1, tx, 0], w.tm);
  };
  for (const part of parts) {
    if (part.t === "num") {
      if (part.v <= -250) text += " ";
      move((-part.v / 1000) * s.size * s.scale);
      continue;
    }
    if (part.t !== "str") continue;
    for (const code of codesOf(font, part.v)) {
      text += font.char(code) ?? "";
      const space = !font.twoByte && code === 32 ? s.wordSpace : 0;
      move(((font.width(code) / 1000) * s.size + s.charSpace + space) * s.scale);
    }
  }
  const end = times(w.tm, s.ctm);
  const size = s.size * Math.sqrt(Math.abs(start[0] * start[3] - start[1] * start[2]));
  if (w.open !== null && (s.mode === 3 || s.mode === 7)) w.open.painted = true;
  w.open?.runs.push({
    text,
    from: point(start, 0, s.rise),
    to: point(end, 0, s.rise),
    size,
    ascent: font.ascent / 1000,
    descent: font.descent / 1000,
    font: { name: font.name, entry: font.entry },
  });
}

/** The text operators: where the next line starts, and what is shown. */
function textOp(w: Walk, op: string, ops: readonly Token[]): void {
  const n = nums(ops);
  const s = w.state;
  const line = (tx: number, ty: number): void => {
    w.tlm = times([1, 0, 0, 1, tx, ty], w.tlm);
    w.tm = w.tlm;
  };
  if (op === "BT") [w.tm, w.tlm] = [IDENTITY, IDENTITY];
  else if (op === "Tf") {
    const name = ops.find((t) => t.t === "name");
    s.font = name?.t === "name" ? w.fonts(name.v) : null;
    s.size = n[0] ?? s.size;
  } else if (op === "Tm" && n.length === 6) w.tm = w.tlm = n as unknown as Matrix;
  else if (op === "Td") line(n[0] ?? 0, n[1] ?? 0);
  else if (op === "TD") {
    s.leading = -(n[1] ?? 0);
    line(n[0] ?? 0, n[1] ?? 0);
  } else if (op === "T*") line(0, -s.leading);
  else if (op === "TL") s.leading = n[0] ?? 0;
  else if (op === "Tc") s.charSpace = n[0] ?? 0;
  else if (op === "Tw") s.wordSpace = n[0] ?? 0;
  else if (op === "Tz") s.scale = (n[0] ?? 100) / 100;
  else if (op === "Ts") s.rise = n[0] ?? 0;
  else if (op === "Tr") s.mode = n[0] ?? 0;
  else if (SHOW.has(op)) {
    if (op === "'" || op === '"') line(0, -s.leading);
    if (op === '"') [s.wordSpace, s.charSpace] = [n[0] ?? 0, n[1] ?? 0];
    const shown = ops.at(-1);
    show(w, shown?.t === "array" ? shown.v : shown === undefined ? [] : [shown]);
  }
}

/** A form XObject drawn inside an open section: its content under its matrix, with its own resources. */
function drawForm(w: Walk, name: string, depth: number): void {
  const xobject = at(w.doc, at(w.doc, w.resources, "XObject"), name);
  const subtype = nameOf(at(w.doc, xobject, "Subtype"));
  if (subtype !== "Form") {
    if (w.open !== null) w.open.painted = true;
    return;
  }
  const ref = dictOf(at(w.doc, w.resources, "XObject"))?.get(name);
  const data = ref?.t === "ref" ? w.doc.decoded(ref.v) : null;
  if (!(data instanceof Uint8Array) || depth > 4) return;
  const matrix = numbers(w.doc, at(w.doc, xobject, "Matrix")) ?? [];
  const outer = {
    resources: w.resources,
    fonts: w.fonts,
    state: { ...w.state },
    tm: w.tm,
    tlm: w.tlm,
  };
  const own = at(w.doc, xobject, "Resources");
  if (own !== null) [w.resources, w.fonts] = [own, fontsOf(w.doc, own)];
  if (matrix.length === 6) w.state.ctm = times(matrix as unknown as Matrix, w.state.ctm);
  walkTokens(w, placedTokens(data), -1, depth + 1);
  Object.assign(w, outer);
}

/** One operator; `stream` is the page's content stream the tokens are in, -1 inside a form XObject. */
function operate(
  w: Walk,
  op: string,
  ops: readonly { token: Token; at: number }[],
  stream: number,
  end: number,
  depth: number,
): void {
  const tokens = ops.map((o) => o.token);
  if (op === "q") w.saved.push({ ...w.state });
  else if (op === "Q") w.state = w.saved.pop() ?? w.state;
  else if (op === "cm" && tokens.length === 6)
    w.state.ctm = times(nums(tokens) as unknown as Matrix, w.state.ctm);
  else if (op === "Do") {
    const name = lastName(tokens);
    if (name !== null && w.open !== null) drawForm(w, name, depth);
  } else if (PAINT.has(op)) {
    if (w.open !== null) w.open.painted = true;
  } else if (stream >= 0 && (op === "BDC" || op === "BMC")) {
    const tag = w.depth === 0 && op === "BDC" ? tagOf(w.doc, tokens, w.resources) : null;
    if (tag !== null)
      w.open = {
        tag,
        start: { stream, at: ops[0]?.at ?? 0 },
        end: null,
        attached: tag === "pagination" ? attachedOf(w.doc, tokens, w.resources) : [],
        answer: tag === "answer" ? answerOf(tokens) : null,
        runs: [],
        painted: false,
      };
    w.depth++;
  } else if (stream >= 0 && op === "EMC") {
    w.depth = Math.max(0, w.depth - 1);
    if (w.depth === 0 && w.open !== null) {
      w.open.end = { stream, at: end };
      w.sections.push(w.open);
      w.open = null;
    }
  } else textOp(w, op, tokens);
}

function walkTokens(w: Walk, tokens: readonly PlacedToken[], stream: number, depth: number): void {
  let ops: PlacedToken[] = [];
  for (const t of tokens) {
    if (t.token.t !== "op") {
      ops.push(t);
      continue;
    }
    operate(w, t.token.v, ops, stream, t.end, depth);
    ops = [];
  }
}

const PAGINATION = new TextEncoder().encode("Pagination");
const ANSWER = new TextEncoder().encode(ANSWER_TAG);

/** Whether `data` holds the bytes of `word`. */
function holds(data: Uint8Array, word: Uint8Array): boolean {
  for (let i = data.indexOf(word[0] ?? 0); i >= 0; i = data.indexOf(word[0] ?? 0, i + 1))
    if (word.every((b, k) => data[i + k] === b)) return true;
  return false;
}

/**
 * The pagination sections and ao's answers of a page's content, its streams `streams` drawn in order with
 * `resources`. A page whose content and property lists name neither is not walked.
 */
export function sectionsOf(
  doc: ObjectDoc,
  streams: readonly ObjRef[],
  resources: PdfValue | null,
): Section[] {
  const data = streams.map((s) => doc.decoded(s));
  const properties = dictOf(at(doc, resources, "Properties"));
  const named = [...(properties?.values() ?? [])].some(
    (p) => nameOf(at(doc, p, "Type")) === "Pagination",
  );
  const marked = (d: unknown): boolean =>
    d instanceof Uint8Array && (holds(d, PAGINATION) || holds(d, ANSWER));
  if (!named && !data.some(marked)) return [];
  const state: State = {
    ctm: IDENTITY,
    font: null,
    size: 0,
    charSpace: 0,
    wordSpace: 0,
    scale: 1,
    leading: 0,
    rise: 0,
    mode: 0,
  };
  const w: Walk = {
    doc,
    resources,
    fonts: fontsOf(doc, resources),
    state,
    saved: [],
    tm: IDENTITY,
    tlm: IDENTITY,
    depth: 0,
    open: null,
    sections: [],
  };
  for (const [k, d] of data.entries())
    if (d instanceof Uint8Array) walkTokens(w, placedTokens(d), k, 0);
  return w.sections;
}

/**
 * What content drawn in order leaves open at its end, in the order it opened them: graphics states it saved and did
 * not restore ("q"), marked-content sequences it began and did not end ("BDC"); and whether it restores a state it
 * never saved, which a "q" set before it would then answer, changing how the page draws.
 */
export interface Balance {
  readonly open: readonly ("q" | "BDC")[];
  readonly under: boolean;
}

export function balanceOf(data: readonly Uint8Array[]): Balance {
  const open: ("q" | "BDC")[] = [];
  let under = false;
  const close = (kind: "q" | "BDC"): boolean => {
    const k = open.lastIndexOf(kind);
    if (k >= 0) open.splice(k, 1);
    return k >= 0;
  };
  for (const d of data)
    for (const { token } of placedTokens(d)) {
      if (token.t !== "op") continue;
      if (token.v === "q") open.push("q");
      else if (token.v === "Q") under = !close("q") || under;
      else if (token.v === "BDC" || token.v === "BMC") open.push("BDC");
      else if (token.v === "EMC") close("BDC");
    }
  return { open, under };
}
