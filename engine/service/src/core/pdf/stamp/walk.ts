// A page's content walked for the sections a stamp is: each section marked `/Artifact` with /Type /Pagination at the
// content's top level, as a header and footer tool writes one. Within it, each run of text it shows is read through
// the font it is drawn in, from where the text and graphics matrices put it, into form XObjects it draws; anything it
// paints that is not text is noted, since a stamp draws text only.
import type { ObjRef } from "@agentic-office/types";
import { point, times, walkContent, type Mark, type Show } from "../content/walk.ts";
import { placedTokens, type Token } from "../fill/decode.ts";
import type { DrawFont } from "../fill/fonts.ts";
import { arrayOf, dictOf, nameOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { at } from "../read/values.ts";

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

/** What a show operator draws in `font`, a large backward kern a word space. */
function runOf(s: Show, font: DrawFont): Run {
  const { rise } = s.state;
  const chars = s.parts.map((part, k) =>
    part.t === "num"
      ? part.v <= -250
        ? " "
        : ""
      : s.glyphs.flatMap((g) => (g.part === k ? [font.char(g.code) ?? ""] : [])).join(""),
  );
  const m = s.start;
  return {
    text: chars.join(""),
    from: point(m, 0, rise),
    to: point(times([1, 0, 0, 1, s.width, 0], m), 0, rise),
    size: s.state.size * Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2])),
    ascent: font.ascent / 1000,
    descent: font.descent / 1000,
    font: { name: font.name, entry: font.entry },
  };
}

/** The sections of a page as its content opens and ends them. */
class Sections {
  readonly done: Section[] = [];
  private open: Section | null = null;
  /** Marked-content depth at the page's top level. */
  private depth = 0;
  private readonly doc: ObjectDoc;
  constructor(doc: ObjectDoc) {
    this.doc = doc;
  }

  readonly enters = (): boolean => this.open !== null;
  readonly paint = (): void => {
    if (this.open !== null) this.open.painted = true;
  };
  readonly show = (s: Show): void => {
    if (this.open === null) return;
    const { font, mode } = s.state;
    // Text in a font that cannot be read, or that no one can see, is not a stamp's line that can be said.
    if (font === null || mode === 3 || mode === 7) this.open.painted = true;
    if (font !== null) this.open.runs.push(runOf(s, font));
  };
  readonly mark = (m: Mark): void => {
    if (!("stream" in m.in)) return;
    const { stream } = m.in;
    if (m.op !== "EMC") {
      if (this.depth === 0 && m.op === "BDC") this.begin(m, stream);
      this.depth++;
      return;
    }
    this.depth = Math.max(0, this.depth - 1);
    if (this.depth > 0 || this.open === null) return;
    this.open.end = { stream, at: m.end };
    this.done.push(this.open);
    this.open = null;
  };
  private begin(m: Mark, stream: number): void {
    const tag = tagOf(this.doc, m.operands, m.resources);
    if (tag === null) return;
    this.open = {
      tag,
      start: { stream, at: m.at },
      end: null,
      attached: tag === "pagination" ? attachedOf(this.doc, m.operands, m.resources) : [],
      answer: tag === "answer" ? answerOf(m.operands) : null,
      runs: [],
      painted: false,
    };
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
  const sections = new Sections(doc);
  walkContent(doc, data, resources, sections);
  return sections.done;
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
