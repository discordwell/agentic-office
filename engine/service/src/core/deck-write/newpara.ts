// A new paragraph's look: nothing explicit where the chain gives its class, and the habit's explicit values where the
// class value is a habit. `like` copies the named paragraph's explicit look exactly, departures included, and never a
// link. In a free text box or table cell a new paragraph takes what the worded paragraph beside it states for itself and
// no more (what Enter at the end of its text gives), in a placeholder's body what all its paragraphs at that level state
// alike, and the habit fills only what that leaves to the chain; under another line it is no larger than that one
// (line-size.ts). With classes off a new paragraph copies its neighbour exactly.
// Marked text shows its marks, and those every line there has and prints none of: a title with one word in italics
// is bold where the deck's titles are.
import type { ClassLook, Mark } from "@agentic-office/contracts";
import type { MarkSpan } from "@agentic-office/types";
import { levelSize } from "../pml/index.ts";
import { A } from "../pml/xml.ts";
import type { Agreed } from "./agreed-look.ts";
import { worded } from "./beside-look.ts";
import { classFor, habits, stateColor, stateRun, statePara, type ClassWhere } from "./class-look.ts";
import { unsaid } from "./class-unsaid.ts";
import { eastAsianFaced, eastAsianOn, holdsEastAsian } from "./east-asian-face.ts";
import {
  attrOf,
  BULLETS,
  FILLS,
  newEl,
  PPR_ATTRS,
  RPR_ATTRS,
  withAttr,
  type El,
} from "./el.ts";
import type { NearLook } from "./near-look.ts";
import { levelOf, onRuns, type Item, type Para } from "./para.ts";
import type { DeckWork } from "./work.ts";
import { proofed, unlinked, withBreaks, withMarks, wordsRun } from "./words.ts";

/** Where a new paragraph's look comes from. */
export type LookSource =
  | {
      readonly kind: "class";
      readonly where: ClassWhere;
      /** A free text box or table cell, which takes its own box's look where its class keeps no habit. */
      readonly free: boolean;
      readonly neighbour: Para | null;
      /** What every worded line of its level in a placeholder's body states alike (agreed-look.ts), a new line's too. */
      readonly agreed: Agreed | null;
      /** The most points it stands at under the lines beside it (line-size.ts); null for no bound. */
      readonly most: number | null;
    }
  /** A new text box whose size is named: the look of the deck's words nearest that size. */
  | { readonly kind: "near"; readonly near: NearLook }
  | { readonly kind: "like"; readonly para: Para }
  | { readonly kind: "copy"; readonly para: Para | null };

function ownRun(p: Para | null): El | null {
  const r = p === null ? undefined : wordsRun(p);
  return r !== undefined
    ? r.rPr
    : p?.end === null || p?.end === undefined
      ? null
      : { ...p.end, qname: p.end.qname.replace(/endParaRPr$/u, "rPr") };
}

/**
 * The paragraph's own explicit look: its a:pPr and the a:rPr its words stand in, the look the a:pPr states for its text on that
 * run, with no link and no proofing marks.
 */
function ownLook(from: Para | null, pfx: string): { pPr: El | null; rPr: El | null } {
  const p = from === null ? null : onRuns(from);
  const rPr = ownRun(p);
  return {
    pPr: p?.pPr ?? null,
    rPr: rPr === null ? null : unlinked(proofed(rPr) ?? newEl(`${pfx}rPr`)),
  };
}

const langOf = (p: Para | null): string | undefined => {
  const r = ownRun(p);
  return r === null ? undefined : attrOf(r, "lang");
};

type Base = { pPr: El | null; rPr: El | null; have: Mark[] };

const on = (rPr: El | null, name: string): boolean =>
  rPr !== null && ["1", "true"].includes(attrOf(rPr, name) ?? "");

/** The marks but bold and italic, each with the attribute that gives it and whether its value does. */
const LINED: readonly (readonly [Mark, string, (value: string) => boolean])[] = [
  ["u", "u", (v) => v !== "none"],
  ["s", "strike", (v) => v !== "noStrike"],
  ["sup", "baseline", (v) => Number.parseFloat(v) > 0],
  ["sub", "baseline", (v) => Number.parseFloat(v) < 0],
];

/** Those of them a run states for itself: a line under, a line through, raised or lowered. */
const lined = (rPr: El | null): (readonly [Mark, string])[] =>
  LINED.flatMap(([m, name, is]) => {
    const value = rPr === null ? undefined : attrOf(rPr, name);
    return value !== undefined && is(value) ? [[m, name] as const] : [];
  });

/** A copied paragraph's look: its own explicit values, the marks they show. */
const copied = (para: Para | null, pfx: string): Base => {
  const own = ownLook(para, pfx);
  return { ...own, have: marksOf(own.rPr, {}) };
};

const states = (el: El | null, attr: string): boolean => el !== null && attrOf(el, attr) !== undefined;
const holds = (el: El | null, locals: readonly string[]): boolean =>
  el !== null && el.kids.some((k) => k.ns === A && locals.includes(k.local));

/** The values of `look` that a paragraph's own a:rPr and a:pPr leave to the chain. */
function unstated(look: ClassLook, own: { pPr: El | null; rPr: El | null }): ClassLook {
  const { rPr, pPr } = own;
  const out: { -readonly [K in keyof ClassLook]: ClassLook[K] } = { ...look };
  if (states(rPr, "sz")) delete out.sizePt;
  if (states(rPr, "b")) delete out.bold;
  if (states(rPr, "i")) delete out.italic;
  if (holds(rPr, FILLS)) delete out.color;
  if (holds(rPr, ["latin"])) delete out.face;
  if (states(pPr, "algn")) delete out.align;
  if (holds(pPr, BULLETS)) delete out.bullet;
  return out;
}

/** An a:rPr at no more than the points `src` bounds a line of `level` to, whose size is its own or its level's. */
function noLarger(rPr: El, w: DeckWork, src: Extract<LookSource, { kind: "class" }>, level: number): El {
  if (src.most === null) return rPr;
  const own = attrOf(rPr, "sz");
  const size = own === undefined ? levelSize(w.state.deck, src.where.slide, src.where.at, level) : Number(own) / 100;
  return size === null || size <= src.most ? rPr : withAttr(rPr, "sz", String(Math.round(src.most * 100)), RPR_ATTRS);
}

/** The marks a run shows: its own, and for bold and italic, where it states neither, those of the chain. */
function marksOf(rPr: El | null, chain: { readonly bold?: boolean; readonly italic?: boolean }): Mark[] {
  const shows = (attr: string, by: boolean | undefined): boolean => (states(rPr, attr) ? on(rPr, attr) : by === true);
  return [
    ...(shows("b", chain.bold) ? (["b"] as const) : []),
    ...(shows("i", chain.italic) ? (["i"] as const) : []),
    ...lined(rPr).map(([m]) => m),
  ];
}

/** Under or over a worded line of a free box: what that line states for itself, its setting too where it is of its level. */
function fromBeside(w: DeckWork, src: Extract<LookSource, { kind: "class" }>, near: Para, pfx: string, level: number): Base {
  const own = ownLook(near, pfx);
  const cls = classFor(w, src.where, level);
  const { align, bullet } = habits(cls);
  const set: ClassLook = { ...(align === undefined ? {} : { align }), ...(bullet === undefined ? {} : { bullet }) };
  const pPr = levelOf(near) === level ? own.pPr : statePara(newEl(`${pfx}pPr`), set, pfx);
  const chain = Object.fromEntries((["bold", "italic"] as const).map((p) => [p, cls?.source[p] !== "habit" && cls?.look[p] === true]));
  return { pPr, rPr: own.rPr === null ? null : noLarger(own.rPr, w, src, level), have: marksOf(own.rPr, chain) };
}

/**
 * A class's look: its habits stated; the look all lines of the level state alike in a placeholder's body comes first (a
 * departure from the class too), so a new line looks like its neighbours, and the habits fill the rest.
 */
function fromClass(
  w: DeckWork,
  src: Extract<LookSource, { kind: "class" }>,
  pfx: string,
  level: number,
  text: string,
): Base {
  if (src.free && worded(src.neighbour)) return fromBeside(w, src, src.neighbour, pfx, level);
  const cls = classFor(w, src.where, level);
  const same = src.neighbour !== null && levelOf(src.neighbour) === level;
  const own = src.free && same ? ownLook(src.neighbour, pfx) : src.agreed;
  const look = own === null ? habits(cls) : unstated(habits(cls), own);
  const lang = langOf(src.neighbour);
  const from = own?.rPr ?? newEl(`${pfx}rPr`);
  const said = lang === undefined || states(from, "lang") ? from : withAttr(from, "lang", lang, RPR_ATTRS);
  const sized = noLarger(unsaid(w.state.deck, stateRun(said, look, pfx), cls, src.where, pfx), w, src, level);
  // A line beside it in East Asian letters shows what draws them, by the face it names or by naming none.
  const shown = holdsEastAsian(src.neighbour?.items ?? []);
  const face = shown ? null : eastAsianOn(w.state.deck, src.where.slide, src.where.role);
  const rPr = eastAsianFaced(sized, face, text, pfx) ?? sized;
  const pPr = statePara(own?.pPr ?? newEl(`${pfx}pPr`), look, pfx);
  return { pPr, rPr: rPr.attrs.length === 0 && rPr.kids.length === 0 ? null : rPr, have: marksOf(rPr, cls?.look ?? {}) };
}

/** A new text box's look as lookNear found it. */
function fromNear({ look, color, eastAsia }: NearLook, pfx: string, text: string): Base {
  const run = stateRun(newEl(`${pfx}rPr`), look, pfx);
  const inked = color === null ? run : stateColor(run, color, pfx);
  const rPr = eastAsianFaced(inked, eastAsia, text, pfx) ?? inked;
  const have: Mark[] = [
    ...(look.bold === true ? (["b"] as const) : []),
    ...(look.italic === true ? (["i"] as const) : []),
  ];
  const bare = rPr.attrs.length === 0 && rPr.kids.length === 0;
  return { pPr: statePara(newEl(`${pfx}pPr`), look, pfx), rPr: bare ? null : rPr, have };
}

/** The a:pPr and a:rPr a new paragraph of `text` at `level` starts from, before its marks. */
function baseLook(w: DeckWork, src: LookSource, pfx: string, level: number, text: string): Base {
  if (src.kind === "near") return fromNear(src.near, pfx, text);
  return src.kind === "class" ? fromClass(w, src, pfx, level, text) : copied(src.para, pfx);
}

/** The runs of new text: one per marked span, each showing exactly its marks, ↵ written as a break. */
function runsOf(
  pfx: string,
  rPr: El | null,
  text: string,
  marks: readonly MarkSpan[],
  have: readonly Mark[],
): Item[] {
  if (marks.length === 0) return withBreaks(pfx, rPr, text, null);
  return marks.flatMap((s) => {
    const piece = text.slice(s.from, s.to);
    if (piece === "") return [];
    return withBreaks(pfx, withMarks(rPr ?? newEl(`${pfx}rPr`), s.marks, have), piece, null);
  });
}

/**
 * The run look text with no mark starts from: the copied run's own marks dropped where they are not among `given`, the
 * marks the copied line leaves unprinted, so a lead-in's bold is that line's mark and not the new line's.
 */
function unmarked(rPr: El | null, given: readonly Mark[]): El | null {
  let out = rPr;
  for (const m of ["b", "i"] as const)
    if (out !== null && on(out, m) && !given.includes(m)) out = withAttr(out, m, null, RPR_ATTRS);
  for (const [m, name] of lined(rPr)) if (out !== null && !given.includes(m)) out = withAttr(out, name, null, RPR_ATTRS);
  return out;
}

/** The spans with the marks their line leaves unprinted, which it would not say it asks. */
const withGiven = (marks: readonly MarkSpan[], given: readonly Mark[]): readonly MarkSpan[] =>
  given.length === 0 ? marks : marks.map((s) => ({ ...s, marks: [...new Set([...s.marks, ...given])] }));

/**
 * A new paragraph of `text` at `level` in the body's prefix, its look from `src`. Text with no mark drops the copied
 * run's marks that its line prints (`given`, where known: those it leaves unprinted); text with marks has the unprinted
 * ones beside its own.
 */
export function newParagraph(
  w: DeckWork,
  pfx: string,
  text: string,
  marks: readonly MarkSpan[],
  level: number,
  src: LookSource,
  given: readonly Mark[] | null = null,
): Para {
  const base = baseLook(w, src, pfx, level, text);
  const pPr = withAttr(
    base.pPr ?? newEl(`${pfx}pPr`),
    "lvl",
    level > 1 ? String(level - 1) : null,
    PPR_ATTRS,
  );
  const empty = pPr.attrs.length === 0 && pPr.kids.length === 0;
  const rPr = marks.length === 0 && given !== null ? unmarked(base.rPr, given) : base.rPr;
  const unprinted = (given ?? []).filter((m) => base.have.includes(m));
  return {
    pfx,
    open: `<${pfx}p>`,
    pPr: empty ? null : pPr,
    def: null,
    items: runsOf(pfx, rPr, text, src.kind === "like" ? marks : withGiven(marks, unprinted), base.have),
    end: null,
    tail: [],
  };
}
