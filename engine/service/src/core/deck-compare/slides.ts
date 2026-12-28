// Which slide of one deck is which of the other, and what of a pair differs beside its pieces: its layout, whether it is
// hidden, its background, how it comes in and what moves on it, its notes and its comments. A slide's id tells two
// apart in decks one program wrote; one that writes a deck anew counts them again, so what stands on them speaks too.
import type { PartName, SlideKey } from "@agentic-office/types";
import { bagOf, similarity, type Bag } from "../compare/align.ts";
import { plainText } from "../pieces/text.ts";
import { relationshipsOf } from "../opc/index.ts";
import type { SlideModel } from "../pml/index.ts";
import { layoutOf } from "../pml/match.ts";
import { attr, descendants, kid, MC, P } from "../pml/xml.ts";
import { goneWith } from "../deck-refs/timing.ts";
import { childElements, localName, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { canon, type Spelling } from "./canon.ts";
import { commentsOf, compareComments, type CommentDiff } from "./comments.ts";
import type { Ctx, PropDiff, Properties, SideCtx } from "./ctx.ts";
import { wordsOfSlide, type News } from "./news.ts";
import { compareSheets, type Sheet, type SheetDiff } from "./pieces.ts";
import { piecesIn, wordsIn } from "./pair-pieces.ts";
import { bytesKey, relKind, sameBytes } from "./side.ts";
import { compareBodies, type BodyDiff } from "./text.ts";

export interface SlideDiff {
  /** The slide's place in each deck, from 0. */
  readonly a: number;
  readonly b: number;
  readonly moved: boolean;
  readonly props: readonly PropDiff[];
  readonly sheet: SheetDiff;
  /** "added" or "gone" where one deck alone has notes for it. */
  readonly notes: BodyDiff | "added" | "gone" | null;
  readonly comments: readonly CommentDiff[];
}

interface Traits {
  readonly slide: SlideModel;
  readonly words: Bag;
  readonly title: string;
  readonly images: Bag;
  readonly layout: string;
}

function traitsOf(side: SideCtx, slide: SlideModel): Traits {
  const pieces = piecesIn(slide.pieces).map((p) => p.piece);
  const title = pieces.find((p) => p.placeholder?.type === "title" || p.placeholder?.type === "ctrTitle");
  return {
    slide,
    words: bagOf([...pieces.map(wordsIn), ...(slide.notes?.body?.paragraphs ?? []).map(plainText)].join(" ")),
    title: title === undefined ? "" : wordsIn(title).trim(),
    images: bagOf(pieces.flatMap((p) => (p.picture?.media == null ? [] : [bytesKey(side.s.doc, p.picture.media)])).join(" ")),
    layout: layoutOf(side.s.deck, slide)?.name ?? "",
  };
}

const ENOUGH = 2.9;
function alike(x: Traits, y: Traits, sameIds: boolean): number {
  const [a, b] = [x.slide, y.slide];
  let n = x.layout === y.layout ? 0.5 : 0;
  if (a.creationId !== null && b.creationId !== null) n += a.creationId === b.creationId ? 4 : sameIds ? -3 : 0;
  if (sameIds && a.key === b.key) n += 3;
  if (x.title !== "" && x.title === y.title) n += 1.5;
  if (x.images.size > 0 && y.images.size > 0) n += 2 * similarity(x.images, y.images);
  if (x.words.size === 0 && y.words.size === 0) return n + (a.pieces.length === b.pieces.length ? 2.5 : 1);
  return n + 5 * similarity(x.words, y.words);
}

/** How much of the words of one are in the other, whatever else that says, from 0 to 1. */
function keptOf(x: Bag, y: Bag): number {
  let kept = 0;
  for (const [word, n] of x.words) kept += Math.min(n, y.words.get(word) ?? 0);
  return x.size === 0 ? 1 : kept / x.size;
}

/** Slides of `a` by those of `b` they are, by their places. `known`: those that a join has put there, by their ids. */
export function pairSlides(a: SideCtx, b: SideCtx, rewritten: boolean, news: News | null, known: ReadonlyMap<SlideKey, SlideKey> = new Map()): Map<number, number> {
  const [xs, ys] = [a.s.deck.slides, b.s.deck.slides];
  const pairs = new Map<number, number>();
  const taken = new Set<number>();
  const take = (i: number, j: number): void => {
    pairs.set(i, j);
    taken.add(j);
  };
  // One of the other version, which was put in here before.
  const isNew = ys.map((y) => news?.slides.has(y.key) === true && news.slides.get(y.key) === wordsOfSlide(y) && !xs.some((x) => x.key === y.key));
  const byId = new Map(ys.map((y, j) => [y.key, j] as const));
  xs.forEach((x, i) => {
    const j = byId.get(known.get(x.key) ?? (-1 as SlideKey));
    if (j !== undefined) take(i, j);
  });
  if (!rewritten)
    xs.forEach((x, i) => {
      const j = byId.get(x.key);
      const y = j === undefined || pairs.has(i) || taken.has(j) ? undefined : ys[j];
      if (j !== undefined && y !== undefined && sameBytes(a.s, x.part, b.s, y.part)) take(i, j);
    });
  const left = xs.flatMap((x, i) => (pairs.has(i) ? [] : [{ i, at: traitsOf(a, x) }]));
  // Of a slide that the other version took out, one under another id is a copy, and stays.
  const isCopyOfGone = (i: number, j: number): boolean => news?.gone.has(xs[i]?.key as SlideKey) === true && xs[i]?.key !== ys[j]?.key;
  const right = ys.flatMap((y, j) => (taken.has(j) || isNew[j] === true ? [] : [{ j, at: traitsOf(b, y) }]));
  const scored = left.flatMap(({ i, at }) => right.map(({ j, at: other }) => ({ i, j, n: alike(at, other, !rewritten), off: Math.abs(i - j) }))).filter((s) => s.n >= ENOUGH && !isCopyOfGone(s.i, s.j));
  scored.sort((p, q) => q.n - p.n || p.off - q.off);
  // A slide keeps its id: one with a new id that says more of the same is a copy of it, made before it was written in.
  // Under another title it is another slide, that got the id where two hands each put one in.
  const isCopy = (j: number): boolean => !xs.some((x) => x.key === ys[j]?.key);
  if (!rewritten)
    for (const { i, j, n } of scored) {
      if (xs[i]?.key !== ys[j]?.key || pairs.has(i) || taken.has(j)) continue;
      const [x, y] = [left.find((l) => l.i === i)?.at, right.find((r) => r.j === j)?.at];
      // In a deck that is to be joined the other version's new slides are known, and both hands may have written in it.
      if (x === undefined || y === undefined || (news === null && (x.title !== y.title || keptOf(x.words, y.words) < 0.5))) continue;
      // Where a program counted its slides anew, another one of before is this one.
      if (scored.every((s) => s.n <= n || (s.i === i ? taken.has(s.j) || isCopy(s.j) : s.j !== j || pairs.has(s.i)))) take(i, j);
    }
  for (const { i, j } of scored) if (!pairs.has(i) && !taken.has(j)) take(i, j);
  // One slide left on each side between the same neighbours has all its words other; of a deck written anew, as many.
  for (const { i } of left) {
    if (pairs.has(i)) continue;
    let end = i;
    while (end < xs.length && !pairs.has(end)) end++;
    const [before, after] = [i === 0 ? -1 : pairs.get(i - 1), end === xs.length ? ys.length : pairs.get(end)];
    if (before === undefined || after !== before + 1 + (end - i) || (!rewritten && end - i > 1)) continue;
    for (let k = i; k < end; k++) if (!taken.has(before + 1 + k - i) && isNew[before + 1 + k - i] !== true) take(k, before + 1 + k - i);
  }
  return pairs;
}



/** Whether two slides and all that stands on them are the same bytes, and lead to the same slides and layout. */
export function sameSlide(ctx: Ctx, x: SlideModel, y: SlideModel, sameLayout: boolean): boolean {
  if (x.hidden !== y.hidden || !sameLayout) return false;
  const same = (p: PartName, q: PartName, deep: number): boolean => {
    if (!sameBytes(ctx.a.s, p, ctx.b.s, q)) return false;
    const [rs, qs] = [relationshipsOf(ctx.a.s.doc, p), relationshipsOf(ctx.b.s.doc, q)].map((l) => l.filter((r) => !["slideLayout", "tags", "customXml", "notesMaster"].includes(relKind(r.type))));
    if (rs?.length !== qs?.length) return false;
    return (rs ?? []).every((r) => {
      const o = qs?.find((z) => z.id === r.id);
      if (o === undefined || relKind(o.type) !== relKind(r.type)) return false;
      if (r.part === null || o.part === null) return r.target === o.target;
      if (relKind(r.type) === "slide") return deep > 0 || ctx.a.target(p, r.id) === ctx.b.target(q, o.id);
      return deep > 3 || same(r.part, o.part, deep + 1);
    });
  };
  return same(x.part, y.part, 0);
}

function isInside(t: XmlTokens, el: number, outer: ReadonlySet<number> | undefined): boolean {
  for (let p = el; p !== -1 && outer !== undefined; p = t.parent[p] ?? -1) if (outer.has(p)) return true;
  return false;
}

/** What moves on a slide, each effect by its kind, its piece and what sets it off: what any program keeps of it. */
function effectsSaid(s: Spelling, timing: number): string {
  return descendants(s.t, timing, "cTn", P)
    .filter((e) => attr(s.t, e, "presetClass") !== undefined && !isInside(s.t, e, s.without))
    .map((e) => {
      const on = descendants(s.t, e, "spTgt", P)[0];
      return `${attr(s.t, e, "presetClass")} ${attr(s.t, e, "presetID")} ${on === undefined ? "" : s.shape?.(Number(attr(s.t, on, "spid")))}`;
    })
    .join(", ");
}

/** `alone`: the shapes that only this slide has, whose movements came or went with them. */
function slideProperties(ctx: Ctx, side: SideCtx, slide: SlideModel, shape: (id: number) => string, layout: string, alone: ReadonlySet<number>): Properties {
  const s: Spelling = { ...side.spelling(slide.part), shape };
  const { t } = s;
  const stated = new Map<string, string>([["layout", layout]]);
  if (slide.hidden) stated.set("hidden", "hidden");
  if (!slide.showMasterShapes) stated.set("masterPieces", "hidden");
  const cSld = kid(t, t.root, "cSld", P);
  const bg = cSld === undefined ? undefined : kid(t, cSld, "bg", P);
  if (bg !== undefined) stated.set("background", canon(s, bg));
  const map = kid(t, t.root, "clrMapOvr", P);
  if (map !== undefined && slide.clrMapOvr !== null) stated.set("colourMap", canon(s, map));
  for (const c of childElements(t, t.root)) {
    const [name, inner] = [localName(tagName(t, c)), localName(tagName(t, childElements(t, childElements(t, c)[0] ?? c)[0] ?? c))];
    if (ctx.rewritten && slide.transition?.kind === "cut" && name !== "timing") continue;
    if (name === "transition" || (tagName(t, c) === "mc:AlternateContent" && inner === "transition" && kid(t, c, "Choice", MC) !== undefined))
      stated.set("transition", ctx.rewritten ? (slide.transition?.kind ?? "") : canon(s, c));
    if (name !== "timing") continue;
    const own = new Set(piecesIn(slide.pieces).map((p) => p.piece.fileId));
    const named = descendants(t, c, "spTgt", P).map((e) => Number(attr(t, e, "spid")));
    const without = goneWith(t, c, new Set(named.filter((id) => alone.has(id) || !own.has(id))));
    if (without.has(c)) continue;
    const left: Spelling = { ...s, without };
    const effects = effectsSaid(left, c);
    // The count that each step has among all is the program's.
    const said = ctx.rewritten ? effects : canon(left, c).replace(/(?<=[ |])id=\d+/gu, "");
    const plays = descendants(t, c, "cMediaNode", P).some((e) => !isInside(t, e, without));
    if (said !== "" && (effects !== "" || plays)) stated.set("movements", said);
  }
  return { stated, seen: new Map([["hidden", String(slide.hidden)]]) };
}

export const sheetOf = (side: SideCtx, slide: SlideModel): Sheet => ({ side, part: slide.part, slide, pieces: slide.pieces });

function compareNotes(ctx: Ctx, x: SlideModel, y: SlideModel): SlideDiff["notes"] {
  const [a, b] = [x.notes?.body ?? null, y.notes?.body ?? null];
  const words = (n: typeof a): boolean => n !== null && n.paragraphs.some((p) => plainText(p).trim() !== "");
  if (!words(a) && !words(b)) return null;
  if (x.notes === null || a === null) return "added";
  if (y.notes === null || b === null) return "gone";
  return compareBodies(ctx, { side: ctx.a, part: x.notes.part, slide: x, at: { notes: true }, body: a }, { side: ctx.b, part: y.notes.part, slide: y, at: { notes: true }, body: b }, true);
}

export interface Beside {
  /** What each slide's layout is called in both decks. */
  readonly layouts: readonly [(slide: SlideModel) => string, (slide: SlideModel) => string];
  readonly authors: readonly [ReadonlyMap<string, string>, ReadonlyMap<string, string>];
}

export function compareSlides(ctx: Ctx, a: number, b: number, moved: boolean, beside: Beside): SlideDiff | null {
  const [x, y] = [ctx.a.s.deck.slides[a], ctx.b.s.deck.slides[b]];
  if (x === undefined || y === undefined) return null;
  const [la, lb] = [beside.layouts[0](x), beside.layouts[1](y)];
  if (!ctx.rewritten && sameSlide(ctx, x, y, la === lb)) return moved ? { a, b, moved, props: [], sheet: NO_DIFF, notes: null, comments: [] } : null;
  const sheet = compareSheets(ctx, sheetOf(ctx.a, x), sheetOf(ctx.b, y));
  const { names } = sheet;
  const [had, has] = [new Set([...sheet.pairs.keys()].map((p) => p.piece.fileId)), new Set([...sheet.pairs.values()].map((p) => p.piece.fileId))];
  const alone = (s: SlideModel, known: ReadonlySet<number>): Set<number> => new Set(piecesIn(s.pieces).map((p) => p.piece.fileId).filter((id) => !known.has(id)));
  return {
    a,
    b,
    moved,
    props: ctx.differing("slide", slideProperties(ctx, ctx.a, x, names[0], la, alone(x, had)), slideProperties(ctx, ctx.b, y, names[1], lb, alone(y, has))),
    sheet,
    notes: compareNotes(ctx, x, y),
    comments: compareComments(commentsOf(ctx.a, x, beside.authors[0]), commentsOf(ctx.b, y, beside.authors[1])),
  };
}

/** Two slides that are the same bytes: every piece is the one at its own place. */
export const NO_DIFF: SheetDiff = { pairs: new Map(), pieces: [], gone: [], added: [], redrawn: [], names: [String, String] };
