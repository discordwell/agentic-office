// What one file changed of another, put onto a third that comes from the same one: `theirs` against `base`, written
// into `now`, every part of which stays byte for byte as it is where nothing goes in. The lines of the three are paired
// by the caller, as a compare tells them; what stands in a line, a cell's paragraphs or a control's, is paired here.
import type { Steps } from "@agentic-office/contracts/turns";
import type { OpenDocument } from "@agentic-office/contracts";
import type { OpId, PartName, StoryScope } from "@agentic-office/types";
import { wordAnchors } from "../anchors/word-names.ts";
import { DEFAULTS, type Turn } from "../compare/look.ts";
import { elementText } from "../join/parts.ts";
import { NO_EFFECT, withRefs, withRefsDecided } from "../ops/refs.ts";
import { idFloor } from "../revisions/write/ids.ts";
import { attr, child, children, namedPart, readDocument, related, sectionProps, type Named, type Story, type WDoc, type WPara } from "../wml/index.ts";
import { mainDocumentPart, relationshipsOf, replaceParts } from "../opc/index.ts";
import { decodeText, elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";
import { Blocks, type Kin, type Met, type Only, type Wishes } from "./blocks.ts";
import { Carrying } from "./carry.ts";
import { withData } from "./data.ts";
import { Side } from "./side.ts";
import { patched, elementsOf, type Kind, type Prop } from "./props.ts";
import { referencesKept } from "../comments/kept-ref.ts";
import { wholeBookmarks } from "./bookmarks.ts";
import { roundMarks, wholeRemarks, withMoved, withRemarks, withStruck, type Remarks } from "./remarks.ts";
import { withAnswers, withWholeMarks } from "./whole.ts";

/** One part of the three files: its scope in each, null in one that has no such part, and which line is which. */
export interface PartKin extends Kin {
  readonly scope: { readonly base: StoryScope; readonly theirs: StoryScope | null; readonly now: StoryScope | null };
  readonly only: Only | null;
}
export interface OntoAsk extends Omit<Wishes, "only" | "heads" | "remarked" | "shifted" | "newer" | "back" | "whole" | "again" | "revised" | "both" | "keeps"> {
  readonly base: OpenDocument;
  readonly theirs: OpenDocument;
  readonly now: OpenDocument;
  readonly parts: readonly PartKin[];
  /** The styles whose look `theirs` changed, by name, each with what it changed; none where they are not asked for. */
  readonly styles: ReadonlyMap<string, readonly Turn[]>;
  readonly remarks: Remarks;
  /** The pages of the last section are asked for. */
  readonly pages: boolean;
  /** The page heads that only one of the two files has and that are asked for; null for all. */
  readonly heads: { readonly base: ReadonlySet<StoryScope>; readonly theirs: ReadonlySet<StoryScope> } | null;
}
export interface PlacedMet extends Met {
  readonly part: PartKin;
}
export type Onto =
  | {
      readonly ok: true;
      /** null: nothing goes in. */
      readonly doc: OpenDocument | null;
      readonly clashes: readonly PlacedMet[];
      /** What came over that Word keeps no tracked change of; empty where nothing is tracked. */
      readonly untracked: readonly string[];
    }
  | { readonly ok: false; readonly why: string };

/** The name of changes that are accepted as soon as they are written. */
const WRITTEN = { author: "ao", date: "2000-01-01T00:00:00Z" };
const COUNTS = /\b(?:REF|NOTEREF|PAGEREF|STYLEREF|SEQ)\b/u;
const NOTE = { fn: "w:footnote", en: "w:endnote" } as const;

const storyOf = (w: WDoc, scope: StoryScope | null): Story | undefined => w.stories.find((s) => s.scope === scope);
function up(n: Named, el: number, name: string): number {
  let at = el;
  while (at >= 0 && n.name[at] !== name) at = n.t.parent[at] ?? -1;
  return at;
}
function parasOf(w: WDoc, scope: StoryScope | null): Map<number, WPara> {
  const out = new Map<number, WPara>();
  const walk = (blocks: Story["blocks"]): void => {
    for (const b of blocks)
      if (b.k === "p") out.set(b.at, b);
      else if (b.k === "sdt") walk(b.blocks);
      else for (const r of b.rows) for (const c of r.cells) walk(c.blocks);
  };
  walk(storyOf(w, scope)?.blocks ?? []);
  return out;
}

/** The notes of `base` in another version, both ways, by the lines of theirs that are paired. */
function notesOf(ask: OntoAsk, docs: { base: WDoc; theirs: WDoc; now: WDoc }, side: "theirs" | "now"): Map<string, string> {
  const out = new Map<string, string>();
  for (const p of ask.parts) {
    const kind = p.scope.base === "fn" ? "fn" : p.scope.base === "en" ? "en" : null;
    if (kind === null) continue;
    const [b, x] = [storyOf(docs.base, p.scope.base)?.named, storyOf(docs[side], p.scope[side])?.named];
    if (b === undefined || x === undefined) continue;
    for (const [from, to] of p[side]) {
      const [f, g] = [up(b, from, NOTE[kind]), up(x, to, NOTE[kind])];
      if (f >= 0 && g >= 0) out.set(`${kind}:${attr(x, g, "w", "id") ?? ""}`, `${kind}:${attr(b, f, "w", "id") ?? ""}`);
    }
  }
  // One whose mark a pending change strikes has no line: it is the one with its words, and with its number where several read alike.
  const taken = new Set(out.values());
  for (const kind of ["fn", "en"] as const) {
    const notes = (w: WDoc): (readonly [string, string])[] => {
      const n = storyOf(w, kind)?.named;
      return n === undefined ? [] : [...containers(n, kind).keys()].map((name) => [name, noteWords(w, kind, name.slice(3))] as const);
    };
    const left = notes(docs.base).filter(([name]) => !taken.has(name));
    for (const [name, words] of left.length === 0 ? [] : notes(docs[side])) {
      if (out.has(name)) continue;
      const alike = left.filter(([own, said]) => said === words && !taken.has(own));
      const [to] = alike.find(([own]) => own === name) ?? alike[0] ?? [];
      if (to === undefined) continue;
      out.set(name, to);
      taken.add(to);
    }
  }
  return out;
}

/** The list of `now` that each of `theirs` is: the one most of its lines are in there, or one defined alike. */
function listsOf(ask: OntoAsk, docs: { base: WDoc; theirs: WDoc; now: WDoc }): (numId: number) => number | null {
  let votes: Map<number, Map<number, number>> | null = null;
  const counted = (): Map<number, Map<number, number>> => {
    const votes = new Map<number, Map<number, number>>();
    for (const p of ask.parts) {
    const [B, T, N] = [parasOf(docs.base, p.scope.base), parasOf(docs.theirs, p.scope.theirs), parasOf(docs.now, p.scope.now)];
    for (const [b, t] of p.theirs) {
      const [w, x, y] = [B.get(b)?.numPr?.numId, T.get(t)?.numPr?.numId, N.get(p.now.get(b) ?? -1)?.numPr?.numId];
      // A line that went into a list of another kind says nothing of which list that is.
      if (x == null || y == null || w == null || numbersOf(ask.base, w) !== numbersOf(ask.theirs, x)) continue;
      const by = votes.get(x) ?? new Map<number, number>();
      votes.set(x, by.set(y, (by.get(y) ?? 0) + 1));
    }
    }
    return votes;
  };
  const seen = new Map<string, string>();
  /** How a list writes its numbers, level by level. */
  const numbersOf = (doc: OpenDocument, id: number): string => {
    const key = `${doc === ask.base ? "b" : "t"} ${String(id)}`;
    const said = seen.get(key) ?? [...(definition(doc, id) ?? "").matchAll(/<w:(numFmt|lvlText)\b[^>]*\sw:val="([^"]*)"/gu)].map((m) => `${m[1] ?? ""} ${m[2] ?? ""}`).join("|");
    seen.set(key, said);
    return said;
  };
  const definition = (doc: OpenDocument, id: number): string | null => {
    const n = namedPart(doc, related(relationshipsOf(doc, mainDocumentPart(doc)), "numbering"));
    if (n === null) return null;
    const kids = children(n, n.t.root);
    const num = kids.find((c) => n.name[c] === "w:num" && attr(n, c, "w", "numId") === String(id));
    const abstract = num === undefined ? undefined : attr(n, child(n, num, "w:abstractNumId"), "w", "val");
    const def = kids.find((c) => n.name[c] === "w:abstractNum" && attr(n, c, "w", "abstractNumId") === abstract);
    return num === undefined || def === undefined ? null : `${elementText(n, num)}${elementText(n, def)}`;
  };
  return (id) => {
    const mine = definition(ask.theirs, id);
    if (mine !== null && mine === definition(ask.now, id)) return id;
    votes ??= counted();
    const best = [...(votes.get(id) ?? [])].sort((a, b) => b[1] - a[1])[0]?.[0];
    return best ?? null;
  };
}

/** Where a part's blocks are: the body, a page head's root, or each note by its number in `base`. */
function containers(n: Named, scope: StoryScope | null): Map<string, number> {
  if (scope === "body") return new Map([["", child(n, n.t.root, "w:body")]]);
  if (scope !== "fn" && scope !== "en") return new Map([["", n.t.root]]);
  return new Map(children(n, n.t.root).flatMap((c) => (n.name[c] === NOTE[scope] ? [[`${scope}:${attr(n, c, "w", "id") ?? ""}`, c] as const] : [])));
}

export function* putOnto(asked: OntoAsk): Steps<Onto> {
  const docs = { base: readDocument(asked.base), theirs: readDocument(asked.theirs), now: readDocument(asked.now) };
  const isLine = (s: Story, el: number): boolean => {
    const lines = asked.parts.find((p) => p.scope.base === s.scope)?.lines.base;
    for (let at = el; at >= 0; at = s.named.t.parent[at] ?? -1) if (lines?.has(at) === true) return true;
    return false;
  };
  const ask: OntoAsk = { ...asked, remarks: withStruck(withMoved(asked.remarks, docs, asked.parts), docs, isLine) };
  const [noteT, noteN] = [notesOf(ask, docs, "theirs"), notesOf(ask, docs, "now")];
  const nowNote = new Map([...noteN].map(([x, b]) => [b, x] as const));
  const added = new Set([...ask.remarks.added, ...ask.remarks.moved.map((c) => c.theirs)]);
  const shifted = ask.remarks.same.filter((c) => c.shifted);
  const named = (some: readonly { readonly base: string; readonly theirs: string; readonly now: string }[]) => (side: "base" | "theirs" | "now"): ((id: string) => string | null) => {
    const names = new Map(some.map((c) => [c[side], c.base] as const));
    return (id) => names.get(id) ?? null;
  };
  const [comment, anywhere] = [named(ask.remarks.same), named([...ask.remarks.same, ...ask.remarks.moved])];
  const placed = new Map<string, string>();
  /** A number that no comment of `theirs` comes over with. */
  const freeId = (): string => {
    let id = String(carry.next());
    while (docs.theirs.comments.has(id)) id = String(carry.next());
    return id;
  };
  const newer = { theirs: new Set(ask.remarks.newer.theirs), now: new Set(ask.remarks.newer.now) };
  const inNow = new Map(ask.remarks.same.map((c) => [c.theirs, c.now] as const));
  const held = new Set(ask.remarks.same.flatMap((c) => (c.held === true ? [c.theirs] : [])));
  /** By their new ids, the comments of `now` that a line put elsewhere as a tracked change has a copy of. */
  const twice = new Map<string, string>();
  const again = (n: Named, xml: string): string => {
    const ids = (text: string): string[] => [...text.matchAll(/<w:comment(?:RangeStart|RangeEnd|Reference)\b[^>]*\sw:id="([^"]*)"/gu)].map((m) => m[1] ?? "");
    const [own, all] = [ids(xml), ids(n.t.source)];
    const count = (some: readonly string[], id: string): number => some.filter((x) => x === id).length;
    const fresh = new Map([...new Set(own)].map((id) => [id, count(own, id) === count(all, id) ? freeId() : null] as const));
    for (const [id, to] of fresh) if (to !== null) twice.set(to, id);
    // One that goes on past the line stays on its old place.
    return xml.replace(/<w:comment(?:RangeStart|RangeEnd|Reference)\b[^>]*\sw:id="([^"]*)"[^>]*\/>/gu, (mark, id: string) => (fresh.get(id) == null ? "" : mark.replace(/(\sw:id=)"[^"]*"/u, `$1"${fresh.get(id) ?? ""}"`)));
  };
  /** The comments of `theirs` that `now` has too, with the number there; and those that lines taken as they are brought along. */
  const both = new Map([...ask.remarks.same, ...ask.remarks.moved].map((c) => [c.theirs, c.now] as const));
  const kept = new Set<string>();
  /** Whether a block of `theirs` is on its way into `now` whole. */
  let isWhole = false;
  const whole = (made: () => string): string => {
    const was = isWhole;
    isWhole = true;
    const xml = made();
    isWhole = was;
    return xml;
  };
  /** A line of `theirs` that `now` took out comes back with every comment on it. */
  const comesBack = (n: Named, el: number): void => {
    for (let i = el; i < (n.t.pair[el] ?? el); i++) {
      const id = (n.name[i] ?? "").startsWith("w:comment") ? attr(n, i, "w", "id") : undefined;
      if (id !== undefined && !inNow.has(id)) added.add(id);
    }
  };
  const carry: Carrying = new Carrying(ask.now, ask.theirs, {
    list: listsOf(ask, docs),
    note: (kind, id) => nowNote.get(noteT.get(`${kind === "footnote" ? "fn" : "en"}:${id}`) ?? "")?.slice(3) ?? null,
    head: (part) => {
      const base = heads.theirs.get(part);
      return base === undefined ? null : (([...heads.now].find(([, as]) => as === base)?.[0] as PartName | undefined) ?? null);
    },
    comment: (id) => {
      if (kept.has(id)) return both.get(id) ?? null;
      // One that `now` has reaches to a line that comes: of two ends of it the outer one stands (remarks.ts).
      if (!added.has(id)) return (isWhole && !held.has(id) ? inNow.get(id) : undefined) ?? null;
      const now = placed.get(id) ?? (docs.now.comments.has(id) ? freeId() : id);
      placed.set(id, now);
      return now;
    },
  });
  const partIn = (side: "base" | "theirs") => (scope: StoryScope): string[] => {
    const part = storyOf(docs[side], scope)?.part;
    return part === undefined ? [] : [side === "base" ? part : `theirs ${part}`];
  };
  const alone = ask.heads === null ? null : new Set([...[...ask.heads.base].flatMap(partIn("base")), ...[...ask.heads.theirs].flatMap(partIn("theirs"))]);
  const heads = { theirs: new Map<string, string>(), now: new Map<string, string>(), only: alone };
  for (const p of ask.parts)
    for (const side of ["theirs", "now"] as const) {
      const [from, to] = [storyOf(docs[side], p.scope[side])?.part, storyOf(docs.base, p.scope.base)?.part];
      if (from !== undefined && to !== undefined) heads[side].set(from, to);
    }
  // A head without a line, as one that holds a picture alone or that no page shows, is the one of the same bytes or name.
  const headsIn = (w: WDoc): Story[] => w.stories.filter((s) => /^(?:hdr|ftr)/u.test(s.scope));
  for (const side of ["theirs", "now"] as const) {
    const left = headsIn(docs.base).filter((s) => ![...heads[side].values()].includes(s.part));
    for (const s of headsIn(docs[side])) {
      if (heads[side].has(s.part)) continue;
      const like = left.find((o) => o.named.t.source === s.named.t.source) ?? left.find((o) => o.part === s.part);
      if (like === undefined) continue;
      left.splice(left.indexOf(like), 1);
      heads[side].set(s.part, like.part);
    }
  }
  const splices = new Map<PartName, XmlSplice[]>();
  /** The paragraphs of `base` whose words were made one with others', by part: a comment that went from them was taken off them. */
  const together: { readonly n: Named; readonly paras: ReadonlySet<number> }[] = [];
  const clashes: PlacedMet[] = [];
  let renumbers = false;
  const untracked = new Set<string>();
  for (const part of ask.parts) {
    const [b, t, n] = [storyOf(docs.base, part.scope.base), storyOf(docs.theirs, part.scope.theirs), storyOf(docs.now, part.scope.now)];
    if (b !== undefined && (t === undefined) !== (n === undefined) && (part.scope.base === "fn" || part.scope.base === "en")) clashes.push(...lostNotes(b, t, n, part));
    if (b === undefined || t === undefined || n === undefined) continue;
    const blocks = new Blocks(
      new Side(ask.base, docs.base, b, (kind, id) => `${kind}:${id}`, comment("base"), anywhere("base")),
      new Side(ask.theirs, docs.theirs, t, (kind, id) => noteT.get(`${kind}:${id}`) ?? `${kind} ${noteWords(docs.theirs, kind, id)}`, comment("theirs"), anywhere("theirs")),
      new Side(ask.now, docs.now, n, (kind, id) => noteN.get(`${kind}:${id}`) ?? `${kind} ${noteWords(docs.now, kind, id)}`, comment("now"), anywhere("now")),
      part,
      carry,
      { prefer: ask.prefer, stamp: ask.stamp, habit: ask.habit, anew: ask.anew, only: part.only, heads, shifted: new Set(shifted.map((c) => c.base)), revised: [b, t].some((s) => /<w:(?:ins|del|moveFrom|moveTo)\b/u.test(s.named.t.source)), remarked: roundMarks(t.named, new Set([...added, ...shifted.map((c) => c.theirs)])), newer: { theirs: roundMarks(t.named, newer.theirs), now: roundMarks(n.named, newer.now) }, back: (el) => comesBack(t.named, el), whole, again: (xml) => again(n.named, xml), both, keeps: (id) => void kept.add(id) },
    );
    const [cb, ct, cn] = [containers(b.named, part.scope.base), containers(t.named, part.scope.theirs), containers(n.named, part.scope.now)];
    for (const [name, x] of cb) {
      const y = name === "" ? ct.get("") : [...ct].find(([id]) => noteT.get(id) === name)?.[1];
      const z = name === "" ? cn.get("") : [...cn].find(([id]) => noteN.get(id) === name)?.[1];
      if (y !== undefined && z !== undefined && x >= 0 && y >= 0 && z >= 0) yield* blocks.container(x, y, z, false);
      // A note goes with its mark, and what the other side wrote in it is told.
      else if (name !== "" && (y === undefined) !== (z === undefined)) blocks.lostNote(x, y, z);
    }
    if (part.scope.base === "body") {
      blocks.keepSections();
      const [x, y, z] = [b, t, n].map((s) => sectionProps(s.named).at(-1));
      if (x !== undefined && y !== undefined && z !== undefined) {
        const now = blocks.section(x, y, z, ask.pages);
        if (now !== null) untracked.add("the pages of a section");
        if (now !== null) blocks.splices.push({ ...elementRange(n.named.t, z), text: now });
      }
    }
    if (blocks.renumbers) renumbers = true;
    together.push({ n: b.named, paras: blocks.together });
    for (const what of blocks.untracked) untracked.add(what);
    splices.set(n.part, blocks.splices);
    clashes.push(...blocks.clashes.map((m) => ({ ...m, part })));
  }
  const styled = styleSplices(ask, carry);
  if (styled !== null && styled.splices.length > 0) untracked.add("a style");
  if (styled !== null) splices.set(styled.part, styled.splices);
  const isOff = (c: Remarks["gone"][number]): boolean => together.some(({ n, paras }) => [...roundMarks(n, new Set([c.base]))].some((el) => paras.has(el)));
  const remarks: Remarks = { ...ask.remarks, gone: asked.remarks.gone.filter((c) => ask.remarks.gone.includes(c) || isOff(c)) };
  const { gone, changed, settled } = remarks;
  if (placed.size + gone.length + changed.length + settled.length > 0) untracked.add("a comment");
  const remarked = placed.size + twice.size + gone.length + changed.length + settled.length > 0;
  const isTied = docs.now.stories.some((s) => s.named.t.source.includes("<w:dataBinding"));
  const tied = (doc: OpenDocument): OpenDocument => (isTied ? withData(ask, doc, ask.heads === null) : doc);
  if (!remarked && [...splices.values()].every((s) => s.length === 0)) {
    // A program can give a field its value in the data alone.
    const doc = tied(ask.now);
    return { ok: true, doc: doc === ask.now ? null : doc, clashes, untracked: [] };
  }
  const joined = carry.finish(splices);
  const marked = typeof joined === "string" || !remarked ? joined : withRemarks(joined, ask.theirs, remarks, placed, twice, ask.stamp);
  if (typeof marked === "string") return { ok: false, why: marked };
  // A comment that has living words left keeps its mark out of what is struck, so that it is there however that is decided.
  let made: OpenDocument | string = ask.stamp === null ? marked : referencesKept(marked, { mode: "tracked", stamp: ask.stamp, floor: idFloor(marked) }).doc;
  for (const step of [withoutLostNotes, wholeRemarks, withAnswers, withWholeMarks(new Set(ask.remarks.changed.map((c) => c.now))), wholeBookmarks]) if (typeof made !== "string") made = step(ask.now, made);
  if (typeof made === "string") return { ok: false, why: made };
  return { ok: true, doc: tied(renumbers ? recounted(ask, made) : made), clashes, untracked: ask.stamp === null ? [] : [...untracked] };
}

/** The notes that one side wrote in where the other has none at all any more: they go with their marks, and are told. */
function lostNotes(b: Story, t: Story | undefined, n: Story | undefined, part: PartKin): PlacedMet[] {
  const [side, s] = t === undefined ? (["now", n] as const) : (["theirs", t] as const);
  if (s === undefined || (part.only !== null && side === "theirs")) return [];
  const reads = (of: Story, el: number): string => decodeText(elementText(of.named, el).replace(/<[^>]*>/gu, ""));
  return [...part.lines.base].flatMap((x): PlacedMet[] => {
    const y = part[side].get(x);
    if (y === undefined || reads(b, x) === reads(s, y)) return [];
    return [{ base: x, theirs: side === "theirs" ? y : null, now: side === "now" ? y : null, stands: side === "theirs" ? "now" : "theirs", part }];
  });
}

/** A note that `base` has not, by its words: both sides can have put in the same. */
function noteWords(w: WDoc, kind: "fn" | "en", id: string): string {
  const n = storyOf(w, kind)?.named;
  const el = n === undefined ? undefined : containers(n, kind).get(`${kind}:${id}`);
  return n === undefined || el === undefined ? id : decodeText(elementText(n, el).replace(/<[^>]*>/gu, "")).trim();
}

/** `doc` without the notes whose mark in the text went: Word shows none, and other programs show it with no number. */
function withoutLostNotes(now: OpenDocument, doc: OpenDocument): OpenDocument | string {
  const marked = (d: OpenDocument): Set<string> =>
    new Set(readDocument(d).stories.flatMap((s) => [...s.named.t.source.matchAll(/<w:(foot|end)noteReference\b[^>]*\sw:id="([^"]*)"/gu)].map((m) => `${m[1] === "foot" ? "fn" : "en"}:${m[2] ?? ""}`)));
  if (!readDocument(now).stories.some((s) => s.scope === "fn" || s.scope === "en")) return doc;
  const left = marked(doc);
  const lost = [...marked(now)].filter((id) => !left.has(id));
  if (lost.length === 0) return doc;
  const edits = readDocument(doc).stories.flatMap((s) => {
    const { t } = s.named;
    const gone = [...containers(s.named, s.scope)].filter(([id]) => lost.includes(id)).map(([, el]) => ({ ...elementRange(t, el), text: "" }));
    return gone.length === 0 ? [] : [{ part: s.part, text: spliceXml(t.source, gone) }];
  });
  const r = replaceParts(doc, edits);
  return r.ok ? r.doc : r.refusal.detail;
}

/** The file with each reference and caption that shows a number which is another one now brought up to it, tracked where the join is. */
export function recounted(ask: Pick<OntoAsk, "now" | "theirs" | "stamp">, doc: OpenDocument): OpenDocument {
  if (![ask.now, ask.theirs].some((d) => readDocument(d).stories.some((s) => COUNTS.test(s.named.t.source)))) return doc;
  const state = (d: OpenDocument) => ({ doc: d, anchors: wordAnchors(d) });
  const [was, now, floor, first] = [state(ask.now), state(doc), idFloor(doc), 1 as OpId];
  const done =
    ask.stamp === null
      ? withRefsDecided(was, now, [], { stamp: WRITTEN, floor }, first)
      : withRefs(was, now, { effect: NO_EFFECT, perOp: new Map() }, first, { mode: "tracked", stamp: ask.stamp, floor });
  return done?.state.doc ?? doc;
}

function styleSplices(ask: OntoAsk, carry: Carrying): { readonly part: PartName; readonly splices: XmlSplice[] } | null {
  if (ask.styles.size === 0) return null;
  const sheet = (doc: OpenDocument): { part: PartName | null; n: Named | null; by: Map<string, number> } => {
    const part = related(relationshipsOf(doc, mainDocumentPart(doc)), "styles");
    const n = namedPart(doc, part);
    const names = readDocument(doc).sheet.byId;
    const by = new Map<string, number>();
    if (n !== null)
      for (const c of children(n, n.t.root)) {
        const id = n.name[c] === "w:style" ? attr(n, c, "w", "styleId") : undefined;
        if (id !== undefined) by.set((names.get(id)?.name ?? id).toLowerCase(), c);
      }
    return { part, n, by };
  };
  const [b, t, n] = [sheet(ask.base), sheet(ask.theirs), sheet(ask.now)];
  if (b.n === null || t.n === null || n.n === null || n.part === null) return null;
  const [from, into] = [t.part, n.part];
  const mapped = (p: Prop): string => (from === null ? p.xml : carry.loose(p.xml, from, into));
  const splices: XmlSplice[] = [];
  const defaults = ask.styles.get(DEFAULTS);
  if (defaults !== undefined)
    for (const kind of ["pPr", "rPr"] as const) {
      const [x, y, z] = [b.n, t.n, n.n].map((s) => {
        const pr = child(s, child(s, child(s, s.t.root, "w:docDefaults"), `w:${kind}Default`), `w:${kind}`);
        return pr < 0 ? "" : elementText(s, pr);
      }) as [string, string, string];
      const p = patched(kind, { base: x, theirs: y, now: z }, elementsOf(kind, defaults), ask.prefer, mapped);
      const at = child(n.n, child(n.n, child(n.n, n.n.t.root, "w:docDefaults"), `w:${kind}Default`), `w:${kind}`);
      if (p.changed && at >= 0) splices.push({ ...elementRange(n.n.t, at), text: p.xml === "" ? `<w:${kind}/>` : p.xml });
    }
  for (const [name, turns] of ask.styles) {
    const [x, y, z] = [b, t, n].map((s) => s.by.get(name.toLowerCase()));
    if (x === undefined || y === undefined || z === undefined) continue;
    for (const kind of ["pPr", "rPr"] as const satisfies readonly Kind[]) {
      const of = (s: Named, el: number): string => {
        const pr = child(s, el, `w:${kind}`);
        return pr < 0 ? "" : elementText(s, pr);
      };
      const now = of(n.n, z);
      const p = patched(kind, { base: of(b.n, x), theirs: of(t.n, y), now }, elementsOf(kind, turns), ask.prefer, mapped);
      if (!p.changed) continue;
      const pr = child(n.n, z, `w:${kind}`);
      const next = kind === "pPr" ? children(n.n, z).find((c) => /^w:(?:rPr|tblPr|trPr|tcPr|tblStylePr)$/u.test(n.n?.name[c] ?? "")) : children(n.n, z).find((c) => /^w:(?:tblPr|trPr|tcPr|tblStylePr)$/u.test(n.n?.name[c] ?? ""));
      const at = next === undefined ? (n.n.t.start[n.n.t.pair[z] ?? z] ?? 0) : elementRange(n.n.t, next).from;
      splices.push(pr >= 0 ? { ...elementRange(n.n.t, pr), text: p.xml } : { from: at, to: at, text: p.xml });
    }
  }
  return { part: n.part, splices };
}
