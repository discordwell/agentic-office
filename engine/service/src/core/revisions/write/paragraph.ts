// A paragraph's text edits as splices: each region deletes the characters it covers, fragment by fragment, and puts
// its new text in one new run right after the last of them, or, for an insertion alone, beside the nearest text. New
// text never lands inside an atom, and takes the formatting of the text it replaces or of its neighbour; a piece the
// agent marked takes that formatting set to exactly its marks. New text inside another author's insertion goes
// between its two halves, and an atom a region covers is deleted whole, as in Word.
import type { TurnStamp } from "@agentic-office/types";
import type { AtomSeg, CharSeg, Layout, Segment, TextSeg } from "../../ops/layout.ts";
import { PARAGRAPH_BREAK, type Region } from "../../ops/diff.ts";
import type { FieldCopy } from "../../ops/field-copy.ts";
import { readRevision } from "../read/shape.ts";
import { newRuns, shown } from "./new-runs.ts";
import type { Revision, WPara } from "../../wml/index.ts";
import { attr, child, children, type Named } from "../../wml/index.ts";
import { elementRange, tagName, TOKEN, tokenText, type XmlSplice } from "../../xml/index.ts";
import { breakMarkup, firstHalf, halvesOf, parentAt } from "./breaks.ts";
import type { RevisionIds } from "./ids.ts";
import { besideLink, dropEmptiedFields, plainTexts } from "./link-words.ts";
import {
  atomRuns,
  deletedEquation,
  deletedSimpleField,
  deletedSource,
  EQUATIONS,
  rewriteRun,
  type RunWork,
} from "./runs.ts";
import { lineTakenBack, takenBack } from "./taken-back.ts";
import { closeRevision, openRevision, reopenTags, wAt, type W } from "./xml.ts";

export interface ParagraphEdit {
  readonly n: Named;
  readonly para: WPara;
  readonly layout: Layout;
  /** Sorted, apart from each other, in the paragraph's match offsets. */
  readonly regions: readonly Region[];
  /** True for a revision this turn wrote. */
  readonly own: (r: Revision) => boolean;
  /** The markup of a copy of each field the new text names by its token (ops/field-copy.ts). */
  readonly copies?: ReadonlyMap<string, FieldCopy>;
  /** The edit is made directly: what it writes as tracked changes is accepted once written. */
  readonly direct?: boolean;
}

type Shown = TextSeg | CharSeg;
type Placement =
  | {
      readonly k: "run";
      readonly run: number;
      readonly at: number;
      readonly side: "after" | "before";
      readonly join: boolean;
    }
  | { readonly k: "offset"; readonly offset: number };

const insertLike = (r: Revision): boolean => r.kind === "ins" || r.kind === "moveTo";

function foreign(revs: readonly Revision[], own: (r: Revision) => boolean): Revision | null {
  return revs.find((r) => !own(r)) ?? null;
}

/** True when the text sits in this turn's own insertion, which new text joins instead of nesting a w:ins in it. */
function joins(revs: readonly Revision[], own: (r: Revision) => boolean): boolean {
  return revs.some((r) => insertLike(r) && own(r));
}

function inRun(e: ParagraphEdit, s: Shown, p: number, side: "after" | "before"): Placement {
  return { k: "run", run: s.leaf.run, at: p, side, join: joins(s.leaf.revs, e.own) };
}

/** Where a pure insertion at match offset p goes: in a run of text there, when one is not another author's. */
function placeAt(e: ParagraphEdit, p: number): Placement {
  const segs = e.layout.segments;
  const inside = segs.find((s): s is Shown => shown(s) && s.from < p && p < s.to);
  if (inside !== undefined) return inRun(e, inside, p, "after");
  const left = segs.filter((s): s is Shown => shown(s) && s.to === p).at(-1);
  const right = segs.find((s): s is Shown => shown(s) && s.from === p);
  const edge = besideLink(e, p, left, right);
  if (edge !== null && "offset" in edge) return { k: "offset", offset: edge.offset };
  const at = (side: "left" | "right"): boolean => edge === null || edge.in === side;
  if (left !== undefined && at("left") && foreign(left.leaf.revs, e.own) === null)
    return inRun(e, left, p, "after");
  if (right !== undefined && at("right") && foreign(right.leaf.revs, e.own) === null)
    return inRun(e, right, p, "before");
  // Text of one insertion of theirs on both sides: the new text goes inside it, and outsideForeign splits it there.
  const theirs = (s: Shown | undefined): Revision | null =>
    s === undefined ? null : foreign(s.leaf.revs, e.own);
  const holds = (r: Revision | null, side: (s: Segment) => boolean): boolean =>
    r !== null &&
    segs.some((s) => s.k !== "gone" && side(s) && revsOf(s).some((x) => x.at === r.at));
  if (left !== undefined && holds(theirs(left), (s) => s.from >= p))
    return inRun(e, left, p, "after");
  if (right !== undefined && holds(theirs(right), (s) => s.to <= p))
    return inRun(e, right, p, "before");
  return besideMarkup(e, p, left, right);
}

const revsOf = (s: Segment): readonly Revision[] =>
  s.k === "text" || s.k === "char" ? s.leaf.revs : s.revs;

/**
 * New text in a run of another author's insertion goes between the insertion's two halves, the second under a new
 * w:id, or beside it when none of it is on one side: Word never nests one insertion in another (MS-OI29500
 * 17.13.5.18). `split`: the elements from the run's parent up to their insertion, which close before the new text.
 */
function outsideForeign(
  e: ParagraphEdit,
  place: Placement,
): { readonly place: Placement; readonly split: readonly number[] | null } {
  if (place.k !== "run") return { place, split: null };
  const seg = e.layout.segments.find((s): s is Shown => shown(s) && s.leaf.run === place.run);
  const theirs = seg === undefined ? null : foreign(seg.leaf.revs, e.own);
  if (theirs === null || !insertLike(theirs)) return { place, split: null };
  const t = e.n.t;
  const of = e.layout.segments.filter((s) => revsOf(s).some((r) => r.at === theirs.at));
  if (!of.some((s) => s.to > place.at))
    return { place: { k: "offset", offset: elementRange(t, theirs.at).to }, split: null };
  if (!of.some((s) => s.from < place.at))
    return { place: { k: "offset", offset: t.start[theirs.at] ?? 0 }, split: null };
  const chain: number[] = [];
  for (let a = t.parent[place.run] ?? -1; a !== -1; a = t.parent[a] ?? -1) {
    chain.push(a);
    if (a === theirs.at) break;
  }
  return { place, split: chain };
}

/** True when element `el` sits in the turn's own insertion, whose words a deletion drops, as Word does. */
function ownInserted(e: ParagraphEdit, el: number): boolean {
  const n = e.n;
  for (let a = n.t.parent[el] ?? -1; a !== -1 && a !== e.para.at; a = n.t.parent[a] ?? -1)
    if (n.name[a] === "w:ins" && e.own(readRevision(n, a, "ins"))) return true;
  return false;
}

/** An atom the region covers, deleted as Word writes it: its runs' elements in a w:del, a control or equation whole. */
function deleteAtom(
  e: ParagraphEdit,
  w: W,
  s: AtomSeg,
  plan: Plan,
  ids: RevisionIds,
  stamp: TurnStamp,
): void {
  const n = e.n;
  const name = n.name[s.first] ?? "";
  if (name !== "w:sdt" && name !== "w:fldSimple" && !EQUATIONS.has(name)) {
    for (const r of atomRuns(n, e.layout, e.para, s))
      for (const c of r.children) workFor(e, plan, r.run).atoms?.add(c);
    return;
  }
  const range = elementRange(n.t, s.first);
  const end = (n.t.pair[s.first] ?? s.first) + 1;
  const xml = ownInserted(e, s.first)
    ? ""
    : name === "w:fldSimple"
      ? deletedSimpleField(n, w, s.first, ids, stamp)
      : EQUATIONS.has(name)
        ? deletedEquation(n, w, s.first, e.own, ids, stamp)
        : `${openRevision(w, "del", ids, stamp)}${deletedSource(n, s.first, end)}${closeRevision(w, "del")}`;
  plan.offsets.push({ from: range.from, to: range.to, text: xml });
}

/** Where new text that replaces deleted atoms alone goes: after the last of them, in its last run. */
function afterAtom(e: ParagraphEdit, s: AtomSeg): Placement {
  const next = e.layout.segments.find((x) => shown(x) && x.leaf.run === s.last && x.from === s.to);
  if (e.n.name[s.last] !== "w:r") return { k: "offset", offset: elementRange(e.n.t, s.last).to };
  const join = ownInserted(e, s.last);
  return next === undefined
    ? { k: "run", run: s.last, at: s.to, side: "after", join }
    : { k: "run", run: s.last, at: s.to, side: "before", join };
}

/** An insertion beside another author's revision, an atom, or nothing: next to that markup, never inside it. */
function besideMarkup(
  e: ParagraphEdit,
  p: number,
  left: Shown | undefined,
  right: Shown | undefined,
): Placement {
  const segs = e.layout.segments;
  const t = e.n.t;
  const leftRev = left === undefined ? null : foreign(left.leaf.revs, e.own);
  if (leftRev !== null)
    return { k: "offset", offset: elementRange(t, outermost(left?.leaf.revs, leftRev)).to };
  const rightRev = right === undefined ? null : foreign(right.leaf.revs, e.own);
  if (rightRev !== null)
    return { k: "offset", offset: t.start[outermost(right?.leaf.revs, rightRev)] ?? 0 };
  const atomLeft = segs.filter((s) => s.k === "atom" && s.to === p).at(-1);
  if (atomLeft?.k === "atom")
    return { k: "offset", offset: elementRange(t, atomLeft.revs[0]?.at ?? atomLeft.last).to };
  const atomRight = segs.find((s) => s.k === "atom" && s.from === p);
  if (atomRight?.k === "atom")
    return { k: "offset", offset: t.start[atomRight.revs[0]?.at ?? atomRight.first] ?? 0 };
  return { k: "offset", offset: contentStart(e) };
}

function outermost(revs: readonly Revision[] | undefined, fallback: Revision): number {
  return (revs?.[0] ?? fallback).at;
}

/** Where a paragraph's content begins: after its properties, or after its start tag. */
function contentStart(e: ParagraphEdit): number {
  const t = e.n.t;
  const pPr = child(e.n, e.para.at, "w:pPr");
  return pPr >= 0 ? elementRange(t, pPr).to : (t.start[e.para.at + 1] ?? 0);
}

export function insertionXml(
  w: W,
  runs: string,
  join: boolean,
  ids: RevisionIds,
  stamp: TurnStamp,
): string {
  return join ? runs : `${openRevision(w, "ins", ids, stamp)}${runs}${closeRevision(w, "ins")}`;
}

interface Plan {
  readonly works: Map<number, RunWork>;
  readonly offsets: XmlSplice[];
  /** Paragraph breaks the regions' new text holds, and how many are written so far. */
  readonly breaks: { readonly total: number; written: number };
}

/** New text that holds paragraph breaks: each half's runs, with the markup that ends a paragraph and starts the next. */
function brokenXml(
  e: ParagraphEdit,
  w: W,
  r: Region,
  place: Placement,
  plan: Plan,
  source: number | undefined,
  ids: RevisionIds,
  stamp: TurnStamp,
): string {
  const join = place.k === "run" && place.join;
  const inner =
    place.k === "run"
      ? (e.n.t.parent[place.run] ?? e.para.at)
      : parentAt(e.n, e.para.at, place.offset);
  return halvesOf(r)
    .map((half, k) => {
      const runs =
        half.text === "" ? "" : insertionXml(w, newRuns(e, w, half, source, ids, stamp), join, ids, stamp);
      if (k === 0) return runs;
      plan.breaks.written += 1;
      const last = plan.breaks.written === plan.breaks.total;
      return `${breakMarkup(e.n, e.para.at, inner, last, w, ids, stamp)}${runs}`;
    })
    .join("");
}

function workFor(e: ParagraphEdit, plan: Plan, run: number): RunWork {
  let work = plan.works.get(run);
  if (work === undefined) {
    work = { run, dels: [], inserts: [], atoms: new Set(), drop: ownInserted(e, run) };
    plan.works.set(run, work);
  }
  return work;
}

const WORD = /[\p{L}\p{N}]/u;
const RANGE_ENDS: Readonly<Record<string, string>> = {
  "w:commentRangeEnd": "w:commentRangeStart",
  "w:bookmarkEnd": "w:bookmarkStart",
};

/**
 * Beside which of the words `gone` the new text goes where a comment or bookmark ends among them and keeps no word of
 * its own: what somebody marked then stands on what takes its place, and its marks stay where they are, on the same
 * words once the change is rejected. Behind the last one in the range; but before the first of them, so that they stay
 * one stretch, where the range starts with it and most of them stand outside. Null where no such range ends there.
 */
function besideInRange(e: ParagraphEdit, gone: readonly Shown[], r: Region): Placement | null {
  const n = e.n;
  const [first, last] = [gone[0], gone.at(-1)?.leaf.run ?? 0];
  for (let end = first?.leaf.run ?? last; end < last; end++) {
    const opening = RANGE_ENDS[n.name[end] ?? ""];
    if (opening === undefined) continue;
    const id = attr(n, end, "w", "id");
    let start = end;
    while (start > e.para.at && (n.name[start] !== opening || attr(n, start, "w", "id") !== id)) start--;
    if (start === e.para.at) continue;
    const inside = (s: Shown): boolean => s.leaf.run > start && s.leaf.run < end;
    const at = gone.findLast(inside);
    if (first === undefined || at === undefined) continue;
    if (e.layout.segments.some((s) => s.k === "text" && inside(s) && WORD.test(keptOf(e, s)))) continue;
    const from = Math.max(r.from, first.from);
    return inside(first) && 2 * (at.to - from) < r.to - from ? inRun(e, first, from, "before") : inRun(e, at, at.to, "after");
  }
  return null;
}

/** What the regions leave of a text. */
const keptOf = (e: ParagraphEdit, s: TextSeg): string =>
  Array.from({ length: s.text.length }, (_, i) => (e.regions.some((r) => r.from <= s.from + i && s.from + i < r.to) ? "" : s.text.charAt(i))).join("");

function planRegion(
  e: ParagraphEdit,
  w: W,
  r: Region,
  plan: Plan,
  ids: RevisionIds,
  stamp: TurnStamp,
): void {
  const back = takenBack(e.n, e.layout, e.own, r);
  if (back !== null) {
    plan.offsets.push(...back);
    if (r.from < r.to) planRegion(e, w, { from: r.from, to: r.to, text: "" }, plan, ids, stamp);
    return;
  }
  const gone = e.layout.segments.filter(
    (s): s is Shown => shown(s) && s.from < r.to && s.to > r.from,
  );
  for (const s of gone)
    workFor(e, plan, s.leaf.run).dels.push({
      from: Math.max(r.from, s.from),
      to: Math.min(r.to, s.to),
    });
  const atoms = e.layout.segments.filter(
    (s): s is AtomSeg => s.k === "atom" && r.from <= s.from && s.to <= r.to && s.from < s.to,
  );
  for (const s of atoms) deleteAtom(e, w, s, plan, ids, stamp);
  if (r.text === "") return;
  const last = gone.at(-1);
  const lastAtom = atoms.at(-1);
  const chosen: Placement =
    besideInRange(e, gone, r) ??
    (last !== undefined && (lastAtom === undefined || last.to >= lastAtom.to)
      ? inRun(e, last, Math.min(r.to, last.to), "after")
      : lastAtom !== undefined
        ? afterAtom(e, lastAtom)
        : placeAt(e, r.from));
  const { place, split } = outsideForeign(e, chosen);
  const source = gone[0]?.leaf.run ?? (place.k === "run" ? place.run : nearestTextRun(e, r.from));
  if (split !== null && r.text.includes(PARAGRAPH_BREAK))
    throw new RangeError("a paragraph break inside another author's insertion");
  const ins = r.text.includes(PARAGRAPH_BREAK)
    ? brokenXml(e, w, r, place, plan, source, ids, stamp)
    : insertionXml(w, newRuns(e, w, r, source, ids, stamp), place.k === "run" && place.join, ids, stamp);
  const t = e.n.t;
  const xml =
    split === null
      ? ins
      : `${split.map((a) => `</${tagName(t, a)}>`).join("")}${ins}${reopenTags(t, split, () => ids.unrecorded())}`;
  if (place.k === "run")
    workFor(e, plan, place.run).inserts.push({ at: place.at, side: place.side, xml });
  else plan.offsets.push({ from: place.offset, to: place.offset, text: xml });
}

/**
 * The turn's own insertions whose every run the edit takes: each goes whole, so no empty w:ins is left. A run
 * that keeps anything, new text joined to it included, keeps its insertion.
 */
function emptiedOwn(e: ParagraphEdit, rewritten: ReadonlyMap<number, string>): number[] {
  const n = e.n;
  const out = new Set<number>();
  for (const [run, text] of rewritten) {
    const up = n.t.parent[run] ?? -1;
    if (text !== "" || n.name[up] !== "w:ins" || !e.own(readRevision(n, up, "ins"))) continue;
    if (children(n, up).every((c) => rewritten.get(c) === "")) out.add(up);
  }
  return [...out];
}

/** The run of the text nearest to p in no link, for the formatting of new text placed among atoms or beside a link. */
function nearestTextRun(e: ParagraphEdit, p: number): number | undefined {
  const texts = plainTexts(e);
  const before = texts.filter((s) => s.to <= p).at(-1);
  return (before ?? texts.find((s) => s.from >= p))?.leaf.run;
}

/** The splices that write the regions into the paragraph, in tracked form. */
export function paragraphSplices(
  e: ParagraphEdit,
  ids: RevisionIds,
  stamp: TurnStamp,
): XmlSplice[] {
  const back = lineTakenBack(e.n, e.layout, e.own, e.regions);
  if (back !== null) return back;
  const t = e.n.t;
  const w = wAt(t, e.para.at);
  const total = e.regions.reduce((k, r) => k + r.text.split(PARAGRAPH_BREAK).length - 1, 0);
  const plan: Plan = { works: new Map(), offsets: [], breaks: { total, written: 0 } };
  if (total > 0) plan.offsets.push(firstHalf(e.n, e.para.at, w, ids, stamp));
  for (const r of e.regions) planRegion(e, w, r, plan, ids, stamp);
  const work = (run: number): RunWork => workFor(e, plan, run);
  dropEmptiedFields(e, e.regions, plan.works, plan.offsets, work, ids, stamp);
  const segs = new Map<number, Shown>();
  for (const s of e.layout.segments) if (shown(s)) segs.set(s.leaf.el, s);
  const rewritten = new Map<number, string>();
  for (const work of [...plan.works.values()].sort((a, b) => a.run - b.run))
    rewritten.set(work.run, rewriteRun(e.n, w, work, segs, ids, stamp));
  const emptied = emptiedOwn(e, rewritten).map((el) => elementRange(t, el));
  const within = (s: XmlSplice): boolean =>
    emptied.some((g) =>
      s.from < s.to ? g.from <= s.from && s.to <= g.to : g.from < s.from && s.from < g.to,
    );
  const out: XmlSplice[] = [
    ...emptied.map((g) => ({ ...g, text: "" })),
    ...plan.offsets.filter((s) => !within(s)),
  ];
  for (const [run, text] of rewritten) {
    const range = elementRange(t, run);
    if (!within({ ...range, text })) out.push({ from: range.from, to: range.to, text });
  }
  if (t.kind[e.para.at] === TOKEN.empty && out.length > 0) return emptyParagraph(e, out);
  return out;
}

/** A paragraph written as `<w:p/>` gains content: it becomes a start and an end tag around it. */
function emptyParagraph(e: ParagraphEdit, splices: readonly XmlSplice[]): XmlSplice[] {
  const t = e.n.t;
  const tag = tokenText(t, e.para.at);
  const open = `${tag.slice(0, tag.length - 2).trimEnd()}>`;
  const name = tag.slice(1).split(/[\s/>]/)[0] ?? "w:p";
  const range = elementRange(t, e.para.at);
  return [
    {
      from: range.from,
      to: range.to,
      text: `${open}${splices.map((s) => s.text).join("")}</${name}>`,
    },
  ];
}
