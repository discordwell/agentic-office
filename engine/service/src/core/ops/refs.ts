// Cross-references kept in step with the numbers. After a write, a REF field that shows a numbered paragraph's number
// or a bookmark's words, as they read before the write, shows the new ones (ref-shown.ts), written as a tracked
// replacement of its result (Word tracks a field update too), in every story. The numbers of captions are brought in
// step first (captions.ts), as a reference to one shows it. The fields whose result needs a layout or a rebuild, a
// table of contents and page numbers, are counted, not refreshed.
import type { ApplyContext, DocState, OpEffect, ReceiptNote } from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import {
  type AnchorId,
  type OpId,
  type PartName,
  type RevisionKey,
  type TurnStamp,
} from "@agentic-office/types";
import { bindAnchors } from "../anchors/bind.ts";
import { replaceParts } from "../opc/index.ts";
import { keptByRun, keptInTurn, keptWith } from "../kept.ts";
import { deletedNotes } from "../projection/flatten.ts";
import type { ViewBlock } from "../projection/model.ts";
import { viewOf, viewSteps } from "../projection/view.ts";
import { acceptRevisions, idFloor, rejectRevisions, RevisionIds } from "../revisions/write/index.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import {
  attr,
  child,
  countBelow,
  fieldName,
  placesAmong,
  placesOf,
  placesWithin,
  type Named,
  type Piece,
  type WBlock,
  type WDoc,
  type WPara,
} from "../wml/index.ts";
import { spliceXml, type XmlSplice } from "../xml/index.ts";
import { textBetween } from "../contents/fields.ts";
import { paraAt } from "../contents/links.ts";
import { markCopies, NO_COPIES } from "./moved-marks.ts";
import { parasIn, recounted, type Recounted } from "./captions.ts";
import { pointersIn } from "./pointers.ts";
import { showsTarget, shownNow, type Shown, type Target } from "./ref-shown.ts";
import { fieldSplices, resultSplices, shown, type Field } from "./ref-written.ts";

/** Where a paragraph that a pending move took away stands now, by its element: its half in its new place. */
export function movedTo(state: DocState): Map<number, number> {
  const out = new Map<number, number>();
  const body = viewOf(state.doc).wdoc.stories.find((s) => s.scope === "body");
  for (const e of revisionsOf(state.doc).entries) {
    if (e.kind !== "move" || e.part !== body?.part) continue;
    const side = (name: string): number[] =>
      [...new Set(e.elements.flatMap((f) => (f.name === name ? [f.para] : [])))].sort((x, y) => x - y);
    const to = side("w:moveTo");
    const from = side("w:moveFrom");
    if (from.length === to.length) from.forEach((p, k) => out.set(p, to[k] ?? p));
  }
  return out;
}

/** A numbered paragraph's number after those of the levels above it, and the list that counts it. */
export interface Counted {
  readonly numbers: readonly string[];
  readonly list: string;
}

/** Each numbered body paragraph's number, by its element. */
export function numbersByPara(state: DocState): ReadonlyMap<number, Counted> {
  const { stories, wdoc } = viewOf(state.doc);
  const blocks = stories.find((s) => s.scope === "body")?.blocks ?? [];
  return new Map(
    [...numbersBy(blocks, [wdoc.numbering], "[]", (from, to, left) => {
      const lists = new Map<string, (string | null)[]>(JSON.parse(left));
      const made = numbersIn(blocks.slice(from, to), wdoc.numbering, lists);
      return { made, left: JSON.stringify([...lists]) };
    })].flat(),
  );
}
/** From run to run goes the number each list stands at on each level, as text, which compares. */
const numbersBy = keptInTurn<readonly (readonly [number, Counted])[], string>();

function numbersIn(blocks: readonly ViewBlock[], numbering: WDoc["numbering"], lists: Map<string, (string | null)[]>): (readonly [number, Counted])[] {
  const out: (readonly [number, Counted])[] = [];
  for (const b of blocks) {
    const list = b.body.k === "text" ? b.body.list : null;
    if (list === null || b.source.k !== "p" || (list.label ?? "") === "") continue;
    const num = numbering.nums.get(list.listId);
    const key = num?.abstract ?? `${list.listId}`;
    const had = lists.get(key) ?? [];
    const above = Array.from({ length: list.level + 1 }, (_, k) => (k === list.level ? (list.label ?? "") : (had[k] ?? null)));
    lists.set(key, above);
    out.push([b.source.para.at, { numbers: above.filter((x) => x !== null), list: key }]);
  }
  return out;
}

/** Whether a pending deletion takes paragraph `p`'s mark. */
const markDeleted = (n: Named, p: number): boolean =>
  child(n, child(n, child(n, p, "w:pPr"), "w:rPr"), "w:del") >= 0;

const NOTES: Readonly<Record<string, "fn" | "en">> = { "w:footnoteReference": "fn", "w:endnoteReference": "en" };
/** The note whose mark in the text is `at`, "fn:<w:id>". */
const noteAt = (n: Named, at: number | undefined): string => (at === undefined ? "" : `${NOTES[n.name[at] ?? ""]}:${attr(n, at, "w", "id")}`);
/** The numbers of the notes without those that are `going`. */
function countsOf(wdoc: WDoc, going: ReadonlySet<string>): ReadonlyMap<string, string> {
  const past = { fn: 0, en: 0 };
  return new Map([...wdoc.noteNumbers].sort(([, a], [, b]) => a - b).map(([key, number]) => {
    const kind = key.startsWith("fn:") ? "fn" : "en";
    if (going.has(key)) past[kind] += 1;
    return [key, `${number - past[kind]}`] as const;
  }));
}

/**
 * By bookmark name, what the bookmark stands for: the body paragraph that holds its start, or the next one; none for
 * one struck with its words and its paragraph. `going`: the notes that a direct write takes out, "fn:<w:id>", which
 * its tracked draft still counts.
 */
export const targets = (state: DocState, numbers?: ReadonlyMap<number, Counted>, going?: ReadonlySet<string>): ReadonlyMap<string, Target> =>
  targetsBy(viewOf(state.doc), [numbers, going], () => targetsIn(state, numbers ?? numbersByPara(state), going ?? new Set()));
const targetsBy = keptWith<ReadonlyMap<string, Target>>();

function targetsIn(state: DocState, numbers: ReadonlyMap<number, Counted>, going: ReadonlySet<string>): ReadonlyMap<string, Target> {
  const { wdoc } = viewOf(state.doc);
  const story = wdoc.stories.find((s) => s.scope === "body");
  const out = new Map<string, Target>();
  if (story === undefined) return out;
  const n = story.named;
  const notes = placesAmong(n, Object.keys(NOTES));
  const counts = notes.length === 0 ? new Map<string, string>() : countsOf(wdoc, going);
  const moved = movedTo(state);
  const { marks, ends } = marksOf(n, story.blocks);
  for (const m of marks) {
    if (m.name === undefined || out.has(m.name)) continue;
    const end = ends.get(m.id) ?? -1;
    const { para, struck, words } = end === m.end ? m : markAt(n, m.start, end);
    const at = moved.get(para) ?? para;
    if (struck) continue;
    const mark = notes[countBelow(notes, m.start + 1)] ?? n.t.count;
    out.set(m.name, {
      numbers: numbers.get(at)?.numbers ?? [],
      words: at === para ? words : null,
      note: counts.get(noteAt(n, mark < end ? mark : undefined)) ?? null,
      at,
      moved: at !== para,
    });
  }
  return out;
}

/** A bookmark by the token it starts at and the one it ends at, -1 for none. */
interface Mark {
  readonly start: number;
  readonly end: number;
  readonly name: string | undefined;
  readonly id: string;
  /** The paragraph that holds its start, or the next one. */
  readonly para: number;
  /** A pending deletion took its words and its paragraph. */
  readonly struck: boolean;
  /** Its words, where one paragraph holds it whole. */
  readonly words: string | null;
}

function markAt(n: Named, start: number, end: number): Mark {
  const para = paraAt(n, start);
  const whole = end > start && paraAt(n, end) === para;
  const gone = end > start && markDeleted(n, para);
  // One from clause to clause can hold half the file.
  const between = whole || gone ? textBetween(n, start, end) : null;
  return {
    start,
    end,
    name: attr(n, start, "w", "name"),
    id: attr(n, start, "w", "id") ?? "",
    para,
    struck: gone && between === "",
    words: whole ? between : null,
  };
}

interface Marks {
  /** The bookmarks that start in a run of blocks and stand for a paragraph of it, as if they end in the block, or nowhere. */
  readonly marks: readonly Mark[];
  readonly ends: readonly (readonly [string, number])[];
}
const marksBy = keptByRun<Marks>();

/** The bookmarks of a story in their order, and the last end of each id. */
function marksOf(n: Named, blocks: readonly WBlock[]): { readonly marks: readonly Mark[]; readonly ends: ReadonlyMap<string, number> } {
  const runs = [...marksBy(blocks, [], [], (from, to) => marksFrom(n, blocks.slice(from, to)))];
  const [marks, ends] = [runs.flatMap((r) => r.marks), runs.flatMap((r) => r.ends)];
  const told = new Set([...marks.map((m) => m.start), ...ends.map(([, i]) => i)]);
  // Those between the blocks, and before a paragraph of another block.
  const loose = (name: string): number[] => placesOf(n, name).filter((i) => !told.has(i));
  const others = loose("w:bookmarkStart").map((i) => markAt(n, i, -1));
  const last = [...ends, ...loose("w:bookmarkEnd").map((i) => [attr(n, i, "w", "id") ?? "", i] as const)];
  return {
    marks: others.length === 0 ? marks : [...marks, ...others].sort((a, b) => a.start - b.start),
    ends: new Map(last.sort((a, b) => a[1] - b[1])),
  };
}

function marksFrom(n: Named, blocks: readonly WBlock[]): Marks {
  const [marks, ends]: [Mark[], (readonly [string, number])[]] = [[], []];
  for (const b of blocks) {
    const from = b.k === "p" ? (b.held?.at ?? b.at) : b.at;
    const to = n.t.pair[from] ?? from;
    const own = placesWithin(n, "w:bookmarkEnd", from, to).map((i) => [attr(n, i, "w", "id") ?? "", i] as const);
    ends.push(...own);
    const by = new Map(own);
    for (const i of placesWithin(n, "w:bookmarkStart", from, to)) {
      const m = markAt(n, i, by.get(attr(n, i, "w", "id") ?? "") ?? -1);
      if (m.para >= from && m.para <= to) marks.push(m);
    }
  }
  return { marks, ends };
}

function* fieldsIn(pieces: readonly Piece[]): Generator<Field> {
  for (const p of pieces) {
    if (p.k === "field") yield p;
    else if (p.k === "link" || p.k === "control") yield* fieldsIn(p.children);
  }
}

interface FieldAt {
  readonly source: ViewBlock["source"];
  readonly p: WPara;
  readonly f: Field;
  readonly kind: string;
  /** The bookmark its code names, "" for none. */
  readonly name: string;
}
const fieldsBy = keptByRun<readonly FieldAt[]>();
/** The fields of a story's blocks, in their order. */
const fieldsOf = (blocks: readonly ViewBlock[]): readonly FieldAt[] =>
  [...fieldsBy(blocks, [], [], (from, to) =>
    blocks.slice(from, to).flatMap(({ source }) => parasIn(source).flatMap((p) => [...fieldsIn(p.pieces)].map((f): FieldAt => ({ source, p, f, kind: fieldName(f.instr), name: (f.instr.trim().split(/\s+/u)[1] ?? "").replace(/^"|"$/gu, "") })))),
  )].flat();

interface RefsDone extends Recounted {
  /** The fields a write cannot refresh: a table of contents, page numbers, a reference in a form not known. */
  readonly left: readonly string[];
}

/** Each text block's text by its anchor. */
function textsOf(state: DocState): Map<AnchorId, string> {
  const out = new Map<AnchorId, string>();
  for (const s of bindAnchors(viewOf(state.doc), state.anchors).stories)
    s.story.blocks.forEach((b, i) => {
      const a = s.anchors[i];
      if (a !== undefined && b.body.k === "text") out.set(a, b.body.text);
    });
  return out;
}

interface Written {
  readonly effect: OpEffect;
  readonly perOp: ReadonlyMap<OpId, readonly RevisionKey[]>;
}

interface Draft extends Written {
  readonly state: DocState;
}

/**
 * A written draft with these fields' new results in it: their blocks declared changed by the batch's first operation,
 * and the revisions in `ids` its own. Null when a part no longer reads.
 */
function withResults(base: DocState, w: Draft, first: OpId, ids: RevisionIds, r: Recounted): Draft | null {
  if (r.splices.size === 0) return w;
  const draft = w.state;
  const source = (part: PartName): string =>
    viewOf(draft.doc).wdoc.stories.find((s) => s.part === part)?.named.t.source ?? "";
  const done = replaceParts(
    draft.doc,
    [...r.splices].map(([part, splices]) => ({
      part,
      text: spliceXml(source(part), [...splices].sort((a, b) => a.from - b.from || a.to - b.to)),
    })),
  );
  if (!done.ok) return null;
  const state: DocState = { doc: done.doc, anchors: draft.anchors };
  const bound = bindAnchors(viewOf(draft.doc), draft.anchors);
  const anchors = bound.stories.flatMap((s) =>
    s.story.blocks.flatMap((b, i) => {
      const a = s.anchors[i];
      return r.sources.has(b.source) && a !== undefined ? [a] : [];
    }),
  );
  const was = textsOf(base);
  const now = textsOf(state);
  const changed = w.effect.changed.map((c) =>
    anchors.includes(c.anchor) ? { ...c, after: now.get(c.anchor) ?? c.after } : c,
  );
  for (const anchor of anchors)
    if (
      !changed.some((c) => c.anchor === anchor) &&
      !w.effect.inserted.some((c) => c.anchor === anchor && c.moved !== true)
    )
      changed.push({
        op: first,
        anchor,
        before: was.get(anchor) ?? "",
        after: now.get(anchor) ?? "",
      });
  const inserted = w.effect.inserted.map((x) =>
    anchors.includes(x.anchor) ? { ...x, text: now.get(x.anchor) ?? x.text } : x,
  );
  const keys = ids.keys;
  const perOp = new Map(w.perOp);
  perOp.set(first, [...(perOp.get(first) ?? []), ...keys]);
  const effect: OpEffect = {
    ...w.effect,
    changed,
    inserted,
    revisions: [...w.effect.revisions, ...keys],
    parts: [...new Set([...w.effect.parts, ...r.splices.keys()])],
  };
  return { effect, perOp, state };
}

/**
 * A written draft with the numbers of its captions and then its cross-references refreshed, each a revision of the
 * batch's first operation, and a note of the fields left as they were. Null when a part no longer reads. `other`: a
 * state besides the base whose numbers a field may show, as Word leaves one until it is updated.
 */
export const withRefs = (...given: Parameters<typeof refsSteps>): (Draft & { readonly notes: ReceiptNote[] }) | null => atOnce(refsSteps(...given));

/** As withRefs, in steps. */
export function* refsSteps(
  base: DocState,
  draft: DocState,
  w: Written,
  first: OpId,
  ctx: Pick<ApplyContext, "mode" | "stamp" | "floor">,
  other: DocState | null = null,
): Steps<(Draft & { readonly notes: ReceiptNote[] }) | null> {
  const idsOf = (state: DocState): RevisionIds => new RevisionIds(idFloor(state.doc, ctx.floor));
  const some = idsOf(draft);
  const before = other === null ? [base] : [base, other];
  const numbered = withResults(base, { ...w, state: draft }, first, some, recounted(before, draft, some, ctx));
  if (numbered === null) return null;
  yield* viewSteps(numbered.state.doc);
  yield;
  const more = idsOf(numbered.state);
  const r = yield* refreshRefs(before, numbered.state, more, ctx);
  yield;
  const out = withResults(base, numbered, first, more, r);
  const notes: ReceiptNote[] = r.left.length === 0 ? [] : [{ note: "fields_left", fields: r.left }];
  return out === null ? null : { ...out, notes };
}

/** The effect of a write that did nothing. */
export const NO_EFFECT: OpEffect = {
  changed: [],
  inserted: [],
  deleted: [],
  revisions: [],
  comments: [],
  formatted: [],
  constructs: [],
  parts: [],
};

const COUNTS = /\b(?:REF|NOTEREF|PAGEREF|STYLEREF|SEQ|TOC)\b/u;

/**
 * The draft that decisions on pending changes left, with the numbers of its captions and references as its clauses have
 * them now. They stand as the decisions do, in a tracked session too: a file with every change accepted holds none.
 * `accepted`: the changes accepted, as Word leaves a field on the number it had without them until it is updated. Null
 * when a part no longer reads.
 */
export function withRefsDecided(
  base: DocState,
  draft: DocState,
  accepted: readonly RevisionKey[],
  ctx: Pick<ApplyContext, "stamp" | "floor">,
  first: OpId,
  effect: OpEffect = NO_EFFECT,
): { readonly state: DocState; readonly effect: OpEffect; readonly notes: readonly ReceiptNote[] } | null {
  if (!viewOf(draft.doc).wdoc.stories.some((s) => COUNTS.test(s.named.t.source))) return { state: draft, effect, notes: [] };
  const before = accepted.length === 0 ? null : rejectRevisions(base, accepted);
  const done = withRefs(base, draft, { effect, perOp: new Map() }, first, { ...ctx, mode: "direct" }, before);
  if (done === null) return null;
  const { doc } = acceptRevisions(done.state, done.effect.revisions);
  return { state: { doc, anchors: done.state.anchors }, effect: { ...done.effect, revisions: [] }, notes: done.notes };
}

/** What a write changed for the references: what each bookmark stood for and stands for, and its copy's name. */
interface Changes {
  /** Each state a field may show the bookmarks of: the one before the write, and what else withRefs was given. */
  readonly was: readonly ReadonlyMap<string, Target>[];
  readonly now: ReadonlyMap<string, Target>;
  readonly copies: ReadonlyMap<string, string>;
  /** The paragraphs a pending move put where they stand. */
  readonly movedHere: ReadonlySet<number>;
  readonly ids: RevisionIds;
  readonly stamp: TurnStamp;
  readonly direct: boolean;
}

/** What a field shows once its bookmark's target is `b`, was `a`: of the two and of its own place shownNow reads no more. */
const shownBy = keptWith<{ readonly now: Shown }>();

/**
 * The splices that make a field show what its bookmark stands for now, and lead to the
 * bookmark's copy where it has one and the field is a reference a save writes anew; "left" where what it shows cannot
 * be worked out.
 */
function refreshed(
  c: Changes,
  n: Named,
  { f, p, name }: FieldAt,
  references: ReadonlySet<number>,
): { readonly splices: readonly XmlSplice[]; readonly left: boolean } {
  const b = c.now.get(name);
  const place = { at: p.at, moved: c.movedHere.has(p.at) };
  const nexts = c.was.map((was) => {
    const a = was.get(name);
    if (a === undefined || b === undefined) return null;
    const by = [a.numbers, b.numbers, a.words, b.words, a.note, b.note, b.at < place.at, b.moved || place.moved];
    return shownBy(f, by, () => ({ now: shownNow(f.instr, shown(f.result), a, b, place) })).now;
  });
  const text = nexts.find((x) => x !== null && x !== "left")?.text ?? null;
  const left = text === null && nexts.includes("left");
  const copy = references.has(f.at) ? c.copies.get(name) : undefined;
  if (copy !== undefined)
    return { splices: fieldSplices(n, f, ` ${f.instr.replace(name, copy)} `, text, c.ids, c.stamp), left };
  return { splices: text === null ? [] : resultSplices(n, f, text, c.ids, c.stamp, c.direct), left };
}

/** The REF fields of every story that show what the write changed, each written as Word would show it now. */
function* refreshRefs(
  before: readonly DocState[],
  draft: DocState,
  ids: RevisionIds,
  ctx: Pick<ApplyContext, "mode" | "stamp">,
): Steps<RefsDone> {
  const { stamp } = ctx;
  const view = viewOf(draft.doc);
  const was = before.map((state) => targets(state));
  yield;
  const struck = ctx.mode === "direct" ? deletedNotes(view.wdoc) : new Set<string>();
  const had = struck.size === 0 || before[0] === undefined ? struck : deletedNotes(viewOf(before[0].doc).wdoc);
  const going = new Set([...struck].filter((k) => !had.has(k)));
  const now = targets(draft, undefined, going.size === 0 ? undefined : going);
  yield;
  const made = ctx.mode === "tracked" ? markCopies(draft, view.wdoc, ids, stamp) : NO_COPIES;
  const movedHere = new Set(movedTo(draft).values());
  const changes = { was, now, copies: made.names, movedHere, ids, stamp, direct: ctx.mode === "direct" };
  const own = (t: Target | undefined): string | undefined => t?.numbers.at(-1);
  const renumbered = [...(was[0] ?? [])].some(
    ([name, t]) => own(t) !== undefined && own(now.get(name)) !== own(t),
  );
  yield;
  const sources = new Set<ViewBlock["source"]>();
  const splices = new Map<PartName, XmlSplice[]>(made.part === null ? [] : [[made.part, [...made.splices]]]);
  const left = new Set<string>();
  for (const [k, story] of view.stories.entries()) {
    const n = view.wdoc.stories[k]?.named;
    if (n === undefined) continue;
    const led = made.names.size === 0 ? [] : pointersIn(n);
    const references = new Set(led.flatMap((p) => (p.k === "reference" ? [p.at] : [])));
    yield;
    for (const at of fieldsOf(story.blocks)) {
      const { source, f, kind } = at;
      const body = story.scope === "body" && source.k === "p";
      if (renumbered && body && (kind === "TOC" || kind === "PAGEREF"))
        left.add(kind === "TOC" ? "the table of contents" : "page numbers");
      // No other field shows what a bookmark stands for, and none leads to a copy where there is none.
      if (!showsTarget(kind) && references.size === 0) continue;
      const done = refreshed(changes, n, at, references);
      if (done.left) left.add(`the reference "${shown(f.result).trim()}"`);
      if (done.splices.length === 0) continue;
      splices.set(story.part, [...(splices.get(story.part) ?? []), ...done.splices]);
      sources.add(source);
    }
  }
  return { sources, splices, left: [...left] };
}
