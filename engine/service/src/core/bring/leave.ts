// Another author's pending change made a comment that says it: the reverse of take.ts, for a clash left for the person
// to decide. The change is rejected, and a comment under the session's author, dated as the save, says it in the form
// ao bring writes a clash's other side (aside.ts): `Wib Marl suggested: replace "X" with "Y"` and `delete "X"` on the
// words X, `insert "Y" after "W"` on the words W before the place (`before "W"` at a paragraph's start). A deletion
// and the insertion beside it of one author and date are one replacement, either line naming both. Taking the comment
// (take.ts) gives the change again, under its author's name and own date.
// Checked: the file reads as with the change rejected, and its comment says the change.
import type { OpenDocument } from "@agentic-office/contracts";
import type { RevisionKey } from "@agentic-office/types";
import { commentLook } from "../comments/look.ts";
import { commentPartEdits } from "../comments/parts.ts";
import { replaceParts } from "../opc/index.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { maxPackageId } from "../revisions/write/ids.ts";
import { readDocument } from "../wml/index.ts";
import { escapeAttribute, spliceXml } from "../xml/index.ts";
import { asideText, withAside, type Said, type Stamp } from "./aside.ts";
import { isDeletion, isInsertion, type Atom } from "./atoms.ts";
import { deletionTo, nextBeside, sharedDeletion, shownRange } from "./beside.ts";
import { bodyOf, type Group } from "./blocks.ts";
import { accepted, decidedAs, readsAs } from "./check.ts";
import { commentWork } from "./comments.ts";
import { Writer } from "./emit.ts";
import { firstWords } from "./pair.ts";
import { stylesBrought } from "./styles.ts";

export interface LeaveAsk {
  readonly author: string;
  /** The change's kind as its ↳ line words it: "deletion" or "insertion". */
  readonly kind: string;
  /** Its day, as its ↳ line shows it. */
  readonly day: string;
  readonly text: string;
}

export interface Left {
  /** Whose change it is. */
  readonly reviewer: string;
  /** What it is: "replacement", "deletion" or "insertion". */
  readonly kind: string;
  /** The comment's author: the session's. */
  readonly author: string;
  /** The change's own date, which taking the comment writes it under again. */
  readonly date: string;
  /** The comment's words. */
  readonly said: string;
  /** The first words of its paragraph as it reads after the save's set-asides, every pending change accepted. */
  readonly where: string;
}

export type LeaveOutcome =
  | { readonly ok: true; readonly doc: OpenDocument; readonly left: readonly Left[] }
  | { readonly ok: false; readonly why: string; readonly ask: LeaveAsk };

/** Words a comment can say and a later take can write back as characters: no tab, break, note or field. */
const SAYABLE = /^[^\t\n\u2011\u00ad⟦⟧¶]*$/u;
const KINDS: Readonly<Record<string, "ins" | "del">> = { insertion: "ins", deletion: "del" };

/** Whether an atom stands in the file before any change: a character no insertion holds. */
const original = (a: Atom): boolean =>
  (a.k === "char" || a.k === "item") && !a.chain.some(isInsertion);
const revOf = (a: Atom, kind: "ins" | "del") =>
  a.chain.find((w) => w.rev?.kind === kind)?.rev ?? null;

/** The span of atoms of one revision element set: from the first to the last atom one of `ids` holds. */
function spanOf(g: Group, ids: ReadonlySet<string>): { s: number; e: number } | null {
  const at = g.atoms.flatMap((a, i) => (a.chain.some((w) => ids.has(w.rev?.id ?? "")) ? [i] : []));
  return at.length === 0 ? null : { s: at[0] ?? 0, e: at.at(-1) ?? 0 };
}

/** The partner of a deletion (an insertion right after it) or of an insertion (a deletion right before it). */
function partner(g: Group, span: { s: number; e: number }, kind: "ins" | "del"): Set<string> {
  const ids = new Set<string>();
  const first = g.atoms[span.s] as Atom;
  const own = revOf(first, kind);
  const other = kind === "del" ? "ins" : "del";
  const step = kind === "del" ? 1 : -1;
  for (let i = kind === "del" ? span.e + 1 : span.s - 1; i >= 0 && i < g.atoms.length; i += step) {
    const a = g.atoms[i] as Atom;
    if (a.k === "mark") continue;
    const r = revOf(a, other);
    if (r === null || r.author !== own?.author || r.date !== own.date) break;
    ids.add(r.id);
  }
  return ids;
}

/**
 * The ids of one author's deletion of the same date, from the span on, over atoms it runs past: marks, and words
 * another author typed inside it, which it deletes in pieces (the inside form of clash.ts).
 */
function wholeDeletion(g: Group, span: { s: number; e: number }): Set<string> {
  const own = revOf(g.atoms[span.s] as Atom, "del");
  const ids = new Set<string>();
  const step = (from: number, by: 1 | -1): void => {
    for (let i = from; i >= 0 && i < g.atoms.length; i += by) {
      const a = g.atoms[i] as Atom;
      if (a.k === "mark") continue;
      const r = a.k === "split" ? null : revOf(a, "del");
      if (r === null || r.author !== own?.author || r.date !== own.date) return;
      ids.add(r.id);
    }
  };
  step(span.s - 1, -1);
  step(span.e + 1, 1);
  return ids;
}

/** The words of atoms by kind of change: deleted ones (in a deletion), inserted ones. */
const wordsOf = (atoms: readonly Atom[]): string =>
  atoms.map((a) => (a.k === "char" ? (a.code ? "" : a.ch) : a.k === "item" ? a.key : "")).join("");

/** A pending change as its ↳ line names it: whose, its kind's word, its day and its words. */
const lineOf = (e: { author: string; kind: string; date: string; text: string }): string =>
  `${e.author}\u0000${e.kind}\u0000${e.date === "" ? "no date" : e.date.slice(0, 10)}\u0000${e.text}`;
const lineAsked = (a: LeaveAsk): string =>
  `${a.author}\u0000${a.kind}\u0000${a.day}\u0000${a.text}`;

/** The change set aside, and each pending change its comment stands for, as their ↳ lines name them. */
function leaveOne(
  doc: OpenDocument,
  ask: LeaveAsk,
  stamp: Stamp,
): { doc: OpenDocument; left: Omit<Left, "where">; unit: number; covers: readonly string[] } | string {
  const kind = KINDS[ask.kind];
  const quote = ask.text === "" ? "" : ` "${firstWords(ask.text)}"`;
  const named = `${ask.author}'s pending ${ask.kind}${quote}`;
  if (kind === undefined)
    return `${named} cannot become a comment: only a pending insertion or deletion of words does; accept or reject it instead`;
  const all = revisionsOf(doc).entries;
  const found = all.filter(
    (e) =>
      e.author === ask.author &&
      e.kind === ask.kind &&
      e.text === ask.text &&
      (e.date === "" ? "no date" : e.date.slice(0, 10)) === ask.day,
  );
  const entry = found[0];
  if (entry === undefined) return `no ${named} is in the file`;
  if (found.length > 1)
    return `${found.length} pending changes read as ${named}: reject it and comment yourself`;
  const body = bodyOf("file", doc, "f");
  const ids = new Set(entry.elements.map((f) => f.id));
  const unit = body.units.find((u) => u.group !== null && spanOf(u.group, ids) !== null);
  const g = unit?.group ?? null;
  const span = g === null ? null : spanOf(g, ids);
  if (unit === undefined || g === null || span === null)
    return `${named} is not in a paragraph of the body`;
  const whole = new Set([...ids, ...(kind === "del" ? wholeDeletion(g, span) : [])]);
  const both = new Set([...whole, ...partner(g, spanOf(g, whole) ?? span, kind)]);
  const atoms = g.atoms.filter((a) => a.chain.some((w) => both.has(w.rev?.id ?? "")));
  if (atoms.some((a) => a.k === "split" || a.k === "mark"))
    return `${named} holds a paragraph's end: accept or reject it instead`;
  const inRev = (k: "ins" | "del") => (a: Atom) =>
    a.chain.some((w) => w.rev?.kind === k && both.has(w.rev.id));
  // Words another typed inside the deletion are theirs: the change says the words it strikes of the paragraph.
  const struckAll = atoms.filter(inRev("del"));
  const deleted = wordsOf(struckAll.some(original) ? struckAll.filter(original) : struckAll);
  const inserted = wordsOf(atoms.filter(inRev("ins")));
  const own = spanOf(g, both) ?? span;
  // Side by side (beside.ts): the next reviewer's insertion after a replacement keeps its deletion; an insertion alone
  // after another's deletion replaces the words it strikes.
  const next = deleted === "" ? null : nextBeside(g, own.e, entry.author);
  const struckOver = atoms.some((a) => a.chain.some(isDeletion));
  const shared = deleted === "" && !struckOver ? sharedDeletion(g, own.s, entry.author) : null;
  const struck = shared === null ? deleted : wordsOf(g.atoms.slice(shared.s, shared.e + 1));
  if (!SAYABLE.test(struck) || !SAYABLE.test(inserted))
    return `${named} holds a tab, a break, a note or a field, which a comment cannot say: accept or reject it instead`;
  // Where the change sits in the paragraph's words before any change: what rejecting it leaves standing.
  const from = g.atoms.slice(0, shared?.s ?? own.s).filter(original).length;
  const text = g.atoms.filter(original);
  const words = text.map((a) => (a.k === "char" ? a.ch : "\u0000")).join("");
  let range: { from: number; to: number };
  let change: Said;
  if (struck !== "") {
    range = { from, to: from + struck.length };
    change = { deleted: struck, inserted };
  } else if (from > 0) {
    const start = words.slice(0, from).search(/\S+\s*$/u);
    range = { from: Math.max(0, start), to: from };
    change = { deleted, inserted, beside: { words: words.slice(range.from, range.to), before: false } };
  } else {
    const end = /^\s*\S+/u.exec(words)?.[0].length ?? 0;
    range = { from: 0, to: end };
    change = { deleted, inserted, beside: { words: words.slice(0, end), before: true } };
  }
  const said = asideText(entry.author, change);
  if (range.to <= range.from || words.slice(range.from, range.to).includes("\u0000"))
    return `${named} sits beside no words a comment can hold: accept or reject it instead`;
  const mine = all.filter((e) => e.elements.some((f) => both.has(f.id)));
  // A deletion the next reviewer's insertion keeps is theirs now, not rejected.
  const kept = new Set(next === null ? [] : mine.filter((e) => e.kind === "deletion").map((e) => e.key));
  const keys: RevisionKey[] = mine.map((e) => e.key).filter((k) => !kept.has(k));
  const doc1 = decidedAs(doc, keys, "reject");
  if (typeof doc1 === "string") return doc1;
  // A change the reject takes with it, as a deletion of words inside the insertion rejected.
  const after = new Set(revisionsOf(doc1).entries.map(lineOf));
  const gone = all.map(lineOf).filter((l) => !after.has(l));
  const was = bodyOf("file", doc1, "f").units[unit.index]?.group ?? null;
  if (was === null) return `rejecting ${named} took its paragraph away`;
  const again: Group =
    next === null ? was : { ...was, atoms: deletionTo(was.atoms, deletionIds(mine, kept), next) };
  const at = again.atoms.flatMap((a, i) => (original(a) ? [i] : []));
  const s0 = at[range.from];
  const e0 = at[range.to - 1];
  if (s0 === undefined || e0 === undefined) return `rejecting ${named} moved its words`;
  const { s, e } = shownRange(again.atoms, s0, e0);
  const id = String(maxPackageId(doc1) + 1);
  const look = commentLook(doc1, readDocument(doc1).sheet);
  const rPr =
    look.look.ref === null
      ? ""
      : `<w:rPr><w:rStyle w:val="${escapeAttribute(look.look.ref, '"')}"/></w:rPr>`;
  const mark = (k: "start" | "end", el: string): Atom => ({
    k: "mark",
    kind: k,
    id,
    xml: `<w:${el} w:id="${id}"/>`,
    run: null,
    chain: [],
  });
  const ref: Atom = {
    k: "mark",
    kind: "ref",
    id,
    xml: `<w:commentReference w:id="${id}"/>`,
    run: { key: `note:${id}`, open: "<w:r>", rPr },
    chain: [],
  };
  const out = [
    ...again.atoms.slice(0, s),
    mark("start", "commentRangeStart"),
    ...again.atoms.slice(s, e + 1),
    mark("end", "commentRangeEnd"),
    ref,
    ...again.atoms.slice(e + 1),
  ];
  let n = Number(id);
  const writer = new Writer({ next: () => (n += 1) });
  const b1 = bodyOf("file", doc1, "f");
  const main = spliceXml(b1.n.t.source, [
    {
      from: again.from,
      to: again.to,
      text: writer.paragraphs(out, again.paras.at(-1) as Group["paras"][number]),
    },
  ]);
  const wdoc = readDocument(doc1);
  const work = commentWork(
    doc1,
    wdoc,
    [],
    [],
    [{ id, author: stamp.author, date: stamp.date, text: said }],
  );
  const parts = commentPartEdits(doc1, { added: work.added, marked: [], look: look.look }, [
    b1.part,
  ]);
  const styled = stylesBrought(doc1, [], [main], look.defs).filter(
    (x) => !parts.some((p) => p.part === x.part),
  );
  const r = replaceParts(doc1, [{ part: b1.part, text: main }, ...parts, ...styled]);
  if (!r.ok) return "the file would not read as a Word file";
  const [durableId, paraId] = [work.added[0]?.durableId ?? "", work.added[0]?.paraId ?? ""];
  const done = withAside(r.doc, [{ durableId, paraId, date: entry.date, reviewer: entry.author, words: said }]);
  if (typeof done === "string") return done;
  const now = bodyOf("file", done, "f").units[unit.index]?.group ?? null;
  if (now === null || accepted(now) !== accepted(was))
    return `the comment for ${named} would change the paragraph's words`;
  return {
    doc: done,
    left: {
      reviewer: entry.author,
      kind: change.deleted !== "" && change.inserted !== "" ? "replacement" : ask.kind,
      author: stamp.author,
      date: entry.date,
      said,
    },
    unit: unit.index,
    covers: [...mine.map(lineOf), ...gone],
  };
}

/** The ids of the elements of the entries whose keys are `keys`. */
const deletionIds = (
  entries: readonly { key: RevisionKey; elements: readonly { id: string }[] }[],
  keys: ReadonlySet<RevisionKey>,
): Set<string> =>
  new Set(entries.filter((x) => keys.has(x.key)).flatMap((x) => x.elements.map((f) => f.id)));

/**
 * Each change asked for set aside in a comment, deletions first (a deletion's words stand once the insertions inside
 * it go), but one an earlier comment stands for already (the other line of a replacement); the first that cannot be
 * is why nothing is.
 */
export function leaveChanges(
  doc: OpenDocument,
  asks: readonly LeaveAsk[],
  stamp: Stamp,
): LeaveOutcome {
  let now = doc;
  const left: { readonly left: Omit<Left, "where">; readonly unit: number }[] = [];
  const covered = new Set<string>();
  const order = [...asks].sort((a, b) => Number(b.kind === "deletion") - Number(a.kind === "deletion"));
  for (const ask of order) {
    if (covered.has(lineAsked(ask))) continue;
    const l = leaveOne(now, ask, stamp);
    if (typeof l === "string") return { ok: false, why: l, ask };
    now = l.doc;
    left.push(l);
    for (const c of l.covers) covered.add(c);
  }
  // Each paragraph as the file reads once every change is set aside: another side of the same words may still be
  // pending when the first is.
  const after = bodyOf("file", now, "f").units;
  const where = (unit: number): string => {
    const g = after[unit]?.group ?? null;
    return g === null ? "" : firstWords(readsAs(g));
  };
  return { ok: true, doc: now, left: left.map((l) => ({ ...l.left, where: where(l.unit) })) };
}
