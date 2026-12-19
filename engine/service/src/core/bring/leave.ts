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
import { isInsertion, type Atom } from "./atoms.ts";
import { bodyOf, type Group } from "./blocks.ts";
import { accepted, decidedAs } from "./check.ts";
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
  readonly ask: LeaveAsk;
  /** The comment's author: the session's. */
  readonly author: string;
  /** The change's own date, which taking the comment writes it under again. */
  readonly date: string;
  /** The comment's words. */
  readonly said: string;
  /** The first words of its paragraph. */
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
): { doc: OpenDocument; left: Left; covers: readonly string[] } | string {
  const kind = KINDS[ask.kind];
  const named = `${ask.author}'s pending ${ask.kind} "${firstWords(ask.text)}"`;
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
  const both = new Set([...ids, ...partner(g, span, kind)]);
  const atoms = g.atoms.filter((a) => a.chain.some((w) => both.has(w.rev?.id ?? "")));
  if (atoms.some((a) => a.k === "split" || a.k === "mark"))
    return `${named} holds a paragraph's end: accept or reject it instead`;
  const inRev = (k: "ins" | "del") => (a: Atom) =>
    a.chain.some((w) => w.rev?.kind === k && both.has(w.rev.id));
  const deleted = wordsOf(atoms.filter(inRev("del")));
  const inserted = wordsOf(atoms.filter(inRev("ins")));
  if (!SAYABLE.test(deleted) || !SAYABLE.test(inserted))
    return `${named} holds a tab, a break, a note or a field, which a comment cannot say: accept or reject it instead`;
  // Where the change sits in the paragraph's words before any change: what rejecting it leaves standing.
  const from = g.atoms.slice(0, spanOf(g, both)?.s ?? 0).filter(original).length;
  const text = g.atoms.filter(original);
  const words = text.map((a) => (a.k === "char" ? a.ch : "\u0000")).join("");
  let range: { from: number; to: number };
  let change: Said;
  if (deleted !== "") {
    range = { from, to: from + deleted.length };
    change = { deleted, inserted };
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
  const keys: RevisionKey[] = mine.map((e) => e.key);
  const doc1 = decidedAs(doc, keys, "reject");
  if (typeof doc1 === "string") return doc1;
  const again = bodyOf("file", doc1, "f").units[unit.index]?.group ?? null;
  if (again === null) return `rejecting ${named} took its paragraph away`;
  const at = again.atoms.flatMap((a, i) => (original(a) ? [i] : []));
  const s = at[range.from];
  const e = at[range.to - 1];
  if (s === undefined || e === undefined) return `rejecting ${named} moved its words`;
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
  let next = Number(id);
  const writer = new Writer({ next: () => (next += 1) });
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
  const durableId = work.added[0]?.durableId ?? "";
  const kept = withAside(r.doc, [{ durableId, date: entry.date }]);
  if (typeof kept === "string") return kept;
  const now = bodyOf("file", kept, "f").units[unit.index]?.group ?? null;
  if (now === null || accepted(now) !== accepted(again))
    return `the comment for ${named} would change the paragraph's words`;
  return {
    doc: kept,
    left: {
      ask,
      author: stamp.author,
      date: entry.date,
      said,
      where: firstWords(text.map((a) => (a.k === "char" ? a.ch : "")).join("")),
    },
    covers: mine.map(lineOf),
  };
}

/**
 * Each change asked for set aside in a comment, in order, but one an earlier comment stands for already (the other
 * line of a replacement); the first that cannot be is why nothing is.
 */
export function leaveChanges(
  doc: OpenDocument,
  asks: readonly LeaveAsk[],
  stamp: Stamp,
): LeaveOutcome {
  let now = doc;
  const left: Left[] = [];
  const covered = new Set<string>();
  for (const ask of asks) {
    if (covered.has(lineAsked(ask))) continue;
    const l = leaveOne(now, ask, stamp);
    if (typeof l === "string") return { ok: false, why: l, ask };
    now = l.doc;
    left.push(l.left);
    for (const c of l.covers) covered.add(c);
  }
  return { ok: true, doc: now, left };
}
