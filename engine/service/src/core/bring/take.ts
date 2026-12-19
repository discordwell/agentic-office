// A comment that says a change, turned into that change: the side of a clash ao bring set aside, or a pending change the
// folder made a comment (aside.ts), chosen later. The comment reads `Wib Marl suggested: replace "X" with "Y"` (or
// delete, or insert after or before), or in ao's older form `Replace "X" with "Y"` under the reviewer's own name; every
// other author's pending change inside its range is rejected and every other comment ao set aside that says a change of
// words in it goes (the other sides; one with no key, which a person may have written, stays), X in the range is then
// struck and Y typed after it, tracked under the reviewer's name and own date ("pending") or written directly
// ("accept"), and the comment goes. Checked as the bring is: rejecting what it wrote gives the file with those changes
// rejected, and accepting it gives that file's words with X read as Y.
import type { OpenDocument, RevisionKind } from "@agentic-office/contracts";
import type { RevisionKey } from "@agentic-office/types";
import { commentPartEdits } from "../comments/parts.ts";
import { replaceParts } from "../opc/index.ts";
import { commentText } from "../projection/blocks.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { maxPackageId } from "../revisions/write/ids.ts";
import { readDocument, type CommentInfo, type WDoc } from "../wml/index.ts";
import { spliceXml } from "../xml/index.ts";
import { isDeletion, isInsertion, type Atom, type Wrap } from "./atoms.ts";
import { bodyOf, type Group } from "./blocks.ts";
import { accepted, decidedAs, same } from "./check.ts";
import { asideDates, readAside, withAside } from "./aside.ts";
import { Writer } from "./emit.ts";
import { firstWords } from "./pair.ts";

export interface TakeAsk {
  readonly author: string;
  /** The comment's words, as its ↳ line shows them. */
  readonly text: string;
  readonly mode: "pending" | "accept";
}

export interface Taken {
  readonly ask: TakeAsk;
  /** The change's author: the reviewer the comment names, or the comment's own author in the older form. */
  readonly author: string;
  readonly date: string;
  readonly deleted: string;
  readonly inserted: string;
  /** The first words of its paragraph. */
  readonly where: string;
  /** Other comments ao set aside that said a change of its words, gone: their words. */
  readonly dropped: readonly string[];
  /** Other comments that say a change of its words that ao did not set aside, kept: their words. */
  readonly kept: readonly string[];
  /** Other authors' pending changes inside the comment's range, rejected. */
  readonly rejected: readonly {
    readonly author: string;
    readonly kind: RevisionKind;
    readonly text: string;
  }[];
}

export type TakeOutcome =
  | { readonly ok: true; readonly doc: OpenDocument; readonly taken: readonly Taken[] }
  | { readonly ok: false; readonly why: string; readonly ask: TakeAsk };

type Mark = Extract<Atom, { k: "mark" }>;
const markOf = (id: string, kind: Mark["kind"]) => (a: Atom) =>
  a.k === "mark" && a.kind === kind && a.id === id;
const kept = (a: Atom): boolean =>
  (a.k === "char" || a.k === "item") && !a.chain.some(isDeletion) && !a.chain.some(isInsertion);

/** The paragraph that holds the comment's range, and where its start and end marks are in it. */
function rangeOf(
  doc: OpenDocument,
  id: string,
): { unit: number; g: Group; s: number; e: number } | null {
  for (const u of bodyOf("file", doc, "f").units) {
    const g = u.group;
    if (g === null) continue;
    const s = g.atoms.findIndex(markOf(id, "start"));
    const e = g.atoms.findIndex(markOf(id, "end"));
    if (s >= 0 && e > s) return { unit: u.index, g, s, e };
    if (s >= 0 || e >= 0) return null;
  }
  return null;
}

const groupOf = (doc: OpenDocument, unit: number): Group | null =>
  bodyOf("file", doc, "f").units[unit]?.group ?? null;

/**
 * A group's words as Accept All leaves them, with the atoms of `x` read as `y`, or with no `x`, `y` after the atom
 * `at` (before it with `before`).
 */
function acceptedWith(
  g: Group,
  x: ReadonlySet<Atom>,
  y: string,
  at: Atom,
  before: boolean,
): string {
  const atoms: Atom[] = [];
  const typed = (a: Atom): Atom[] => [...y].map((ch) => ({ ...a, ch, chain: [] }) as Atom);
  let put = false;
  for (const a of g.atoms) {
    if (x.size === 0 && before && a === at) atoms.push(...typed(a));
    if (!x.has(a)) atoms.push(a);
    else if (!put) {
      put = true;
      atoms.push(...typed(a));
    }
    if (x.size === 0 && !before && a === at) atoms.push(...typed(a));
  }
  return accepted({ ...g, atoms });
}

/**
 * Other comments with no replies that say a change and sit on words of atoms s to e of `g`: those ao set aside, their
 * durableId a key of `keyed` (aside.ts), which the take deletes; and the rest, kept, as a person may write those words.
 */
function othersOn(
  g: Group,
  s: number,
  e: number,
  wdoc: WDoc,
  c: CommentInfo,
  keyed: ReadonlyMap<string, string>,
): { readonly ours: CommentInfo[]; readonly kept: CommentInfo[] } {
  const all = [...wdoc.comments.values()];
  const on = all.filter((x) => {
    if (x.id === c.id || x.replyTo !== null || all.some((y) => y.replyTo === x.id)) return false;
    if (readAside(commentText(wdoc, x.id)) === null) return false;
    const xs = g.atoms.findIndex(markOf(x.id, "start"));
    const xe = g.atoms.findIndex(markOf(x.id, "end"));
    return xs >= 0 && xe > xs && xs < e && s < xe;
  });
  const isOurs = (x: CommentInfo): boolean => keyed.has((x.durableId ?? "").toUpperCase());
  return { ours: on.filter(isOurs), kept: on.filter((x) => !isOurs(x)) };
}

function takeOne(doc: OpenDocument, ask: TakeAsk): { doc: OpenDocument; taken: Taken } | string {
  const read = readAside(ask.text);
  if (read === null)
    return `the comment "${firstWords(ask.text)}" does not say a change: only one that reads Name suggested: replace "..." with "...", delete "..." or insert "..." after "..." turns into one`;
  const change = read.said;
  const wdoc = readDocument(doc);
  const all = [...wdoc.comments.values()];
  const mine = all.filter(
    (c) => c.author === ask.author && c.replyTo === null && commentText(wdoc, c.id) === ask.text,
  );
  const c = mine[0];
  if (c === undefined) return `no comment of ${ask.author} reads "${firstWords(ask.text)}"`;
  if (mine.length > 1)
    return `${mine.length} comments of ${ask.author} read "${firstWords(ask.text)}": write the change yourself, with --author`;
  if (all.some((x) => x.replyTo === c.id))
    return `${ask.author}'s comment "${firstWords(ask.text)}" has replies: resolve or delete them first, or write the change yourself`;
  const author = read.reviewer ?? c.author;
  const keyed = asideDates(doc);
  const date = (read.reviewer === null ? null : keyed.get((c.durableId ?? "").toUpperCase())) ?? c.date;
  const range = rangeOf(doc, c.id);
  if (range === null)
    return `${ask.author}'s comment "${firstWords(ask.text)}" does not sit on the words of one paragraph`;
  // Every other author's pending change inside the range, by its key.
  const keyOf = new Map(
    revisionsOf(doc).entries.flatMap((e) => e.elements.map((f) => [f.id, e] as const)),
  );
  const inside = range.g.atoms.slice(range.s + 1, range.e);
  const ids = new Set(
    inside.flatMap((a) =>
      a.chain.flatMap((w) => (w.rev !== null && w.rev.author !== author ? [w.rev.id] : [])),
    ),
  );
  const entries = [...new Set([...ids].flatMap((id) => keyOf.get(id) ?? []))];
  const keys = entries.map((e) => e.key);
  const doc1 = decidedAs(doc, keys, "reject");
  if (typeof doc1 === "string") return doc1;
  const again = rangeOf(doc1, c.id);
  if (again === null) return `rejecting the changes on its words took ${ask.author}'s comment away`;
  const { g, s, e } = again;
  const words = g.atoms.map((a, i) => ({ a, i })).filter(({ a, i }) => i > s && i < e && kept(a));
  const text = words.map(({ a }) => (a.k === "char" && !a.code ? a.ch : "\u0000")).join("");
  // The words it deletes, or for an insertion alone the words it goes beside.
  const found = change.beside?.words ?? change.deleted;
  const at = text.indexOf(found);
  if (at < 0 || text.indexOf(found, at + 1) >= 0)
    return `the words under ${ask.author}'s comment no longer read "${firstWords(found)}" once: write the change yourself, with --author`;
  const x = words.slice(at, at + found.length);
  const before = change.beside?.before === true;
  const xs = new Set(change.beside === undefined ? x.map((w) => w.a) : []);
  const last = (before ? x[0]?.a : x.at(-1)?.a) as Atom;
  const rev = (kind: "ins" | "del"): Wrap => ({
    name: `w:${kind}`,
    open: "",
    close: `</w:${kind}>`,
    key: `take|${kind}`,
    rev: { kind, author, date, id: "" },
  });
  const containers = last.chain.filter((w) => w.rev === null);
  const run = (last as Extract<Atom, { k: "char" }>).run;
  const typed = (): Atom[] =>
    [...change.inserted].map((ch): Atom => ({
      k: "char",
      ch,
      code: false,
      run,
      chain: ask.mode === "pending" ? [...containers, rev("ins")] : containers,
    }));
  const w1 = readDocument(doc1);
  const { ours: others, kept: theirs } = othersOn(g, s, e, w1, c, keyed);
  const ours = new Set([c.id, ...others.map((x) => x.id)]);
  const gone = new Set(
    g.atoms.filter(
      (a) => a.k === "mark" && ours.has(a.id ?? "") && a.kind !== "move" && a.kind !== "other",
    ),
  );
  const out: Atom[] = [];
  for (const a of g.atoms) {
    if (gone.has(a)) continue;
    if (before && a === last) out.push(...typed());
    if (xs.has(a) && ask.mode === "pending") out.push({ ...a, chain: [...a.chain, rev("del")] });
    else if (!xs.has(a)) out.push(a);
    if (!before && a === last) out.push(...typed());
  }
  let id = maxPackageId(doc1);
  const writer = new Writer({ next: () => (id += 1) });
  const body = bodyOf("file", doc1, "f");
  const main = spliceXml(body.n.t.source, [
    {
      from: g.from,
      to: g.to,
      text: writer.paragraphs(out, g.paras.at(-1) as Group["paras"][number]),
    },
  ]);
  const parts = commentPartEdits(doc1, { added: [], marked: [], gone: [c, ...others] }, [
    body.part,
  ]);
  const r = replaceParts(doc1, [{ part: body.part, text: main }, ...parts]);
  if (!r.ok) return "the file would not read as a Word file";
  const durable = [c, ...others].flatMap((x) => (x.durableId === null ? [] : [x.durableId]));
  const done = durable.length === 0 ? r.doc : withAside(r.doc, [], durable);
  if (typeof done === "string") return done;
  const floor = maxPackageId(doc1);
  const fresh: RevisionKey[] = revisionsOf(r.doc)
    .entries.filter((e) => e.elements.some((f) => Number(f.id) > floor))
    .map((e) => e.key);
  const back = decidedAs(r.doc, fresh, "reject");
  if (typeof back === "string") return back;
  const on = decidedAs(r.doc, fresh, "accept");
  if (typeof on === "string") return on;
  if (ask.mode === "pending" && !same(back, doc1))
    return "rejecting the change it would write does not give the file back";
  const now = groupOf(on, again.unit);
  if (now === null || accepted(now) !== acceptedWith(g, xs, change.inserted, last, before))
    return "the change it would write does not read as the comment says";
  return {
    doc: done,
    taken: {
      ask,
      author,
      date,
      deleted: change.deleted,
      inserted: change.inserted,
      where: firstWords(
        g.atoms
          .filter(kept)
          .map((a) => (a.k === "char" ? a.ch : ""))
          .join(""),
      ),
      dropped: others.map((x) => commentText(w1, x.id)),
      kept: theirs.map((x) => commentText(w1, x.id)),
      rejected: entries.map((e) => ({ author: e.author, kind: e.kind, text: e.text })),
    },
  };
}

/**
 * Each comment asked for turned into its change, in order; the first that cannot be is why nothing is, as is one that
 * says a change of an earlier one's words (another side of the same words).
 */
export function takeComments(doc: OpenDocument, asks: readonly TakeAsk[]): TakeOutcome {
  let now = doc;
  const taken: Taken[] = [];
  for (const ask of asks) {
    const by = taken.find((t) => t.dropped.includes(ask.text) || t.kept.includes(ask.text));
    if (by !== undefined)
      return {
        ok: false,
        why: `the comment "${firstWords(ask.text)}" says a change of the same words as ${by.author}'s, which this save takes: turn only one of them into "pending"`,
        ask,
      };
    const t = takeOne(now, ask);
    if (typeof t === "string") return { ok: false, why: t, ask };
    now = t.doc;
    taken.push(t.taken);
  }
  return { ok: true, doc: now, taken };
}
