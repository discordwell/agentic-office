// A comment ao set aside a change in, turned into that change: the side of a clash ao bring set aside, or a pending
// change the folder made a comment (aside.ts), chosen later. Only a comment whose key the set-aside part holds is one,
// whatever another comment's words say; where another tool dropped that part, a comment of the save's own author in
// those words is taken too, dated as the comment. It reads `Wib Marl suggested: replace "X" with "Y"` (or delete, or
// insert after or before); every other author's pending change inside its range is rejected and every other comment
// ao set aside that says a change of words in it goes (the other sides; one a person resolved or edited is hers, and
// stays), X in the range is then struck and Y typed after it,
// tracked under the reviewer's name and own date ("pending") or written directly ("accept"), and the comment goes.
// Checked as the bring is: rejecting what it wrote gives the file with those changes rejected, and accepting it gives
// that file's words with X read as Y.
import type { OpenDocument, RevisionKind } from "@agentic-office/contracts";
import type { RevisionKey } from "@agentic-office/types";
import { commentPartEdits } from "../comments/parts.ts";
import { replaceParts } from "../opc/index.ts";
import { asideDate, commentText, madeHers } from "../projection/blocks.ts";
import { viewOf } from "../projection/view.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { maxPackageId } from "../revisions/write/ids.ts";
import { readDocument, type CommentInfo, type WDoc } from "../wml/index.ts";
import { spliceXml } from "../xml/index.ts";
import { isDeletion, isInsertion, type Atom, type Wrap } from "./atoms.ts";
import { bodyOf, type Group } from "./blocks.ts";
import { accepted, decidedAs, readsAs, same } from "./check.ts";
import { readAside, withAside } from "./aside.ts";
import { Writer } from "./emit.ts";
import { firstWords } from "./pair.ts";
import { asideIn } from "./set-asides.ts";

export interface TakeAsk {
  /** The comment's number in its folder (threadsOf), which tells it from one that reads alike. */
  readonly n: string;
  /** The comment's author, as its ↳ line reads best. */
  readonly author: string;
  /** Every author its ↳ line can be read as naming, `author` first: the comment is the first's that reads `text`. */
  readonly authors: readonly string[];
  /** The comment's words, as its ↳ line shows them. */
  readonly text: string;
  readonly mode: "pending" | "accept";
}

export interface Taken {
  readonly ask: TakeAsk;
  /** The change's author: the reviewer the comment names. */
  readonly author: string;
  readonly date: string;
  readonly deleted: string;
  readonly inserted: string;
  /** For an insertion alone: the words it goes after, or before. */
  readonly beside?: { readonly words: string; readonly before: boolean };
  /** The first words of its paragraph as it reads before the take, every pending change accepted. */
  readonly where: string;
  /** Other comments ao set aside that said a change of its words, gone: their words. */
  readonly dropped: readonly string[];
  /** Other comments ao set aside on its words that a person made hers, kept: their words, and how she did. */
  readonly kept: readonly { readonly text: string; readonly why: "resolved" | "edited" }[];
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
 * Other comments ao set aside, with no replies, that sit on words of atoms s to e of `g`: the other sides, which the
 * take deletes, but for those a person resolved or edited, which are hers and stay. A comment the set-aside part keeps
 * no entry for stays, whatever its words.
 */
function othersOn(
  g: Group,
  s: number,
  e: number,
  wdoc: WDoc,
  c: CommentInfo,
): { readonly dropped: CommentInfo[]; readonly kept: Taken["kept"] } {
  const all = [...wdoc.comments.values()];
  const on = all.filter((x) => {
    if (x.id === c.id || x.aside === null || x.replyTo !== null) return false;
    if (all.some((y) => y.replyTo === x.id)) return false;
    const xs = g.atoms.findIndex(markOf(x.id, "start"));
    const xe = g.atoms.findIndex(markOf(x.id, "end"));
    return xs >= 0 && xe > xs && xs < e && s < xe;
  });
  const dropped = on.filter((x) => asideIn(wdoc, x) !== null);
  const kept = on.flatMap((x) => {
    const why = madeHers(wdoc, x);
    return why === null ? [] : [{ text: commentText(wdoc, x.id), why }];
  });
  return { dropped, kept };
}

/**
 * The date a comment's change is taken under: the reviewer's own its set-aside entry keeps; for a comment of the save's
 * author (`session`) with no entry, one ao set aside before another tool dropped the part, the comment's own date, as
 * the file keeps no other; null for any other comment.
 */
function takenDate(wdoc: WDoc, c: CommentInfo, session: string): string | null {
  const lost = c.aside === null && !c.resolved && c.author === session;
  return asideDate(wdoc, c) ?? (lost ? c.date : null);
}

function takeOne(
  doc: OpenDocument,
  ask: TakeAsk,
  named: string | undefined,
  session: string,
): { doc: OpenDocument; taken: Taken; dropped: readonly string[] } | string {
  const wdoc = readDocument(doc);
  const all = [...wdoc.comments.values()];
  const of = (author: string) =>
    all.filter((c) => c.author === author && c.replyTo === null && commentText(wdoc, c.id) === ask.text);
  const mine = ask.authors.map(of).find((m) => m.length > 0) ?? [];
  const c = mine.length > 1 ? mine.find((x) => x.id === named) : mine[0];
  if (c === undefined) return `no comment of ${ask.author} reads "${firstWords(ask.text)}"`;
  const date = takenDate(wdoc, c, session);
  const read = date === null ? null : readAside(ask.text, c.aside?.reviewer ?? null);
  if (date === null || read === null) {
    const why =
      madeHers(wdoc, c) === "edited"
        ? "was edited after ao set it aside, so it is a person's own and"
        : "does not say a change ao set aside, so it";
    return `the comment "${firstWords(ask.text)}" ${why} does not turn into one: turn this line back into "comment", and write any change it asks in the line it is under`;
  }
  if (all.some((x) => x.replyTo === c.id))
    return `${c.author}'s comment "${firstWords(ask.text)}" has replies: resolve or delete them first, or write the change yourself`;
  const [change, author] = [read.said, read.reviewer];
  const range = rangeOf(doc, c.id);
  if (range === null)
    return `${c.author}'s comment "${firstWords(ask.text)}" does not sit on the words of one paragraph`;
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
  if (again === null) return `rejecting the changes on its words took ${c.author}'s comment away`;
  const { g, s, e } = again;
  const words = g.atoms.map((a, i) => ({ a, i })).filter(({ a, i }) => i > s && i < e && kept(a));
  const text = words.map(({ a }) => (a.k === "char" && !a.code ? a.ch : "\u0000")).join("");
  // The words it deletes, or for an insertion alone the words it goes beside.
  const found = change.beside?.words ?? change.deleted;
  const at = text.indexOf(found);
  if (at < 0 || text.indexOf(found, at + 1) >= 0)
    return `the words under ${c.author}'s comment no longer read "${firstWords(found)}" once: write the change yourself, with --author`;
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
  const { dropped: others, kept: hers } = othersOn(g, s, e, w1, c);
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
  const durable = [c, ...others].flatMap((x) => (x.aside === null ? [] : [x.aside.key]));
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
    dropped: others.map((x) => x.id),
    taken: {
      ask,
      author,
      date,
      deleted: change.deleted,
      inserted: change.inserted,
      ...(change.beside === undefined ? {} : { beside: change.beside }),
      where: firstWords(readsAs(g)),
      dropped: others.map((x) => commentText(w1, x.id)),
      kept: hers,
      rejected: entries.map((e) => ({ author: e.author, kind: e.kind, text: e.text })),
    },
  };
}

/** The first comment of each thread in reading order, by its id: the first is #1 in the document's folder. */
export function threadsOf(doc: OpenDocument): string[] {
  const { stories, wdoc } = viewOf(doc);
  return stories
    .flatMap((s) => s.blocks.flatMap((b) => (b.body.k === "text" ? b.body.comments : [])))
    .flatMap(({ id }) => (wdoc.comments.get(id)?.replyTo === null ? [id] : []));
}

/**
 * Each comment asked for turned into its change, in order; the first that cannot be is why nothing is, as is one that
 * says a change of an earlier one's words (another side of the same words). `session`: the save's author. `threads`:
 * threadsOf the file the asks' folder shows.
 */
export function takeComments(
  doc: OpenDocument,
  asks: readonly TakeAsk[],
  session: string,
  threads: readonly string[],
): TakeOutcome {
  let now = doc;
  const taken: Taken[] = [];
  /** The comments a take deleted, by id: the author of that take's change. */
  const dropped = new Map<string, string>();
  for (const ask of asks) {
    const id = threads[Number(ask.n) - 1];
    const by = id === undefined ? undefined : dropped.get(id);
    if (by !== undefined)
      return {
        ok: false,
        why: `the comment "${firstWords(ask.text)}" says a change of the same words as ${by}'s, which this save takes: turn only one of them into "pending"`,
        ask,
      };
    const t = takeOne(now, ask, id, session);
    if (typeof t === "string") return { ok: false, why: t, ask };
    now = t.doc;
    taken.push(t.taken);
    for (const gone of t.dropped) dropped.set(gone, t.taken.author);
  }
  return { ok: true, doc: now, taken };
}
