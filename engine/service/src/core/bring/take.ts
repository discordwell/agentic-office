// A comment that says a change, turned into that change under the comment's own author and date: the side of a clash
// ao bring left in a comment (clash.ts), chosen later. The comment reads `Replace "X" with "Y"` or `Delete "X"`; every
// other author's pending change inside its range is rejected (they change the same words), X in the range is then
// struck and Y typed after it, tracked under the comment's author and date ("pending") or written directly
// ("accept"), and the comment goes. Checked as the bring is: rejecting what it wrote gives the file with those changes
// rejected, and accepting it gives that file's words with X read as Y.
import type { OpenDocument, RevisionKind } from "@agentic-office/contracts";
import type { RevisionKey } from "@agentic-office/types";
import { commentPartEdits } from "../comments/parts.ts";
import { replaceParts } from "../opc/index.ts";
import { commentText } from "../projection/blocks.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { maxPackageId } from "../revisions/write/ids.ts";
import { readDocument } from "../wml/index.ts";
import { spliceXml } from "../xml/index.ts";
import { isDeletion, isInsertion, type Atom, type Wrap } from "./atoms.ts";
import { bodyOf, type Group } from "./blocks.ts";
import { accepted, decidedAs, same } from "./check.ts";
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
  readonly date: string;
  readonly deleted: string;
  readonly inserted: string;
  /** The first words of its paragraph. */
  readonly where: string;
  /** Other authors' pending changes inside the comment's range, rejected. */
  readonly rejected: readonly {
    readonly author: string;
    readonly kind: RevisionKind;
    readonly text: string;
  }[];
}

export type TakeOutcome =
  | { readonly ok: true; readonly doc: OpenDocument; readonly taken: readonly Taken[] }
  | { readonly ok: false; readonly why: string };

/** A change a comment says: words it deletes and types, and for an insertion alone the words it goes after or before. */
interface Said {
  readonly deleted: string;
  readonly inserted: string;
  readonly beside?: { readonly words: string; readonly before: boolean };
}

/** The change a comment's words say, or null. */
export function saidChange(text: string): Said | null {
  const r = /^Replace "([\s\S]+)" with "([\s\S]+)"$/u.exec(text);
  if (r !== null) return { deleted: r[1] ?? "", inserted: r[2] ?? "" };
  const i = /^Insert "([\s\S]+)" (after|before) "([\s\S]+)"$/u.exec(text);
  if (i !== null)
    return {
      deleted: "",
      inserted: i[1] ?? "",
      beside: { words: i[3] ?? "", before: i[2] === "before" },
    };
  const d = /^Delete "([\s\S]+)"$/u.exec(text);
  return d === null ? null : { deleted: d[1] ?? "", inserted: "" };
}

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

function takeOne(doc: OpenDocument, ask: TakeAsk): { doc: OpenDocument; taken: Taken } | string {
  const change = saidChange(ask.text);
  if (change === null)
    return `the comment "${firstWords(ask.text)}" does not say a change: only one that reads Replace "..." with "...", Delete "..." or Insert "..." after "..." turns into one`;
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
      a.chain.flatMap((w) => (w.rev !== null && w.rev.author !== ask.author ? [w.rev.id] : [])),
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
    rev: { kind, author: c.author, date: c.date, id: "" },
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
  const gone = new Set(
    g.atoms.filter(
      (a) => a.k === "mark" && a.id === c.id && a.kind !== "move" && a.kind !== "other",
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
  const parts = commentPartEdits(doc1, { added: [], marked: [], gone: [c] }, [body.part]);
  const r = replaceParts(doc1, [{ part: body.part, text: main }, ...parts]);
  if (!r.ok) return "the file would not read as a Word file";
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
    doc: r.doc,
    taken: {
      ask,
      date: c.date,
      deleted: change.deleted,
      inserted: change.inserted,
      where: firstWords(
        g.atoms
          .filter(kept)
          .map((a) => (a.k === "char" ? a.ch : ""))
          .join(""),
      ),
      rejected: entries.map((e) => ({ author: e.author, kind: e.kind, text: e.text })),
    },
  };
}

/** Each comment asked for turned into its change, in order; the first that cannot be is why nothing is. */
export function takeComments(doc: OpenDocument, asks: readonly TakeAsk[]): TakeOutcome {
  let now = doc;
  const taken: Taken[] = [];
  for (const ask of asks) {
    const t = takeOne(now, ask);
    if (typeof t === "string") return { ok: false, why: t };
    now = t.doc;
    taken.push(t.taken);
  }
  return { ok: true, doc: now, taken };
}
