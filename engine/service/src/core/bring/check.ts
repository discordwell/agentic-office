// The bring's own check, made with ao's review (revisions/write/review.ts) and compare (core/compare), not with the
// bring's code: rejecting every revision it brought gives the file, in the accepted view and with every revision
// rejected, and the file's comments keep their words; for each copy, rejecting the other copies' brought revisions
// gives that copy's accepted text in each paragraph the receipt names nothing in for it, and each comment it brought
// quotes what it quotes in the copy. The first failure is returned in a person's words, with no revision id or shape
// name in them; null when it holds.
import type { DocState, OpenDocument, RevisionKind } from "@agentic-office/contracts";
import type { RevisionKey } from "@agentic-office/types";
import { counter } from "../anchors/counter.ts";
import { mintInitialAnchors } from "../anchors/index.ts";
import { compareDocs } from "../compare/compare.ts";
import { commentText } from "../projection/blocks.ts";
import { viewOf } from "../projection/view.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { decideRevisions } from "../revisions/write/review.ts";
import { readDocument } from "../wml/index.ts";
import { isDeletion, isInsertion, isResult, type Atom } from "./atoms.ts";
import { bodyOf, rejectedKeys, type Body, type Group } from "./blocks.ts";
import type { Brought } from "./comments.ts";
import { firstWords } from "./pair.ts";
import { rowsAgree } from "./rows.ts";

export interface CheckInput {
  /** The w:id of each revision element the bring wrote, to the copy it came from. */
  readonly ids: ReadonlyMap<number, number>;
  /** Per copy: the file's unit index to the copy's. */
  readonly pairs: readonly ReadonlyMap<number, number>[];
  /** "copy:unit" of each unit a receipt line names for that copy. */
  readonly excused: ReadonlySet<string>;
  /** The new ids of brought comments whose range takes in a kept word beside the words it quotes (widen.ts). */
  readonly widened: ReadonlySet<string>;
  readonly comments: readonly Brought[];
}

const state = (doc: OpenDocument): DocState => ({
  doc,
  anchors: mintInitialAnchors(doc, counter()),
});

/** The revisions of `doc` whose copy `keep` does not hold: those of the bring when `keep` is null. */
function keysOf(
  doc: OpenDocument,
  ids: ReadonlyMap<number, number>,
  keep: (owner: number | undefined) => boolean,
): RevisionKey[] {
  return revisionsOf(doc).entries.flatMap((e) =>
    keep(ids.get(Number(e.key.slice(4)))) ? [e.key] : [],
  );
}

const KIND_WORDS: Partial<Record<RevisionKind, string>> = {
  insertion: "insertion",
  deletion: "deletion",
  para_mark_insertion: "new paragraph",
  para_mark_deletion: "joined paragraph",
  move: "move",
  row_insertion: "new row",
  row_deletion: "deleted row",
};

/** The document with these revisions decided by ao's review, or why it cannot decide one, in words. */
export function decidedAs(
  doc: OpenDocument,
  keys: readonly RevisionKey[],
  choice: "accept" | "reject",
): OpenDocument | string {
  if (keys.length === 0) return doc;
  const d = decideRevisions(state(doc), keys, choice);
  if (d.ok) return d.state.doc;
  const e = revisionsOf(doc).byKey.get(d.key);
  const words = e === undefined || e.text === "" ? "" : ` "${firstWords(e.text)}"`;
  return `ao's review cannot ${choice} ${e?.author || "an unnamed author"}'s ${KIND_WORDS[e?.kind ?? "format"] ?? "change"}${words}, as it is marked in a way ao does not decide`;
}

const rejected = (doc: OpenDocument, keys: readonly RevisionKey[]): OpenDocument | string =>
  decidedAs(doc, keys, "reject");

/** True when compare finds no change between the two but in the comments' own text, which no revision holds. */
export function same(a: OpenDocument, b: OpenDocument): boolean {
  const r = compareDocs({ doc: a, anchors: null }, { doc: b, anchors: null });
  return r.ok && r.list.changes.every((c) => c.scope === "cmt");
}

/** Each comment's quote, by id. */
function quotes(doc: OpenDocument): Map<string, string> {
  const out = new Map<string, string>();
  for (const s of viewOf(doc).stories)
    for (const b of s.blocks)
      if (b.body.k === "text") for (const c of b.body.comments) out.set(c.id, c.quote);
  return out;
}

/** A group as Accept All leaves it: its words, a paragraph's end where its mark stays, and a joined last mark. */
export function accepted(g: Group): string {
  // A field's result is Word's to work out again: a copy may hold it anew (atoms.ts isResult).
  const words = g.atoms
    .filter((a: Atom) => !a.chain.some(isDeletion) && !(isResult(a) && !a.chain.some(isInsertion)))
    .map((a) =>
      a.k === "char" ? (a.code ? "" : a.ch) : a.k === "item" ? a.key : a.k === "split" ? "¶" : "",
    )
    .join("");
  const mark = g.paras.at(-1)?.mark?.kind;
  return mark === "del" || mark === "moveFrom" ? `${words}⏎` : words;
}

/** A group's characters as it reads, every pending change accepted: what its folder line shows. */
export const readsAs = (g: Group): string =>
  g.atoms
    .map((a) => (a.k === "char" && !a.code && !a.chain.some(isDeletion) ? a.ch : ""))
    .join("");

function fileAgain(
  file: OpenDocument,
  merged: OpenDocument,
  ids: ReadonlyMap<number, number>,
): string | null {
  const m0 = rejected(
    merged,
    keysOf(merged, ids, (o) => o !== undefined),
  );
  if (typeof m0 === "string") return m0;
  if (!same(m0, file)) return "rejecting every change it brought does not give the file back";
  const all = (doc: OpenDocument) =>
    rejected(
      doc,
      keysOf(doc, new Map(), () => true),
    );
  const [a, b] = [all(m0), all(file)];
  if (typeof a === "string") return a;
  if (typeof b === "string") return b;
  if (!same(a, b)) return "with every change rejected, the file and the result differ";
  const was = quotes(file);
  const now = quotes(m0);
  for (const [id, quote] of was)
    if (now.get(id) !== quote)
      return `the file's comment "${firstWords(commentText(readDocument(file), id))}" would no longer quote "${quote}"`;
  return null;
}

function copyAgain(
  k: number,
  copy: Body,
  mine: Body,
  input: CheckInput,
  copyDoc: OpenDocument,
  mineDoc: OpenDocument,
  file: Body,
): string | null {
  const pairs = input.pairs[k] ?? new Map<number, number>();
  for (const u of file.units) {
    const at = mine.units[u.index];
    const cu = copy.units[pairs.get(u.index) ?? -1];
    if (
      (u.cls === "row" || u.cls === "table") &&
      at !== undefined &&
      cu?.cls === u.cls &&
      !input.excused.has(`${k}:${u.index}`)
    )
      if (!rowsAgree(mine, at, copy, cu))
        return `${copy.name}'s row changes alone do not give its rows at "${u.text.slice(0, 40)}"`;
    if (u.cls !== "text" || at?.group == null || u.group === null) continue;
    if (rejectedKeys(at.group.atoms).join("\u0000") !== rejectedKeys(u.group.atoms).join("\u0000"))
      return `rejecting the other copies' changes does not give the file's words in "${u.text.slice(0, 40)}"`;
    const c = copy.units[pairs.get(u.index) ?? -1];
    if (c?.group == null || input.excused.has(`${k}:${u.index}`)) continue;
    if (accepted(at.group) !== accepted(c.group))
      return `${copy.name}'s changes alone do not give its words in "${u.text.slice(0, 40)}": "${accepted(at.group).slice(0, 60)}" for "${accepted(c.group).slice(0, 60)}"`;
  }
  const theirs = quotes(copyDoc);
  const ours = quotes(mineDoc);
  const excusedText = file.units
    .filter((u) => input.excused.has(`${k}:${u.index}`))
    .map((u) => copy.units[pairs.get(u.index) ?? -1]?.group)
    .flatMap((g) => (g == null ? [] : [accepted(g)]));
  for (const b of input.comments) {
    if (b.copy !== k) continue;
    const q = theirs.get(b.from.id) ?? "";
    const mine = ours.get(b.id) ?? "";
    const holds = input.widened.has(b.id) ? mine.includes(q) : mine === q;
    if (!holds && !excusedText.some((t) => t.includes(q)))
      return `the comment "${b.text.slice(0, 40)}" does not quote "${q}" as in ${copy.name}`;
  }
  return null;
}

/** Why the merged file is not right, or null. `copies` in the order given. */
export function checked(
  file: OpenDocument,
  merged: OpenDocument,
  copies: readonly { readonly name: string; readonly doc: OpenDocument }[],
  input: CheckInput,
): string | null {
  const back = fileAgain(file, merged, input.ids);
  if (back !== null) return back;
  const fileBody = bodyOf("file", file, "f");
  for (const [k, c] of copies.entries()) {
    const mine = rejected(
      merged,
      keysOf(merged, input.ids, (o) => o !== undefined && o !== k),
    );
    if (typeof mine === "string") return mine;
    const problem = copyAgain(
      k,
      bodyOf(c.name, c.doc, `c${k}`),
      bodyOf("mine", mine, "m"),
      input,
      c.doc,
      mine,
      fileBody,
    );
    if (problem !== null) return problem;
  }
  return null;
}
