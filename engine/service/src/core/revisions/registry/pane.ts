// A turn's tracked changes as Word's review pane lists them: new insertions, or new deletions, of one author and
// date that touch are one change. Touching means nothing lies between them in reading order but run boundaries,
// markers that hold no text (comment ranges, bookmarks, proofing marks), comment reference runs, or a paragraph mark
// the same change takes. Any other revision counts once, as the registry keys it.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName, RevisionKey } from "@agentic-office/types";
import type { WDoc } from "../../wml/index.ts";
import { attr, child, children, type Named } from "../../wml/names.ts";
import { viewOf } from "../../projection/view.ts";
import { referenceRun } from "../read/halves.ts";
import { newRevisions, revisionsIn, revisionsOf, type RawEntry } from "./registry.ts";

const keyOf = (f: { readonly change: string }): RevisionKey => `rev:${f.change}` as RevisionKey;

const GROUPED = new Set(["insertion", "deletion", "para_mark_insertion", "para_mark_deletion"]);
/** Elements that hold no text a reader sees, or only properties. */
const SKIPPED = new Set([
  "w:commentRangeStart",
  "w:commentRangeEnd",
  "w:bookmarkStart",
  "w:bookmarkEnd",
  "w:proofErr",
  "w:pPr",
  "w:rPr",
  "w:trPr",
  "w:tcPr",
  "w:tblPr",
  "w:tblPrEx",
  "w:tblGrid",
  "w:sectPr",
  "w:sdtPr",
  "w:sdtEndPr",
  "w:customXmlPr",
  "w:smartTagPr",
]);
/** Elements read through: what they hold stays in the line around them. Another revision is read through too. */
const THROUGH = new Set([
  "w:hyperlink",
  "w:smartTag",
  "w:sdt",
  "w:sdtContent",
  "w:customXml",
  "w:fldSimple",
  "w:dir",
  "w:bdo",
  "w:ins",
  "w:del",
  "w:moveFrom",
  "w:moveTo",
]);

interface Walk {
  readonly n: Named;
  /** Each grouped new revision element of the part, to its entry. */
  readonly rev: ReadonlyMap<number, number>;
  /** Those elements, in order, and how many of them the walk is past. */
  readonly ahead: { readonly at: readonly number[]; past: number };
  readonly join: (a: number, b: number) => void;
  last: { readonly entry: number; readonly key: string } | null;
}

function touch(w: Walk, el: number, entry: number): void {
  const key = [w.n.name[el], attr(w.n, el, "w", "author"), attr(w.n, el, "w", "date")].join(
    "\u0000",
  );
  if (w.last?.key === key) w.join(w.last.entry, entry);
  w.last = { entry, key };
}

/** A paragraph's mark, read after its text: its own new revision continues a change, anything else ends one. */
function mark(w: Walk, p: number): void {
  const pPr = child(w.n, p, "w:pPr");
  const rPr = pPr < 0 ? -1 : child(w.n, pPr, "w:rPr");
  const marks = rPr < 0 ? [] : children(w.n, rPr).filter((c) => w.rev.has(c));
  if (marks.length === 0) w.last = null;
  for (const m of marks) touch(w, m, w.rev.get(m) ?? -1);
}

/** Whether one of the revision elements stands at `el` or in it. */
function holdsOne({ n, ahead }: Walk, el: number): boolean {
  while ((ahead.at[ahead.past] ?? n.t.count) < el) ahead.past++;
  return (ahead.at[ahead.past] ?? n.t.count) <= (n.t.pair[el] ?? el);
}

function walk(w: Walk, el: number): void {
  for (const c of children(w.n, el)) {
    const name = w.n.name[c] ?? "";
    // One without any only ends a change, as each paragraph does.
    if (!holdsOne(w, c) && (w.last === null || name === "w:p")) {
      w.last = null;
      continue;
    }
    const entry = w.rev.get(c);
    if (entry !== undefined) touch(w, c, entry);
    else if (name === "w:p") {
      walk(w, c);
      mark(w, c);
    } else if (SKIPPED.has(name) || referenceRun(w.n, c)) continue;
    else if (THROUGH.has(name)) walk(w, c);
    else {
      // Text, a table or a picture ends the change before it, and what it holds is read on its own.
      walk({ ...w, last: null }, c);
      w.last = null;
    }
  }
}

/** Each entry's index to the first entry of its tracked change: `entries` are one turn's, the rest are read through. */
function changesOf(named: ReadonlyMap<PartName, Named>, entries: readonly RawEntry[]): number[] {
  const root = entries.map((_, i) => i);
  const find = (i: number): number => {
    let r = i;
    while (root[r] !== r) r = root[r] ?? r;
    return r;
  };
  const join = (a: number, b: number): void => void (root[find(b)] = find(a));
  const byPart = new Map<PartName, Map<number, number>>();
  entries.forEach((e, i) => {
    const rev = byPart.get(e.part) ?? new Map<number, number>();
    for (const f of e.elements) if (GROUPED.has(f.kind)) rev.set(f.el, i);
    if (rev.size > 0) byPart.set(e.part, rev);
  });
  for (const [part, rev] of byPart) {
    const n = named.get(part);
    if (n === undefined) continue;
    const top = n.name.findIndex((x, i) => x !== "" && (n.t.parent[i] ?? -1) === -1);
    walk({ n, rev, ahead: { at: [...rev.keys()].sort((a, b) => a - b), past: 0 }, join, last: null }, top);
  }
  return entries.map((_, i) => find(i));
}

/** How many tracked changes `draft` adds to `base`, as Word's review pane lists them. */
export function paneCount(base: OpenDocument, draft: OpenDocument): number {
  return new Set(changesOf(revisionsOf(draft).named, newRevisions(base, draft))).size;
}

const changeCache = new WeakMap<WDoc, ReadonlyMap<RevisionKey, RevisionKey>>();

/** Each pending revision's key to the key of the first revision of its tracked change; one author's turn at a time. */
export function paneChanges(wdoc: WDoc): ReadonlyMap<RevisionKey, RevisionKey> {
  const hit = changeCache.get(wdoc);
  if (hit !== undefined) return hit;
  const raw = revisionsIn(wdoc);
  const turns = Map.groupBy(raw.entries, (e) => `${e.author}\u0000${e.date}`);
  const out = new Map<RevisionKey, RevisionKey>();
  for (const entries of turns.values()) {
    const roots = changesOf(raw.named, entries);
    entries.forEach((e, i) => {
      const first = entries[roots[i] ?? i]?.key ?? e.key;
      for (const k of [e.key, ...e.also]) out.set(k, first);
    });
  }
  changeCache.set(wdoc, out);
  return out;
}

const halvesCache = new WeakMap<WDoc, ReadonlyMap<RevisionKey, RevisionKey | null>>();

/**
 * The keys of a move's parts that no line lists: Word's pane shows a move once, so it is listed once, at its moved
 * words where they land, and a decision of that line decides the whole move, which the registry keeps one entry. Each
 * to the key of the line whose words it goes on, where a later change stands between the moved words; null for others.
 */
export function moveParts(wdoc: WDoc): ReadonlyMap<RevisionKey, RevisionKey | null> {
  const hit = halvesCache.get(wdoc);
  if (hit !== undefined) return hit;
  const out = new Map<RevisionKey, RevisionKey | null>();
  for (const e of revisionsIn(wdoc).entries) {
    if (e.kind !== "move" || e.also.length === 0) continue;
    const to = e.elements.filter((f) => f.name === "w:moveTo");
    const shown = to.find((f) => f.text !== "") ?? to[0];
    // A line's key is its change's (projection/present.ts): a half's names its first half.
    const keep = shown === undefined ? e.key : keyOf(shown);
    for (const k of [e.key, ...e.also]) if (k !== keep) out.set(k, null);
    for (const f of to)
      if (f.para === shown?.para && f.text !== "" && keyOf(f) !== keep) out.set(keyOf(f), keep);
  }
  halvesCache.set(wdoc, out);
  return out;
}

/** How many tracked changes of `author` the document holds pending, counted as paneCount counts a turn's. */
export function pendingChanges(doc: OpenDocument, author: string): number {
  const { wdoc } = viewOf(doc);
  const changes = paneChanges(wdoc);
  const mine = revisionsIn(wdoc).entries.filter((e) => e.author === author);
  return new Set(mine.map((e) => changes.get(e.key) ?? e.key)).size;
}
