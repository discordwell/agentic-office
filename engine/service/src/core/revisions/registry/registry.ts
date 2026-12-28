// The revision registry: every pending revision of every story, keyed rev:<w:id>. A move is one revision with both
// halves, and so are a revision split in two and a table's change of its own properties with its rows' and cells'
// (read/halves.ts); elements that share one w:id otherwise are one entry that no decision may touch. revisionsOf
// reads a document alone; registryOf adds the block each revision sits in, through the anchors.
import type {
  DocState,
  OpenDocument,
  RevisionEntry,
  RevisionShape,
} from "@agentic-office/contracts";
import {
  ownStamp,
  type AnchorId,
  type PartName,
  type RevisionKey,
  type StoryScope,
  type TurnStamp,
} from "@agentic-office/types";
import { bindAnchors } from "../../anchors/bind.ts";
import { viewOf } from "../../projection/view.ts";
import type { Named, WDoc } from "../../wml/index.ts";
import { blockIndex, type BlockIndex } from "./blocks.ts";
import { splitFormats } from "./split-formats.ts";
import { piecesOf, splitInsertions } from "./split-insertions.ts";
import { typedText, walkPart, type Found, type PartProblem } from "./walk.ts";

/** An entry before anchors, with the elements it covers. */
export interface RawEntry extends Omit<RevisionEntry, "anchor"> {
  readonly part: PartName;
  readonly elements: readonly Found[];
}
export interface RawRegistry {
  readonly entries: readonly RawEntry[];
  /** Every key, an alias of a move included, to its entry. */
  readonly byKey: ReadonlyMap<RevisionKey, RawEntry>;
  /** Revision elements without a numeric w:id, which no key names, and custom XML move ranges. */
  readonly problems: readonly PartProblem[];
  readonly named: ReadonlyMap<PartName, Named>;
}
export interface Registry {
  readonly entries: readonly RevisionEntry[];
  readonly byKey: ReadonlyMap<RevisionKey, RevisionEntry>;
  readonly raw: RawRegistry;
  /** The shape problems no entry carries, by the block they sit in (null: no block shows them). */
  readonly problems: readonly { readonly anchor: AnchorId | null; readonly shape: RevisionShape }[];
}

const keyOf = (f: Found): RevisionKey => `rev:${f.id}` as RevisionKey;

function moveGroups(found: readonly Found[]): { moves: Found[][]; rest: Found[] } {
  const byName = new Map<string, Found[]>();
  const rest: Found[] = [];
  for (const f of found) {
    if (f.kind !== "move" || f.shape === "malformed_markup") rest.push(f);
    else if (f.moveName === null) {
      if (f.shape === null) f.shape = "move_unpaired";
      rest.push(f);
    } else byName.set(f.moveName, [...(byName.get(f.moveName) ?? []), f]);
  }
  const moves = [...byName.values()];
  for (const m of moves) {
    const sides = new Set(m.map((f) => f.name === "w:moveFrom"));
    if (sides.size < 2) for (const f of m) if (f.shape === null) f.shape = "move_unpaired";
  }
  return { moves, rest };
}

function entryOf(
  scope: StoryScope,
  elements: readonly Found[],
  keyEl: (el: number) => RevisionKey | null,
): RawEntry {
  const once = elements.filter((f) => !f.again);
  const first = (once[0] ?? elements[0]) as Found;
  const keys = [...new Set([first, ...elements].map(keyOf))];
  const moved = once.filter((f) => f.name === "w:moveFrom");
  return {
    key: keys[0] as RevisionKey,
    kind: first.kind,
    author: first.author,
    date: first.date,
    story: scope,
    within: first.within < 0 ? null : keyEl(first.within),
    // Every element's: an insertion split in two around another author's words keeps its whole text.
    text: (first.kind === "move" ? moved : once).map((f) => f.text).join(""),
    also: keys.slice(1),
    shape:
      elements.find((f) => f.shape !== null)?.shape ??
      (new Set(once.map(keyOf)).size < once.length && !oneRevision(once) ? "duplicate_id" : null),
    part: first.part,
    elements,
  };
}

const INSERTING = new Set([
  "insertion",
  "para_mark_insertion",
  "row_insertion",
  "cell_insertion",
  "numbering",
]);
const DELETING = new Set(["deletion", "para_mark_deletion", "row_deletion", "cell_deletion"]);
const direction = (f: Found): string =>
  INSERTING.has(f.kind) ? "in" : DELETING.has(f.kind) ? "out" : `prop:${f.el}`;

/**
 * Elements that share a w:id are one revision when they agree on author, date and direction and sit in one paragraph,
 * as a deleted paragraph's mark and its runs may be written; any other sharing is the duplicate_id shape.
 */
function oneRevision(elements: readonly Found[]): boolean {
  const [first, ...rest] = elements;
  if (first === undefined) return true;
  return rest.every(
    (f) =>
      f.author === first.author &&
      f.date === first.date &&
      f.para === first.para &&
      first.para >= 0 &&
      direction(f) === direction(first),
  );
}

function storyEntries(scope: StoryScope, found: readonly Found[]): RawEntry[] {
  const keyed = found.filter((f) => f.shape !== "malformed_markup" || /^-?\d+$/u.test(f.id));
  const { moves, rest } = moveGroups(keyed);
  const byId = new Map<string, Found[]>();
  for (const f of rest) byId.set(f.change, [...(byId.get(f.change) ?? []), f]);
  const groups = [...moves, ...byId.values()].sort((a, b) => (a[0]?.el ?? 0) - (b[0]?.el ?? 0));
  const keyByEl = new Map<number, RevisionKey>();
  for (const g of groups) for (const f of g) keyByEl.set(f.el, keyOf(g[0] as Found));
  return groups.map((g) => entryOf(scope, g, (el) => keyByEl.get(el) ?? null));
}

/** One key on two entries, in one part or across parts: each takes the duplicate_id shape. */
function markDuplicates(entries: RawEntry[]): RawEntry[] {
  const count = new Map<RevisionKey, number>();
  for (const e of entries)
    for (const k of [e.key, ...e.also]) count.set(k, (count.get(k) ?? 0) + 1);
  return entries.map((e) =>
    [e.key, ...e.also].some((k) => (count.get(k) ?? 0) > 1) ? { ...e, shape: "duplicate_id" } : e,
  );
}

const rawCache = new WeakMap<WDoc, RawRegistry>();

/** Every revision of every story, without anchors. Cached per document, which is a value. */
export function revisionsOf(doc: OpenDocument): RawRegistry {
  return revisionsIn(viewOf(doc).wdoc);
}

/** revisionsOf, for a document already read. */
export function revisionsIn(wdoc: WDoc): RawRegistry {
  const hit = rawCache.get(wdoc);
  if (hit !== undefined) return hit;
  const all: RawEntry[] = [];
  const problems: PartProblem[] = [];
  const named = new Map<PartName, Named>();
  wdoc.stories.forEach((story) => {
    const n = story.named;
    if (named.has(story.part)) return;
    named.set(story.part, n);
    const walked = walkPart(n, story.part);
    problems.push(...walked.problems);
    for (const f of walked.found)
      if (!/^-?\d+$/u.test(f.id))
        problems.push({ part: f.part, at: f.el, shape: "malformed_markup" });
    all.push(
      ...storyEntries(
        story.scope,
        walked.found.filter((f) => /^-?\d+$/u.test(f.id)),
      ),
    );
  });
  const entries = markDuplicates(all);
  const byKey = new Map<RevisionKey, RawEntry>();
  for (const e of entries) for (const k of [e.key, ...e.also]) if (!byKey.has(k)) byKey.set(k, e);
  const out: RawRegistry = { entries, byKey, problems, named };
  rawCache.set(wdoc, out);
  return out;
}

const cache = new WeakMap<OpenDocument, WeakMap<object, Registry>>();

/** The registry with the block of each revision. Throws AnchorMapMismatch when the anchors do not fit. */
export function registryOf(state: DocState): Registry {
  const hit = cache.get(state.doc)?.get(state.anchors);
  if (hit !== undefined) return hit;
  const raw = revisionsOf(state.doc);
  const index: BlockIndex = blockIndex(bindAnchors(viewOf(state.doc), state.anchors));
  const problems = raw.problems.map((p) => ({
    anchor: index.anchorAt(p.part, p.at),
    shape: p.shape,
  }));
  const shapeAt = new Map<AnchorId | null, RevisionShape>();
  for (const p of problems) if (!shapeAt.has(p.anchor)) shapeAt.set(p.anchor, p.shape);
  const entries = raw.entries.map((e): RevisionEntry => {
    const { part: _part, elements, ...rest } = e;
    const anchor = index.anchorAt(e.part, elements[0]?.el ?? -1);
    return { ...rest, anchor, shape: e.shape ?? shapeAt.get(anchor) ?? null };
  });
  const byKey = new Map<RevisionKey, RevisionEntry>();
  for (const e of entries) for (const k of [e.key, ...e.also]) if (!byKey.has(k)) byKey.set(k, e);
  const out: Registry = { entries, byKey, raw, problems };
  const byMap = cache.get(state.doc) ?? new WeakMap<object, Registry>();
  byMap.set(state.anchors, out);
  cache.set(state.doc, byMap);
  return out;
}

/** What a change inserts or removes, a mark in the place of what each field in it shows. */
const typedIn = (r: RawEntry, { named }: RawRegistry): string => {
  const n = named.get(r.part);
  return n === undefined ? r.text : r.elements.map((f) => typedText(n, f)).join("");
};

/**
 * Whether `later` of `next` is the pending change `r` of `base` as it was: of the same kind, author, date and text. A
 * number that a field in it shows is worked out, so another one is no other change.
 */
const sameChange = (r: RawEntry, base: RawRegistry, later: RawEntry | undefined, next: RawRegistry): boolean =>
  later !== undefined &&
  later.kind === r.kind &&
  later.author === r.author &&
  later.date === r.date &&
  (later.text === r.text || (r.text !== "" && typedIn(later, next) === typedIn(r, base)));

/**
 * Whether `next` holds the pending change `r` of `base` as it was, or in the pieces an edit split it into. A piece of a format change on words the turn's own
 * author typed goes with those words, while another piece of the change stays.
 */
export function stillAs(r: RawEntry, base: RawRegistry, next: RawRegistry, stamp: TurnStamp): boolean {
  if (sameChange(r, base, next.byKey.get(r.key), next)) return true;
  const pieces = r.kind === "insertion" ? piecesOf(r, base, next) : [];
  if (pieces.length > 1 && pieces.map((e) => typedIn(e, next)).join("") === typedIn(r, base)) return pieces.every((e) => e.author === r.author && e.date === r.date);
  const typed = r.kind === "format" && r.within !== null ? base.byKey.get(r.within) : undefined;
  return (
    typed !== undefined &&
    ownStamp(stamp, typed.author, typed.date) &&
    next.entries.some((x) => sameChange(r, base, x, next))
  );
}

/**
 * The revisions of `draft` that `base` lacks, but the pieces of one it holds: what a turn wrote. `stamp`: the turn's,
 * which tells a piece of another author's change by its author, on words typed among theirs too.
 */
export function newRevisions(
  base: OpenDocument,
  draft: OpenDocument,
  stamp?: TurnStamp,
): RawEntry[] {
  const [was, now] = [revisionsOf(base), revisionsOf(draft)];
  const fresh = now.entries.filter((e) => ![e.key, ...e.also].some((k) => was.byKey.has(k)));
  if (!fresh.some((e) => e.kind === "format" || e.kind === "insertion")) return fresh;
  const others = (e: RawEntry): boolean =>
    stamp !== undefined && !ownStamp(stamp, e.author, e.date);
  const pieces = new Set([...splitFormats(was, now, others), ...splitInsertions(was, now)]);
  return fresh.filter((e) => !pieces.has(e.key));
}
