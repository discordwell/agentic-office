// The blocks a reader sees, by anchor, as the checks and the card compare two drafts: the accepted view's text, the
// pending revisions under each block, and its place.
import type { DocState, OpenDocument, Place } from "@agentic-office/contracts";
import { withoutAlt } from "@agentic-office/contracts/marks";
import type {
  AnchorId,
  AnchorMap,
  BlockKind,
  RevisionKey,
  StoryScope,
  TurnStamp,
} from "@agentic-office/types";
import { AnchorMapMismatch, bindAnchors, blocksOf, ByAnchor, type BoundDoc, type BoundStory } from "../anchors/bind.ts";
import { keyedNotes } from "../anchors/note-names.ts";
import { increasing } from "../compare/align.ts";
import { compareDocs } from "../compare/compare.ts";
import { keptByRun, keptInPlace, keptWith } from "../kept.ts";
import { shownText } from "../projection/box-words.ts";
import type { ViewBlock, ViewBody } from "../projection/model.ts";
import type { RawPending } from "../projection/present.ts";
import { viewOf } from "../projection/view.ts";

export interface Shown {
  readonly anchor: AnchorId;
  readonly scope: StoryScope;
  readonly kind: BlockKind;
  /** The match text, every pending change accepted. "" for a block that shows no text. */
  readonly text: string;
  readonly pending: readonly RawPending[];
  readonly place: Place;
}

/**
 * A block's pending changes: a text block's, a row's own and those listed under it, a cell's own or else its row's,
 * which a new row's cells are inserted with, and a table's rows' (`inRows`), which a new table is inserted with.
 */
function pendingOf(
  body: ViewBody,
  blocks: readonly ViewBlock[],
  inRows: readonly RawPending[],
): readonly RawPending[] {
  if (body.k === "text" || body.k === "row") return body.pending;
  if (body.k === "table") return inRows;
  if (body.k !== "cell") return [];
  if (body.pending !== null) return [body.pending];
  const row = blocks[body.row]?.body;
  return row?.k === "row" ? row.pending : [];
}

/**
 * An inline control's token as the words it holds: ⟦control "x"⟧ reads x; a check box's as a box, either state, an older
 * drop-down's as one with no entry said, and a picture's as the picture: a tick, a choice and an alt text are no
 * revisions, and honesty compares them apart (constructs.ts).
 */
export function flattenControls(shown: string): string {
  // A line without an object has none of these.
  if (!shown.includes("⟦")) return shown;
  const text = withoutAlt(shown)
    .replace(/⟦check box [☐☒]⟧/gu, "⟦check box⟧")
    .replace(/⟦field FORMDROPDOWN: "[^⟦⟧]*"⟧/gu, "⟦field FORMDROPDOWN⟧");
  let out = "";
  let at = 0;
  for (;;) {
    const open = text.indexOf('⟦control "', at);
    if (open < 0) return out + text.slice(at);
    let depth = 0;
    let end = -1;
    for (let i = open; i < text.length; i++) {
      const ch = text[i];
      if (ch === "⟦") depth++;
      else if (ch === "⟧" && --depth === 0) {
        end = i;
        break;
      }
    }
    if (end < 0 || text[end - 1] !== '"') return out + text.slice(at);
    out += text.slice(at, open) + text.slice(open + '⟦control "'.length, end - 1);
    at = end + 1;
  }
}

type ShownStories = readonly (readonly Shown[])[];

/**
 * shownStories of two drafts with each text keyed for the checks: a note token names its note alike in both, not by
 * its number or its id (anchors/note-names.ts), so a new note does not change the blocks after it; and a control token
 * reads as its words, so a declared control, which no revision records, does not read as an untracked change. Honesty
 * compares the controls themselves apart. Null when either state's anchors do not fit its document.
 */
export function keyedStories(
  before: DocState,
  after: DocState,
): readonly [ShownStories, ShownStories] | null {
  const b = bindOrNull(before);
  const a = bindOrNull(after);
  return b === null || a === null ? null : keyedBy(b, [a], () => keyedAnew(b, a));
}
/** Kept with the earlier draft: a later one that held those before it would hold every draft there was. */
const keyedBy = keptWith<readonly [ShownStories, ShownStories]>();

function keyedAnew(b: BoundDoc, a: BoundDoc): readonly [ShownStories, ShownStories] {
  const keys = keyedNotes(b, a);
  // Without a note in either, a text is keyed by itself alone.
  const alone = [b, a].every((x) => x.view.wdoc.noteNumbers.size === 0);
  const keyed = (bound: BoundDoc, key: (text: string) => string): ShownStories => {
    const out = shownOf(bound).map((s) => {
      if (alone) return [...flatBy(s, [], [], (from, to) => s.slice(from, to).map((x) => told(x, flattenControls(x.text))))].flat();
      const now = s.slice();
      for (const i of [...withTokens(s, [], [], (from, to) => tokensIn(s, from, to))].flat()) {
        const x = s[i] as Shown;
        now[i] = told(x, flattenControls(key(x.text)));
      }
      return now;
    });
    BOUND.set(out, bound);
    return out;
  };
  return [keyed(b, keys[0]), keyed(a, keys[1])];
}

const told = (x: Shown, text: string): Shown => (text === x.text ? x : { ...x, text });
const flatBy = keptByRun<readonly Shown[]>();

/** The blocks whose text holds a token, as a note's or a control's: no other text is keyed. */
const withTokens = keptInPlace<readonly number[]>();
function tokensIn(shown: readonly Shown[], from: number, to: number): number[] {
  const out: number[] = [];
  for (let i = from; i < to; i++) if (shown[i]?.text.includes("⟦") === true) out.push(i);
  return out;
}

/** Two drafts' texts keyed so that a note token names its note alike in both; as they are when anchors do not fit. */
export function noteKeys(
  before: DocState,
  after: DocState,
): readonly [(text: string) => string, (text: string) => string] {
  const [b, a] = [bindOrNull(before), bindOrNull(after)];
  return b === null || a === null ? [(t) => t, (t) => t] : keyedNotes(b, a);
}

function bindOrNull(state: DocState): BoundDoc | null {
  try {
    return bindAnchors(viewOf(state.doc), state.anchors);
  } catch (error) {
    if (error instanceof AnchorMapMismatch) return null;
    throw error;
  }
}

const SHOWN = new WeakMap<BoundDoc, ShownStories>();
/** The draft each list of its stories' blocks is of. */
const BOUND = new WeakMap<ShownStories, BoundDoc>();

function shownOf(bound: BoundDoc): ShownStories {
  const shown = SHOWN.get(bound) ?? shownIn(bound);
  SHOWN.set(bound, shown);
  BOUND.set(shown, bound);
  return shown;
}

const shownIn = (bound: BoundDoc): (readonly Shown[])[] =>
  bound.stories.map((s) => [...shownBy(s.story.blocks, [s.anchors], [], (from, to) => shownFrom(s, from, to))].flat());
const shownBy = keptByRun<readonly Shown[]>();

/** The blocks of a story from one to another, which hold their tables whole. */
function shownFrom(s: BoundStory, from: number, to: number): Shown[] {
  const blocks = s.story.blocks.slice(from, to);
  const inRows = Map.groupBy(
    blocks.flatMap((b) => (b.body.k === "row" && b.body.pending.length > 0 ? [b.body] : [])),
    (row) => row.table,
  );
  return blocks.map((b, i): Shown => {
    const body = b.body;
    return {
      anchor: s.anchors[from + i] ?? ("" as AnchorId),
      scope: b.scope,
      kind: b.kind,
      text: shownText(body),
      pending: pendingOf(body, s.story.blocks, inRows.get(from + i)?.flatMap((row) => row.pending) ?? []),
      place: b.place,
    };
  });
}

/** Each story's blocks in reading order, or null when the state's anchors do not fit its document. */
export function shownStories(state: DocState): readonly (readonly Shown[])[] | null {
  const bound = bindOrNull(state);
  return bound === null ? null : shownOf(bound);
}

/**
 * The list items and numbered headings of a draft whose computed label is another than the one an earlier draft gave
 * them, in their order, with both; none when the anchors do not fit.
 */
export function relabelled(before: DocState, after: DocState): Map<AnchorId, { readonly was: string; readonly now: string }> {
  const [had, has] = [bindOrNull(before), bindOrNull(after)];
  if (had === null || has === null) return new Map();
  const label = (b: ViewBlock | undefined): string | null => (b?.body.k === "text" ? (b.body.list?.label ?? null) : null);
  return new Map(
    blocksOf(has)
      .against(blocksOf(had))
      .flatMap(([anchor, b, a]) => {
        const [now, was] = [label(b), label(a)];
        return now !== null && was !== null && now !== was ? [[anchor, { was, now }] as const] : [];
      }),
  );
}

const NONE: ReadonlyMap<AnchorId, Shown> = new Map();

/** The blocks of a draft by their anchors, as shownStories or keyedStories gives them; of no draft, none. */
export function byAnchor(stories: ShownStories): ReadonlyMap<AnchorId, Shown> {
  const bound = BOUND.get(stories);
  return bound === undefined ? NONE : new ByAnchor(bound, stories);
}

/** A block that differs between two drafts: its text changed, it is only in one of them, or a decision took its change. */
export interface Difference {
  readonly anchor: AnchorId;
  readonly change: "text" | "inserted" | "deleted";
  readonly before: Shown | null;
  readonly after: Shown | null;
}

/**
 * `decided`: the revisions a review decision took. A block that shows one of them in either draft differs, as an
 * accepted change leaves the accepted view's text as it was. A revision no block shows makes no difference.
 */
export function differences(
  before: ReadonlyMap<AnchorId, Shown>,
  after: ReadonlyMap<AnchorId, Shown>,
  decided: ReadonlySet<RevisionKey> = new Set(),
): Difference[] {
  const took = (s: Shown): boolean => s.pending.some((p) => decided.has(p.key));
  // Blocks shown alike in both can yet show a change that a decision took.
  const pairs = before instanceof ByAnchor && after instanceof ByAnchor && decided.size === 0 ? before.against(after) : everyPair(before, after);
  return pairs.flatMap(([anchor, b, a]): Difference[] => {
    if (b === undefined) return a === undefined ? [] : [{ anchor, change: "inserted", before: null, after: a }];
    if (a === undefined) return [{ anchor, change: "deleted", before: b, after: null }];
    return a.text !== b.text || a.kind !== b.kind || took(b) || took(a) ? [{ anchor, change: "text", before: b, after: a }] : [];
  });
}

const everyPair = <T>(before: ReadonlyMap<AnchorId, T>, after: ReadonlyMap<AnchorId, T>): (readonly [AnchorId, T | undefined, T | undefined])[] => [
  ...[...before].map(([anchor, b]) => [anchor, b, after.get(anchor)] as const),
  ...[...after].flatMap(([anchor, a]) => (before.has(anchor) ? [] : [[anchor, undefined, a] as const])),
];

/**
 * Every block of the tables among `anchors`, in a draft, with its accepted text now: null for a cell the turn
 * deleted, which the draft still shows with its pending deletion. A row or column edit moves each block of its table
 * to another row or column, which the compare reads as a change of that block, so the receipts declare the whole
 * table; the effect guard holds each block's text and kind meanwhile.
 */
export function tableBlocks(
  state: DocState,
  anchors: ReadonlySet<AnchorId>,
  stamp: TurnStamp,
): { readonly anchor: AnchorId; readonly text: string | null }[] {
  const stories = anchors.size === 0 ? null : shownStories(state);
  if (stories === null) return [];
  const goes = (b: Shown): boolean =>
    b.kind === "cell" &&
    b.pending.some(
      (p) => p.kind === "cell_deletion" && p.author === stamp.author && p.date === stamp.date,
    );
  const within = (path: readonly number[], top: readonly number[]): boolean =>
    path.length >= top.length && top.every((x, j) => path[j] === x);
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  return bound.stories.flatMap((s, k) => {
    const shown = stories[k] ?? [];
    const tables = s.story.blocks.flatMap((b, i) =>
      b.kind === "table" && anchors.has(s.anchors[i] ?? ("" as AnchorId)) ? [b.path] : [],
    );
    // A nested table in a deleted cell still shows until the deletion is accepted, and then goes with the cell.
    const gone = s.story.blocks.flatMap((b, i) => {
      const x = shown[i];
      return x !== undefined && goes(x) ? [b.path] : [];
    });
    return s.story.blocks.flatMap((b, i) => {
      const x = shown[i];
      if (x === undefined || !tables.some((t) => within(b.path, t))) return [];
      return [{ anchor: x.anchor, text: gone.some((g) => within(b.path, g)) ? null : x.text }];
    });
  });
}

const TEXTS: ReadonlySet<string> = new Set(["paragraph", "heading", "list_item"]);
const CELL: ReadonlySet<string> = new Set(["cell"]);
const ROW: ReadonlySet<string> = new Set(["row"]);
const ALL: ReadonlySet<string> = new Set([
  "paragraph",
  "heading",
  "list_item",
  "table",
  "row",
  "cell",
  "opaque",
  "section_mark",
]);

interface InTable {
  readonly members: readonly AnchorId[];
  readonly text: string;
}

/**
 * Each table and row of the tables of a draft that hold one of these blocks, or are one: the blocks inside it, rows,
 * cells and their paragraphs, and its text by row.
 */
export function tablesRound(state: DocState, anchors: Iterable<AnchorId>): Map<AnchorId, InTable> {
  const bound = bindOrNull(state);
  const out = new Map<AnchorId, InTable>();
  if (bound === null) return out;
  const shown = shownOf(bound);
  const read = new Set<string>();
  for (const anchor of anchors) {
    const at = bound.at.get(anchor);
    const blocks = at === undefined ? [] : (bound.stories[at.story]?.story.blocks ?? []);
    if (at === undefined) continue;
    // What a table holds follows it, up to the next block of the story itself.
    let from = at.block;
    while (from > 0 && (blocks[from]?.path.length ?? 0) > 1) from--;
    if (read.has(`${at.story} ${from}`)) continue;
    read.add(`${at.story} ${from}`);
    let to = from + 1;
    while ((blocks[to]?.path.length ?? 0) > 1) to++;
    for (const [a, x] of tablesFrom(blocks, shown[at.story] ?? [], from, to)) out.set(a, x);
  }
  return out;
}

/** The tables and rows of a story from one block to another, which hold them whole. */
function tablesFrom(blocks: readonly ViewBlock[], shown: readonly Shown[], from: number, to: number): (readonly [AnchorId, InTable])[] {
  // A block's descendants follow it in reading order, as long as their paths start with its own.
  const under = (i: number, kinds: ReadonlySet<string>): number[] => {
    const path = blocks[i]?.path ?? [];
    const out: number[] = [];
    for (let j = i + 1; j < to; j++) {
      const b = blocks[j];
      if (b === undefined || !path.every((x, d) => b.path[d] === x)) break;
      if (kinds.has(b.kind)) out.push(j);
    }
    return out;
  };
  const texts = (i: number): string =>
    under(i, TEXTS)
      .flatMap((j) => ((shown[j]?.text ?? "") === "" ? [] : [shown[j]?.text ?? ""]))
      .join(" ¶ ");
  // A row reads as its cells joined by " | ", as the receipts and the folder print it; a table as its rows.
  const rowText = (i: number): string => under(i, CELL).map(texts).join(" | ");
  const out: (readonly [AnchorId, InTable])[] = [];
  for (let i = from; i < to; i++) {
    const [kind, block] = [blocks[i]?.kind, shown[i]];
    if ((kind !== "table" && kind !== "row") || block === undefined) continue;
    const members = under(i, ALL).flatMap((j) => (shown[j] === undefined ? [] : [shown[j].anchor]));
    out.push([block.anchor, { members, text: kind === "row" ? rowText(i) : under(i, ROW).map(rowText).join("\n") }]);
  }
  return out;
}

/** The last compare of each pair of documents with its anchor maps: the card, the checks and the session ask it. */
const formatted = new WeakMap<
  OpenDocument,
  WeakMap<OpenDocument, { base: AnchorMap; draft: AnchorMap; out: AnchorId[] | null }>
>();

/** The blocks of a state that stand in no table and no comment, a section's break among them, and by each table its rows, in their order. */
function placesOf(state: DocState): Map<AnchorId | null, AnchorId[]> {
  const out = new Map<AnchorId | null, AnchorId[]>([[null, []]]);
  for (const s of bindAnchors(viewOf(state.doc), state.anchors).stories)
    s.story.blocks.forEach((b, i) => {
      const anchor = s.anchors[i];
      const table = b.body.k === "row" ? s.anchors[b.body.table] : (b.path.length === 1 || b.kind === "section_mark") && b.scope !== "cmt" ? null : undefined;
      if (anchor !== undefined && table !== undefined) {
        const had = out.get(table);
        if (had === undefined) out.set(table, [anchor]);
        else had.push(anchor);
      }
    });
  return out;
}

/** Whether each block that both drafts hold stands at the same place in both. */
const inPlace = (a: BoundDoc, b: BoundDoc): boolean =>
  a.stories.length === b.stories.length &&
  a.stories.every((s, k) => {
    const [scope, now] = [b.stories[k]?.story.scope, b.stories[k]?.anchors ?? []];
    return scope === s.story.scope && now.length === s.anchors.length && (now === s.anchors || s.anchors.every((x, i) => now[i] === x || !b.at.has(x)));
  });

/** The tables, paragraphs and rows a write moved whole (ops/table-move.ts, row-move.ts): blocks of both drafts, in another order. */
function movedWhole(base: DocState, draft: DocState): AnchorId[] {
  if (inPlace(bindAnchors(viewOf(base.doc), base.anchors), bindAnchors(viewOf(draft.doc), draft.anchors))) return [];
  const was = placesOf(base);
  return [...placesOf(draft)].flatMap(([table, blocks]) => {
    const from = new Map(was.get(table)?.map((a, k) => [a, k] as const));
    const pairs = blocks.flatMap((a, now): [AnchorId, readonly [number, number]][] => {
      const k = from.get(a);
      return k === undefined ? [] : [[a, [now, k]]];
    });
    const kept = new Set(increasing(pairs.map(([, at]) => at)).map(([now]) => now));
    return pairs.flatMap(([a, [now]]) => (kept.has(now) ? [] : [a]));
  });
}

/**
 * The blocks outside the comments whose formatting alone differs between two drafts, by the compare engine, and the
 * blocks moved whole, each by its anchor in `draft`. null when the compare refuses one of them. `engine`: blocks whose
 * only write is the engine's own keep (SetParagraph.rule), which are no change of the agent's.
 */
export function formattedBlocks(
  base: DocState,
  draft: DocState,
  engine: ReadonlySet<AnchorId> = new Set(),
): AnchorId[] | null {
  const all = comparedFormat(base, draft);
  return all === null ? null : all.filter((a) => !engine.has(a));
}

function comparedFormat(base: DocState, draft: DocState): AnchorId[] | null {
  const byDraft = formatted.get(base.doc) ?? new WeakMap();
  formatted.set(base.doc, byDraft);
  const hit = byDraft.get(draft.doc);
  if (hit !== undefined && hit.base === base.anchors && hit.draft === draft.anchors) return hit.out;
  const compared = compareDocs(base, draft);
  const out = !compared.ok
    ? null
    : compared.list.changes.flatMap((c) => {
        const anchor = c.after?.anchor ?? null;
        return c.kind === "formatted" && c.scope !== "cmt" && anchor !== null ? [anchor] : [];
      });
  const all = out === null ? null : [...new Set([...out, ...movedWhole(base, draft)])];
  byDraft.set(draft.doc, { base: base.anchors, draft: draft.anchors, out: all });
  return all;
}

/** A block whose kind alone changed with its style: its text reads as it did. */
export function kindOnly(d: Difference): boolean {
  return (
    d.change === "text" && d.before?.text === d.after?.text && d.before?.kind !== d.after?.kind
  );
}
