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
import { AnchorMapMismatch, bindAnchors, type BoundDoc } from "../anchors/bind.ts";
import { keyedNotes } from "../anchors/note-names.ts";
import { increasing } from "../compare/align.ts";
import { compareDocs } from "../compare/compare.ts";
import { keptWith } from "../kept.ts";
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
  const keyed = (bound: BoundDoc, key: (text: string) => string): ShownStories =>
    shownOf(bound).map((s) =>
      s.map((x) => {
        const text = flattenControls(key(x.text));
        return text === x.text ? x : { ...x, text };
      }),
    );
  return [keyed(b, keys[0]), keyed(a, keys[1])];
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

function shownOf(bound: BoundDoc): ShownStories {
  const shown = SHOWN.get(bound) ?? shownIn(bound);
  SHOWN.set(bound, shown);
  return shown;
}

function shownIn(bound: BoundDoc): (readonly Shown[])[] {
  return bound.stories.map((s) => {
    const inRows = Map.groupBy(
      s.story.blocks.flatMap((b) => (b.body.k === "row" && b.body.pending.length > 0 ? [b.body] : [])),
      (row) => row.table,
    );
    return s.story.blocks.map((b, i): Shown => {
      const body = b.body;
      return {
        anchor: s.anchors[i] ?? ("" as AnchorId),
        scope: b.scope,
        kind: b.kind,
        text: shownText(body),
        pending: pendingOf(body, s.story.blocks, inRows.get(i)?.flatMap((row) => row.pending) ?? []),
        place: b.place,
      };
    });
  });
}

/** Each story's blocks in reading order, or null when the state's anchors do not fit its document. */
export function shownStories(state: DocState): readonly (readonly Shown[])[] | null {
  const bound = bindOrNull(state);
  return bound === null ? null : shownOf(bound);
}

/** Each list item's and numbered heading's computed label, by anchor; empty when the anchors do not fit. */
export function labelsOf(state: DocState): Map<AnchorId, string> {
  const out = new Map<AnchorId, string>();
  try {
    for (const s of bindAnchors(viewOf(state.doc), state.anchors).stories)
      s.story.blocks.forEach((b, i) => {
        const label = b.body.k === "text" ? (b.body.list?.label ?? null) : null;
        const anchor = s.anchors[i];
        if (label !== null && anchor !== undefined) out.set(anchor, label);
      });
  } catch (error) {
    if (!(error instanceof AnchorMapMismatch)) throw error;
  }
  return out;
}

const BY_ANCHOR = new WeakMap<ShownStories, ReadonlyMap<AnchorId, Shown>>();

export function byAnchor(stories: ShownStories): ReadonlyMap<AnchorId, Shown> {
  const by = BY_ANCHOR.get(stories) ?? new Map(stories.flat().map((b) => [b.anchor, b] as const));
  BY_ANCHOR.set(stories, by);
  return by;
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
  const out: Difference[] = [];
  for (const [anchor, b] of before) {
    const a = after.get(anchor);
    if (a === undefined) out.push({ anchor, change: "deleted", before: b, after: null });
    else if (a.text !== b.text || a.kind !== b.kind || took(b) || took(a))
      out.push({ anchor, change: "text", before: b, after: a });
  }
  for (const [anchor, a] of after)
    if (!before.has(anchor)) out.push({ anchor, change: "inserted", before: null, after: a });
  return out;
}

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
  const stories = shownStories(state);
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

/** Each table and row of a draft: the blocks inside it, rows, cells and their paragraphs, and its text by row. */
export function tablesIn(
  state: DocState,
): Map<AnchorId, { readonly members: readonly AnchorId[]; readonly text: string }> {
  const out = new Map<AnchorId, { readonly members: readonly AnchorId[]; readonly text: string }>();
  const stories = shownStories(state);
  if (stories === null) return out;
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  bound.stories.forEach((s, k) => {
    const shown = stories[k] ?? [];
    const blocks = s.story.blocks;
    // A block's descendants follow it in reading order, as long as their paths start with its own.
    const under = (i: number, kinds: ReadonlySet<string>): number[] => {
      const path = blocks[i]?.path ?? [];
      const out: number[] = [];
      for (let j = i + 1; j < blocks.length; j++) {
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
    blocks.forEach((t, i) => {
      const block = shown[i];
      if ((t.kind !== "table" && t.kind !== "row") || block === undefined) return;
      const inside = under(i, ALL).flatMap((j) => (shown[j] === undefined ? [] : [shown[j]]));
      const text = t.kind === "row" ? rowText(i) : under(i, ROW).map(rowText).join("\n");
      out.set(block.anchor, { members: inside.map((b) => b.anchor), text });
    });
  });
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

/** The tables, paragraphs and rows a write moved whole (ops/table-move.ts, row-move.ts): blocks of both drafts, in another order. */
function movedWhole(base: DocState, draft: DocState): AnchorId[] {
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
