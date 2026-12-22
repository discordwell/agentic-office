// Finding an operation's target and deciding whether it may be written: every refusal here names the anchor and
// what the model needs to act on it.
import type {
  AnchorCandidate,
  DocState,
  Editability,
  OwnList,
  PendingChange,
  ProtectedPart,
  RefusalReason,
} from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import {
  ownStamp,
  type AnchorFate,
  type AnchorId,
  type DocOp,
  type TurnStamp,
} from "@agentic-office/types";
import { anchorFate } from "../anchors/fate.ts";
import type { BoundDoc, BoundStory } from "../anchors/bind.ts";
import type { ViewBlock } from "../projection/model.ts";
import { editabilityOf, storyPart } from "../projection/policy.ts";
import { pendingOf } from "../projection/present.ts";
import type { ObjectPiece, Revision, WDoc, WPara } from "../wml/index.ts";

export interface Target {
  readonly anchor: AnchorId;
  readonly story: BoundStory;
  /** The block's index in story.story.blocks. */
  readonly index: number;
  readonly block: ViewBlock;
}

export interface Context {
  readonly state: DocState;
  readonly bound: BoundDoc;
  readonly wdoc: WDoc;
  readonly stamp: TurnStamp;
  /** What the document's policy protects. */
  readonly parts: readonly ProtectedPart[];
  /** DocPolicy.literalText: «», anchors and tags in new text are words. */
  readonly literal?: boolean;
  /** DocPolicy.dropBlocks: a deletion takes a block content control or a section break (drop.ts). */
  readonly drops?: boolean;
  /** DocPolicy.ownLists: the lists of the file the document was made like, for a new list (list-beside.ts likeList). */
  readonly ownLists?: readonly OwnList[];
  /** DocPolicy.ownTable: the table of the file the document was made like, for a new table (table-like.ts). */
  readonly ownTable?: string;
  /** DocPolicy.tablesAsTyped: a new table takes no bold header or total row of ao's (table-look.ts). */
  readonly tablesAsTyped?: true;
  /** ApplyContext.words: a typed tool's call, whose refusals name tools and fields. */
  readonly words?: "tools";
  /**
   * Changes are tracked, so one inside the author's own pending move is recorded there (closedMove), and a table moved
   * whole is copied (table-move.ts).
   */
  readonly tracked?: boolean;
  /** The batch's operations, which a heading style's first look reads together (first-look.ts). */
  readonly batch?: readonly DocOp[];
}

export type Found<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly reason: RefusalReason };

export const refuse = <T>(reason: RefusalReason): Found<T> => ({ ok: false, reason });
export const found = <T>(value: T): Found<T> => ({ ok: true, value });

const SHOWN = 120;

/** The live anchors within two edits of one nobody issued: what the model most likely meant to type. */
function typos(c: Context, fate: AnchorFate): AnchorCandidate[] {
  if (fate.fate !== "never_issued") return [];
  return fate.nearest.flatMap((anchor) => {
    const at = c.bound.at.get(anchor);
    const b = at === undefined ? undefined : c.bound.stories[at.story]?.story.blocks[at.block];
    return b === undefined ? [] : [{ anchor, text: blockText(b).slice(0, SHOWN), why: "typo" }];
  });
}

export function locateTarget(c: Context, anchor: AnchorId): Found<Target> {
  const at = c.bound.at.get(anchor);
  const story = at === undefined ? undefined : c.bound.stories[at.story];
  const block = at === undefined ? undefined : story?.story.blocks[at.block];
  if (at === undefined || story === undefined || block === undefined) {
    const fate = anchorFate(anchor, c.state.anchors, new Map());
    return refuse({ code: "anchor_not_found", anchor, fate, candidates: typos(c, fate) });
  }
  return found({ anchor, story, index: at.block, block });
}

/** Up to three other blocks of the target's story whose text holds `expect`, folded. */
export function elsewhere(t: Target, expect: string): AnchorCandidate[] {
  const want = foldMap(expect).folded;
  const out: AnchorCandidate[] = [];
  t.story.story.blocks.forEach((b, i) => {
    const text = blockText(b);
    if (i === t.index || out.length >= 3 || want === "" || !foldMap(text).folded.includes(want))
      return;
    out.push({
      anchor: t.story.anchors[i] ?? t.anchor,
      text: text.slice(0, SHOWN),
      why: "contains",
    });
  });
  return out;
}

const MOVES = new Set<Revision["kind"]>(["moveFrom", "moveTo"]);

/**
 * A revision the turn may write over as its own: this turn's, or an earlier own turn's (ownStamp). A move is none:
 * its two halves hold the same words, so a change of them stands beside it or in it as a change of its own.
 */
export function ownBy(stamp: TurnStamp): (r: Revision) => boolean {
  return (r) => !MOVES.has(r.kind) && ownStamp(stamp, r.author, r.date);
}

/** Whether a change may not go inside revision `r`: a move, but the new place of the author's own with changes tracked. */
export function closedMove(c: Pick<Context, "stamp" | "tracked">): (r: Revision) => boolean {
  return (r) =>
    MOVES.has(r.kind) &&
    !(c.tracked === true && r.kind === "moveTo" && ownStamp(c.stamp, r.author, r.date));
}

export function pendingChange(r: Revision, text: string): PendingChange {
  return { ...pendingOf(r, text), yours: false };
}

function protectedPartOf(t: Target): ProtectedPart {
  return t.block.kind === "section_mark" ? "section_properties" : storyPart(t.story.story);
}

/** The block's editability under the document's policy. */
export function editableUnder(c: Context, t: Target): Editability {
  return editabilityOf(t.block.editable, t.block.scope, c.parts);
}

/** The refusal for writing into a block the model may not change, or null when it may. */
export function notEditable(c: Context, t: Target): RefusalReason | null {
  const e = editableUnder(c, t);
  if (e.edit) return null;
  switch (e.why) {
    case "protected_part":
      return { code: "protected_part", anchor: t.anchor, part: protectedPartOf(t) };
    case "read_only_scope":
      return { code: "read_only_scope", anchor: t.anchor, scope: t.block.scope };
    case "opaque":
      return t.block.body.k === "opaque"
        ? { code: "opaque_target", anchor: t.anchor, construct: t.block.body.construct }
        : noText(t, c.words);
    case "structural":
      return noText(t, c.words);
  }
}

/**
 * The ways that change a table, a row or a cell as a whole, each at its own anchor, in the caller's words: a typed
 * tool's call has no way to a table's widths or a cell's fill. Null: none.
 */
function wholeWays(t: Target, table: string, words: Context["words"]): string | null {
  const at = `{${t.anchor}}`;
  if (words === "tools")
    return t.block.kind === "table"
      ? `doc.format's "table" action at ${at} for its style and borders, doc.delete at ${at} to delete it`
      : t.block.kind === "row"
        ? `doc.delete at ${at} to delete the row, doc.insert after it with cells to add one`
        : null;
  if (t.block.kind === "table")
    return `set_table at ${at} for the table's style, borders, widths and cells' fill, delete_blocks at ${at} to delete it`;
  if (t.block.kind === "row")
    return `delete_blocks at ${at} to delete the row, insert_blocks after it with cells to add one, set_table at {${table}} for its cells' fill`;
  return `set_table at {${table}} with cells [{ anchor: "${t.anchor}", fill }] for the cell's fill`;
}

/**
 * A table, a row or a cell holds no text of its own: an edit of its words names a paragraph in it, and the refusal
 * names the ops that change it as a whole, each at its anchor.
 */
function noText(t: Target, words: Context["words"]): RefusalReason {
  const blocks = t.story.story.blocks;
  const holds = (b: ViewBlock): boolean => b.path.every((x, k) => t.block.path[k] === x);
  const inside = blocks.findIndex(
    (b, i) =>
      i > t.index &&
      b.body.k === "text" &&
      t.block.path.every((x, k) => b.path[k] === x) &&
      b.path.length > t.block.path.length,
  );
  const first = inside < 0 ? null : (t.story.anchors[inside] ?? null);
  // The innermost table that holds the block: the last before it whose path starts its own.
  const table = blocks.findLastIndex((b, i) => i <= t.index && b.kind === "table" && holds(b));
  const tabled = t.block.kind === "table" || t.block.kind === "row" || t.block.kind === "cell";
  return {
    code: "invalid_input",
    issues: [
      {
        path: "anchor",
        problem: `{${t.anchor}} is a ${t.block.kind}, which holds no text of its own`,
        expected: tabled
          ? [
              `the anchor of a paragraph in ${t.block.kind === "cell" ? "it" : "one of its cells"} for its words`,
              wholeWays(t, t.story.anchors[table] ?? t.anchor, words),
            ]
              .filter((x) => x !== null)
              .join("; ")
          : "the anchor of a paragraph",
        didYouMean: first,
      },
    ],
  };
}

/** The paragraph a text block shows, or the refusal for a block that is not text. */
export function textParagraph(c: Context, t: Target): Found<WPara> {
  const stop = notEditable(c, t);
  if (stop !== null) return refuse(stop);
  if (t.block.source.k === "p" && t.block.body.k === "text") return found(t.block.source.para);
  return refuse(noText(t, c.words));
}

/** The note mark a note's first paragraph starts with (w:footnoteRef or w:endnoteRef), or undefined. */
export function noteMark(para: WPara): ObjectPiece | undefined {
  return para.pieces.find((p): p is ObjectPiece => p.k === "object" && p.note?.own === true);
}

/** A text block's match text. */
export function blockText(b: ViewBlock): string {
  return b.body.k === "text" ? b.body.text : "";
}
