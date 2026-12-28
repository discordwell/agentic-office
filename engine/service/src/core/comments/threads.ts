// Comment threads as the checks, the guard, the card and the writer read them: each comment with its text, author,
// date, parent and done flag, and the block it is listed under. A comment is listed under the block where its range
// starts, or where its reference is when it has no range (projection/present.ts).
import type {
  DeclaredComment,
  DocState,
  ProposalEntry,
  ReceiptNote,
} from "@agentic-office/contracts";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { AnchorMapMismatch, bindAnchors, type BoundDoc } from "../anchors/bind.ts";
import { commentText } from "../projection/blocks.ts";
import { commentsListed, type ViewBlock } from "../projection/model.ts";
import { goneIn } from "../projection/flatten.ts";
import { present } from "../projection/present.ts";
import { viewOf } from "../projection/view.ts";
import { attr, placesOf, readDocument, type CommentInfo, type WDoc, type WPara } from "../wml/index.ts";
import { keptByRun, keptWith } from "../kept.ts";
import { takenBy } from "./visible.ts";

export interface CommentFact {
  readonly id: string;
  readonly author: string;
  readonly date: string;
  readonly text: string;
  readonly replyTo: string | null;
  readonly resolved: boolean;
  /** The block it is listed under, or null when no block lists it. */
  readonly on: AnchorId | null;
}

/** The first comment of the thread a comment is in. A parent loop ends where it started. */
export function rootOf(wdoc: WDoc, id: string): string {
  let at = id;
  const seen = new Set<string>([at]);
  for (;;) {
    const parent = wdoc.comments.get(at)?.replyTo ?? null;
    if (parent === null || seen.has(parent)) return at;
    seen.add(parent);
    at = parent;
  }
}

/** The comments of the thread whose first comment is `root`, in the order comments.xml holds them. */
export function threadOf(wdoc: WDoc, root: string): CommentInfo[] {
  return [...wdoc.comments.values()].filter((c) => rootOf(wdoc, c.id) === root);
}

/** The comment `id` and every reply to it, and to those: its whole thread where it is the first of it. */
export function withReplies(wdoc: WDoc, id: string): CommentInfo[] {
  const under = (c: CommentInfo): boolean => {
    const seen = new Set<string>();
    for (let at: string | null = c.id; at !== null && !seen.has(at); at = wdoc.comments.get(at)?.replyTo ?? null) {
      if (at === id) return true;
      seen.add(at);
    }
    return false;
  };
  return [...wdoc.comments.values()].filter(under);
}

/** Each listed comment's block: by comment id. */
export function listedUnder(bound: BoundDoc): Map<string, AnchorId> {
  const out = new Map<string, AnchorId>();
  for (const [id, anchor] of listedIn(bound, [], () => bound.stories.flatMap(({ story, anchors }) => [...listedBy(story.blocks, [anchors], [], (from, to) => listedFrom(story.blocks, anchors, from, to))].flat())))
    if (!out.has(id)) out.set(id, anchor);
  return out;
}
const listedIn = keptWith<readonly (readonly [string, AnchorId])[]>();
const listedBy = keptByRun<readonly (readonly [string, AnchorId])[]>();

const listedFrom = (blocks: readonly ViewBlock[], anchors: readonly AnchorId[], from: number, to: number): (readonly [string, AnchorId])[] =>
  blocks.slice(from, to).flatMap((b, i) => {
    const anchor = anchors[from + i];
    return anchor === undefined ? [] : commentsListed(b.body).map((c) => [c.id, anchor] as const);
  });

/**
 * The comments blocks list for paragraphs deleted whole (projection/flatten.ts), a control's among them, which a decision of that deletion
 * lists under the paragraph it gives back, or leaves where they are.
 */
export function carriedComments(bound: BoundDoc): Set<string> {
  const out = new Set<string>();
  for (const { story } of bound.stories)
    for (const p of [...goneBy(story.blocks, [], [], (from, to) => story.blocks.slice(from, to).flatMap((b) => (b.body.k === "text" ? (b.body.gone ?? []) : b.source.k === "sdt" ? goneIn(b.source.sdt, bound.view.wdoc) : [])))].flat())
      for (const c of present(p.pieces, bound.view.wdoc).comments) out.add(c.id);
  return out;
}
const goneBy = keptByRun<readonly WPara[]>();

const MOVED_AWAY: ReadonlySet<string> = new Set(["w:moveFrom"]);

/**
 * The comments a check of blocks' lists may find elsewhere after a turn: those listed for a paragraph deleted whole,
 * those of the blocks in `left`, deleted or emptied, which a tracked deletion lists under the block it merges into and
 * a move takes to its new place, and those on words a pending move took, which its Accept takes there.
 */
export function movable(bound: BoundDoc, left: ReadonlySet<AnchorId>): Set<string> {
  const out = carriedComments(bound);
  for (const [id, on] of listedUnder(bound)) if (left.has(on)) out.add(id);
  for (const id of struckMarks(bound.view.wdoc, MOVED_AWAY)) out.add(id);
  return out;
}

const STRUCK: ReadonlySet<string> = new Set(["w:del", "w:moveFrom"]);
/** A pending change of either kind, which one decision or the other takes with what it holds. */
export const PENDING: ReadonlySet<string> = new Set(["w:del", "w:moveFrom", "w:ins", "w:moveTo"]);

/**
 * The comments whose reference sits in a pending deletion or move away, or in a row deleted whole, with their
 * replies: accepting it takes them, as Word deletes a comment with its mark (visible.ts, revisions/write/notes.ts).
 * Accept takes no other. `within` PENDING: those in an insertion, a move to or an inserted row as well, which Reject
 * takes.
 */
export function struckMarks(wdoc: WDoc, within: ReadonlySet<string> = STRUCK): Set<string> {
  const out = new Set<string>();
  for (const { named: n } of wdoc.stories)
    for (const i of placesOf(n, "w:commentReference")) if (takenBy(n, i, within)) out.add(attr(n, i, "w", "id") ?? "");
  for (const c of wdoc.comments.values()) if (out.has(rootOf(wdoc, c.id))) out.add(c.id);
  return out;
}

/** Each block that lists comments: the ids it lists, sorted, each with its done flag; only the ids `keep` takes. */
export function listedSets(
  bound: BoundDoc,
  keep: (id: string) => boolean = () => true,
): Map<AnchorId, string> {
  const wdoc = bound.view.wdoc;
  const out = new Map<AnchorId, string[]>();
  for (const [id, anchor] of listedUnder(bound)) {
    if (!keep(id)) continue;
    const done = wdoc.comments.get(id)?.resolved === true ? "+" : "";
    out.set(anchor, [...(out.get(anchor) ?? []), `${id}${done}`]);
  }
  return new Map([...out].map(([a, ids]) => [a, ids.sort().join(" ")]));
}

export function boundOf(state: DocState): BoundDoc | null {
  try {
    return bindAnchors(viewOf(state.doc), state.anchors);
  } catch (error) {
    if (error instanceof AnchorMapMismatch) return null;
    throw error;
  }
}

/** Every comment of the document, by id, or null when the state's anchors do not fit its document. */
export function commentFacts(state: DocState): Map<string, CommentFact> | null {
  const bound = boundOf(state);
  if (bound === null) return null;
  const wdoc = bound.view.wdoc;
  const on = listedUnder(bound);
  return new Map(
    [...wdoc.comments.values()].map((c): [string, CommentFact] => [
      c.id,
      {
        id: c.id,
        author: c.author,
        date: c.date,
        text: commentText(wdoc, c.id),
        replyTo: c.replyTo,
        resolved: c.resolved,
        on: on.get(c.id) ?? null,
      },
    ]),
  );
}

/** The row whose line the folder shows a cell's paragraph on, or undefined for another block. */
function rowLine(bound: BoundDoc, anchor: AnchorId): AnchorId | undefined {
  const at = bound.at.get(anchor);
  const s = at === undefined ? undefined : bound.stories[at.story];
  if (at === undefined || s === undefined) return undefined;
  for (let i = at.block - 1; i >= 0; i--) {
    const b = s.story.blocks[i];
    if (b?.body.k === "row" && b.body.cells.some((c) => c.includes(at.block))) return s.anchors[i];
    if (b?.path.length === 1) return undefined;
  }
  return undefined;
}

/**
 * A note for each thread of `before` that `after` lacks, on the line that listed it: taken with its mark by a review
 * (an accepted deletion or a rejected insertion held it), or with `deleted`, by words a direct write deleted. The
 * threads in `asked` went by a delete_comment of the write; any other gone went with its mark, as the guard holds.
 */
export function takenThreads(
  before: DocState,
  after: DocState,
  deleted: boolean,
  asked: ReadonlySet<string> = new Set(),
): ReceiptNote[] {
  const bound = boundOf(before);
  if (bound === null) return [];
  const wdoc = bound.view.wdoc;
  const now = readDocument(after.doc).comments;
  const struck = struckMarks(wdoc);
  const on = listedUnder(bound);
  return [...wdoc.comments.values()].flatMap((c): ReceiptNote[] => {
    const listed = on.get(c.id);
    const anchor = listed === undefined ? undefined : (rowLine(bound, listed) ?? listed);
    if (now.has(c.id) || asked.has(c.id) || c.replyTo !== null || anchor === undefined) return [];
    const by = deleted ? "delete" : struck.has(c.id) ? "accept" : "reject";
    return [{ note: "comment_taken", anchor, words: commentText(wdoc, c.id), by }];
  });
}

/** What each operation declares of comments: the comment writes, and none for every other operation. */
const DECLARES: { readonly [K in DocOp["op"]]: DeclaredComment["action"] | null } = {
  add_comment: "add",
  reply_comment: "reply",
  resolve_comment: "resolve",
  delete_comment: "delete",
  reword_comment: "reword",
  replace_text: null,
  insert_blocks: null,
  delete_blocks: null,
  revert_ops: null,
  review_revisions: null,
  set_style: null,
  set_list: null,
  format_runs: null,
  set_paragraph: null,
  set_table: null,
  fill_slot: null,
  fill_place: null,
  set_field: null,
  repeat_item: null,
  insert_note: null,
  set_link: null,
  set_control: null,
  add_bookmark: null,
  set_custom_xml: null,
  set_check: null,
  set_alt: null,
  set_picture: null,
  make_style: null,
  set_chart: null,
  set_equation: null,
  set_ref: null,
  set_box: null,
  set_properties: null,
  set_section: null,
  update_toc: null,
};

/** The comment writes of a proposal's live operations, as the checks take them. */
export function declaredComments(entries: readonly ProposalEntry[]): DeclaredComment[] {
  return entries.flatMap((e): DeclaredComment[] => {
    const op = e.source;
    const action = op.op === "resolve_comment" && op.reopen === true ? "reopen" : DECLARES[op.op];
    if (e.state !== "live" || action === null || !("anchor" in op)) return [];
    const text = op.op === "add_comment" || op.op === "reply_comment" || op.op === "reword_comment" ? op.text : "";
    return [{ action, on: op.anchor, text }];
  });
}
