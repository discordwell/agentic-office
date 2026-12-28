// A comment operation resolved against the draft the batch applies to: its block, and for an add the span and where
// its markers go, for a reply or a resolve the thread it names. Every refusal names the anchor.
import type { ListedComment, ReceiptNote } from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import type { AnchorId, CommentKey, CommentOp, OpId, PartName } from "@agentic-office/types";
import { layoutOf, type CharSeg, type Layout, type TextSeg } from "../ops/layout.ts";
import { pickSpan } from "../ops/replace.ts";
import {
  closedMove,
  found,
  locateTarget,
  ownBy,
  refuse,
  textParagraph,
  type Context,
  type Found,
  type Target,
} from "../ops/targets.ts";
import { markupIn } from "../ops/text.ts";
import { commentText } from "../projection/blocks.ts";
import { commentsListed } from "../projection/model.ts";
import { unsafeShape } from "../revisions/read/refusal.ts";
import type { CommentInfo, Named } from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";
import { endMarker, startMarker, type Marker } from "./place.ts";
import { struckSpan } from "./struck.ts";
import { listedUnder, rootOf, threadOf, withReplies } from "./threads.ts";
import { keptStart } from "./visible.ts";

interface PlanBase {
  readonly index: number;
  readonly op: OpId;
  readonly target: Target;
  readonly part: PartName;
  readonly notes: readonly ReceiptNote[];
}
export interface AddPlan extends PlanBase {
  readonly k: "add";
  readonly layout: Layout;
  readonly text: string;
  readonly quote: string;
  readonly markers: readonly Marker[];
  /** Segments its markers cut beside the layout's: deleted words, a deleted paragraph's (struck.ts). */
  readonly segs?: readonly (TextSeg | CharSeg)[];
}
export interface ReplyPlan extends PlanBase {
  readonly k: "reply";
  readonly text: string;
  readonly root: CommentInfo;
}
export interface ResolvePlan extends PlanBase {
  readonly k: "resolve";
  readonly root: CommentInfo;
  readonly thread: readonly CommentInfo[];
  /** False: the thread is open again. */
  readonly done: boolean;
}
/**
 * A comment deleted with every reply to it: a thread whole, or one of its replies ("unthread": a plan kind of its own,
 * since "delete" is delete_blocks').
 */
export interface UnthreadPlan extends PlanBase {
  readonly k: "unthread";
  readonly root: CommentInfo;
  readonly thread: readonly CommentInfo[];
  /** The anchors of the thread's paragraphs in the comments story. */
  readonly blocks: readonly AnchorId[];
}
/** A comment's words written anew in its last paragraph, the one its thread knows it by; the others go. */
export interface RewordPlan extends PlanBase {
  readonly k: "reword";
  readonly comment: CommentInfo;
  readonly text: string;
  /** The anchors of its paragraphs in the comments story, the last of which stays. */
  readonly blocks: readonly AnchorId[];
}
export type CommentPlan = AddPlan | ReplyPlan | ResolvePlan | UnthreadPlan | RewordPlan;

const SHOWN = 120;
const issue = (path: string, problem: string, expected: string, didYouMean: string | null) =>
  refuse<never>({ code: "invalid_input", issues: [{ path, problem, expected, didYouMean }] });

/** A comments-story block names its thread's block instead; a header or footer holds no comments in Word. */
function scopeProblem(c: Context, t: Target, index: number): Found<never> | null {
  const scope = t.block.scope;
  const path = `comments[${index}].anchor`;
  if (scope.startsWith("hdr") || scope.startsWith("ftr"))
    return issue(
      path,
      `{${t.anchor}} is in a header or footer, which holds no comments in Word`,
      "the anchor of a block in the body or a note",
      null,
    );
  if (scope !== "cmt") return null;
  const para = t.block.source.k === "p" ? t.block.source.para.at : -1;
  const own = [...c.wdoc.comments.values()].find((x) => x.blocks.some((b) => b.at === para));
  const root = own === undefined ? null : rootOf(c.wdoc, own.id);
  const on = root === null ? undefined : listedUnder(c.bound).get(root);
  return issue(
    path,
    `{${t.anchor}} is the text of comment cmt:${own?.id ?? "?"}${on === undefined ? "" : `, whose thread is listed under {${on}}`}`,
    "the anchor of the block the thread is listed under",
    on ?? null,
  );
}

function textProblem(text: string, index: number, literal?: boolean): Found<never> | null {
  const path = `comments[${index}].text`;
  if (text.trim() === "") return issue(path, "empty", "the comment's text", null);
  const markup = markupIn(text, index, path, false, "", literal);
  return markup === null ? null : refuse(markup);
}

/** A span edge inside a ⟦…⟧ token: the comment would cover part of an atom. */
function atomCut(layout: Layout, span: { from: number; to: number }, index: number) {
  const cut = layout.segments.find(
    (s) => s.k === "atom" && [span.from, span.to].some((x) => x > s.from && x < s.to),
  );
  return cut?.k !== "atom"
    ? null
    : issue(
        `comments[${index}].expect`,
        `it cuts ${cut.token}`,
        "a span that holds whole ⟦…⟧ tokens or none",
        null,
      );
}

/** A comment on a picture or another object: its marks stand round what holds the object in its paragraph. */
function aroundObject(
  op: Extract<CommentOp, { op: "add_comment" }>,
  t: Target,
  base: Omit<PlanBase, "notes">,
  { t: x }: Named,
  { piece, para }: Extract<Target["block"]["source"], { k: "object" }>,
): AddPlan {
  let at = piece.run;
  while ((x.parent[at] ?? -1) >= 0 && x.parent[at] !== para.at) at = x.parent[at] ?? -1;
  const { from, to } = elementRange(x, at);
  // The paragraph's words list its comments, and where it has none, its first object.
  const k = t.story.story.blocks.findIndex(({ source: s }) => (s.k === "p" || s.k === "object") && s.para === para);
  const [block, anchor] = [t.story.story.blocks[k] ?? t.block, t.story.anchors[k] ?? t.anchor];
  const markers: Marker[] = [{ k: "offset", offset: from, xml: "start" }, { k: "offset", offset: to, xml: "end" }];
  return { ...base, target: { ...t, block, anchor }, k: "add", notes: [], layout: { text: "", segments: [] }, text: op.text, quote: "", markers };
}

function resolveAdd(
  c: Context,
  op: Extract<CommentOp, { op: "add_comment" }>,
  t: Target,
  base: Omit<PlanBase, "notes">,
): Found<AddPlan> {
  const bad = textProblem(op.text, base.index, c.literal);
  if (bad !== null) return bad;
  const n = c.wdoc.stories.find((x) => x.scope === t.block.scope)?.named;
  if (t.block.source.k === "object" && n !== undefined) return found(aroundObject(op, t, base, n, t.block.source));
  const para = textParagraph(c, t);
  if (!para.ok) return para;
  const shape = unsafeShape(c.state, t.anchor);
  if (shape !== null) return refuse(shape);
  const layout =
    n === undefined ? null : layoutOf(para.value, c.wdoc, (el) => n.name[el] === "w:t");
  if (layout === null || n === undefined)
    return refuse({ code: "core_fault", guard: "post_write_check", id: `layout ${t.anchor}` });
  if (op.expect.trim() === "")
    return issue(`comments[${base.index}].expect`, "empty", "the text the comment is on", null);
  // A comment is no tracked change, so one goes in the author's own move whether changes are tracked or not.
  const closed = closedMove({ stamp: c.stamp, tracked: true });
  const place = { t: n.t, layout, anchor: t.anchor, index: base.index, own: ownBy(c.stamp), closed };
  const picked = pickSpan(op, base.index, t, layout.text);
  if (!picked.ok) {
    const struck =
      picked.reason.code === "expected_text_mismatch"
        ? struckSpan(c, op, t, para.value, place, n)
        : null;
    if (struck === null) return picked;
    return struck.ok ? found({ ...base, k: "add", text: op.text, ...struck.value }) : struck;
  }
  const { span, notes } = picked.value;
  const cut = atomCut(layout, span, base.index);
  if (cut !== null) return cut;
  const start = startMarker(place, span.from, "start");
  if (!("k" in start)) return refuse(start);
  const end = endMarker(place, span.to, "end");
  if (!("k" in end)) return refuse(end);
  return found({
    ...base,
    k: "add",
    notes,
    layout,
    text: op.text,
    quote: layout.text.slice(span.from, span.to),
    markers: [start, end],
  });
}

const idOf = (key: CommentKey): string => key.replace(/^cmt:/u, "");

function listed(c: Context, t: Target): CommentInfo[] {
  return commentsListed(t.block.body).flatMap((x) => {
    const info = c.wdoc.comments.get(x.id);
    return info === undefined ? [] : [info];
  });
}

/** The thread the op's key names, else the one whose comments hold its words, after folding; the refusal for none or several. */
function pickThread(
  c: Context,
  op: Extract<CommentOp, { op: "reply_comment" | "resolve_comment" | "delete_comment" }>,
  t: Target,
): Found<CommentInfo> {
  const shown = listed(c, t);
  const roots = [...new Set(shown.map((x) => rootOf(c.wdoc, x.id)))];
  const own = op.key === undefined ? undefined : c.wdoc.comments.get(rootOf(c.wdoc, idOf(op.key)));
  if (own !== undefined && roots.includes(own.id)) return found(own);
  const want = foldMap(op.comment.trim()).folded;
  const hits = roots.flatMap((root) => {
    const hit = threadOf(c.wdoc, root).find((x) =>
      foldMap(commentText(c.wdoc, x.id)).folded.includes(want),
    );
    const info = c.wdoc.comments.get(root);
    return hit === undefined || info === undefined || want === "" ? [] : [{ info, hit }];
  });
  if (hits.length === 0) {
    const list: ListedComment[] = shown.map((x) => ({
      key: `cmt:${x.id}` as CommentKey,
      author: x.author,
      text: commentText(c.wdoc, x.id).slice(0, SHOWN),
    }));
    return refuse({
      code: "comment_not_found",
      anchor: t.anchor,
      comment: op.comment,
      listed: list,
    });
  }
  const chosen = hits.length === 1 ? hits[0] : hits[(op.occurrence ?? 0) - 1];
  if (chosen !== undefined) return found(chosen.info);
  return refuse({
    code: "ambiguous_occurrence",
    anchor: t.anchor,
    expect: op.comment,
    matches: hits.map((h, k) => ({
      occurrence: k + 1,
      before: `cmt:${h.hit.id} by ${h.hit.author}: `,
      match: commentText(c.wdoc, h.hit.id).slice(0, SHOWN),
      after: "",
    })),
  });
}

/** The anchors of these comments' paragraphs, blocks of the comments story. */
function paragraphsOf(c: Context, thread: readonly CommentInfo[]): AnchorId[] {
  const at = new Set(thread.flatMap((x) => x.blocks.map((b) => b.at)));
  return c.bound.stories.flatMap((s) =>
    s.story.scope !== "cmt"
      ? []
      : s.story.blocks.flatMap((b, i) => {
          const anchor = s.anchors[i];
          return b.source.k === "p" && at.has(b.source.para.at) && anchor !== undefined
            ? [anchor]
            : [];
        }),
  );
}

function resolveReword(
  c: Context,
  op: Extract<CommentOp, { op: "reword_comment" }>,
  t: Target,
  base: Omit<PlanBase, "notes">,
): Found<RewordPlan> {
  const comment = c.wdoc.comments.get(idOf(op.key));
  const shown = listed(c, t).some((x) => x.id === comment?.id);
  const blocks = comment === undefined ? [] : paragraphsOf(c, [comment]);
  if (comment === undefined || !shown || blocks.length === 0)
    return refuse({ code: "comment_not_found", anchor: t.anchor, comment: op.key, listed: [] });
  const bad = textProblem(op.text, base.index, c.literal);
  if (bad !== null) return bad;
  if (commentText(c.wdoc, comment.id) === op.text)
    return refuse({ code: "no_change", index: base.index, why: "same_text" });
  return found({ ...base, k: "reword", notes: [], comment, text: op.text, blocks });
}

export function resolveComment(
  c: Context,
  op: CommentOp,
  index: number,
  id: OpId,
): Found<CommentPlan> {
  const located = locateTarget(c, op.anchor);
  if (!located.ok) return located;
  const t = located.value;
  const scoped = op.op === "add_comment" || op.op === "reply_comment" || t.block.scope === "cmt" ? scopeProblem(c, t, index) : null;
  if (scoped !== null) return scoped;
  const base = { index, op: id, target: t, part: t.story.story.part };
  if (op.op === "add_comment") return resolveAdd(c, op, t, base);
  if (op.op === "reword_comment") return resolveReword(c, op, t, base);
  const thread = pickThread(c, op, t);
  if (!thread.ok) return thread;
  const root = thread.value;
  if (op.op === "delete_comment") {
    const reply = op.key === undefined ? undefined : c.wdoc.comments.get(idOf(op.key));
    const first = reply ?? root;
    const thread = withReplies(c.wdoc, first.id);
    return found({
      ...base,
      k: "unthread",
      notes: [],
      root: first,
      thread,
      blocks: paragraphsOf(c, thread),
    });
  }
  if (op.op === "resolve_comment") {
    const done = op.reopen !== true;
    return root.resolved === done
      ? refuse({ code: "no_change", index, why: done ? "already_resolved" : "already_open" })
      : found({ ...base, k: "resolve", notes: [], root, thread: threadOf(c.wdoc, root.id), done });
  }
  const bad = textProblem(op.text, index, c.literal);
  const n = c.wdoc.stories.find((s) => s.part === base.part)?.named;
  const ids = threadOf(c.wdoc, root.id).map((x) => x.id);
  const kept = n === undefined ? null : keptStart(n, ids);
  const notes: ReceiptNote[] =
    kept === null
      ? []
      : [
          {
            note: "thread_moved",
            anchor: t.anchor,
            words: kept.words.trim(),
            ...(kept.ends === true ? { ends: true as const } : {}),
          },
        ];
  return bad ?? found({ ...base, k: "reply", notes, text: op.text, root });
}
