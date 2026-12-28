// The applied receipt: every fact re-read from the reopened draft, so the result says what the file holds: each op's
// evidence, each block that differs from the draft before at its place, what is proven of each part.
import type {
  AskedChange,
  ChangedUnit,
  DocState,
  OpEffect,
  SurfaceFact,
} from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import type {
  AnchorId,
  DocOp,
  FormatOp,
  OpId,
  PartName,
  RevisionKey,
  StoryScope,
  ToolActor,
} from "@agentic-office/types";
import { wordCounts } from "../../core/card/index.ts";
import {
  byAnchor,
  differences,
  shownStories,
  type Difference,
  type Shown,
} from "../../core/checks/index.ts";
import { packageParts } from "../../core/opc/index.ts";
import { viewOf } from "../../core/projection/index.ts";
import { count, formatAsked, replaceAsked } from "./asked.ts";
import { isFormat } from "./format.ts";
import { holdingOf, kept } from "./kept.ts";
import { lineOf, markedBlocks } from "./lines.ts";
import { reviewDiffs } from "./reviews.ts";

function askedOf(
  op: DocOp,
  id: OpId,
  before: ReadonlyMap<AnchorId, Shown>,
  after: ReadonlyMap<AnchorId, Shown>,
  effect: OpEffect,
  actor: ToolActor,
  holding: ReadonlySet<RevisionKey>,
): AskedChange {
  const text = (m: ReadonlyMap<AnchorId, Shown>, a: AnchorId): string => m.get(a)?.text ?? "";
  if (isFormat(op)) return formatAsked(op, id, before);
  if (op.op === "replace_text")
    return replaceAsked(op, id, before, after, kept(op, after.get(op.anchor), actor, holding));
  if (op.op === "insert_blocks") {
    const anchors = effect.inserted.filter((i) => i.op === id).map((i) => i.anchor);
    const now = anchors.map((a) => text(after, a)).join("\n");
    return {
      op: id,
      kind: op.op,
      anchors,
      evidence: {
        before: "",
        after: now,
        matched: null,
        landedAs: { insertedWords: wordCounts("", now).inserted, deletedWords: 0 },
        kept: [],
      },
    };
  }
  if (op.op === "delete_blocks") {
    const anchors = op.targets.map((t) => t.anchor);
    // What the op took: a paragraph's text, a row's or a table's cells', a column's paragraphs', and the text of a
    // last paragraph it emptied, which keeps a note's own mark.
    const emptied = effect.changed.filter((c) => c.op === id);
    const was = [...effect.deleted, ...emptied.map((c) => ({ ...c, text: c.before }))]
      .filter((d) => d.op === id && d.text !== "")
      .map((d) => d.text)
      .join("\n");
    const now = emptied.flatMap((c) => (c.after === "" ? [] : [c.after])).join("\n");
    return {
      op: id,
      kind: op.op,
      anchors,
      evidence: {
        before: was,
        after: now,
        matched: null,
        landedAs: { insertedWords: 0, deletedWords: wordCounts(was, now).deleted },
        kept: [],
      },
    };
  }
  return laterAsked(op, id, before, after, effect);
}

/** A revert, a review, a comment or a construct op, which writes no words of its own. */
function laterAsked(
  op: Exclude<DocOp, FormatOp | { op: "replace_text" | "insert_blocks" | "delete_blocks" }>,
  id: OpId,
  before: ReadonlyMap<AnchorId, Shown>,
  after: ReadonlyMap<AnchorId, Shown>,
  effect: OpEffect,
): AskedChange {
  switch (op.op) {
    case "revert_ops":
      return revertAsked(id, []);
    case "review_revisions":
      return { ...revertAsked(id, opDifferences(id, before, after, effect)), kind: op.op };
    case "add_comment":
    case "reply_comment":
    case "resolve_comment":
    case "delete_comment":
      return commentAsked(op, id, before, effect);
    case "fill_slot":
    case "fill_place":
    case "insert_note":
    case "set_link":
    case "set_control":
    case "add_bookmark":
    case "set_custom_xml":
    case "set_check":
    case "set_alt":
    case "set_picture":
    case "make_style":
    case "set_chart":
    case "set_equation":
    case "set_ref":
    case "set_box":
    case "set_properties":
    case "set_table":
    case "set_section":
    case "update_toc":
      return constructAsked(op, id, before, after, effect);
  }
}

/** A construct op: the blocks it changed or inserted, with the first one's text before and after. */
function constructAsked(
  op: DocOp,
  id: OpId,
  before: ReadonlyMap<AnchorId, Shown>,
  after: ReadonlyMap<AnchorId, Shown>,
  effect: OpEffect,
): AskedChange {
  const diffs = opDifferences(id, before, after, effect);
  const named = "anchor" in op ? [op.anchor] : [];
  // A set_section's made stories follow its anchor in its `make` order, so a later batch can name them (SetSection).
  const made = (effect.made ?? []).filter((m) => m.op === id).map((m) => m.anchor);
  const anchors = [...new Set([...named, ...made, ...diffs.map((d) => d.anchor)])];
  const first = anchors[0];
  const was = first === undefined ? "" : (before.get(first)?.text ?? "");
  const now = first === undefined ? "" : (after.get(first)?.text ?? "");
  const w = wordCounts(was, now);
  return {
    op: id,
    kind: op.op,
    anchors,
    evidence: {
      before: was,
      after: now,
      matched: null,
      landedAs: { insertedWords: w.inserted, deletedWords: w.deleted },
      kept: [],
    },
  };
}

/** The blocks one op changed, inserted or deleted, as differences. */
function opDifferences(
  id: OpId,
  before: ReadonlyMap<AnchorId, Shown>,
  after: ReadonlyMap<AnchorId, Shown>,
  effect: OpEffect,
): Difference[] {
  const of = (a: AnchorId, change: Difference["change"]): Difference => ({
    anchor: a,
    change,
    before: before.get(a) ?? null,
    after: after.get(a) ?? null,
  });
  return [
    ...effect.changed.filter((c) => c.op === id).map((c) => of(c.anchor, "text")),
    ...effect.inserted.filter((c) => c.op === id).map((c) => of(c.anchor, "inserted")),
    ...(effect.copied ?? [])
      .filter((c) => c.op === id)
      .flatMap((c) => c.anchors.map((a) => of(a, "inserted"))),
    ...(effect.made ?? []).filter((m) => m.op === id).map((m) => of(m.anchor, "inserted")),
    ...effect.deleted.filter((c) => c.op === id).map((c) => of(c.anchor, "deleted")),
  ];
}

/** A comment write leaves the block's text as it was: its evidence is the block's text and the match. */
function commentAsked(
  op: Extract<
    DocOp,
    { op: "add_comment" | "reply_comment" | "resolve_comment" | "delete_comment" }
  >,
  id: OpId,
  before: ReadonlyMap<AnchorId, Shown>,
  effect: OpEffect,
): AskedChange {
  const was = before.get(op.anchor)?.text ?? "";
  const written = effect.comments.find((c) => c.op === id);
  const of =
    op.op === "add_comment"
      ? op.exact === true
        ? count(was, op.expect)
        : count(foldMap(was).folded, foldMap(op.expect).folded)
      : 0;
  return {
    op: id,
    kind: op.op,
    anchors: [op.anchor],
    evidence: {
      before: was,
      after: was,
      matched: of === 0 ? null : { occurrence: op.occurrence ?? 1, of },
      landedAs: { insertedWords: 0, deletedWords: 0 },
      kept: written === undefined ? [] : [`cmt:${written.id}`],
    },
  };
}

export function revertAsked(id: OpId, changed: readonly Difference[]): AskedChange {
  let inserted = 0;
  let deleted = 0;
  for (const d of changed) {
    const w = wordCounts(d.before?.text ?? "", d.after?.text ?? "");
    inserted += w.inserted;
    deleted += w.deleted;
  }
  return {
    op: id,
    kind: "revert_ops",
    anchors: changed.map((d) => d.anchor),
    evidence: {
      before: "",
      after: "",
      matched: null,
      landedAs: { insertedWords: inserted, deletedWords: deleted },
      kept: [],
    },
  };
}

export function changedUnits(diffs: readonly Difference[], actor: ToolActor): ChangedUnit[] {
  return diffs.map((d): ChangedUnit => {
    const place = (d.after ?? d.before)?.place ?? { under: null, nth: 0 };
    if (d.change === "inserted")
      return { change: "inserted", anchor: d.anchor, place, after: d.after?.text ?? "", actor };
    if (d.change === "deleted")
      return { change: "deleted", anchor: d.anchor, place, before: d.before?.text ?? "", actor };
    return {
      change: "text",
      anchor: d.anchor,
      place,
      before: d.before?.text ?? "",
      after: d.after?.text ?? "",
      actor,
    };
  });
}

/** What is proven about each story and each other part, by comparing the drafts before and after. */
export function surfacesOf(
  before: DocState,
  after: DocState,
  diffs: readonly Difference[],
  also: readonly StoryScope[] = [],
): SurfaceFact[] {
  const touched = new Set([...diffs.map((d) => (d.after ?? d.before)?.scope), ...also]);
  const text = (state: DocState): Map<PartName, string | null> =>
    new Map(packageParts(state.doc).map((p) => [p.name, p.xml?.text ?? null]));
  const was = text(before);
  const now = text(after);
  const out: SurfaceFact[] = [];
  const storyParts = new Set<PartName>();
  for (const story of viewOf(after.doc).stories) {
    storyParts.add(story.part);
    if (touched.has(story.scope))
      out.push({ surface: { story: story.scope }, state: "proven_changed", proof: "block_diff" });
    else
      out.push({
        surface: { story: story.scope },
        state: "proven_unchanged",
        proof: was.get(story.part) === now.get(story.part) ? "bytes_equal" : "blocks_equal",
      });
  }
  for (const [part, content] of now) {
    if (storyParts.has(part)) continue;
    const same = was.has(part) && was.get(part) === content && content !== null;
    out.push(
      same
        ? { surface: { part }, state: "proven_unchanged", proof: "bytes_equal" }
        : { surface: { part }, state: "not_proven" },
    );
  }
  return out;
}

/** The blocks' lines by line, or null when they are not all text blocks whose texts by line are `text`. */
function linesOf(
  blocks: ReturnType<typeof markedBlocks>,
  anchors: readonly AnchorId[],
  text: string,
): string | null {
  const plain = anchors.map((a) => blocks.get(a)?.text ?? null);
  if (text === "" || plain.includes(null) || plain.join("\n") !== text) return null;
  return anchors.map((a) => lineOf(blocks, a, "")).join("\n");
}

/**
 * Each op's now and before lines as the line prints them: an insert's new blocks, a delete's targets, or the one
 * block whose text `after` and `before` are. Absent where it reads as the match text, which is what gets compared.
 */
function withLines(
  asked: readonly AskedChange[],
  before: DocState,
  after: DocState,
): AskedChange[] {
  const now = markedBlocks(after);
  const was = markedBlocks(before);
  return asked.map((x) => {
    // An insert's after is its new blocks' texts by line, a delete's before its targets'; another op's, its first
    // block's text.
    const one = x.anchors.slice(0, 1);
    const marked = linesOf(now, x.kind === "insert_blocks" ? x.anchors : one, x.evidence.after);
    const markedBefore = linesOf(
      was,
      x.kind === "delete_blocks" ? x.anchors : one,
      x.evidence.before,
    );
    return {
      ...x,
      evidence: {
        ...x.evidence,
        ...(marked === null || marked === x.evidence.after ? {} : { marked }),
        ...(markedBefore === null || markedBefore === x.evidence.before ? {} : { markedBefore }),
      },
    };
  });
}

/** A review's blocks (reviews.ts) and the first one's text after it, as a write shows its block. */
const reviewed = (x: AskedChange, diffs: readonly Difference[]): AskedChange => ({
  ...x,
  anchors: diffs.map((d) => d.anchor),
  evidence: { ...x.evidence, after: diffs[0]?.after?.text ?? "" },
});

/**
 * The facts of a batch: each op's evidence, the blocks that differ, and the surfaces. `decided`: the revisions its
 * decisions took. `marks`: lineMarks is on.
 */
export function batchFacts(
  ops: readonly DocOp[],
  firstOp: number,
  before: DocState,
  after: DocState,
  effect: OpEffect,
  actor: ToolActor,
  o: { readonly decided: ReadonlySet<RevisionKey>; readonly marks: boolean },
): {
  readonly asked: AskedChange[];
  readonly diffs: Difference[];
  readonly scopes: ReadonlyMap<AnchorId, StoryScope>;
} {
  const b = byAnchor(shownStories(before) ?? []);
  const a = byAnchor(shownStories(after) ?? []);
  const holding = holdingOf(before, after);
  const diffs = differences(b, a, o.decided);
  const mine = reviewDiffs(ops, firstOp, before, diffs, effect);
  const asked = ops.map((op, k) => {
    const x = askedOf(op, (firstOp + k) as OpId, b, a, effect, actor, holding);
    return x.kind === "review_revisions" ? reviewed(x, mine(k)) : x;
  });
  return {
    asked: o.marks ? withLines(asked, before, after) : asked,
    diffs,
    scopes: new Map([...a].map(([anchor, x]) => [anchor, x.scope])),
  };
}
