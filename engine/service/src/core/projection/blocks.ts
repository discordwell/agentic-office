// A view block as the contracts' ProjectedBlock: anchors bound, pending changes marked as the viewer's own or not,
// and comments with their threads.
import type {
  GridCell,
  PendingChange,
  ProjectedBlock,
  ProtectedPart,
  ProjectedComment,
  TextBlock,
} from "@agentic-office/contracts";
import type { AnchorId, CommentKey, ToolActor } from "@agentic-office/types";
import type { BoundStory } from "../anchors/bind.ts";
import { keptWith, sameAsBefore } from "../kept.ts";
import { styleMarksOf } from "../marks/index.ts";
import { moveParts, paneChanges } from "../revisions/registry/index.ts";
import { wordsDigest, type CommentInfo, type WDoc } from "../wml/index.ts";
import { struckRanges } from "../comments/visible.ts";
import { commentsListed, type LeftOutRow, type ViewBlock, type ViewBody, type ViewText } from "./model.ts";
import type { RawPending } from "./present.ts";
import { editabilityOf, shutBox } from "./policy.ts";
import { present } from "./present.ts";

const commentTexts = new WeakMap<WDoc, Map<string, string>>();

/** A comment's text as the agent reads it: its paragraphs' match texts, joined by spaces. */
export function commentText(wdoc: WDoc, id: string): string {
  let cache = commentTexts.get(wdoc);
  if (cache === undefined) {
    cache = new Map();
    commentTexts.set(wdoc, cache);
  }
  const hit = cache.get(id);
  if (hit !== undefined) return hit;
  const blocks = wdoc.comments.get(id)?.blocks ?? [];
  const text = blocks.map((p) => present(p.pieces, wdoc).text).join(" ");
  cache.set(id, text);
  return text;
}

const key = (id: string): CommentKey => `cmt:${id}` as CommentKey;

/**
 * How a person made a comment ao set aside a change in her own: resolved it, or edited its words, which the set-aside
 * part keeps the digest of; null while it is as ao wrote it, and for every other comment.
 */
export function madeHers(wdoc: WDoc, c: CommentInfo): "resolved" | "edited" | null {
  if (c.aside === null) return null;
  if (c.resolved) return "resolved";
  const sha256 = c.aside.sha256;
  return sha256 !== null && wordsDigest(commentText(wdoc, c.id)) !== sha256 ? "edited" : null;
}

/** The reviewer's own date of a comment ao set aside a change in, while it is as ao wrote it; null for any other. */
export const asideDate = (wdoc: WDoc, c: CommentInfo): string | null =>
  c.aside === null || madeHers(wdoc, c) !== null ? null : c.aside.date;

/** A set-aside comment's flag, for its projection; nothing for any other. */
const asideOf = (wdoc: WDoc, c: CommentInfo): Pick<ProjectedComment, "aside"> =>
  asideDate(wdoc, c) === null ? {} : { aside: true };

/**
 * A thread on deleted words quotes those words, and says whether Word shows it (comments/visible.ts): a range that
 * takes in a kept word beside them for Word's sake quotes the deleted words alone, as the agent's comment line did.
 */
function commentsOf(wdoc: WDoc, body: ViewBody): ProjectedComment[] {
  return commentsListed(body).map((c) => {
    const info = wdoc.comments.get(c.id);
    const parent = info?.replyTo ?? null;
    const struck = parent === null ? struckRanges(wdoc).get(c.id) : undefined;
    return {
      key: key(c.id),
      author: info?.author ?? "",
      quote: struck?.quote ?? c.quote,
      text: commentText(wdoc, c.id),
      replyTo: parent === null ? null : key(parent),
      resolved: info?.resolved ?? false,
      ...(parent === null && info !== undefined ? asideOf(wdoc, info) : {}),
      ...(struck === undefined
        ? {}
        : {
            struck: {
              kept: struck.kept,
              ...(struck.kept !== null && struck.stays ? { stays: true as const } : {}),
            },
          }),
    };
  });
}

/** A pending change as a block lists it, with no place: its words' place is in a paragraph's text. */
const yours = ({ at: _place, ...p }: RawPending, viewer: ToolActor): PendingChange => ({
  ...p,
  yours: p.author === viewer.author,
});

/**
 * A text block's pending changes, each that is part of another's tracked change naming it, as Word's pane does; a
 * move once, at its words where they land. Its own insertions and deletions keep their place in its text; one carried from a
 * paragraph deleted before it has none here.
 */
function pendingOf(body: ViewText, viewer: ToolActor, wdoc: WDoc): PendingChange[] {
  const changes = paneChanges(wdoc);
  const parts = moveParts(wdoc);
  return body.pending.flatMap((own) => {
    if (parts.has(own.key)) return [];
    const on = body.pending.filter((x) => parts.get(x.key) === own.key);
    const p = on.length === 0 ? own : { ...own, text: [own, ...on].map((x) => x.text).join("") };
    const change = changes.get(p.key);
    const placed = p.at === undefined || p.carried === true ? {} : { at: p.at };
    return [
      change === undefined || change === p.key
        ? { ...yours(p, viewer), ...placed }
        : { ...yours(p, viewer), change, ...placed },
    ];
  });
}

/** Rows left out of the view as RowBlock lists them: each its row_deletion, then the changes it holds. */
function leftOutOf(rows: readonly LeftOutRow[], viewer: ToolActor): PendingChange[] {
  return rows.flatMap((r) => [r.deletion, ...r.holds]).map((p) => yours(p, viewer));
}

/** The cell at view index i as its row's grid names it. */
function gridCell(bs: BoundStory, i: number, viewer: ToolActor): GridCell {
  const body = bs.story.blocks[i]?.body;
  if (body?.k !== "cell") throw new RangeError(`block ${i} is not a cell`);
  return {
    anchor: anchorAt(bs, i),
    column: body.column,
    span: body.span,
    continues: body.continues === null ? null : anchorAt(bs, body.continues),
    pending: body.pending === null ? null : yours(body.pending, viewer),
  };
}

function anchorAt(bs: BoundStory, i: number): AnchorId {
  const a = bs.anchors[i];
  if (a === undefined) throw new RangeError(`no block ${i} in the ${bs.story.scope} story`);
  return a;
}

const textBlock = keptWith<TextBlock>();
const listed = sameAsBefore<TextBlock>();
const other = sameAsBefore<ProjectedBlock>();

/** `parts`: what the document's policy protects (policy.ts). `marks`: the line shows marks (lineMarks). */
export function textBlockOf(
  bs: BoundStory,
  i: number,
  wdoc: WDoc,
  viewer: ToolActor,
  parts: readonly ProtectedPart[],
  marks = false,
): TextBlock {
  const b = bs.story.blocks[i];
  if (b === undefined || b.body.k !== "text") throw new RangeError(`block ${i} is not text`);
  const body = b.body;
  const para = b.source.k === "p" ? b.source.para : null;
  const anchor = anchorAt(bs, i);
  const editable = editabilityOf(b.editable, b.scope, parts);
  const styleMarks = marks ? styleMarksOf(wdoc.sheet, para) : null;
  const table = body.cell === null ? null : anchorAt(bs, body.cell.table);
  const made = (): TextBlock => ({
    anchor,
    scope: b.scope,
    ordinal: b.ordinal,
    place: b.place,
    editable,
    kind: b.kind === "heading" || b.kind === "list_item" ? b.kind : "paragraph",
    text: body.text,
    inline: body.inline,
    ...(body.opens === undefined ? {} : { opens: body.opens }),
    ...(styleMarks === null ? {} : { styleMarks }),
    style: body.style,
    headingLevel: body.headingLevel,
    list: body.list,
    inCell:
      body.cell === null || table === null ? null : { table, row: body.cell.row, column: body.cell.column },
    facts: body.facts,
    pending: pendingOf(body, viewer, wdoc),
    comments: commentsOf(wdoc, body),
  });
  // Changes and comments say what stands elsewhere in the file too.
  if (body.pending.length > 0 || body.comments.length > 0) return listed(body, made());
  const why = editable.edit ? null : editable.why;
  return textBlock(body, [anchor, b.scope, b.ordinal, b.place.under, b.place.nth, editable.edit, why, b.kind, styleMarks, table], made);
}

export function projectedBlock(
  bs: BoundStory,
  i: number,
  wdoc: WDoc,
  viewer: ToolActor,
  parts: readonly ProtectedPart[],
  marks = false,
): ProjectedBlock {
  const b = bs.story.blocks[i];
  if (b === undefined) throw new RangeError(`no block ${i} in the ${bs.story.scope} story`);
  return b.body.k === "text" ? textBlockOf(bs, i, wdoc, viewer, parts, marks) : other(b.body, otherBlock(bs, i, b, b.body, wdoc, viewer, parts));
}

function otherBlock(
  bs: BoundStory,
  i: number,
  b: ViewBlock,
  body: Exclude<ViewBody, { readonly k: "text" }>,
  wdoc: WDoc,
  viewer: ToolActor,
  parts: readonly ProtectedPart[],
): ProjectedBlock {
  const base = {
    anchor: anchorAt(bs, i),
    scope: b.scope,
    ordinal: b.ordinal,
    place: b.place,
    editable: editabilityOf(b.editable, b.scope, parts),
  };
  switch (body.k) {
    case "table":
      return {
        ...base,
        kind: "table",
        rows: body.rows,
        columns: body.columns,
        headerRow: body.headerRow,
        merged: body.merged,
        style: body.style,
      };
    case "row": {
      const after = leftOutOf(body.deletedAfter, viewer);
      return {
        ...base,
        kind: "row",
        table: anchorAt(bs, body.table),
        cells: body.cells.map((c) => c.map((k) => anchorAt(bs, k))),
        grid: body.grid.map((k) => gridCell(bs, k, viewer)),
        header: body.header,
        pending: [
          ...leftOutOf(body.deletedBefore, viewer),
          ...body.pending.map((p) => yours(p, viewer)),
        ],
        ...(after.length === 0 ? {} : { after }),
      };
    }
    case "cell": {
      const { anchor: _self, ...cell } = gridCell(bs, i, viewer);
      return {
        ...base,
        kind: "cell",
        table: anchorAt(bs, body.table),
        row: anchorAt(bs, body.row),
        ...cell,
      };
    }
    case "opaque":
      return {
        ...base,
        kind: "opaque",
        construct: body.construct,
        description: body.description,
        altText: body.altText,
        ...(body.alt === undefined ? {} : { alt: body.alt }),
        ...(body.words === undefined ? {} : { words: body.words }),
        ...(body.plain === undefined || shutBox(bs.story, parts) ? {} : { plain: body.plain }),
        ...(body.comments === undefined ? {} : { comments: commentsOf(wdoc, body) }),
      };
    case "section_mark":
      return { ...base, kind: "section_mark", facts: body.facts };
  }
}
