// insert_blocks resolved: the element the new paragraphs go beside, the block each copies its properties from, and
// the anchor each new block follows in reading order (core/anchors/inherit.ts places it by that anchor).
import { resolveNewLinks, type LinkSpan } from "../constructs/new-links.ts";
import type { ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, InsertBlocks, NewBlock, OpId, PartName, StoryScope } from "@agentic-office/types";
import { styleMarksOf } from "../marks/index.ts";
import { editabilityOf, storyPart } from "../projection/policy.ts";
import type { NewRuns } from "../revisions/write/blocks.ts";
import { heldByRuns } from "../revisions/write/own-runs.ts";
import {
  effectiveProps,
  marksOf,
  nextStyle,
  paragraphStyleName,
  readRunProps,
  type RunProps,
} from "../styles/index.ts";
import type { Definition } from "../styles/define.ts";
import { runsToLeft } from "../styles/direction.ts";
import { child, type WPara } from "../wml/index.ts";
import { formatFor, runsOf } from "./marked.ts";
import {
  blockText,
  found,
  locateTarget,
  noteMark,
  refuse,
  type Context,
  type Found,
  type Target,
} from "./targets.ts";
import { markupIn } from "./text.ts";
import { PARAGRAPH_BREAK } from "./diff.ts";
import { copiesOf, type FieldCopy } from "./field-copy.ts";
import { deletes, rewrittenIn } from "./rewritten.ts";
import { ownLevel, lineKind, tabLook, usualLook, type UsualLook } from "./usual.ts";
import { anchorAtPath, notText, placeBefore, type Place } from "./place.ts";
import { heldBreak, type HeldBreak } from "./held-break.ts";
import type { NewPara } from "./contents-lines.ts";
import type { NewMark } from "./contents-written.ts";
import { newCaption } from "./new-caption.ts";
import { newContents } from "./new-contents.ts";
import { newPicture, type PlacedPicture } from "./new-picture.ts";
import { breaksAt } from "./section.ts";
import { blocksProblem, isTableBlock } from "./table-blocks.ts";
import { frameAround } from "./framed.ts";
import { rowKeep } from "./table-cells.ts";
import { resolveTableInsert, type TableInsertPlan } from "./table-insert.ts";

export interface NewParagraph {
  readonly text: string;
  readonly like: WPara | null;
  readonly likeAnchor: AnchorId | null;
  /** Set when the paragraph takes this style (null: the default style) with its usual look, not `like`'s properties. */
  readonly style?: string | null;
  readonly look?: UsualLook;
  /**
   * `text` as the pieces the agent marked, each with what it sets on the like block's mark properties; "own" for a
   * paragraph moved here (NewBlock.moved).
   */
  readonly runs?: NewRuns;
  /** A section break's (NewBlock.section): the paragraph is empty and ends a section (section-breaks.ts). */
  readonly section?: NonNullable<NewBlock["section"]>;
  /** The markup of a copy of each field `text` names (NewBlock.fields, field-copy.ts). */
  readonly copies?: ReadonlyMap<string, FieldCopy>;
  /** The picture that is all it holds, whose token `text` is (NewBlock.picture). */
  readonly picture?: PlacedPicture;
  /** Its runs as markup, which show `text`. */
  readonly markup?: string;
  /** Not a paragraph but a control of this id that holds these, one block (new-contents.ts controlXml). */
  readonly control?: { readonly id: number; readonly paras: readonly NewPara[] };
  /** A section break that the place holds goes into a paragraph after it. */
  readonly alone?: true;
}

/** The blocks one of the batch's becomes, the bookmarks they lead to, and the styles they take that the file lacks. */
export interface NewLines {
  readonly blocks: readonly NewParagraph[];
  readonly marks: readonly NewMark[];
  readonly defines: readonly Definition[];
}

export interface InsertPlan {
  readonly k: "insert";
  readonly index: number;
  readonly op: OpId;
  readonly target: Target;
  readonly where: "before" | "after";
  readonly part: PartName;
  /** The token index of the element the new paragraphs go before or after. */
  readonly element: number;
  readonly blocks: readonly NewParagraph[];
  readonly afterAnchor: AnchorId | null;
  /** The cell the new paragraphs go first in, when they go before a cell's first block. */
  readonly into?: AnchorId | null;
  /** The header or footer they go first in, when they go before its first block. */
  readonly top?: StoryScope;
  readonly notes: readonly ReceiptNote[];
  /** By block: the links on its words (NewBlock.links), in text order. Absent: none (a compare's redline). */
  readonly links?: readonly (readonly LinkSpan[])[];
  /** false: a later insert of the batch at the same place ends the container, so this one keeps no end mark. */
  readonly ends?: false;
  /** With a section break among the blocks: the section properties of the section they go into, and its mark. */
  readonly section?: { readonly sect: number; readonly mark: AnchorId | null };
  /** The section break its place's paragraph holds, which its last paragraph takes (held-break.ts). */
  readonly holds?: HeldBreak;
  /** The bookmarks a new list of contents leads to, and the styles the file lacks. */
  readonly marks?: readonly NewMark[];
  readonly defines?: readonly Definition[];
}

/** A unit or section mark stands for the paragraph that holds it, by that paragraph's anchor where it shows text. */
function positionOf(t: Target): Found<{ readonly at: Target; readonly element: number }> {
  const s = t.block.source;
  if (s.k === "row")
    return refuse(
      notText(
        t,
        "cells",
        "a row anchor takes `cells`, one text per cell; a cell anchor a column's",
      ),
    );
  if (s.k === "tbl") return found({ at: t, element: s.table.at });
  if (s.k === "sdt") return found({ at: t, element: s.sdt.at });
  if (s.k === "p") return found({ at: t, element: s.para.held?.at ?? s.para.at });
  const anchor = anchorAtPath(t, t.block.path.slice(0, -1));
  // On a paragraph of its own, as a cover's text box or a section break a save writes: the paragraph is the place.
  const i = anchor === null ? -1 : t.story.anchors.indexOf(anchor);
  const block = t.story.story.blocks[i];
  const element = s.para.held?.at ?? s.para.at;
  if (anchor === null || block === undefined) return found({ at: t, element });
  return found({ at: { anchor, story: t.story, index: i, block }, element });
}

interface Like {
  /** A list item the new block copies whole, in its list; null otherwise. */
  readonly like: WPara | null;
  readonly anchor: AnchorId | null;
  readonly style: string;
  /** Set when the block takes this style (null: the default style) with its usual look. */
  readonly next?: string | null;
  readonly look?: UsualLook;
  /** The style is the anchor style's w:next: the receipt says so. */
  readonly byNext?: true;
}

/** Where a new paragraph goes, for the usual look of its style there (usual.ts). */
interface Spot {
  readonly part: PartName;
  readonly inCell: boolean;
  readonly at: number;
  readonly after: boolean;
  readonly rewritten: ReadonlySet<number>;
}

/**
 * The block a new paragraph takes its style from: `like`, or the anchor. After the anchor with no `like`, a style
 * whose w:next names another style gives that style, as Enter at the end of a paragraph does in Word. The
 * paragraph takes its style's usual look there, not the like block's own; a list item is copied whole, in its
 * list.
 */
function likeOf(
  c: Context,
  t: Target,
  block: InsertBlocks["blocks"][number],
  index: number,
  k: number,
  where: InsertBlocks["where"],
  spot: Spot,
): Found<Like> {
  const sheet = c.wdoc.sheet;
  const usual = (id: string | null): UsualLook =>
    usualLook(c.wdoc, spot.part, id, spot.inCell, {
      at: spot.at,
      after: spot.after,
      kind: lineKind((block.text ?? "").replaceAll("⇥", "\t"), true),
      rewritten: spot.rewritten,
    });
  const like = block.like;
  const anchor = like ?? (t.block.source.k === "p" ? t.anchor : null);
  if (anchor === null)
    return found({
      like: null,
      anchor: null,
      style: "",
      next: null,
      look: usual(sheet.defaultParagraph),
    });
  const located = locateTarget(c, anchor);
  if (!located.ok) return located;
  const b = located.value.block;
  if (
    b.source.k !== "p" ||
    b.body.k !== "text" ||
    located.value.story.story.part !== t.story.story.part
  )
    return refuse({
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}].blocks[${k}].like`,
          problem: `{${anchor}} is not a paragraph, heading or list item of this story`,
          expected: "the anchor of a paragraph, heading or list item",
          didYouMean: null,
        },
      ],
    });
  const next =
    like === undefined && where === "after" ? nextStyle(sheet, b.source.para.styleId) : null;
  if (next !== null)
    return found({
      like: null,
      anchor,
      style: paragraphStyleName(sheet, next),
      next: next === sheet.defaultParagraph ? null : next,
      look: usual(next),
      byNext: true,
    });
  // Its own style's name: the view shows a cell paragraph's table style.
  const shown = paragraphStyleName(sheet, b.source.para.styleId);
  if (b.source.para.numPr !== null || (block.copy === true && like !== undefined))
    return found({ like: b.source.para, anchor, style: shown });
  const own = b.source.para.styleId ?? sheet.defaultParagraph;
  const look = usual(own);
  const level = like === undefined ? "" : ownLevel(c.wdoc, spot.part, b.source.para);
  return found({
    like: null,
    anchor,
    style: shown,
    next: own === sheet.defaultParagraph ? null : own,
    look: { ...look, pPr: `${look.pPr}${level}` },
  });
}

/** An insertion into a story the model may not change. */
export function storyClosed(c: Context, t: Target): RefusalReason | null {
  const editable = editabilityOf(t.story.story.editable, t.block.scope, c.parts);
  if (editable.edit) return null;
  return editable.why === "read_only_scope"
    ? { code: "read_only_scope", anchor: t.anchor, scope: t.block.scope }
    : { code: "protected_part", anchor: t.anchor, part: storyPart(t.story.story) };
}

/** What a new paragraph's run shows before its marks: the like block's mark properties under its style. */
function markProps(c: Context, t: Target, like: Like): RunProps {
  const n = c.wdoc.stories.find((s) => s.scope === t.block.scope)?.named;
  const para = like.like;
  const pPr = para === null || n === undefined ? -1 : child(n, para.at, "w:pPr");
  const read = n === undefined || pPr < 0 ? null : readRunProps(n, child(n, pPr, "w:rPr"));
  const style = like.next ?? para?.styleId ?? c.wdoc.sheet.defaultParagraph;
  return effectiveProps(c.wdoc.sheet, style, read?.rStyle ?? null, read?.props ?? {});
}

/** A new paragraph's marked pieces, none when the agent marked nothing, or its own runs where it is moved here. */
function markedRuns(
  c: Context,
  t: Target,
  text: string,
  b: InsertBlocks["blocks"][number],
  like: Like,
): Pick<NewParagraph, "runs"> {
  if (b.moved === true) return { runs: "own" };
  const sheet = c.wdoc.sheet;
  const style =
    like.next === undefined
      ? styleMarksOf(sheet, like.like)
      : marksOf(effectiveProps(sheet, like.next ?? sheet.defaultParagraph, null, {}));
  const runs = runsOf(text, 0, b.marks, style);
  if (runs === undefined) return {};
  const have = markProps(c, t, like);
  return {
    runs: runs.map((r) => ({
      text: r.text,
      format: r.marks === null ? null : formatFor(r.marks, have),
    })),
  };
}

/** Why a block is not the paragraph `like` names, moved: other words than it shows, or some that no run holds. */
function movedProblem(c: Context, like: Like, text: string, path: string): RefusalReason | null {
  const at = like.anchor === null ? null : locateTarget(c, like.anchor);
  const shown = at?.ok === true ? blockText(at.value.block) : null;
  if (like.like !== null && shown === text && heldByRuns(like.like)) return null;
  return {
    code: "invalid_input",
    issues: [
      {
        path,
        problem: "not the words of the paragraph `like` names, or an object among them",
        expected: "a paragraph moved with its words as they are, and changed after it",
        didYouMean: null,
      },
    ],
  };
}

/** The new paragraphs, each with its like block, and a style note for each block a style comes from. */
function newBlocks(
  c: Context,
  op: InsertBlocks,
  t: Target,
  index: number,
  element: number,
): Found<{ blocks: NewParagraph[]; notes: ReceiptNote[]; marks: NewMark[]; defines: Definition[] }> {
  const blocks: NewParagraph[] = [];
  const notes: ReceiptNote[] = [];
  const marks: NewMark[] = [];
  const defines: Definition[] = [];
  const body = t.block.body;
  const spot = {
    part: t.story.story.part,
    inCell: body.k === "text" && body.cell !== null,
    at: element,
    after: op.where === "after",
    rewritten: rewrittenIn(c, t.story.story.part),
  };
  const named = c.wdoc.stories.find((s) => s.scope === t.block.scope)?.named;
  const kept =
    named === undefined
      ? ""
      : `${spot.inCell ? rowKeep(named, element) : ""}${frameAround(named, element, spot.after, (p) => deletes(c, p, spot.part))}`;
  for (const [k, b] of op.blocks.entries()) {
    if (b.section !== undefined) {
      blocks.push({ text: "", like: null, likeAnchor: null, style: null, section: b.section });
      continue;
    }
    if (b.picture !== undefined) {
      const made = newPicture(c, t, b.picture, { where: op.where, index, k, at: element, inCell: spot.inCell });
      if (!made.ok) return made;
      blocks.push(made.value);
      continue;
    }
    const text = b.text ?? "";
    const path = `ops[${index}].blocks[${k}].text`;
    const at = { at: element, cell: spot.inCell, texts: text.split(PARAGRAPH_BREAK) };
    const made = copiesOf(c, t, b.fields, at, path);
    if (!made.ok) return made;
    const copies = made.value;
    // A copy's token is the one ⟦…⟧ the text may hold.
    const bare = [...copies.keys()].reduce((x, f) => x.replaceAll(f, " ".repeat(f.length)), text);
    // A paragraph moved whole takes its fields along, whose tokens its text shows (movedProblem).
    const markup =
      b.moved === true ? null : markupIn(bare, index, path, false, "", c.literal);
    if (markup !== null) return refuse(markup);
    // A block with links is written by the constructs, which copy no field.
    if (copies.size > 0 && op.blocks.some((x) => (x.links?.length ?? 0) > 0))
      return refuse({
        code: "invalid_input",
        issues: [
          {
            path,
            problem: "a field copied",
            expected: "no links in the same insert",
            didYouMean: null,
          },
        ],
      });
    if (b.contents !== undefined || b.caption !== undefined) {
      const at = { where: op.where, index, at: element };
      const made = b.contents === undefined ? newCaption(c, t, b.caption ?? {}, { ...b, text }, at) : newContents(c, t, b.contents, { ...b, text }, at);
      if (!made.ok) return made;
      blocks.push(...made.value.blocks);
      marks.push(...made.value.marks);
      defines.push(...made.value.defines);
      continue;
    }
    const like = likeOf(c, t, b, index, k, op.where, spot);
    if (!like.ok) return like;
    const unlike = b.moved === true ? movedProblem(c, like.value, text, path) : null;
    if (unlike !== null) return refuse(unlike);
    const { next } = like.value;
    const tabs =
      like.value.look !== undefined && text.includes("⇥")
        ? tabLook(c.wdoc, spot.part, next ?? c.wdoc.sheet.defaultParagraph, spot.inCell, spot.at)
        : null;
    const look =
      like.value.look === undefined
        ? undefined
        : {
            ...like.value.look,
            pPr: `${kept}${tabs?.tabs ?? ""}${like.value.look.pPr}`,
            ...(tabs === null ? {} : { tab: tabs.run }),
          };
    blocks.push({
      text,
      like: like.value.like,
      likeAnchor: like.value.anchor,
      ...(next === undefined ? {} : { style: next }),
      ...(look === undefined ? {} : { look }),
      ...markedRuns(c, t, text, b, like.value),
      ...(copies.size === 0 ? {} : { copies }),
    });
    const from = like.value.anchor;
    const note = like.value.byNext === true ? "next_style" : "style_inherited";
    // A line of words that run left stands at the right edge, whichever way its like is aligned (directions.ts).
    const shown = look?.words.filter((x) => x !== "left-aligned" || runsToLeft(text) !== true) ?? [];
    const words = shown.length === 0 ? {} : { look: shown };
    if (from !== null && !notes.some((n) => n.note === note && n.from === from))
      notes.push({ note, style: like.value.style, from, ...words });
  }
  return found({ blocks, notes, marks, defines });
}

export function resolveInsert(
  c: Context,
  op: InsertBlocks,
  index: number,
  id: OpId,
): Found<InsertPlan | TableInsertPlan> {
  const located = locateTarget(c, op.anchor);
  if (!located.ok) return located;
  const closed = storyClosed(c, located.value);
  if (closed !== null) return refuse(closed);
  const shape = blocksProblem(op, index, located.value.block.kind, c.literal);
  if (shape !== null) return refuse(shape);
  if (op.blocks.some(isTableBlock)) return resolveTableInsert(c, op, index, id, located.value);
  const position = positionOf(located.value);
  if (!position.ok) return position;
  const t = position.value.at;
  const s = t.block.source;
  if (op.where === "before" && s.k === "p" && noteMark(s.para) !== undefined)
    return refuse({
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}].where`,
          problem: `{${t.anchor}} starts a note, whose number stays first in it`,
          expected: `"after" this block, or an anchor further into the note`,
          didYouMean: null,
        },
      ],
    });
  if (op.blocks.length === 0)
    return refuse({
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}].blocks`,
          problem: "empty",
          expected: "at least one block",
          didYouMean: null,
        },
      ],
    });
  const after =
    op.where === "after" ? found<Place>({ after: t.anchor, into: null }) : placeBefore(t);
  if (!after.ok) return after;
  const made = newBlocks(c, op, t, index, position.value.element);
  if (!made.ok) return made;
  const element = position.value.element;
  const links = resolveNewLinks(c, op.blocks, `ops[${index}].blocks`);
  if (!links.ok) return refuse(links.reason);
  const holds = heldBreak(c, t, op, index);
  const section = op.blocks.some((b) => b.section !== undefined)
    ? breaksAt(c, op, index, t, element, holds)
    : found(undefined);
  if (!section.ok) return section;
  return found({
    ...(section.value === undefined ? {} : { section: section.value }),
    ...(holds === undefined ? {} : { holds }),
    links: links.spans,
    k: "insert",
    index,
    op: id,
    target: t,
    where: op.where,
    part: t.story.story.part,
    element,
    blocks: made.value.blocks,
    afterAnchor: after.value.after,
    into: after.value.into,
    ...(after.value.top === undefined ? {} : { top: after.value.top }),
    notes: made.value.notes,
    ...(made.value.marks.length === 0 ? {} : { marks: made.value.marks }),
    ...(made.value.defines.length === 0 ? {} : { defines: made.value.defines }),
  });
}
