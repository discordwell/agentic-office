// One version as the compare reads it: each story's view blocks in reading order, in the accepted view as Word's
// Compare reads a version, each with the anchor its map gives it and the content key the alignment pairs on.
import type { AnchorId, AnchorMap, StoryScope } from "@agentic-office/types";
import type { CompareRefusal, OpenDocument, SideName } from "@agentic-office/contracts";
import { AnchorMapMismatch, bindAnchors } from "../anchors/bind.ts";
import { keptByRun, keptInPlace } from "../kept.ts";
import type { DocView, StoryView, ViewBlock } from "../projection/model.ts";
import { viewOf } from "../projection/view.ts";
import type { Story, WBlock, WPara } from "../wml/index.ts";

/** What a block is, for pairing: blocks pair only with blocks of the same class and the same depth. */
export type BlockClass = "text" | "table" | "row" | "section" | `opaque:${string}`;

export interface Item {
  /** The block's index in its story's view. */
  readonly index: number;
  readonly block: ViewBlock;
  readonly anchor: AnchorId | null;
  readonly cls: BlockClass;
  /** True inside a table cell or another block. */
  readonly nested: boolean;
  /** Match text for a text block; the texts it holds for a table or a row; the description of anything else. */
  readonly text: string;
  /** cls and text: two blocks with one key show the same content. */
  readonly key: string;
  /** The index of the nearest row that holds the block, or -1. */
  readonly row: number;
  /** The block's cell in that row, or -1. */
  readonly column: number;
  /** The path of the block's container, joined: "" for the story's root. Inserted blocks go into one. */
  readonly parent: string;
}

export interface SideStory {
  readonly scope: StoryScope;
  readonly view: StoryView;
  readonly story: Story;
  readonly items: readonly Item[];
}

export interface Side {
  readonly name: SideName;
  readonly doc: OpenDocument;
  readonly view: DocView;
  readonly anchors: AnchorMap | null;
  readonly stories: readonly SideStory[];
}

function classOf(b: ViewBlock): BlockClass {
  switch (b.body.k) {
    case "text":
      return "text";
    case "table":
      return "table";
    case "row":
      return "row";
    case "cell":
      // A cell pairs by order with tables, and like them is never a change of its own.
      return "table";
    case "section_mark":
      return "section";
    case "opaque":
      return `opaque:${b.body.construct}`;
  }
}

function ownText(b: ViewBlock): string {
  switch (b.body.k) {
    case "text":
      return b.body.text;
    case "opaque":
      return b.body.description;
    case "section_mark":
      return b.body.facts;
    case "table":
    case "row":
    case "cell":
      return "";
  }
}

const startsWith = (path: readonly number[], prefix: readonly number[]): boolean =>
  path.length > prefix.length && prefix.every((x, i) => path[i] === x);

/** A table's or a row's text: the text blocks it holds, one per line, so two tables with one content share a key. */
function heldText(blocks: readonly ViewBlock[], at: number): string {
  const own = blocks[at];
  if (own === undefined) return "";
  const out: string[] = [];
  for (let i = at + 1; i < blocks.length; i++) {
    const b = blocks[i];
    if (b === undefined || !startsWith(b.path, own.path)) break;
    if (b.body.k === "text") out.push(b.body.text);
  }
  return out.join("\n");
}

const itemsBy = keptInPlace<readonly Item[]>();

/** The items of a story's blocks from one to another, which hold their tables whole. */
function itemsFrom(view: StoryView, anchors: readonly AnchorId[] | null, from: number, to: number): Item[] {
  const rows: { readonly path: readonly number[]; readonly index: number }[] = [];
  return view.blocks.slice(from, to).map((b, i): Item => {
    const index = from + i;
    const cls = classOf(b);
    const text = cls === "table" || cls === "row" ? heldText(view.blocks, index) : ownText(b);
    while (rows.length > 0 && !startsWith(b.path, rows.at(-1)?.path ?? [])) rows.pop();
    const row = rows.at(-1);
    const item: Item = {
      index,
      block: b,
      anchor: anchors?.[index] ?? null,
      cls,
      nested: b.path.length > 1,
      text,
      key: `${cls}\u0000${text}`,
      row: row?.index ?? -1,
      column: row === undefined ? -1 : (b.path[row.path.length] ?? -1),
      parent: b.path.slice(0, -1).join("."),
    };
    if (cls === "row") rows.push({ path: b.path, index });
    return item;
  });
}

function paragraphs(blocks: readonly WBlock[]): WPara[] {
  return blocks.flatMap((b) =>
    b.k === "p"
      ? [b]
      : b.k === "sdt"
        ? paragraphs(b.blocks)
        : b.rows.flatMap((r) => r.cells.flatMap((c) => paragraphs(c.blocks))),
  );
}

const shapedBy = keptByRun<readonly WPara[]>();

/** The first revision shape the reader will not resolve, in any story, shown or deleted whole. */
function shapeRefusal(side: Side): CompareRefusal | null {
  for (const s of side.stories)
    for (const para of [...shapedBy(s.story.blocks, [], [], (from, to) => paragraphs(s.story.blocks.slice(from, to)).filter((p) => p.shapes.length > 0))].flat()) {
      const problem = para.shapes[0];
      if (problem === undefined) continue;
      const shown = s.items.find(
        (it) => it.block.source.k === "p" && it.block.source.para === para,
      );
      return {
        code: "unsafe_revision_shape",
        side: side.name,
        scope: s.scope,
        anchor: shown?.anchor ?? null,
        shape: problem.shape,
        detail: problem.detail,
      };
    }
  return null;
}

export type SideRead =
  | { readonly ok: true; readonly side: Side }
  | { readonly ok: false; readonly refusal: CompareRefusal };

/** A version read for the compare, or why it cannot be. */
export function readSide(name: SideName, doc: OpenDocument, anchors: AnchorMap | null): SideRead {
  const view = viewOf(doc);
  let bound: readonly (readonly AnchorId[])[] | null = null;
  if (anchors !== null)
    try {
      bound = bindAnchors(view, anchors).stories.map((s) => s.anchors);
    } catch (error) {
      if (!(error instanceof AnchorMapMismatch)) throw error;
      return {
        ok: false,
        refusal: { code: "core_fault", id: `${name} anchors: ${error.message}` },
      };
    }
  // viewOf flattens each story of the model in order, so the k-th view is the k-th story's.
  const stories = view.wdoc.stories.flatMap((story, k): SideStory[] => {
    const shown = view.stories[k];
    if (shown === undefined) return [];
    const own = bound?.[k] ?? null;
    return [{ scope: story.scope, view: shown, story, items: [...itemsBy(shown.blocks, own === null ? [] : [own], [], (from, to) => itemsFrom(shown, own, from, to))].flat() }];
  });
  const side: Side = { name, doc, view, anchors, stories };
  const shape = shapeRefusal(side);
  return shape === null ? { ok: true, side } : { ok: false, refusal: shape };
}
