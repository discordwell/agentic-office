// The view: every block a reader sees, per story, in reading order, with its ordinal, place and logical path,
// before anchors are bound. Indexes into the story's list stand where the projection will name an anchor.
import type {
  BlockFact,
  ConstructId,
  Editability,
  InlineToken,
  Place,
  ProtectedPart,
  StoryPlace,
} from "@agentic-office/contracts";
import type { BlockKind, BlockPath, PartName, StoryScope } from "@agentic-office/types";
import type { ObjectPiece, WCell, WDoc, WPara, WRow, WSdtBlock, WTable } from "../wml/index.ts";
import type { RawPending } from "./present.ts";

/** A table row a pending change deletes, which the view leaves out: its deletion, with the text it takes, and the
 * other changes its cells hold. Read at its own place among the rows, never under another row. */
export interface LeftOutRow {
  readonly deletion: RawPending;
  readonly holds: readonly RawPending[];
}

export interface ViewText {
  readonly k: "text";
  readonly text: string;
  readonly inline: readonly InlineToken[];
  readonly style: string;
  readonly headingLevel: number | null;
  readonly list: {
    readonly listId: number;
    readonly level: number;
    readonly label: string | null;
  } | null;
  /**
   * The label Word shows on it while the pending changes are open, where that is another: Word counts a paragraph that a
   * pending change deletes until the change is decided. Left out where it is `list`'s.
   */
  readonly labelNow?: string;
  /** The table's index in the story's blocks, and the cell's row and column from 1. */
  readonly cell: { readonly table: number; readonly row: number; readonly column: number } | null;
  readonly facts: readonly BlockFact[];
  readonly pending: readonly RawPending[];
  readonly comments: readonly { readonly id: string; readonly quote: string }[];
  /** The mark of the note it is the first paragraph of, "⟦fn 2⟧", where it does not hold it, as some programs write one. */
  readonly opens?: string;
  /** The paragraphs deleted whole whose changes and comments it lists (flatten.ts), a deleted row's cells' too. */
  readonly gone?: readonly WPara[];
}
/** A paragraph that a list numbers, whether or not a block shows it: its label, and what its level and those above count. */
export interface CountedItem {
  readonly listId: number;
  readonly level: number;
  readonly label: string | null;
  readonly counts: readonly number[];
}
/** A paragraph a block content control holds, which the view shows only as the control's one block. */
export interface HeldText {
  readonly para: WPara;
  readonly text: string;
  readonly label: string | null;
}
export type ViewBody =
  | ViewText
  | {
      readonly k: "table";
      readonly rows: number;
      readonly columns: number;
      readonly headerRow: boolean;
      readonly merged: boolean;
      readonly style: string;
    }
  | {
      readonly k: "row";
      readonly table: number;
      readonly cells: readonly (readonly number[])[];
      /** Each cell's own view block. */
      readonly grid: readonly number[];
      readonly header: boolean;
      /** The row's own pending change. */
      readonly pending: readonly RawPending[];
      /** The rows the view leaves out just before this one; on its table's last row shown, also those after it. */
      readonly deletedBefore: readonly LeftOutRow[];
      readonly deletedAfter: readonly LeftOutRow[];
    }
  | {
      readonly k: "cell";
      readonly table: number;
      readonly row: number;
      /** The first grid column it covers, from 1. */
      readonly column: number;
      readonly span: number;
      /** The view index of the cell above whose vertical merge it continues. */
      readonly continues: number | null;
      readonly pending: RawPending | null;
    }
  | {
      readonly k: "opaque";
      readonly construct: ConstructId;
      readonly description: string;
      readonly altText: "present" | "absent" | "n/a";
      readonly alt?: string;
      /** A text box's words, a paragraph each (box-words.ts). */
      readonly words?: readonly string[];
      /** Which of a text box's words, from 0, a save can change by its line. */
      readonly plain?: readonly number[];
      /** A block content control's paragraphs, in reading order, which a table of contents collects. */
      readonly held?: readonly HeldText[];
      /** The comments of a paragraph that shows no words, on its first object, and those inside a block content control. */
      readonly comments?: ViewText["comments"];
    }
  | { readonly k: "section_mark"; readonly facts: string };

/** The comments a block lists. */
export const commentsListed = (body: ViewBody): ViewText["comments"] =>
  body.k === "text" || body.k === "opaque" ? (body.comments ?? []) : [];

/** The model element a view block shows, so a writer can find it. */
export type ViewSource =
  | { readonly k: "p"; readonly para: WPara }
  | { readonly k: "tbl"; readonly table: WTable }
  /** A row, or with `cell` one of its cells: a cell's element is its row's, for code that reads rows. */
  | { readonly k: "row"; readonly row: WRow; readonly table: WTable; readonly cell?: WCell }
  | { readonly k: "sdt"; readonly sdt: WSdtBlock }
  | { readonly k: "object"; readonly piece: ObjectPiece; readonly para: WPara }
  | { readonly k: "sect"; readonly para: WPara };

export interface ViewBlock {
  readonly scope: StoryScope;
  /**
   * Logical: indexes among the blocks a reader sees in each container (story, cell), then row and cell indexes, and
   * for a unit or section mark held by a paragraph, its index after the paragraph's path, from 0. Anchors are bound
   * to blocks by scope and path (core/anchors).
   */
  readonly path: BlockPath;
  readonly kind: BlockKind;
  readonly ordinal: number;
  readonly place: Place;
  readonly editable: Editability;
  readonly body: ViewBody;
  readonly source: ViewSource;
}

export interface StoryView {
  readonly scope: StoryScope;
  readonly part: PartName;
  readonly blocks: readonly ViewBlock[];
  /** By element: every paragraph a list numbers, in the order it counts them. */
  readonly counted: ReadonlyMap<number, CountedItem>;
  /** The highest ordinal, which is the story's block count as windows and the outline count it. */
  readonly total: number;
  readonly editable: Editability;
  /** What the document itself protects the whole story by, under every policy (lock.ts), or null. */
  readonly lock: ProtectedPart | null;
  /** A header's or footer's sections and pages. */
  readonly shows?: readonly StoryPlace[];
}

export interface DocView {
  readonly wdoc: WDoc;
  readonly stories: readonly StoryView[];
}

export function pathKey(scope: StoryScope, path: BlockPath): string {
  return `${scope}|${path.join(".")}`;
}
