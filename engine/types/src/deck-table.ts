// A deck's table ops: a new table's rows, and the edits of a table that stands (rows and columns added, deleted or
// moved, its columns, its rows and its text sized). Part of DeckOp (deck.ts); the schemas are in contracts/src/deck/ops.ts.
import type { Box, Emu } from "./deck.ts";
import type { MarkHeader } from "./deck-access.ts";
import type { AnchorId } from "./ids.ts";

/** The lines of a table's cells: their width, their colour, six hex digits or a theme colour, and where they are drawn. */
export interface TableLines {
  readonly pt: number;
  readonly color: string;
  readonly between: boolean;
}

/** A new table's rows of cell text, the first a header row unless `header` is false. */
export interface NewTable {
  readonly rows: readonly (readonly string[])[];
  readonly header: boolean;
  /** null: each column sized to its text. */
  readonly widths: readonly Emu[] | null;
  /** null: the size the deck's tables or its defaults give. */
  readonly sizePt: number | null;
  /** Its alt text, for people who cannot see it; null: none. */
  readonly alt: string | null;
}
export type TableOp =
  | (NewTable & {
      readonly op: "add_table";
      /** A slide, or an empty placeholder of one, which the table takes the place of. */
      readonly anchor: AnchorId;
      /** null: the placeholder's box, else the box of the slide's empty content placeholder. */
      readonly box: Box | null;
    })
  | {
      readonly op: "edit_table";
      /** A cell of the row or column. */
      readonly anchor: AnchorId;
      /** The cell's text. */
      readonly expect: string;
      readonly edit: "add_row" | "add_column";
      readonly where: "before" | "after";
      /** A row's cells left to right, or a column's top to bottom. */
      readonly cells: readonly string[];
      /**
       * Per new cell, the cell of this table or another whose look it takes, or null for the plain look: the cell
       * beside's with no fill of its own. With none, each takes the look of the cell it is put beside.
       */
      readonly like?: readonly (AnchorId | null)[];
      /**
       * Per new cell, the cell of the deck whose fill and words' colour it takes in place of its look's, or null for
       * its look's own.
       */
      readonly colorsLike?: readonly (AnchorId | null)[];
      /** Per new cell, its own fill over its look's: six hex digits, a theme colour or "none"; null for its look's. */
      readonly fills?: readonly (string | null)[];
      /** Per new cell, its words' colour over its look's: six hex digits or a theme colour; null for its look's. */
      readonly colors?: readonly (string | null)[];
    }
  | {
      readonly op: "edit_table";
      /** The cell whose fill and words' colour are set, its words and all else of its look as they are. */
      readonly anchor: AnchorId;
      readonly expect: string;
      readonly edit: "color_cell";
      /** The cell of the deck whose fill and words' colour it takes, or null for none of its own. */
      readonly like: AnchorId | null;
    }
  | {
      readonly op: "edit_table";
      readonly anchor: AnchorId;
      readonly expect: string;
      readonly edit: "delete_row" | "delete_column";
    }
  | {
      readonly op: "edit_table";
      /** A cell of the row moved, which keeps its cells as they are. */
      readonly anchor: AnchorId;
      readonly expect: string;
      readonly edit: "move_row";
      readonly where: "before" | "after";
      /** A cell of the row it goes beside, of the same table. */
      readonly to: AnchorId;
    }
  | {
      readonly op: "edit_table";
      /** The table, or any cell of it. */
      readonly anchor: AnchorId;
      /** The cell's text, or the table's label or first words. */
      readonly expect: string;
      /** Its columns sized to their text, or set. */
      readonly edit: "size_columns";
      /** null: the width it has; "content": its content area's width and left edge; else this width. */
      readonly width: Emu | "content" | null;
      /** One per column, the table then as wide as their sum; null: each column sized to its text. */
      readonly widths: readonly Emu[] | null;
    }
  | {
      readonly op: "edit_table";
      /** The table, or any cell of it. */
      readonly anchor: AnchorId;
      readonly expect: string;
      /** Its rows made to share this height in the proportions they have, each at least its text's. */
      readonly edit: "size_rows";
      readonly height: Emu;
    }
  | {
      readonly op: "edit_table";
      /** The table, or any cell of it. */
      readonly anchor: AnchorId;
      readonly expect: string;
      /**
       * Every run and end mark of its cells set to this size, its rows then as tall as their text needs; `upTo`: words
       * of several sizes stay apart, as set_look's do.
       */
      readonly edit: "size_text";
      readonly sizePt: number;
      readonly upTo?: "in proportion" | number;
    }
  | {
      readonly op: "edit_table";
      /** The table, or any cell of it. */
      readonly anchor: AnchorId;
      readonly expect: string;
      /**
       * Its cells' own lines: one look on every side of every cell, or between its rows alone; "none": each draws none;
       * null: each cell's own taken off, so the table's style draws them.
       */
      readonly edit: "rule_cells";
      readonly lines: TableLines | "none" | null;
    }
  | MarkHeader;
