// deck.table's wire schema: one flat object at the root, as every deck tool's.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import { opt } from "../schemas.ts";
import type { Length } from "./deck-inputs.ts";

/**
 * A table a slide's content placeholder takes (deck.slides' fill): rows of cell text, the first a header row unless
 * header is false, and its columns' widths and text size as deck.table's add takes them.
 */
export interface DeckFillTable {
  readonly table: readonly (readonly string[])[];
  readonly header?: boolean;
  readonly widths?: readonly Length[];
  readonly size?: number;
  /** Its alt text, for people who cannot see it. */
  readonly alt?: string;
}

/** Exactly one verb field per op: add, addRow, addColumn, deleteRow, deleteColumn, moveRow, colorCell or table. */
export interface DeckTableInput {
  readonly doc?: string;
  readonly base: number;
  readonly ops: readonly {
    readonly add?: string;
    readonly rows?: readonly (readonly string[])[];
    readonly header?: boolean;
    readonly at?: {
      readonly x: Length;
      readonly y: Length;
      readonly w: Length;
      readonly h: Length;
    };
    readonly widths?: readonly Length[];
    readonly size?: number;
    /** With table and size: how words of several sizes take it (deck.ts set_look). */
    readonly upTo?: "in proportion" | number;
    /** A new table's alt text, for people who cannot see it. */
    readonly alt?: string;
    readonly addRow?: readonly string[];
    readonly addColumn?: readonly string[];
    /**
     * With addRow or addColumn, per new cell, a cell of this table or another whose look (fill and all) it takes, or
     * null for the plain look, with no fill of its own; with none, each takes the look of the cell it is put beside.
     * With colorCell, one: the cell whose fill and words' colour it takes, or null for none of its own.
     */
    readonly like?: readonly (string | null)[];
    /**
     * With addRow or addColumn, per new cell, a cell of the deck whose fill and words' colour it takes in place of its
     * look's, or null for its look's own.
     */
    readonly colorsLike?: readonly (string | null)[];
    /** With addRow or addColumn, per new cell, its own fill over its look's, as hex, a theme colour or "none"; null for none. */
    readonly fills?: readonly (string | null)[];
    /** With addRow or addColumn, per new cell, its words' colour over its look's, as hex or a theme colour; null for none. */
    readonly colors?: readonly (string | null)[];
    readonly deleteRow?: string;
    readonly deleteColumn?: string;
    /** A cell of a row to move beside the row of `after` or `before`, its cells as they are. */
    readonly moveRow?: string;
    /** A cell whose fill and words' colour are set as `like` says, its words as they are. */
    readonly colorCell?: string;
    readonly table?: string;
    readonly fit?: "content";
    readonly width?: Length;
    /** With table, the height its rows share in the proportions they have. */
    readonly height?: Length;
    /**
     * With table, its cells' own lines: `pt` wide in `color` on every side of every cell, or `between` its rows alone;
     * "none" for cells that draw none, null for the table style's.
     */
    readonly lines?: { readonly pt: number; readonly color: string; readonly between?: "rows" } | "none" | null;
    readonly after?: string;
    readonly before?: string;
    readonly expect?: string;
  }[];
  readonly note?: string;
}

const length = z.union([z.number(), z.string()]);
const cellRows = z.array(z.array(z.string()));
export const DeckFillTableSchema: Schema<DeckFillTable> = z.strictObject({
  table: cellRows,
  header: opt(z.boolean()),
  widths: opt(z.array(length)),
  size: opt(z.number()),
  alt: opt(z.string()),
});
export const DeckTableInputSchema: Schema<DeckTableInput> = z.strictObject({
  doc: opt(z.string()),
  base: z.number().int().min(0),
  ops: z.array(
    z.strictObject({
      add: opt(z.string()),
      rows: opt(cellRows),
      header: opt(z.boolean()),
      at: opt(z.strictObject({ x: length, y: length, w: length, h: length })),
      widths: opt(z.array(length)),
      size: opt(z.number()),
      upTo: opt(z.union([z.literal("in proportion"), z.number()])),
      alt: opt(z.string()),
      addRow: opt(z.array(z.string())),
      addColumn: opt(z.array(z.string())),
      like: opt(z.array(z.nullable(z.string()))),
      colorsLike: opt(z.array(z.nullable(z.string()))),
      fills: opt(z.array(z.nullable(z.string()))),
      colors: opt(z.array(z.nullable(z.string()))),
      deleteRow: opt(z.string()),
      deleteColumn: opt(z.string()),
      moveRow: opt(z.string()),
      colorCell: opt(z.string()),
      table: opt(z.string()),
      fit: opt(z.literal("content")),
      width: opt(length),
      height: opt(length),
      lines: opt(
        z.nullable(
          z.union([
            z.literal("none"),
            z.strictObject({ pt: z.number(), color: z.string(), between: opt(z.literal("rows")) }),
          ]),
        ),
      ),
      after: opt(z.string()),
      before: opt(z.string()),
      expect: opt(z.string()),
    }),
  ),
  note: opt(z.string()),
});
