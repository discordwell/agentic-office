// sheet.format's fields beside its targets: frozen panes, how the sheet prints, and cell notes, as the wire takes
// them.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import { opt } from "../schemas.ts";

/** Rows at the top and columns at the left that stay in view; both 0 unfreezes. */
export interface FreezeInput {
  readonly rows?: number;
  readonly columns?: number;
}
/**
 * How the sheet prints: rows repeated atop each page ("1" or "1:3", null for none), columns repeated at the left of
 * each page ("A" or "A:B", null for none), one page wide, landscape.
 */
export interface PrintInput {
  readonly repeatRows?: string | null;
  readonly repeatCols?: string | null;
  readonly fitWidth?: boolean;
  readonly landscape?: boolean;
}
/** A cell's note: its text, null to delete it; expect, the note's text now, for a cell that holds one. */
export interface NoteInput {
  readonly at: string;
  readonly text: string | null;
  readonly expect?: string;
}
export const FreezeInputSchema: Schema<FreezeInput> = z.strictObject({
  rows: opt(z.number().int().min(0).max(1_000)),
  columns: opt(z.number().int().min(0).max(100)),
});
export const PrintInputSchema: Schema<PrintInput> = z.strictObject({
  repeatRows: opt(z.nullable(z.string().min(1))),
  repeatCols: opt(z.nullable(z.string().min(1))),
  fitWidth: opt(z.boolean()),
  landscape: opt(z.boolean()),
});
export const NotesInputSchema: Schema<readonly NoteInput[]> = z
  .array(
    z.strictObject({
      at: z.string().min(1),
      text: z.nullable(z.string().min(1)),
      expect: opt(z.string()),
    }),
  )
  .min(1)
  .max(100);
