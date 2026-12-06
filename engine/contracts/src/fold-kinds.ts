// The look-alike kinds a save folds and the note of one fold.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";

/** Never letter case. */
export type FoldKind = "quote" | "apostrophe" | "space" | "dash" | "ellipsis" | "invisible";
export interface FoldNote {
  readonly at: number;
  readonly kind: FoldKind;
  readonly documentChar: string;
  readonly givenChar: string;
}
export const FoldKindSchema: Schema<FoldKind> = z.enum([
  "quote",
  "apostrophe",
  "space",
  "dash",
  "ellipsis",
  "invisible",
]);
export const FoldNoteSchema: Schema<FoldNote> = z.strictObject({
  at: z.number().int().min(0),
  kind: FoldKindSchema,
  documentChar: z.string(),
  givenChar: z.string(),
});
