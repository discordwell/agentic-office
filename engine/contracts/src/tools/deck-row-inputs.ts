// deck.place's `row`, pieces added to a row, as the tool takes it and as the op holds it: the two differ in what names
// a piece, a word the caller wrote or an anchor.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import { opt } from "../schemas.ts";

/** A piece's words: one paragraph, or a list of them. */
type Words = string | readonly string[];

export interface RowAdd<A> {
  readonly add: readonly Words[];
  /** For each text the target it stands right after, else the last. */
  readonly after?: readonly A[];
  /** The same for the numbers or headings that another row at its step has, one for each piece. */
  readonly beside?: readonly { readonly after: readonly A[]; readonly add: readonly Words[] }[];
  /** The row's words made smaller together until all fit. */
  readonly fit?: boolean;
}

export function rowSchema<A>(piece: Schema<A>, texts: Schema<readonly Words[]>): Schema<RowAdd<A>> {
  return z.strictObject({
    add: texts,
    after: opt(z.array(piece)),
    beside: opt(z.array(z.strictObject({ after: z.array(piece), add: texts }))),
    fit: opt(z.boolean()),
  });
}
