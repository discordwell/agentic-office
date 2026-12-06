// The page history: what one draft did to the page order, so a page number read in draft `base` maps to the page it
// names now. DraftHistory.coordinates holds it.
import { z } from "zod";
import { ToolActorSchema, type Schema } from "@agentic-office/tools";
import type { DraftRev, FileId, OpId, PageKey, ToolActor } from "@agentic-office/types";
import { DraftRevSchema, FileIdSchema, OpIdSchema, PageKeySchema } from "../schemas.ts";

export interface PageMoves {
  /** The draft these changes produced. */
  readonly draft: DraftRev;
  /** Every page of the draft, in order. */
  readonly order: readonly PageKey[];
  readonly removed: readonly { readonly page: PageKey; readonly op: OpId }[];
  readonly added: readonly {
    readonly page: PageKey;
    readonly op: OpId;
    readonly from: { readonly file: FileId; readonly page: number };
  }[];
  readonly by: ToolActor;
}
/** A base page number in a later draft: its key and number now, or why it names nothing. */
export type PageMapped =
  | { readonly ok: true; readonly key: PageKey; readonly now: number; readonly moved: boolean }
  | {
      readonly ok: false;
      readonly why: "page_deleted";
      readonly op: OpId;
      readonly draft: DraftRev;
    }
  | { readonly ok: false; readonly why: "beyond_document" };

export const PageMovesSchema: Schema<PageMoves> = z.strictObject({
  draft: DraftRevSchema,
  order: z.array(PageKeySchema),
  removed: z.array(z.strictObject({ page: PageKeySchema, op: OpIdSchema })),
  added: z.array(
    z.strictObject({
      page: PageKeySchema,
      op: OpIdSchema,
      from: z.strictObject({ file: FileIdSchema, page: z.number().int().min(1) }),
    }),
  ),
  by: ToolActorSchema,
});
