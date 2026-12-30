// The page history: what one draft did to the page order, so a page number read in draft `base` maps to the page it
// names now. DraftHistory.coordinates holds it.
import type { DraftRev, FileId, OpId, PageKey, ToolActor } from "@agentic-office/types";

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
