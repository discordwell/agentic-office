// What one draft of a proposal changed, which the base rule reads.
import type { AnchorId, DraftRev } from "@agentic-office/types";
import type { PageMoves } from "./pdf/coordinates.ts";
import type { RefusalReason } from "./refusal.ts";
import type { DraftCoordinates } from "./sheet/coordinates.ts";

/** Who changed a target in a draft: stale_target's `by`. */
export type ChangedBy = Extract<RefusalReason, { readonly code: "stale_target" }>["by"];
/** What one draft of a proposal changed: Word's anchors, a workbook's cells. */
export interface DraftHistory<Target> {
  readonly draft: DraftRev;
  /** Each target once, with who changed it last in this draft. */
  readonly changed: readonly {
    readonly target: Target;
    readonly by: ChangedBy;
    /** Word: the block's text before this draft, which a quote sent on an older base is judged against. */
    readonly before?: string;
  }[];
  /** A workbook's shifts and renames, a PDF's page moves; null for Word, whose anchors do not move. */
  readonly coordinates: DraftCoordinates | PageMoves | null;
  /** A deck's slides in order, for pa-text's slide numbers; absent for Word and workbooks. */
  readonly slideOrder?: readonly AnchorId[];
}
