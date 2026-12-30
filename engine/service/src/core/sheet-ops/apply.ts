// The phases of a batch of cell and sheet operations: cell items, then sheet items, then recalculation, the
// calculation chain and the effect. Every guard runs before anything is written, so a refusal writes nothing. A whole
// save runs these with the line items of core/refs and the tab items of tabs/ between them (session/sheet/phases.ts);
// the save, the reopen and verifySheetEffect are the kernel's.
import type {
  RecalcFacts,
  RefusalReason,
  SheetEffect,
  SheetReceiptNote,
  ShownCell,
} from "@agentic-office/contracts";
import type { OpId, StyleClassId } from "@agentic-office/types";
import { type EngineWrites } from "../sheet-write/index.ts";
import type { SheetDraft } from "./types.ts";

export interface CellFact {
  readonly op: OpId;
  readonly at: string;
  readonly before: ShownCell;
  readonly after: ShownCell;
  readonly style: StyleClassId;
  readonly how: "written" | "filled";
}

export type SheetOpsOutcome =
  | {
      readonly ok: true;
      readonly next: SheetDraft;
      readonly effect: SheetEffect;
      /** What recalculation wrote, which verifySheetEffect compares with the reopened file. */
      readonly engine: EngineWrites;
      readonly notes: readonly SheetReceiptNote[];
      readonly cells: readonly CellFact[];
      readonly recalc: RecalcFacts;
      readonly departures: { readonly added: readonly string[]; readonly fixed: readonly string[] };
    }
  | { readonly ok: false; readonly reason: RefusalReason; readonly index: number | null };

