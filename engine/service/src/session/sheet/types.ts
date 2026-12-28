// What the workbook's FormatCore holds per draft and per call. A draft is the package, its model, the open check of
// the version the proposal is applied to, and what the turn's receipts declared, carried from draft to draft at each
// cell's new address, so the turn-end checks compare base and draft without the receipts.
import type {
  CellInput,
  DraftView,
  OpenDocument,
  SheetBatch,
  SheetWriteTool,
  Trust,
} from "@agentic-office/contracts";
import type { CellAt, OpId, SheetKey } from "@agentic-office/types";
import type { TrustCheck } from "../../core/calc/index.ts";
import type { EngineWrites } from "../../core/sheet-write/index.ts";
import type { WorkbookModel } from "../../core/sml/index.ts";
import type { BatchFacts } from "./phases.ts";

export interface TurnCells {
  /** Every cell a receipt named this turn, by "sheetKey!A1" in this draft, with its declared input. */
  readonly declared: ReadonlyMap<string, CellInput>;
  /** Every formula cell a recalculation of this turn wrote or blanked. */
  readonly affected: ReadonlySet<string>;
  /** Every formula cell whose span grew over inserted lines: its text is not the plain shift. */
  readonly widened: ReadonlySet<string>;
  /** Every sheet a format op of the turn gave a print set-up: it takes no default. */
  readonly printAsked: ReadonlySet<SheetKey>;
}

/** How far the engine works the formulas of an opened version out to what they store. */
export interface OpenCheck {
  /** Every formula's, by "sheetKey!A1"; null for a whole save, which looks at those its writes reach. */
  readonly whole: TrustCheck | null;
  /** Looks at the formulas among these cells, so that `at` tells of them. */
  look(cells: readonly CellAt[], deadlineMs: number): Promise<void>;
  /** The trust of a formula cell at its address in that version; undefined for any other cell. */
  at(cell: CellAt): Trust | undefined;
}

export interface SheetState {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
  /** The open check of the version the proposal is applied to. */
  readonly open: OpenCheck;
  /** What the write that made this draft had the engine write, for the effect guard. */
  readonly engine: EngineWrites;
  readonly turn: TurnCells;
  /** What the write that made this draft did, for its receipt; null for an opened version or a replay. */
  readonly facts: BatchFacts | null;
  /** A replay's: the ops it left out, which its revert's receipt and coordinates name. Empty otherwise. */
  readonly reverting: readonly OpId[];
}

/** The tools a workbook call is sent as: the six writes, and the shared doc.revert. */
export type SheetTool = SheetWriteTool | "doc.revert";

/** One op as the model sent it, for the receipt's asked line: "D150 in draft 1", the guard it named. */
export interface SentOp {
  readonly sent: string;
  readonly guard: "expect" | "labels" | "base_only";
}

/** A workbook call in the core's terms: its ops at the addresses of draft `batch.base`. */
export interface SheetCall {
  readonly tool: SheetTool;
  readonly batch: SheetBatch;
  /** One per op of the batch. */
  readonly sent: readonly SentOp[];
  /** doc.revert's ops; null for every other call. */
  readonly revert: readonly OpId[] | null;
  /** The wire input after repairs, which a corrected call starts from. */
  readonly input: Readonly<Record<string, unknown>>;
  /** What the call targets in the draft it applies to, as refusals name it: "Lines!D6", "Lines!row 187". */
  readonly landed: readonly string[];
}

export interface SheetParts {
  readonly state: SheetState;
  readonly batch: SheetCall;
  readonly target: string;
  readonly format: "xlsx";
}
export type SheetView = DraftView<SheetState, string, "xlsx">;

export const NO_TURN: TurnCells = {
  declared: new Map(),
  affected: new Set(),
  widened: new Set(),
  printAsked: new Set(),
};
