// The shapes the cell and sheet operations take and return, shared by apply.ts and settle.ts.
import type { Calculator, OpenDocument } from "@agentic-office/contracts";
import type { TrustAsk, Whose } from "../calc/index.ts";
import type {
  CellAt,
  DraftRev,
  FillFormula,
  FormatCells,
  OpId,
  SetCells,
  SheetKey,
  ToolActor,
} from "@agentic-office/types";
import type { WorkbookModel } from "../sml/index.ts";
import type { SheetTabOp } from "./sheets.ts";

export type CellOp = SetCells | FillFormula | FormatCells;
/** The operations applySheetOps applies: cells, and adding, hiding and unhiding sheets. */
export type SheetCellOp = CellOp | SheetTabOp;

export interface SheetDraft {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}

export interface SheetOpsContext {
  /** The draft the call's addresses name, for corrected calls. */
  readonly base: DraftRev;
  /** The draft this batch makes. */
  readonly draft: DraftRev;
  readonly actor: ToolActor;
  readonly firstOp: OpId;
  readonly calculator: Calculator;
  /** Whose Excel the formulas are worked out for; that of the United States where it is left out. */
  readonly whose?: Whose;
  readonly deadlineMs: number;
  /** The tool host's date, "2026-11-23". */
  readonly today: string;
  /** The trust check's word on formula cells at their addresses in this draft. */
  readonly trusted: TrustAsk;
  /** The person's own file set fullCalcOnLoad, which the writer never clears. */
  readonly baseFlag: boolean;
  /** false: arm wb-noclass, with no column rules: no column style, formula or type guard for data cells, no rule 6. */
  readonly classes: boolean;
  /** true: arm wb-expect-optional, where an overwrite needs no expect. */
  readonly expectOptional: boolean;
  /** The sheet takes the default print set-up: the turn filled it from nothing and gave it none. */
  readonly printDefault: (sheet: SheetKey) => boolean;
  /** The turn fills the sheet from nothing, whether or not it gave it a print set-up. */
  readonly fresh: (sheet: SheetKey) => boolean;
  /** DocPolicy.widenCutText: text the batch wrote that a neighbour cuts off widens its column. */
  readonly widenText: boolean;
  /** Columns of a width of their own are widened only where Excel does it (DocPolicy.onlyAskedLayout). */
  readonly keepWidths: boolean;
  /** DocPolicy.wholeSave: no cap on the batch's cells, and a format op's look laid onto an earlier op's cell. */
  readonly wholeSave?: boolean;
  /** DocPolicy.worksOutMissing: formulas with no value in the file are worked out with the batch. */
  readonly worksOutMissing?: boolean;
  /** DocPolicy.filterTakesRows: a filter over just a list grows with it. */
  readonly filterTakesRows?: boolean;
  /** DocPolicy.writesSpills: a formula may fill several cells. */
  readonly writesSpills?: boolean;
}
