// The coordinate history of a workbook proposal: what each draft moved, so an address named in draft `base` maps to
// the current draft. mapForward and mapRangeForward are the service's (core/refs/map.ts).
import type {
  CellAt,
  DraftRev,
  OpId,
  RangeAt,
  SheetKey,
  ToolActor,
} from "@agentic-office/types";
/** delta > 0: delta lines inserted before line `at`. delta < 0: -delta lines deleted from line `at` onward. */
export interface LineShift {
  readonly sheet: SheetKey;
  readonly axis: "row" | "col";
  readonly at: number;
  readonly delta: number;
  readonly op: OpId;
  /**
   * A revert's insert that puts back the lines a delete took: that delete, as its draft and its index in the draft's
   * shifts. A walk that crosses both treats the lines as never gone (core/refs/restored.ts).
   */
  readonly restores?: { readonly draft: DraftRev; readonly index: number };
}
export interface SheetRenameShift {
  readonly sheet: SheetKey;
  readonly from: string;
  readonly to: string;
  readonly op: OpId;
}
/** A sheet a delete_sheet op took, with that op, which target_deleted names. */
export interface SheetRemovedShift {
  readonly sheet: SheetKey;
  readonly op: OpId;
}
export interface DraftCoordinates {
  /** The draft these changes produced. */
  readonly draft: DraftRev;
  /** In the order they applied. */
  readonly shifts: readonly LineShift[];
  readonly renames: readonly SheetRenameShift[];
  readonly added: readonly SheetKey[];
  readonly removed: readonly SheetRemovedShift[];
  /** The agent, or the scripted person. */
  readonly by: ToolActor;
}
export type Mapped =
  | { readonly ok: true; readonly at: CellAt; readonly moved: boolean }
  | {
      readonly ok: false;
      readonly why: "line_deleted" | "sheet_deleted";
      readonly op: OpId;
      readonly draft: DraftRev;
    };
/** A range that loses every line is line_deleted. */
export type MappedRange =
  | { readonly ok: true; readonly range: RangeAt }
  | Extract<Mapped, { readonly ok: false }>;

