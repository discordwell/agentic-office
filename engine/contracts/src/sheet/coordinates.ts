// The coordinate history of a workbook proposal: what each draft moved, so an address named in draft `base` maps to
// the current draft. mapForward and mapRangeForward are the service's (core/refs/map.ts).
import { z } from "zod";
import { ToolActorSchema, type Schema } from "@agentic-office/tools";
import type {
  CellAt,
  DraftRev,
  OpId,
  RangeAt,
  SheetKey,
  ToolActor,
} from "@agentic-office/types";
import { DraftRevSchema, OpIdSchema, opt } from "../schemas.ts";
import { SheetKeySchema } from "./model-values.ts";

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

export const LineShiftSchema: Schema<LineShift> = z.strictObject({
  sheet: SheetKeySchema,
  axis: z.enum(["row", "col"]),
  at: z.number().int().min(1),
  delta: z
    .number()
    .int()
    .refine((d) => d !== 0, "a shift moves at least one line"),
  op: OpIdSchema,
  restores: opt(z.strictObject({ draft: DraftRevSchema, index: z.number().int().min(0) })),
});
export const DraftCoordinatesSchema: Schema<DraftCoordinates> = z.strictObject({
  draft: DraftRevSchema,
  shifts: z.array(LineShiftSchema),
  renames: z.array(
    z.strictObject({ sheet: SheetKeySchema, from: z.string(), to: z.string(), op: OpIdSchema }),
  ),
  added: z.array(SheetKeySchema),
  removed: z.array(z.strictObject({ sheet: SheetKeySchema, op: OpIdSchema })),
  by: ToolActorSchema,
});
