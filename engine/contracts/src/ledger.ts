// The turn ledger every receipt carries.
import { z } from "zod";
import {
  ToolActorSchema,
  CallIdSchema,
  ToolNameSchema,
  type Schema,
  type ToolName,
} from "@agentic-office/tools";
import type {
  ToolActor,
  AnchorId,
  AnyTarget,
  CallId,
  DraftRev,
  OpId,
} from "@agentic-office/types";
import { RefusalCodeSchema, type RefusalCode } from "./codes.ts";
import { AnchorIdSchema, AnyTargetSchema, DraftRevSchema, opt, OpIdSchema } from "./schemas.ts";

export interface TurnLedger {
  readonly draft: DraftRev;
  /** Live operations. */
  readonly landed: number;
  readonly reverted: number;
  readonly displaced: readonly DisplacedOp[];
  /** Refused calls not yet closed. */
  readonly openRefusals: readonly OpenRefusal[];
  /** Calls the client reported as UNKNOWN that no later call with the same key resolved. */
  readonly unknownCalls: readonly CallId[];
}
export interface OpenRefusal {
  readonly call: CallId;
  readonly tool: ToolName;
  readonly code: RefusalCode;
  readonly anchor: AnchorId | null;
  /**
   * A workbook refusal's cell or range. It closes when a later applied call of the same tool targets it, a holder
   * or candidate it named, or its corrected call's target. Absent in a Word refusal.
   */
  readonly at?: string | null;
  readonly asked: string;
}
export interface DisplacedOp {
  readonly op: OpId;
  /** A workbook's names the cell the op wrote, or the op itself when it wrote none. */
  readonly anchor: AnyTarget;
  readonly yours: string;
  readonly theirs: string;
  readonly actor: ToolActor;
}

export const OpenRefusalSchema: Schema<OpenRefusal> = z.strictObject({
  call: CallIdSchema,
  tool: ToolNameSchema,
  code: RefusalCodeSchema,
  anchor: z.nullable(AnchorIdSchema),
  at: opt(z.nullable(z.string())),
  asked: z.string(),
});
export const DisplacedOpSchema: Schema<DisplacedOp> = z.strictObject({
  op: OpIdSchema,
  anchor: AnyTargetSchema,
  yours: z.string(),
  theirs: z.string(),
  actor: ToolActorSchema,
});
export const TurnLedgerSchema: Schema<TurnLedger> = z.strictObject({
  draft: DraftRevSchema,
  landed: z.number().int().min(0),
  reverted: z.number().int().min(0),
  displaced: z.array(DisplacedOpSchema),
  openRefusals: z.array(OpenRefusalSchema),
  unknownCalls: z.array(CallIdSchema),
});
