// What a PDF's signatures let a write do, per operation family. rightsOf, the strictest row of the rights table across
// every signature, is the service's (core/pdf/sig/rights.ts). A family is allowed only when every row that applies to
// the file allows it; the gate refuses the whole batch before any byte is built.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { AnchorId, SigKey } from "@agentic-office/types";
import { AnchorIdSchema } from "../schemas.ts";
import { SigKeySchema } from "./model-values.ts";

export type OpFamily = "fill" | "annotate" | "pages" | "text" | "redact";
export const OP_FAMILIES: readonly OpFamily[] = ["fill", "annotate", "pages", "text", "redact"];
export type PermitRule =
  | "docmdp_1"
  | "docmdp_2"
  | "docmdp_3"
  | "usage_rights"
  | "field_lock"
  | "approval_policy"
  /** An encrypted file's own /P: `by` is its encryption dictionary's object number. */
  | "permissions";
/** notice: what the card says beside an allowed write, such as a strict validator flagging a note under an approval. */
export type Permit =
  | { readonly ok: true; readonly notice: string | null }
  | { readonly ok: false; readonly by: SigKey; readonly rule: PermitRule };
export interface Rights {
  readonly byFamily: Readonly<Record<OpFamily, Permit>>;
  /** The fields a FieldMDP lock names, refused for every write. */
  readonly lockedFields: readonly AnchorId[];
}

export const OpFamilySchema: Schema<OpFamily> = z.enum(OP_FAMILIES);
export const PermitRuleSchema: Schema<PermitRule> = z.enum([
  "docmdp_1",
  "docmdp_2",
  "docmdp_3",
  "usage_rights",
  "field_lock",
  "approval_policy",
  "permissions",
]);
export const PermitSchema: Schema<Permit> = z.union([
  z.strictObject({ ok: z.literal(true), notice: z.nullable(z.string()) }),
  z.strictObject({ ok: z.literal(false), by: SigKeySchema, rule: PermitRuleSchema }),
]);
export const RightsSchema: Schema<Rights> = z.strictObject({
  byFamily: z.strictObject({
    fill: PermitSchema,
    annotate: PermitSchema,
    pages: PermitSchema,
    text: PermitSchema,
    redact: PermitSchema,
  }),
  lockedFields: z.array(AnchorIdSchema),
});
