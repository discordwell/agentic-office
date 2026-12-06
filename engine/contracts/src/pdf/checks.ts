// The PDF's turn-end statements, members of the closed CheckStatement catalogue, and the units a PDF turn changed. A
// PDF's structure check reports under the shared `package` id; `honesty` does not apply to a PDF.
import { z } from "zod";
import { ToolActorSchema, type Schema } from "@agentic-office/tools";
import type { AnchorId, ObjRef, SigKey, ToolActor } from "@agentic-office/types";
import { AnchorIdSchema, ObjRefSchema } from "../schemas.ts";
import { SigKeySchema } from "./model-values.ts";
import { OpFamilySchema, PermitRuleSchema, type OpFamily, type PermitRule } from "./rights.ts";

export type PdfStatement =
  | { readonly kind: "package.xref_broken"; readonly revision: number; readonly detail: string }
  | { readonly kind: "package.prev_chain_broken"; readonly at: number }
  | { readonly kind: "package.object_unresolved"; readonly ref: ObjRef }
  /** The first byte of the turn's base that the final bytes do not keep. */
  | { readonly kind: "package.prefix_changed"; readonly at: number }
  /** An object in the update that no op of the turn names. */
  | { readonly kind: "scope.object_outside_ops"; readonly ref: ObjRef }
  | {
      readonly kind: "scope.key_outside_family";
      readonly ref: ObjRef;
      readonly key: string;
      readonly family: string;
    }
  /** A signature intact at open is no longer intact over the final bytes. */
  | {
      readonly kind: "signatures.digest_broken";
      readonly sig: SigKey;
      readonly signer: string | null;
    }
  /** A family the gate forbade appears in the final revision. */
  | {
      readonly kind: "rights.family_forbidden";
      readonly family: OpFamily;
      readonly by: SigKey;
      readonly rule: PermitRule;
    }
  | {
      readonly kind: "values.reader_disagrees";
      readonly field: AnchorId;
      readonly reader: "pdfium" | "pdfjs";
      readonly read: string;
      readonly expected: string;
    }
  | {
      readonly kind: "values.appearance_wrong" | "values.calc_stale";
      readonly field: AnchorId;
      readonly shows: string;
      readonly expected: string;
    }
  | { readonly kind: "values.not_computed_unlisted"; readonly field: AnchorId }
  /** A bound node, or a field sharing it, differs from its field's value. */
  | {
      readonly kind: "second_layer.node_stale";
      readonly field: AnchorId;
      readonly node: string;
      readonly holds: string;
      readonly expected: string;
    }
  /** The cold open of the final bytes projects a field, page or note differently. */
  | {
      readonly kind: "round_trip.projection_differs";
      readonly what: "field" | "page" | "note";
      readonly anchor: AnchorId | null;
      readonly page: number | null;
      readonly before: string;
      readonly after: string;
    };
/** One unit a PDF turn changed, as the turn statement lists it. */
export type PdfChangedUnit =
  | {
      readonly change: "field";
      readonly anchor: AnchorId;
      readonly before: string;
      readonly after: string;
      readonly actor: ToolActor;
    }
  /** what: "added on page 1", "reply", "removed" */
  | {
      readonly change: "note";
      readonly anchor: AnchorId;
      readonly what: string;
      readonly actor: ToolActor;
    }
  /** what: "moved 2-3 to the end", "rotated 11-12 by 90°" */
  | { readonly change: "pages"; readonly what: string; readonly actor: ToolActor };

const PDF_KINDS: ReadonlySet<string> = new Set([
  "package.xref_broken",
  "package.prev_chain_broken",
  "package.object_unresolved",
  "package.prefix_changed",
  "scope.object_outside_ops",
  "scope.key_outside_family",
  "signatures.digest_broken",
  "rights.family_forbidden",
  "values.reader_disagrees",
  "values.appearance_wrong",
  "values.calc_stale",
  "values.not_computed_unlisted",
  "second_layer.node_stale",
  "round_trip.projection_differs",
]);
export const isPdfStatement = (s: { readonly kind: string }): s is PdfStatement =>
  PDF_KINDS.has(s.kind);

export function pdfStatementText(s: PdfStatement): string {
  switch (s.kind) {
    case "package.xref_broken":
      return `the cross-reference section of revision ${s.revision} does not read: ${s.detail}`;
    case "package.prev_chain_broken":
      return `the /Prev chain breaks at byte ${s.at}`;
    case "package.object_unresolved":
      return `object ${s.ref}, which the new revision reaches, does not resolve`;
    case "package.prefix_changed":
      return `byte ${s.at} of the file the turn started from is not kept`;
    case "scope.object_outside_ops":
      return `object ${s.ref} changed and no result names it`;
    case "scope.key_outside_family":
      return `${s.key} of object ${s.ref} changed, which a ${s.family} write may not change`;
    case "signatures.digest_broken":
      return `the signature by ${s.signer ?? "an unnamed signer"} no longer covers unchanged bytes`;
    case "rights.family_forbidden":
      return `the final revision holds a ${s.family} change that a signature forbids (${s.rule})`;
    case "values.reader_disagrees":
      return `${s.reader === "pdfium" ? "PDFium" : "PDF.js"} reads {${s.field}} as "${s.read}", not "${s.expected}"`;
    case "values.appearance_wrong":
      return `{${s.field}} is drawn as "${s.shows}", not "${s.expected}"`;
    case "values.calc_stale":
      return `{${s.field}} shows ${s.shows}; its sources give ${s.expected}`;
    case "values.not_computed_unlisted":
      return `{${s.field}} is computed by a script and no result listed it as not computed`;
    case "second_layer.node_stale":
      return `the XFA node ${s.node} of {${s.field}} holds "${s.holds}", not "${s.expected}"`;
    case "round_trip.projection_differs":
      return `after a cold open, ${s.anchor === null ? `page ${s.page ?? 0}` : `{${s.anchor}}`} reads "${s.after}", not "${s.before}"`;
  }
}

const n = z.number().int().min(0);
const field = AnchorIdSchema;
export const PdfStatementSchema: Schema<PdfStatement> = z.union([
  z.strictObject({ kind: z.literal("package.xref_broken"), revision: n, detail: z.string() }),
  z.strictObject({ kind: z.literal("package.prev_chain_broken"), at: n }),
  z.strictObject({ kind: z.literal("package.object_unresolved"), ref: ObjRefSchema }),
  z.strictObject({ kind: z.literal("package.prefix_changed"), at: n }),
  z.strictObject({ kind: z.literal("scope.object_outside_ops"), ref: ObjRefSchema }),
  z.strictObject({
    kind: z.literal("scope.key_outside_family"),
    ref: ObjRefSchema,
    key: z.string(),
    family: z.string(),
  }),
  z.strictObject({
    kind: z.literal("signatures.digest_broken"),
    sig: SigKeySchema,
    signer: z.nullable(z.string()),
  }),
  z.strictObject({
    kind: z.literal("rights.family_forbidden"),
    family: OpFamilySchema,
    by: SigKeySchema,
    rule: PermitRuleSchema,
  }),
  z.strictObject({
    kind: z.literal("values.reader_disagrees"),
    field,
    reader: z.enum(["pdfium", "pdfjs"]),
    read: z.string(),
    expected: z.string(),
  }),
  z.strictObject({
    kind: z.enum(["values.appearance_wrong", "values.calc_stale"]),
    field,
    shows: z.string(),
    expected: z.string(),
  }),
  z.strictObject({ kind: z.literal("values.not_computed_unlisted"), field }),
  z.strictObject({
    kind: z.literal("second_layer.node_stale"),
    field,
    node: z.string(),
    holds: z.string(),
    expected: z.string(),
  }),
  z.strictObject({
    kind: z.literal("round_trip.projection_differs"),
    what: z.enum(["field", "page", "note"]),
    anchor: z.nullable(AnchorIdSchema),
    page: z.nullable(z.number().int().min(1)),
    before: z.string(),
    after: z.string(),
  }),
]);
export const PdfChangedUnitSchema: Schema<PdfChangedUnit> = z.union([
  z.strictObject({
    change: z.literal("field"),
    anchor: AnchorIdSchema,
    before: z.string(),
    after: z.string(),
    actor: ToolActorSchema,
  }),
  z.strictObject({
    change: z.literal("note"),
    anchor: AnchorIdSchema,
    what: z.string(),
    actor: ToolActorSchema,
  }),
  z.strictObject({ change: z.literal("pages"), what: z.string(), actor: ToolActorSchema }),
]);
