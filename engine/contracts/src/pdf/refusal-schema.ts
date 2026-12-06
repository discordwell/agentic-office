// The schemas of the PDF's refusal reasons (refusal.ts), in three groups so each union stays readable.
import { z } from "zod";
import { CorrectedCallSchema, type Schema } from "@agentic-office/tools";
import { AnchorIdSchema, DraftRevSchema } from "../schemas.ts";
import { NoteKindSchema, SignatureKindSchema } from "./model-facts.ts";
import { ChoiceOptionSchema, PdfTextKindSchema, RectSchema, SigKeySchema } from "./model-values.ts";
import type { PdfRefusal } from "./refusal.ts";
import { OpFamilySchema, PermitRuleSchema } from "./rights.ts";

export type { PdfRefusal } from "./refusal.ts";

const n = z.number().int().min(0);
const page = z.number().int().min(1);
const label = z.nullable(z.string());
const anchors = z.array(AnchorIdSchema);
const FieldRefusalSchemas = [
  z.strictObject({
    code: z.literal("field_not_found"),
    given: z.string(),
    closest: z.array(z.strictObject({ anchor: AnchorIdSchema, label, name: z.string() })),
  }),
  z.strictObject({
    code: z.literal("field_label_not_found"),
    label: z.string(),
    closest: z.array(z.strictObject({ anchor: AnchorIdSchema, label: z.string() })),
  }),
  z.strictObject({
    code: z.literal("field_label_ambiguous"),
    label: z.string(),
    matches: z.array(
      z.strictObject({
        anchor: AnchorIdSchema,
        label: z.string(),
        section: z.nullable(z.string()),
        page,
      }),
    ),
  }),
  z.strictObject({
    code: z.literal("field_value_mismatch"),
    target: z.string(),
    label,
    expect: z.string(),
    now: z.string(),
    holders: z.array(z.strictObject({ anchor: AnchorIdSchema, label })),
  }),
  z.strictObject({
    code: z.literal("expect_needed"),
    field: AnchorIdSchema,
    label,
    now: z.string(),
  }),
  z.strictObject({
    code: z.literal("value_not_a_choice"),
    field: AnchorIdSchema,
    label,
    sent: z.string(),
    choices: z.array(ChoiceOptionSchema),
  }),
  z.strictObject({
    code: z.literal("value_format"),
    field: AnchorIdSchema,
    label,
    format: z.string(),
    sent: z.string(),
    readings: z.array(CorrectedCallSchema),
    example: z.string(),
  }),
  z.strictObject({
    code: z.literal("value_too_long"),
    field: AnchorIdSchema,
    label,
    max: page,
    got: page,
  }),
  z.strictObject({
    code: z.literal("font_lacks_characters"),
    target: z.string(),
    label,
    font: z.string(),
    chars: z.array(z.string()).min(1),
    sent: z.string(),
  }),
  z.strictObject({
    code: z.literal("read_only_field"),
    field: AnchorIdSchema,
    label,
    why: z.enum(["flag", "signature", "button", "rich_text", "password", "file_select"]),
  }),
  z.strictObject({
    code: z.literal("calculated_field"),
    field: AnchorIdSchema,
    label,
    from: z.union([anchors, z.literal("script")]),
  }),
  z.strictObject({
    code: z.literal("field_locked"),
    field: AnchorIdSchema,
    by: SigKeySchema,
    signer: z.nullable(z.string()),
  }),
  z.strictObject({ code: z.literal("xfa_unbound"), fields: anchors.min(1), why: z.string() }),
  z.strictObject({
    code: z.literal("readers_disagree"),
    field: AnchorIdSchema,
    pdfium: z.string(),
    objects: z.string(),
  }),
] as const;
const FileRefusalSchemas = [
  z.strictObject({
    code: z.literal("page_not_found"),
    given: z.string(),
    pages: page,
    didYouMean: z.nullable(z.string()),
  }),
  z.strictObject({
    code: z.literal("page_shifted"),
    page,
    base: DraftRevSchema,
    current: DraftRevSchema,
    readings: z.array(z.strictObject({ page, firstLine: z.string(), call: CorrectedCallSchema })),
  }),
  z.strictObject({
    code: z.literal("signature_forbids"),
    family: OpFamilySchema,
    by: SigKeySchema,
    kind: z.union([SignatureKindSchema, z.literal("permissions")]),
    signer: z.nullable(z.string()),
    rule: PermitRuleSchema,
    allows: z.array(OpFamilySchema),
  }),
  z.strictObject({
    code: z.literal("file_read_only"),
    why: z.enum(["portfolio", "xfa_dynamic", "repaired_signed"]),
  }),
  z.strictObject({ code: z.literal("last_page") }),
  z.strictObject({
    code: z.literal("links_would_break"),
    pages: z.array(page),
    holders: z.array(
      z.strictObject({
        kind: z.enum(["bookmark", "link", "destination"]),
        what: z.string(),
        anchor: z.nullable(AnchorIdSchema),
      }),
    ),
  }),
  z.strictObject({
    code: z.literal("field_names_collide"),
    names: z.array(z.string()).min(1),
    withPrefix: CorrectedCallSchema,
  }),
] as const;
const TextRefusalSchemas = [
  z.strictObject({
    code: z.literal("quote_not_found"),
    quote: z.string(),
    page: z.nullable(page),
    closest: z.array(z.strictObject({ page, line: z.string(), differs: z.string() })),
    onPages: z.array(page),
  }),
  z.strictObject({
    code: z.literal("quote_ambiguous"),
    quote: z.string(),
    matches: z.array(
      z.strictObject({ page, block: AnchorIdSchema, occurrence: page, context: z.string() }),
    ),
  }),
  z.strictObject({ code: z.literal("no_text_layer"), page, kind: PdfTextKindSchema }),
  z.strictObject({
    code: z.literal("pdfa_forbids"),
    part: z.string(),
    what: z.enum(["transparency", "untagged_note"]),
    rule: z.string(),
  }),
  z.strictObject({ code: z.literal("not_a_note"), note: AnchorIdSchema, kind: NoteKindSchema }),
  z.strictObject({
    code: z.literal("foreign_note"),
    note: AnchorIdSchema,
    author: z.nullable(z.string()),
    reply: CorrectedCallSchema,
  }),
  z.strictObject({
    code: z.literal("area_outside_page"),
    page,
    rect: RectSchema,
    crop: RectSchema,
  }),
  z.strictObject({
    code: z.literal("text_does_not_fit"),
    quote: z.string(),
    font: z.string(),
    size: z.number().positive(),
    oldWidth: z.number().min(0),
    newWidth: z.number().min(0),
    room: z.number(),
  }),
  z.strictObject({ code: z.literal("font_forbids_edit"), font: z.string(), fsType: n }),
  z.strictObject({
    code: z.literal("text_not_editable"),
    quote: z.string(),
    why: z.enum([
      "type3",
      "vertical",
      "shared_xobject",
      "actual_text",
      "invisible",
      "several_lines",
      "several_fonts",
      "geometry_unsure",
    ]),
  }),
] as const;
export const PdfRefusalSchema: Schema<PdfRefusal> = z.union([
  ...FieldRefusalSchemas,
  ...FileRefusalSchemas,
  ...TextRefusalSchemas,
]);
