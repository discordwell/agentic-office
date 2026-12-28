// The refusal codes and next steps as values. refusal.ts proves this list equals RefusalReason["code"].
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";

/** The Word tools' codes. The workbook tools return some of them too. */
const DOCUMENT_REFUSAL_CODES = [
  "document_not_found",
  "anchor_malformed",
  "anchor_not_found",
  "expected_text_mismatch",
  "ambiguous_occurrence",
  "text_not_found",
  "text_matches_several",
  "stale_target",
  "no_change",
  "protected_part",
  "read_only_scope",
  "opaque_target",
  "would_drop_atom",
  "overlaps_foreign_revision",
  "unsafe_revision_shape",
  "markup_in_text",
  "batch_overlap",
  "revert_blocked",
  "reapply_displaced",
  "unsupported_in_v1",
  "invalid_input",
  "limit_exceeded",
  "turn_closed",
  "own_revision",
  "revision_not_found",
  "core_fault",
  "comment_not_found",
  "style_not_found",
  "slot_not_found",
  "contents_refused",
] as const;
/** The workbook's 29: only the workbook tools return them. */
export const SHEET_REFUSAL_CODES = [
  "sheet_not_found",
  "address_malformed",
  "expected_value_mismatch",
  "address_shifted",
  "stale_cell",
  "target_deleted",
  "formula_column",
  "type_mismatch",
  "formula_invalid",
  "function_unknown",
  "name_unknown",
  "link_unknown",
  "formula_unparsed",
  "read_only_cell",
  "rich_text_cell",
  "in_merged_cell",
  "circular_reference",
  "protected_sheet",
  "read_only_sheet",
  "kept_part_refers",
  "would_break_references",
  "would_split_array",
  "three_d_reference",
  "column_not_found",
  "sheet_name_invalid",
  "duplicate_header",
  "last_visible_sheet",
  "fill_would_overwrite",
  "ambiguous_label",
  "label_not_found",
] as const;
export const DECK_REFUSAL_CODES = [
  "wrong_unit",
  "read_only_piece",
  "would_depart",
  "off_theme",
  "font_not_in_deck",
  "class_not_found",
  "group_shares_box",
  "group_member",
  "outside_group_box",
  "would_leave_slide",
  "connected_piece",
  "layout_not_found",
  "placeholder_not_found",
  "placeholder_unmapped",
  "empty_placeholder",
  "would_break_links",
  "animation_shared",
  "last_slide",
  "image_unreadable",
  "alt_text_needed",
  "level_out_of_range",
  "chart_not_editable",
] as const;
/** The PDF's 21: only the PDF tools return them. */
export const PDF_REFUSAL_CODES = [
  "page_not_found",
  "field_not_found",
  "field_label_not_found",
  "field_label_ambiguous",
  "field_value_mismatch",
  "expect_needed",
  "value_not_a_choice",
  "value_format",
  "value_too_long",
  "font_lacks_characters",
  "read_only_field",
  "calculated_field",
  "field_locked",
  "xfa_unbound",
  "readers_disagree",
  "signature_forbids",
  "file_read_only",
  "quote_not_found",
  "quote_ambiguous",
  "not_a_note",
  "foreign_note",
] as const;
/** doc.create's 2: only doc.create returns them. */
export const CREATE_REFUSAL_CODES = ["name_taken", "format_not_served"] as const;
/** The formats doc.create's input names; an arm makes the ones its tools serve. */
export const CREATE_FORMATS = ["docx", "xlsx", "pptx"] as const;
export type CreateFormat = (typeof CREATE_FORMATS)[number];
/**
 * doc.create's refusals, kept beside their codes. name_taken: `made` when this
 * turn's own doc.create made that file, so an earlier call landed. format_not_served: `served`, what the arm makes.
 */
export type CreateRefusal =
  | { readonly code: "name_taken"; readonly name: string; readonly made: boolean }
  | {
      readonly code: "format_not_served";
      readonly format: CreateFormat;
      readonly served: readonly CreateFormat[];
    };
export const CreateRefusalSchema: Schema<CreateRefusal> = z.discriminatedUnion("code", [
  z.strictObject({ code: z.literal("name_taken"), name: z.string(), made: z.boolean() }),
  z.strictObject({
    code: z.literal("format_not_served"),
    format: z.enum(CREATE_FORMATS),
    served: z.array(z.enum(CREATE_FORMATS)),
  }),
]);
export const REFUSAL_CODES: readonly [
  ...typeof DOCUMENT_REFUSAL_CODES,
  ...typeof SHEET_REFUSAL_CODES,
  ...typeof DECK_REFUSAL_CODES,
  ...typeof PDF_REFUSAL_CODES,
  ...typeof CREATE_REFUSAL_CODES,
] = [
  ...DOCUMENT_REFUSAL_CODES,
  ...SHEET_REFUSAL_CODES,
  ...DECK_REFUSAL_CODES,
  ...PDF_REFUSAL_CODES,
  ...CREATE_REFUSAL_CODES,
];
export type RefusalCode = (typeof REFUSAL_CODES)[number];
export const RefusalCodeSchema: Schema<RefusalCode> = z.enum(REFUSAL_CODES);

export type NextStep =
  | "send_corrected_call"
  | "fix_input_and_resend"
  | "resend_with_occurrence"
  | "choose_candidate"
  /** The session holds no document yet: doc.create makes one. */
  | "create_document"
  | "ask_user"
  | "stop";
export const NextStepSchema: Schema<NextStep> = z.enum([
  "send_corrected_call",
  "fix_input_and_resend",
  "resend_with_occurrence",
  "choose_candidate",
  "create_document",
  "ask_user",
  "stop",
]);
export const PlainNextStepSchema: Schema<Exclude<NextStep, "send_corrected_call">> = z.enum([
  "fix_input_and_resend",
  "resend_with_occurrence",
  "choose_candidate",
  "create_document",
  "ask_user",
  "stop",
]);

/** The step when there is no corrected call. No step changes the change mode or widens what the agent may touch. */
export const NEXT_STEP: {
  readonly [K in RefusalCode]: Exclude<NextStep, "send_corrected_call">;
} = {
  expected_text_mismatch: "fix_input_and_resend",
  stale_target: "fix_input_and_resend",
  would_drop_atom: "fix_input_and_resend",
  markup_in_text: "fix_input_and_resend",
  batch_overlap: "fix_input_and_resend",
  invalid_input: "fix_input_and_resend",
  limit_exceeded: "fix_input_and_resend",
  revert_blocked: "fix_input_and_resend",
  ambiguous_occurrence: "resend_with_occurrence",
  text_not_found: "fix_input_and_resend",
  text_matches_several: "choose_candidate",
  document_not_found: "choose_candidate",
  anchor_malformed: "choose_candidate",
  anchor_not_found: "choose_candidate",
  comment_not_found: "choose_candidate",
  style_not_found: "choose_candidate",
  slot_not_found: "choose_candidate",
  contents_refused: "fix_input_and_resend",
  protected_part: "ask_user",
  read_only_scope: "ask_user",
  opaque_target: "ask_user",
  overlaps_foreign_revision: "ask_user",
  unsafe_revision_shape: "ask_user",
  reapply_displaced: "ask_user",
  unsupported_in_v1: "ask_user",
  revision_not_found: "choose_candidate",
  own_revision: "fix_input_and_resend",
  no_change: "stop",
  turn_closed: "stop",
  core_fault: "stop",
  sheet_not_found: "choose_candidate",
  address_malformed: "choose_candidate",
  function_unknown: "choose_candidate",
  name_unknown: "choose_candidate",
  link_unknown: "choose_candidate",
  ambiguous_label: "choose_candidate",
  label_not_found: "choose_candidate",
  column_not_found: "choose_candidate",
  expected_value_mismatch: "fix_input_and_resend",
  address_shifted: "fix_input_and_resend",
  stale_cell: "fix_input_and_resend",
  target_deleted: "fix_input_and_resend",
  formula_column: "fix_input_and_resend",
  type_mismatch: "fix_input_and_resend",
  formula_invalid: "fix_input_and_resend",
  in_merged_cell: "fix_input_and_resend",
  circular_reference: "fix_input_and_resend",
  would_break_references: "fix_input_and_resend",
  would_split_array: "fix_input_and_resend",
  sheet_name_invalid: "fix_input_and_resend",
  duplicate_header: "fix_input_and_resend",
  fill_would_overwrite: "fix_input_and_resend",
  formula_unparsed: "ask_user",
  read_only_cell: "ask_user",
  rich_text_cell: "ask_user",
  protected_sheet: "ask_user",
  read_only_sheet: "ask_user",
  kept_part_refers: "ask_user",
  three_d_reference: "ask_user",
  last_visible_sheet: "ask_user",
  wrong_unit: "choose_candidate",
  class_not_found: "choose_candidate",
  layout_not_found: "choose_candidate",
  placeholder_not_found: "choose_candidate",
  image_unreadable: "choose_candidate",
  would_depart: "fix_input_and_resend",
  off_theme: "fix_input_and_resend",
  font_not_in_deck: "fix_input_and_resend",
  group_shares_box: "fix_input_and_resend",
  group_member: "fix_input_and_resend",
  outside_group_box: "fix_input_and_resend",
  would_leave_slide: "fix_input_and_resend",
  connected_piece: "fix_input_and_resend",
  placeholder_unmapped: "fix_input_and_resend",
  empty_placeholder: "fix_input_and_resend",
  would_break_links: "fix_input_and_resend",
  alt_text_needed: "fix_input_and_resend",
  level_out_of_range: "fix_input_and_resend",
  read_only_piece: "ask_user",
  chart_not_editable: "ask_user",
  animation_shared: "ask_user",
  last_slide: "ask_user",
  page_not_found: "choose_candidate",
  field_not_found: "choose_candidate",
  field_label_not_found: "choose_candidate",
  field_label_ambiguous: "choose_candidate",
  value_not_a_choice: "choose_candidate",
  quote_ambiguous: "resend_with_occurrence",
  field_value_mismatch: "fix_input_and_resend",
  expect_needed: "fix_input_and_resend",
  value_format: "fix_input_and_resend",
  value_too_long: "fix_input_and_resend",
  calculated_field: "fix_input_and_resend",
  quote_not_found: "fix_input_and_resend",
  foreign_note: "fix_input_and_resend",
  font_lacks_characters: "ask_user",
  read_only_field: "ask_user",
  field_locked: "ask_user",
  xfa_unbound: "ask_user",
  readers_disagree: "ask_user",
  signature_forbids: "ask_user",
  file_read_only: "ask_user",
  not_a_note: "ask_user",
  name_taken: "fix_input_and_resend",
  format_not_served: "ask_user",
};
