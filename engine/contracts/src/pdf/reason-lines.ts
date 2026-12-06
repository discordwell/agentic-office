// What a PDF refusal says: the code, what is there now, and every option as a whole call. results/reason.ts spreads
// these into its table, so each code renders through the one refusal renderer. Advice for the person's side is a
// reason line; the `next:` line names only the step. Tool names are canonical.
import type { CorrectedCall } from "@agentic-office/tools";
import type { Capability, PdfCapability } from "../refusal-fields.ts";
import { keep, type Line } from "../results/text.ts";
import type { PdfRefusal } from "./refusal.ts";

type Of<K extends PdfRefusal["code"]> = Extract<PdfRefusal, { readonly code: K }>;

export const PDF_CAPABILITIES: { readonly [K in PdfCapability & Capability]: string } = {
  rich_text_fill: "filling a rich-text field",
  pdf_annotate: "adding, answering or removing notes and highlights in a PDF",
  pdf_pages: "rotating, moving, inserting or deleting PDF pages, or changing bookmarks",
  pdf_assemble: "making a new PDF from pages of attached PDFs",
  pdf_redact: "redacting a PDF",
  pdf_text_fix: "changing words printed on a PDF page",
  flat_form: "filling a form that has no fields",
  encrypted_pdf: "reading or changing an encrypted PDF",
  sign: "signing a PDF",
};

const ANCHOR = /^[0-9a-hjkmnp-tv-z]{6}$/u;
/** A field as a result names it: its anchor, then its label in fb or its full name in plain, as the core filled it. */
const named = (field: string, label: string | null): string =>
  `${ANCHOR.test(field) ? `{${field}}` : `"${field}"`}${label === null ? "" : ` "${label}"`}`;
const call = (c: CorrectedCall): string => `${c.tool} ${JSON.stringify(c.input)}`;
const options = (cs: readonly CorrectedCall[]): Line[] =>
  cs.length === 0 ? [] : [keep("send one of:"), ...cs.map((c) => keep(`  ${call(c)}`))];
const either = (xs: readonly string[]): string =>
  xs.length <= 1 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} or ${xs.at(-1) ?? ""}`;
const FAMILY: { readonly [K in Of<"signature_forbids">["family"]]: string } = {
  fill: "filling fields",
  annotate: "notes and highlights",
  pages: "page changes",
  text: "text changes",
  redact: "a redacted copy",
};
const RULE: { readonly [K in Of<"signature_forbids">["rule"]]: string } = {
  docmdp_1: "DocMDP level 1",
  docmdp_2: "DocMDP level 2",
  docmdp_3: "DocMDP level 3",
  usage_rights: "its usage rights",
  field_lock: "a field lock",
  approval_policy: "an approval signature",
  permissions: "the file's own permissions",
};
const KIND: { readonly [K in Of<"signature_forbids">["kind"]]: string } = {
  approval: "approval signature",
  certification: "certification",
  doc_timestamp: "document timestamp",
  usage_rights: "usage rights signature",
  permissions: "permissions",
};

/** An encrypted file's own /P forbids the family: its author's setting, not a signature. */
function permitted(r: Of<"signature_forbids">): Line[] {
  const allows = r.allows.length === 0 ? "no change" : r.allows.map((f) => FAMILY[f]).join(", ");
  return [
    keep(
      `signature_forbids: the permissions the file's author set when encrypting it allow ${allows}; they forbid ${FAMILY[r.family]}.`,
    ),
    keep(
      "Tell the user the file does not allow this change. Do not copy its content into a new file to work around it.",
    ),
  ];
}

function forbids(r: Of<"signature_forbids">): Line[] {
  if (r.rule === "permissions") return permitted(r);
  const who = `the ${KIND[r.kind]} by ${r.signer === null ? "an unnamed signer" : `"${r.signer}"`} (${RULE[r.rule]})`;
  // A redacted copy is a new file, so a signature that allows only that allows no change to this file.
  if (r.allows.every((f) => f === "redact"))
    return [
      keep(`signature_forbids: ${who} allows no change to this file.`),
      keep("Any write would make every validator report the certified document as changed."),
      keep(
        "Tell the user the file is certified against all changes. Do not copy its content into a new file to work around it.",
      ),
    ];
  return [
    keep(
      `signature_forbids: ${who} allows ${r.allows.map((f) => FAMILY[f]).join(", ")}; it forbids ${FAMILY[r.family]}.`,
    ),
    keep("A change it forbids would make every viewer show that signature as broken."),
    keep(
      "Tell the user what the signature allows. Do not put the change somewhere it is allowed instead.",
    ),
  ];
}

export const PDF_LINES: { readonly [K in PdfRefusal["code"]]: (r: Of<K>) => Line[] } = {
  page_not_found: (r) => [
    keep(`page_not_found: "${r.given}" names no page of the ${r.pages} in this draft.`),
    ...(r.didYouMean === null ? [] : [keep(`did you mean: "${r.didYouMean}"`)]),
  ],
  page_shifted: (r) => [
    keep(
      `page_shifted: page ${r.page} of draft ${r.base} is not the page ${r.page} of draft ${r.current}, and your expect matches the page there now.`,
    ),
    ...options(r.readings.map((x) => x.call)),
  ],
  field_not_found: (r) => [
    keep(`field_not_found: no field "${r.given}" in this file.`),
    ...r.closest.map((c) => keep(`closest: ${named(c.anchor, c.label ?? c.name)}`)),
  ],
  field_label_not_found: (r) => [
    keep(`field_label_not_found: no field's label holds every word of "${r.label}".`),
    ...r.closest.map((c) => keep(`closest: ${named(c.anchor, c.label)}`)),
  ],
  field_label_ambiguous: (r) => [
    keep(
      `field_label_ambiguous: "${r.label}" matches ${r.matches.length} fields; send one by its anchor.`,
    ),
    ...r.matches.map((m) =>
      keep(
        `  ${named(m.anchor, m.label)} on page ${m.page}${m.section === null ? "" : `, ${m.section}`}`,
      ),
    ),
  ],
  field_value_mismatch: (r) => [
    keep(
      `field_value_mismatch: ${named(r.target, r.label)} shows ${r.now}, not ${r.expect}.${r.holders.length === 0 ? "" : ` ${r.expect} is in ${r.holders.map((h) => named(h.anchor, h.label)).join(", ")}.`}`,
    ),
  ],
  expect_needed: (r) => [
    keep(
      `expect_needed: ${named(r.field, r.label)} shows ${r.now}. Send it as expect to overwrite it, or leave the field.`,
    ),
  ],
  value_not_a_choice: (r) => [
    keep(
      `value_not_a_choice: ${named(r.field, r.label)} takes one of: ${r.choices.map((c) => (c.export === c.shown ? c.shown : `${c.shown} [${c.export}]`)).join(", ")}. "${r.sent}" is not one of them.`,
    ),
  ],
  value_format: (r) => [
    keep(
      `value_format: ${named(r.field, r.label)} takes ${r.format}; "${r.sent}" ${r.readings.length > 1 ? "has more than one reading" : "does not read as one"}.`,
    ),
    ...(r.readings.length > 1 ? options(r.readings) : [keep(`example: ${r.example}`)]),
  ],
  value_too_long: (r) => [
    keep(
      `value_too_long: ${named(r.field, r.label)} takes ${r.max} characters; the value has ${r.got}.`,
    ),
  ],
  font_lacks_characters: (r) => [
    keep(
      `font_lacks_characters: ${named(r.target, r.label)} draws in ${r.font}, which has no glyph for ${either(r.chars.map((c) => `"${c}"`))} in "${r.sent}". A viewer would show blanks there.`,
    ),
    keep(
      "Ask the user whether to write it without those characters, or leave the field for a person to fill.",
    ),
  ],
  read_only_field: (r) => [
    keep(
      `read_only_field: ${named(r.field, r.label)} ${r.why === "signature" ? "is a signature field: only a person signs" : r.why === "button" ? "is a button and holds no value" : r.why === "flag" ? "is read-only" : `is a ${r.why.replace("_", "-")} field, which this tool does not fill`}.`,
    ),
  ],
  calculated_field: (r) => [
    keep(
      r.from === "script"
        ? `calculated_field: ${named(r.field, r.label)} is computed by a script, which the tools do not run.`
        : `calculated_field: ${named(r.field, r.label)} is computed from ${r.from.map((a) => `{${a}}`).join(" and ")}; fill those instead.`,
    ),
  ],
  field_locked: (r) => [
    keep(
      `field_locked: {${r.field}} is locked by the signature of ${r.signer === null ? "an unnamed signer" : `"${r.signer}"`}.`,
    ),
  ],
  xfa_unbound: (r) => [
    keep(
      `xfa_unbound: ${r.fields.map((a) => `{${a}}`).join(", ")} ${r.fields.length === 1 ? "has" : "have"} no node in the form's second (XFA) layer (${r.why}); a fill would leave the layers apart.`,
    ),
  ],
  readers_disagree: (r) => [
    keep(
      `readers_disagree: PDFium reads {${r.field}} as "${r.pdfium}" and the file's objects as "${r.objects}"; the tools do not write a field the two read differently.`,
    ),
  ],
  signature_forbids: forbids,
  file_read_only: (r) => [
    keep(
      `file_read_only: ${r.why === "portfolio" ? "this file is a portfolio" : r.why === "xfa_dynamic" ? "this form's fields are in XFA only" : "this signed file's cross-references needed repair"}, so the tools read it and write nothing.`,
    ),
  ],
  quote_not_found: (r) => [
    keep(
      `quote_not_found: "${r.quote}" is not ${r.page === null ? "in the file" : `on page ${r.page}`}.`,
    ),
    ...r.closest.map((c) => keep(`closest on page ${c.page}: "${c.line}" (${c.differs})`)),
    ...(r.onPages.length === 0 ? [] : [keep(`it is on page ${r.onPages.join(", ")}`)]),
  ],
  quote_ambiguous: (r) => [
    keep(
      `quote_ambiguous: "${r.quote}" occurs ${r.matches.length} times; send occurrence or every.`,
    ),
    ...r.matches.map((m) =>
      keep(`  page ${m.page} · {${m.block}} · occurrence ${m.occurrence} · "${m.context}"`),
    ),
  ],
  no_text_layer: (r) => [
    keep(
      `no_text_layer: page ${r.page} is ${r.kind === "scanned" ? "a scan" : `${r.kind} text`} with no text to quote.`,
    ),
  ],
  pdfa_forbids: (r) => [
    keep(
      `pdfa_forbids: the file declares ${r.part}, whose rule ${r.rule} forbids ${r.what.replace("_", " ")}.`,
    ),
  ],
  not_a_note: (r) => [
    keep(`not_a_note: {${r.note}} is a ${r.kind.replace("_", " ")}, not a note.`),
  ],
  foreign_note: (r) => [
    keep(
      `foreign_note: {${r.note}} is ${r.author === null ? "another author's" : `"${r.author}"'s`}; its text is never changed. The call below adds a note of yours in the same place.`,
    ),
  ],
  field_names_collide: (r) => [
    keep(
      `field_names_collide: both sources have fields named ${r.names.map((x) => `"${x}"`).join(", ")}.`,
    ),
  ],
  last_page: () => [keep("last_page: a PDF keeps at least one page.")],
  links_would_break: (r) => [
    keep(
      `links_would_break: deleting page ${r.pages.join(", ")} would leave these pointing nowhere:`,
    ),
    ...r.holders.map((h) =>
      keep(`  ${h.kind} ${h.anchor === null ? "" : `{${h.anchor}} `}"${h.what}"`),
    ),
  ],
  area_outside_page: (r) => [
    keep(
      `area_outside_page: ${r.rect.x0}, ${r.rect.top} to ${r.rect.x1}, ${r.rect.bottom} is outside page ${r.page}, which runs ${r.crop.x0}, ${r.crop.top} to ${r.crop.x1}, ${r.crop.bottom}.`,
    ),
  ],
  text_does_not_fit: (r) => [
    keep(
      `text_does_not_fit: "${r.quote}" in ${r.font} ${r.size} is ${r.oldWidth} pt wide; the new text would be ${r.newWidth} pt. The room is ${r.room} pt.`,
    ),
  ],
  font_forbids_edit: (r) => [
    keep(
      `font_forbids_edit: the licence of ${r.font} (fsType ${r.fsType}) forbids editing its text.`,
    ),
  ],
  text_not_editable: (r) => [
    keep(
      `text_not_editable: "${r.quote}" cannot be changed in place (${r.why.replaceAll("_", " ")}).`,
    ),
  ],
};
