// What a refusal says: one sentence that names the code, then the data the model needs to act without another read.
// Anchors, actors and displaced operations are always shown; long block text is the first thing cut.
import type { CallRenderer } from "@agentic-office/tools";
import type { AnchorFate } from "@agentic-office/types";
import type { RefusalCode } from "../codes.ts";
import { DECK_CAPABILITIES, DECK_LINES } from "../deck/reason-lines.ts";
import { PDF_CAPABILITIES, PDF_LINES } from "../pdf/reason-lines.ts";
import type { AnchorCandidate, Capability, ProtectedPart, RefusalReason } from "../refusal.ts";
import { SHEET_CAPABILITIES, SHEET_LINES } from "../sheet/reason-lines.ts";
import { plural, storyName } from "../view/lines.ts";
import { drop, keep, placeText, type Line } from "./text.ts";

const CAPABILITIES: { readonly [K in Capability]: string } = {
  ...SHEET_CAPABILITIES,
  ...DECK_CAPABILITIES,
  ...PDF_CAPABILITIES,
  table_structure:
    "changing the columns of a table whose rows start or end with empty grid columns",
  format_change: "changing formatting",
  comment_write: "removing comments",
  review_accept_reject: "accepting or rejecting tracked changes",
  fill_kind:
    "filling a date, checkbox or picture control, a repeating section, a control bound to custom XML, or a simple merge field",
  move: "moving text",
  counted_replace: "replacing every occurrence in one call",
  fill_block_links: "filling a block control with paragraphs that hold links",
};

function fateText(fate: AnchorFate): string {
  switch (fate.fate) {
    case "live":
      return "it is in the draft";
    case "deleted":
      return `op ${fate.byOp} deleted its block in draft ${fate.inDraft}`;
    case "never_issued":
      return "no result in this session issued it";
    case "other_document":
      return `it belongs to "${fate.doc}"`;
    case "outside_version":
      return `the deck was saved outside ao and read again in draft ${fate.inDraft}, with new anchors`;
    case "lost_in_outside_save":
      return `a save outside ao changed its unit, and draft ${fate.inDraft} could not pair it`;
  }
}

/** A candidate's anchor stays under any budget; its text is cut first. */
function candidates(label: string, list: readonly AnchorCandidate[]): Line[] {
  return list.flatMap((c) => [
    keep(`${label}: {${c.anchor}}${c.slide === undefined ? "" : ` on slide ${c.slide}`}`),
    drop(`  "${c.text}"`),
  ]);
}

const item = (index: number): string => `item ${index + 1} of the call`;
const words = (text: string): string => text.replaceAll("_", " ");
const MALFORMED = {
  bad_check_char: "its check character is wrong",
  bad_length: "an anchor has six characters",
  bad_alphabet: "it holds a character no anchor has",
} as const;
/** A token left out of replace is deleted; these are what is still refused. */
const ATOMS = {
  missing: (a: string) =>
    `the edit would cut or drop ${a}. Start and end a span outside a ⟦…⟧ token, and keep note numbers and references.`,
  reordered: (a: string) =>
    `replace has ${a} in another order. Keep the ⟦…⟧ tokens you keep in their order; one left out is deleted.`,
  added: (a: string) => `replace adds ${a}, which text cannot write. Leave it out.`,
} as const;
/** The parts a person protects by the document itself, each said as the person would find it in Word. */
const PROTECTED: Partial<Record<ProtectedPart, string>> = {
  letterhead:
    "is in a header or footer that holds only a picture or a drawing, such as a letterhead, which you may not edit.",
  restricted_editing:
    "is in a header or footer, and the document restricts editing there (in Word: Review, Restrict Editing). Ask the user to lift the restriction.",
  next_header: "ends a section whose pages would show the next section's header without it.",
  next_footer: "ends a section whose pages would show the next section's footer without it.",
  next_header_footer: "ends a section whose pages would show the next section's header and footer without it.",
  tracked_break: "ends a section whose header or footer the next one shows, and Word tracks no change of those.",
};
const NO_CHANGE = {
  same_text: (i: number) => `${item(i)} would leave the text as it is`,
  already_deleted: (i: number) => `${item(i)} names a block that is already deleted`,
  empty_batch: () => "the call holds no operation",
  nothing_to_revert: () => "none of the ops named is live",
  nothing_to_review: () => "no pending change of another author matches the selection",
  already_resolved: (i: number) => `${item(i)} names a thread that is already resolved`,
  already_open: (i: number) => `${item(i)} names a thread that is open`,
  already_formatted: (i: number) => `${item(i)} names a block that already has that formatting`,
  already_filled: (i: number) => `${item(i)} would fill a slot with the value it already holds`,
  already_empty: (i: number) =>
    `${item(i)} names the last paragraph of its container, which is already empty and stays: a cell, note, header, footer or body always holds one paragraph`,
} as const;

type Of<K extends RefusalCode> = Extract<RefusalReason, { readonly code: K }>;

const LINES: { readonly [K in RefusalCode]: (r: Of<K>) => Line[] } = {
  ...SHEET_LINES,
  ...DECK_LINES,
  ...PDF_LINES,
  document_not_found: (r) => [
    keep(
      r.candidates.length === 0
        ? "document_not_found: this session holds no document yet. To make one, call doc.create."
        : `document_not_found: no document "${r.doc}" in this session.`,
    ),
    ...(r.candidates.length === 0
      ? []
      : [keep(`documents: ${r.candidates.map((c) => `"${c}"`).join(", ")}`)]),
  ],
  anchor_malformed: (r) => [
    keep(`anchor_malformed: "${r.given}" is not an anchor (${MALFORMED[r.why]}).`),
    ...candidates("did you mean", r.didYouMean),
  ],
  anchor_not_found: (r) => [
    keep(`anchor_not_found: {${r.anchor}} is not in this draft: ${fateText(r.fate)}.`),
    ...candidates("did you mean", r.candidates),
  ],
  expected_text_mismatch: (r) => [
    keep(`expected_text_mismatch: "${r.expect}" is not in {${r.anchor}}.`),
    drop(`block now: ${r.blockText}`, 3),
    ...(r.closest === null ? [] : [drop(`closest: "${r.closest.text}" (${r.closest.differs})`)]),
    ...candidates("also found in", r.elsewhere),
    ...(r.others ?? []).flatMap((o) => [
      keep(`"${o.expect}" is not in {${o.anchor}} either.`),
      drop(`block now: ${o.blockText}`, 3),
    ]),
  ],
  ambiguous_occurrence: (r) => [
    keep(
      `ambiguous_occurrence: "${r.expect}" occurs ${r.matches.length} times in {${r.anchor}}. Add occurrence.`,
    ),
    ...r.matches.map((m) => drop(`occurrence ${m.occurrence}: ${m.before}«${m.match}»${m.after}`)),
  ],
  text_not_found: (r) => [
    keep(
      `text_not_found: "${r.expect}" (${item(r.index)}) is not in the document as a search finds it.`,
    ),
    ...(r.closest === null
      ? []
      : [keep(`closest: {${r.closest.anchor}} "${r.closest.text}" (${r.closest.differs})`)]),
    ...(r.notSearched === 0
      ? []
      : [
          keep(
            `not searched: ${plural(r.notSearched, "unit")} of text boxes, floating pictures and block controls`,
          ),
        ]),
  ],
  text_matches_several: (r) => [
    keep(
      `text_matches_several: "${r.expect}" occurs ${r.candidates.length} times. Name the one you mean with its anchor.`,
    ),
    ...r.candidates.map((c) =>
      keep(
        `  {${c.anchor}} (${placeText(c.place)}${c.occurrence > 1 ? `, occurrence ${c.occurrence}` : ""}): "${c.text}"`,
      ),
    ),
  ],
  stale_target: (r) => [
    keep(
      `stale_target: {${r.anchor}} changed after the draft you read (base ${r.base}). ${r.by.kind === "your_op" ? `Your op ${r.by.op}` : r.by.actor.author} changed it.`,
    ),
    drop(`block now: ${r.textNow}`, 3),
  ],
  no_change: (r) => [keep(`no_change: ${NO_CHANGE[r.why](r.index)}. Nothing needs doing.`)],
  protected_part: (r) => [
    keep(
      `protected_part: {${r.anchor}} ${PROTECTED[r.part] ?? `is in the ${words(r.part)}, which you may not edit.`}`,
    ),
  ],
  read_only_scope: (r) => [
    keep(
      `read_only_scope: {${r.anchor}} is in the ${storyName(r.scope)}, which is read only in this version.`,
    ),
  ],
  opaque_target: (r) => [
    keep(`opaque_target: {${r.anchor}} is a ${r.construct} unit, which this version cannot edit.`),
  ],
  would_drop_atom: (r) => [
    keep(`would_drop_atom: in {${r.anchor}} ${ATOMS[r.how](r.atoms.join(", "))}`),
  ],
  overlaps_foreign_revision: (r) => [
    keep(
      `overlaps_foreign_revision: in {${r.anchor}} the change would have to rewrite a pending ${r.revision.kind} by ${r.revision.author === "" ? "no author" : r.revision.author}, which stays theirs. Ask the user to decide it first, or leave it.`,
    ),
    drop(`their change: "${r.revision.text}"`),
  ],
  unsafe_revision_shape: (r) => [
    keep(
      r.rev === undefined
        ? `unsafe_revision_shape: {${r.anchor ?? "?"}} holds tracked changes this version cannot edit safely (${words(r.shape)}).`
        : `unsafe_revision_shape: ${r.rev}${r.anchor === null ? "" : ` in {${r.anchor}}`} has markup no review can decide safely (${words(r.shape)}). Leave it for a person.`,
    ),
  ],
  markup_in_text: (r) => [
    keep(
      `markup_in_text: ${item(r.index)} holds ${words(r.found)} markup at character ${r.at + 1}. Send match text only.`,
    ),
  ],
  batch_overlap: (r) => [
    keep(
      r.cover === undefined
        ? `batch_overlap: ${item(r.first)} and ${item(r.second)} both change {${r.anchor}}. Send them as one edit.`
        : `batch_overlap: ${item(r.first)} and ${item(r.second)} change words of {${r.anchor}} that overlap. Send them as one edit of "${r.cover}".`,
    ),
  ],
  revert_blocked: (r) => [
    keep(
      `revert_blocked: op ${r.op} cannot be reverted alone: ${r.dependents.map((d) => `op ${d}`).join(", ")} ${r.dependents.length === 1 ? "depends" : "depend"} on it.`,
    ),
  ],
  reapply_displaced: (r) => [
    keep(
      `reapply_displaced: {${r.anchor}} holds ${r.displaced.actor.author}'s text now, and your op ${r.displaced.op} on {${r.displaced.anchor}} was displaced. Do not restore text a person replaced.`,
    ),
    drop(`theirs: ${r.displaced.theirs}`),
    drop(`yours: ${r.displaced.yours}`),
  ],
  unsupported_in_v1: (r) => [
    keep(
      `unsupported_in_v1: ${CAPABILITIES[r.capability]} is not supported in this version${r.anchor === null ? "" : ` ({${r.anchor}})`}.`,
    ),
  ],
  invalid_input: (r) => [
    keep(`invalid_input: ${plural(r.issues.length, "problem")} with the input.`),
    ...r.issues.map((i) =>
      keep(
        `${i.path === "" ? "input" : i.path}: ${i.problem}; expected ${i.expected}${i.didYouMean === null ? "" : `; did you mean ${i.didYouMean}`}`,
      ),
    ),
  ],
  limit_exceeded: (r) => [
    keep(`limit_exceeded: ${words(r.limit)} is ${r.got}, above the most allowed, ${r.max}.`),
  ],
  turn_closed: (r) => [
    keep(
      `turn_closed: ${r.closedBy === "end_of_turn" ? "the turn has ended" : `call ${r.closedBy} closed this turn`}. Nothing more can be written.`,
    ),
  ],
  own_revision: (r) => [
    keep(
      `own_revision: ${r.revisions.join(", ")} ${r.revisions.length === 1 ? "is" : "are"} your own change${r.revisions.length === 1 ? "" : "s"} from this turn. Take ${r.revisions.length === 1 ? "it" : "them"} back with doc.revert of op ${r.ops.join(", op ")}.`,
    ),
  ],
  revision_not_found: (r) => [
    keep(`revision_not_found: no pending change of another author has the key ${r.key}.`),
    ...r.candidates.flatMap((c) => [
      keep(`candidate: ${c.key} (${words(c.kind)} by ${c.author === "" ? "no author" : c.author})`),
      drop(`  "${c.text}"`),
    ]),
  ],
  core_fault: (r) => [
    keep(
      `core_fault: ao's ${words(r.guard).replace(/ check$/u, "")} check stopped the write (${r.id}).`,
    ),
  ],
  comment_not_found: (r) => [
    keep(
      `comment_not_found: no comment listed under {${r.anchor}} holds "${r.comment}". ${r.listed.length === 0 ? "No comment is listed there." : `Listed there: ${plural(r.listed.length, "comment")}.`}`,
    ),
    ...r.listed.flatMap((c) => [keep(`${c.key} by ${c.author}`), drop(`  "${c.text}"`)]),
  ],
  style_not_found: (r) => [
    keep(
      `style_not_found: this document defines no ${r.type} style "${r.style}".${r.latent ? " It is a built-in style the document lists but has not defined, and a format applies only defined styles." : ""}`,
    ),
    ...(r.candidates.length === 0
      ? [keep(`The document defines no ${r.type} style.`)]
      : [keep(`defined ${r.type} styles: ${r.candidates.map((c) => `"${c.name}"`).join(", ")}`)]),
  ],
  slot_not_found: (r) => [
    keep(
      `slot_not_found: no content control, merge field or {{tag}} is named "${r.name}". ${r.candidates.length === 0 ? "This document has no fillable names." : `Fillable names, nearest first: ${plural(r.candidates.length, "name")}.`}`,
    ),
    ...r.candidates.map((c) =>
      keep(
        `"${c.name}" (${c.kind.replace("_", " ")}${c.title === null ? "" : `, "${c.title}"`}) in {${c.anchor}}`,
      ),
    ),
  ],
  contents_refused: (r) => [
    keep(
      `contents_refused: nothing was put at {${r.anchor}}: ${
        {
          place: "no list of contents or caption can stand there. Name a paragraph, a heading or a table of the body.",
          no_heading: "the document has no heading of these levels to list.",
          no_caption: "no caption has that label.",
          listed: "the document has such a list.",
        }[r.why]
      }${r.list === null ? "" : ` It is at {${r.list}}${r.left === null ? "" : `, and no save brings it up to date: ${r.left}`}.`}${r.labels.length === 0 ? "" : ` The labels of its captions: ${r.labels.map((l) => `"${l}"`).join(", ")}.`}`,
    ),
  ],
  name_taken: (r) => [
    keep(
      `name_taken: this session already has a file named "${r.name}". ${r.made ? "Your doc.create made it this turn, so that call landed: write to it." : "To change that file, write to it; for a new file, send another name."}`,
    ),
  ],
  format_not_served: (r) => [
    keep(
      `format_not_served: ${r.served.length === 0 ? "these tools make no new file here" : `these tools make new ${r.served.map((f) => `.${f}`).join(", ")} files`}, not .${r.format}.`,
    ),
  ],
};

/** The lines that state a refusal's reason and its data. */
export function reasonLines(reason: RefusalReason): Line[] {
  // The table is keyed by code, so each entry takes its own reason; TypeScript cannot follow the key to the entry.
  return (LINES[reason.code] as (r: RefusalReason) => Line[])(reason);
}

/** A reason's lines as the caller's surface names tools: a deck reason's options are whole calls under canonical names. */
export function namedReasonLines(reason: RefusalReason, render: CallRenderer): Line[] {
  const lines = reasonLines(reason);
  return reason.code in DECK_LINES
    ? lines.map((l) => ({ ...l, text: render.names(l.text) }))
    : lines;
}
