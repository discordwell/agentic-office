// Why a save could not write a line, in the folder's words: the core's refusal of the operation the line became, said
// as what to change in the line. The typed tools' words (an item of a call, a field path, a tool to send) never reach
// ao's receipt; each reason the core gives a folder save keeps its whole data.
import type { ProtectedPart, RefusalReason } from "@agentic-office/contracts";
import { KIND_WORDS, pendingLine } from "@agentic-office/contracts/view";
import { styleAtCommas } from "../folder/docx/parse/lead.ts";
import { fillGoes, shadeOf, TABLE_TAKES } from "../folder/docx/parse/table-words.ts";

type Code = RefusalReason["code"];
type Of<K extends Code> = Extract<RefusalReason, { readonly code: K }>;

const words = (text: string): string => text.replaceAll("_", " ");
const who = (author: string): string => (author === "" ? "no author" : author);
const LEAVE = "leave the line as it was";
const PART = `it is in a part of the document a save cannot change here: ${LEAVE}.`;
const LOCKED = `this form field is locked in the file (its contents cannot be edited), in Word too: ${LEAVE}, and tell the user.`;
const KEPT_ELSEWHERE = `Word keeps what this form field shows elsewhere in the file, as data or a picture, and would not show words written here: ${LEAVE}, and tell the user.`;
/** Why a section break stays (core/ops/carry.ts), and how its section is joined to the next one all the same. */
const joins = (what: string): string =>
  `without this break the pages before it would show the ${what} of the section after it: leave the line as it was, or first write "${what} as the section before" in the [ ] of the next ⟦section break⟧ or ⟦end of the document⟧ line and save, and then delete this line.`;
const KEPT_PART: Partial<Record<ProtectedPart, string>> = {
  section_properties:
    "a paragraph with words and the section break after them are one paragraph: delete both lines, or keep both.",
  locked_control: LOCKED,
  next_header: joins("header"),
  next_footer: joins("footer"),
  next_header_footer: joins("header and footer"),
  tracked_break: `the section after this break shows its header or footer, and Word tracks no change of those: ${LEAVE}, or delete it in a save without --track.`,
};
/** What else a table's line takes than its style (folder/docx/parse/table-words.ts, diff/looks.ts, table-line.ts). */
const TABLE_WORDS = `Name one of those or a built-in one, as [Table Grid]; the other words a table's line takes are its look: ${TABLE_TAKES.join(" · ")}, joined by " · ".`;
/** A fill typed on an old table's line, which reads as its style's name (diff/looks.ts readLook): where it goes. */
const filled = (word: string, fill: string): string =>
  `[${word}] is no table style, and a table's line takes no fill: ${fillGoes(`| [shaded ${fill}] words | [shaded ${fill}] words |`)}, for each cell you mean.`;
/** A style name that reads as a font and size, as "Arial 11 bold". */
const FACE_LIKE = /^(?!heading |toc |list )\S.*\s\d+(?:\.\d+)?(?:\s(?:bold|italic|pt))*$/iu;
const FACED =
  " A line's own font and size go in its [ ] as [<font> N pt], and bold as **words**.";
/** What a paragraph style's name refused says of how a [ ] is written. */
function bracketWords(style: string): string {
  const parted = styleAtCommas(style);
  if (parted === null) return FACE_LIKE.test(style) ? FACED : "";
  return ` A style and look words are parted by " · " in a [ ], as [${parted.join(" · ")}].`;
}
// A save that runs found the file as the folder was laid out from it (else ao save refuses whole), so a paragraph or
// words gone under a line are another change of the same save's doing.
const TAKEN =
  "another change of this save deletes or rebuilds the paragraph this line names: write this change in a save of its own, after the rest.";
const missed = (r: Of<"expected_text_mismatch">): string =>
  `"${r.expect}" is not in the paragraph as the rest of this save leaves it${r.closest === null ? "" : ` (nearest: "${r.closest.text}")`}: quote words it holds, or write this change in a save of its own.`;

const MARKUP: { readonly [K in Of<"markup_in_text">["found"]]: string } = {
  anchor:
    "its text holds an anchor such as {abc123}: an anchor goes only first on its line, before any - or [ ]; take it out of the text.",
  xml: "its text holds an XML tag: write the words only.",
  search_mark: "its text holds « » marks: write the words only.",
  atom_token:
    "its text holds a ⟦ or ⟧ that is no whole object: keep each ⟦…⟧ as the file has it, or write \\⟦ for the sign.",
};

const ATOM: { readonly [K in Of<"would_drop_atom">["how"]]: string } = {
  missing: "the line would cut into or drop",
  reordered: "the line puts in another order",
  added: "the line adds, which text cannot make,",
};

/** What a check of the written file failing on a line means for it. */
const CHECK: Readonly<Record<string, string>> = {
  "honesty.reject_differs":
    "with changes tracked, Reject in Word would not give back what the file held here",
  "honesty.properties_differ":
    "with changes tracked, Reject in Word would not give back the look the file had here",
  "honesty.accept_differs": "Accept in Word would not give the words this line asks for",
  "honesty.comment_missing": "the file would not hold the comment this line writes",
  "scope.unreceipted_change": "the file would change in more than this line asks",
  "round_trip.anchor_lost": "its paragraph would not survive the file being saved and opened again",
  "round_trip.revision_lost":
    "a tracked change in it would not survive the file being saved and opened again",
  "honesty.foreign_revision_changed": "another author's pending change in it would change",
  "honesty.decision_missing": "a change its ↳ line decides would still be pending",
  "honesty.own_revision_unsafe": "a tracked change in it would have markup no review can decide",
  "honesty.wrong_author": "a tracked change in it would not carry this save's author and date",
  "honesty.comment_changed": "a comment the document holds there would change",
  "honesty.comment_undeclared": "it would hold a comment no line of this save writes",
};
const checked = (kind: string): string =>
  `once written, ${CHECK[kind] ?? `the file fails the save's own check (${kind})`}; so this save held it back, with the lines that go in with it: save it alone, after the rest; if it is held again, put it back as the file has it and tell the user.`;
/** A check the written file fails on no line of the save: the save writes nothing rather than that file. */
const wholeChecked = (said: string): string =>
  `once written, the file would fail the save's own check (${said}) on no line this save changes, so nothing was written: save the lines in smaller parts to find the one that does it, and leave that line as the file has it.`;
/** A part the save would have changed though no line of the folder asks for it (folder/session/unasked.ts). */
const unaskedPart = (part: string): string =>
  `once written, ${part} would have changed too, which none of your lines asks for, so nothing was written: that is the save's fault and not yours. Save your lines in smaller parts to find the one that does it, leave that line as the file has it, and tell the user what the save could not write.`;
/** The read-back's words, its line as the save would leave it and why. */
function readBack(r: Of<"core_fault">, back: string): string {
  if (back === "joins the list")
    return `once saved, this line would join the list beside it as ${r.reads ?? "one of its items"}: to keep a typed number out of the list, write the line with no - and no [like] of an item, and the items' indent as its own, as below.`;
  const reads = r.reads ?? null;
  const cut = reads !== null && reads.length > 72 ? `${reads.slice(0, 71).trimEnd()}…` : reads;
  const read =
    cut === null
      ? "the folder would not read as you wrote it"
      : `this line would read "${cut}", not as you wrote it`;
  return `once saved, ${read} (${back}), which is the save's fault and not the line's: put the line back as the file has it, or take it out if it is new, and tell the user what the save could not write.`;
}

/** Another author's pending change in what the line rewrites, and the ↳ line that decides it, if one does. */
function theirs(r: Of<"overlaps_foreign_revision">): string {
  const p = r.revision;
  if (p.kind !== "insertion")
    return `it would rewrite a pending ${KIND_WORDS[p.kind]} by ${who(p.author)}${p.text === "" ? "" : ` ("${p.text}")`}, which stays theirs: accept or reject that change on its ↳ line first, or ${LEAVE}.`;
  const reject = pendingLine(p).replace(/^↳ pending /u, "↳ reject ");
  return `the words hold ${who(p.author)}'s pending insertion; to clear them too, reject it on its ↳ line in this save (or accept it, then the words are yours to delete): write ${reject}; or ${LEAVE}.`;
}

/** Each code a folder save can meet; null for one that is no fault: a line already as asked. */
const SAID: { readonly [K in Code]?: (r: Of<K>) => string | null } = {
  no_change: () => null,
  markup_in_text: (r) => MARKUP[r.found],
  invalid_input: (r) =>
    `the save could not turn this line into a change of the document: ${r.issues.map((i) => `${i.problem}; it needs ${i.expected}`).join("; ")}.`,
  overlaps_foreign_revision: theirs,
  unsafe_revision_shape: (r) =>
    `it holds tracked changes of a kind a save cannot change safely (${words(r.shape)}): ${LEAVE}.`,
  would_drop_atom: (r) =>
    `${ATOM[r.how]} ${r.atoms.join(", ")}: keep each ⟦…⟧ token and note mark whole and in its order; one left out is deleted.`,
  protected_part: (r) => KEPT_PART[r.part] ?? PART,
  read_only_scope: () => PART,
  opaque_target: () => `it holds an object a save cannot change or delete: ${LEAVE}.`,
  unsupported_in_v1: (r) =>
    r.capability === "fill_kind" ? KEPT_ELSEWHERE : `a save cannot do this yet (${words(r.capability)}): ${LEAVE}, or tell the user.`,
  style_not_found: (r) =>
    r.type === "table" && shadeOf(r.style) !== null
      ? filled(r.style, shadeOf(r.style) ?? "")
      : `the document has no ${r.type} style "${r.style}"${r.candidates.length === 0 ? "" : `; it has ${r.candidates.map((c) => `"${c.name}"`).join(", ")}`}. ${r.type === "table" ? TABLE_WORDS : 'Name one of those, or a built-in style such as [Heading 2]; or, to write "[" as text, type \\[.'}${bracketWords(r.style)}`,
  limit_exceeded: (r) =>
    `the change is too large (${words(r.limit)} ${r.got}, at most ${r.max}): save it in parts.`,
  ambiguous_occurrence: (r) => {
    const at = r.matches.map((m) => `#${m.occurrence} "…${m.before}${m.match}${m.after}…"`).join(" and ");
    const longer =
      r.once === undefined ? "" : `, or quote more of the words around the one you mean, as comment on "${r.once}"`;
    return `"${r.expect}" is in this line ${r.matches.length} times, ${at}: give the number of the one you mean after the quote, as comment on "${r.expect}" #2 for the second${longer}.`;
  },
  stale_target: () => TAKEN,
  expected_text_mismatch: missed,
  anchor_not_found: () => TAKEN,
  revision_not_found: () =>
    "the pending change it names is no longer in the file as the folder shows it: run ao open, then accept or reject it on its ↳ line as it is now.",
  core_fault: (r) => {
    const check = /^check: (.+)$/u.exec(r.id)?.[1];
    if (check !== undefined) return checked(check);
    const whole = /^whole check: (.+)$/u.exec(r.id)?.[1];
    if (whole !== undefined) return wholeChecked(whole);
    const part = /^unasked: (.+)$/u.exec(r.id)?.[1];
    if (part !== undefined) return unaskedPart(part);
    // The id is the core's own (a check's or the read-back's name): only what the read-back found reaches the model.
    const back = /^readback: (.*?)(?: of \{[0-9a-z]{6}\})?$/u.exec(r.id)?.[1];
    const tag = /^the line's \[tag\]: (.+)$/u.exec(back ?? "")?.[1];
    if (tag !== undefined)
      return `once saved, the line's tag would read ${tag}. Write the tag it would read, or put the line back as the file has it.`;
    // The writer's own fault, found by its check. The text names it, so a model does not split its lines to find it.
    return back === undefined
      ? "the save's own check found the file would not match your folder once this line was written, a fault of the save and not of the line: save the other lines, then this one in a save of its own; if it is refused again, put it back as the file has it and tell the user."
      : readBack(r, back);
  },
  // The cut (folder/docx/plan/cut.ts) puts two writes of one place in two batches: one that meets is the save's fault.
  batch_overlap: () =>
    "this line and another of this save would change one place at once, which is the save's fault and not the line's: save the other lines, then this one in a save of its own; if it is refused again, put it back as the file has it and tell the user.",
  own_revision: () =>
    "the change it decides is one this same save writes, which a save cannot accept or reject: leave the ↳ line pending, and write the words you want in the line above.",
};

/** One sentence of why, then what to do, for a refusal on a line; null for a reason that is no fault (no_change). */
export function folderReason(r: RefusalReason): string | null {
  // The table is keyed by code, so each entry takes its own reason; TypeScript cannot follow the key to the entry.
  const said = SAID[r.code] as ((r: RefusalReason) => string | null) | undefined;
  return said === undefined
    ? "the save could not write this line: put it back as the file has it, and tell the user what it asked."
    : said(r);
}
