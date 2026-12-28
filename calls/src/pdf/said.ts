// Why an edit of a PDF is refused, as a stable code and a sentence that says to a program what would work.
import type { FieldModel, OpFamily, RefusalReason } from "@agentic-office/contracts";
import type { NewRefusal } from "@agentic-office/service/core/pdf/print";
import type { WordsRefusal } from "@agentic-office/service/core/pdf/words";
import type { Refusal } from "../types.ts";
import { sentence } from "../said.ts";

/** What a field is called in a sentence. */
export type NameOf = (anchor: string) => string;

const MAY: Readonly<Record<OpFamily, string>> = {
  fill: "filling fields",
  annotate: "marks",
  pages: "other pages",
  text: "other words",
  redact: "blacking out",
};
const BREAKS = "With `breakSignature: true` it is made all the same, and the signatures are taken out of the file";

export const placesOf = (n: number): string => (n === 1 ? "1 place" : `${n} places`);

/** Why a field is not written, by what the engine says of it. */
export const FIXED = {
  flag: "it is read-only",
  signature: "it is a signature, which is made by a program that signs",
  button: "it is a button, which holds no value",
  rich_text: "it holds rich text, which is not written here",
  password: "it is a password's field, which is not written here",
  file_select: "it takes a file's path, which is not written here",
  two_ways: "programs read its value in two ways",
} as const;

/** The reason as `[code, sentence]`; `engine`: the engine's own words of it, for one not worded here. */
export function reasonSaid(r: RefusalReason, nameOf: NameOf): readonly [string, string] {
  switch (r.code) {
    case "field_not_found":
      return [r.code, `The form has no field "${r.given}"${r.closest.length === 0 ? "" : `. Near it are ${r.closest.map((c) => `"${c.name}"`).join(", ")}`}`];
    case "value_not_a_choice":
      if (r.sent === "null") return [r.code, `${nameOf(r.field)} cannot be emptied: the form keeps one of its choices once one is made`];
      return [r.code, `"${r.sent}" is none of the choices of ${nameOf(r.field)}: ${r.choices.map((c) => `"${c.shown || c.export}"`).join(", ")}`];
    case "value_format":
      if (r.words !== undefined) return [r.code, `${nameOf(r.field)} takes ${r.format}, and "${r.sent}" has words beside it: give the number alone, like "${r.example}"`];
      if (r.readings.length > 1) return [r.code, `"${r.sent}" can be read in more than one way as ${r.format}: give ${readings(r.readings)}`];
      return [r.code, `"${r.sent}" does not read as ${r.format}, which ${nameOf(r.field)} takes: give it like "${r.example}"`];
    case "value_too_long":
      return [r.code, `${nameOf(r.field)} takes ${r.max} characters at the most, and the value has ${r.got}`];
    case "font_lacks_characters":
      return ["letters_missing", `The typeface at hand has no ${r.chars.map((c) => `"${c}"`).join(", ")}, so a viewer would show a gap in "${r.sent}"`];
    case "read_only_field":
      return ["field_fixed", `${nameOf(r.field)} is not changed: ${FIXED[r.why]}`];
    case "calculated_field":
      return ["field_fixed", `${nameOf(r.field)} is not changed: the form works it out${r.from === "script" ? " with a script" : ` from ${r.from.map(nameOf).join(" and ")}, which can be changed`}`];
    case "unsupported_in_v1":
      if (r.capability === "mark_colour") return ["colour_fixed", "The mark is a drawing with colours of its own, as a picture is, and takes no other: put a new one in its place"];
      return ["field_fixed", `${r.anchor === null ? "The field" : nameOf(r.anchor)} is not changed: ${FIXED.rich_text}`];
    case "field_locked":
      return ["signature_forbids", `${nameOf(r.field)} is locked by the signature${r.signer === null ? "" : ` of ${r.signer}`}. ${BREAKS}`];
    case "signature_forbids": {
      const left = r.allows.filter((f) => f !== "redact").map((f) => MAY[f]);
      const whose = r.kind === "permissions" ? "The lock its owner put on the file" : `The signature${r.signer === null ? "" : ` of ${r.signer}`}`;
      const said = `${whose} does not allow ${MAY[r.family]}${left.length === 0 ? "" : `; it allows ${left.join(" and ")}`}`;
      return r.kind === "permissions" ? ["lock_forbids", said] : [r.code, `${said}. ${BREAKS}`];
    }
    case "file_read_only":
      return ["file_fixed", "Nothing can be written into this file"];
    case "batch_overlap":
      return ["edits_overlap", "Another edit of the call sets the same value otherwise"];
    case "xfa_unbound":
      return ["field_fixed", `${nameOf(r.fields[0] ?? "")} is not changed: the form keeps its values twice, and has no second place for this one`];
    case "readers_disagree":
      return ["field_fixed", `${nameOf(r.field)} is not changed: ${FIXED.two_ways}, "${r.pdfium}" and "${r.objects}"`];
    case "core_fault":
      return ["check_failed", "What this edit makes of the file did not pass ao's own check, so it is not written: a fault of ao and not of the edit"];
    default:
      return [r.code, "The edit cannot be made in this file"];
  }
}

function readings(calls: Extract<RefusalReason, { code: "value_format" }>["readings"]): string {
  const values = calls.flatMap((c) => {
    const [first] = (c.input["fields"] ?? []) as readonly { readonly value?: unknown }[];
    return first?.value === undefined ? [] : [JSON.stringify(first.value)];
  });
  return values.join(" or ");
}

export const refusalOf = (edit: number | null, r: RefusalReason, nameOf: NameOf): Refusal => {
  const [code, said] = reasonSaid(r, nameOf);
  return { edit, code, said: sentence(said) };
};
export const refuse = (edit: number | null, code: string, said: string): Refusal => ({ edit, code, said: sentence(said) });

export const namesOf = (fields: readonly FieldModel[]): NameOf => {
  const byAnchor = new Map<string, string>(fields.map((f) => [f.anchor, `"${f.fullName}"`]));
  return (a) => byAnchor.get(a) ?? "The field";
};

const several = (list: readonly string[]): string => list.slice(0, 8).map((c) => `"${c}"`).join(", ");
const PLACED = "`{ page, at, text }` puts words anywhere on a page";

/** Why a printed line is not worded otherwise. */
export function wordsSaid(r: WordsRefusal, gone = false): readonly [string, string] {
  switch (r.why) {
    case "room":
      return ["no_room", `"${r.text}" has ${r.has} characters, and the line has room for about ${r.fits} there: give fewer, as no word of a PDF moves to another line. What is left over can stand on a line of its own, with \`after\``];
    case "letters":
      return ["letters_missing", `The typefaces in the file and at hand have no ${several(r.missing)}, which "${r.text}" needs: give other words`];
    case "cells":
      return ["cells_differ", 'The line has cells parted by " | " or lines parted by " · ", and the new text has another number of them: keep each where it stood, and change the words between'];
    case "looks":
      return ["looks_mixed", "The word has letters of more than one size, and it cannot be told which each new letter takes: give as many letters as it had"];
    case "leftward":
      return ["leftward", `The words run from right to left, and are not set on a page here: ${PLACED} that run to the right, and a picture of them can be put there too`];
    case "slant":
      return ["line_fixed", `The words stand at a slant, and are not written: ${PLACED}`];
    case "scan":
      return ["page_scanned", `The page is a picture of its words, which stays as it is: ${PLACED}, over the picture`];
    case "attached":
      if (gone) return ["words_attached", `${r.kind === "colour" ? "A colour drawn behind" : "A line drawn under or through"} the words would stay on the page without them: word the line otherwise`];
      return ["words_attached", `${{ line: "A line drawn under or through", colour: "A colour drawn behind", link: "A link over" }[r.kind]} the words would not fit the new ones: give words about as long as the old`];
    case "unread":
      return ["line_fixed", `The page draws these words as shapes, or in a typeface that is not read, so they stay: ${PLACED}`];
  }
}

/** Why a new line is not printed. */
export function newLineSaid(r: NewRefusal): readonly [string, string] {
  switch (r.why) {
    case "letters":
      return ["letters_missing", `The typefaces in the file and at hand have no ${several(r.missing)}: give the line without ${r.missing.length === 1 ? "it" : "them"}`];
    case "shaped":
      return ["letters_missing", `${several(r.missing)} join or turn with the letters beside them, and are not set on a page here: a picture of the words can be put there`];
    case "where":
      return ["page_scanned", `The page is a scan, on which no free place can be told: ${PLACED}`];
    case "cells":
      return ["cells_differ", "No row beside the line has as many cells: give each cell's words with `{ page, at, text }`"];
    case "there":
      return ["line_there", r.says === null ? "The page has that line already" : `The page has that entry already, with ${r.says}: change its own line`];
    case "wide":
      return ["no_room", `A word of the line is wider than the page's text at ${r.size} points: begin the line with \`{${Math.max(4, Math.floor(r.size * 0.7))} pt}\` to have it smaller`];
    case "taken": {
      const free = r.free === null ? `The page has no free place of its size: ${PLACED}` : `The page is free for it ${r.free}% down: begin the line with \`{${r.free}% down}\``;
      const on = r.on === "foot" ? "under the foot of the page's text" : r.on === "edge" ? "past the edge of the page" : r.on === "drawing" ? "on a line or a picture" : `on "${r.on.words}"`;
      return ["no_room", `The line would stand ${on}. ${free}`];
    }
  }
}
