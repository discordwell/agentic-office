// Why an edit of a PDF is refused, as a stable code and a sentence that says to a program what would work.
import type { FieldModel, OpFamily, RefusalReason } from "@agentic-office/contracts";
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
