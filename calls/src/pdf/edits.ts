// The edits of a call read against the file: which field, mark or line each one names, and what it asks of it, or why it
// cannot be read. A program may be in no typed language, so nothing of an edit is taken as given.
import type { FieldModel, PdfFillValue, RefusalReason } from "@agentic-office/contracts";
import { wireValue } from "@agentic-office/service/ao/pdf";
import { forbiddenFor } from "@agentic-office/service/core/pdf/fill";
import type { Refusal } from "../types.ts";
import type { Read } from "./open.ts";
import { namesOf, refusalOf, refuse } from "./said.ts";
import type { PdfField, PdfLine } from "./types.ts";

/** A field set to a value. */
export interface Fill {
  readonly k: number;
  readonly line: PdfField;
  readonly field: FieldModel;
  readonly value: PdfFillValue;
}
export interface Asked {
  readonly fills: readonly Fill[];
  readonly refused: readonly Refusal[];
}

type Raw = Readonly<Record<string, unknown>>;
const isRaw = (v: unknown): v is Raw => typeof v === "object" && v !== null && !Array.isArray(v);
const has = (e: Raw, ...keys: readonly string[]): boolean => keys.every((k) => e[k] !== undefined);

const isValue = (v: unknown): v is PdfFillValue =>
  v === null || ["string", "number", "boolean"].includes(typeof v) || (Array.isArray(v) && v.every((x) => typeof x === "string"));

/** The names nearest to one that no field has: those that share its last part, or hold it. */
function near(name: string, fields: readonly PdfField[]): string {
  const want = name.toLowerCase();
  const last = want.split(".").at(-1) ?? want;
  const hits = fields.filter((f) => [f.field, f.label ?? ""].some((t) => t.toLowerCase().includes(last) || (t !== "" && want.includes(t.toLowerCase()))));
  return hits.length === 0 ? "" : `. Near it are ${hits.slice(0, 3).map((f) => `"${f.field}"`).join(", ")}`;
}

/** What a signature or the file's lock has against a value in the field. */
function signedOff({ model }: Read, field: FieldModel): RefusalReason | null {
  if (field.kind === "signature" || field.kind === "push_button") return null;
  const [by] = field.lockedBy;
  if (by !== undefined) return { code: "field_locked", field: field.anchor, by, signer: model.signatures.find((s) => s.key === by)?.signer ?? null };
  return forbiddenFor(model, "fill");
}

type Valued = { readonly ok: true; readonly value: PdfFillValue } | { readonly ok: false; readonly why: string };
const valued = (value: PdfFillValue): Valued => ({ ok: true, value });

/** What a field takes, as the value a program gives says it. */
function valueFor(f: PdfField, field: FieldModel, v: PdfFillValue): Valued {
  const no = (why: string): Valued => ({ ok: false, why: `"${f.field}" ${why}` });
  if (f.kind === "checkbox") {
    if (typeof v !== "boolean" && v !== null) return no("is a checkbox: its value is true or false");
    // A radio button that stands alone is a box to a person, and is turned on by its one choice.
    const [only] = field.kind === "radio" ? field.choices : [];
    return valued(only === undefined ? v === true : v === true ? only.export : null);
  }
  if (typeof v === "boolean") return no(`is no checkbox: its value is ${f.several ? "a list of its choices" : f.choices.length > 0 ? "one of its choices" : "a text"}, or null`);
  if (Array.isArray(v)) return f.several || v.length < 2 ? valued(f.several ? v : (v[0] ?? null)) : no("takes one of its choices, and not several");
  if (v === null || v === "") return valued(null);
  return valued(String(v));
}

export function askedOf(edits: readonly (readonly [number, unknown])[], read: Read, lines: readonly PdfLine[]): Asked {
  const fills: Fill[] = [];
  const refused: Refusal[] = [];
  const models = read.model.form?.fields ?? [];
  const fields = lines.filter((l) => l.part === "fields");
  const byName = Map.groupBy(fields, (f) => f.field);
  const byLine = new Map(lines.map((l) => [l.line, l] as const));
  const set = (k: number, line: PdfField, given: PdfFillValue): void => {
    const field = models[fields.indexOf(line)];
    const barred = field === undefined ? null : signedOff(read, field);
    if (barred !== null) {
      refused.push(refusalOf(k, barred, namesOf(models)));
      return;
    }
    if (field === undefined || line.fixed !== null) {
      refused.push(refuse(k, "field_fixed", `"${line.field}" is not changed: ${line.fixed ?? "it is no field of the form"}`));
      return;
    }
    const v = valueFor(line, field, given);
    if (v.ok) fills.push({ k, line, field, value: v.value });
    else refused.push(refuse(k, "value_unread", v.why));
  };
  const byText = (k: number, line: PdfField, text: string): void => {
    const head = line.text.slice(0, line.text.length - (line.shown === "" && line.kind !== "checkbox" ? 0 : typed(line).length));
    if (!text.startsWith(head.trimEnd())) {
      refused.push(refuse(k, "line_unread", `A field's line keeps its words up to the colon, "${head.trimEnd()}", and only what follows them changes`));
      return;
    }
    const v = wireValue(line.kind === "checkbox" ? "box" : line.several ? "several" : line.choices.length > 0 ? "one" : "text", text.slice(head.trimEnd().length).trim());
    if (v.ok) set(k, line, v.value);
    else refused.push(refuse(k, "value_unread", `"${line.field}" is a checkbox: write checked or unchecked`));
  };
  for (const [k, edit] of edits) {
    if (!isRaw(edit)) refused.push(refuse(k, "edit_unread", "An edit is an object, as `{ field, value }`"));
    else if (has(edit, "field")) {
      const { field, value } = edit;
      const [line] = byName.get(String(field)) ?? [];
      if (line === undefined) refused.push(refuse(k, "field_not_found", `The form has no field "${String(field)}"${near(String(field), fields)}`));
      else if (!isValue(value)) refused.push(refuse(k, "value_unread", "`value` is a text, a number, true or false, a list of texts, or null"));
      else set(k, line, value);
    } else if (has(edit, "line", "text") || has(edit, "remove")) {
      const line = byLine.get(String(edit["line"] ?? edit["remove"]));
      if (line === undefined) refused.push(refuse(k, "line_not_found", `The file has no line "${String(edit["line"] ?? edit["remove"])}". The names are those that \`read\` gives of these same bytes`));
      else if (line.part !== "fields") refused.push(refuse(k, "not_served", "This edit of a PDF is not served yet"));
      else if (has(edit, "remove")) set(k, line, line.kind === "checkbox" ? false : null);
      else byText(k, line, String(edit["text"]));
    } else refused.push(refuse(k, "not_served", "This edit of a PDF is not served yet"));
  }
  return { fills, refused };
}

/** A field's value as its line ends with it. */
const typed = (f: PdfField): string => (f.text.endsWith(":") ? "" : f.kind === "checkbox" ? (f.value === true ? "checked" : "unchecked") : f.shown);
