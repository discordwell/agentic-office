// The edits of a call read against the file: which field, mark or line each one names, and what it asks of it, or why it
// cannot be read. A program may be in no typed language, so nothing of an edit is taken as given.
import type { FieldModel, PdfFillValue, RefusalReason } from "@agentic-office/contracts";
import { FB_VIEW } from "@agentic-office/contracts/pdf-view";
import { fieldEntry, manyLines, wireValue } from "@agentic-office/service/ao/pdf";
import { forbiddenFor } from "@agentic-office/service/core/pdf/fill";
import { fieldLine } from "@agentic-office/service/core/pdf/projection";
import type { PdfHeld } from "@agentic-office/service/session/pdf";
import type { FillValue, PdfOp } from "@agentic-office/types";
import type { Refusal } from "../types.ts";
import { Black } from "./black.ts";
import { has, lineIn, Marks, wordsIn, type Raw } from "./marks.ts";
import type { Read } from "./open.ts";
import { ofPages, pageList, type PageList } from "./pages.ts";
import { Running } from "./running.ts";
import { namesOf, refusalOf, refuse } from "./said.ts";
import type { Beside } from "./touched.ts";
import { isUnder, Words } from "./words.ts";
import type { PdfField, PdfLine } from "./types.ts";

/** What a call asks of a file, in the core's own operations, each with the edit it comes from. */
export interface Asked {
  readonly ops: readonly { readonly k: number; readonly op: PdfOp }[];
  readonly beside: PdfHeld["beside"];
  /** The edit that names each line of the file as it was given. */
  readonly of: ReadonlyMap<string, number>;
  /** Edits that are one with another edit of the call, each with that one. */
  readonly joined: ReadonlyMap<number, number>;
  readonly running: Running;
  readonly words: Words;
  /** What is blacked out once all else is done. */
  readonly black: Black;
  /** What becomes of the pages once the rest is done; null where they stay as they are. */
  readonly pages: PageList | null;
  readonly refused: readonly Refusal[];
}

const isRaw = (v: unknown): v is Raw => typeof v === "object" && v !== null && !Array.isArray(v);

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

type Valued = { readonly ok: true; readonly value: FillValue } | { readonly ok: false; readonly why: string };
const valued = (value: FillValue): Valued => ({ ok: true, value });
const CLEAR: FillValue = { t: "clear" };

/**
 * The choice a text names, by what it stores or by the words it shows, those of `first` before the other; "several"
 * where choices that store different values show the same words, and null where the core is to look for it.
 */
function choiceOf(f: PdfField, text: string, first: "value" | "shown"): number | "several" | null {
  for (const by of [first, first === "value" ? "shown" : "value"] as const) {
    const hits = f.choices.flatMap((c, i) => (c[by] === text ? [i] : []));
    if (new Set(hits.map((i) => f.choices[i]?.value)).size > 1) return "several";
    if (hits[0] !== undefined) return hits[0];
  }
  return null;
}

/** What a field takes, as the value a program gives says it; `first`: what a choice's text is looked for in first. */
function valueFor(f: PdfField, field: FieldModel, v: PdfFillValue, first: "value" | "shown"): Valued {
  const no = (why: string): Valued => ({ ok: false, why: `"${f.field}" ${why}` });
  if (f.kind === "checkbox") {
    if (typeof v !== "boolean" && v !== null) return no("is a checkbox: its value is true or false");
    // A radio button that stands alone is a box to a person, and is turned on by its one choice.
    const [only] = field.kind === "radio" ? field.choices : [];
    if (only !== undefined) return valued(v === true ? { t: "text", text: only.export } : CLEAR);
    return valued({ t: "check", on: v === true });
  }
  if (typeof v === "boolean") return no(`is no checkbox: its value is ${f.several ? "a list of its choices" : f.choices.length > 0 ? "one of its choices" : "a text"}, or null`);
  if (typeof v === "number" && !Number.isFinite(v)) return no("takes a number that can be written, and not NaN or Infinity");
  const texts = v === null || v === "" ? [] : typeof v === "string" || typeof v === "number" ? [String(v)] : v;
  if (texts.length === 0) return valued(CLEAR);
  if (f.choices.length === 0) {
    if (typeof v === "number") return valued({ t: "number", value: v });
    return typeof v === "string" ? valued({ t: "text", text: v }) : no("has no choices: its value is a text");
  }
  if (!f.several && texts.length > 1) return no("takes one of its choices, and not several");
  const at = texts.map((t) => choiceOf(f, t, first));
  const two = texts.find((_, i) => at[i] === "several");
  if (two !== undefined) return no(`has more than one choice that shows "${two}": give the value of one, ${f.choices.filter((c) => c.shown === two).map((c) => `"${c.value}"`).join(" or ")}, as \`value\``);
  const exports = at.map((i, k) => (typeof i === "number" ? field.choices[i]?.export : undefined) ?? texts[k] ?? "");
  return valued({ t: "choose", exports });
}

/** Whether a value a program gives is the one the field has, as `read` gives it. */
function hasIt(f: PdfField, v: PdfFillValue): boolean {
  const empty = (x: unknown): boolean => x === null || x === false || x === "" || (Array.isArray(x) && x.length === 0);
  return (empty(v) && empty(f.value)) || v === f.value || (Array.isArray(v) && JSON.stringify(v) === JSON.stringify(f.value));
}

/** The edits' share that is of fields. */
class Fields {
  readonly ops: { readonly k: number; readonly op: PdfOp }[] = [];
  /** The edit that sets each field, by the field's line. */
  readonly of = new Map<string, number>();
  private readonly read: Read;
  private readonly lines: readonly PdfField[];
  private readonly byName: ReadonlyMap<string, PdfField[]>;
  private readonly models: readonly FieldModel[];
  private readonly byAnchor: ReadonlyMap<FieldModel["anchor"], FieldModel>;
  constructor(read: Read, lines: readonly PdfLine[]) {
    this.read = read;
    this.lines = lines.filter((l) => l.part === "fields");
    this.byName = Map.groupBy(this.lines, (f) => f.field);
    this.models = read.model.form?.fields ?? [];
    this.byAnchor = new Map(this.models.map((f) => [f.anchor, f] as const));
  }

  named(k: number, e: Raw): PdfField | Refusal {
    const name = lineIn(e["field"]);
    return this.byName.get(name)?.[0] ?? refuse(k, "field_not_found", `The form has no field "${name}"${near(name, this.lines)}`);
  }

  /** Why the field does not take the value; null once it is asked. Fields that share one full name are one field, and each is set. */
  set(k: number, line: PdfField, given: unknown, first: "value" | "shown" = "value"): Refusal | null {
    const same = (this.byName.get(line.field) ?? [line]).filter((f) => f.kind === line.kind);
    return same.map((f) => this.one(k, f, given, first)).find((no) => no !== null) ?? null;
  }

  private one(k: number, line: PdfField, given: unknown, first: "value" | "shown"): Refusal | null {
    if (!isValue(given)) return refuse(k, "value_unread", "`value` is a text, a number, true or false, a list of texts, or null");
    const field = this.models[this.lines.indexOf(line)];
    const barred = field === undefined ? null : signedOff(this.read, field);
    if (barred !== null) return refusalOf(k, barred, namesOf(this.models));
    if (field === undefined || line.fixed !== null) return refuse(k, "field_fixed", `"${line.field}" is not changed: ${line.fixed ?? "it is no field of the form"}`);
    if (!this.of.has(line.line)) this.of.set(line.line, k);
    if (hasIt(line, given)) return null;
    const v = valueFor(line, field, given, first);
    if (!v.ok) return refuse(k, "value_unread", v.why);
    // The core takes a new value only with the one it replaces, which this call has just read.
    this.ops.push({ k, op: { op: "fill", field: field.anchor, value: v.value, expect: this.entry(field)?.expect ?? null, asGiven: true } });
    return null;
  }

  private entry(field: FieldModel): ReturnType<typeof fieldEntry> {
    return fieldEntry(fieldLine(field, this.read.model, this.byAnchor, FB_VIEW));
  }

  /** The field's line given anew: its words up to the colon as they are, and a value after them. */
  text(k: number, line: PdfField, text: string): Refusal | null {
    if (text === line.text) return null;
    const field = this.models[this.lines.indexOf(line)];
    const value = field === undefined ? "" : (this.entry(field)?.value ?? "");
    const head = value === "" ? line.text : line.text.slice(0, -value.length - 1);
    if (!text.startsWith(head)) return refuse(k, "line_unread", `A field's line keeps its words up to the colon, "${head}", and only what follows them changes`);
    const given = text.slice(head.length).replace(/^ /u, "");
    if (line.kind !== "checkbox" && line.choices.length === 0) return this.set(k, line, manyLines(given, line.multiline));
    const v = wireValue(line.kind === "checkbox" ? "box" : line.several ? "several" : "one", given.trim());
    return v.ok ? this.set(k, line, v.value, "shown") : refuse(k, "value_unread", `"${line.field}" is a checkbox: write checked or unchecked`);
  }
}

/** What an edit is told by, and what else it may say. The first that an edit has is what it is. */
const FORMS: readonly (readonly [name: string, beside: readonly string[]])[] = [
  ["field", ["value"]],
  ["running", ["pages", "at", "numbered", "size"]],
  ["pages", []],
  ["blackOut", ["page"]],
  ["back", ["from", "alone"]],
  ["answer", ["words"]],
  ["mark", ["page", "at", "on", "nth", "words", "width", "colour"]],
  ["tick", ["page", "at", "size", "colour"]],
  ["picture", ["page", "at", "width"]],
  ["after", ["text"]],
  ["remove", []],
  ["line", ["text", "page", "box", "words", "colour"]],
  ["text", ["page", "at", "size", "width", "colour"]],
];

/** Why an edit is none that a PDF takes: half of one, or two in one. */
function unformed(k: number, e: Raw): Refusal | null {
  const form = FORMS.find(([name]) => name in e);
  if (form === undefined) return refuse(k, "edit_unread", "The edit is none that a PDF takes: `{ field, value }`, `{ line, text }`, `{ after, text }`, `{ remove }`, `{ page, at, text }`, `{ pages }` and others");
  const [name, beside] = form;
  const more = Object.keys(e).find((key) => key !== name && e[key] !== undefined && !beside.includes(key));
  return more === undefined ? null : refuse(k, "edit_unread", `An edit with \`${name}\` has no \`${more.slice(0, 40)}\`${beside.length === 0 ? "" : `: beside it stand ${beside.map((b) => `\`${b}\``).join(", ")}`}`);
}

/** Each edit read, on a file whose lines are `lines`. */
export function askedOf(edits: readonly (readonly [number, unknown])[], read: Read, lines: readonly PdfLine[], { from, counts }: Beside): Asked {
  const [fields, marks, running, words, black] = [new Fields(read, lines), new Marks(read, from), new Running(read), new Words(read), new Black(read)];
  const { list, refused: unlisted } = pageList(edits, read.model.pages.length, counts);
  const barred = forbiddenFor(read.model, "pages");
  const byLine = new Map(lines.map((l) => [l.line, l] as const));
  const refused: Refusal[] = [...unlisted];
  const one = (k: number, e: unknown): Refusal | null => {
    if (!isRaw(e)) return refuse(k, "edit_unread", "An edit is an object, as `{ field, value }`");
    const no = unformed(k, e);
    if (no !== null) return no;
    if (ofPages(e)) return barred === null ? null : refusalOf(k, barred, namesOf([]));
    if ("running" in e) return running.put(k, e);
    if ("blackOut" in e) return black.take(k, e);
    if (has(e, "field")) {
      const line = fields.named(k, e);
      return "part" in line ? fields.set(k, line, e["value"]) : line;
    }
    if (has(e, "back") || has(e, "answer") || has(e, "mark") || (has(e, "page") && has(e, "at"))) return marks.take(k, e);
    if (!has(e, "line") && !has(e, "remove") && !has(e, "after")) return refuse(k, "edit_unread", "Words, a tick and a picture are put at a `page` and a place on it, `at`");
    const name = lineIn(e["line"] ?? e["remove"] ?? e["after"]);
    const line = byLine.get(name);
    if (line === undefined) return refuse(k, "line_not_found", `The file has no line "${name}". The names are those that \`read\` gives of these same bytes`);
    if (has(e, "after")) return isUnder(line) ? words.after(k, line, e["text"]) : refuse(k, "line_unread", "A new line stands `after` a printed one, or after a page's own line at the head of that page");
    if (line.part === "marks") {
      if (!has(e, "text")) return marks.take(k, e);
      const words = wordsIn(line, lineIn(e["text"]));
      return words === null ? refuse(k, "line_unread", "A mark's line keeps its words up to the colon, and only what follows them changes") : marks.take(k, { line: name, words });
    }
    if (line.part === "running") return has(e, "remove") ? running.remove(k, line) : running.text(k, line, lineIn(e["text"] ?? line.text));
    if (line.part === "pages") return refuse(k, "line_fixed", `A page's line takes no text: \`{ pages: [...] }\` puts pages in another order or turns them, and \`{ remove: "${name}" }\` takes this one out`);
    if (line.part === "words") {
      if (!has(e, "remove") && typeof e["text"] !== "string") return refuse(k, "edit_unread", "A printed line takes a `text`");
      return words.text(k, line, has(e, "remove") ? "" : lineIn(e["text"]));
    }
    if (has(e, "remove")) return fields.set(k, line, line.kind === "checkbox" ? false : null);
    return has(e, "text") ? fields.text(k, line, lineIn(e["text"])) : refuse(k, "edit_unread", "A field's line takes a `text`, and its name a `value`");
  };
  for (const [k, e] of edits) {
    const no = one(k, e);
    if (no !== null) refused.push(no);
  }
  return {
    ops: [...fields.ops, ...marks.ops, ...running.ops],
    beside: { pictures: marks.pictures, files: marks.files },
    of: new Map([...fields.of, ...marks.of, ...running.of, ...words.of]),
    joined: marks.joined,
    running,
    words,
    black,
    pages: list,
    refused,
  };
}
