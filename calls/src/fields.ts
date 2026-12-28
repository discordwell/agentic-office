// The fields of a form in a Word file: what each is and holds, on the line that shows it, and an edit that gives one a
// value, read for the field's kind before anything is written.
import { dateOf, formFields, numberOf, numberShown, type DocView, type FormField, type Shut } from "@agentic-office/service/core";
import type { AnchorId } from "@agentic-office/types";
import { atPlace, type Laid, type Layout } from "./layout.ts";
import type { Asks, Fault } from "./things.ts";
import type { Field } from "./types.ts";

const FIELD = "fld:";

const fieldOf = (f: FormField): Field => ({
  id: `${FIELD}${f.key}`,
  name: f.title === "" ? f.tag : f.title,
  tag: f.tag,
  kind: f.kind,
  value: f.kind === "picture" ? null : f.value,
  hint: f.hint,
  ...(f.kind === "choice" ? { choices: f.choices, ...(f.free ? { other: true as const } : {}) } : {}),
  ...(f.pattern === null ? {} : { pattern: f.pattern }),
  ...(f.day === null ? {} : { day: f.day }),
  ...(f.max === null ? {} : { longest: f.max }),
  open: f.shut === null,
});

/** The fields that each of these lines shows, by its name. */
export function fieldsBy(view: DocView, lines: readonly Pick<Laid, "line" | "scope" | "path">[]): Map<AnchorId, Field[]> {
  const out = new Map<AnchorId, Field[]>();
  const all = formFields(view);
  if (all.length === 0) return out;
  const lineAt = atPlace(lines);
  for (const f of all) {
    const line = lineOf(view, f, lineAt)?.line;
    if (line !== undefined) out.set(line, [...(out.get(line) ?? []), fieldOf(f)]);
  }
  return out;
}

const blockAt = (view: DocView, { sites: [site] }: FormField) =>
  view.stories.find((s) => s.scope === site?.scope)?.blocks[site?.block ?? -1];
function lineOf<L extends Pick<Laid, "scope" | "path">>(view: DocView, f: FormField, lineAt: ReturnType<typeof atPlace<L>>): L | undefined {
  const b = blockAt(view, f);
  return b === undefined ? undefined : lineAt(b.scope, b.path);
}

const SHUT: { readonly [K in Shut]: string } = {
  locked: "its maker locked what it holds",
  worked_out: "Word works out what it shows",
  holds_more: "it holds more than words, as a picture, a table or another field",
  picture: "it holds a picture",
  two_forms: "the file holds its text box in two forms that differ",
};

/** What an edit gives a field; null for an edit that is none of a field. */
export function fieldAsked(e: Readonly<Record<string, unknown>>, before: Layout): Asks | Fault | null {
  if (typeof e["field"] !== "string" || !("value" in e) || Object.keys(e).length !== 2) return null;
  const [id, given] = [e["field"], e["value"]];
  const f = id.startsWith(FIELD) ? formFields(before.view).find((x) => x.key === id.slice(FIELD.length)) : undefined;
  if (f === undefined) return { code: "field_unknown", said: `The file has no field ${id}.` };
  const called = f.title !== "" || f.tag !== "" ? `The field "${f.title === "" ? f.tag : f.title}" (${id})` : `The field ${id}`;
  if (f.shut !== null) return { code: "field_shut", said: `${called} takes no value here: ${SHUT[f.shut]}.` };
  const read = valueFor(f, given);
  if (typeof read === "object") return { ...read, said: `${called} ${read.said}` };
  const b = blockAt(before.view, f);
  const line = b === undefined ? undefined : before.lineAt(b.scope, b.path);
  const anchor = b === undefined ? undefined : before.anchorAt(b.scope, b.path);
  if (line === undefined || anchor === undefined) return { code: "field_unknown", said: `The file has no field ${id}.` };
  return {
    line,
    of: { thing: id, within: id },
    does: "fills",
    ops: (now) => {
      if (now.blockOf(line.line) === undefined || now.takenOut(line)) return { code: "line_removed", said: `Another edit takes the field ${id} out with its line.` };
      return read === f.value ? [] : [{ op: "set_field", anchor, field: f.key, value: read }];
    },
  };
}

/** The value as the field shows it, or why it takes none such. */
function valueFor(f: FormField, given: unknown): string | boolean | Fault {
  const no = (code: string, said: string): Fault => ({ code, said });
  if (f.kind === "tick") return typeof given === "boolean" ? given : no("value_unread", "is a tick: its value is true or false.");
  if (typeof given !== "string" && !(typeof given === "number" && Number.isFinite(given)))
    return no("value_unread", `takes ${f.kind === "number" ? "a number" : f.kind === "date" ? 'a date, as "2027-03-02"' : "words"}.`);
  const words = String(given).replace(/\r\n?/gu, "\n");
  if (words === "") return f.kind === "choice" && f.sites[0]?.is.k === "field" ? no("choice_unknown", `always holds one of its choices: ${choicesOf(f)}.`) : "";
  const long = f.max !== null && [...words].length > f.max;
  if (f.kind === "choice" && !f.free && !f.choices.includes(words))
    return no("choice_unknown", `has no choice "${words}": it takes ${choicesOf(f)}.`);
  if (f.kind === "date") return dateFor(f, words) ?? no("date_unread", `reads no date in "${words}": give it as "2027-03-02"${f.pattern === null ? "" : `, or as the field writes one, ${f.pattern}`}.`);
  if (f.kind === "number") {
    const value = typeof given === "number" ? given : numberOf(words, f.pattern);
    if (value === null) return no("number_unread", `reads no number in "${words}": give it as 1234.5${f.pattern === null ? "" : `, or as the field writes one, ${f.pattern}`}.`);
    const shown = f.pattern === null ? words : numberShown(value, f.pattern);
    return f.max !== null && [...shown].length > f.max ? no("too_long", `takes at most ${f.max} characters.`) : shown;
  }
  return long ? no("too_long", `takes at most ${f.max} characters, and the words have ${[...words].length}.`) : words;
}

const choicesOf = (f: FormField): string => f.choices.map((c) => `"${c}"`).join(", ");
const ISO = /^(\d{4})-(\d\d)-(\d\d)(?:T.*)?$/u;
/** A date in the field's own pattern. */
function dateFor({ pattern, lid }: FormField, words: string): string | null {
  const iso = ISO.exec(words.trim());
  const read = dateOf(iso === null ? words : `${iso[1]}-${iso[2]}-${iso[3]}`, { format: pattern ?? "yyyy-MM-dd", lid });
  if (read === null) return null;
  return pattern === null && iso === null ? words : read.shown;
}
