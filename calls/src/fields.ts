// The fields of a form in a Word file: what each is and holds, on the line that shows it, and an edit that gives one a
// value, read for the field's kind before anything is written.
import type { OpenDocument } from "@agentic-office/contracts";
import { dateOf, formFields, heldFor, nthOf, numberOf, numberShown, viewOf, type FormField, type Shut, type StoryView } from "@agentic-office/service/core";
import type { AnchorId, SetField } from "@agentic-office/types";
import type { Laid, Layout } from "./layout.ts";
import type { Asks, Fault } from "./things.ts";
import type { Field } from "./types.ts";

export const FIELD = "fld:";

const fieldOf = (f: FormField): Field => ({
  id: `${FIELD}${f.key}`,
  name: f.title === "" ? f.tag : f.title,
  tag: f.tag,
  kind: f.kind,
  value: f.kind === "picture" ? null : f.value,
  hint: f.value === "" ? f.hint : null,
  ...(f.kind === "choice" ? { choices: f.choices, ...(f.free ? { other: true as const } : {}) } : {}),
  ...(f.pattern === null ? {} : { pattern: f.pattern }),
  ...(f.day === null ? {} : { day: f.day }),
  ...(f.max === null ? {} : { longest: f.max }),
  ...(f.tie === null ? {} : { tied: f.tie.name, ...(f.stale === null || f.stale === f.value ? {} : { shows: f.stale }) }),
  open: f.shut === null,
});

/** The fields that each line shows, by its name. `lineOn`: the line of a block. */
export function fieldsBy(doc: OpenDocument, lineOn: (story: number, block: number) => Pick<Laid, "line"> | undefined): Map<AnchorId, Field[]> {
  const out = new Map<AnchorId, Field[]>();
  const { stories } = viewOf(doc);
  for (const f of formFields(doc)) {
    const line = lineOf(stories, f, lineOn)?.line;
    if (line !== undefined) out.set(line, [...(out.get(line) ?? []), fieldOf(f)]);
  }
  return out;
}

/** The line that shows a field; undefined for none. */
export const fieldLine = ({ doc, lineOn }: Pick<Layout, "doc" | "lineOn">, f: FormField): Laid | undefined => lineOf(viewOf(doc).stories, f, lineOn);
function lineOf<L>(stories: readonly StoryView[], { sites: [site] }: FormField, lineOn: (story: number, block: number) => L | undefined): L | undefined {
  return site === undefined ? undefined : lineOn(stories.findIndex((s) => s.scope === site.scope), site.block);
}

const blockAt = (doc: OpenDocument, { sites: [site] }: FormField) =>
  viewOf(doc).stories.find((s) => s.scope === site?.scope)?.blocks[site?.block ?? -1];

export const SHUT: { readonly [K in Shut]: string } = {
  locked: "its maker locked what it holds",
  worked_out: "Word works out what it shows",
  holds_more: "it holds more than words, as a picture, a table or another field",
  picture: "it holds a picture",
  two_forms: "the file holds its text box in two forms that differ",
  formatted: "it is tied to text with its formats that the file keeps elsewhere, which Word puts in its place",
  cell: "it stands round several paragraphs of a table's cell, which the text of the row's line changes",
};

/** What Word keeps no tracked change of when a field takes a value, as a note says it; null for what it does. */
const untracked = (f: FormField): string | null =>
  f.kind === "tick" ? "a tick" : f.kind === "choice" && f.sites[0]?.is.k === "field" ? "the choice of an older list" : null;

/** What an edit gives a field; null for an edit that is none of a field. */
export function fieldAsked(e: Readonly<Record<string, unknown>>, before: Layout): Asks | Fault | null {
  if (typeof e["field"] !== "string" || !("value" in e) || Object.keys(e).length !== 2) return null;
  const [id, given] = [e["field"], e["value"]];
  const all = formFields(before.doc);
  const f = id.startsWith(FIELD) ? all.find((x) => x.key === id.slice(FIELD.length)) : undefined;
  if (f === undefined) return { code: "field_unknown", said: `The file has no field ${id}.` };
  const called = calledOf(f);
  if (f.shut !== null) return { code: "field_shut", said: `${called} takes no value here: ${SHUT[f.shut]}.` };
  const read = valueFor(f, given);
  if ("code" in read) return { ...read, said: `${called} ${read.said}` };
  const [value, kept] = [read.value, untracked(f)];
  const b = blockAt(before.doc, f);
  const line = b === undefined ? undefined : before.lineAt(b.scope, b.path);
  const anchor = b === undefined ? undefined : before.anchorAt(b.scope, b.path);
  if (line === undefined || anchor === undefined) return { code: "field_unknown", said: `The file has no field ${id}.` };
  return {
    line,
    of: { thing: id, within: id },
    does: "fills",
    ...(f.tie === null ? {} : { tied: { key: f.tie.key, held: heldFor(f, value, read.day) } }),
    ...tieNote(f, all, before),
    ...(f.unread === null ? {} : { unread: `${called} is tied to data in the file by a path that is not read here, ${f.unread}: its words are changed and the data is not, and Word puts the data's words back as it opens the file.` }),
    ...(kept === null ? {} : { untracked: `Word tracks no change of ${kept}, so \`reject\` leaves ${called.replace(/^T/u, "t")} as it is now: ${typeof value === "boolean" ? (value ? "ticked" : "not ticked") : `"${value}"`}.` }),
    ops: (now) => {
      if (now.blockOf(line.line) === undefined || now.takenOut(line)) return { code: "line_removed", said: `Another edit takes the field ${id} out with its line.` };
      const given = now.reworded(line, f.key)?.value;
      if (given !== undefined && given !== f.value) {
        if (given === value) return "done";
        return { code: "thing_named_twice", said: `Another edit gives the line ${line.line} words in which ${called.replace(/^T/u, "t")} holds "${given}": give it one value, here or there.` };
      }
      if (value === f.value && all.every((x) => x.stale === null || x.tie?.key !== f.tie?.key)) return [];
      return setField(before.doc, f, read, before.anchorAt);
    },
  };
}

/** The operation that gives a field of a draft a value; none where no line shows the field. */
export function setField(doc: OpenDocument, f: FormField, { value, day }: Read, anchorAt: Layout["anchorAt"]): SetField[] {
  const [b, nth] = [blockAt(doc, f), nthOf(formFields(doc), f)];
  const anchor = b === undefined ? undefined : anchorAt(b.scope, b.path);
  return anchor === undefined ? [] : [{ op: "set_field", anchor, field: f.raw, ...(nth === 1 ? {} : { nth }), value, ...(day === undefined ? {} : { day }) }];
}

/** A value as the field shows it, and the day a date is. */
export interface Read {
  readonly value: string | boolean;
  readonly day?: string;
}
const no = (code: string, said: string): Fault => ({ code, said });
const choicesOf = (f: FormField): string => f.choices.map((c) => `"${c}"`).join(", ");

/** What a sentence calls a field: its name, and the id that an edit takes. */
export const calledOf = (f: FormField): string => (f.title !== "" || f.tag !== "" ? `The field "${f.title === "" ? f.tag : f.title}" (${FIELD}${f.key})` : `The field ${FIELD}${f.key}`);

/** What a note says of a field tied to data that the text did not agree with before. */
function tieNote(f: FormField, all: readonly FormField[], before: Layout): Pick<Asks, "found"> {
  const apart = f.tie === null ? undefined : [f, ...all].find((x) => x.tie?.key === f.tie?.key && x.stale !== null && x.stale !== x.value);
  const line = apart === undefined ? undefined : lineOf(viewOf(before.doc).stories, apart, before.lineOn);
  if (f.tie === null || apart === undefined || line === undefined) return {};
  return { found: { line, said: `${calledOf(apart)} showed "${apart.stale}" where ${f.tie.name} held "${f.tie.held}": Word goes by what that holds as it opens the file.` } };
}

/** The value read for the field's kind, or why it takes none such. */
export function valueFor(f: FormField, given: unknown): Read | Fault {
  if (f.kind === "tick") return typeof given === "boolean" ? { value: given } : no("value_unread", "is a tick: its value is true or false.");
  if (typeof given !== "string" && !(typeof given === "number" && Number.isFinite(given)))
    return no("value_unread", `takes ${f.kind === "number" ? "a number" : f.kind === "date" ? 'a date, as "2027-03-02"' : "words"}.`);
  const words = String(given).replace(/\r\n?|[\u2028\u2029]/gu, "\n");
  const older = f.sites[0]?.is.k === "field";
  if (words === "") return f.kind === "choice" && older ? no("choice_unknown", `always holds one of its choices: ${choicesOf(f)}.`) : { value: "" };
  const read = f.kind === "choice" ? choiceFor(f, words) : f.kind === "date" ? dateFor(f, words) : f.kind === "number" ? numberFor(f, words, given) : { value: older ? cased(words, f.pattern) : words };
  if ("code" in read || typeof read.value !== "string") return read;
  const long = [...read.value].length;
  return f.max !== null && long > f.max ? no("too_long", `takes at most ${f.max} characters, and "${read.value.slice(0, 40)}${read.value.length > 40 ? "…" : ""}" has ${long}.`) : read;
}

const choiceFor = (f: FormField, words: string): Read | Fault =>
  f.free || f.choices.includes(words) ? { value: words } : no("choice_unknown", `has no choice "${words}": it takes ${choicesOf(f)}.`);

function numberFor({ pattern }: FormField, words: string, given: unknown): Read | Fault {
  const value = typeof given === "number" ? given : numberOf(words, pattern);
  if (value === null) return no("number_unread", `reads no number in "${words}": give it as 1234.5${pattern === null ? "" : `, or as the field writes one, ${pattern}`}.`);
  const shown = pattern === null ? words : numberShown(value, pattern);
  return shown === null ? no("number_unread", `writes no number as large as ${words}.`) : { value: shown };
}

const ISO = /^(\d{4}-\d\d-\d\d)(?:T.*)?$/u;
/** A date in the field's own pattern. */
function dateFor({ pattern, lid }: FormField, words: string): Read | Fault {
  const iso = ISO.exec(words.trim())?.[1];
  const read = dateOf(iso ?? words, { format: pattern ?? "yyyy-MM-dd", lid });
  if (read === null) return no("date_unread", `reads no date in "${words}": give it as "2027-03-02"${pattern === null ? "" : `, or as the field writes one, ${pattern}`}.`);
  return { value: pattern === null && iso === undefined ? words : read.shown, day: read.full.slice(0, 10) };
}

/** Words as an older field's format has them, which Word sets as a person leaves the field. */
function cased(words: string, format: string | null): string {
  const first = (w: string): string => w.replace(/^\P{L}*\p{L}/u, (x) => x.toUpperCase());
  switch (format?.toUpperCase()) {
    case "UPPERCASE":
      return words.toUpperCase();
    case "LOWERCASE":
      return words.toLowerCase();
    case "FIRST CAPITAL":
      return first(words);
    case "TITLE CASE":
      return words.replaceAll(/\S+/gu, first);
    default:
      return words;
  }
}
