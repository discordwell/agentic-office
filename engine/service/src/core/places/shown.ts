// What a place shows for a value: a number and a day in the place's own pattern, a choice by its words, a tick for true;
// or why the value is none that the place takes.
import { shownDate } from "../constructs/date.ts";
import type { DateUse } from "../constructs/usual-date.ts";
import { inFigures } from "./figures.ts";
import { pictured, plainNumber } from "./pictures.ts";
import type { Place } from "./places.ts";

/** What goes into a place. */
export type PlaceValue = string | number | boolean | null | { readonly date: string };

export interface Shown {
  readonly text: string;
  /** The day as a date control stores it. */
  readonly full: string | null;
  /** A form that its field asks for and ao does not know, as words for a number in a language: "CardText". */
  readonly unmet?: string;
}

export type ValueRead = { readonly ok: true; readonly shown: Shown } | { readonly ok: false; readonly code: string; readonly said: string };

/** The document's language, and the pattern of a day in it. */
export type Usage = DateUse;

const no = (code: string, said: string): ValueRead => ({ ok: false, code, said });
const as = (text: string, full: string | null = null): ValueRead => ({ ok: true, shown: { text, full } });
const quoted = (xs: readonly string[]): string => xs.map((x) => `"${x}"`).join(", ");
/** A program may be in no typed language. */
const isValue = (v: unknown): v is PlaceValue =>
  v === null || typeof v === "string" || typeof v === "boolean" || (typeof v === "number" && Number.isFinite(v)) || (typeof v === "object" && "date" in v && typeof v.date === "string");
const isDate = (v: PlaceValue): v is { readonly date: string } => typeof v === "object" && v !== null;

/** The argument of a field's switch, `\@ "d MMMM yyyy"`, in straight quotes or in those a program curled; null for none. */
export function switchOf(code: string, letter: string): string | null {
  const m = new RegExp(String.raw`\\${letter}\s*(?:"([^"]*)"|[“„]([^”“]*)[”“]|([^\s"“„\\]\S*))`, "iu").exec(code);
  return m === null ? null : (m[1] ?? m[2] ?? m[3] ?? "");
}

interface Patterns {
  readonly date: string | null;
  readonly lid: string | null;
  readonly number: string | null;
}

function patternsOf(p: Place): Patterns {
  if (p.k === "merge") return { date: switchOf(p.code, "@"), lid: null, number: switchOf(p.code, "#") };
  if (p.k === "control") return { date: p.props.date?.format ?? null, lid: p.props.date?.lid ?? null, number: null };
  const form = p.k === "older" && p.form?.k === "text" ? p.form : null;
  return { date: form?.type === "date" ? form.format : null, lid: null, number: form?.type === "number" ? form.format : null };
}

function plain(p: Place, v: string | number | { readonly date: string }, use: Usage): Shown | string {
  const { date, lid, number } = patternsOf(p);
  if (typeof v === "string") return { text: v, full: null };
  // Nothing less nothing is -0 to a program, and 0 to a reader.
  if (typeof v === "number") return { text: number === null || number === "" ? plainNumber(v + 0, use.lid) : pictured(v + 0, number), full: null };
  // A day with its time shows it where the place's pattern leaves it to the language.
  const usual = v.date.includes("T") ? `${use.format} HH:mm` : use.format;
  const day = shownDate(v.date, date === null || date === "" ? usual : date, lid ?? use.lid);
  return day === null ? v.date : { text: day.shown, full: day.full };
}

/** The entry of a list that a value names, by the words it shows or the value behind them. */
function chosen(p: Place, text: string): string | null | undefined {
  if (p.k === "older") return p.form?.k === "list" ? p.form.entries.find((e) => e === text) ?? null : undefined;
  if (p.k !== "control" || (p.props.kind !== "drop_down" && p.props.kind !== "combo_box")) return undefined;
  const { items, kind } = p.props;
  const item = items.find((i) => i.display === text) ?? items.find((i) => i.value === text);
  return item?.display ?? (kind === "combo_box" ? text : null);
}
const entriesOf = (p: Place): string[] =>
  (p.k === "older" && p.form?.k === "list" ? [...p.form.entries] : p.k === "control" ? p.props.items.map((i) => i.display) : []).filter((x) => x !== "" && x !== p.mark);

export const isTick = (p: Place): boolean => (p.k === "control" && p.props.kind === "checkbox") || (p.k === "older" && p.box >= 0);

export function shownIn(p: Place, v: PlaceValue, use: Usage): ValueRead {
  const name = p.names[0] ?? p.mark;
  if (!isValue(v)) return no("value_unread", `"${name}" was given something that is no value: words, a number, true or false, null, or a day as { date: "2027-04-03" }.`);
  if (isTick(p)) return typeof v === "boolean" ? as(v ? "1" : "0") : no("value_unread", `"${name}" is a box to tick: give true or false.`);
  if (typeof v === "boolean") return no("value_unread", `"${name}" takes words, and true or false is for a box to tick: give the words it is to show.`);
  if (p.k === "control" && p.section) return no("value_unread", `"${name}" is a section that repeats: give a list, an object for each of its items.`);
  if (v === null || v === "") return as("");
  const shown = plain(p, v, use);
  if (typeof shown === "string") return no("date_unread", `"${isDate(v) ? v.date : ""}" for "${name}" is no day: write it as { date: "2027-04-03" }.`);
  const choice = chosen(p, shown.text);
  if (choice === null) return no("choice_unknown", `"${shown.text}" is no choice of "${name}". It has: ${quoted(entriesOf(p))}.`);
  if (p.k === "older" && p.form?.k === "text" && p.form.max !== null && [...shown.text].length > p.form.max)
    return no("too_long", `"${name}" takes at most ${p.form.max} characters, and "${shown.text}" has ${[...shown.text].length}.`);
  if (p.k === "merge") return { ok: true, shown: merged(p.code, shown.text, typeof v === "number" ? v : null, use) };
  return as(choice ?? shown.text, shown.full);
}

const CASES: Readonly<Record<string, (t: string) => string>> = {
  upper: (t) => t.toUpperCase(),
  lower: (t) => t.toLowerCase(),
  firstcap: (t) => t.charAt(0).toUpperCase() + t.slice(1),
  caps: (t) => t.replace(/(?<![\p{L}\p{N}'’])\p{L}/gu, (c) => c.toUpperCase()),
};

/** A merge field's words as its switches have them: in capitals, a number in words, and with the words that stand by it only where it has some. */
function merged(code: string, text: string, number: number | null, { lid }: Usage): Shown {
  let [shown, unmet]: [string, string | undefined] = [text, undefined];
  for (const [, name = ""] of code.matchAll(/\\\*\s*(\w+)/gu)) {
    const said = number === null ? null : inFigures(number, name, lid);
    if (said === "unknown") unmet = name;
    else shown = said ?? CASES[name.toLowerCase()]?.(shown) ?? shown;
  }
  return { text: `${switchOf(code, "b") ?? ""}${shown}${switchOf(code, "f") ?? ""}`, full: null, ...(unmet === undefined ? {} : { unmet }) };
}
