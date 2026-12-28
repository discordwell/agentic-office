// What a validation other than a list lets its cells take, in words that a line holds and a save reads back: `takes a
// whole number between 1 and 9`, `takes a date at least 2027-01-01`, `takes a text whose length is at most 20`, `takes
// what =COUNTIF(B:B,B2)=1 allows`; and the words Excel shows beside the cell, of any validation: ` · hint "One of the
// berths"` as somebody picks it, ` · error "No such berth"` as it refuses an entry. A day and a time stand as people
// write them, 2027-01-01 and 08:30, and a bound that a formula gives with its =.
import { shownFormula } from "../../core/formula/index.ts";
import { dateSerial } from "../../core/sheet-ops/index.ts";
import { renderNumber, type Validation } from "../../core/sml/index.ts";
import type { CellsTake, TakesSaid } from "@agentic-office/types";

const OPERATORS = {
  between: "between",
  notBetween: "not between",
  equal: "equal to",
  notEqual: "not equal to",
  greaterThan: "greater than",
  lessThan: "less than",
  greaterThanOrEqual: "at least",
  lessThanOrEqual: "at most",
} as const;
type Operator = keyof typeof OPERATORS;
const TYPES = { whole: "a whole number", decimal: "a number", date: "a date", time: "a time", textLength: "a text whose length is" } as const;
type Limited = keyof typeof TYPES;

const DAY = 86_400;

/** A bound as its line has it: a day, a time, a number, or a formula with its =. */
function boundSaid(type: Limited, stored: string, date1904: boolean): string {
  const n = stored.trim() === "" ? Number.NaN : Number(stored);
  if (!Number.isFinite(n)) return `=${shownFormula(stored)}`;
  if (type !== "date" && type !== "time") return stored.trim();
  const isDay = type === "date" && Number.isInteger(n);
  const seconds = Math.round((n % 1) * DAY) % 60 !== 0 ? ":ss" : "";
  const shown = renderNumber({ kind: "number", n }, isDay ? "yyyy-mm-dd" : `${type === "date" ? "yyyy-mm-dd " : ""}hh:mm${seconds}`, date1904);
  return "shown" in shown ? shown.shown : stored;
}

const quoted = (text: string): string => `"${text.replaceAll("\\", "\\\\").replaceAll('"', '\\"').replaceAll("\n", "\\n")}"`;
const unquoted = (text: string): string => text.replace(/\\(.)/gu, (_, c: string) => (c === "n" ? "\n" : c));

/** The hint and the error of a validation as they stand at its line's end; "" for none. */
export const messagesSaid = ({ hint, error }: Pick<Validation, "hint" | "error">): string =>
  `${hint === null ? "" : ` · hint ${quoted(hint)}`}${error === null ? "" : ` · error ${quoted(error)}`}`;

/** A validation's words, but for a list's and for one that takes anything. */
export function takesSaid(v: Validation, date1904: boolean): string {
  if (v.type === "custom") return `takes what =${shownFormula(v.formula1)} allows`;
  const type = v.type as Limited;
  const op = v.operator ?? "between";
  const a = boundSaid(type, v.formula1, date1904);
  const both = op === "between" || op === "notBetween";
  return `takes ${TYPES[type]} ${OPERATORS[op as Operator] ?? op} ${a}${both ? ` and ${boundSaid(type, v.formula2 ?? "", date1904)}` : ""}`;
}

const MESSAGES = /^(.*?)(?: · hint "((?:[^"\\]|\\.)*)")?(?: · error "((?:[^"\\]|\\.)*)")?$/su;

export interface WordsApart {
  /** What it takes. */
  readonly takes: string;
  readonly hint: string | null;
  readonly error: string | null;
}

/** A line's words, with the hint and the error that stand after them apart. */
export function apart(words: string): WordsApart {
  const m = MESSAGES.exec(words.trim());
  return { takes: (m?.[1] ?? words).trim(), hint: m?.[2] === undefined ? null : unquoted(m[2]), error: m?.[3] === undefined ? null : unquoted(m[3]) };
}

/** What of its hint and its error a line gives other words than `was`; undefined for nothing. */
export function messagesAsked(was: Pick<WordsApart, "hint" | "error">, now: Pick<WordsApart, "hint" | "error">): TakesSaid | undefined {
  const out = { ...(was.hint === now.hint ? {} : { hint: now.hint }), ...(was.error === now.error ? {} : { error: now.error }) };
  return Object.keys(out).length === 0 ? undefined : out;
}

/** The most signs Excel holds of a hint or an error, and of a rule's formula. */
const MOST = 255;
/** Why Excel would not take the hint or the error; null where it does. */
export function messagesProblem(said: TakesSaid | undefined): string | null {
  const long = [said?.hint, said?.error].find((t) => t != null && t.length > MOST);
  return long == null ? null : `a hint and an error have at most ${MOST} characters each, and this one has ${long.length}: say it shorter`;
}

const WORDS: Readonly<Record<string, Limited>> = { "whole number": "whole", whole: "whole", integer: "whole", number: "decimal", decimal: "decimal", date: "date", day: "date", time: "time" };
const HOW: Readonly<Record<string, Operator>> = {
  ...Object.fromEntries(Object.entries(OPERATORS).map(([op, words]) => [words, op as Operator])),
  from: "between",
  equals: "equal",
  "more than": "greaterThan",
  after: "greaterThan",
  before: "lessThan",
  "no more than": "lessThanOrEqual",
  "no less than": "greaterThanOrEqual",
};
const LIMIT = new RegExp(
  `^takes (?:an? )?(?:(${Object.keys(WORDS).join("|")})s?|text(?: whose length is| of| length)?) (${Object.keys(HOW).toSorted((a, b) => b.length - a.length).join("|")}) (.+)$`,
  "iu",
);

/** A bound as the file holds it, a formula with its =; or why it is none of its kind. */
function boundOf(type: Limited, text: string, date1904: boolean): string | { readonly why: string } {
  const t = text.trim().replace(/ (?:characters?|signs?|letters?)$/iu, "");
  if (t.startsWith("=")) return t.length > MOST ? { why: `a rule's formula has at most ${MOST} characters` } : t;
  if (type === "date") {
    const n = dateSerial(t.replace(" ", "T"), date1904);
    return n === null ? { why: `"${t}" is no day: write it 2027-01-31, or a formula with its =` } : String(n);
  }
  if (type === "time") {
    const m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/u.exec(t);
    const s = m === null ? Number.NaN : Number(m[1]) * 3600 + Number(m[2]) * 60 + Number(m[3] ?? 0);
    return m === null || Number(m[2]) > 59 || Number(m[3] ?? 0) > 59 || s > DAY ? { why: `"${t}" is no time of a day: write it 08:30, or a formula with its =` } : String(s / DAY);
  }
  const n = /^[-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?$/iu.test(t) ? Number(t) : Number.NaN;
  if (!Number.isFinite(n)) return { why: `"${t}" is no number: write it 12.5, or a formula with its =` };
  if (type !== "decimal" && !Number.isInteger(n)) return { why: `${t} is no whole number` };
  return type === "textLength" && n < 0 ? { why: "a text has no fewer than 0 characters" } : String(n);
}

/** The two bounds of "1 and 9", also where a formula of theirs holds an " and "; null where there are not two. */
function twoOf(text: string): readonly [string, string] | null {
  const parts = text.split(/ and /iu);
  for (let k = 1; k < parts.length; k++) {
    const [a, b] = [parts.slice(0, k).join(" and "), parts.slice(k).join(" and ")];
    const isOpen = (s: string): boolean => (s.match(/\(/gu) ?? []).length !== (s.match(/\)/gu) ?? []).length || (s.match(/"/gu) ?? []).length % 2 === 1;
    if (!isOpen(a) && !isOpen(b)) return [a, b];
  }
  return null;
}

/** What a line's words ask cells to take, no list; null where they are the words of none, and why where they do not read. */
export function takesOf(words: string, date1904: boolean): CellsTake | { readonly why: string } | null {
  const own = /^takes what (=.+?)(?: allows)?$/su.exec(words)?.[1];
  if (own !== undefined) return own.length > MOST ? { why: `a rule's formula has at most ${MOST} characters` } : { type: "custom", operator: null, formula1: own, formula2: null };
  const m = LIMIT.exec(words);
  if (m === null) return null;
  const type = m[1] === undefined ? "textLength" : (WORDS[m[1].toLowerCase()] ?? "decimal");
  const operator = HOW[(m[2] ?? "").toLowerCase()] ?? "between";
  const isTwo = operator === "between" || operator === "notBetween";
  const bounds = isTwo ? twoOf(m[3] ?? "") : [m[3] ?? ""];
  if (bounds === null) return { why: `"${m[2]}" has two bounds, as \`between 1 and 9\`` };
  const [a, b] = bounds.map((x) => boundOf(type, x, date1904));
  if (typeof a === "object") return a;
  if (typeof b === "object") return b;
  if (a === undefined) return null;
  if (b !== undefined && !a.startsWith("=") && !b.startsWith("=") && Number(a) > Number(b)) return { why: `the first of two bounds is the lower one, and ${bounds[0]?.trim()} is over ${bounds[1]?.trim()}` };
  return { type, operator, formula1: a, formula2: b ?? null };
}
