// What a person types into a cell as the Excel of their country takes it, "03.04.2027" and "1.234,50" in Germany, in
// the words that ao's folder writes everywhere: "2027-04-03" and "1,234.50".
import type { Region } from "../../core/calc/index.ts";
import { inUnitedStates, textForm } from "../../core/calc/index.ts";
import { escaped, isoOf, typed, typedPlain } from "./text.ts";

/** words: as a line of the folder has it. text: no number, day or truth value there. */
export type AsTyped = { readonly words: string } | { readonly text: string } | { readonly not: "formula" | "unsettled" };

const thousands = (digits: string): string => digits.replace(/^([-+$€£(\s]*)(\d+)/u, (_, sign: string, whole: string) => `${sign}${whole.replace(/\B(?=(?:\d{3})+$)/gu, ",")}`);

const grouped = (t: string, { group }: Region): boolean => new RegExp(`\\d[${group === " " ? " \\u00a0\\u202f" : `${group}’`}]\\d{3}`, "u").test(t);

export function asTyped(given: string, region: Region | null, year: number): AsTyped {
  const t = given.trim();
  if (t === "") return { words: "" };
  if (t.startsWith("'")) return { text: t.slice(1) };
  if (/^[=+-]/u.test(t) && !/^[-+][\d.,\s$€£]/u.test(t) && t.length > 1) return { not: "formula" };
  const [yes, no] = region?.habits.truths ?? ["TRUE", "FALSE"];
  const upper = t.toUpperCase();
  if (upper === yes.toUpperCase() || upper === "TRUE") return { words: "TRUE" };
  if (upper === no.toUpperCase() || upper === "FALSE") return { words: "FALSE" };
  const cx = { year, date1904: false, region };
  const form = textForm(t, cx);
  if (form === "error") return { text: given };
  if (form === "unknown") return { not: "unsettled" };
  const us = region === null ? t : (inUnitedStates(t, region, year) ?? t);
  // A number keeps the form it was typed in, for the number format that Excel gives a cell with none.
  if (form.form === "number") {
    // Zeros before it and a point after it say nothing, which ao's own words take for a text's.
    const plain = us.replace(/^([-+$€£(\s]*)0+(?=\d)/u, "$1").replace(/\.(?=\D*$)/u, "");
    return { words: region !== null && grouped(t, region) ? thousands(plain) : plain };
  }
  if (form.day === null) return { words: typedPlain(us).kind === "value" ? us : isoOf(form.time ?? 0, false, true) };
  const at = isoOf(form.day + (form.time ?? 0), false, false);
  return { words: at };
}

/**
 * The words of a cell in a line, as somebody in that country typed them among those a program was given. Where ao's own
 * reading of them and the country's are two different values, null.
 */
export function lineWords(words: string, region: Region | null, year: number): string | null {
  if (words.trim() === "" || /^\s*(?:=|'|→)/u.test(words)) return words;
  const own = typedPlain(words.trim());
  const there = asTyped(words, region, year);
  if (!("words" in there)) return words;
  if (own.kind !== "value") return there.words;
  const value = (v: unknown): string => JSON.stringify(typeof v === "object" && v !== null && "number" in v ? v.number : v);
  const read = typed(escaped(there.words));
  return read.kind === "value" && value(read.value) === value(own.value) ? words : null;
}
