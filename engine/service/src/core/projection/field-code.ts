// What a field's token names it by: its name, or its whole code where the code decides the words it shows, as Word
// shows field codes (Alt+F9). Words written in a field's place follow a picture, a format or an IF's branches only
// where the agent can read them; a code that decides nothing stays out of the token.
import { shownForm } from "@agentic-office/contracts/marks";
import { fieldName } from "../wml/index.ts";
import { atomToken, quote } from "./coverage.ts";

/** \* formats that set no words: they keep the result's look, or name the default numbers. */
const LOOK_ONLY: ReadonlySet<string> = new Set(["MERGEFORMAT", "CHARFORMAT", "ARABIC"]);
/** A code's words: quoted words, or a run of other characters outside quotes. */
const WORDS = /"[^"]*"|[^\s"]+/gu;

/** The \* format a word starts, glued to it or the next word; null for a word that is no \* switch. */
const formatOf = (words: readonly string[], i: number): string | null => {
  const w = words[i] ?? "";
  if (!w.startsWith("\\*")) return null;
  return (w.length > 2 ? w.slice(2) : (words[i + 1] ?? "")).toUpperCase();
};

/**
 * True when the code decides the result's words: an IF; a date or number picture; a \* format that sets words; a
 * merge field with a switch, or whose result does not show «its name».
 */
function decides(code: string, result: string): boolean {
  const words = code.match(WORDS) ?? [];
  const name = fieldName(code);
  if (name === "IF") return true;
  const lookOnly = (i: number): boolean => LOOK_ONLY.has(formatOf(words, i) ?? "");
  if (name === "MERGEFIELD") {
    const own = (words[1] ?? "").replace(/^"(.*)"$/su, "$1");
    return result !== `«${own}»` || words.some((w, i) => w.startsWith("\\") && !lookOnly(i));
  }
  return words.some((w, i) => /^\\[@#]/u.test(w) || (formatOf(words, i) !== null && !lookOnly(i)));
}

const spaced = (m: string): string => (m.startsWith('"') ? m.replace(/[\t\r\n]/gu, " ") : " ");
/** The code on one line: each run of spaces outside quotes one space; a tab or line break in quotes a space. */
const oneLine = (code: string): string => code.replace(/"[^"]*"|[ \t\r\n]+/gu, spaced).trim();

/** The words a field's token names it by before its result: its name, then its code where the code decides. */
export function fieldLabel(code: string, result: string): string {
  const name = fieldName(code);
  if (!decides(code, result)) return name;
  const rest = oneLine(code.replace(/^\s*[^\s\\]+/u, ""));
  return rest === "" ? name : `${name} ${rest}`;
}

/**
 * The whole token of a field that shows these words: '⟦field PAGE: "4"⟧', or its name alone where it shows none; an
 * older text form field that holds nothing has empty quotes.
 */
export const fieldToken = (code: string, result: string): string =>
  shownForm(atomToken(`field ${fieldLabel(code, result)}${result === "" ? "" : `: ${quote(result)}`}`));
