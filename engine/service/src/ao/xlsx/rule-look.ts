// The look of a new colour rule as its line in format.md says it: `red`, `light red fill, dark red font, bold`,
// `fill FCE4D6 · color C65911`. Red, yellow and green are Excel's three ready pairs of a pale fill with dark text, and
// words the workbook's own rules show take that rule's look as it is.
import type { RuleLook } from "@agentic-office/types";
import { NAMED } from "../../core/sml/colors.ts";

/** Excel's ready looks for a rule: "Light Red Fill with Dark Red Text" and its yellow and green. */
const READY: Readonly<Record<string, { readonly fill: string; readonly color: string }>> = {
  red: { fill: "FFC7CE", color: "9C0006" },
  yellow: { fill: "FFEB9C", color: "9C5700" },
  green: { fill: "C6EFCE", color: "006100" },
};
/** Names whose fill is the pale one a table's text reads on, as the ready pairs are. */
const PALE: Readonly<Record<string, string>> = { blue: "light blue", grey: "light grey" };

const plain = (name: string): string =>
  name.toLowerCase().replace(/\bgray\b/gu, "grey").replace(/\bamber\b/gu, "yellow").trim();

const named = (name: string): string | null => NAMED.find(([n]) => n === name)?.[1] ?? null;

/** A colour as a rule's line names it, for a fill or for the text; null for none this knows. */
export function ruleColour(text: string, part: "fill" | "color"): string | null {
  const hex = /^#?([0-9a-f]{6})$/iu.exec(text.trim())?.[1];
  if (hex !== undefined) return hex.toUpperCase();
  const name = plain(text);
  const ready = READY[name.replace(part === "fill" ? /^light /u : /^dark /u, "")];
  if (ready !== undefined) return ready[part];
  return named(part === "fill" ? (PALE[name] ?? name) : name);
}

const WORD = {
  fill: /^(?:(?:fill|background) (.+)|(.+?) (?:fill|background))$/iu,
  color: /^(?:(?:colou?r|font|text) (.+)|(.+?) (?:colou?r|font|text))$/iu,
};

/** What one part of a look's words sets; null for one that is none. */
function partOf(typed: string): Partial<RuleLook> | null {
  const part = typed.replace(/^highlight(?:ed)?(?: in)? /iu, "");
  const word = part.toLowerCase();
  if (word === "bold" || word === "italic") return { [word]: true };
  const ready = READY[plain(part)];
  if (ready !== undefined) return ready;
  for (const key of ["fill", "color"] as const) {
    const m = WORD[key].exec(part);
    const colour = m === null ? null : ruleColour(m[1] ?? m[2] ?? "", key);
    if (colour !== null) return { [key]: colour };
  }
  return null;
}

/** The look its words name, its parts between commas, ` · ` or `and`; or the part that names none. */
export function ruleLook(words: string): RuleLook | { readonly unknown: string } {
  let look: RuleLook = { fill: null, color: null, bold: false, italic: false };
  const parts = words.split(/\s*[,·]\s*|\s+(?:and|with)\s+/iu).filter((p) => p.trim() !== "");
  if (parts.length === 0) return { unknown: "" };
  for (const p of parts) {
    const set = partOf(p.trim());
    if (set === null) return { unknown: p.trim() };
    look = { ...look, ...set };
  }
  return look;
}
