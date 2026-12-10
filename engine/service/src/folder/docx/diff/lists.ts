// Lists written in body.md: "- " makes a bulleted item and "1. " a numbered one. A number or a bullet the agent typed
// at the start of a line that becomes a real list item is dropped, since the document numbers the item, and the save
// says so (label_dropped); a number typed in a form of its own, a) or (i), numbers its list in that form. A line whose
// base starts with the same typed number keeps it: the document numbers by hand there, and the agent did not change it.
import type { InlineToken } from "@agentic-office/contracts";
import { typedNumbers } from "../../../core/styles/typed-numbers.ts";
import type { BlockLine } from "./line.ts";
import type { Seq, Sink } from "./seq.ts";

export type ListKind = "bullet" | "number";

/** A typed number or bullet at a text's start, before a space: "1.", "(c)", "iv)", "B.", "•", "–", "-". */
const LABEL = /^(?:\(?([0-9]{1,3}|[A-Za-z]|[ivxIVX]{2,4})[.)]|([•·◦▪–-]))(?= |$)/u;
/** "1. " written as a line's marker: a numbered item. */
const NUMBERED = /^[0-9]{1,3}[.)] /u;

/** A list's kind as its computed label shows it; null for no label. */
export function kindOfLabel(label: string | null): ListKind | null {
  if (label === null || label.trim() === "") return null;
  return /[0-9A-Za-z]/u.test(label) ? "number" : "bullet";
}

/**
 * A typed label taken off the start of a line's text: the label's kind, and the text after it, with the space or the
 * one tab that followed it. null when the text starts with none.
 */
export function withoutTypedLabel(
  text: readonly InlineToken[],
): { readonly kind: ListKind; readonly text: InlineToken[]; readonly label: string } | null {
  const [first, ...rest] = text;
  if (first?.t !== "text") return null;
  const m = LABEL.exec(first.text);
  if (m === null) return null;
  const after = first.text.slice(m[0].length);
  const [kind, label]: [ListKind, string] = [m[2] === undefined ? "number" : "bullet", m[0]];
  if (after === "" && rest[0]?.t === "tab") return { kind, label, text: rest.slice(1) };
  if (!after.startsWith(" ")) return after === "" ? { kind, label, text: rest } : null;
  const left = after.replace(/^ +/u, "");
  return { kind, label, text: left === "" ? rest : [{ ...first, text: left }, ...rest] };
}

/**
 * The form a new numbered list takes from the number typed on its first item, "a)", "(i)" or "3.", for set_list's
 * `numbers`, which also sets its first number; undefined for "1.", the folder's own way to write a numbered item, which
 * keeps the document's numbers.
 */
export const typedForm = (label: string): string | undefined =>
  label === "1." ? undefined : label;

/**
 * The forms a number shows, as its format and the signs around it: "a)" is a letter in "%)". A lone letter that is
 * also a roman numeral ("i)", "v.") reads both ways, so the ninth item of a list lettered a) still matches it.
 */
function formsOf(label: string | null): string[] {
  const t = label === null ? null : typedNumbers(label);
  if (t === null) return [];
  const roman = /^\(?[ivxlcdm][.)]$/iu.test(label ?? "") && t.fmt.endsWith("Roman");
  const letter = t.fmt === "lowerRoman" ? "lowerLetter" : "upperLetter";
  return [`${t.fmt} ${t.text}`, ...(roman ? [`${letter} ${t.text}`] : [])];
}

/** Whether a typed number is in the form a list's own number shows: a) after a), not a) after 1. */
export const sameForm = (typed: string, label: string | null): boolean =>
  formsOf(typed).some((f) => formsOf(label).includes(f));

/** The text a line's base starts with, as typed: what a line that keeps its typed number still starts with. */
const startOf = (text: readonly InlineToken[]): string =>
  text[0]?.t === "text" ? text[0].text : "";

/**
 * A plain line written with "1. " before its text, as a numbered item at the first level with the number taken off, or
 * null. `base`: the line's base, whose own typed number the line keeps unless the agent changed it.
 */
export function numberedLine(line: BlockLine, base: BlockLine | null): BlockLine | null {
  if (line.marker !== null || line.label !== null) return null;
  const start = startOf(line.text);
  const m = NUMBERED.exec(start);
  if (m === null) return null;
  if (base !== null && base.marker === null && startOf(base.text).startsWith(m[0])) return null;
  const typed = withoutTypedLabel(line.text);
  if (typed === null) return null;
  return { ...line, marker: { m: "item", level: 1 }, text: typed.text };
}

/**
 * A number or bullet typed at the start of a numbered or bulleted item's words, in place of its number ⟨1.⟩ or after
 * it, which the base's words do not start with: the agent numbered the item, so it is no part of the words.
 */
function retyped(line: BlockLine, base: BlockLine): ReturnType<typeof withoutTypedLabel> {
  if (base.label === null || (line.label !== null && line.label !== base.label)) return null;
  const typed = withoutTypedLabel(line.text);
  return typed === null || startOf(base.text).startsWith(typed.label) ? null : typed;
}

/**
 * Each line that becomes a list item, read as one: "1. " before a plain line's text makes it a numbered item, and a
 * typed number or bullet after "- " goes, since the document numbers the item. A number typed in place of an item's
 * own goes too; typed in another form (a) for 1.), the item and those typed after it start a list in that form
 * (`reform`), as a new line typed so does. Each is noted.
 */
export function readLists(seq: Seq, out: Sink): void {
  for (const e of seq.entries) {
    if (e.line.kind !== "block" || e.refused) continue;
    const base = e.base?.line.kind === "block" ? e.base.line : null;
    const numbered = numberedLine(e.line, base);
    if (numbered !== null) {
      const typed = withoutTypedLabel(e.line.text);
      e.line = numbered;
      e.kind = "number";
      e.numbers = typed === null ? undefined : typedForm(typed.label);
      out.notes.push({ note: "label_dropped", at: e.line.at });
      continue;
    }
    if (e.line.marker?.m !== "item") continue;
    // An item keeps its list's kind wherever its line goes; any other "- " line is bulleted.
    const b = e.base?.block;
    const own = b !== undefined && "list" in b ? (b.list?.label ?? null) : null;
    e.kind = kindOfLabel(own) ?? "bullet";
    const becomes = base === null || base.marker?.m !== "item";
    const typed = becomes ? withoutTypedLabel(e.line.text) : retyped(e.line, base);
    if (typed === null) continue;
    e.line = { ...e.line, text: typed.text };
    out.notes.push({ note: "label_dropped", at: e.line.at });
    const form = typed.kind === "number" ? typedForm(typed.label) : undefined;
    if (!becomes && (form === undefined || sameForm(form, own))) continue;
    e.kind = typed.kind;
    if (form !== undefined) e.numbers = form;
    if (!becomes) e.reform = true;
  }
}
