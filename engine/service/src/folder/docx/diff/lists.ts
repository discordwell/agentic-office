// Lists written in body.md: "- " makes a bulleted item and "1. " a numbered one. A number or a bullet the agent typed
// at the start of a line that becomes a real list item is dropped, since the document numbers the item, and the save
// says so (label_dropped). A line whose base starts with the same typed number keeps it: the document numbers by hand
// there, and the agent did not change it.
import type { InlineToken } from "@agentic-office/contracts";
import type { BlockLine } from "./line.ts";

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
