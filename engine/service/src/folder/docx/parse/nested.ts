// A row or a table's line indented under a row line: a table in a cell of that row, its lines after the row's
// (render/body.ts). Read without its indent, the line is what it would be at the left margin.
import type { Content, Slip } from "./line.ts";
import { isTableLook } from "./table-words.ts";

type Read = { readonly content: Content | null; readonly slip: Slip | null };

/** The indent before a row's "| ", a table's ⟦table · ⟧ or a new one's ⟦table⟧, or the [ ] of its look. */
export const NESTED: RegExp = /^ +(?=\| |\[|⟦ *table\b)/iu;

/**
 * An indented line read without its indent: a row or a table's line in a cell of the row above it; a row line that
 * did not parse, with its slip; null where it is neither, so the indent is the words' own.
 */
export function nestedRead(rest: string, read: Read): Read | null {
  const c = read.content;
  if (c?.k === "row" || (c?.k === "fixed" && c.raw.startsWith("⟦table")))
    return { content: { ...c, nested: true }, slip: read.slip };
  // [ ] words alone, a table's look among them, are a new table's line there, as at the left margin (file.ts).
  const empty = c?.k === "block" && c.marker === null && c.text.length === 0;
  if (empty && c.meta.some(isTableLook))
    return { content: { k: "fixed", raw: "⟦table⟧", meta: c.meta, nested: true }, slip: read.slip };
  return c === null && rest.startsWith("| ") ? read : null;
}
