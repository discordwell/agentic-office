// What a list item or a numbered heading prints before its words, in a receipt's words: a new item said by its style and
// look alone, (Normal · 6 pt after), reads as a line that is no item.
import type { ProjectedBlock } from "@agentic-office/contracts";
import { kindOfLabel } from "../docx/diff/lists.ts";

/** "item 3." for a numbered item, "bullet" for a bulleted one, "numbered 2.1" for a heading; null for any other line. */
export function numberSaid(b: ProjectedBlock | undefined): string | null {
  if (b === undefined || !("text" in b) || b.list === null) return null;
  const label = b.list.label ?? "";
  const kind = kindOfLabel(label);
  if (b.kind !== "list_item") return kind === "number" ? `numbered ${label}` : null;
  return kind === "number" ? `item ${label}` : kind === "bullet" ? "bullet" : "list item";
}

/** ", as item 4." after what made a line an item, or moved it; "" for a line no number is printed before. */
export function asItem(said: string | null | undefined): string {
  return said?.startsWith("item ") === true ? `, as ${said}` : "";
}
