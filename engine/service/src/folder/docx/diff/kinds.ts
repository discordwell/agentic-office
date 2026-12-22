// A line whose kind is not its block's: a fixed line changed, or a row written as text.
import { altAsked } from "@agentic-office/contracts/marks";
import type { Anchored, BaseEntry } from "./base.ts";
import { boxRead } from "./box-lines.ts";
import { lineText } from "./line.ts";
import { readOnly, rowLineSaid, tableShape } from "./problems.ts";
import { isSectionLine, startOf } from "./sections.ts";
import { tableInstead, tableTag, takesTag, type Given } from "./table-tag.ts";

const fixedKinds = new Set(["table", "opaque", "section_mark"]);

/** A body paragraph, heading or list item whose line the agent wrote as a row line. */
export const rowFromLine = (b: BaseEntry, line: Anchored): boolean =>
  line.kind === "row" && "text" in b.block && b.block.inCell === null;

/** An object's line less the words of its own it shows (render/lines.ts): the line's older form, which asks nothing. */
export const withoutWords = (raw: string): string =>
  raw.replace(/: ".*"(?: · kept as is)?⟧$/su, " · kept as is⟧");

/** Whether a fixed line reads as its block's own, a table's tag with the words a save takes there. */
function sameFixed(was: string, now: string, given: Given | null): boolean {
  const [a, b] = [tableTag(was), tableTag(now)];
  return was === now || withoutWords(was) === now || (a !== null && b !== null && takesTag(a, b, given));
}

/** Why a line's kind is not its block's, or null. `given`: what a table's row lines give (table-tag.ts). */
export function kindProblem(
  b: BaseEntry,
  line: Anchored,
  given: Given | null,
): ReturnType<typeof readOnly> | null {
  if (fixedKinds.has(b.block.kind)) {
    const was = b.line.kind === "fixed" ? b.line : null;
    if (line.kind === "fixed" && sameFixed(was?.raw ?? "", line.raw, given)) return null;
    const box = line.kind === "fixed" ? boxRead(b.block, was?.raw ?? "", line.raw) : null;
    if (box !== null) return "refused" in box ? box.refused : null;
    if (line.kind === "fixed" && altAsked(was?.raw ?? "", line.raw) !== undefined) return null;
    const held = b.block.kind === "opaque" && b.block.words !== undefined;
    // Where the line shows its section's page setup in [ ], the setup changes there, and its words say how the next starts.
    const shown = was?.meta !== undefined;
    if (shown && b.block.kind === "section_mark" && isSectionLine(line)) {
      const typed = startOf(line.raw);
      return "refused" in typed ? typed.refused : null;
    }
    return readOnly(
      b.block.kind === "table"
        ? `{${b.anchor}} is a table: its ⟦table · …⟧ stays as it was, and its look, a table style's name too, goes in the [ ] before ⟦table⟧.`
        : b.block.kind !== "section_mark"
          ? `{${b.anchor}} describes an object of the document; the line stays as it was.${held ? " The words in its quotes are the object's own, which a save keeps: say in your reply that they are changed in Word." : ""}`
          : shown
          ? `{${b.anchor}} is a section break: its ⟦section break · next page⟧ says how the next section starts (or continuous, even page, odd page), and its section's page setup changes in the [ ] before it.`
            : `{${b.anchor}} is a section break: a save cannot change a section's page setup (orientation, size, margins, columns) yet. Keep the line as it was, and say in your reply that the page setup is not changed.`,
    );
  }
  if ((b.block.kind === "row") !== (line.kind === "row"))
    return tableShape(
      b.block.kind === "row"
        ? rowLineSaid(b.anchor, line.kind === "block" ? line.meta : [])
        : `{${b.anchor}} is not a table row.`,
    );
  return null;
}

/** The line to write in place of a refused one: its block's own line, but for a table's (table-tag.ts). */
export const insteadOf = (b: BaseEntry, line: Anchored, given: Given | null): string =>
  b.block.kind === "table" ? tableInstead(b, line, given) : lineText(b.line);
