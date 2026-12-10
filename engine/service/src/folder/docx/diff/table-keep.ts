// A table a save writes keeps whole on a page, as Word's keep with next on its rows holds it, and stays with the line
// after it where that line is a short paragraph before the next heading or the end: a note that reads with the table,
// which a page break between them strands. The core keeps them only where the table fits on a page
// (core/ops/table-keep.ts).
import type { NewBlock } from "@agentic-office/types";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { tagOf } from "./block.ts";
import { isSectionLine } from "./section-lines.ts";
import type { Entry } from "./seq.ts";

/** A note of a few lines, as a table's note runs: more words read as text of its own. */
export const NOTE_WORDS = 50;

/** A style name of a heading level or the Title. */
export const HEADING_TAG: RegExp = /^(?:heading [1-9]|title)$/iu;

/** A heading's line: a # marker, or a tag naming a heading style or the Title. */
const isHeading = (e: Entry): boolean =>
  e.line.kind === "block" &&
  (e.line.marker?.m === "heading" || HEADING_TAG.test(tagOf(e.line.meta) ?? ""));

/** A short paragraph's line: no heading, no list item, a few words. */
function isNote(e: Entry | undefined): boolean {
  if (e === undefined || e.refused || e.line.kind !== "block" || e.line.marker !== null)
    return false;
  if (isHeading(e)) return false;
  const words = tokensMatchText(e.line.text)
    .split(/\s+/u)
    .filter((w) => w !== "").length;
  return words > 0 && words <= NOTE_WORDS;
}

/** The keep of a new table whose lines end before entry `end`: whole, and with the note after it where one follows. */
export function keepOf(
  entries: readonly Entry[],
  end: number,
): Pick<NewBlock, "kept" | "withNext"> {
  const after = entries[end + 1];
  const closes = after === undefined || isHeading(after) || isSectionLine(after.line);
  return { kept: true, ...(isNote(entries[end]) && closes ? { withNext: true as const } : {}) };
}
