// A table whose first row ends a drawn page alone, its other rows on the next: what ao look says of it, with the word
// that takes the row there with them, and the one that takes the line that leads into the table along with it.
import { keptWhole } from "@agentic-office/service/core";
import { NOTE_WORDS } from "@agentic-office/service/folder";
import { rowsIn, type BodyLine, type PageSpan } from "./page-lines.ts";

/** What is said of a break between two pages that cuts a table. */
export interface BreakNote {
  /** The span the break is before. */
  readonly next: number;
  readonly said: string;
}

/** The line over the table at `at` that a page break would now part from it: a short one, not kept with the next. */
function leadOf(lines: readonly BodyLine[], at: number, from: number): BodyLine | null {
  const lead = at - 1 < from ? undefined : lines[at - 1];
  if (lead === undefined || lead.row !== undefined || lead.breaks === true) return null;
  const words = lead.words.split(" ").filter((w) => w !== "").length;
  return lead.keeps === true || words === 0 || words > NOTE_WORDS ? null : lead;
}

/** The word that takes the line over the table at `at` along with it, as a clause; "" where none would stay behind. */
export function alongWith(lines: readonly BodyLine[], at: number, from: number): string {
  const lead = leadOf(lines, at, from);
  return lead === null
    ? ""
    : `; [keep with next] on {${lead.anchor}}, the line over the table, takes that line along`;
}

/**
 * Each table whose first row ends a page alone. A table with no style of its own lays out lines, unless its first row
 * looks a header's, and a sheet of labels has none; a repeating first row is not looked at, for LibreOffice draws none
 * alone. `pages`: each span's page number.
 */
export function loneHeads(
  pages: readonly number[],
  spans: readonly (PageSpan | null)[],
  lines: readonly BodyLine[],
): BreakNote[] {
  return spans.flatMap((s, i): BreakNote[] => {
    const prev = spans[i - 1];
    const page = pages[i] ?? 0;
    if (s === null || prev === null || prev === undefined || pages[i - 1] !== page - 1) return [];
    const row = lines[prev.last];
    if (row?.row === undefined || row.row.repeats || row.row.labels) return [];
    if (row.row.layout && row.head !== true) return [];
    const { table } = row.row;
    const rows = rowsIn(lines, table);
    if (row.anchor !== rows[0] || !rows.slice(1).includes(lines[s.first]?.anchor ?? "")) return [];
    const whole = keptWhole(rows.length)
      ? "; [kept on one page] keeps the table on one page where it fits"
      : "";
    const own = lines.findIndex((l) => l.anchor === table);
    const along = alongWith(lines, own, prev.first);
    return [
      {
        next: i,
        said: `page ${page - 1}: the table {${table}} starts at its foot with its first row alone, {${row.anchor}}, the other rows on page ${page}: [header row] on its ⟦table⟧ line takes that row to page ${page} with them and repeats it at the top of each page${whole}${along}.`,
      },
    ];
  });
}
