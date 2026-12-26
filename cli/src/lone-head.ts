// A table whose first row ends a drawn page alone, its other rows on the next: what ao look says of it, with the word
// that takes the row there with them, and the one that takes the lines that lead into the table along with it.
import { keptWhole } from "@agentic-office/service/core";
import { NOTE_WORDS } from "@agentic-office/service/folder";
import { rowsIn, theTable, type BodyLine, type PageSpan } from "./page-lines.ts";

/** What is said of a break between two pages that cuts a table. */
export interface BreakNote {
  /** The span the break is before. */
  readonly next: number;
  readonly said: string;
}

/**
 * The lines over the table at `at` that a page break would now part from it, by index: the short line that leads into
 * it and each heading over that line, which would else end the page alone, but not a line that keeps with the next, nor
 * a heading that starts the page, whose lines would leave it empty.
 */
function leadsOf(lines: readonly BodyLine[], at: number, from: number): number[] {
  const lead = at - 1 < from ? undefined : lines[at - 1];
  if (lead === undefined || lead.row !== undefined || lead.breaks === true) return [];
  const words = lead.words.split(" ").filter((w) => w !== "").length;
  if (words === 0 || words > NOTE_WORDS) return [];
  let top = at - 1;
  while (top - 1 > from && lines[top - 1]?.heading !== undefined) top--;
  return Array.from({ length: at - top }, (_, k) => top + k).filter((k) => lines[k]?.keeps !== true);
}

/** The word that takes the lines over the table at `at` along with it, as a clause; "" where none would stay behind. */
export function alongWith(lines: readonly BodyLine[], at: number, from: number): string {
  const leads = leadsOf(lines, at, from);
  if (leads.length === 0) return "";
  const which = leads.length > 1 ? "the lines" : leads[0] === at - 1 ? "the line" : "the heading";
  const names = leads.map((k) => `{${lines[k]?.anchor ?? ""}}`).join(", ");
  return `; [keep with next] on ${names}, ${which} over the table, takes ${leads.length > 1 ? "those lines" : "that line"} along`;
}

/** The note on the table whose first row, the line at `at`, ends page `page` alone; `from`: the line the page starts with. */
export function headAlone(lines: readonly BodyLine[], at: number, page: number, from: number): string[] {
  const row = lines[at];
  if (row?.row === undefined || row.row.repeats || row.row.labels) return [];
  if (row.row.layout && row.head !== true) return [];
  const { table } = row.row;
  const whole = keptWhole(rowsIn(lines, table).length)
    ? "; [kept on one page] keeps the table on one page where it fits"
    : "";
  const own = lines.findIndex((l) => l.anchor === table);
  const along = alongWith(lines, own, from);
  return [
    `page ${page}: ${theTable(lines, table)} starts at its foot with its first row alone, {${row.anchor}}, the other rows on page ${page + 1}: [header row] on its ⟦table⟧ line takes that row to page ${page + 1} with them and repeats it at the top of each page${whole}${along}.`,
  ];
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
    if (row?.row === undefined) return [];
    const rows = rowsIn(lines, row.row.table);
    if (row.anchor !== rows[0] || !rows.slice(1).includes(lines[s.first]?.anchor ?? "")) return [];
    return headAlone(lines, prev.last, page - 1, prev.first).map((said) => ({ next: i, said }));
  });
}
